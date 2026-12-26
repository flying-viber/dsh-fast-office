// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * The OnlyOffice viewer rendered inside the dsh-better-sidebar file panel.
 *
 * Bytes come from the host-provided `mediaUrl` (same-origin raw file route), so
 * the viewer does: fetch(mediaUrl) → ArrayBuffer → File → the vendored
 * `OnlyOfficeManager.createWithFile(...)`. The manager owns the editor iframe,
 * the mock collaboration server and the x2t conversion bridge; it is destroyed
 * whenever this component unmounts or reloads.
 *
 * Failure policy: every stage (host status route, file bytes, engine boot,
 * conversion, editor render) maps to a visible error with a retry button. A
 * missing/failed better-sidebar status route can never throw out of the
 * component and blank the sidebar.
 */

import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  FILE_TYPE,
  OFFICE_THEME,
  ONLYOFFICE_EVENT_KEYS,
  OnlyOfficeManager,
  editorManagerFactory,
  onlyofficeEventbus,
} from '../../vendor/onlyoffice-web-comp/index';
import {
  OfficeViewError,
  acquireDocumentLock,
  ensureSdkReady,
  errorText,
  getDocumentLockStatus,
  heartbeatDocumentLock,
  pptxEntryUrl,
  prewarmSdkForKind,
  readPptxManifest,
  releaseDocumentLock,
  saveDocumentFile,
  withConversionLock,
  isAutoSaveEnabled,
} from './sdk.js';
import { FastPreview, supportsFastPreview } from './fast-preview.jsx';
import { isHostDark, subscribeHostTheme } from './theme.js';
import { t } from './i18n.js';
import {
  attachEditorDiagnostics,
  diagnosticsDetail,
  environmentReport,
  recordDiagnostic,
} from './diagnostics.js';
import { isSaveShortcut, saveShortcutLabel } from './shortcut.js';
import { sameBytes, toUint8Array } from './bytes.js';
import { AUTOSAVE_DELAY_MS, createAutoSaver } from './autosave.js';

/** Long enough for a cold first open (SDK download + x2t conversion). */
const DOCUMENT_READY_TIMEOUT_MS = 180000;
/** Hard stop for the whole open pipeline (a hung host route must surface an error + retry). */
const LOAD_WATCHDOG_MS = 240000;
const SLOW_HINT_DELAY_MS = 12000;
const NOTICE_TIMEOUT_MS = 8000;
/** Release edit lock and auto-save after 1 minute with no new edits. */
const EDIT_IDLE_RELEASE_MS = 60000;
/** Keep active edit lease alive while the user is editing. */
const LOCK_HEARTBEAT_MS = 15000;
/** Poll lock status while in preview so users see when edit access frees up. */
const LOCK_POLL_MS = 5000;

const KIND_TO_FILE_TYPE = {
  docx: FILE_TYPE.DOCX,
  xlsx: FILE_TYPE.XLSX,
  pptx: FILE_TYPE.PPTX,
};

const KIND_TO_EXT = {
  docx: 'docx',
  xlsx: 'xlsx',
  pptx: 'pptx',
};

const MIME_BY_EXT = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  doc: 'application/msword',
  odt: 'application/vnd.oasis.opendocument.text',
  rtf: 'application/rtf',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  csv: 'text/csv',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  ppt: 'application/vnd.ms-powerpoint',
  odp: 'application/vnd.oasis.opendocument.presentation',
};

let containerSeq = 0;

/**
 * Bytes written back per document target, keyed `sessionId\0path`.
 *
 * A file watcher re-read arrives as new `bytes` props — possibly after a
 * remount, which would clear component-local state. Keeping the last written
 * bytes here lets both cases recognise "this is my own save" and keep the live
 * editor instead of rebuilding it.
 */
const savedBytesByTarget = new Map();
const SAVED_BYTES_LIMIT = 8;

function savedBytesKey(sessionId, path) {
  return `${String(sessionId || '')}\u0000${String(path || '')}`;
}

function rememberSavedBytes(sessionId, path, bytes) {
  if (!sessionId || !path) return;
  const key = savedBytesKey(sessionId, path);
  savedBytesByTarget.delete(key);
  savedBytesByTarget.set(key, bytes);
  while (savedBytesByTarget.size > SAVED_BYTES_LIMIT) {
    const oldest = savedBytesByTarget.keys().next();
    if (oldest.done === true) break;
    savedBytesByTarget.delete(oldest.value);
  }
}

function knownSavedBytes(sessionId, path) {
  if (!sessionId || !path) return null;
  return savedBytesByTarget.get(savedBytesKey(sessionId, path)) ?? null;
}

/**
 * Right after a successful save the preview watcher re-reads the file, which
 * briefly surfaces as "waiting for bytes" again. Inside this window the
 * viewer must keep its live editor instead of rebuilding during the gap.
 */
const WATCHER_RELOAD_WINDOW_MS = 10_000;
const reloadExpectedUntil = new Map();

function markWatcherReloadExpected(sessionId, path) {
  if (!sessionId || !path) return;
  reloadExpectedUntil.set(savedBytesKey(sessionId, path), Date.now() + WATCHER_RELOAD_WINDOW_MS);
  while (reloadExpectedUntil.size > SAVED_BYTES_LIMIT) {
    const oldest = reloadExpectedUntil.keys().next();
    if (oldest.done === true) break;
    reloadExpectedUntil.delete(oldest.value);
  }
}

function isWatcherReloadExpected(sessionId, path) {
  if (!sessionId || !path) return false;
  const until = reloadExpectedUntil.get(savedBytesKey(sessionId, path));
  if (until === undefined) return false;
  if (Date.now() > until) {
    reloadExpectedUntil.delete(savedBytesKey(sessionId, path));
    return false;
  }
  return true;
}

function clearWatcherReloadExpected(sessionId, path) {
  if (!sessionId || !path) return;
  reloadExpectedUntil.delete(savedBytesKey(sessionId, path));
}

function nextContainerId() {
  containerSeq += 1;
  const random = Math.random().toString(36).slice(2, 8);
  return `dsh-onlyoffice-editor-${containerSeq}-${random}`;
}

function pathBaseName(path) {
  const text = String(path || '');
  const parts = text.split(/[\\/]/);
  return parts[parts.length - 1] || '';
}

function fileExtension(name) {
  const match = /\.([A-Za-z0-9]{1,8})$/.exec(String(name || ''));
  return match ? match[1].toLowerCase() : '';
}

/** Keep the real extension (the host file type may be .doc/.csv/.odp), else append the viewer's default. */
function resolveFileName(title, path, kind) {
  const fallbackExt = KIND_TO_EXT[kind] || 'docx';
  const fromTitle = typeof title === 'string' ? title.trim() : '';
  const fromPath = pathBaseName(path);
  const raw = fromTitle || fromPath || `document.${fallbackExt}`;
  return fileExtension(raw) ? raw : `${raw}.${fallbackExt}`;
}

function mimeFor(fileName) {
  return MIME_BY_EXT[fileExtension(fileName)] || 'application/octet-stream';
}

function disposeManager(manager, containerId) {
  try {
    manager?.setSaveShortcutHandler?.(null);
    manager?.setChangeHandler?.(null);
  } catch {
    /* the editor is going away anyway */
  }
  try {
    manager?.destroy?.();
  } catch (error) {
    console.warn('[dsh-fast-office] failed to destroy the Office editor', error);
  }
  try {
    editorManagerFactory.destroy(containerId);
  } catch (error) {
    console.warn('[dsh-fast-office] failed to release the editor manager', error);
  }
}

/** Wrap bytes the document owner already read (DSH document preview) as a File. */
function fileFromBytes(bytes, fileName) {
  if (typeof File !== 'function') {
    throw new OfficeViewError('fetch', t('errorUnsupported'));
  }
  // A File copies its parts, so the borrowed Host byte view can be released.
  return new File([bytes], fileName, { type: mimeFor(fileName) });
}

async function fetchOfficeFile(mediaUrl, fileName, signal) {
  if (!mediaUrl) {
    throw new OfficeViewError('fetch', t('errorNoMedia'));
  }
  if (typeof File !== 'function') {
    throw new OfficeViewError('fetch', t('errorUnsupported'));
  }

  let response;
  try {
    response = await fetch(mediaUrl, { credentials: 'same-origin', signal });
  } catch (error) {
    if (error && error.name === 'AbortError') throw error;
    throw new OfficeViewError('fetch', t('errorFetch'), errorText(error));
  }

  if (!response.ok) {
    throw new OfficeViewError('fetch', t('errorFetch'), `HTTP ${response.status} ${response.statusText || ''}`.trim());
  }

  const buffer = await response.arrayBuffer();
  if (!buffer || buffer.byteLength === 0) {
    throw new OfficeViewError('fetch', t('errorFetch'), 'empty response body');
  }

  return new File([buffer], fileName, { type: mimeFor(fileName) });
}

function waitForDocumentReady(containerId, timeoutMs, signal) {
  return new Promise((resolve, reject) => {
    if (signal && signal.aborted) {
      reject(new OfficeViewError('aborted', 'aborted'));
      return;
    }

    let settled = false;
    let timer = null;

    const cleanup = () => {
      onlyofficeEventbus.off(ONLYOFFICE_EVENT_KEYS.DOCUMENT_READY, handler);
      onlyofficeEventbus.off(ONLYOFFICE_EVENT_KEYS.EDITOR_ERROR, errorHandler);
      if (timer !== null) clearTimeout(timer);
      try {
        signal?.removeEventListener?.('abort', onAbort);
      } catch {
        /* ignore */
      }
    };

    const finish = (settle, value) => {
      if (settled) return;
      settled = true;
      cleanup();
      settle(value);
    };

    const handler = (data) => {
      if (data && data.instanceId && data.instanceId !== containerId) return;
      finish(resolve, data);
    };

    const errorHandler = (data) => {
      if (data && data.instanceId && data.instanceId !== containerId) return;
      const detail =
        data && data.error !== undefined
          ? typeof data.error === 'object'
            ? JSON.stringify(data.error)
            : String(data.error)
          : 'OnlyOffice editor error';
      finish(reject, new OfficeViewError('engine', t('errorEngine'), detail));
    };

    const onAbort = () => finish(reject, new OfficeViewError('aborted', 'aborted'));

    onlyofficeEventbus.on(ONLYOFFICE_EVENT_KEYS.DOCUMENT_READY, handler);
    onlyofficeEventbus.on(ONLYOFFICE_EVENT_KEYS.EDITOR_ERROR, errorHandler);
    timer = setTimeout(
      () => finish(reject, new OfficeViewError('ready', t('errorReady'))),
      timeoutMs,
    );
    try {
      signal?.addEventListener?.('abort', onAbort, { once: true });
    } catch {
      /* ignore */
    }
  });
}

/** What the editor iframe looks like right now — the useful half of a timeout. */
function editorFrameInfo(containerId) {
  return environmentReport(containerId);
}

function toViewerError(error) {
  if (error instanceof OfficeViewError) {
    return { stage: error.stage, message: error.message, detail: error.detail };
  }
  return { stage: 'engine', message: t('errorEngine'), detail: errorText(error) };
}

function stageHint(stage) {
  if (stage === 'status') return t('errorStatusHint');
  if (stage === 'timeout') return t('errorTimeoutHint');
  return t('errorRetryHint');
}

function stageMessage(stage, fallback) {
  if (stage === 'status') return t('errorStatus');
  return fallback;
}

/** True when the editor iframe exists inside our container (the readiness fallback). */
/**
 * Whether the OnlyOffice editor iframe exists for this container.
 *
 * DocsAPI may REPLACE the `#containerId` element while mounting: the editor
 * iframe then lives as a SIBLING under our `.onlyoffice-container` wrapper and
 * `getElementById(containerId)` returns null. Checking only inside the id
 * element (the original implementation) therefore missed a perfectly mounted
 * editor and turned a slow-but-alive cold start into a "render timed out"
 * error on remote deployments.
 */
function hasEditorFrame(containerId) {
  try {
    const host = document.getElementById(containerId);
    if (host && host.querySelector('iframe')) return true;

    const wrapper = document.querySelector(`[data-onlyoffice-container-id="${containerId}"]`);
    if (wrapper && wrapper.querySelector('iframe')) return true;

    // Last resort: a frameEditor that carries our container id in its URL.
    return Array.from(document.querySelectorAll('iframe[name="frameEditor"]')).some((frame) =>
      String(frame.src || '').includes(containerId),
    );
  } catch {
    return false;
  }
}

/**
 * @param props FileViewerProps (ctx / scope / path / title / mediaUrl / …) plus `kind`.
 */
export function OfficeView(props) {
  const { path, title, mediaUrl, kind, bytes, waitingForBytes } = props;
  const ctxRef = useRef(props.ctx);
  ctxRef.current = props.ctx;

  const [containerId] = useState(() => nextContainerId());
  const [previewPhase, setPreviewPhase] = useState('loading');
  const [previewError, setPreviewError] = useState(null);
  const [editorPhase, setEditorPhase] = useState('idle');
  const [editorError, setEditorError] = useState(null);
  const [editorRequested, setEditorRequested] = useState(() =>
    !supportsFastPreview(resolveFileName(title, path, kind), kind),
  );
  const [editorRetryToken, setEditorRetryToken] = useState(0);
  const [readOnly, setReadOnly] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [busy, setBusy] = useState('');
  const [dirty, setDirty] = useState(false);
  const [savedOnce, setSavedOnce] = useState(false);
  const [notice, setNotice] = useState('');
  const [reloadToken, setReloadToken] = useState(0);
  const [slowHint, setSlowHint] = useState(false);
  const [dark, setDark] = useState(() => isHostDark());
  const [mode, setMode] = useState(() =>
    supportsFastPreview(resolveFileName(title, path, kind), kind) ? 'preview' : 'edit',
  );
  const [previewBytes, setPreviewBytes] = useState(null);
  const [pptxStream, setPptxStream] = useState(null);
  const previewBytesRef = useRef(null);
  const prewarmDisposeRef = useRef(null);
  const bgBootTimerRef = useRef(null);
  const dirtyRef = useRef(false);
  dirtyRef.current = dirty;
  /** { version, bytes } of an external disk change awaiting the user's reload. */
  const [externalUpdate, setExternalUpdate] = useState(null);
  const externalUpdateRef = useRef(null);
  externalUpdateRef.current = externalUpdate;
  /** Cooperative edit-lease lock state from the host. */
  const [lockInfo, setLockInfo] = useState(null);
  /** Active save conflict / lock-lost banner state (pauses auto-save). */
  const [conflictState, setConflictState] = useState(null);
  const clientIdRef = useRef(
    `fo-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`,
  );
  const lockOwnedRef = useRef(false);
  const hasEditActivityRef = useRef(false);
  const idleReleaseTimerRef = useRef(null);
  const heartbeatTimerRef = useRef(null);
  const conflictPausedRef = useRef(false);
  const markEditActivityRef = useRef(() => {});
  const releaseOwnedLockRef = useRef(() => {});

  const managerRef = useRef(null);
  const mountedRef = useRef(true);
  const readOnlyRef = useRef(readOnly);
  const themeRef = useRef(dark);
  const modeRef = useRef(mode);
  const editorPhaseRef = useRef(editorPhase);
  const noticeTimerRef = useRef(null);

  readOnlyRef.current = readOnly;
  themeRef.current = dark;
  modeRef.current = mode;
  editorPhaseRef.current = editorPhase;

  const fileName = useMemo(
    () => resolveFileName(title, path, kind),
    [title, path, kind],
  );
  const fileNameRef = useRef(fileName);
  fileNameRef.current = fileName;
  const fastPreviewCapable = useMemo(
    () => supportsFastPreview(fileName, kind),
    [fileName, kind],
  );
  const targetDocKey = `${kind}\0${props.sessionId || ''}\0${props.sourcePath || path || ''}\0${mediaUrl || ''}`;
  const lastTargetDocKeyRef = useRef(targetDocKey);
  if (lastTargetDocKeyRef.current !== targetDocKey) {
    lastTargetDocKeyRef.current = targetDocKey;
    previewBytesRef.current = null;
  }

  // The workspace coordinates this document came from. The built-in preview
  // supplies `sessionId` + parsed `sourcePath`; better-sidebar supplies
  // `scope`/`path`/`mtimeMs`. Both are optional: without a session+path there
  // is nothing to write back to, so the save control stays disabled.
  const ownerScope = props.scope || {};
  const saveSessionId = props.sessionId || ownerScope.sessionId || '';
  const savePath = props.sourcePath || props.path || '';
  const saveCwd = props.cwd || ownerScope.cwd || '';
  // The engine exports native bytes only, so a `.doc`/`.odt`/`.csv`/`.ppt`
  // source must not be overwritten with them (see host/save.js).
  const nativeSaveable = /^(docx|xlsx|pptx)$/i.test((savePath.match(/\.([A-Za-z0-9]+)$/) || [])[1] || '');
  const hasSaveTarget = Boolean(saveSessionId) && Boolean(savePath);
  const canSaveTarget = hasSaveTarget && nativeSaveable;
  const initialMtime = Number.isFinite(props.mtimeMs) ? props.mtimeMs : undefined;
  const savedMtimeRef = useRef(initialMtime);
  /** Latest save action, so the (stable) key handlers always call it. */
  const saveRef = useRef(() => {});
  /** One write-back at a time: the editor's save button and the shortcut can
   *  both arrive for the same edit. */
  const savingRef = useRef(false);
  /** Bytes we last wrote back: a watcher-driven re-read of exactly these is
   *  our own save round-tripping, not a new document. */
  const lastSavedBytesRef = useRef(null);
  /** Latest "save automatically if allowed" action (refreshed every render). */
  const autoSaveRef = useRef(() => {});
  /** Debounced auto-save driven by the editor's document-change events. */
  const autoSaverRef = useRef(null);
  if (autoSaverRef.current === null) {
    autoSaverRef.current = createAutoSaver({
      delayMs: AUTOSAVE_DELAY_MS,
      run: () => autoSaveRef.current(),
    });
  }
  /** Ignore change events caused by our own export right after a save. */
  const ignoreChangesUntilRef = useRef(0);

  /** The file version this editor currently shows (renderer loading mode). */
  const lastRenderedVersionRef = useRef(undefined);
  /** Pending "is this really our own write?" re-check (renderer mode). */
  const deferredExternalCheckRef = useRef(null);
  /** Set when an in-place refresh failed and a full rebuild is required. */
  const forceRebuildRef = useRef(false);
  /** Renderer-loading-mode hooks from the built-in preview (revision + reports). */
  const rendererRef = useRef(props.renderer);
  rendererRef.current = props.renderer;
  const rendererRevision = props.renderer ? props.renderer.revision : undefined;

  /** Capture Cmd/Ctrl+S from the editor iframe (it owns keyboard focus). */
  const interceptSaveKey = useCallback((event) => {
    if (!isSaveShortcut(event)) return;
    // Always swallow the browser's Save-Page dialog and the editor's own
    // mock-server save, then run the real write-back.
    event.preventDefault();
    event.stopImmediatePropagation?.();
    event.stopPropagation();
    saveRef.current();
  }, []);

  const clearNoticeTimer = useCallback(() => {
    if (noticeTimerRef.current !== null) {
      clearTimeout(noticeTimerRef.current);
      noticeTimerRef.current = null;
    }
  }, []);

  const showNotice = useCallback(
    (text) => {
      clearNoticeTimer();
      setNotice(text);
      noticeTimerRef.current = setTimeout(() => {
        noticeTimerRef.current = null;
        if (mountedRef.current) setNotice('');
      }, NOTICE_TIMEOUT_MS);
    },
    [clearNoticeTimer],
  );

  useEffect(() => {
    mountedRef.current = true;
    return () => {
      mountedRef.current = false;
      clearNoticeTimer();
      autoSaverRef.current?.dispose();
      prewarmDisposeRef.current?.();
      prewarmDisposeRef.current = null;
      if (bgBootTimerRef.current !== null) clearTimeout(bgBootTimerRef.current);
      bgBootTimerRef.current = null;
      if (deferredExternalCheckRef.current !== null) clearTimeout(deferredExternalCheckRef.current);
      deferredExternalCheckRef.current = null;
    };
  }, [clearNoticeTimer]);

  // Switching to a different document resets preview and background editor state.
  useEffect(() => {
    if (bgBootTimerRef.current !== null) {
      clearTimeout(bgBootTimerRef.current);
      bgBootTimerRef.current = null;
    }
    prewarmDisposeRef.current?.();
    prewarmDisposeRef.current = null;
    setPreviewBytes(null);
    setPptxStream(null);
    setPreviewPhase(fastPreviewCapable ? 'loading' : 'ready');
    setPreviewError(null);
    setEditorPhase('idle');
    setEditorError(null);
    setEditorRequested(!fastPreviewCapable);
    setDirty(false);
    setSavedOnce(false);
    setLockInfo(null);
    setConflictState(null);
    conflictPausedRef.current = false;
    lockOwnedRef.current = false;
    setMode(fastPreviewCapable ? 'preview' : 'edit');
  }, [targetDocKey, fastPreviewCapable]);

  // Host light/dark → OnlyOffice uiTheme.
  useEffect(() => subscribeHostTheme((nextDark) => setDark(nextDark)), []);

  // The editor's own Save affordances (Quick Access floppy / File ▸ Save)
  // reach us as ONSAVE. The vendor hooks DocsAPI's onSave into it, so one
  // handler covers both the editor button and any future menu entry.
  useEffect(() => {
    const onSaved = (data) => {
      if (data && data.instanceId && data.instanceId !== containerId) return;
      saveRef.current();
    };
    onlyofficeEventbus.on(ONLYOFFICE_EVENT_KEYS.ONSAVE, onSaved);
    return () => {
      onlyofficeEventbus.off(ONLYOFFICE_EVENT_KEYS.ONSAVE, onSaved);
    };
  }, [containerId]);

  // ── Effect 1: Sub-second FastPreview loader ──────────────────────────────
  useEffect(() => {
    if (!fastPreviewCapable) {
      setPreviewPhase('ready');
      setPreviewError(null);
      return undefined;
    }

    const rendererMode = rendererRevision !== undefined;
    // Skip re-fetching preview when our own save round-trips via the file watcher.
    const incomingBytes = rendererMode ? null : toUint8Array(bytes);
    const knownSaved = lastSavedBytesRef.current ?? knownSavedBytes(saveSessionId, savePath);
    const sameAsSaved =
      incomingBytes !== null && knownSaved !== null && sameBytes(incomingBytes, knownSaved);
    if (
      managerRef.current !== null &&
      (sameAsSaved ||
        (rendererMode &&
          lastRenderedVersionRef.current !== undefined &&
          isWatcherReloadExpected(saveSessionId, savePath)))
    ) {
      return undefined;
    }

    let cancelled = false;
    const controller = new AbortController();

    const loadPreview = async () => {
      try {
        if (waitingForBytes) {
          setPreviewPhase('loading');
          return;
        }
        setPreviewError(null);

        // Streaming PPTX preview: fetch only the ~30 KB XML manifest and let
        // <img loading="lazy"> load slide media on demand (sub-second even for 35 MB decks).
        if (kind === 'pptx' && !previewBytesRef.current && saveSessionId && savePath) {
          setPreviewPhase('opening');
          try {
            const manifest = await readPptxManifest(ctxRef.current, {
              sessionId: saveSessionId,
              path: savePath,
              cwd: saveCwd || undefined,
              signal: controller.signal,
            });
            if (cancelled) return;
            if (manifest && manifest.files) {
              setPptxStream({
                files: manifest.files,
                mediaUrlFor: (entry) =>
                  pptxEntryUrl(ctxRef.current, {
                    sessionId: saveSessionId,
                    path: savePath,
                    cwd: saveCwd || undefined,
                    entry,
                    mtimeMs: manifest.mtimeMs,
                  }),
              });
              setPreviewPhase('ready');
              if (rendererMode && manifest.version !== undefined && manifest.version !== null) {
                try {
                  rendererRef.current?.loaded?.(String(manifest.version));
                } catch {
                  /* ignore */
                }
                lastRenderedVersionRef.current = String(manifest.version);
              }
              return;
            }
          } catch (streamError) {
            if (cancelled || (streamError && streamError.name === 'AbortError')) return;
            // Fall through to full-file download if streaming route is unavailable.
          }
        }

        let rawBuffer = previewBytesRef.current;
        let loadedVersion = lastRenderedVersionRef.current;

        if (!rawBuffer) {
          setPreviewPhase('opening');
          if (rendererMode) {
            const loaded = await rendererRef.current.load(controller.signal);
            if (cancelled) return;
            rawBuffer = loaded.bytes;
            loadedVersion = loaded.version;
            if (Number.isFinite(loaded.mtimeMs)) {
              savedMtimeRef.current = loaded.mtimeMs;
            }
          } else if (bytes) {
            const u8 = toUint8Array(bytes);
            rawBuffer = u8 ? u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) : null;
          } else {
            const fetchedFile = await fetchOfficeFile(mediaUrl, fileNameRef.current, controller.signal);
            if (cancelled) return;
            rawBuffer = await fetchedFile.arrayBuffer();
          }
          if (cancelled) return;
          if (!rawBuffer || rawBuffer.byteLength === 0) {
            throw new OfficeViewError('fetch', t('errorFetch'), 'empty response body');
          }
          previewBytesRef.current = rawBuffer;
        }

        setPreviewBytes(rawBuffer);
        setPreviewPhase('ready');
        if (rendererMode && loadedVersion !== undefined) {
          try {
            rendererRef.current?.loaded?.(loadedVersion);
          } catch (error) {
            console.warn('[dsh-fast-office] could not report the rendered version', error);
          }
          lastRenderedVersionRef.current = loadedVersion;
        }
      } catch (loadError) {
        if (cancelled || controller.signal.aborted) return;
        const viewerError = toViewerError(loadError);
        recordDiagnostic(
          'viewer-error',
          `${viewerError.stage}: ${viewerError.message}${viewerError.detail ? ` — ${viewerError.detail}` : ''} (${editorFrameInfo(containerId)})`,
        );
        setPreviewError({ ...viewerError, detail: diagnosticsDetail(viewerError.detail) });
        setPreviewPhase('error');
      }
    };

    void loadPreview();

    return () => {
      cancelled = true;
      controller.abort();
    };
  }, [containerId, kind, mediaUrl, bytes, waitingForBytes, reloadToken, rendererRevision, fastPreviewCapable, saveSessionId, savePath, saveCwd]);

  // ── Effect 2: OnlyOffice editor lifecycle (background pre-mount + edit mode) ──
  // Boots silently in the hidden full-size layer as soon as FastPreview paints
  // (so clicking "Edit" switches in <50ms when warm, or joins the in-flight
  // boot without restarting). Never tears down on preview <-> edit toggles.
  useEffect(() => {
    if (!editorRequested) return undefined;

    // Our own write-back makes the preview watcher re-read the file. When the
    // incoming bytes are byte-identical to what we just saved, keep the live
    // editor: rebuilding it here is the visible "reload after saving" flicker.
    const rendererMode = rendererRevision !== undefined;
    const incomingBytes = rendererMode ? null : toUint8Array(bytes);
    const knownSaved =
      lastSavedBytesRef.current ?? knownSavedBytes(saveSessionId, savePath);
    const sameAsSaved =
      incomingBytes !== null && knownSaved !== null && sameBytes(incomingBytes, knownSaved);
    const ownWatcherReload =
      managerRef.current !== null &&
      !rendererMode &&
      waitingForBytes === true &&
      isWatcherReloadExpected(saveSessionId, savePath);

    // Renderer mode: the preview bumps the revision when its watcher sees the
    // file change. Right after our own save that is our write coming back —
    // keep the live editor and re-report the version we already render.
    const ownRendererReload =
      rendererMode &&
      managerRef.current !== null &&
      lastRenderedVersionRef.current !== undefined &&
      isWatcherReloadExpected(saveSessionId, savePath);

    if (ownRendererReload) {
      try {
        rendererRef.current?.loaded?.(lastRenderedVersionRef.current);
      } catch {
        /* ignore */
      }
      if (deferredExternalCheckRef.current === null) {
        deferredExternalCheckRef.current = setTimeout(async () => {
          deferredExternalCheckRef.current = null;
          try {
            const loaded = await rendererRef.current?.load?.();
            if (loaded && loaded.version && loaded.version !== lastRenderedVersionRef.current) {
              clearWatcherReloadExpected(saveSessionId, savePath);
              rendererRef.current?.reload?.();
            }
          } catch {
            /* a failed probe simply leaves the editor as is */
          }
        }, 1500);
      }
      const detach = attachEditorDiagnostics(containerId, { onKeyDown: interceptSaveKey });
      return () => detach();
    }

    if (managerRef.current !== null && (sameAsSaved || ownWatcherReload)) {
      if (sameAsSaved) {
        lastSavedBytesRef.current = incomingBytes;
        clearWatcherReloadExpected(saveSessionId, savePath);
      }
      const detach = attachEditorDiagnostics(containerId, { onKeyDown: interceptSaveKey });
      return () => detach();
    }
    clearWatcherReloadExpected(saveSessionId, savePath);

    let cancelled = false;
    const controller = new AbortController();

    // External change while a live editor is mounted: offer explicit reload.
    if (
      rendererMode &&
      !forceRebuildRef.current &&
      managerRef.current !== null &&
      lastRenderedVersionRef.current !== undefined &&
      !waitingForBytes
    ) {
      const inPlaceController = new AbortController();
      let inPlaceCancelled = false;
      const detachInPlace = attachEditorDiagnostics(containerId, {
        onKeyDown: interceptSaveKey,
      });

      const refreshInPlace = async () => {
        try {
          const loaded = await rendererRef.current.load(inPlaceController.signal);
          if (inPlaceCancelled) return;
          if (loaded.version !== undefined && loaded.version === lastRenderedVersionRef.current) {
            rendererRef.current?.loaded?.(loaded.version);
            return;
          }
          if (loaded.version !== undefined) {
            try {
              rendererRef.current?.loaded?.(loaded.version);
            } catch {
              /* ignore */
            }
          }
          clearWatcherReloadExpected(saveSessionId, savePath);
          if (!inPlaceCancelled) {
            setExternalUpdate({ version: loaded.version, bytes: loaded.bytes });
          }
        } catch {
          /* a failed probe leaves the editor as it was */
        }
      };

      void refreshInPlace();
      return () => {
        inPlaceCancelled = true;
        inPlaceController.abort();
        detachInPlace();
      };
    }

    forceRebuildRef.current = false;
    setExternalUpdate(null);
    autoSaverRef.current?.cancel();
    disposeManager(managerRef.current, containerId);
    managerRef.current = null;
    if (Number.isFinite(initialMtime)) savedMtimeRef.current = initialMtime;

    setEditorPhase('loading');
    setEditorError(null);
    setNotice('');
    setBusy('');
    setDirty(false);
    setSavedOnce(false);
    setSlowHint(false);

    const slowTimer = setTimeout(() => {
      if (!cancelled && mountedRef.current && modeRef.current === 'edit') setSlowHint(true);
    }, SLOW_HINT_DELAY_MS);

    const watchdogTimer = setTimeout(() => {
      if (cancelled || !mountedRef.current) return;
      const current = editorPhaseRef.current;
      if (current === 'ready' || current === 'error') return;
      recordDiagnostic('viewer-timeout', editorFrameInfo(containerId));
      setEditorError({
        stage: 'timeout',
        message: t('errorTimeout'),
        detail: diagnosticsDetail(`${t('errorTimeoutHint')}\n${editorFrameInfo(containerId)}`),
      });
      setEditorPhase('error');
    }, LOAD_WATCHDOG_MS);

    const detachEditorDiagnostics = attachEditorDiagnostics(containerId, {
      onKeyDown: interceptSaveKey,
    });

    const run = async () => {
      try {
        if (waitingForBytes) {
          setEditorPhase('loading');
          return;
        }

        await ensureSdkReady(ctxRef.current);
        if (cancelled) return;

        setEditorPhase('opening');
        let file;
        let loadedVersion;
        if (previewBytesRef.current && previewBytesRef.current.byteLength > 0) {
          file = fileFromBytes(previewBytesRef.current, fileNameRef.current);
          loadedVersion = lastRenderedVersionRef.current;
        } else if (rendererMode) {
          const loaded = await rendererRef.current.load(controller.signal);
          if (cancelled) return;
          previewBytesRef.current = loaded.bytes;
          file = fileFromBytes(loaded.bytes, fileNameRef.current);
          loadedVersion = loaded.version;
          if (Number.isFinite(loaded.mtimeMs)) {
            savedMtimeRef.current = loaded.mtimeMs;
          }
        } else if (bytes) {
          file = fileFromBytes(bytes, fileNameRef.current);
        } else {
          file = await fetchOfficeFile(mediaUrl, fileNameRef.current, controller.signal);
        }
        if (cancelled) return;

        // Subscribe to DOCUMENT_READY BEFORE mounting the iframe so a fast
        // editor boot can never fire before the listener is registered.
        const readyPromise = waitForDocumentReady(
          containerId,
          DOCUMENT_READY_TIMEOUT_MS,
          controller.signal,
        );
        readyPromise.catch(() => {});

        setEditorPhase('converting');
        const manager = await OnlyOfficeManager.createWithFile(
          {
            containerId,
            fileType: KIND_TO_FILE_TYPE[kind] || FILE_TYPE.DOCX,
            defaultFileName: fileNameRef.current,
            readOnly: readOnlyRef.current,
            theme: themeRef.current ? OFFICE_THEME.DARK : OFFICE_THEME.WHITE,
          },
          file,
        );
        if (cancelled) {
          disposeManager(manager, containerId);
          return;
        }
        if (!manager) return;

        managerRef.current = manager;
        setEditorPhase('rendering');
        try {
          manager.setSaveShortcutHandler?.(() => {
            if (modeRef.current === 'edit') saveRef.current();
          });
          manager.setChangeHandler?.(() => {
            if (modeRef.current !== 'edit') return;
            if (ignoreChangesUntilRef.current > Date.now()) return;
            if (mountedRef.current) setDirty(true);
            markEditActivityRef.current();
            if (conflictPausedRef.current) return;
            if (!isAutoSaveEnabled()) return;
            autoSaverRef.current?.schedule();
          });
        } catch (error) {
          console.warn('[dsh-fast-office] could not hook the editor save affordances', error);
        }
        setReadOnly(Boolean(manager.getReadOnly?.()));

        try {
          await readyPromise;
        } catch (readyError) {
          if (cancelled || controller.signal.aborted) return;
          if (hasEditorFrame(containerId)) {
            if (modeRef.current === 'edit') showNotice(t('errorReady'));
          } else {
            throw readyError;
          }
        }
        if (cancelled) return;

        setEditorPhase('ready');
        setSlowHint(false);
        if (rendererMode && loadedVersion !== undefined) {
          try {
            rendererRef.current?.loaded?.(loadedVersion);
          } catch (error) {
            console.warn('[dsh-fast-office] could not report the rendered version', error);
          }
          lastRenderedVersionRef.current = loadedVersion;
        }
      } catch (loadError) {
        if (cancelled || controller.signal.aborted) return;
        disposeManager(managerRef.current, containerId);
        managerRef.current = null;
        const viewerError = toViewerError(loadError);
        recordDiagnostic(
          'viewer-error',
          `${viewerError.stage}: ${viewerError.message}${viewerError.detail ? ` — ${viewerError.detail}` : ''} (${editorFrameInfo(containerId)})`,
        );
        setEditorError({ ...viewerError, detail: diagnosticsDetail(viewerError.detail) });
        setEditorPhase('error');
      } finally {
        clearTimeout(slowTimer);
        clearTimeout(watchdogTimer);
      }
    };

    void run();

    return () => {
      cancelled = true;
      controller.abort();
      clearTimeout(slowTimer);
      clearTimeout(watchdogTimer);
      detachEditorDiagnostics();
    };
  }, [containerId, kind, mediaUrl, bytes, waitingForBytes, reloadToken, editorRetryToken, editorRequested, showNotice, initialMtime, interceptSaveKey, rendererRevision]);

  // Unmount: never leave an editor iframe (or its manager) behind.
  useEffect(() => {
    return () => {
      disposeManager(managerRef.current, containerId);
      managerRef.current = null;
    };
  }, [containerId]);

  // Apply a theme switch to an already-mounted editor.
  useEffect(() => {
    const manager = managerRef.current;
    if (!manager || typeof manager.setTheme !== 'function') return;
    const next = dark ? OFFICE_THEME.DARK : OFFICE_THEME.WHITE;
    let current;
    try {
      current = manager.getTheme?.();
    } catch {
      current = undefined;
    }
    if (current === next) return;
    try {
      const pending = manager.setTheme(next);
      pending?.catch?.((themeError) => {
        console.warn('[dsh-fast-office] failed to sync the editor theme', themeError);
      });
    } catch (themeError) {
      console.warn('[dsh-fast-office] failed to sync the editor theme', themeError);
    }
  }, [dark]);

  const toggleReadOnly = useCallback(async () => {
    const manager = managerRef.current;
    if (!manager) return;
    const nextReadOnly = !manager.getReadOnly();
    if (!nextReadOnly && canSaveTarget && !lockOwnedRef.current) {
      const res = await acquireDocumentLock(ctxRef.current, {
        sessionId: saveSessionId,
        path: savePath,
        cwd: saveCwd || undefined,
        clientId: clientIdRef.current,
      });
      if (!mountedRef.current) return;
      if (res) {
        setLockInfo(res);
        if (!res.acquired) {
          showNotice(t('lockBusyNotice'));
          return;
        }
        lockOwnedRef.current = true;
      }
    }
    setBusy('readonly');
    try {
      await manager.setReadOnly(nextReadOnly);
      if (mountedRef.current) setReadOnly(Boolean(manager.getReadOnly()));
      if (nextReadOnly) releaseOwnedLockRef.current(false);
    } catch (toggleError) {
      if (mountedRef.current) showNotice(`${t('readonlyFailed')}: ${errorText(toggleError)}`);
    } finally {
      if (mountedRef.current) setBusy('');
    }
  }, [canSaveTarget, saveSessionId, savePath, saveCwd, showNotice]);

  const exportDocument = useCallback(async () => {
    if (mode === 'preview' && previewBytesRef.current) {
      try {
        const blob = new Blob([previewBytesRef.current], { type: mimeFor(fileNameRef.current) });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = fileNameRef.current;
        link.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      } catch (exportError) {
        if (mountedRef.current) showNotice(`${t('exportFailed')}: ${errorText(exportError)}`);
      }
      return;
    }
    const manager = managerRef.current;
    if (!manager) return;
    setBusy('export');
    try {
      await withConversionLock(() => manager.downloadExport());
    } catch (exportError) {
      if (mountedRef.current) showNotice(`${t('exportFailed')}: ${errorText(exportError)}`);
    } finally {
      if (mountedRef.current) setBusy('');
    }
  }, [mode, showNotice]);

  /**
   * Export the edited document through the engine (Editor.bin → x2t → Office
   * bytes) and write it back over the original workspace file. The Host does
   * the authorization and the atomic replace; this only calls it.
   */
  const saveToFile = useCallback(async (silent = false, options = {}) => {
    const manager = managerRef.current;
    if (!manager || !canSaveTarget || savingRef.current) return false;
    const force = Boolean(options && options.force);
    const saveAsCopy = Boolean(options && options.saveAsCopy);
    savingRef.current = true;
    setBusy('save');
    try {
      const exported = await withConversionLock(() => manager.exportAsBlob());
      if (!exported || !exported.blob) {
        throw new OfficeViewError('save', t('saveFailed'), 'the engine produced no document bytes');
      }
      const bytes = await exported.blob.arrayBuffer();
      const result = await saveDocumentFile(ctxRef.current, {
        sessionId: saveSessionId,
        path: savePath,
        cwd: saveCwd || undefined,
        mtimeMs: savedMtimeRef.current,
        clientId: clientIdRef.current,
        force,
        saveAsCopy,
        bytes,
      });

      if (saveAsCopy) {
        if (mountedRef.current) {
          setDirty(false);
          showNotice(t('saveAsCopyDone', { fileName: result.fileName || '' }));
        }
        return true;
      }

      // Keep preview bytes in sync so returning to preview immediately shows edits.
      const freshBuffer = bytes.slice(0);
      previewBytesRef.current = freshBuffer;
      // Remember exactly what the file now contains: the watcher's re-read is
      // recognised as our own round-trip and does not rebuild the editor.
      const savedSnapshot = new Uint8Array(freshBuffer.slice(0));
      lastSavedBytesRef.current = savedSnapshot;
      rememberSavedBytes(saveSessionId, savePath, savedSnapshot);
      markWatcherReloadExpected(saveSessionId, savePath);
      // Renderer mode: adopt the post-write version as rendered. The preview
      // then sees no external change and keeps this editor mounted.
      if (result.version !== undefined && result.version !== null && result.version !== '') {
        const version = String(result.version);
        lastRenderedVersionRef.current = version;
        try {
          rendererRef.current?.loaded?.(version);
        } catch (error) {
          console.warn('[dsh-fast-office] could not report the saved version', error);
        }
      }
      if (Number.isFinite(result.mtimeMs)) savedMtimeRef.current = result.mtimeMs;
      conflictPausedRef.current = false;
      // Our own export can emit a change event; do not let it re-schedule.
      ignoreChangesUntilRef.current = Date.now() + 800;
      if (mountedRef.current) {
        setPreviewBytes(freshBuffer);
        setDirty(false);
        setSavedOnce(true);
        setConflictState(null);
        if (!silent) showNotice(t('savedNotice'));
      }
      return true;
    } catch (saveError) {
      const code = saveError && saveError.detail ? String(saveError.detail) : '';
      const isConflict = code.includes('conflict');
      const isLocked = code.includes('locked');
      if (isConflict || isLocked) {
        conflictPausedRef.current = true;
        autoSaverRef.current?.cancel();
        if (mountedRef.current) {
          setConflictState({
            reason: isLocked ? 'locked' : 'conflict',
            message: isLocked ? t('saveLocked') : t('saveConflict'),
          });
        }
      }
      if (mountedRef.current) {
        showNotice(`${isLocked ? t('saveLocked') : isConflict ? t('saveConflict') : t('saveFailed')}: ${errorText(saveError)}`);
      }
      return false;
    } finally {
      savingRef.current = false;
      if (mountedRef.current) setBusy('');
    }
  }, [canSaveTarget, saveSessionId, savePath, saveCwd, showNotice]);

  /**
   * Load the external update the banner announced.
   *
   * This deliberately rebuilds the document the same way reopening it does:
   * the in-place `refreshFile` path was unreliable in the static SDK (the x2t
   * refresh conversion could stall or produce no output). The reload is
   * user-initiated, so a normal document open is the honest behaviour.
   */
  const applyExternalUpdate = useCallback(() => {
    const pending = externalUpdateRef.current;
    if (!pending && !conflictState) return;
    autoSaverRef.current?.cancel();
    // Any watcher expectation belongs to the old editor; the rebuild is a
    // deliberate user action, not our own save round-trip.
    clearWatcherReloadExpected(saveSessionId, savePath);
    conflictPausedRef.current = false;
    setConflictState(null);
    forceRebuildRef.current = true;
    previewBytesRef.current = null;
    setExternalUpdate(null);
    setReloadToken((value) => value + 1);
  }, [saveSessionId, savePath, conflictState]);

  const reload = useCallback(() => {
    // Renderer mode: the preview owns reload (it bumps the revision we load).
    if (rendererRef.current && typeof rendererRef.current.reload === 'function') {
      try {
        rendererRef.current.reload();
        return;
      } catch {
        /* fall through to a local retry */
      }
    }
    setReloadToken((value) => value + 1);
  }, []);

  const openExternal = useCallback(() => {
    if (!mediaUrl) return;
    try {
      window.open(mediaUrl, '_blank', 'noopener,noreferrer');
    } catch {
      /* a blocked popup is not fatal */
    }
  }, [mediaUrl]);

  const isPreviewMode = mode === 'preview' && fastPreviewCapable;
  const activePhase = isPreviewMode ? previewPhase : editorPhase;
  const activeError = isPreviewMode ? previewError : editorError;
  const loading =
    activePhase === 'idle' ||
    activePhase === 'loading' ||
    activePhase === 'opening' ||
    activePhase === 'converting' ||
    activePhase === 'rendering';
  const failed = activePhase === 'error' && Boolean(activeError);
  const ready = activePhase === 'ready';
  const canUseEditor = !isPreviewMode && editorPhase === 'ready' && Boolean(managerRef.current);
  // The host renders its own file header; without it, keep our own title row.
  const showOwnTitle = props.toolbar !== 'host';

  /**
   * The single entry point behind Cmd/Ctrl+S: explains why nothing can be
   * written when the document has no native save target, otherwise saves.
   *
   * Defined AFTER `canUseEditor`: its dependency array is evaluated during
   * render, so referencing a later `const` here is a temporal-dead-zone crash.
   */
  const requestSave = useCallback(() => {
    if (!canUseEditor || !managerRef.current || savingRef.current) return;
    if (readOnly) {
      showNotice(t('saveReadOnly'));
      return;
    }
    if (!hasSaveTarget) {
      showNotice(t('saveNoTarget'));
      return;
    }
    if (!nativeSaveable) {
      showNotice(t('saveUnsupported'));
      return;
    }
    autoSaverRef.current?.cancel();
    void saveToFile(false);
  }, [canUseEditor, readOnly, hasSaveTarget, nativeSaveable, saveToFile, showNotice]);

  /** Auto-save entry: same guards, but it reports nothing on success. */
  const autoSave = useCallback(() => {
    if (ignoreChangesUntilRef.current > Date.now()) return;
    if (conflictPausedRef.current) return;
    if (!canUseEditor || !managerRef.current || savingRef.current) return;
    if (readOnly || !hasSaveTarget || !nativeSaveable) return;
    void saveToFile(true);
  }, [canUseEditor, readOnly, hasSaveTarget, nativeSaveable, saveToFile]);

  autoSaveRef.current = autoSave;

  saveRef.current = requestSave;

  // ── Cooperative edit-lease lock & 1-minute idle auto-save/release ────────
  const stopLockTimers = useCallback(() => {
    if (idleReleaseTimerRef.current !== null) {
      clearTimeout(idleReleaseTimerRef.current);
      idleReleaseTimerRef.current = null;
    }
    if (heartbeatTimerRef.current !== null) {
      clearInterval(heartbeatTimerRef.current);
      heartbeatTimerRef.current = null;
    }
  }, []);

  const releaseOwnedLock = useCallback(
    (beacon = false) => {
      stopLockTimers();
      if (!lockOwnedRef.current || !canSaveTarget) return;
      lockOwnedRef.current = false;
      void releaseDocumentLock(ctxRef.current, {
        sessionId: saveSessionId,
        path: savePath,
        cwd: saveCwd || undefined,
        clientId: clientIdRef.current,
        beacon,
      });
    },
    [stopLockTimers, canSaveTarget, saveSessionId, savePath, saveCwd],
  );
  releaseOwnedLockRef.current = releaseOwnedLock;

  const handleIdleTimeout = useCallback(async () => {
    idleReleaseTimerRef.current = null;
    if (!mountedRef.current || modeRef.current !== 'edit') return;
    autoSaverRef.current?.cancel();
    const hadChanges = dirtyRef.current;
    if (hadChanges && canSaveTarget && !readOnlyRef.current && !conflictPausedRef.current && managerRef.current && !savingRef.current) {
      await saveToFile(true);
    }
    releaseOwnedLock(false);
    if (!mountedRef.current) return;
    if (fastPreviewCapable) {
      setMode('preview');
    } else if (managerRef.current && typeof managerRef.current.setReadOnly === 'function') {
      try {
        await managerRef.current.setReadOnly(true);
        if (mountedRef.current) setReadOnly(true);
      } catch {
        /* ignore */
      }
    }
    showNotice(hadChanges ? t('lockIdleReleased') : t('lockIdleReleasedClean'));
  }, [canSaveTarget, fastPreviewCapable, releaseOwnedLock, saveToFile, showNotice]);

  const scheduleIdleRelease = useCallback(() => {
    if (idleReleaseTimerRef.current !== null) {
      clearTimeout(idleReleaseTimerRef.current);
      idleReleaseTimerRef.current = null;
    }
    if (!canSaveTarget || modeRef.current !== 'edit') return;
    idleReleaseTimerRef.current = setTimeout(() => {
      void handleIdleTimeout();
    }, EDIT_IDLE_RELEASE_MS);
  }, [canSaveTarget, handleIdleTimeout]);

  markEditActivityRef.current = () => {
    hasEditActivityRef.current = true;
    scheduleIdleRelease();
  };

  // While in preview mode, poll lock status so the user sees live availability.
  useEffect(() => {
    if (!isPreviewMode || !canSaveTarget) return undefined;
    let cancelled = false;
    const poll = async () => {
      const res = await getDocumentLockStatus(ctxRef.current, {
        sessionId: saveSessionId,
        path: savePath,
        cwd: saveCwd || undefined,
        clientId: clientIdRef.current,
      });
      if (!cancelled && mountedRef.current && res) {
        setLockInfo(res);
      }
    };
    void poll();
    const timer = setInterval(() => void poll(), LOCK_POLL_MS);
    return () => {
      cancelled = true;
      clearInterval(timer);
    };
  }, [isPreviewMode, canSaveTarget, saveSessionId, savePath, saveCwd]);

  // While in edit mode, maintain heartbeat + 1-minute idle release timer.
  useEffect(() => {
    if (isPreviewMode || !canSaveTarget) {
      stopLockTimers();
      return undefined;
    }
    scheduleIdleRelease();
    heartbeatTimerRef.current = setInterval(async () => {
      if (!lockOwnedRef.current) return;
      const activity = hasEditActivityRef.current;
      hasEditActivityRef.current = false;
      const res = await heartbeatDocumentLock(ctxRef.current, {
        sessionId: saveSessionId,
        path: savePath,
        cwd: saveCwd || undefined,
        clientId: clientIdRef.current,
        activity,
      });
      if (res && res.owned === false && mountedRef.current) {
        lockOwnedRef.current = false;
        conflictPausedRef.current = true;
        autoSaverRef.current?.cancel();
        stopLockTimers();
        setLockInfo(res);
        setConflictState({ reason: 'locked', message: t('lockLostNotice') });
        showNotice(t('lockLostNotice'));
      }
    }, LOCK_HEARTBEAT_MS);
    return () => {
      stopLockTimers();
    };
  }, [isPreviewMode, canSaveTarget, saveSessionId, savePath, saveCwd, scheduleIdleRelease, stopLockTimers, showNotice]);

  // Release lock cleanly on page unload or component unmount.
  useEffect(() => {
    const onUnload = () => releaseOwnedLock(true);
    if (typeof window !== 'undefined') {
      window.addEventListener('pagehide', onUnload);
      window.addEventListener('beforeunload', onUnload);
    }
    return () => {
      if (typeof window !== 'undefined') {
        window.removeEventListener('pagehide', onUnload);
        window.removeEventListener('beforeunload', onUnload);
      }
      releaseOwnedLock(true);
    };
  }, [releaseOwnedLock]);

  const handlePreviewReady = useCallback(() => {
    prewarmDisposeRef.current?.();
    prewarmDisposeRef.current = prewarmSdkForKind(ctxRef.current, kind, {
      bytes: previewBytesRef.current,
      fileName: fileNameRef.current,
    });
    // Start booting the real OnlyOffice editor in the hidden full-size layer
    // right after preview settles, so clicking "Edit" switches almost instantly.
    if (bgBootTimerRef.current !== null) clearTimeout(bgBootTimerRef.current);
    bgBootTimerRef.current = setTimeout(() => {
      bgBootTimerRef.current = null;
      prewarmDisposeRef.current?.();
      prewarmDisposeRef.current = null;
      if (mountedRef.current) setEditorRequested(true);
    }, 250);
  }, [kind]);

  const handlePreviewFallback = useCallback(async () => {
    if (!mountedRef.current) return;
    if (canSaveTarget && !lockOwnedRef.current) {
      const res = await acquireDocumentLock(ctxRef.current, {
        sessionId: saveSessionId,
        path: savePath,
        cwd: saveCwd || undefined,
        clientId: clientIdRef.current,
      });
      if (!mountedRef.current) return;
      if (res) {
        setLockInfo(res);
        if (res.acquired) {
          lockOwnedRef.current = true;
        } else {
          setReadOnly(true);
          showNotice(t('lockBusyNotice'));
        }
      }
    }
    setEditorRequested(true);
    setMode('edit');
  }, [canSaveTarget, saveSessionId, savePath, saveCwd, showNotice]);

  const enterEditMode = useCallback(async () => {
    if (canSaveTarget) {
      const res = await acquireDocumentLock(ctxRef.current, {
        sessionId: saveSessionId,
        path: savePath,
        cwd: saveCwd || undefined,
        clientId: clientIdRef.current,
      });
      if (!mountedRef.current) return;
      if (res) {
        setLockInfo(res);
        if (!res.acquired) {
          showNotice(t('lockBusyNotice'));
          return;
        }
        lockOwnedRef.current = true;
      }
    }

    conflictPausedRef.current = false;
    setConflictState(null);
    if (bgBootTimerRef.current !== null) {
      clearTimeout(bgBootTimerRef.current);
      bgBootTimerRef.current = null;
    }
    prewarmDisposeRef.current?.();
    prewarmDisposeRef.current = null;
    if (externalUpdateRef.current) {
      clearWatcherReloadExpected(saveSessionId, savePath);
      forceRebuildRef.current = true;
      previewBytesRef.current = null;
      setExternalUpdate(null);
      setReloadToken((v) => v + 1);
    }
    setMode('edit');
    setEditorRequested(true);
    if (editorPhaseRef.current === 'error') {
      setEditorRetryToken((v) => v + 1);
    } else if (editorPhaseRef.current === 'ready') {
      // Nudge the pre-mounted editor canvas to refresh at exact visible viewport size.
      requestAnimationFrame(() => {
        try {
          const wrapper = document.querySelector(`[data-onlyoffice-container-id="${containerId}"]`);
          const frame = wrapper?.querySelector('iframe');
          frame?.contentWindow?.dispatchEvent?.(new Event('resize'));
          frame?.contentWindow?.focus?.();
        } catch {
          /* ignore */
        }
      });
    }
  }, [containerId, canSaveTarget, saveSessionId, savePath, saveCwd, showNotice]);

  const returnToPreview = useCallback(async () => {
    if (!fastPreviewCapable) return;
    autoSaverRef.current?.cancel();
    if (dirtyRef.current && canSaveTarget && !readOnlyRef.current && !conflictPausedRef.current && managerRef.current && !savingRef.current) {
      await saveToFile(true);
    }
    releaseOwnedLock(false);
    if (mountedRef.current) setMode('preview');
  }, [fastPreviewCapable, canSaveTarget, saveToFile, releaseOwnedLock]);

  const loadingLabel =
    activePhase === 'opening'
      ? t('openingDocument')
      : activePhase === 'converting'
        ? t('converting')
        : activePhase === 'rendering'
          ? t('rendering')
          : t('loadingEngine');

  useEffect(() => {
    if (!isFullscreen) return undefined;
    const onKeyDown = (e) => {
      if (e.key === 'Escape') setIsFullscreen(false);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [isFullscreen]);

  const lockedByOther = Boolean(lockInfo && lockInfo.locked && !lockInfo.owned);

  return (
    <div
      className="dshoo-root"
      data-fullscreen={isFullscreen ? 'true' : undefined}
      title={canSaveTarget ? `${fileName} — ${saveShortcutLabel()} ${t('save')}` : fileName}
      onKeyDown={interceptSaveKey}
    >
      <div className="dshoo-toolbar" role="toolbar" aria-label="OnlyOffice">
        {showOwnTitle ? (
          <span className="dshoo-title" title={fileName}>
            {fileName}
          </span>
        ) : null}
        <span className="dshoo-badge">
          {isPreviewMode
            ? t('previewMode')
            : busy === 'save'
              ? t('saving')
              : dirty
                ? t('unsaved')
                : savedOnce
                  ? t('savedShort')
                  : readOnly
                    ? t('readOnly')
                    : t('editable')}
        </span>
        {!isPreviewMode ? (
          <span className="dshoo-hint-inline" title={t('saveHint')}>
            {saveShortcutLabel()} {t('save')}
          </span>
        ) : null}
        <span className="dshoo-spacer" />
        {isPreviewMode ? (
          <button
            type="button"
            className="dshoo-btn dshoo-btn-primary"
            disabled={!ready || busy !== ''}
            data-locked={lockedByOther ? 'true' : undefined}
            onClick={() => void enterEditMode()}
            title={lockedByOther ? t('lockBusyNotice') : t('editDocument')}
          >
            {t('editDocument')}
          </button>
        ) : (
          <>
            {canSaveTarget ? (
              <button
                type="button"
                className="dshoo-btn dshoo-btn-primary"
                disabled={!canUseEditor || readOnly || busy !== ''}
                onClick={requestSave}
                title={`${t('saveHint')} (${saveShortcutLabel()})`}
              >
                {busy === 'save' ? t('saving') : t('save')}
              </button>
            ) : null}
            {fastPreviewCapable ? (
              <button
                type="button"
                className="dshoo-btn"
                disabled={busy !== ''}
                onClick={() => void returnToPreview()}
                title={t('backToPreview')}
              >
                {t('backToPreview')}
              </button>
            ) : null}
            <button
              type="button"
              className="dshoo-btn"
              aria-pressed={readOnly}
              title={t('toggleReadOnly')}
              disabled={!canUseEditor || busy !== ''}
              onClick={toggleReadOnly}
            >
              {readOnly ? t('readOnly') : t('editable')}
            </button>
          </>
        )}
        <button
          type="button"
          className="dshoo-btn"
          disabled={(!isPreviewMode && !canUseEditor) || (isPreviewMode && !previewBytes) || busy !== ''}
          onClick={exportDocument}
          title={t('export')}
        >
          {busy === 'export' ? t('exporting') : t('export')}
        </button>
        <button
          type="button"
          className="dshoo-btn"
          aria-pressed={isFullscreen}
          onClick={() => setIsFullscreen((v) => !v)}
          title={isFullscreen ? t('exitFullscreen') : t('fullscreen')}
        >
          {isFullscreen ? t('exitFullscreen') : t('fullscreen')}
        </button>
      </div>

      {lockedByOther && (isPreviewMode || readOnly) ? (
        <div className="dshoo-lock-banner" role="status" data-testid="dsh-edit-lock-banner">
          <span className="dshoo-lock-banner-dot" aria-hidden="true" />
          <span>{t('lockOtherEditing')}</span>
        </div>
      ) : null}

      {conflictState ? (
        <div className="dshoo-notice dshoo-notice-action" role="alert">
          <span>{conflictState.message}</span>
          <button
            type="button"
            className="dshoo-btn dshoo-btn-primary"
            onClick={() => void saveToFile(false, { saveAsCopy: true })}
            disabled={busy !== ''}
          >
            {t('saveAsCopy')}
          </button>
          <button type="button" className="dshoo-btn" onClick={applyExternalUpdate} disabled={busy !== ''}>
            {t('externalReload')}
          </button>
          {conflictState.reason !== 'locked' ? (
            <button
              type="button"
              className="dshoo-btn"
              onClick={() => void saveToFile(false, { force: true })}
              disabled={busy !== ''}
            >
              {t('forceOverwrite')}
            </button>
          ) : null}
        </div>
      ) : null}

      {externalUpdate && !conflictState ? (
        <div className="dshoo-notice dshoo-notice-action" role="status">
          <span>{t('externalChanged')}</span>
          <button type="button" className="dshoo-btn" onClick={applyExternalUpdate} disabled={busy !== ''}>
            {t('externalReload')}
          </button>
        </div>
      ) : null}

      {notice ? (
        <div className="dshoo-notice" role="status">
          <span>{notice}</span>
          <button type="button" onClick={() => setNotice('')} title={t('dismiss')}>
            ×
          </button>
        </div>
      ) : null}

      <div className="dshoo-stage">
        {isPreviewMode ? (
          <div className="dshoo-preview-layer">
            <FastPreview
              kind={kind}
              bytes={previewBytes}
              pptxStream={pptxStream}
              onReady={handlePreviewReady}
              onFallback={handlePreviewFallback}
            />
          </div>
        ) : null}

        <div
          key={`${targetDocKey}\0${reloadToken}\0${editorRetryToken}`}
          className={`onlyoffice-container dshoo-frame${isPreviewMode ? ' dshoo-frame-hidden' : ''}`}
          data-onlyoffice-container-id={containerId}
          aria-hidden={isPreviewMode ? 'true' : undefined}
        >
          <div id={containerId} style={{ position: 'absolute', top: 0, right: 0, bottom: 0, left: 0 }} />
        </div>

        {loading ? (
          <div className="dshoo-state" role="status">
            <div className="dshoo-spinner" aria-hidden="true" />
            <div className="dshoo-state-title">{loadingLabel}</div>
            {slowHint ? <div className="dshoo-hint">{t('slowHint')}</div> : null}
          </div>
        ) : null}

        {failed ? (
          <div className="dshoo-state" role="alert">
            <div className="dshoo-state-title" data-tone="error">
              {t('loadFailed')}
            </div>
            <div className="dshoo-hint">{stageMessage(activeError.stage, activeError.message)}</div>
            {activeError.detail ? <pre className="dshoo-detail">{activeError.detail}</pre> : null}
            <div className="dshoo-hint">{stageHint(activeError.stage)}</div>
            <div className="dshoo-state-actions">
              <button type="button" className="dshoo-btn" onClick={reload}>
                {t('retry')}
              </button>
              <button type="button" className="dshoo-btn" onClick={openExternal} disabled={!mediaUrl}>
                {t('openExternal')}
              </button>
            </div>
          </div>
        ) : null}
      </div>
    </div>
  );
}
