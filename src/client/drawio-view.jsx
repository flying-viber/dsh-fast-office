// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Offline Draw.io (.drawio / .dio) viewer & editor.
 *
 * - Default: lightweight read-only offline Draw.io canvas (`chrome=0&nav=1`)
 *   served from bundled pre-compressed `sdk/drawio/`.
 * - Edit mode: full offline Draw.io editor (`embed=1&proto=json&libraries=1`)
 *   with debounced auto-save, manual Save, export (PNG/SVG/XML), and seamless
 *   Return to Preview.
 */

import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ensureSdkReady,
  isAutoSaveEnabled,
  readDocumentFile,
  resolveHostUrl,
  saveDocumentFile,
} from './sdk.js';
import { getLang, subscribeLang, t } from './i18n.js';
import { isSaveShortcut } from './shortcut.js';
import { isHostDark, subscribeHostTheme } from './theme.js';
import { isSaveErrorCode, useEditLock } from './use-edit-lock.js';

const AUTOSAVE_DELAY_MS = 1500;
const EMPTY_DIAGRAM_XML = '<mxfile><diagram name="Page-1"><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/></root></mxGraphModel></diagram></mxfile>';

function baseName(filePath) {
  const parts = String(filePath || '').split(/[\\/]/);
  return parts[parts.length - 1] || 'diagram.drawio';
}

function triggerDownload(filename, data, mimeType) {
  let url;
  if (typeof data === 'string' && data.startsWith('data:')) {
    url = data;
  } else {
    const blob = new Blob([data], { type: mimeType });
    url = URL.createObjectURL(blob);
  }
  try {
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    document.body.appendChild(a);
    a.click();
    a.remove();
  } finally {
    if (!String(data).startsWith('data:')) {
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    }
  }
}

function parseMediaUrlParams(mediaUrl) {
  if (!mediaUrl || typeof mediaUrl !== 'string') return {};
  try {
    const u = new URL(mediaUrl, typeof window !== 'undefined' ? window.location.href : 'http://dsh.internal');
    return {
      sessionId: u.searchParams.get('sessionId') || '',
      path: u.searchParams.get('path') || '',
      cwd: u.searchParams.get('cwd') || '',
    };
  } catch {
    return {};
  }
}

export function DrawioView({
  ctx,
  mediaUrl,
  path: filePath,
  sourcePath,
  sessionId,
  cwd,
  scope,
  title: titleProp,
  renderer,
  text: initialTextProp,
}) {
  const [lang, setLang] = useState(getLang);
  const [dark, setDark] = useState(isHostDark);
  useEffect(() => subscribeLang(setLang), []);
  useEffect(() => subscribeHostTheme(setDark), []);

  const ownerScope = scope || {};
  const urlParams = useMemo(() => parseMediaUrlParams(mediaUrl), [mediaUrl]);
  const saveSessionId = sessionId || ownerScope.sessionId || urlParams.sessionId || '';
  const saveCwd = cwd || ownerScope.cwd || urlParams.cwd || '';
  const fileName = titleProp || baseName(filePath);
  const saveTargetPath = sourcePath || filePath || urlParams.path || '';
  const canSave = Boolean(saveSessionId && saveTargetPath);

  const [mode, setMode] = useState('preview'); // 'preview' | 'edit'
  const [loading, setLoading] = useState(true);
  const [frameReady, setFrameReady] = useState(false);
  const [error, setError] = useState(null);
  const [dirty, setDirty] = useState(false);
  const [saving, setSaving] = useState(false);
  const [savedAt, setSavedAt] = useState(null);
  const [notice, setNotice] = useState(null);
  const [reloadTick, setReloadTick] = useState(0);
  const [drawioAvailable, setDrawioAvailable] = useState(true);

  const iframeRef = useRef(null);
  const xmlRef = useRef(EMPTY_DIAGRAM_XML);
  const savedXmlRef = useRef(EMPTY_DIAGRAM_XML);
  const mtimeMsRef = useRef(undefined);
  const autoSaveTimerRef = useRef(null);
  const exportFormatRef = useRef(null);

  // Load diagram XML from host.
  useEffect(() => {
    let cancelled = false;
    const ac = new AbortController();
    setLoading(true);
    setFrameReady(false);
    setError(null);
    setNotice(null);

    (async () => {
      try {
        const sdk = await ensureSdkReady(ctx).catch(() => null);
        if (sdk && sdk.status && sdk.status.drawioAvailable === false) {
          setDrawioAvailable(false);
          setLoading(false);
          setError(t('drawioUnavailable'));
          return;
        }
        setDrawioAvailable(true);
        let bytes;
        let version;
        if (renderer && typeof renderer.load === 'function') {
          const loaded = await renderer.load(ac.signal);
          bytes = loaded.bytes;
          version = loaded.version;
        } else if (mediaUrl) {
          const resp = await fetch(mediaUrl, { credentials: 'same-origin', signal: ac.signal });
          if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
          bytes = await resp.arrayBuffer();
        } else if (typeof initialTextProp === 'string') {
          bytes = new TextEncoder().encode(initialTextProp).buffer;
        } else {
          throw new Error(t('errorNoMedia'));
        }
        if (cancelled) return;
        const text = new TextDecoder('utf-8').decode(bytes).trim() || EMPTY_DIAGRAM_XML;
        xmlRef.current = text;
        savedXmlRef.current = text;
        mtimeMsRef.current = undefined;
        setDirty(false);
        setLoading(false);
        renderer?.loaded?.(version);
      } catch (err) {
        if (cancelled || err?.name === 'AbortError') return;
        setLoading(false);
        setError(err?.message || String(err));
        renderer?.failed?.(err);
      }
    })();

    return () => {
      cancelled = true;
      ac.abort();
    };
  }, [ctx, mediaUrl, renderer, reloadTick]);

  const postToFrame = useCallback((msg) => {
    try {
      iframeRef.current?.contentWindow?.postMessage(JSON.stringify(msg), '*');
    } catch {
      /* ignore */
    }
  }, []);

  const persistXml = useCallback(
    async (xmlText) => {
      if (!canSave) return false;
      clearTimeout(autoSaveTimerRef.current);
      setSaving(true);
      setNotice(null);
      try {
        const bytes = new TextEncoder().encode(xmlText);
        const result = await saveDocumentFile(ctx, {
          sessionId: saveSessionId,
          path: saveTargetPath,
          cwd: saveCwd || undefined,
          bytes,
          mtimeMs: mtimeMsRef.current,
          clientId: clientIdRef.current,
        });
        if (result && typeof result.mtimeMs === 'number') {
          mtimeMsRef.current = result.mtimeMs;
        }
        if (result && result.version) {
          renderer?.loaded?.(result.version);
        }
        xmlRef.current = xmlText;
        savedXmlRef.current = xmlText;
        setDirty(false);
        setSavedAt(Date.now());
        postToFrame({ action: 'status', message: t('savedShort'), modified: false });
        return true;
      } catch (err) {
        if (isSaveErrorCode(err, 'locked')) {
          setNotice(t('saveLocked'));
        } else if (isSaveErrorCode(err, 'conflict')) {
          setNotice(t('saveConflict'));
        } else {
          setNotice(`${t('saveFailed')}: ${err?.message || err}`);
        }
        return false;
      } finally {
        setSaving(false);
      }
    },
    [canSave, ctx, saveSessionId, saveCwd, saveTargetPath, renderer, postToFrame],
  );

  const dirtyRef = useRef(false);
  dirtyRef.current = dirty;
  const persistXmlRef = useRef(persistXml);
  persistXmlRef.current = persistXml;
  const releaseLockRef = useRef(() => {});
  const clientIdRef = useRef('');

  const {
    clientId,
    lockedByOther,
    acquireLock,
    releaseLock,
    markActivity,
  } = useEditLock({
    ctx,
    sessionId: saveSessionId,
    path: saveTargetPath,
    cwd: saveCwd || undefined,
    enabled: canSave,
    isEditing: mode === 'edit',
    onIdleTimeout: async () => {
      clearTimeout(autoSaveTimerRef.current);
      const hadChanges = dirtyRef.current;
      if (hadChanges && canSave) {
        await persistXmlRef.current(xmlRef.current);
      }
      releaseLockRef.current(false);
      setFrameReady(false);
      setMode('preview');
      setNotice(hadChanges ? t('lockIdleReleased') : t('lockIdleReleasedClean'));
    },
    onLockLost: () => {
      clearTimeout(autoSaveTimerRef.current);
      setFrameReady(false);
      setMode('preview');
      setNotice(t('lockLostNotice'));
    },
  });
  clientIdRef.current = clientId;
  releaseLockRef.current = releaseLock;

  // Listen for Draw.io embed protocol messages.
  useEffect(() => {
    const onMessage = (event) => {
      if (!iframeRef.current || event.source !== iframeRef.current.contentWindow) return;
      let msg;
      try {
        msg = typeof event.data === 'string' ? JSON.parse(event.data) : event.data;
      } catch {
        return;
      }
      if (!msg || typeof msg !== 'object') return;

      if (msg.event === 'init') {
        setFrameReady(true);
        postToFrame({
          action: 'load',
          xml: xmlRef.current,
          autosave: mode === 'edit' ? 1 : 0,
        });
      } else if (msg.event === 'autosave' && typeof msg.xml === 'string') {
        const changed = msg.xml !== xmlRef.current;
        xmlRef.current = msg.xml;
        const isDirty = msg.xml !== savedXmlRef.current;
        setDirty(isDirty);
        if (mode === 'edit' && (changed || isDirty)) {
          markActivity();
        }
        if (mode === 'edit' && isDirty && canSave && isAutoSaveEnabled()) {
          clearTimeout(autoSaveTimerRef.current);
          autoSaveTimerRef.current = setTimeout(() => {
            void persistXml(xmlRef.current);
          }, AUTOSAVE_DELAY_MS);
        }
      } else if (msg.event === 'save' && typeof msg.xml === 'string') {
        xmlRef.current = msg.xml;
        void persistXml(msg.xml);
      } else if (msg.event === 'export' && typeof msg.data === 'string') {
        const fmt = exportFormatRef.current || msg.format || 'png';
        exportFormatRef.current = null;
        const stem = fileName.replace(/\.(drawio|dio|xml)$/i, '');
        if (fmt === 'svg') {
          triggerDownload(`${stem}.svg`, msg.data, 'image/svg+xml');
        } else if (fmt === 'png') {
          triggerDownload(`${stem}.png`, msg.data, 'image/png');
        }
      }
    };

    window.addEventListener('message', onMessage);
    return () => {
      window.removeEventListener('message', onMessage);
      clearTimeout(autoSaveTimerRef.current);
    };
  }, [mode, canSave, persistXml, postToFrame, fileName, markActivity]);

  const handleManualSave = useCallback(() => {
    void persistXml(xmlRef.current);
  }, [persistXml]);

  // Cmd/Ctrl+S shortcut in edit mode.
  useEffect(() => {
    if (mode !== 'edit' || !canSave) return undefined;
    const onKeyDown = (event) => {
      if (isSaveShortcut(event)) {
        event.preventDefault();
        void persistXml(xmlRef.current);
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [mode, canSave, persistXml]);

  const handleReturnToPreview = useCallback(async () => {
    clearTimeout(autoSaveTimerRef.current);
    if (dirty && canSave) {
      await persistXml(xmlRef.current);
    }
    releaseLock(false);
    setFrameReady(false);
    setMode('preview');
  }, [dirty, canSave, persistXml, releaseLock]);

  const handleEnterEdit = useCallback(async () => {
    if (canSave) {
      const res = await acquireLock();
      if (!res) return;
      if (!res.acquired) {
        setNotice(t('lockBusyNotice'));
        return;
      }
      try {
        const latest = await readDocumentFile(ctx, {
          sessionId: saveSessionId,
          path: saveTargetPath,
          cwd: saveCwd || undefined,
        });
        if (latest && latest.bytes) {
          const text = new TextDecoder('utf-8').decode(latest.bytes).trim() || EMPTY_DIAGRAM_XML;
          xmlRef.current = text;
          savedXmlRef.current = text;
          mtimeMsRef.current = latest.mtimeMs;
          setDirty(false);
          if (latest.version) renderer?.loaded?.(latest.version);
        }
      } catch {
        /* keep already loaded diagram if refresh fails */
      }
    }
    setNotice(null);
    setFrameReady(false);
    setMode('edit');
  }, [canSave, acquireLock, ctx, saveSessionId, saveTargetPath, saveCwd, renderer]);

  const handleExport = useCallback(
    (format) => {
      if (format === 'xml') {
        triggerDownload(fileName, xmlRef.current, 'application/xml; charset=utf-8');
        return;
      }
      exportFormatRef.current = format;
      postToFrame({ action: 'export', format });
    },
    [fileName, postToFrame],
  );

  const drawioLang = lang === 'zh' ? 'zh' : 'en';
  const darkFlag = dark ? '1' : '0';
  const iframeSrc = !loading && !error && drawioAvailable
    ? resolveHostUrl(
        ctx,
        mode === 'preview'
          ? `dsh-fast-office/drawio/index.html?embed=1&proto=json&chrome=0&nav=1&noSaveBtn=1&noExitBtn=1&spin=1&math=0&offline=1&local=1&sync=manual&plugins=0&splash=0&dark=${darkFlag}&lang=${drawioLang}`
          : `dsh-fast-office/drawio/index.html?embed=1&proto=json&spin=1&libraries=1&noSaveBtn=0&saveAndExit=0&noExitBtn=1&math=0&offline=1&local=1&sync=manual&plugins=0&splash=0&dark=${darkFlag}&lang=${drawioLang}`,
      )
    : '';

  return (
    <div className="dshoo-root">
      <div className="dshoo-toolbar">
        <span className="dshoo-title" title={filePath || fileName}>{fileName}</span>
        <span className="dshoo-badge">{mode === 'preview' ? t('previewMode') : t('editable')}</span>
        {mode === 'edit' && canSave && (saving || dirty || savedAt) ? (
          <span className="dshoo-badge">
            {saving ? t('saving') : dirty ? t('unsaved') : t('savedShort')}
          </span>
        ) : null}
        <span className="dshoo-spacer" />

        {mode === 'preview' ? (
          <>
            <button
              type="button"
              className="dshoo-btn dshoo-btn-primary"
              disabled={loading || Boolean(error)}
              data-locked={lockedByOther ? 'true' : undefined}
              title={lockedByOther ? t('lockBusyNotice') : t('drawioEdit')}
              onClick={() => void handleEnterEdit()}
            >
              {t('drawioEdit')}
            </button>
            <button type="button" className="dshoo-btn" disabled={!frameReady} onClick={() => handleExport('svg')}>
              SVG
            </button>
            <button type="button" className="dshoo-btn" disabled={!frameReady} onClick={() => handleExport('png')}>
              PNG
            </button>
          </>
        ) : (
          <>
            {canSave ? (
              <button
                type="button"
                className="dshoo-btn dshoo-btn-primary"
                disabled={saving || !dirty}
                onClick={handleManualSave}
              >
                {saving ? t('saving') : t('save')}
              </button>
            ) : null}
            <button type="button" className="dshoo-btn" disabled={!frameReady} onClick={() => handleExport('png')}>
              PNG
            </button>
            <button type="button" className="dshoo-btn" disabled={!frameReady} onClick={() => handleExport('svg')}>
              SVG
            </button>
            <button type="button" className="dshoo-btn" onClick={() => handleExport('xml')}>
              XML
            </button>
            <button type="button" className="dshoo-btn" onClick={() => void handleReturnToPreview()}>
              {t('backToPreview')}
            </button>
          </>
        )}
      </div>

      {mode === 'preview' && lockedByOther ? (
        <div className="dshoo-lock-banner" role="status" data-testid="dsh-edit-lock-banner">
          <span className="dshoo-lock-banner-dot" aria-hidden="true" />
          <span>{t('lockOtherEditing')}</span>
        </div>
      ) : null}

      {notice ? (
        <div className="dshoo-notice">
          <span>{notice}</span>
          <button type="button" onClick={() => setNotice(null)}>{t('dismiss')}</button>
        </div>
      ) : null}

      <div className="dshoo-stage">
        {loading ? (
          <div className="dshoo-state">
            <div className="dshoo-spinner" />
            <div className="dshoo-state-title">{t('openingDocument')}</div>
          </div>
        ) : error ? (
          <div className="dshoo-state">
            <div className="dshoo-state-title" data-tone="error">{t('loadFailed')}</div>
            <div className="dshoo-detail">{error}</div>
            <button type="button" className="dshoo-btn dshoo-btn-primary" onClick={() => setReloadTick((v) => v + 1)}>
              {t('retry')}
            </button>
          </div>
        ) : (
          <>
            {!frameReady ? (
              <div className="dshoo-state">
                <div className="dshoo-spinner" />
                <div className="dshoo-state-title">{t('drawioLoading')}</div>
              </div>
            ) : null}
            <iframe
              key={mode}
              ref={iframeRef}
              className="dshfo-drawio-frame"
              src={iframeSrc}
              title={fileName}
            />
          </>
        )}
      </div>
    </div>
  );
}
