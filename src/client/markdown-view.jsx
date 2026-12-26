// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Markdown (.md / .markdown) fast preview + split-view live editor.
 *
 * - Default: sub-100ms GFM preview with clickable TOC and workspace-relative
 *   image resolution via `/dsh-fast-office/asset`.
 * - Edit mode: split view (source left + live preview right) with formatting
 *   toolbar, source-only toggle, 1.5s auto-save, Cmd/Ctrl+S, and export.
 */

import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Marked } from 'marked';
import {
  ensureSdkReady,
  isAutoSaveEnabled,
  readDocumentFile,
  resolveHostUrl,
  saveDocumentFile,
} from './sdk.js';
import { getLang, subscribeLang, t } from './i18n.js';
import { isSaveShortcut } from './shortcut.js';
import { isSaveErrorCode, useEditLock } from './use-edit-lock.js';

const AUTOSAVE_DELAY_MS = 1500;

function baseName(filePath) {
  const parts = String(filePath || '').split(/[\\/]/);
  return parts[parts.length - 1] || 'document.md';
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function isRelativeUrl(href) {
  if (!href || typeof href !== 'string') return false;
  const trimmed = href.trim();
  if (!trimmed) return false;
  if (/^(?:[a-z][a-z0-9+.-]*:|\/\/|#)/i.test(trimmed)) return false;
  return true;
}

function sanitizeHtml(html) {
  return String(html || '')
    .replace(/<script\b[^<]*(?:(?!<\/script>)<[^<]*)*<\/script>/gi, '')
    .replace(/<iframe\b[^<]*(?:(?!<\/iframe>)<[^<]*)*<\/iframe>/gi, '')
    .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/(href|src)\s*=\s*(['"])\s*javascript:[^'"]*\2/gi, '$1=$2#$2');
}

function renderMarkdown(source, resolveAsset) {
  const headings = [];
  const parser = new Marked({ gfm: true, breaks: false });

  parser.use({
    renderer: {
      heading({ tokens, depth }) {
        const text = this.parser.parseInline(tokens);
        const plain = text.replace(/<[^>]+>/g, '').trim();
        const id = `dshfo-h-${headings.length}`;
        headings.push({ id, depth, text: plain });
        return `<h${depth} id="${id}">${text}</h${depth}>\n`;
      },
      image({ href, title, text }) {
        let src = href || '';
        if (isRelativeUrl(src) && typeof resolveAsset === 'function') {
          src = resolveAsset(src);
        }
        const safeSrc = escapeHtml(src);
        const safeAlt = escapeHtml(text || '');
        const titleAttr = title ? ` title="${escapeHtml(title)}"` : '';
        return `<img src="${safeSrc}" alt="${safeAlt}"${titleAttr} loading="lazy" />`;
      },
      link({ href, title, tokens }) {
        const text = this.parser.parseInline(tokens);
        const rawHref = String(href || '');
        if (/^\s*javascript:/i.test(rawHref)) return text;
        const safeHref = escapeHtml(rawHref);
        const titleAttr = title ? ` title="${escapeHtml(title)}"` : '';
        const external = /^https?:\/\//i.test(rawHref) ? ' target="_blank" rel="noopener noreferrer"' : '';
        return `<a href="${safeHref}"${titleAttr}${external}>${text}</a>`;
      },
    },
  });

  const rawHtml = parser.parse(String(source || ''));
  return { html: sanitizeHtml(rawHtml), headings };
}

function triggerDownload(filename, content, mimeType) {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  try {
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    document.body.appendChild(a);
    a.click();
    a.remove();
  } finally {
    setTimeout(() => URL.revokeObjectURL(url), 1000);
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

export function MarkdownView({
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
  const [, setLang] = useState(getLang);
  useEffect(() => subscribeLang(setLang), []);

  const ownerScope = scope || {};
  const urlParams = useMemo(() => parseMediaUrlParams(mediaUrl), [mediaUrl]);
  const saveSessionId = sessionId || ownerScope.sessionId || urlParams.sessionId || '';
  const saveCwd = cwd || ownerScope.cwd || urlParams.cwd || '';
  const fileName = titleProp || baseName(filePath);
  const saveTargetPath = sourcePath || filePath || urlParams.path || '';
  const canSave = Boolean(saveSessionId && saveTargetPath);

  const [mode, setMode] = useState('preview'); // 'preview' | 'edit'
  const [editLayout, setEditLayout] = useState('split'); // 'split' | 'source'
  const [showToc, setShowToc] = useState(false);

  const [loading, setLoading] = useState(true);
  const [error, setError] = useState(null);
  const [content, setContent] = useState('');
  const [savedContent, setSavedContent] = useState('');
  const [saving, setSaving] = useState(false);
  const [savedAt, setSavedAt] = useState(null);
  const [notice, setNotice] = useState(null);
  const [reloadTick, setReloadTick] = useState(0);

  const mtimeMsRef = useRef(undefined);
  const textareaRef = useRef(null);
  const previewRef = useRef(null);
  const autoSaveTimerRef = useRef(null);
  const contentRef = useRef('');
  contentRef.current = content;
  const dirtyRef = useRef(false);
  const saveRef = useRef(async () => false);
  const releaseLockRef = useRef(() => {});
  const clientIdRef = useRef('');

  const dirty = content !== savedContent;
  dirtyRef.current = dirty;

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
        await saveRef.current();
      }
      releaseLockRef.current(false);
      setMode('preview');
      setNotice(hadChanges ? t('lockIdleReleased') : t('lockIdleReleasedClean'));
    },
    onLockLost: () => {
      clearTimeout(autoSaveTimerRef.current);
      setMode('preview');
      setNotice(t('lockLostNotice'));
    },
  });
  clientIdRef.current = clientId;
  releaseLockRef.current = releaseLock;

  const resolveAsset = useCallback(
    (rel) => {
      if (!saveSessionId || !saveTargetPath) return rel;
      const params = new URLSearchParams({
        sessionId: saveSessionId,
        basePath: saveTargetPath,
        rel,
      });
      if (saveCwd) params.set('cwd', saveCwd);
      return resolveHostUrl(ctx, `dsh-fast-office/asset?${params.toString()}`);
    },
    [ctx, saveSessionId, saveCwd, saveTargetPath],
  );

  // Load document text.
  useEffect(() => {
    let cancelled = false;
    const ac = new AbortController();
    setLoading(true);
    setError(null);
    setNotice(null);

    (async () => {
      try {
        await ensureSdkReady(ctx).catch(() => {});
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
        const text = new TextDecoder('utf-8').decode(bytes);
        setContent(text);
        setSavedContent(text);
        mtimeMsRef.current = undefined;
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

  const rendered = useMemo(() => renderMarkdown(content, resolveAsset), [content, resolveAsset]);

  const handleSave = useCallback(async () => {
    if (!canSave || saving) return false;
    clearTimeout(autoSaveTimerRef.current);
    setSaving(true);
    setNotice(null);
    try {
      const textToSave = contentRef.current;
      const bytes = new TextEncoder().encode(textToSave);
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
      setSavedContent(textToSave);
      setSavedAt(Date.now());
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
  }, [canSave, saving, ctx, saveSessionId, saveCwd, saveTargetPath, renderer]);
  saveRef.current = handleSave;

  // Debounced auto-save in edit mode.
  useEffect(() => {
    if (mode !== 'edit' || !dirty || !canSave || !isAutoSaveEnabled()) return undefined;
    clearTimeout(autoSaveTimerRef.current);
    autoSaveTimerRef.current = setTimeout(() => {
      void handleSave();
    }, AUTOSAVE_DELAY_MS);
    return () => clearTimeout(autoSaveTimerRef.current);
  }, [mode, dirty, content, canSave, handleSave]);

  // Cmd/Ctrl+S shortcut in edit mode.
  useEffect(() => {
    if (mode !== 'edit') return undefined;
    const onKeyDown = (event) => {
      if (isSaveShortcut(event)) {
        event.preventDefault();
        void handleSave();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [mode, handleSave]);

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
          const text = new TextDecoder('utf-8').decode(latest.bytes);
          setContent(text);
          setSavedContent(text);
          mtimeMsRef.current = latest.mtimeMs;
          if (latest.version) renderer?.loaded?.(latest.version);
        }
      } catch {
        /* keep already loaded content if refresh fails */
      }
    }
    setNotice(null);
    setMode('edit');
  }, [canSave, acquireLock, ctx, saveSessionId, saveTargetPath, saveCwd, renderer]);

  const handleReturnToPreview = useCallback(async () => {
    clearTimeout(autoSaveTimerRef.current);
    if (dirty && canSave) {
      await handleSave();
    }
    releaseLock(false);
    setMode('preview');
  }, [dirty, canSave, handleSave, releaseLock]);

  const applyFormat = useCallback((before, after = '', placeholder = '') => {
    const el = textareaRef.current;
    if (!el) return;
    const start = el.selectionStart;
    const end = el.selectionEnd;
    const value = contentRef.current;
    const selected = value.slice(start, end) || placeholder;
    const next = value.slice(0, start) + before + selected + after + value.slice(end);
    setContent(next);
    markActivity();
    requestAnimationFrame(() => {
      el.focus();
      const cursorStart = start + before.length;
      el.setSelectionRange(cursorStart, cursorStart + selected.length);
    });
  }, [markActivity]);

  const scrollToHeading = useCallback((id) => {
    const root = previewRef.current;
    if (!root) return;
    const target = root.querySelector(`#${id}`);
    target?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }, []);

  const handleExportMd = useCallback(() => {
    triggerDownload(fileName, contentRef.current, 'text/markdown; charset=utf-8');
  }, [fileName]);

  const handleExportHtml = useCallback(() => {
    const htmlDoc = `<!doctype html><html><head><meta charset="utf-8"><title>${escapeHtml(fileName)}</title><style>body{max-width:860px;margin:32px auto;padding:0 20px;font-family:system-ui,-apple-system,sans-serif;line-height:1.7;color:#1f2328}pre{background:#f6f8fa;padding:12px;border-radius:6px;overflow:auto}code{font-family:ui-monospace,monospace}table{border-collapse:collapse;width:100%}th,td{border:1px solid #d0d7de;padding:6px 10px}blockquote{border-left:3px solid #d0d7de;margin:0;padding-left:12px;color:#57606a}img{max-width:100%}</style></head><body>${rendered.html}</body></html>`;
    triggerDownload(fileName.replace(/\.(md|markdown)$/i, '.html'), htmlDoc, 'text/html; charset=utf-8');
  }, [fileName, rendered.html]);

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

        {rendered.headings.length >= 2 ? (
          <button
            type="button"
            className="dshoo-btn"
            aria-pressed={showToc}
            onClick={() => setShowToc((v) => !v)}
          >
            {t('mdToc')}
          </button>
        ) : null}

        {mode === 'preview' ? (
          <>
            <button
              type="button"
              className="dshoo-btn dshoo-btn-primary"
              disabled={loading || Boolean(error)}
              data-locked={lockedByOther ? 'true' : undefined}
              title={lockedByOther ? t('lockBusyNotice') : t('editDocument')}
              onClick={() => void handleEnterEdit()}
            >
              {t('editDocument')}
            </button>
            <button type="button" className="dshoo-btn" onClick={handleExportHtml}>
              {t('mdExportHtml')}
            </button>
          </>
        ) : (
          <>
            <button
              type="button"
              className="dshoo-btn"
              aria-pressed={editLayout === 'split'}
              onClick={() => setEditLayout((v) => (v === 'split' ? 'source' : 'split'))}
            >
              {editLayout === 'split' ? t('mdSplitView') : t('mdSourceOnly')}
            </button>
            {canSave ? (
              <button
                type="button"
                className="dshoo-btn dshoo-btn-primary"
                disabled={saving || !dirty}
                onClick={() => void handleSave()}
              >
                {saving ? t('saving') : t('save')}
              </button>
            ) : null}
            <button type="button" className="dshoo-btn" onClick={handleExportMd}>
              {t('export')}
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

      {mode === 'edit' && !loading && !error ? (
        <div className="dshfo-md-fmtbar">
          <button type="button" className="dshoo-btn" onClick={() => applyFormat('## ', '', 'Heading')}>H2</button>
          <button type="button" className="dshoo-btn" onClick={() => applyFormat('**', '**', 'bold')}>B</button>
          <button type="button" className="dshoo-btn" onClick={() => applyFormat('*', '*', 'italic')}>I</button>
          <button type="button" className="dshoo-btn" onClick={() => applyFormat('`', '`', 'code')}>Code</button>
          <button type="button" className="dshoo-btn" onClick={() => applyFormat('\n```\n', '\n```\n', 'code block')}>Block</button>
          <button type="button" className="dshoo-btn" onClick={() => applyFormat('> ', '', 'quote')}>Quote</button>
          <button type="button" className="dshoo-btn" onClick={() => applyFormat('- ', '', 'item')}>List</button>
          <button type="button" className="dshoo-btn" onClick={() => applyFormat('[', '](https://)', 'link')}>Link</button>
          <button
            type="button"
            className="dshoo-btn"
            onClick={() => applyFormat('\n| Col 1 | Col 2 |\n| --- | --- |\n| Val 1 | Val 2 |\n', '', '')}
          >
            Table
          </button>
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
          <div className="dshfo-md-shell">
            {showToc && rendered.headings.length >= 2 ? (
              <nav className="dshfo-md-toc" aria-label={t('mdToc')}>
                <div className="dshfo-md-toc-title">{t('mdToc')}</div>
                {rendered.headings.map((h) => (
                  <button
                    key={h.id}
                    type="button"
                    className="dshfo-md-toc-item"
                    style={{ paddingLeft: `${8 + Math.max(0, h.depth - 1) * 12}px` }}
                    onClick={() => scrollToHeading(h.id)}
                  >
                    {h.text}
                  </button>
                ))}
              </nav>
            ) : null}

            {mode === 'edit' ? (
              <div className={`dshfo-md-split ${editLayout === 'source' ? 'dshfo-md-split-single' : ''}`}>
                <textarea
                  ref={textareaRef}
                  className="dshfo-md-editor"
                  value={content}
                  onChange={(e) => {
                    setContent(e.target.value);
                    markActivity();
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Tab') {
                      e.preventDefault();
                      const el = e.currentTarget;
                      const start = el.selectionStart;
                      const end = el.selectionEnd;
                      const next = contentRef.current.slice(0, start) + '  ' + contentRef.current.slice(end);
                      setContent(next);
                      markActivity();
                      requestAnimationFrame(() => {
                        el.setSelectionRange(start + 2, start + 2);
                      });
                    }
                  }}
                  spellCheck={false}
                  aria-label={fileName}
                />
                {editLayout === 'split' ? (
                  <div ref={previewRef} className="dshfo-md-preview-pane">
                    <article
                      className="dshfo-md-prose"
                      dangerouslySetInnerHTML={{ __html: rendered.html }}
                    />
                  </div>
                ) : null}
              </div>
            ) : (
              <div ref={previewRef} className="dshfo-md-preview-pane">
                <article
                  className="dshfo-md-prose"
                  dangerouslySetInnerHTML={{ __html: rendered.html }}
                />
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
