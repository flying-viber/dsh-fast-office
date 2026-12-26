// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Viewer chrome stylesheet.
 *
 * Every color comes from a `--dsw-alias-*` theme token, so light/dark follow the
 * host automatically and no literal color is used for chrome. Only spacing,
 * sizing and motion values are literal. The sheet is installed once in
 * `apply()` and removed with the context's effect disposer.
 */

const STYLE_ATTRIBUTE = 'data-dsh-onlyoffice-styles';

const CSS = `
.dshoo-root {
  position: relative;
  display: flex;
  flex-direction: column;
  width: 100%;
  height: 100%;
  min-width: 0;
  min-height: 0;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 12px;
  line-height: 1.4;
}
.dshoo-root[data-fullscreen="true"] {
  position: fixed;
  inset: 0;
  width: 100vw;
  height: 100vh;
  z-index: 9999;
}

.dshoo-toolbar {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  gap: 6px;
  min-height: 34px;
  padding: 4px 8px;
  box-sizing: border-box;
  background: var(--dsw-alias-bg-layer-1);
  border-bottom: 1px solid var(--dsw-alias-border-l1);
  overflow-x: auto;
  scrollbar-width: none;
}
.dshoo-toolbar::-webkit-scrollbar { display: none; }

.dshoo-title {
  flex: 0 1 auto;
  min-width: 0;
  max-width: 42%;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
}

.dshoo-spacer { flex: 1 1 auto; }

/* The save action lives on Cmd/Ctrl+S; this is its discoverability hint. */
.dshoo-hint-inline {
  flex: 0 0 auto;
  padding: 0 4px;
  color: var(--dsw-alias-label-secondary);
  font-size: 10px;
  line-height: 16px;
  white-space: nowrap;
  opacity: 0.75;
  user-select: none;
}

.dshoo-badge {
  flex: 0 0 auto;
  padding: 0 6px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 999px;
  color: var(--dsw-alias-label-secondary);
  font-size: 10px;
  line-height: 16px;
  white-space: nowrap;
}

.dshoo-btn {
  flex: 0 0 auto;
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 24px;
  padding: 0 8px;
  box-sizing: border-box;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 6px;
  background: transparent;
  color: var(--dsw-alias-label-secondary);
  font: inherit;
  font-size: 12px;
  line-height: 1;
  white-space: nowrap;
  cursor: pointer;
  user-select: none;
}
.dshoo-btn:hover:not(:disabled) {
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-label-primary);
}
.dshoo-btn:focus-visible {
  outline: 2px solid var(--dsw-alias-brand-primary);
  outline-offset: 1px;
}
.dshoo-btn:disabled {
  opacity: 0.5;
  cursor: default;
}
.dshoo-btn[aria-pressed="true"] {
  border-color: transparent;
  background: var(--dsw-alias-brand-primary);
  color: var(--dsw-alias-bg-base);
}
.dshoo-btn-primary {
  border-color: transparent;
  background: var(--dsw-alias-brand-primary);
  color: var(--dsw-alias-bg-base);
}
.dshoo-btn-primary:hover:not(:disabled) {
  background: var(--dsw-alias-brand-primary);
  color: var(--dsw-alias-bg-base);
  opacity: 0.9;
}
.dshoo-btn[data-locked="true"] {
  opacity: 0.72;
}

/* ── Fast preview surfaces (docx / xlsx / pptx) ─────────────────────────── */
.dshoo-preview-scroll {
  position: absolute;
  inset: 0;
  overflow: auto;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-primary);
  box-sizing: border-box;
}

.dshoo-preview-docx-wrap {
  padding: 12px;
  background: var(--dsw-alias-bg-layer-1);
}
.dshoo-preview-docx-host .docx-wrapper {
  background: transparent;
  padding: 0;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 12px;
}
.dshoo-preview-docx-host .docx-wrapper > section.dshoo-docx-page {
  box-shadow: none;
  border: 1px solid var(--dsw-alias-border-l1);
  border-radius: 4px;
  margin-bottom: 0;
  max-width: 100%;
  box-sizing: border-box;
}

.dshoo-preview-xlsx {
  position: absolute;
  inset: 0;
  display: flex;
  flex-direction: column;
  min-width: 0;
  min-height: 0;
}
.dshoo-sheet-tabs {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 4px 8px;
  overflow-x: auto;
  background: var(--dsw-alias-bg-layer-1);
  border-bottom: 1px solid var(--dsw-alias-border-l1);
}
.dshoo-sheet-tab {
  flex: 0 0 auto;
  height: 22px;
  padding: 0 10px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 5px;
  background: transparent;
  color: var(--dsw-alias-label-secondary);
  font: inherit;
  font-size: 11px;
  cursor: pointer;
  white-space: nowrap;
}
.dshoo-sheet-tab[aria-selected="true"] {
  border-color: transparent;
  background: var(--dsw-alias-brand-primary);
  color: var(--dsw-alias-bg-base);
}
.dshoo-xlsx-scroll {
  position: relative;
  flex: 1 1 auto;
}
.dshoo-xlsx-table {
  table-layout: fixed;
  border-collapse: collapse;
  font-size: 12px;
  line-height: 1.45;
}
.dshoo-xlsx-table th,
.dshoo-xlsx-table td {
  border: 1px solid var(--dsw-alias-border-l1);
  padding: 4px 8px;
  box-sizing: border-box;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: clip;
  vertical-align: middle;
}
.dshoo-xlsx-table tbody tr:hover td:not(.dshoo-xlsx-rownum) {
  background: var(--dsw-alias-bg-layer-1);
}
.dshoo-xlsx-table thead th {
  position: sticky;
  top: 0;
  z-index: 2;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-secondary);
  font-weight: 600;
  text-align: center;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}
.dshoo-xlsx-col-resizer {
  position: absolute;
  top: 0;
  right: 0;
  bottom: 0;
  width: 6px;
  cursor: col-resize;
  user-select: none;
  touch-action: none;
}
.dshoo-xlsx-col-resizer:hover,
.dshoo-xlsx-col-resizer[data-resizing="true"] {
  background: var(--dsw-alias-brand-primary, #3b82f6);
  opacity: 0.6;
}
.dshoo-xlsx-rownum,
.dshoo-xlsx-corner {
  position: sticky;
  left: 0;
  z-index: 1;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-secondary);
  text-align: right;
  width: 44px;
  min-width: 44px;
  user-select: none;
  white-space: nowrap;
}
.dshoo-xlsx-table thead th.dshoo-xlsx-corner {
  z-index: 3;
}
.dshoo-xlsx-num {
  text-align: right;
  font-variant-numeric: tabular-nums;
}
.dshoo-xlsx-more {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 10px;
  padding: 12px;
  color: var(--dsw-alias-label-secondary);
}
.dshoo-preview-empty {
  padding: 32px;
  text-align: center;
  color: var(--dsw-alias-label-secondary);
}

.dshoo-pptx-scroll {
  padding: 14px;
  background: var(--dsw-alias-bg-layer-1);
}
.dshoo-pptx-deck {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 16px;
  max-width: 960px;
  margin: 0 auto;
}
.dshoo-pptx-slide-card {
  width: 100%;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.dshoo-pptx-slide-meta {
  font-size: 11px;
  color: var(--dsw-alias-label-secondary);
  user-select: none;
}
.dshoo-pptx-slide-canvas {
  position: relative;
  width: 100%;
  overflow: hidden;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 6px;
  background-size: cover;
  background-position: center;
}
.dshoo-pptx-img {
  position: absolute;
  object-fit: contain;
  pointer-events: none;
}
.dshoo-pptx-box {
  position: absolute;
  overflow: hidden;
  padding: 4px 6px;
  box-sizing: border-box;
  line-height: 1.3;
}
.dshoo-pptx-title {
  font-weight: 700;
}
.dshoo-pptx-p {
  margin: 0 0 2px;
  white-space: pre-wrap;
  word-break: break-word;
}
.dshoo-pptx-table-wrap {
  position: absolute;
  overflow: auto;
}
.dshoo-pptx-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 11px;
}
.dshoo-pptx-table td {
  border: 1px solid var(--dsw-alias-border-l2);
  padding: 3px 5px;
  vertical-align: top;
}

.dshoo-notice {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 4px 10px;
  border-bottom: 1px solid var(--dsw-alias-border-l1);
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-state-warn-primary);
  font-size: 11px;
}
.dshoo-notice > span { flex: 1 1 auto; min-width: 0; }

/* The external-change banner has its own action button. */
.dshoo-notice-action {
  color: var(--dsw-alias-label-primary);
}
.dshoo-notice-action .dshoo-btn {
  height: 22px;
  padding: 0 8px;
  font-size: 11px;
}
.dshoo-notice button {
  flex: 0 0 auto;
  border: 0;
  background: transparent;
  color: var(--dsw-alias-label-secondary);
  font: inherit;
  cursor: pointer;
  padding: 0 2px;
}
.dshoo-notice button:hover { color: var(--dsw-alias-label-primary); }

.dshoo-lock-banner {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 6px 12px;
  border-bottom: 1px solid var(--dsw-alias-state-warn-primary);
  border-left: 3px solid var(--dsw-alias-state-warn-primary);
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-state-warn-primary);
  font-size: 12px;
  font-weight: 600;
}
.dshoo-lock-banner-dot {
  flex: 0 0 auto;
  width: 7px;
  height: 7px;
  border-radius: 50%;
  background: var(--dsw-alias-state-warn-primary);
}
.dshoo-lock-banner > span { flex: 1 1 auto; min-width: 0; }

.dshoo-stage {
  position: relative;
  flex: 1 1 auto;
  min-width: 0;
  min-height: 0;
  background: var(--dsw-alias-bg-base);
}

.dshoo-preview-layer {
  position: absolute;
  inset: 0;
  z-index: 2;
  background: var(--dsw-alias-bg-base);
}

.dshoo-frame {
  position: absolute;
  inset: 0;
  z-index: 1;
  overflow: hidden;
}

/* Keep visibility:visible & opacity:1 behind the opaque .dshoo-preview-layer
 * so Chromium does not throttle rAF/timers inside the pre-mounted editor iframe. */
.dshoo-frame-hidden {
  z-index: 0;
  pointer-events: none;
}

.dshoo-state {
  position: absolute;
  inset: 0;
  z-index: 3;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 10px;
  padding: 20px;
  box-sizing: border-box;
  text-align: center;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-secondary);
}

.dshoo-state-title {
  color: var(--dsw-alias-label-primary);
  font-size: 13px;
  font-weight: 600;
}
.dshoo-state-title[data-tone="error"] { color: var(--dsw-alias-state-error-primary); }

.dshoo-hint {
  max-width: 46ch;
  color: var(--dsw-alias-label-secondary);
  font-size: 11px;
  overflow-wrap: anywhere;
}

.dshoo-state-actions {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  justify-content: center;
  margin-top: 2px;
}

.dshoo-detail {
  max-width: 100%;
  max-height: 120px;
  overflow: auto;
  margin: 0;
  padding: 6px 8px;
  border: 1px solid var(--dsw-alias-border-l1);
  border-radius: 6px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-secondary);
  font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
  font-size: 10px;
  text-align: left;
  white-space: pre-wrap;
  overflow-wrap: anywhere;
}

.dshoo-spinner {
  width: 18px;
  height: 18px;
  border: 2px solid var(--dsw-alias-border-l2);
  border-top-color: var(--dsw-alias-brand-primary);
  border-radius: 50%;
  animation: dshoo-spin 0.9s linear infinite;
}

@keyframes dshoo-spin {
  to { transform: rotate(360deg); }
}

@media (prefers-reduced-motion: reduce) {
  .dshoo-spinner { animation-duration: 2.4s; }
}

/* ── Markdown preview & split editor ─────────────────────────────────────── */
.dshfo-md-fmtbar {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 4px 8px;
  background: var(--dsw-alias-bg-layer-1);
  border-bottom: 1px solid var(--dsw-alias-border-l1);
  overflow-x: auto;
}
.dshfo-md-shell {
  position: absolute;
  inset: 0;
  display: flex;
  min-width: 0;
  min-height: 0;
  background: var(--dsw-alias-bg-base);
}
.dshfo-md-toc {
  flex: 0 0 210px;
  overflow: auto;
  padding: 10px 8px;
  background: var(--dsw-alias-bg-layer-1);
  border-right: 1px solid var(--dsw-alias-border-l1);
  display: flex;
  flex-direction: column;
  gap: 2px;
}
.dshfo-md-toc-title {
  font-size: 11px;
  font-weight: 600;
  color: var(--dsw-alias-label-secondary);
  padding: 0 8px 6px;
}
.dshfo-md-toc-item {
  border: 0;
  background: transparent;
  color: var(--dsw-alias-label-secondary);
  text-align: left;
  font: inherit;
  font-size: 12px;
  padding: 4px 8px;
  border-radius: 5px;
  cursor: pointer;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.dshfo-md-toc-item:hover {
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-label-primary);
}
.dshfo-md-split {
  flex: 1 1 auto;
  display: grid;
  grid-template-columns: 1fr 1fr;
  grid-template-rows: 1fr;
  width: 100%;
  height: 100%;
  min-width: 0;
  min-height: 0;
}
.dshfo-md-split-single {
  grid-template-columns: 1fr;
}
.dshfo-md-editor {
  width: 100%;
  height: 100%;
  min-height: 0;
  padding: 16px;
  box-sizing: border-box;
  border: 0;
  border-right: 1px solid var(--dsw-alias-border-l1);
  resize: none;
  outline: none;
  overflow: auto;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-primary);
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: 13px;
  line-height: 1.65;
}
.dshfo-md-preview-pane {
  flex: 1 1 auto;
  width: 100%;
  height: 100%;
  min-width: 0;
  min-height: 0;
  overflow: auto;
  padding: 20px 28px;
  box-sizing: border-box;
  background: var(--dsw-alias-bg-base);
}
.dshfo-md-prose {
  max-width: 860px;
  margin: 0 auto;
  color: var(--dsw-alias-label-primary);
  font-size: 14px;
  line-height: 1.75;
  word-break: break-word;
}
.dshfo-md-prose h1,
.dshfo-md-prose h2,
.dshfo-md-prose h3,
.dshfo-md-prose h4 {
  margin: 1.2em 0 0.5em;
  line-height: 1.3;
  font-weight: 600;
}
.dshfo-md-prose h1 {
  font-size: 1.7em;
  padding-bottom: 0.3em;
  border-bottom: 1px solid var(--dsw-alias-border-l1);
}
.dshfo-md-prose h2 {
  font-size: 1.35em;
  padding-bottom: 0.25em;
  border-bottom: 1px solid var(--dsw-alias-border-l1);
}
.dshfo-md-prose h3 { font-size: 1.15em; }
.dshfo-md-prose p { margin: 0 0 0.85em; }
.dshfo-md-prose a { color: var(--dsw-alias-brand-primary); text-decoration: none; }
.dshfo-md-prose a:hover { text-decoration: underline; }
.dshfo-md-prose code {
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: 0.9em;
  padding: 2px 5px;
  border-radius: 4px;
  background: var(--dsw-alias-bg-layer-2);
}
.dshfo-md-prose pre {
  padding: 12px 14px;
  border-radius: 6px;
  overflow: auto;
  background: var(--dsw-alias-bg-layer-1);
  border: 1px solid var(--dsw-alias-border-l1);
}
.dshfo-md-prose pre code {
  padding: 0;
  background: transparent;
}
.dshfo-md-prose blockquote {
  margin: 0 0 1em;
  padding: 4px 14px;
  border-left: 3px solid var(--dsw-alias-brand-primary);
  color: var(--dsw-alias-label-secondary);
  background: var(--dsw-alias-bg-layer-1);
}
.dshfo-md-prose table {
  border-collapse: collapse;
  width: 100%;
  margin: 0 0 1em;
  font-size: 13px;
}
.dshfo-md-prose th,
.dshfo-md-prose td {
  border: 1px solid var(--dsw-alias-border-l1);
  padding: 6px 10px;
  text-align: left;
}
.dshfo-md-prose thead th {
  background: var(--dsw-alias-bg-layer-1);
  font-weight: 600;
}
.dshfo-md-prose img {
  max-width: 100%;
  height: auto;
  border-radius: 4px;
}
.dshfo-md-prose hr {
  border: 0;
  border-top: 1px solid var(--dsw-alias-border-l1);
  margin: 1.4em 0;
}

/* ── Draw.io & PDF frames ────────────────────────────────────────────────── */
.dshfo-drawio-frame,
.dshfo-pdf-frame {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  border: 0;
  background: var(--dsw-alias-bg-base);
}
`;

/**
 * Install the sheet into the host document once. Returns a disposer that
 * removes only the tag this function created.
 */
export function installStyles(doc = typeof document === 'undefined' ? undefined : document) {
  if (!doc || !doc.head) return () => {};
  if (typeof doc.querySelector === 'function' && doc.querySelector(`style[${STYLE_ATTRIBUTE}]`)) {
    return () => {};
  }

  const style = doc.createElement('style');
  style.setAttribute(STYLE_ATTRIBUTE, 'dsh-fast-office');
  style.textContent = CSS;
  doc.head.appendChild(style);

  return () => {
    try {
      style.remove();
    } catch {
      /* ignore */
    }
  };
}
