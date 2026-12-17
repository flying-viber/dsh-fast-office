// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Sub-second pure-JS preview renderers for Word (.docx), Excel (.xlsx/.xls/.csv/.ods),
 * and PowerPoint (.pptx).
 *
 * Used as the default view so opening any Office file completes in < 1 second
 * without booting x2t WASM or OnlyOffice iframes. Users click "Edit" in the
 * toolbar to launch the full OnlyOffice editor on demand.
 */
import { useEffect, useMemo, useRef, useState } from 'react';
import { renderAsync as renderDocxAsync } from 'docx-preview';
import * as XLSX from 'xlsx';
import { parsePptxManifest, parsePptxPreview } from './pptx-preview.js';
import {
  extractXlsxStyles,
  resolveSheetCellStyle,
  resolveSheetJsFallbackStyle,
} from './xlsx-styles.js';
import { t } from './i18n.js';

const FAST_PREVIEW_EXTS = {
  docx: new Set(['docx']),
  xlsx: new Set(['xlsx', 'xls', 'csv', 'ods']),
  pptx: new Set(['pptx']),
};

/** Whether a given extension can be rendered by the instant preview engine. */
export function supportsFastPreview(fileName, kind) {
  const match = /\.([A-Za-z0-9]{1,8})$/.exec(String(fileName || ''));
  const ext = match ? match[1].toLowerCase() : kind;
  return Boolean(FAST_PREVIEW_EXTS[kind] && FAST_PREVIEW_EXTS[kind].has(ext));
}

function colLetter(index) {
  let n = index;
  let out = '';
  while (n >= 0) {
    out = String.fromCharCode((n % 26) + 65) + out;
    n = Math.floor(n / 26) - 1;
  }
  return out;
}

function DocxFastPreview({ bytes, onReady, onFallback }) {
  const containerRef = useRef(null);

  useEffect(() => {
    let cancelled = false;
    const host = containerRef.current;
    if (!host || !bytes) return undefined;

    host.innerHTML = '';
    const started = performance.now();

    renderDocxAsync(bytes, host, null, {
      className: 'dshoo-docx-page',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      useBase64URL: true,
      experimental: false,
    })
      .then(() => {
        if (!cancelled) onReady?.(Math.round(performance.now() - started));
      })
      .catch((error) => {
        if (!cancelled) onFallback?.(error);
      });

    return () => {
      cancelled = true;
      try {
        host.innerHTML = '';
      } catch {
        /* ignore */
      }
    };
  }, [bytes, onReady, onFallback]);

  return (
    <div className="dshoo-preview-scroll dshoo-preview-docx-wrap">
      <div ref={containerRef} className="dshoo-preview-docx-host" />
    </div>
  );
}

const INITIAL_ROW_LIMIT = 500;
const ROW_STEP = 1000;
const MAX_COLS = 100;

function measureDisplayChars(text) {
  if (!text) return 0;
  let maxLine = 0;
  const lines = String(text).split(/\r?\n/);
  for (const line of lines) {
    let w = 0;
    for (let i = 0; i < line.length; i += 1) {
      const code = line.charCodeAt(i);
      // CJK / full-width characters take ~1.9 ASCII char widths
      w += code > 0x2e7f ? 1.9 : 1;
    }
    if (w > maxLine) maxLine = w;
  }
  return maxLine;
}

function XlsxFastPreview({ bytes, onReady, onFallback }) {
  const [parsed, setParsed] = useState(null);
  const [activeSheet, setActiveSheet] = useState(0);
  const [rowLimit, setRowLimit] = useState(INITIAL_ROW_LIMIT);
  const [customColWidths, setCustomColWidths] = useState({});
  const [resizingKey, setResizingKey] = useState(null);

  useEffect(() => {
    let cancelled = false;
    if (!bytes) return undefined;
    const started = performance.now();

    const load = async () => {
      try {
        const u8 = new Uint8Array(bytes);
        const [wb, stylesBySheet] = await Promise.all([
          Promise.resolve().then(() =>
            XLSX.read(u8, {
              type: 'array',
              cellDates: true,
              cellStyles: true,
            }),
          ),
          extractXlsxStyles(u8).catch(() => null),
        ]);
        if (!cancelled) {
          setParsed({ workbook: wb, stylesBySheet });
          setActiveSheet(0);
          setRowLimit(INITIAL_ROW_LIMIT);
          setCustomColWidths({});
          onReady?.(Math.round(performance.now() - started));
        }
      } catch (error) {
        if (!cancelled) onFallback?.(error);
      }
    };

    load();
    return () => {
      cancelled = true;
    };
  }, [bytes, onReady, onFallback]);

  const workbook = parsed ? parsed.workbook : null;
  const stylesBySheet = parsed ? parsed.stylesBySheet : null;

  const sheetData = useMemo(() => {
    if (!workbook || !workbook.SheetNames || workbook.SheetNames.length === 0) return null;
    const name = workbook.SheetNames[activeSheet] || workbook.SheetNames[0];
    const sheet = workbook.Sheets[name];
    if (!sheet) return null;
    const sheetStyleData = stylesBySheet ? stylesBySheet.get(name) : null;

    const ref = sheet['!ref'];
    if (!ref) return { name, totalRows: 0, visibleRows: 0, colCount: 0, startCol: 0, colWidths: [], totalWidthPx: 44, rows: [] };
    const range = XLSX.utils.decode_range(ref);
    const totalRows = range.e.r - range.s.r + 1;
    const colCount = Math.min(MAX_COLS, range.e.c - range.s.c + 1);
    const visibleRows = Math.min(totalRows, rowLimit);

    // Build merge lookup: start cell -> { rowSpan, colSpan }, covered cells -> skipped
    const mergeStart = new Map();
    const mergeCovered = new Set();
    const merges = Array.isArray(sheet['!merges']) ? sheet['!merges'] : [];
    for (const m of merges) {
      if (m.s.r - range.s.r >= visibleRows) continue;
      const rSpan = Math.min(m.e.r, range.s.r + visibleRows - 1) - m.s.r + 1;
      const cSpan = Math.min(m.e.c, range.s.c + colCount - 1) - m.s.c + 1;
      if (rSpan <= 1 && cSpan <= 1) continue;
      mergeStart.set(`${m.s.r},${m.s.c}`, { rowSpan: rSpan, colSpan: cSpan });
      for (let r = m.s.r; r < m.s.r + rSpan; r += 1) {
        for (let c = m.s.c; c < m.s.c + cSpan; c += 1) {
          if (r === m.s.r && c === m.s.c) continue;
          mergeCovered.add(`${r},${c}`);
        }
      }
    }

    const colsMeta = Array.isArray(sheet['!cols']) ? sheet['!cols'] : [];
    const rowsMeta = Array.isArray(sheet['!rows']) ? sheet['!rows'] : [];
    const autoMaxChars = new Array(colCount).fill(4);

    const rows = [];
    for (let ri = 0; ri < visibleRows; ri += 1) {
      const r = range.s.r + ri;
      const rowMeta = rowsMeta[r];
      if (rowMeta && rowMeta.hidden) continue;

      let heightPx;
      if (rowMeta && Number.isFinite(rowMeta.hpx) && rowMeta.hpx > 0) {
        heightPx = Math.round(Math.max(22, Math.min(400, rowMeta.hpx)));
      } else if (rowMeta && Number.isFinite(rowMeta.hpt) && rowMeta.hpt > 0) {
        heightPx = Math.round(Math.max(22, Math.min(400, rowMeta.hpt * 1.333)));
      }

      const cells = [];
      for (let ci = 0; ci < colCount; ci += 1) {
        const c = range.s.c + ci;
        const colMeta = colsMeta[c];
        if (colMeta && colMeta.hidden) continue;
        const key = `${r},${c}`;
        if (mergeCovered.has(key)) continue;
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = sheet[addr];
        let text = '';
        if (cell) {
          if (cell.w !== undefined && cell.w !== null) text = String(cell.w);
          else if (cell.v instanceof Date) text = cell.v.toLocaleDateString();
          else if (cell.v !== undefined && cell.v !== null) text = String(cell.v);
        }
        const span = mergeStart.get(key);
        const colSpan = span ? span.colSpan : 1;
        if (ri < 200 && colSpan === 1 && text) {
          const chars = measureDisplayChars(text);
          if (chars > autoMaxChars[ci]) autoMaxChars[ci] = chars;
        }
        const style =
          resolveSheetCellStyle(sheetStyleData, r, c, addr) ||
          resolveSheetJsFallbackStyle(cell);
        const runs = sheetStyleData ? sheetStyleData.cellRichRuns.get(addr) || null : null;
        cells.push({
          key,
          text,
          runs,
          style,
          isNum: cell && cell.t === 'n',
          rowSpan: span ? span.rowSpan : 1,
          colSpan,
        });
      }
      rows.push({ rowNum: r + 1, heightPx, cells });
    }

    const colWidths = [];
    const visibleCols = [];
    for (let ci = 0; ci < colCount; ci += 1) {
      const c = range.s.c + ci;
      const colMeta = colsMeta[c];
      if (colMeta && colMeta.hidden) continue;
      let widthPx;
      if (colMeta && Number.isFinite(colMeta.wpx) && colMeta.wpx > 0) {
        widthPx = Math.round(Math.max(40, Math.min(720, colMeta.wpx)));
      } else if (colMeta && Number.isFinite(colMeta.wch) && colMeta.wch > 0) {
        widthPx = Math.round(Math.max(40, Math.min(720, colMeta.wch * 8 + 16)));
      } else if (colMeta && Number.isFinite(colMeta.width) && colMeta.width > 0) {
        widthPx = Math.round(Math.max(40, Math.min(720, colMeta.width * 7.8 + 16)));
      } else {
        widthPx = Math.round(Math.max(76, Math.min(360, autoMaxChars[ci] * 8.2 + 20)));
      }
      colWidths.push(widthPx);
      visibleCols.push(c);
    }

    const totalWidthPx = 44 + colWidths.reduce((sum, w) => sum + w, 0);
    return { name, totalRows, visibleRows, colCount, visibleCols, colWidths, totalWidthPx, rows };
  }, [workbook, stylesBySheet, activeSheet, rowLimit]);

  if (!workbook || !sheetData) return null;

  const effectiveColWidths = sheetData.colWidths.map((w, ci) => {
    const k = `${sheetData.name}:${ci}`;
    return customColWidths[k] ?? w;
  });
  const effectiveTotalWidthPx = 44 + effectiveColWidths.reduce((sum, w) => sum + w, 0);

  const startColResize = (e, sheetName, ci, startWidth) => {
    e.preventDefault();
    e.stopPropagation();
    const key = `${sheetName}:${ci}`;
    const startX = e.clientX;
    const prevCursor = document.body.style.cursor;
    const prevUserSelect = document.body.style.userSelect;
    document.body.style.cursor = 'col-resize';
    document.body.style.userSelect = 'none';
    setResizingKey(key);

    const onMove = (moveEvent) => {
      const nextWidth = Math.max(36, Math.min(1200, Math.round(startWidth + (moveEvent.clientX - startX))));
      setCustomColWidths((prev) => (prev[key] === nextWidth ? prev : { ...prev, [key]: nextWidth }));
    };

    const onEnd = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onEnd);
      window.removeEventListener('pointercancel', onEnd);
      document.body.style.cursor = prevCursor;
      document.body.style.userSelect = prevUserSelect;
      setResizingKey(null);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onEnd);
    window.addEventListener('pointercancel', onEnd);
  };

  const resetColWidth = (e, sheetName, ci) => {
    e.preventDefault();
    e.stopPropagation();
    const key = `${sheetName}:${ci}`;
    setCustomColWidths((prev) => {
      if (!(key in prev)) return prev;
      const next = { ...prev };
      delete next[key];
      return next;
    });
  };

  return (
    <div className="dshoo-preview-xlsx">
      {workbook.SheetNames.length > 1 ? (
        <div className="dshoo-sheet-tabs" role="tablist">
          {workbook.SheetNames.map((name, idx) => (
            <button
              key={name}
              type="button"
              role="tab"
              aria-selected={idx === activeSheet}
              className="dshoo-sheet-tab"
              onClick={() => {
                setActiveSheet(idx);
                setRowLimit(INITIAL_ROW_LIMIT);
              }}
            >
              {name}
            </button>
          ))}
        </div>
      ) : null}

      <div className="dshoo-preview-scroll dshoo-xlsx-scroll">
        {sheetData.rows.length === 0 ? (
          <div className="dshoo-preview-empty">{t('previewEmptySheet')}</div>
        ) : (
          <table
            className="dshoo-xlsx-table"
            style={{ width: `${effectiveTotalWidthPx}px` }}
          >
            <colgroup>
              <col style={{ width: '44px' }} />
              {effectiveColWidths.map((w, ci) => (
                <col key={sheetData.visibleCols[ci]} style={{ width: `${w}px` }} />
              ))}
            </colgroup>
            <thead>
              <tr>
                <th className="dshoo-xlsx-corner" />
                {sheetData.visibleCols.map((c, ci) => {
                  const key = `${sheetData.name}:${ci}`;
                  return (
                    <th key={c}>
                      {colLetter(c)}
                      <span
                        className="dshoo-xlsx-col-resizer"
                        data-resizing={resizingKey === key ? 'true' : undefined}
                        onPointerDown={(e) => startColResize(e, sheetData.name, ci, effectiveColWidths[ci])}
                        onDoubleClick={(e) => resetColWidth(e, sheetData.name, ci)}
                      />
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody>
              {sheetData.rows.map((row) => (
                <tr key={row.rowNum} style={row.heightPx ? { height: `${row.heightPx}px` } : undefined}>
                  <td className="dshoo-xlsx-rownum">{row.rowNum}</td>
                  {row.cells.map((cell) => (
                    <td
                      key={cell.key}
                      rowSpan={cell.rowSpan > 1 ? cell.rowSpan : undefined}
                      colSpan={cell.colSpan > 1 ? cell.colSpan : undefined}
                      className={cell.isNum ? 'dshoo-xlsx-num' : undefined}
                      style={cell.style || undefined}
                      title={cell.text || undefined}
                    >
                      {cell.runs
                        ? cell.runs.map((run, idx) => (
                            <span key={idx} style={run.style || undefined}>
                              {run.text}
                            </span>
                          ))
                        : cell.text}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        )}

        {sheetData.visibleRows < sheetData.totalRows ? (
          <div className="dshoo-xlsx-more">
            <span>
              {t('previewRowsShown', {
                shown: sheetData.visibleRows,
                total: sheetData.totalRows,
              })}
            </span>
            <button
              type="button"
              className="dshoo-btn"
              onClick={() => setRowLimit((v) => v + ROW_STEP)}
            >
              {t('previewLoadMore')}
            </button>
          </div>
        ) : null}
      </div>
    </div>
  );
}

function alignToCss(algn) {
  if (algn === 'ctr') return 'center';
  if (algn === 'r') return 'right';
  if (algn === 'just') return 'justify';
  return 'left';
}

function PptxFastPreview({ bytes, pptxStream, onReady, onFallback }) {
  const [deck, setDeck] = useState(null);

  useEffect(() => {
    let cancelled = false;
    let parsed = null;
    if (!bytes && !pptxStream) return undefined;

    const started = performance.now();
    const promise = pptxStream
      ? parsePptxManifest(pptxStream.files, pptxStream.mediaUrlFor)
      : parsePptxPreview(bytes);

    promise
      .then((result) => {
        if (cancelled) {
          result.dispose();
          return;
        }
        parsed = result;
        setDeck(result);
        onReady?.(Math.round(performance.now() - started));
      })
      .catch((error) => {
        if (!cancelled) onFallback?.(error);
      });

    return () => {
      cancelled = true;
      parsed?.dispose?.();
    };
  }, [bytes, pptxStream, onReady, onFallback]);

  if (!deck) return null;

  return (
    <div className="dshoo-preview-scroll dshoo-pptx-scroll">
      <div className="dshoo-pptx-deck">
        {deck.slides.map((slide) => (
          <div key={slide.index} className="dshoo-pptx-slide-card">
            <div className="dshoo-pptx-slide-meta">
              {slide.index} / {deck.slides.length}
            </div>
            <div
              className="dshoo-pptx-slide-canvas"
              style={{
                aspectRatio: String(deck.aspectRatio || 16 / 9),
                backgroundColor: slide.background || '#ffffff',
                backgroundImage: slide.bgImageUrl ? `url("${slide.bgImageUrl}")` : undefined,
              }}
            >
              {slide.items.map((item, idx) => {
                const posStyle = {
                  left: `${item.box.left}%`,
                  top: `${item.box.top}%`,
                  width: `${item.box.width}%`,
                  height: `${item.box.height}%`,
                };

                if (item.kind === 'image') {
                  return (
                    <img
                      key={idx}
                      src={item.url}
                      alt=""
                      className="dshoo-pptx-img"
                      style={posStyle}
                      loading="lazy"
                    />
                  );
                }

                if (item.kind === 'table') {
                  return (
                    <div key={idx} className="dshoo-pptx-table-wrap" style={posStyle}>
                      <table className="dshoo-pptx-table">
                        <tbody>
                          {item.rows.map((row, ri) => (
                            <tr key={ri}>
                              {row.map((cell, ci) => (
                                <td
                                  key={ci}
                                  colSpan={cell.colSpan > 1 ? cell.colSpan : undefined}
                                  rowSpan={cell.rowSpan > 1 ? cell.rowSpan : undefined}
                                  style={cell.bg ? { backgroundColor: cell.bg } : undefined}
                                >
                                  {cell.text}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  );
                }

                return (
                  <div
                    key={idx}
                    className={`dshoo-pptx-box${item.isTitle ? ' dshoo-pptx-title' : ''}`}
                    style={{
                      ...posStyle,
                      backgroundColor: item.fill || undefined,
                    }}
                  >
                    {item.paragraphs.map((p, pi) => (
                      <div
                        key={pi}
                        className="dshoo-pptx-p"
                        style={{
                          textAlign: alignToCss(p.algn),
                          paddingLeft: p.lvl > 0 ? `${p.lvl * 1.2}em` : undefined,
                        }}
                      >
                        {p.hasBullet ? <span className="dshoo-pptx-bullet">• </span> : null}
                        {p.runs.map((run, ri) => (
                          <span
                            key={ri}
                            style={{
                              fontWeight: run.bold ? 700 : undefined,
                              fontStyle: run.italic ? 'italic' : undefined,
                              color: run.color || undefined,
                              fontSize: run.fontPt
                                ? `${Math.max(9, Math.min(36, Math.round(run.fontPt * 0.72)))}px`
                                : undefined,
                            }}
                          >
                            {run.text}
                          </span>
                        ))}
                      </div>
                    ))}
                  </div>
                );
              })}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

/**
 * Unified instant-preview surface for docx / xlsx / pptx.
 */
export function FastPreview({ kind, bytes, pptxStream, onReady, onFallback }) {
  if (!bytes && !pptxStream) return null;
  if (kind === 'docx') {
    return <DocxFastPreview bytes={bytes} onReady={onReady} onFallback={onFallback} />;
  }
  if (kind === 'xlsx') {
    return <XlsxFastPreview bytes={bytes} onReady={onReady} onFallback={onFallback} />;
  }
  if (kind === 'pptx') {
    return <PptxFastPreview bytes={bytes} pptxStream={pptxStream} onReady={onReady} onFallback={onFallback} />;
  }
  return null;
}
