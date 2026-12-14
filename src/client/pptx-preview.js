// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Lightweight pure-browser PPTX parser for sub-second slide preview.
 *
 * Uses JSZip + DOMParser to read OOXML slides (`ppt/slides/slide*.xml`),
 * resolving slide order, aspect ratio, backgrounds, positioned text boxes,
 * shapes, embedded images, tables, and grouped shapes without booting x2t WASM.
 */
import JSZip from 'jszip';

const DEFAULT_CX = 12192000; // 16:9 widescreen in EMUs
const DEFAULT_CY = 6858000;

const MIME_BY_EXT = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  bmp: 'image/bmp',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
};

function parseXml(text) {
  if (!text || typeof DOMParser === 'undefined') return null;
  try {
    return new DOMParser().parseFromString(text, 'application/xml');
  } catch {
    return null;
  }
}

function localNameOf(node) {
  if (!node) return '';
  return node.localName || String(node.nodeName || '').replace(/^[^:]+:/, '');
}

function childElements(node, localName) {
  if (!node || !node.childNodes) return [];
  const out = [];
  for (let i = 0; i < node.childNodes.length; i += 1) {
    const child = node.childNodes[i];
    if (child.nodeType !== 1) continue;
    if (!localName || localNameOf(child) === localName) out.push(child);
  }
  return out;
}

function firstChild(node, localName) {
  if (!node || !node.childNodes) return null;
  for (let i = 0; i < node.childNodes.length; i += 1) {
    const child = node.childNodes[i];
    if (child.nodeType === 1 && localNameOf(child) === localName) return child;
  }
  return null;
}

function findDescendants(node, localName, out = []) {
  if (!node || !node.childNodes) return out;
  for (let i = 0; i < node.childNodes.length; i += 1) {
    const child = node.childNodes[i];
    if (child.nodeType !== 1) continue;
    if (localNameOf(child) === localName) out.push(child);
    findDescendants(child, localName, out);
  }
  return out;
}

function getAttr(node, name) {
  if (!node || typeof node.getAttribute !== 'function') return '';
  const direct = node.getAttribute(name);
  if (direct !== null && direct !== '') return direct;
  if (node.attributes) {
    for (let i = 0; i < node.attributes.length; i += 1) {
      const attr = node.attributes[i];
      if (attr.localName === name || attr.name === name || attr.name.endsWith(`:${name}`)) {
        return attr.value;
      }
    }
  }
  return '';
}

function resolveZipPath(baseDir, target) {
  const raw = String(target || '').replace(/\\/g, '/');
  if (!raw) return '';
  if (raw.startsWith('/')) return raw.replace(/^\/+/, '');
  const parts = `${baseDir}/${raw}`.split('/');
  const resolved = [];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') resolved.pop();
    else resolved.push(part);
  }
  return resolved.join('/');
}

function dirOf(path) {
  const idx = path.lastIndexOf('/');
  return idx >= 0 ? path.slice(0, idx) : '';
}

function parseRels(xmlText, baseDir) {
  const map = new Map();
  const doc = parseXml(xmlText);
  if (!doc) return map;
  for (const rel of findDescendants(doc.documentElement, 'Relationship')) {
    const id = getAttr(rel, 'Id');
    const target = getAttr(rel, 'Target');
    const mode = getAttr(rel, 'TargetMode');
    if (id && target && mode !== 'External') {
      map.set(id, resolveZipPath(baseDir, target));
    }
  }
  return map;
}

function readSrgbColor(node) {
  if (!node) return '';
  const solid = firstChild(node, 'solidFill') || node;
  const srgb = firstChild(solid, 'srgbClr');
  if (srgb) {
    const val = getAttr(srgb, 'val');
    if (/^[0-9a-fA-F]{6}$/.test(val)) return `#${val}`;
  }
  const scheme = firstChild(solid, 'schemeClr');
  if (scheme) {
    const val = getAttr(scheme, 'val');
    const fallback = {
      dk1: '#1a1a1a',
      tx1: '#1a1a1a',
      lt1: '#ffffff',
      bg1: '#ffffff',
      dk2: '#334155',
      lt2: '#f1f5f9',
      accent1: '#2563eb',
      accent2: '#ea580c',
      accent3: '#64748b',
      accent4: '#eab308',
      accent5: '#0284c7',
      accent6: '#16a34a',
    }[val];
    if (fallback) return fallback;
  }
  return '';
}

function readXfrm(spPr) {
  const xfrm = firstChild(spPr, 'xfrm');
  if (!xfrm) return null;
  const off = firstChild(xfrm, 'off');
  const ext = firstChild(xfrm, 'ext');
  if (!off || !ext) return null;
  const x = Number(getAttr(off, 'x'));
  const y = Number(getAttr(off, 'y'));
  const cx = Number(getAttr(ext, 'cx'));
  const cy = Number(getAttr(ext, 'cy'));
  if (![x, y, cx, cy].every(Number.isFinite) || cx <= 0 || cy <= 0) return null;
  return { x, y, cx, cy };
}

function parseParagraphs(txBody) {
  const paragraphs = [];
  for (const p of childElements(txBody, 'p')) {
    const pPr = firstChild(p, 'pPr');
    const algn = getAttr(pPr, 'algn') || 'l';
    const lvl = Number(getAttr(pPr, 'lvl') || 0) || 0;
    const hasBullet = Boolean(pPr && (firstChild(pPr, 'buChar') || firstChild(pPr, 'buAutoNum')));
    const runs = [];

    for (const child of childElements(p)) {
      const name = localNameOf(child);
      if (name === 'r' || name === 'fld') {
        const rPr = firstChild(child, 'rPr');
        const tNode = firstChild(child, 't');
        const text = tNode ? tNode.textContent || '' : '';
        if (!text) continue;
        const szRaw = Number(getAttr(rPr, 'sz'));
        const fontPt = Number.isFinite(szRaw) && szRaw > 0 ? szRaw / 100 : 0;
        const bold = getAttr(rPr, 'b') === '1' || getAttr(rPr, 'b') === 'true';
        const italic = getAttr(rPr, 'i') === '1' || getAttr(rPr, 'i') === 'true';
        const color = readSrgbColor(rPr);
        runs.push({ text, fontPt, bold, italic, color });
      } else if (name === 'br') {
        runs.push({ text: '\n', fontPt: 0, bold: false, italic: false, color: '' });
      }
    }

    if (runs.length > 0) {
      paragraphs.push({ algn, lvl, hasBullet, runs });
    }
  }
  return paragraphs;
}

function parseTable(tblNode) {
  const rows = [];
  for (const tr of childElements(tblNode, 'tr')) {
    const cells = [];
    for (const tc of childElements(tr, 'tc')) {
      if (getAttr(tc, 'hMerge') === '1' || getAttr(tc, 'vMerge') === '1') continue;
      const colSpan = Number(getAttr(tc, 'gridSpan')) || 1;
      const rowSpan = Number(getAttr(tc, 'rowSpan')) || 1;
      const txBody = firstChild(tc, 'txBody');
      const text = txBody
        ? findDescendants(txBody, 't')
            .map((t) => t.textContent || '')
            .join('')
            .trim()
        : '';
      const tcPr = firstChild(tc, 'tcPr');
      const bg = readSrgbColor(tcPr);
      cells.push({ text, colSpan, rowSpan, bg });
    }
    if (cells.length > 0) rows.push(cells);
  }
  return rows;
}

function mapBox(box, slideW, slideH, groupTransform) {
  let { x, y, cx, cy } = box;
  if (groupTransform) {
    const { gx, gy, gcx, gcy, chx, chy, chcx, chcy } = groupTransform;
    const sx = chcx > 0 ? gcx / chcx : 1;
    const sy = chcy > 0 ? gcy / chcy : 1;
    x = gx + (x - chx) * sx;
    y = gy + (y - chy) * sy;
    cx = cx * sx;
    cy = cy * sy;
  }
  return {
    left: Math.max(0, Math.min(100, (x / slideW) * 100)),
    top: Math.max(0, Math.min(100, (y / slideH) * 100)),
    width: Math.max(1, Math.min(100, (cx / slideW) * 100)),
    height: Math.max(1, Math.min(100, (cy / slideH) * 100)),
  };
}

/**
 * Parse a `.pptx` ArrayBuffer into lightweight slide descriptors.
 * Caller MUST invoke `result.dispose()` on unmount to revoke image blob URLs.
 *
 * @param {ArrayBuffer} buffer
 * @returns {Promise<{
 *   width: number,
 *   height: number,
 *   aspectRatio: number,
 *   slides: Array<{ index: number, background: string, bgImageUrl: string, items: Array<object> }>,
 *   dispose: () => void,
 * }>}
 */
/**
 * Parse a streaming PPTX XML manifest returned by `/dsh-fast-office/pptx-manifest`,
 * resolving embedded media to lazy on-demand entry URLs (zero 35 MB upfront download).
 *
 * @param {Record<string, string>} files
 * @param {(zipPath: string) => string} mediaUrlFor
 */
export async function parsePptxManifest(files, mediaUrlFor) {
  const getXml = (p) => (files && typeof files[p] === 'string' ? files[p] : null);
  const loadMediaUrl = async (zipPath) => {
    if (!zipPath) return '';
    const ext = (zipPath.split('.').pop() || '').toLowerCase();
    if (ext === 'emf' || ext === 'wmf') return '';
    return mediaUrlFor(zipPath);
  };
  return buildDeckFromEntries({
    getXml,
    listSlidePaths: () =>
      Object.keys(files || {}).filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p)),
    loadMediaUrl,
    dispose: () => {},
  });
}

export async function parsePptxPreview(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const objectUrls = [];
  const mediaCache = new Map();

  const loadMediaUrl = async (zipPath) => {
    if (!zipPath) return '';
    if (mediaCache.has(zipPath)) return mediaCache.get(zipPath);
    const entry = zip.file(zipPath);
    if (!entry) return '';
    const ext = (zipPath.split('.').pop() || '').toLowerCase();
    const mime = MIME_BY_EXT[ext] || 'application/octet-stream';
    if (ext === 'emf' || ext === 'wmf') {
      mediaCache.set(zipPath, '');
      return '';
    }
    const bytes = await entry.async('uint8array');
    const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
    objectUrls.push(url);
    mediaCache.set(zipPath, url);
    return url;
  };

  return buildDeckFromEntries({
    getXml: async (p) => {
      const e = zip.file(p);
      return e ? e.async('text') : null;
    },
    listSlidePaths: () => {
      const out = [];
      zip.forEach((relativePath) => {
        if (/^ppt\/slides\/slide\d+\.xml$/i.test(relativePath)) out.push(relativePath);
      });
      return out;
    },
    loadMediaUrl,
    dispose: () => {
      for (const url of objectUrls) {
        try {
          URL.revokeObjectURL(url);
        } catch {
          /* ignore */
        }
      }
    },
  });
}

async function buildDeckFromEntries({ getXml, listSlidePaths, loadMediaUrl, dispose }) {
  let slideW = DEFAULT_CX;
  let slideH = DEFAULT_CY;
  const slidePaths = [];

  const presXml = await getXml('ppt/presentation.xml');
  const presRelsXml = await getXml('ppt/_rels/presentation.xml.rels');
  const presRels = presRelsXml ? parseRels(presRelsXml, 'ppt') : new Map();

  if (presXml) {
    const presDoc = parseXml(presXml);
    if (presDoc) {
      const sldSz = findDescendants(presDoc.documentElement, 'sldSz')[0];
      if (sldSz) {
        const cx = Number(getAttr(sldSz, 'cx'));
        const cy = Number(getAttr(sldSz, 'cy'));
        if (Number.isFinite(cx) && cx > 0 && Number.isFinite(cy) && cy > 0) {
          slideW = cx;
          slideH = cy;
        }
      }
      for (const sldId of findDescendants(presDoc.documentElement, 'sldId')) {
        const rId = getAttr(sldId, 'id');
        const target = presRels.get(rId);
        if (target && (await getXml(target)) !== null) slidePaths.push(target);
      }
    }
  }

  if (slidePaths.length === 0) {
    slidePaths.push(...listSlidePaths());
    slidePaths.sort((a, b) => {
      const na = Number((a.match(/slide(\d+)\.xml/i) || [])[1] || 0);
      const nb = Number((b.match(/slide(\d+)\.xml/i) || [])[1] || 0);
      return na - nb;
    });
  }

  const slides = [];
  for (let i = 0; i < slidePaths.length; i += 1) {
    const slidePath = slidePaths[i];
    const slideXml = await getXml(slidePath);
    if (!slideXml) continue;
    const slideDoc = parseXml(slideXml);
    if (!slideDoc) continue;

    const slideFile = slidePath.split('/').pop();
    const relsPath = `${dirOf(slidePath)}/_rels/${slideFile}.rels`;
    const relsXml = await getXml(relsPath);
    const rels = relsXml ? parseRels(relsXml, dirOf(slidePath)) : new Map();

    let background = '#ffffff';
    let bgImageUrl = '';
    const bgNode = findDescendants(slideDoc.documentElement, 'bg')[0];
    if (bgNode) {
      const bgPr = firstChild(bgNode, 'bgPr');
      if (bgPr) {
        const bgColor = readSrgbColor(bgPr);
        if (bgColor) background = bgColor;
        const blipFill = firstChild(bgPr, 'blipFill');
        const blip = blipFill ? firstChild(blipFill, 'blip') : null;
        const embed = getAttr(blip, 'embed');
        if (embed && rels.has(embed)) {
          bgImageUrl = await loadMediaUrl(rels.get(embed));
        }
      }
    }

    const items = [];
    const spTree = findDescendants(slideDoc.documentElement, 'spTree')[0];

    const collectFromTree = async (container, groupTransform) => {
      if (!container) return;
      for (const child of childElements(container)) {
        const tag = localNameOf(child);

        if (tag === 'grpSp') {
          const grpSpPr = firstChild(child, 'grpSpPr');
          const xfrm = grpSpPr ? firstChild(grpSpPr, 'xfrm') : null;
          let nextGroup = groupTransform;
          if (xfrm) {
            const off = firstChild(xfrm, 'off');
            const ext = firstChild(xfrm, 'ext');
            const chOff = firstChild(xfrm, 'chOff');
            const chExt = firstChild(xfrm, 'chExt');
            if (off && ext && chOff && chExt) {
              const gx = Number(getAttr(off, 'x')) || 0;
              const gy = Number(getAttr(off, 'y')) || 0;
              const gcx = Number(getAttr(ext, 'cx')) || 0;
              const gcy = Number(getAttr(ext, 'cy')) || 0;
              const chx = Number(getAttr(chOff, 'x')) || 0;
              const chy = Number(getAttr(chOff, 'y')) || 0;
              const chcx = Number(getAttr(chExt, 'cx')) || gcx;
              const chcy = Number(getAttr(chExt, 'cy')) || gcy;
              if (gcx > 0 && gcy > 0) {
                nextGroup = { gx, gy, gcx, gcy, chx, chy, chcx, chcy };
              }
            }
          }
          await collectFromTree(child, nextGroup);
          continue;
        }

        if (tag === 'pic') {
          const spPr = firstChild(child, 'spPr');
          const box = readXfrm(spPr);
          const blipFill = firstChild(child, 'blipFill');
          const blip = blipFill ? firstChild(blipFill, 'blip') : null;
          const embed = getAttr(blip, 'embed');
          const mediaPath = embed ? rels.get(embed) : '';
          const url = await loadMediaUrl(mediaPath);
          if (url && box) {
            items.push({ kind: 'image', box: mapBox(box, slideW, slideH, groupTransform), url });
          }
          continue;
        }

        if (tag === 'sp') {
          const spPr = firstChild(child, 'spPr');
          const txBody = firstChild(child, 'txBody');
          const paragraphs = txBody ? parseParagraphs(txBody) : [];
          const fill = readSrgbColor(spPr);
          const box = readXfrm(spPr);
          const nvSpPr = firstChild(child, 'nvSpPr');
          const nvPr = nvSpPr ? firstChild(nvSpPr, 'nvPr') : null;
          const ph = nvPr ? firstChild(nvPr, 'ph') : null;
          const phType = getAttr(ph, 'type');

          if (paragraphs.length === 0 && !fill) continue;
          const rect = box
            ? mapBox(box, slideW, slideH, groupTransform)
            : phType === 'title' || phType === 'ctrTitle'
              ? { left: 6, top: 8, width: 88, height: 18 }
              : phType === 'subTitle'
                ? { left: 10, top: 30, width: 80, height: 14 }
                : { left: 6, top: 26, width: 88, height: 64 };

          items.push({
            kind: 'text',
            box: rect,
            fill,
            isTitle: phType === 'title' || phType === 'ctrTitle',
            paragraphs,
          });
          continue;
        }

        if (tag === 'graphicFrame') {
          const xfrm = firstChild(child, 'xfrm');
          let box = null;
          if (xfrm) {
            const off = firstChild(xfrm, 'off');
            const ext = firstChild(xfrm, 'ext');
            if (off && ext) {
              const x = Number(getAttr(off, 'x'));
              const y = Number(getAttr(off, 'y'));
              const cx = Number(getAttr(ext, 'cx'));
              const cy = Number(getAttr(ext, 'cy'));
              if ([x, y, cx, cy].every(Number.isFinite) && cx > 0 && cy > 0) {
                box = { x, y, cx, cy };
              }
            }
          }
          const tbl = findDescendants(child, 'tbl')[0];
          if (tbl) {
            const rows = parseTable(tbl);
            if (rows.length > 0) {
              items.push({
                kind: 'table',
                box: box
                  ? mapBox(box, slideW, slideH, groupTransform)
                  : { left: 5, top: 20, width: 90, height: 65 },
                rows,
              });
            }
          }
        }
      }
    };

    await collectFromTree(spTree, null);
    slides.push({ index: i + 1, background, bgImageUrl, items });
  }

  return {
    width: slideW,
    height: slideH,
    aspectRatio: slideW / slideH,
    slides,
    dispose,
  };
}
