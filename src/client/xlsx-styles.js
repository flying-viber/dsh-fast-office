// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Pure-JS OOXML style extractor for Excel (.xlsx / .xlsm) fast preview.
 *
 * SheetJS Community Edition (`xlsx`) does not populate font styles (bold,
 * italic, underline, strike, color, size), alignments, borders, theme/tint
 * colors, or rich-text runs in `cell.s`. This module reads `xl/styles.xml`,
 * `xl/theme/theme1.xml`, `xl/sharedStrings.xml`, `xl/workbook.xml`, and each
 * worksheet XML directly from the OOXML ZIP archive via JSZip so that
 * `XlsxFastPreview` renders cell formatting faithfully.
 *
 * Designed to work identically in browsers and Node.js unit tests without
 * relying on DOMParser.
 */
import JSZip from 'jszip';

// Standard BIFF8 / OOXML indexed color palette (indices 0..63).
// Indices 64 (system foreground) and 65 (system background) are handled as auto.
const STANDARD_INDEXED_COLORS = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];

// Default Office theme colors (indices 0..11 in SpreadsheetML order:
// lt1, dk1, lt2, dk2, accent1..accent6, hlink, folHlink).
const DEFAULT_THEME_COLORS = [
  'FFFFFF', '000000', 'E7E6E6', '44546A',
  '4472C4', 'ED7D31', 'A5A5A5', 'FFC000',
  '5B9BD5', '70AD47', '0563C1', '954F72',
];

const THEME_COLOR_SLOTS = [
  'lt1', 'dk1', 'lt2', 'dk2',
  'accent1', 'accent2', 'accent3', 'accent4',
  'accent5', 'accent6', 'hlink', 'folHlink',
];

// ── Minimal, dependency-free XML parser ────────────────────────────────────

function decodeXmlEntities(str) {
  if (!str || str.indexOf('&') === -1) return str;
  return str.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (m, code) => {
    if (code === 'amp') return '&';
    if (code === 'lt') return '<';
    if (code === 'gt') return '>';
    if (code === 'quot') return '"';
    if (code === 'apos') return "'";
    if (code[0] === '#') {
      const num = code[1] === 'x' || code[1] === 'X'
        ? parseInt(code.slice(2), 16)
        : parseInt(code.slice(1), 10);
      if (Number.isFinite(num) && num > 0) {
        try {
          return String.fromCodePoint(num);
        } catch {
          return m;
        }
      }
    }
    return m;
  });
}

function stripNs(name) {
  const idx = name.indexOf(':');
  return idx >= 0 ? name.slice(idx + 1) : name;
}

function parseAttrs(attrText) {
  const attrs = {};
  if (!attrText) return attrs;
  const re = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let match;
  while ((match = re.exec(attrText)) !== null) {
    const rawName = match[1];
    const val = decodeXmlEntities(match[2] !== undefined ? match[2] : match[3]);
    attrs[rawName] = val;
    const local = stripNs(rawName);
    if (local !== rawName && !(local in attrs)) {
      attrs[local] = val;
    }
  }
  return attrs;
}

/**
 * Parse a small-to-medium OOXML document into a lightweight element tree:
 * `{ name, attrs, children, text }`.
 */
function parseXmlTree(xml) {
  if (!xml) return null;
  const root = { name: '#root', attrs: {}, children: [], text: '' };
  const stack = [root];
  let pos = 0;
  const len = xml.length;

  while (pos < len) {
    const lt = xml.indexOf('<', pos);
    if (lt === -1) {
      const tail = xml.slice(pos);
      if (tail) stack[stack.length - 1].text += decodeXmlEntities(tail);
      break;
    }
    if (lt > pos) {
      stack[stack.length - 1].text += decodeXmlEntities(xml.slice(pos, lt));
    }

    // Comment
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      pos = end === -1 ? len : end + 3;
      continue;
    }
    // CDATA
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      const text = end === -1 ? xml.slice(lt + 9) : xml.slice(lt + 9, end);
      stack[stack.length - 1].text += text;
      pos = end === -1 ? len : end + 3;
      continue;
    }
    // Processing instruction or DOCTYPE
    if (xml[lt + 1] === '?' || xml[lt + 1] === '!') {
      const end = xml.indexOf('>', lt + 2);
      pos = end === -1 ? len : end + 1;
      continue;
    }

    const gt = xml.indexOf('>', lt + 1);
    if (gt === -1) break;
    const tagBody = xml.slice(lt + 1, gt);
    pos = gt + 1;

    // Closing tag
    if (tagBody[0] === '/') {
      const closeName = stripNs(tagBody.slice(1).trim());
      for (let i = stack.length - 1; i >= 1; i -= 1) {
        if (stack[i].name === closeName) {
          stack.length = i;
          break;
        }
      }
      continue;
    }

    const selfClosing = tagBody[tagBody.length - 1] === '/';
    const inner = selfClosing ? tagBody.slice(0, -1).trim() : tagBody.trim();
    const spaceIdx = inner.search(/[\s/]/);
    const rawName = spaceIdx === -1 ? inner : inner.slice(0, spaceIdx);
    const attrPart = spaceIdx === -1 ? '' : inner.slice(spaceIdx + 1);
    const node = {
      name: stripNs(rawName),
      attrs: parseAttrs(attrPart),
      children: [],
      text: '',
    };
    stack[stack.length - 1].children.push(node);
    if (!selfClosing) {
      stack.push(node);
    }
  }

  return root.children[0] || null;
}

function childOf(node, name) {
  if (!node || !node.children) return null;
  for (let i = 0; i < node.children.length; i += 1) {
    if (node.children[i].name === name) return node.children[i];
  }
  return null;
}

function childrenOf(node, name) {
  if (!node || !node.children) return [];
  if (!name) return node.children;
  const out = [];
  for (let i = 0; i < node.children.length; i += 1) {
    if (node.children[i].name === name) out.push(node.children[i]);
  }
  return out;
}

function findFirst(node, name) {
  if (!node) return null;
  if (node.name === name) return node;
  for (let i = 0; i < node.children.length; i += 1) {
    const found = findFirst(node.children[i], name);
    if (found) return found;
  }
  return null;
}

// ── Color math (RGB / HSL / tint / luminance) ──────────────────────────────

function clamp01(v) {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}

function applyTint(hex6, tint) {
  const t = Number(tint);
  if (!Number.isFinite(t) || t === 0) return hex6;
  const r = parseInt(hex6.slice(0, 2), 16) / 255;
  const g = parseInt(hex6.slice(2, 4), 16) / 255;
  const b = parseInt(hex6.slice(4, 6), 16) / 255;

  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;

  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = ((g - b) / d + (g < b ? 6 : 0)) / 6;
    else if (max === g) h = ((b - r) / d + 2) / 6;
    else h = ((r - g) / d + 4) / 6;
  }

  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  l = clamp01(l);

  const hue2rgb = (p, q, u) => {
    let uu = u;
    if (uu < 0) uu += 1;
    if (uu > 1) uu -= 1;
    if (uu < 1 / 6) return p + (q - p) * 6 * uu;
    if (uu < 1 / 2) return q;
    if (uu < 2 / 3) return p + (q - p) * (2 / 3 - uu) * 6;
    return p;
  };

  let nr;
  let ng;
  let nb;
  if (s === 0) {
    nr = l;
    ng = l;
    nb = l;
  } else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    nr = hue2rgb(p, q, h + 1 / 3);
    ng = hue2rgb(p, q, h);
    nb = hue2rgb(p, q, h - 1 / 3);
  }

  const toHex = (c) => Math.round(clamp01(c) * 255).toString(16).padStart(2, '0');
  return (toHex(nr) + toHex(ng) + toHex(nb)).toUpperCase();
}

function relativeLuminance(hex) {
  const clean = hex.replace(/^#/, '');
  if (clean.length !== 6) return 0.5;
  const ch = (idx) => {
    const v = parseInt(clean.slice(idx, idx + 2), 16) / 255;
    return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * ch(0) + 0.7152 * ch(2) + 0.0722 * ch(4);
}

function normalizeHex6(raw) {
  if (!raw) return null;
  const hex = String(raw).trim().replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{8}$/.test(hex)) {
    return hex.slice(2);
  }
  if (/^[0-9A-F]{6}$/.test(hex)) {
    return hex;
  }
  return null;
}

/**
 * Resolve an OOXML `<color>`, `<fgColor>`, or `<bgColor>` element to:
 * `{ hex: '#RRGGBB', isDefaultDark: boolean } | null`
 */
function resolveOoxmlColor(node, themeColors, indexedColors) {
  if (!node || !node.attrs) return null;
  const { attrs } = node;
  if (attrs.auto === '1' || attrs.auto === 'true') return null;

  let hex6 = null;
  let isDefaultDark = false;

  if (attrs.rgb) {
    hex6 = normalizeHex6(attrs.rgb);
    if (hex6 === '000000') isDefaultDark = true;
  } else if (attrs.theme !== undefined) {
    const idx = parseInt(attrs.theme, 10);
    if (Number.isFinite(idx) && idx >= 0 && idx < themeColors.length) {
      hex6 = themeColors[idx];
      if (idx === 1 && !attrs.tint) isDefaultDark = true;
    }
  } else if (attrs.indexed !== undefined) {
    const idx = parseInt(attrs.indexed, 10);
    if (idx === 64 || idx === 65) return null;
    if (Number.isFinite(idx) && idx >= 0 && idx < indexedColors.length) {
      hex6 = indexedColors[idx];
      if (hex6 === '000000') isDefaultDark = true;
    }
  }

  if (!hex6) return null;
  if (attrs.tint !== undefined) {
    const t = parseFloat(attrs.tint);
    if (Number.isFinite(t) && t !== 0) {
      hex6 = applyTint(hex6, t);
      isDefaultDark = false;
    }
  }

  return { hex: `#${hex6}`, isDefaultDark };
}

// ── OOXML part parsers ─────────────────────────────────────────────────────

function parseThemeColors(themeXml) {
  const colors = [...DEFAULT_THEME_COLORS];
  if (!themeXml) return colors;
  const doc = parseXmlTree(themeXml);
  const scheme = findFirst(doc, 'clrScheme');
  if (!scheme) return colors;

  for (let i = 0; i < THEME_COLOR_SLOTS.length; i += 1) {
    const slotNode = childOf(scheme, THEME_COLOR_SLOTS[i]);
    if (!slotNode) continue;
    const srgb = childOf(slotNode, 'srgbClr');
    if (srgb && srgb.attrs.val) {
      const hex = normalizeHex6(srgb.attrs.val);
      if (hex) {
        colors[i] = hex;
        continue;
      }
    }
    const sys = childOf(slotNode, 'sysClr');
    if (sys) {
      const hex = normalizeHex6(sys.attrs.lastClr);
      if (hex) {
        colors[i] = hex;
      } else if (sys.attrs.val === 'window') {
        colors[i] = 'FFFFFF';
      } else if (sys.attrs.val === 'windowText') {
        colors[i] = '000000';
      }
    }
  }
  return colors;
}

function isBoolTagOn(node) {
  if (!node) return false;
  const val = node.attrs && node.attrs.val;
  if (val === undefined) return true;
  return val !== '0' && val !== 'false' && val !== 'none';
}

function parseFontNode(fontNode, themeColors, indexedColors) {
  if (!fontNode) return {};
  const bNode = childOf(fontNode, 'b');
  const iNode = childOf(fontNode, 'i');
  const uNode = childOf(fontNode, 'u');
  const sNode = childOf(fontNode, 'strike');
  const szNode = childOf(fontNode, 'sz');
  const nameNode = childOf(fontNode, 'name') || childOf(fontNode, 'rFont');
  const colorNode = childOf(fontNode, 'color');

  const sizePt = szNode && szNode.attrs.val ? parseFloat(szNode.attrs.val) : null;
  const color = resolveOoxmlColor(colorNode, themeColors, indexedColors);

  return {
    bold: isBoolTagOn(bNode),
    italic: isBoolTagOn(iNode),
    underline: isBoolTagOn(uNode),
    strike: isBoolTagOn(sNode),
    sizePt: Number.isFinite(sizePt) && sizePt > 0 ? sizePt : null,
    name: nameNode && nameNode.attrs.val ? nameNode.attrs.val : null,
    color,
  };
}

function parseFillNode(fillNode, themeColors, indexedColors) {
  if (!fillNode) return null;
  const pattern = childOf(fillNode, 'patternFill');
  if (pattern) {
    const type = (pattern.attrs.patternType || '').toLowerCase();
    if (!type || type === 'none') return null;
    const fg = resolveOoxmlColor(childOf(pattern, 'fgColor'), themeColors, indexedColors);
    const bg = resolveOoxmlColor(childOf(pattern, 'bgColor'), themeColors, indexedColors);
    if (type === 'solid') {
      return fg ? fg.hex : bg ? bg.hex : null;
    }
    if (type === 'gray125' && !fg && !bg) {
      return null;
    }
    return (bg && bg.hex) || (fg && fg.hex) || null;
  }

  const grad = childOf(fillNode, 'gradientFill');
  if (grad) {
    const stops = childrenOf(grad, 'stop');
    for (const stop of stops) {
      const c = resolveOoxmlColor(childOf(stop, 'color'), themeColors, indexedColors);
      if (c) return c.hex;
    }
  }
  return null;
}

function borderStyleToCss(ooxmlStyle) {
  switch (ooxmlStyle) {
    case 'thin':
    case 'hair':
      return '1px solid';
    case 'medium':
      return '2px solid';
    case 'thick':
      return '3px solid';
    case 'double':
      return '3px double';
    case 'dotted':
      return '1px dotted';
    case 'dashed':
    case 'dashDot':
    case 'dashDotDot':
    case 'slantDashDot':
      return '1px dashed';
    case 'mediumDashed':
    case 'mediumDashDot':
    case 'mediumDashDotDot':
      return '2px dashed';
    default:
      return null;
  }
}

function parseBorderSide(sideNode, themeColors, indexedColors) {
  if (!sideNode || !sideNode.attrs.style) return null;
  const base = borderStyleToCss(sideNode.attrs.style);
  if (!base) return null;
  const color = resolveOoxmlColor(childOf(sideNode, 'color'), themeColors, indexedColors);
  const cssColor = color && !color.isDefaultDark
    ? color.hex
    : 'var(--dsw-alias-border-l2, #999)';
  return `${base} ${cssColor}`;
}

function parseBorderNode(borderNode, themeColors, indexedColors) {
  if (!borderNode) return null;
  const top = parseBorderSide(childOf(borderNode, 'top'), themeColors, indexedColors);
  const right = parseBorderSide(childOf(borderNode, 'right'), themeColors, indexedColors);
  const bottom = parseBorderSide(childOf(borderNode, 'bottom'), themeColors, indexedColors);
  const left = parseBorderSide(childOf(borderNode, 'left'), themeColors, indexedColors);
  if (!top && !right && !bottom && !left) return null;
  return { top, right, bottom, left };
}

function parseAlignmentNode(alignNode) {
  if (!alignNode || !alignNode.attrs) return null;
  const { horizontal, vertical, wrapText, indent } = alignNode.attrs;
  const out = {};

  if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right' || horizontal === 'justify') {
    out.textAlign = horizontal;
  } else if (horizontal === 'centerContinuous') {
    out.textAlign = 'center';
  } else if (horizontal === 'distributed') {
    out.textAlign = 'justify';
  }

  if (vertical === 'top') out.verticalAlign = 'top';
  else if (vertical === 'center') out.verticalAlign = 'middle';
  else if (vertical === 'bottom') out.verticalAlign = 'bottom';

  if (wrapText === '1' || wrapText === 'true') {
    out.wrapText = true;
  }

  const indentNum = parseInt(indent, 10);
  if (Number.isFinite(indentNum) && indentNum > 0 && out.textAlign !== 'right') {
    out.paddingLeft = `${8 + indentNum * 12}px`;
  }

  return Object.keys(out).length > 0 ? out : null;
}

function buildFontCss(font, defaultFontPt, bgHex) {
  const css = {};
  if (!font) return css;

  if (font.bold) css.fontWeight = 700;
  if (font.italic) css.fontStyle = 'italic';

  if (font.underline && font.strike) css.textDecoration = 'underline line-through';
  else if (font.underline) css.textDecoration = 'underline';
  else if (font.strike) css.textDecoration = 'line-through';

  if (font.sizePt && (!defaultFontPt || Math.abs(font.sizePt - defaultFontPt) >= 0.5)) {
    css.fontSize = `${Math.max(10, Math.min(48, Math.round(font.sizePt * 1.18)))}px`;
  }

  if (font.color) {
    if (!font.color.isDefaultDark) {
      css.color = font.color.hex;
    } else if (bgHex && relativeLuminance(bgHex) > 0.45) {
      // Explicit light cell fill (e.g. yellow): force dark text so it remains
      // legible even when the host UI is in dark mode.
      css.color = '#111111';
    }
  } else if (bgHex && relativeLuminance(bgHex) > 0.45) {
    css.color = '#111111';
  }

  return css;
}

function parseStylesXml(stylesXml, themeColors) {
  const doc = parseXmlTree(stylesXml);
  if (!doc) return { cellXfCss: [], defaultFontPt: 11, themeColors, indexedColors: STANDARD_INDEXED_COLORS };

  // Optional custom indexed palette
  const indexedColors = [...STANDARD_INDEXED_COLORS];
  const colorsEl = childOf(doc, 'colors');
  const indexedEl = childOf(colorsEl, 'indexedColors');
  if (indexedEl) {
    const rgbNodes = childrenOf(indexedEl, 'rgbColor');
    for (let i = 0; i < rgbNodes.length; i += 1) {
      const hex = normalizeHex6(rgbNodes[i].attrs.rgb);
      if (hex) indexedColors[i] = hex;
    }
  }

  const fontsEl = childOf(doc, 'fonts');
  const fonts = childrenOf(fontsEl, 'font').map((n) => parseFontNode(n, themeColors, indexedColors));
  const defaultFontPt = (fonts[0] && fonts[0].sizePt) || 11;

  const fillsEl = childOf(doc, 'fills');
  const fills = childrenOf(fillsEl, 'fill').map((n) => parseFillNode(n, themeColors, indexedColors));

  const bordersEl = childOf(doc, 'borders');
  const borders = childrenOf(bordersEl, 'border').map((n) => parseBorderNode(n, themeColors, indexedColors));

  const cellXfsEl = childOf(doc, 'cellXfs');
  const xfNodes = childrenOf(cellXfsEl, 'xf');

  const cellXfCss = xfNodes.map((xf) => {
    const css = {};
    const fontId = parseInt(xf.attrs.fontId, 10);
    const fillId = parseInt(xf.attrs.fillId, 10);
    const borderId = parseInt(xf.attrs.borderId, 10);

    const bgHex = Number.isFinite(fillId) && fillId >= 0 ? fills[fillId] : null;
    if (bgHex) {
      css.backgroundColor = bgHex;
    }

    const font = Number.isFinite(fontId) && fontId >= 0 ? fonts[fontId] : null;
    Object.assign(css, buildFontCss(font, defaultFontPt, bgHex));

    const border = Number.isFinite(borderId) && borderId >= 0 ? borders[borderId] : null;
    if (border) {
      if (border.top) css.borderTop = border.top;
      if (border.right) css.borderRight = border.right;
      if (border.bottom) css.borderBottom = border.bottom;
      if (border.left) css.borderLeft = border.left;
    }

    const align = parseAlignmentNode(childOf(xf, 'alignment'));
    if (align) {
      if (align.textAlign) css.textAlign = align.textAlign;
      if (align.verticalAlign) css.verticalAlign = align.verticalAlign;
      if (align.paddingLeft) css.paddingLeft = align.paddingLeft;
      if (align.wrapText) {
        css.whiteSpace = 'pre-wrap';
        css.wordBreak = 'break-word';
        css.overflowWrap = 'anywhere';
      }
    }

    return Object.keys(css).length > 0 ? css : null;
  });

  return { cellXfCss, defaultFontPt, themeColors, indexedColors };
}

function parseRichRunsFromContainer(containerXml, styleCtx) {
  const doc = parseXmlTree(`<wrap>${containerXml}</wrap>`);
  if (!doc) return null;
  const rNodes = childrenOf(doc, 'r');
  if (rNodes.length === 0) return null;

  const runs = [];
  let hasStyledRun = false;
  for (const rNode of rNodes) {
    const tNode = childOf(rNode, 't');
    const text = tNode ? tNode.text : '';
    const rPr = childOf(rNode, 'rPr');
    let style = null;
    if (rPr) {
      const font = parseFontNode(rPr, styleCtx.themeColors, styleCtx.indexedColors);
      const css = buildFontCss(font, styleCtx.defaultFontPt, null);
      if (Object.keys(css).length > 0) {
        style = css;
        hasStyledRun = true;
      }
    }
    runs.push({ text, style });
  }
  return hasStyledRun ? runs : null;
}

/**
 * Scan `xl/sharedStrings.xml` and extract only `<si>` entries that contain
 * rich-text `<r>` runs (plain `<si><t>...</t></si>` entries are skipped for speed).
 * Returns `Map<number, Array<{ text: string, style: object | null }>>`.
 */
function parseRichSharedStrings(sstXml, styleCtx) {
  const richMap = new Map();
  if (!sstXml || sstXml.indexOf('<r>') === -1 && sstXml.indexOf('<r ') === -1 && sstXml.indexOf(':r>') === -1) {
    return richMap;
  }

  const siRe = /<(?:[A-Za-z_][\w.-]*:)?si(?:\s[^>]*)?>([\s\S]*?)<\/(?:[A-Za-z_][\w.-]*:)?si>/g;
  let idx = 0;
  let match;
  while ((match = siRe.exec(sstXml)) !== null) {
    const body = match[1];
    if (body.indexOf('<r>') !== -1 || body.indexOf('<r ') !== -1 || body.indexOf(':r>') !== -1) {
      const runs = parseRichRunsFromContainer(body, styleCtx);
      if (runs) richMap.set(idx, runs);
    }
    idx += 1;
  }
  return richMap;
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

function parseWorkbookSheets(workbookXml, relsXml) {
  const relMap = new Map();
  const relsDoc = parseXmlTree(relsXml);
  if (relsDoc) {
    for (const rel of childrenOf(relsDoc, 'Relationship')) {
      const id = rel.attrs.Id;
      const target = rel.attrs.Target;
      if (id && target) {
        relMap.set(id, resolveZipPath('xl', target));
      }
    }
  }

  const sheets = [];
  const wbDoc = parseXmlTree(workbookXml);
  const sheetsEl = findFirst(wbDoc, 'sheets');
  if (sheetsEl) {
    for (const sh of childrenOf(sheetsEl, 'sheet')) {
      const name = sh.attrs.name;
      const rId = sh.attrs['r:id'] || sh.attrs.id;
      const path = rId ? relMap.get(rId) : null;
      if (name && path) {
        sheets.push({ name, path });
      }
    }
  }
  return sheets;
}

/**
 * Fast regex scanner for a worksheet XML: extracts
 * - col-level default style indices (`<col min max style>`)
 * - row-level default style indices (`<row r s customFormat="1">`)
 * - cell-level style indices (`<c r="A1" s="5">`)
 * - cell-level rich-text runs (from sharedStrings or inlineStr `<is>`)
 */
function parseWorksheetStyles(sheetXml, styleCtx, richSharedStrings) {
  const colStyles = [];
  const rowStyles = new Map();
  const cellStyles = new Map();
  const cellRichRuns = new Map();

  if (!sheetXml) {
    return { colStyles, rowStyles, cellStyles, cellRichRuns };
  }

  // 1. <col min="1" max="3" style="2"/>
  const colRe = /<(?:[A-Za-z_][\w.-]*:)?col\s([^>]*?)\/?>/g;
  let m;
  while ((m = colRe.exec(sheetXml)) !== null) {
    const attrs = parseAttrs(m[1]);
    if (attrs.style !== undefined) {
      const styleIdx = parseInt(attrs.style, 10);
      const min = parseInt(attrs.min, 10);
      const max = parseInt(attrs.max, 10);
      if (Number.isFinite(styleIdx) && styleIdx > 0 && Number.isFinite(min) && Number.isFinite(max)) {
        colStyles.push({ min: min - 1, max: max - 1, styleIdx });
      }
    }
  }

  // 2. <row r="2" s="3" customFormat="1">
  const rowRe = /<(?:[A-Za-z_][\w.-]*:)?row\s([^>]*?)>/g;
  while ((m = rowRe.exec(sheetXml)) !== null) {
    const attrs = parseAttrs(m[1]);
    if (attrs.s !== undefined && (attrs.customFormat === '1' || attrs.customFormat === 'true')) {
      const rowNum = parseInt(attrs.r, 10);
      const styleIdx = parseInt(attrs.s, 10);
      if (Number.isFinite(rowNum) && rowNum > 0 && Number.isFinite(styleIdx) && styleIdx > 0) {
        rowStyles.set(rowNum - 1, styleIdx);
      }
    }
  }

  // 3. <c r="A1" s="5" t="s">...</c> or <c r="A1" s="5"/>
  const cellRe = /<(?:[A-Za-z_][\w.-]*:)?c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[A-Za-z_][\w.-]*:)?c>)/g;
  while ((m = cellRe.exec(sheetXml)) !== null) {
    const attrs = parseAttrs(m[1]);
    const ref = attrs.r;
    if (!ref) continue;

    if (attrs.s !== undefined) {
      const styleIdx = parseInt(attrs.s, 10);
      if (Number.isFinite(styleIdx) && styleIdx >= 0) {
        cellStyles.set(ref, styleIdx);
      }
    }

    const body = m[2];
    if (!body) continue;

    if (attrs.t === 's' && richSharedStrings.size > 0) {
      const vMatch = /<(?:[A-Za-z_][\w.-]*:)?v[^>]*>(\d+)<\/(?:[A-Za-z_][\w.-]*:)?v>/.exec(body);
      if (vMatch) {
        const sIdx = parseInt(vMatch[1], 10);
        const runs = richSharedStrings.get(sIdx);
        if (runs) cellRichRuns.set(ref, runs);
      }
    } else if (attrs.t === 'inlineStr' && (body.indexOf('<r>') !== -1 || body.indexOf('<r ') !== -1)) {
      const isMatch = /<(?:[A-Za-z_][\w.-]*:)?is[^>]*>([\s\S]*?)<\/(?:[A-Za-z_][\w.-]*:)?is>/.exec(body);
      if (isMatch) {
        const runs = parseRichRunsFromContainer(isMatch[1], styleCtx);
        if (runs) cellRichRuns.set(ref, runs);
      }
    }
  }

  return { colStyles, rowStyles, cellStyles, cellRichRuns };
}

function isZipBytes(bytes) {
  if (!bytes || bytes.byteLength < 4) return false;
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  return u8[0] === 0x50 && u8[1] === 0x4b && u8[2] === 0x03 && u8[3] === 0x04;
}

/**
 * Resolve the effective CSS style object for a cell `(r, c, addr)` in a sheet.
 */
export function resolveSheetCellStyle(sheetStyleData, r, c, addr) {
  if (!sheetStyleData) return null;
  const { cellXfCss, cellStyles, rowStyles, colStyles } = sheetStyleData;
  let styleIdx = cellStyles.get(addr);
  if (styleIdx === undefined) {
    styleIdx = rowStyles.get(r);
  }
  if (styleIdx === undefined && colStyles.length > 0) {
    for (let i = 0; i < colStyles.length; i += 1) {
      if (c >= colStyles[i].min && c <= colStyles[i].max) {
        styleIdx = colStyles[i].styleIdx;
        break;
      }
    }
  }
  if (styleIdx === undefined || styleIdx < 0 || styleIdx >= cellXfCss.length) {
    return null;
  }
  return cellXfCss[styleIdx] || null;
}

/**
 * Fallback style resolution from SheetJS `cell.s` (for non-OOXML formats like `.xls`).
 */
export function resolveSheetJsFallbackStyle(cell) {
  const s = cell && cell.s;
  if (!s || typeof s !== 'object') return null;
  const css = {};
  if (s.patternType && s.patternType !== 'none' && s.patternType !== 'gray125') {
    const fg = s.fgColor && normalizeHex6(s.fgColor.rgb);
    const bg = s.bgColor && normalizeHex6(s.bgColor.rgb);
    const hex6 = fg || bg;
    if (hex6) {
      css.backgroundColor = `#${hex6}`;
      if (relativeLuminance(hex6) > 0.45) {
        css.color = '#111111';
      }
    }
  }
  return Object.keys(css).length > 0 ? css : null;
}

/**
 * Extract per-sheet cell CSS styles and rich-text runs from an `.xlsx` buffer.
 * Returns `Map<sheetName, SheetStyleData>` or `null` for non-OOXML files (e.g. `.csv`, `.xls`).
 */
export async function extractXlsxStyles(bytes) {
  if (!isZipBytes(bytes)) return null;

  let zip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    return null;
  }

  const stylesEntry = zip.file('xl/styles.xml');
  const workbookEntry = zip.file('xl/workbook.xml');
  const relsEntry = zip.file('xl/_rels/workbook.xml.rels');
  if (!stylesEntry || !workbookEntry || !relsEntry) return null;

  const themeEntry = zip.file('xl/theme/theme1.xml');
  const sstEntry = zip.file('xl/sharedStrings.xml');

  const [stylesXml, workbookXml, relsXml, themeXml, sstXml] = await Promise.all([
    stylesEntry.async('string'),
    workbookEntry.async('string'),
    relsEntry.async('string'),
    themeEntry ? themeEntry.async('string') : Promise.resolve(null),
    sstEntry ? sstEntry.async('string') : Promise.resolve(null),
  ]);

  const themeColors = parseThemeColors(themeXml);
  const styleCtx = parseStylesXml(stylesXml, themeColors);
  const richSharedStrings = parseRichSharedStrings(sstXml, styleCtx);
  const sheets = parseWorkbookSheets(workbookXml, relsXml);

  const bySheetName = new Map();
  await Promise.all(
    sheets.map(async ({ name, path }) => {
      const entry = zip.file(path);
      if (!entry) return;
      const xml = await entry.async('string');
      const parsed = parseWorksheetStyles(xml, styleCtx, richSharedStrings);
      bySheetName.set(name, {
        cellXfCss: styleCtx.cellXfCss,
        ...parsed,
      });
    }),
  );

  return bySheetName;
}
