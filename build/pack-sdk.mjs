// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Build a trimmed, pre-compressed offline OnlyOffice static SDK under
 * `sdk/<version>/` so `dsh-fast-office` works out of the box in offline /
 * intranet environments with zero external CDN fetches.
 *
 * Strategy:
 * - Include core Word / Excel / PPT desktop editors, x2t WASM, libfont, spell
 *   engine, vendor scripts, and core Latin + CJK fonts.
 * - Drop 50+ unused locales (keep zh + en) and mobile/embed/forms-only apps.
 * - Pre-compress compressible assets with gzip level 9 (`<file>.gz`) so the
 *   npm package stays compact (~30-40 MB) and the host streams gzip at 0% CPU.
 *
 * Usage:
 *   node build/pack-sdk.mjs [--source <path-to-9.4.0-develop>] [--version 9.4.0-develop]
 */
import { createReadStream, promises as fsp } from 'node:fs';
import { dirname, extname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { gzip as gzipCallback } from 'node:zlib';

const gzipAsync = promisify(gzipCallback);
const ROOT = resolve(fileURLToPath(new URL('..', import.meta.url)));

const args = process.argv.slice(2);
function readArg(flag, fallback) {
  const idx = args.indexOf(flag);
  return idx >= 0 && args[idx + 1] ? args[idx + 1] : fallback;
}

const VERSION = readArg('--version', '9.4.0-develop');
const SOURCE = resolve(
  readArg(
    '--source',
    process.env.DSH_SDK_SOURCE ||
      resolve(ROOT, '..', 'oo-web-comp', 'public', 'packages', 'onlyoffice', VERSION),
  ),
);
const DEST = join(ROOT, 'sdk', VERSION);

const COMPRESSIBLE_EXTS = new Set([
  '.js', '.mjs', '.cjs', '.html', '.htm', '.css', '.json', '.map',
  '.wasm', '.xml', '.xsl', '.svg', '.txt', '.csv', '.ttf', '.otf', '.ttc', '',
]);

// Core Latin + CJK fonts used by OnlyOffice for English & Chinese documents.
const CORE_FONTS = new Set([
  '022', '024', '025', '026', '029', '030', '031', '032', '038', '039', '040', '041',
  '050', '056', '057', '058', '059', '060', '061', '062', '063',
  '081', '134', '135', '179', '182', '184',
]);

function shouldInclude(rel) {
  const norm = rel.replace(/\\/g, '/');

  // Top-level manifests
  if (norm === 'plugins.json' || norm === 'themes.json') return true;

  // x2t WASM converter
  if (norm === 'x2t/x2t.js' || norm === 'x2t/x2t.wasm') return true;

  // Core fonts (Latin + CJK)
  if (norm.startsWith('fonts/')) {
    const name = norm.slice('fonts/'.length);
    return CORE_FONTS.has(name);
  }

  // sdkjs core (word, cell, slide, common)
  if (norm.startsWith('sdkjs/')) {
    if (norm.includes('/help/') || norm.includes('/mobile/') || norm.includes('/embed/')) return false;
    if (/\.(map|cache)$/i.test(norm)) return false;
    if (/\/sdk-all\.bin$/i.test(norm)) return false;
    if (/@(3|1\.25)x\./i.test(norm)) return false;
    if (norm.startsWith('sdkjs/common/')) {
      if (norm.startsWith('sdkjs/common/SmartArts/')) return false;
      if (norm.startsWith('sdkjs/common/zlib/')) return false;
      if (norm.includes('fonts_thumbnail_') && !norm.includes('fonts_thumbnail_ea@2x')) return false;
      if (norm.startsWith('sdkjs/common/Images/fonts_thumbnail') && !norm.includes('fonts_thumbnail_ea@2x')) return false;
      return true;
    }
    if (norm.startsWith('sdkjs/slide/themes/')) {
      return norm === 'sdkjs/slide/themes/themes.js';
    }
    if (
      norm.startsWith('sdkjs/word/') ||
      norm.startsWith('sdkjs/cell/') ||
      norm.startsWith('sdkjs/slide/')
    ) {
      return true;
    }
    return false;
  }

  // web-apps
  if (norm.startsWith('web-apps/')) {
    if (/\.map$/i.test(norm)) return false;
    if (norm === 'web-apps/apps/api/documents/api.js') return true;
    // preload.html is neutered by host/index.js
    if (norm === 'web-apps/apps/api/documents/preload.html') return false;

    if (norm.startsWith('web-apps/vendor/')) {
      if (
        norm.startsWith('web-apps/vendor/requirejs/') ||
        norm.startsWith('web-apps/vendor/jquery/') ||
        norm.startsWith('web-apps/vendor/socketio/') ||
        norm.startsWith('web-apps/vendor/xregexp/') ||
        norm === 'web-apps/vendor/onlyoffice-cross-origin-bridge.js'
      ) {
        return true;
      }
      return false;
    }

    // Desktop editor apps only (common + word + excel + ppt)
    const appMatch = norm.match(
      /^web-apps\/apps\/(common|documenteditor|spreadsheeteditor|presentationeditor)\/main\/(.+)$/,
    );
    if (!appMatch) return false;
    const rest = appMatch[2];

    // Keep only zh and en locales / formula-lang
    if (rest.startsWith('locale/')) {
      return rest === 'locale/zh.json' || rest === 'locale/en.json';
    }
    if (rest.startsWith('resources/formula-lang/')) {
      return (
        rest === 'resources/formula-lang/zh.json' ||
        rest === 'resources/formula-lang/zh_desc.json' ||
        rest === 'resources/formula-lang/en.json' ||
        rest === 'resources/formula-lang/en_desc.json'
      );
    }
    // Skip help/docs/store/demo/less sources and redundant 3x/1.25x icons
    if (
      rest.startsWith('resources/help/') ||
      rest.includes('/less/') ||
      rest.endsWith('.less') ||
      rest.endsWith('.scss') ||
      /@(3|1\.25)x\./i.test(rest)
    ) {
      return false;
    }
    return true;
  }

  return false;
}

async function walk(dir, base = dir, out = []) {
  const entries = await fsp.readdir(dir, { withFileTypes: true });
  for (const entry of entries) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) {
      await walk(full, base, out);
    } else if (entry.isFile()) {
      const rel = relative(base, full).replace(/\\/g, '/');
      if (shouldInclude(rel)) out.push({ full, rel });
    }
  }
  return out;
}

async function main() {
  console.log(`[dsh-fast-office] packing trimmed SDK ${VERSION}`);
  console.log(`  source: ${SOURCE}`);
  console.log(`  dest:   ${DEST}`);

  const files = await walk(SOURCE);
  if (files.length === 0) {
    throw new Error(`No SDK files matched under ${SOURCE}`);
  }

  await fsp.rm(DEST, { recursive: true, force: true });
  await fsp.mkdir(DEST, { recursive: true });

  let rawTotal = 0;
  let outTotal = 0;
  let gzCount = 0;

  for (const { full, rel } of files) {
    let raw = await fsp.readFile(full);
    // Normalize TTC faceIndex > 0 to 0 for fonts not bundled in CORE_FONTS
    // (such as WenQuanYi Zen Hei Mono/Sharp in `217`, AR PL UKai in `054`, and
    // Asana Math in `055`). In offline mode these fall back to single-face TTF
    // files (`081` / `022`), where FT_Open_Face(..., faceIndex > 0) fails and
    // causes zero-advance overlapping glyphs (e.g. 宋体 / SimSun).
    if (rel === 'sdkjs/common/AllFonts.js') {
      const text = raw.toString('utf8').replace(
        /(\["[^"]+",\d+,)[1-9](,-1,-1,-1,-1,-1,-1\])/g,
        '$10$2',
      );
      raw = Buffer.from(text, 'utf8');
    }
    rawTotal += raw.length;
    const ext = extname(rel).toLowerCase();
    const destFile = join(DEST, ...rel.split('/'));
    await fsp.mkdir(dirname(destFile), { recursive: true });

    if (raw.length >= 1024 && COMPRESSIBLE_EXTS.has(ext)) {
      const gz = await gzipAsync(raw, { level: 9 });
      if (gz.length < raw.length * 0.95) {
        await fsp.writeFile(`${destFile}.gz`, gz);
        outTotal += gz.length;
        gzCount += 1;
        continue;
      }
    }

    await fsp.writeFile(destFile, raw);
    outTotal += raw.length;
  }

  console.log(
    `[dsh-fast-office] packed ${files.length} files (${gzCount} pre-compressed .gz): ` +
      `${(rawTotal / 1024 / 1024).toFixed(2)} MiB raw -> ${(outTotal / 1024 / 1024).toFixed(2)} MiB bundled`,
  );
}

main().catch((error) => {
  console.error('[dsh-fast-office] pack-sdk failed:', error);
  process.exitCode = 1;
});
