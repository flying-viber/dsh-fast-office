// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Pack a trimmed, pre-compressed offline Draw.io webapp into `sdk/drawio/`.
 *
 * Keeps the complete interactive editor + common stencils + zh/en locales,
 * strips unused non-zh/en resource bundles, and gzip-9 pre-compresses text
 * assets so `host/index.js` can stream them at zero CPU cost.
 *
 * Usage:
 *   node build/pack-drawio.mjs [sourceDir]
 */

import { mkdir, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { dirname, extname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gzipSync } from 'node:zlib';

const ROOT = resolve(fileURLToPath(new URL('..', import.meta.url)));
const DEFAULT_SRC = resolve(ROOT, '..', 'drawio-webapp', 'drawio');
const SRC_DIR = resolve(process.argv[2] || process.env.DRAWIO_SOURCE_DIR || DEFAULT_SRC);
const OUT_DIR = join(ROOT, 'sdk', 'drawio');

const COMPRESS_EXTS = new Set([
  '.js', '.mjs', '.css', '.html', '.htm', '.json', '.xml', '.svg', '.txt', '.properties', '.xsl',
]);
const MIN_COMPRESS_BYTES = 1024;

function shouldSkip(relPosix) {
  // Keep default (English) and Chinese locale bundles; drop other language packs.
  if (relPosix.startsWith('resources/dia_')) {
    return !(
      relPosix === 'resources/dia_zh.txt' ||
      relPosix === 'resources/dia_zh-tw.txt' ||
      relPosix === 'resources/dia_en.txt'
    );
  }
  if (relPosix.startsWith('resources/help_')) {
    return !(relPosix === 'resources/help_zh.txt' || relPosix === 'resources/help_en.txt');
  }
  return false;
}

async function walk(dir) {
  const out = [];
  const entries = await readdir(dir, { withFileTypes: true });
  for (const entry of entries) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) {
      out.push(...(await walk(full)));
    } else if (entry.isFile()) {
      out.push(full);
    }
  }
  return out;
}

async function main() {
  const srcInfo = await stat(SRC_DIR).catch(() => null);
  if (!srcInfo || !srcInfo.isDirectory()) {
    throw new Error(`Draw.io source directory not found: ${SRC_DIR}`);
  }

  await rm(OUT_DIR, { recursive: true, force: true });
  await mkdir(OUT_DIR, { recursive: true });

  const files = await walk(SRC_DIR);
  let kept = 0;
  let skipped = 0;
  let gzCount = 0;
  let totalRaw = 0;
  let totalOut = 0;

  for (const srcPath of files) {
    const rel = relative(SRC_DIR, srcPath);
    const relPosix = rel.replace(/\\/g, '/');
    if (shouldSkip(relPosix)) {
      skipped += 1;
      continue;
    }

    const raw = await readFile(srcPath);
    totalRaw += raw.length;
    const dstBase = join(OUT_DIR, rel);
    await mkdir(dirname(dstBase), { recursive: true });

    const ext = extname(srcPath).toLowerCase();
    if (COMPRESS_EXTS.has(ext) && raw.length >= MIN_COMPRESS_BYTES) {
      const gz = gzipSync(raw, { level: 9 });
      if (gz.length < raw.length * 0.95) {
        await writeFile(`${dstBase}.gz`, gz);
        totalOut += gz.length;
        gzCount += 1;
        kept += 1;
        continue;
      }
    }

    await writeFile(dstBase, raw);
    totalOut += raw.length;
    kept += 1;
  }

  console.log(
    `[dsh-fast-office] packed Draw.io SDK: ${kept} files (${gzCount} .gz, ${skipped} skipped) · ` +
    `${(totalRaw / 1024 / 1024).toFixed(2)} MiB raw -> ${(totalOut / 1024 / 1024).toFixed(2)} MiB on disk`,
  );
}

main().catch((err) => {
  console.error('[dsh-fast-office] pack-drawio failed:', err);
  process.exit(1);
});
