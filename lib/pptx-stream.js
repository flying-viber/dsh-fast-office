// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Zero-dependency ZIP central-directory reader for instant PPTX preview.
 *
 * A 35 MB `.pptx` is typically ~150 KB of slide XML + 34.8 MB of embedded
 * images across dozens of slides. Instead of forcing the browser to download
 * all 35 MB before rendering slide 1, the host reads the ZIP central directory
 * locally on disk (~10 ms), returns only the XML/rels manifest (~30 KB gzipped),
 * and serves individual `ppt/media/*` entries on demand for `<img loading="lazy">`.
 *
 * Uses only `node:*` builtins (required by the host static-import contract).
 */
import { promises as fsp } from 'node:fs'
import { extname, isAbsolute } from 'node:path'
import { promisify } from 'node:util'
import { gzip as gzipCallback, inflateRaw as inflateRawCallback } from 'node:zlib'

import { SaveError, resolveCwd, resolveTarget } from './save.js'

const gzipAsync = promisify(gzipCallback)
const inflateRawAsync = promisify(inflateRawCallback)

const EOCD_SIG = 0x06054b50
const CD_SIG = 0x02014b50
const LFH_SIG = 0x04034b50

const MEDIA_MIME = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.bmp': 'image/bmp',
}

/** Small LRU cache of parsed ZIP central directories keyed by `hostPath\0mtimeMs`. */
const cdCache = new Map()
const CD_CACHE_MAX = 16

async function readZipIndex(hostPath, size, mtimeMs) {
  const key = `${hostPath}\0${mtimeMs}\0${size}`
  const cached = cdCache.get(key)
  if (cached !== undefined) return cached

  const fh = await fsp.open(hostPath, 'r')
  try {
    const tailLen = Math.min(size, 65557)
    const tail = Buffer.allocUnsafe(tailLen)
    await fh.read(tail, 0, tailLen, size - tailLen)

    let eocdPos = -1
    for (let i = tailLen - 22; i >= 0; i -= 1) {
      if (tail.readUInt32LE(i) === EOCD_SIG) {
        eocdPos = i
        break
      }
    }
    if (eocdPos < 0) throw new SaveError('invalid-zip', 'not a valid PPTX/ZIP archive', 422)

    const cdSize = tail.readUInt32LE(eocdPos + 12)
    const cdOffset = tail.readUInt32LE(eocdPos + 16)
    if (cdOffset + cdSize > size) {
      throw new SaveError('invalid-zip', 'corrupt ZIP central directory', 422)
    }

    const cd = Buffer.allocUnsafe(cdSize)
    await fh.read(cd, 0, cdSize, cdOffset)

    const entries = new Map()
    let pos = 0
    while (pos + 46 <= cdSize) {
      if (cd.readUInt32LE(pos) !== CD_SIG) break
      const method = cd.readUInt16LE(pos + 10)
      const compSize = cd.readUInt32LE(pos + 20)
      const uncompSize = cd.readUInt32LE(pos + 24)
      const nameLen = cd.readUInt16LE(pos + 28)
      const extraLen = cd.readUInt16LE(pos + 30)
      const commentLen = cd.readUInt16LE(pos + 32)
      const localOffset = cd.readUInt32LE(pos + 42)
      const name = cd.toString('utf8', pos + 46, pos + 46 + nameLen).replace(/\\/g, '/')
      entries.set(name, { name, method, compSize, uncompSize, localOffset })
      pos += 46 + nameLen + extraLen + commentLen
    }

    cdCache.set(key, entries)
    while (cdCache.size > CD_CACHE_MAX) {
      const oldest = cdCache.keys().next()
      if (oldest.done) break
      cdCache.delete(oldest.value)
    }
    return entries
  } finally {
    await fh.close()
  }
}

async function readZipEntry(hostPath, entry) {
  const fh = await fsp.open(hostPath, 'r')
  try {
    const lfh = Buffer.allocUnsafe(30)
    await fh.read(lfh, 0, 30, entry.localOffset)
    if (lfh.readUInt32LE(0) !== LFH_SIG) {
      throw new SaveError('invalid-zip', 'corrupt ZIP local file header', 422)
    }
    const nameLen = lfh.readUInt16LE(26)
    const extraLen = lfh.readUInt16LE(28)
    const dataOffset = entry.localOffset + 30 + nameLen + extraLen
    const raw = Buffer.allocUnsafe(entry.compSize)
    await fh.read(raw, 0, entry.compSize, dataOffset)

    if (entry.method === 0) return raw
    if (entry.method === 8) return await inflateRawAsync(raw)
    throw new SaveError('unsupported-zip', `unsupported ZIP compression method ${entry.method}`, 422)
  } finally {
    await fh.close()
  }
}

function isPreviewXmlEntry(name) {
  return (
    name === 'ppt/presentation.xml' ||
    name === 'ppt/_rels/presentation.xml.rels' ||
    /^ppt\/slides\/slide\d+\.xml$/i.test(name) ||
    /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(name)
  )
}

async function resolvePptxHostPath(ctx, req) {
  if (typeof req.method === 'string' && req.method.toUpperCase() !== 'GET') {
    throw new SaveError('method-error', 'method not allowed', 405)
  }
  const url = new URL(typeof req.url === 'string' ? req.url : '/', 'http://dsh.internal')
  const sessionId = url.searchParams.get('sessionId')
  const path = url.searchParams.get('path')
  const explicitCwd = url.searchParams.get('cwd') || undefined
  if (!sessionId || !path) {
    throw new SaveError('bad-request', 'sessionId and path are required')
  }
  if (extname(path).toLowerCase() !== '.pptx') {
    throw new SaveError('unsupported-extension', 'only .pptx is supported by pptx preview route', 415)
  }
  const cwd = await resolveCwd(ctx, sessionId, explicitCwd)
  if (!cwd) throw new SaveError('no-cwd', 'the session directory is unknown', 409)
  const resolvedTarget = await resolveTarget(ctx, { sessionId, path, cwd })
  const hostPath = resolvedTarget.hostPath
  if (typeof hostPath !== 'string' || !isAbsolute(hostPath)) {
    throw new SaveError('no-host-path', 'the workspace filesystem did not yield a readable host path', 409)
  }
  const info = await fsp.stat(hostPath)
  if (!info.isFile()) throw new SaveError('not-a-file', 'the target is not a regular file', 409)
  return { url, hostPath, info, version: resolvedTarget.version }
}

/**
 * `GET /dsh-fast-office/pptx-manifest?sessionId=...&path=...`
 * Returns gzipped JSON containing only the slide XML + rels (typically ~30 KB
 * even for a 35 MB PPTX), plus the file version for preview tracking.
 */
export async function handlePptxManifest(ctx, req, res) {
  try {
    const { hostPath, info, version } = await resolvePptxHostPath(ctx, req)
    const entries = await readZipIndex(hostPath, info.size, info.mtimeMs)
    const files = {}
    for (const [name, entry] of entries) {
      if (!isPreviewXmlEntry(name)) continue
      const buf = await readZipEntry(hostPath, entry)
      files[name] = buf.toString('utf8')
    }

    const payload = Buffer.from(
      JSON.stringify({
        ok: true,
        mtimeMs: info.mtimeMs,
        size: info.size,
        version: version === undefined ? null : String(version),
        files,
      }),
      'utf8',
    )
    const acceptsGz = typeof req.headers?.['accept-encoding'] === 'string' && /\bgzip\b/i.test(req.headers['accept-encoding'])
    const body = acceptsGz && payload.length >= 1024 ? await gzipAsync(payload, { level: 6 }) : payload
    res.writeHead(200, {
      'content-type': 'application/json; charset=utf-8',
      'content-length': String(body.length),
      'cache-control': 'no-store',
      'x-content-type-options': 'nosniff',
      ...(body !== payload ? { 'content-encoding': 'gzip', vary: 'Accept-Encoding' } : {}),
    })
    res.end(body)
  } catch (error) {
    const err = error instanceof SaveError
      ? error
      : new SaveError('internal-error', error instanceof Error ? `${error.name}: ${error.message}` : String(error), 500)
    const body = JSON.stringify({ ok: false, error: { code: err.code, message: err.message } })
    res.writeHead(err.status, {
      'content-type': 'application/json; charset=utf-8',
      'content-length': String(Buffer.byteLength(body)),
      'cache-control': 'no-store',
    })
    res.end(body)
  }
}

/**
 * `GET /dsh-fast-office/pptx-entry?sessionId=...&path=...&entry=ppt/media/image1.png`
 * Streams one embedded media file out of the PPTX on demand.
 */
export async function handlePptxEntry(ctx, req, res) {
  try {
    const { url, hostPath, info } = await resolvePptxHostPath(ctx, req)
    const entryName = String(url.searchParams.get('entry') || '').replace(/^\/+/, '')
    if (!entryName || entryName.includes('..') || !entryName.startsWith('ppt/')) {
      throw new SaveError('bad-request', 'invalid pptx entry path')
    }
    const entries = await readZipIndex(hostPath, info.size, info.mtimeMs)
    const entry = entries.get(entryName)
    if (!entry) {
      throw new SaveError('not-found', `entry not found: ${entryName}`, 404)
    }
    const data = await readZipEntry(hostPath, entry)
    const ext = extname(entryName).toLowerCase()
    res.writeHead(200, {
      'content-type': MEDIA_MIME[ext] || 'application/octet-stream',
      'content-length': String(data.length),
      'cache-control': 'public, max-age=300',
      'x-content-type-options': 'nosniff',
    })
    res.end(data)
  } catch (error) {
    const err = error instanceof SaveError
      ? error
      : new SaveError('internal-error', error instanceof Error ? `${error.name}: ${error.message}` : String(error), 500)
    const body = JSON.stringify({ ok: false, error: { code: err.code, message: err.message } })
    res.writeHead(err.status, {
      'content-type': 'application/json; charset=utf-8',
      'content-length': String(Buffer.byteLength(body)),
      'cache-control': 'no-store',
    })
    res.end(body)
  }
}
