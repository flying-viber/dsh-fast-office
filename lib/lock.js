// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * dsh-fast-office — cooperative edit-lease lock for workspace documents.
 *
 * Prevents two users from silently overwriting each other's edits in the
 * offline WASM editor:
 *  - Only one `clientId` holds the edit lease for a canonical file path at a
 *    time.
 *  - Leases auto-expire if heartbeats stop (`LEASE_TTL_MS`, 45s) OR if no real
 *    content edit has occurred within `IDLE_TIMEOUT_MS` (60s + small grace),
 *    so someone who forgets to exit edit mode never blocks others forever.
 *  - Only `node:*` builtins and relative siblings are imported.
 */
import { resolveDocumentPath } from './save.js'

export const LOCK_ROUTE = '/dsh-fast-office/lock'

/** Heartbeat lease duration (tab crash / network drop backstop). */
export const DEFAULT_LEASE_TTL_MS = 45_000

/** Idle editing timeout after which another user may immediately claim the lock. */
export const DEFAULT_IDLE_TIMEOUT_MS = 65_000

/**
 * In-memory edit lock registry keyed by canonical host path.
 */
export function createLockManager(options = {}) {
  const leaseTtlMs = Number.isFinite(options.leaseTtlMs) && options.leaseTtlMs > 0
    ? options.leaseTtlMs
    : DEFAULT_LEASE_TTL_MS
  const idleTimeoutMs = Number.isFinite(options.idleTimeoutMs) && options.idleTimeoutMs > 0
    ? options.idleTimeoutMs
    : DEFAULT_IDLE_TIMEOUT_MS
  const nowFn = typeof options.now === 'function' ? options.now : () => Date.now()

  /** @type {Map<string, { clientId: string, holder: string, acquiredAt: number, lastActivityAt: number, expiresAt: number }>} */
  const locks = new Map()

  function getActive(hostPath) {
    const entry = locks.get(hostPath)
    if (!entry) return null
    const now = nowFn()
    if (now >= entry.expiresAt || now - entry.lastActivityAt >= idleTimeoutMs) {
      locks.delete(hostPath)
      return null
    }
    return entry
  }

  function snapshot(entry) {
    if (!entry) return null
    return {
      clientId: entry.clientId,
      holder: entry.holder,
      acquiredAt: entry.acquiredAt,
      lastActivityAt: entry.lastActivityAt,
      expiresAt: entry.expiresAt,
    }
  }

  function status(hostPath, clientId) {
    const active = getActive(hostPath)
    return {
      locked: Boolean(active),
      owned: Boolean(active && clientId && active.clientId === clientId),
      lock: snapshot(active),
    }
  }

  function acquire(hostPath, { clientId, holder, force = false }) {
    const now = nowFn()
    const active = getActive(hostPath)
    if (active && active.clientId !== clientId && !force) {
      return {
        acquired: false,
        locked: true,
        owned: false,
        lock: snapshot(active),
      }
    }
    const next = {
      clientId,
      holder: holder || '',
      acquiredAt: active && active.clientId === clientId ? active.acquiredAt : now,
      lastActivityAt: now,
      expiresAt: now + leaseTtlMs,
    }
    locks.set(hostPath, next)
    return {
      acquired: true,
      locked: true,
      owned: true,
      lock: snapshot(next),
    }
  }

  function heartbeat(hostPath, { clientId, activity = false }) {
    const now = nowFn()
    const active = getActive(hostPath)
    if (!active || active.clientId !== clientId) {
      return {
        owned: false,
        locked: Boolean(active),
        lock: snapshot(active),
      }
    }
    active.expiresAt = now + leaseTtlMs
    if (activity) {
      active.lastActivityAt = now
    }
    return {
      owned: true,
      locked: true,
      lock: snapshot(active),
    }
  }

  function release(hostPath, clientId) {
    const active = getActive(hostPath)
    if (active && active.clientId === clientId) {
      locks.delete(hostPath)
      return { released: true }
    }
    return { released: false }
  }

  /** Whether `clientId` is blocked from saving `hostPath` by another active holder. */
  function checkSaveAllowed(hostPath, clientId) {
    const active = getActive(hostPath)
    if (!active) return { allowed: true, lock: null }
    if (clientId && active.clientId === clientId) {
      const now = nowFn()
      active.lastActivityAt = now
      active.expiresAt = now + leaseTtlMs
      return { allowed: true, lock: snapshot(active) }
    }
    return { allowed: false, lock: snapshot(active) }
  }

  return {
    status,
    acquire,
    heartbeat,
    release,
    checkSaveAllowed,
  }
}

function sendJson(res, status, value) {
  const body = JSON.stringify(value)
  res.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'content-length': String(Buffer.byteLength(body)),
    'cache-control': 'no-store',
    'x-content-type-options': 'nosniff',
  })
  res.end(body)
}

function sanitizeHolder(raw, req) {
  const fromHeader =
    req && req.headers
      ? req.headers['x-dsh-user'] || req.headers['x-forwarded-user'] || req.headers['x-auth-user']
      : ''
  const candidate = String(fromHeader || raw || '').trim()
  return candidate.slice(0, 64)
}

/**
 * Handle `GET|POST /dsh-fast-office/lock?action=status|acquire|heartbeat|release&sessionId=...&path=...`
 */
export async function handleLock(ctx, req, res, lockManager) {
  try {
    let url
    try {
      url = new URL(typeof req.url === 'string' ? req.url : '/', 'http://dsh.internal')
    } catch {
      sendJson(res, 400, { ok: false, error: { code: 'bad-request', message: 'malformed request URL' } })
      return
    }

    const action = (url.searchParams.get('action') || 'status').toLowerCase()
    const sessionId = url.searchParams.get('sessionId')
    const path = url.searchParams.get('path')
    const cwd = url.searchParams.get('cwd') || undefined
    const clientId = (url.searchParams.get('clientId') || '').trim().slice(0, 128)

    const { hostPath } = await resolveDocumentPath(ctx, { sessionId, path, cwd })

    if (action === 'status') {
      sendJson(res, 200, { ok: true, ...lockManager.status(hostPath, clientId) })
      return
    }

    if (!clientId) {
      sendJson(res, 400, { ok: false, error: { code: 'bad-request', message: 'clientId is required' } })
      return
    }

    if (action === 'acquire') {
      const holder = sanitizeHolder(url.searchParams.get('holder'), req)
      const force = url.searchParams.get('force') === '1'
      sendJson(res, 200, { ok: true, ...lockManager.acquire(hostPath, { clientId, holder, force }) })
      return
    }

    if (action === 'heartbeat') {
      const activity = url.searchParams.get('activity') === '1'
      sendJson(res, 200, { ok: true, ...lockManager.heartbeat(hostPath, { clientId, activity }) })
      return
    }

    if (action === 'release') {
      sendJson(res, 200, { ok: true, ...lockManager.release(hostPath, clientId) })
      return
    }

    sendJson(res, 400, { ok: false, error: { code: 'bad-request', message: `unknown lock action "${action}"` } })
  } catch (error) {
    const status = error && Number.isInteger(error.status) ? error.status : 500
    const code = error && typeof error.code === 'string' ? error.code : 'internal-error'
    const message = error instanceof Error ? error.message : String(error)
    sendJson(res, status, { ok: false, error: { code, message } })
  }
}
