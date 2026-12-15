// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

import { describe, it } from 'node:test'
import assert from 'node:assert/strict'
import { promises as fsp } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Readable } from 'node:stream'
import { createLockManager } from '../../host/lock.js'
import { handleRead, handleSave } from '../../host/save.js'

function mockRes() {
  const res = {
    status: 0,
    headers: {},
    body: Buffer.alloc(0),
    writeHead(status, headers = {}) {
      this.status = status
      this.headers = headers
    },
    end(chunk) {
      if (chunk) this.body = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk)
    },
  }
  return res
}

function mockPostReq(url, bodyBytes) {
  const req = Readable.from(bodyBytes ? [Buffer.from(bodyBytes)] : [])
  req.method = 'POST'
  req.url = url
  req.headers = {}
  return req
}

describe('host/lock createLockManager', () => {
  it('blocks a second client while active, and allows takeover after 1-minute idle even with heartbeats', () => {
    let now = 1_000_000
    const mgr = createLockManager({
      leaseTtlMs: 45_000,
      idleTimeoutMs: 65_000,
      now: () => now,
    })

    const a1 = mgr.acquire('/ws/a.xlsx', { clientId: 'user-a', holder: 'Alice' })
    assert.equal(a1.acquired, true)
    assert.equal(a1.lock.holder, 'Alice')

    // User B is blocked while Alice is active
    const b1 = mgr.acquire('/ws/a.xlsx', { clientId: 'user-b', holder: 'Bob' })
    assert.equal(b1.acquired, false)
    assert.equal(b1.locked, true)
    assert.equal(b1.lock.holder, 'Alice')

    // Alice sends heartbeats WITHOUT edit activity for 66s
    now += 30_000
    assert.equal(mgr.heartbeat('/ws/a.xlsx', { clientId: 'user-a', activity: false }).owned, true)
    now += 36_000
    // Idle timeout (65s) exceeded -> Alice's heartbeat now loses ownership and Bob can acquire
    assert.equal(mgr.heartbeat('/ws/a.xlsx', { clientId: 'user-a', activity: false }).owned, false)
    const b2 = mgr.acquire('/ws/a.xlsx', { clientId: 'user-b', holder: 'Bob' })
    assert.equal(b2.acquired, true)
    assert.equal(b2.lock.holder, 'Bob')
  })

  it('extends idle deadline when heartbeat reports real edit activity', () => {
    let now = 2_000_000
    const mgr = createLockManager({
      leaseTtlMs: 45_000,
      idleTimeoutMs: 65_000,
      now: () => now,
    })

    mgr.acquire('/ws/b.xlsx', { clientId: 'user-a', holder: 'Alice' })
    now += 40_000
    assert.equal(mgr.heartbeat('/ws/b.xlsx', { clientId: 'user-a', activity: true }).owned, true)
    now += 40_000
    // Total 80s elapsed, but only 40s since last edit activity -> still owned
    assert.equal(mgr.status('/ws/b.xlsx', 'user-a').owned, true)
    assert.equal(mgr.acquire('/ws/b.xlsx', { clientId: 'user-b', holder: 'Bob' }).acquired, false)

    // Explicit release frees immediately
    assert.equal(mgr.release('/ws/b.xlsx', 'user-a').released, true)
    assert.equal(mgr.acquire('/ws/b.xlsx', { clientId: 'user-b', holder: 'Bob' }).acquired, true)
  })

  it('enforces lock in handleSave, returns x-dsh-file-mtime in handleRead, and supports saveAsCopy', async () => {
    const dir = await fsp.mkdtemp(join(tmpdir(), 'dsh-fo-lock-'))
    const file = join(dir, 'demo.xlsx')
    await fsp.writeFile(file, Buffer.from('original-bytes'))

    const ctx = {}
    const lockManager = createLockManager()
    const realFile = await fsp.realpath(file)
    lockManager.acquire(realFile, { clientId: 'user-a', holder: 'Alice' })

    try {
      // 1. handleRead returns x-dsh-file-mtime header
      const readRes = mockRes()
      await handleRead(
        ctx,
        { method: 'GET', url: `/dsh-fast-office/read?sessionId=s1&path=demo.xlsx&cwd=${encodeURIComponent(dir)}` },
        readRes,
      )
      assert.equal(readRes.status, 200)
      const mtimeMs = Number(readRes.headers['x-dsh-file-mtime'])
      assert.ok(Number.isFinite(mtimeMs) && mtimeMs > 0)

      // 2. User B cannot overwrite while Alice holds lock (423 locked)
      const lockedRes = mockRes()
      await handleSave(
        ctx,
        mockPostReq(
          `/dsh-fast-office/save?sessionId=s1&path=demo.xlsx&cwd=${encodeURIComponent(dir)}&mtimeMs=${mtimeMs}&clientId=user-b`,
          'bob-bytes',
        ),
        lockedRes,
        { lockManager },
      )
      assert.equal(lockedRes.status, 423)
      assert.equal(JSON.parse(lockedRes.body.toString()).error.code, 'locked')

      // 3. User B CAN save a conflict copy without overwriting original
      const copyRes = mockRes()
      await handleSave(
        ctx,
        mockPostReq(
          `/dsh-fast-office/save?sessionId=s1&path=demo.xlsx&cwd=${encodeURIComponent(dir)}&clientId=user-b&saveAsCopy=1`,
          'bob-copy-bytes',
        ),
        copyRes,
        { lockManager },
      )
      assert.equal(copyRes.status, 200)
      const copyJson = JSON.parse(copyRes.body.toString())
      assert.equal(copyJson.savedAsCopy, true)
      assert.match(copyJson.fileName, /^demo\.conflict-.*\.xlsx$/)
      assert.equal(await fsp.readFile(file, 'utf8'), 'original-bytes')
      assert.equal(await fsp.readFile(copyJson.path, 'utf8'), 'bob-copy-bytes')

      // 4. Alice saves with valid mtimeMs -> 200 OK
      const aliceRes = mockRes()
      await handleSave(
        ctx,
        mockPostReq(
          `/dsh-fast-office/save?sessionId=s1&path=demo.xlsx&cwd=${encodeURIComponent(dir)}&mtimeMs=${mtimeMs}&clientId=user-a`,
          'alice-bytes',
        ),
        aliceRes,
        { lockManager },
      )
      assert.equal(aliceRes.status, 200)
      assert.equal(await fsp.readFile(file, 'utf8'), 'alice-bytes')
    } finally {
      await fsp.rm(dir, { recursive: true, force: true })
    }
  })
})
