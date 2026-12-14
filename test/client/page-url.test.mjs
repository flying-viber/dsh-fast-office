/** Page-relative route resolution: root, reverse-proxy prefix, desktop shell. */
import test from 'node:test'
import assert from 'node:assert/strict'

import { resolvePageRelative } from '../../src/client/page-url.js'

test('origin-root deployment', () => {
  assert.equal(
    resolvePageRelative('dsh-fast-office/status', 'http://127.0.0.1:53803/'),
    'http://127.0.0.1:53803/dsh-fast-office/status',
  )
  assert.equal(
    resolvePageRelative('/dsh-fast-office/sdk', 'http://127.0.0.1:53803/'),
    'http://127.0.0.1:53803/dsh-fast-office/sdk',
  )
})

test('reverse-proxy directory keeps the prefix (the server deployment case)', () => {
  const base = 'http://118.193.35.18:18080/app/9333880fd9deb9962689420d314ad43e/'
  assert.equal(
    resolvePageRelative('dsh-fast-office/sdk', base),
    'http://118.193.35.18:18080/app/9333880fd9deb9962689420d314ad43e/dsh-fast-office/sdk',
  )
  // A leading slash must NOT escape back to the origin root.
  assert.equal(
    resolvePageRelative('/dsh-fast-office/sdk', base),
    'http://118.193.35.18:18080/app/9333880fd9deb9962689420d314ad43e/dsh-fast-office/sdk',
  )
})

test('a base without its trailing slash still appends, not replaces', () => {
  assert.equal(
    resolvePageRelative('dsh-fast-office/status', 'http://host/app/hash'),
    'http://host/app/hash/dsh-fast-office/status',
  )
})

test('the desktop shell scheme is preserved', () => {
  assert.equal(
    resolvePageRelative('dsh-fast-office/status', 'dsh-app://app/'),
    'dsh-app://app/dsh-fast-office/status',
  )
})

test('no usable base falls back to origin, then to a root-relative path', () => {
  assert.equal(
    resolvePageRelative('dsh-fast-office/sdk', undefined, 'http://host:1'),
    'http://host:1/dsh-fast-office/sdk',
  )
  assert.equal(resolvePageRelative('dsh-fast-office/sdk', undefined, 'null'), '/dsh-fast-office/sdk')
})

test('query and fragment in the base are dropped, trailing slash trimmed', () => {
  assert.equal(
    resolvePageRelative('dsh-fast-office/sdk', 'http://host/app/?token=abc#x'),
    'http://host/app/dsh-fast-office/sdk',
  )
})
