/**
 * Exercise the Host save route with a fake filesystem/session context. This
 * covers request parsing, the DOCX/version guards, and policy delegation
 * without starting DSH or touching real workspace files.
 */
import assert from 'node:assert/strict'
import { apply, handleSave, inject } from '../index.js'

for (const service of ['connection', 'fs', 'sandboxPolicy', 'sessions']) {
  assert.ok(inject.includes(service), `host plugin does not inject ${service}`)
}

let policyMode = 'workspace-write'
const session = { id: 's1', header: { cwd: '/workspace' } }
const files = new Map([
  ['report.docx', { type: 'file', version: 'v1', bytes: new Uint8Array([1, 2, 3]) }],
  ['notes.txt', { type: 'file', version: 'v1', bytes: new Uint8Array([1, 2, 3]) }],
  ['folder.docx', { type: 'directory' }],
])
const writeCalls = []

const fs = {
  lstat(path, options, signal) {
    assert.equal(options.cwd, '/workspace')
    assert.equal(typeof signal?.aborted, 'boolean')
    const file = files.get(path)
    return Promise.resolve(file === undefined ? undefined : { type: file.type })
  },
  resolve(path, options, signal) {
    assert.equal(options.cwd, '/workspace')
    assert.equal(typeof options.signal?.aborted, 'boolean')
    return Promise.resolve({ targetKey: path, displayPath: `/workspace/${path}` })
  },
  writeBytes(target, data, expected, signal, policy) {
    assert.equal(typeof signal?.aborted, 'boolean')
    writeCalls.push({ target: target.targetKey, expected, policy, bytes: data })
    if (policy.mode === 'read-only') {
      return Promise.reject(Object.assign(new Error('read-only'), { code: 'FS_SANDBOX_DENIED' }))
    }
    const file = files.get(target.targetKey)
    if (expected?.kind === 'replaceIfVersion' && expected.version !== file.version) {
      return Promise.reject(Object.assign(new Error('stale'), { code: 'FS_STALE_VERSION' }))
    }
    file.bytes = data
    file.version = 'v2'
    return Promise.resolve({ operation: 'update', version: 'v2' })
  },
}

let registeredRoute
const ctx = {
  effect(setup) {
    return setup()
  },
  get(name) {
    if (name === 'sessions') {
      return { get: id => (id === 's1' ? session : undefined) }
    }
    return undefined
  },
  fs,
  sandboxPolicy: {
    resolve({ session: resolved }) {
      assert.equal(resolved, session)
      return { mode: policyMode, workspaceRoot: '/workspace' }
    },
  },
  connection: {
    fetch: {
      register(route) {
        registeredRoute = route
        return async () => {}
      },
    },
  },
}

apply(ctx)
assert.equal(registeredRoute.path, '/api/simple-office/save')
assert.deepEqual([...registeredRoute.methods], ['POST'])
assert.equal(registeredRoute.requestBody, 'streaming')
assert.equal(typeof registeredRoute.fetch, 'function')

const saveUrl = (sessionId, path, expectedVersion, extra = {}) => {
  const params = new URLSearchParams({ sessionId, path, expectedVersion, ...extra })
  return `http://localhost/api/simple-office/save?${params.toString()}`
}
const docx = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 9, 8, 7, 6, 5])

{
  const response = await registeredRoute.fetch(new Request(
    saveUrl('s1', 'report.docx', 'v1'),
    { method: 'POST', body: docx },
  ))
  assert.equal(response.status, 200)
  assert.deepEqual(await response.json(), { ok: true, version: 'v2' })
  assert.equal(files.get('report.docx').version, 'v2')
  assert.deepEqual([...files.get('report.docx').bytes], [...docx])
  assert.equal(writeCalls.at(-1).expected.kind, 'replaceIfVersion')
  assert.equal(writeCalls.at(-1).expected.version, 'v1')
  assert.equal(writeCalls.at(-1).policy.workspaceRoot, '/workspace')
}

{
  const response = await registeredRoute.fetch(new Request(
    saveUrl('s1', 'report.docx', 'v1'),
    { method: 'POST', body: docx },
  ))
  assert.equal(response.status, 409)
  assert.equal((await response.json()).code, 'stale')
}

{
  policyMode = 'read-only'
  const response = await registeredRoute.fetch(new Request(
    saveUrl('s1', 'report.docx', 'v2'),
    { method: 'POST', body: docx },
  ))
  assert.equal(response.status, 403)
  assert.equal((await response.json()).code, 'sandbox')
  policyMode = 'workspace-write'
}

{
  const response = await handleSave(ctx, new Request(
    saveUrl('s1', 'notes.txt', 'v1'),
    { method: 'POST', body: docx },
  ))
  assert.equal(response.status, 400)
  assert.equal((await response.json()).code, 'invalid')
}

{
  const response = await handleSave(ctx, new Request(
    saveUrl('missing', 'report.docx', 'v2'),
    { method: 'POST', body: docx },
  ))
  assert.equal(response.status, 404)
  assert.equal((await response.json()).code, 'session')
}

{
  const response = await handleSave(ctx, new Request(
    saveUrl('s1', 'folder.docx', 'v2'),
    { method: 'POST', body: docx },
  ))
  assert.equal(response.status, 400)
  assert.equal((await response.json()).code, 'not-regular')
}

{
  const response = await handleSave(ctx, new Request(
    saveUrl('s1', 'report.docx', 'v2'),
    { method: 'POST', body: new Uint8Array([1, 2, 3, 4]) },
  ))
  assert.equal(response.status, 400)
  assert.equal((await response.json()).code, 'invalid')
}

{
  const writesBefore = writeCalls.length
  const response = await handleSave(ctx, new Request(
    saveUrl('s1', 'report.docx', 'v2', { hostId: 'remote-1' }),
    { method: 'POST', body: docx },
  ))
  assert.equal(response.status, 400)
  assert.equal((await response.json()).code, 'remote')
  assert.equal(writeCalls.length, writesBefore, 'a remote save reached the local filesystem')
}

console.log('smoke: Host save route validates DOCX bytes, versions, sessions, and policy')
