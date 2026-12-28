/**
 * Host half of dsh-simple-office.
 *
 * The editor runs in the browser, so saving needs one Host write entry. This
 * plugin registers an owner-authenticated Connection route that receives the
 * saved DOCX bytes and replaces the original file under the calling Session's
 * sandbox policy and freshness version. The route is not a general file-write
 * API: it only accepts an existing regular `.docx` target and a verified
 * previous version, and writes through the composed filesystem provider.
 */
export const inject = ['connection', 'fs', 'sandboxPolicy', 'sessions']

const SAVE_PATH = '/api/simple-office/save'
const MAX_DOCX_BYTES = 64 * 1024 * 1024

function json(status, body) {
  return Response.json(body, {
    status,
    headers: { 'cache-control': 'no-store' },
  })
}

function failure(status, code, message) {
  return json(status, { ok: false, code, message })
}

function errorCodeOf(error) {
  return error !== null && typeof error === 'object' && 'code' in error ? String(error.code) : ''
}

async function readLimitedBody(request, limit) {
  const declared = request.headers.get('content-length')
  if (declared !== null && Number(declared) > limit) {
    try { await request.body?.cancel?.() } catch { /* the body is already unusable */ }
    const error = new Error('request body exceeds the save limit')
    error.code = 'body-too-large'
    throw error
  }
  if (request.body === null) return new Uint8Array(0)
  const reader = request.body.getReader()
  const chunks = []
  let total = 0
  try {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      total += value.byteLength
      if (total > limit) {
        await reader.cancel().catch(() => {})
        const error = new Error('request body exceeds the save limit')
        error.code = 'body-too-large'
        throw error
      }
      chunks.push(value)
    }
  } finally {
    reader.releaseLock?.()
  }
  const bytes = new Uint8Array(total)
  let offset = 0
  for (const chunk of chunks) {
    bytes.set(chunk, offset)
    offset += chunk.byteLength
  }
  return bytes
}

/**
 * Replace one existing DOCX file with the bytes sent by the editor.
 * @param {import('@deepseek-ai/cordis').Context} ctx - Host context carrying Session, filesystem, and policy services.
 * @param {Request} request - Authenticated owner request with `sessionId`, `path`, and `expectedVersion` query fields.
 * @returns {Promise<Response>} JSON result with the new file version on success.
 */
export async function handleSave(ctx, request) {
  const url = new URL(request.url)
  const sessionId = (url.searchParams.get('sessionId') ?? '').trim()
  const path = url.searchParams.get('path') ?? ''
  const expectedVersion = url.searchParams.get('expectedVersion') ?? ''
  const hostId = (url.searchParams.get('hostId') ?? '').trim()
  if (sessionId === '' || path === '' || expectedVersion === '') {
    return failure(400, 'invalid', 'sessionId, path and expectedVersion are required.')
  }
  if (hostId !== '') {
    return failure(400, 'remote', 'Saving files on remote execution hosts is not supported yet.')
  }
  if (path.includes('\0') || !/\.docx$/iu.test(path)) {
    return failure(400, 'invalid', 'Only DOCX files can be saved.')
  }

  const sessions = ctx.get('sessions')
  let session
  try {
    session = sessions?.get?.(sessionId)
  } catch (error) {
    console.error('[dsh-simple-office] session lookup failed', error)
    return failure(500, 'failed', 'The session could not be resolved.')
  }
  if (!session) return failure(404, 'session', 'The session is not active.')

  let policy
  try {
    policy = ctx.sandboxPolicy.resolve({ session })
  } catch (error) {
    if (errorCodeOf(error) === 'SANDBOX_INVALID_ROOT') {
      return failure(400, 'invalid', 'The session workspace root is invalid.')
    }
    console.error('[dsh-simple-office] sandbox policy resolution failed', error)
    return failure(500, 'failed', 'The session file policy could not be resolved.')
  }

  let bytes
  try {
    bytes = await readLimitedBody(request, MAX_DOCX_BYTES)
  } catch (error) {
    if (errorCodeOf(error) === 'body-too-large') {
      return failure(413, 'too-large', `The document exceeds the ${MAX_DOCX_BYTES} byte save limit.`)
    }
    if (request.signal.aborted) return failure(408, 'aborted', 'The save was cancelled.')
    console.error('[dsh-simple-office] reading save body failed', error)
    return failure(400, 'invalid', 'The save request could not be read.')
  }
  if (bytes.byteLength === 0) return failure(400, 'invalid', 'The save request is empty.')
  if (bytes.byteLength < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    return failure(400, 'invalid', 'The editor did not return a DOCX package.')
  }

  try {
    const fs = ctx.fs
    const workspaceRoot = policy.workspaceRoot
    const entry = await fs.lstat(path, { cwd: workspaceRoot }, request.signal)
    if (entry === undefined) return failure(404, 'not-found', 'The target file no longer exists.')
    if (entry.type !== 'file') return failure(400, 'not-regular', 'The target is not a regular file.')
    const target = await fs.resolve(path, { cwd: workspaceRoot, signal: request.signal })
    const outcome = await fs.writeBytes(
      target,
      bytes,
      { kind: 'replaceIfVersion', version: expectedVersion },
      request.signal,
      policy,
    )
    return json(200, { ok: true, version: outcome.version })
  } catch (error) {
    const code = errorCodeOf(error)
    if (code === 'FS_STALE_VERSION') {
      return failure(409, 'stale', 'The file changed on disk after it was opened.')
    }
    if (code === 'FS_SANDBOX_DENIED') {
      return failure(403, 'sandbox', error instanceof Error ? error.message : 'File writes are denied by the session policy.')
    }
    if (code === 'FS_PERMISSION_DENIED' || code === 'EACCES' || code === 'EPERM') {
      return failure(403, 'permission', 'The Host is not allowed to write this file.')
    }
    if (code === 'FS_NOT_FOUND' || code === 'ENOENT') {
      return failure(404, 'not-found', 'The target file no longer exists.')
    }
    if (code === 'FS_NOT_REGULAR_FILE' || code === 'EISDIR' || code === 'ENOTDIR') {
      return failure(400, 'not-regular', 'The target is not a regular file.')
    }
    if (request.signal.aborted) return failure(408, 'aborted', 'The save was cancelled.')
    console.error('[dsh-simple-office] saving the DOCX failed', error)
    return failure(500, 'failed', error instanceof Error ? error.message : 'The Host could not save the document.')
  }
}

/**
 * Register the save route for the plugin's lifetime.
 * @param {import('@deepseek-ai/cordis').Context} ctx - Host plugin context.
 */
export function apply(ctx) {
  ctx.effect(() => ctx.connection.fetch.register({
    path: SAVE_PATH,
    methods: ['POST'],
    requestBody: 'streaming',
    fetch: request => handleSave(ctx, request),
  }), 'dsh-simple-office: save route')
}
