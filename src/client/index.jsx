/**
 * Browser half of dsh-simple-office.
 *
 * The right-sidebar document preview selects this renderer for `.docx` files.
 * It reads the file's bytes through the existing authorized workspace-file
 * Remote, loads the DOCX editor as a package-local lazy chunk, and saves edits
 * back through the plugin's authenticated Host route. The live editor is kept
 * across automatic preview reloads while it has unsaved edits, so those reloads
 * surface as an explicit keep/reload choice instead of discarding work.
 */
import * as React from 'react'
import shellCss from './shell.css'
import { en, zh } from './strings.js'

/** Locale namespace and document-preview implementation id. */
const NS = 'simpleOffice'
const IMPL_ID = 'dsh-simple-office/docx'
const DOCX_CHUNK = './client.docx.js'
const FILE_PREFIX = 'dsh-resource://file/'
const SAVE_ROUTE = 'api/simple-office/save'
const AI_QUOTE_LIMIT = 8000
const SELECTION_FORMAT = 'simple-office/selection@1'
const SELECTION_CONTEXT_LIMIT = 120
const SELECTION_PREVIEW_LIMIT = 180
const SELECTION_QUOTE_ID = 'simpleOfficeSelection'
const SELECTION_PROJECTION = 'body paragraphs in document order (including table-cell paragraphs), joined with one LF'
const SELECTION_COORDINATE = Object.freeze({
  unit: 'utf16',
  projection: SELECTION_PROJECTION,
  range: '[begin,end)',
})
const SENT_QUOTE_STYLE = {
  display: 'inline-flex',
  alignItems: 'baseline',
  gap: 4,
  maxWidth: '100%',
  color: 'var(--dsw-alias-state-business-primary)',
  fontSize: 'var(--dsh-content-font-size, 14px)',
  lineHeight: 'calc(20px + var(--dsh-content-font-delta, 0px))',
  verticalAlign: 'baseline',
}
const SENT_QUOTE_MARK_STYLE = {
  flex: 'none',
  alignSelf: 'flex-start',
  fontFamily: 'Georgia, "Times New Roman", serif',
  fontSize: 20,
  fontWeight: 700,
  lineHeight: 1,
}
const SENT_QUOTE_SOURCE_STYLE = {
  minWidth: 0,
  whiteSpace: 'normal',
}
const SENT_QUOTE_BODY_STYLE = {
  color: 'var(--dsw-alias-label-secondary)',
  overflowWrap: 'anywhere',
  whiteSpace: 'pre-wrap',
}
const SENT_QUOTE_HIDDEN_STYLE = {
  position: 'absolute',
  width: 1,
  height: 1,
  overflow: 'hidden',
  clip: 'rect(0 0 0 0)',
  whiteSpace: 'nowrap',
}
const SENT_QUOTE_CARD_STYLE = {
  position: 'fixed',
  zIndex: 100,
  boxSizing: 'border-box',
  display: 'flex',
  flexDirection: 'column',
  gap: 4,
  padding: '8px 10px',
  borderRadius: 'var(--dsw-radius-lg, 12px)',
  background: 'var(--dsw-alias-hovercard-bg, var(--dsw-alias-bg-layer-1))',
  boxShadow: 'var(--dsw-shadow-lv3)',
  color: 'var(--dsw-alias-label-primary)',
  fontSize: 14,
  lineHeight: '20px',
  overflow: 'auto',
  overflowWrap: 'anywhere',
}
const SENT_QUOTE_TITLE_STYLE = { color: 'var(--dsw-alias-state-business-primary)' }
const SENT_QUOTE_DETAIL_STYLE = { color: 'var(--dsw-alias-label-secondary)' }
const SENT_QUOTE_COMMENT_STYLE = { whiteSpace: 'pre-wrap' }

export const inject = [
  'slots',
  'locale',
  'documentPreviews',
  'remote',
  'remote:workspaceFiles',
  'theme',
  'uiConversation',
]

/** One shared lazy-chunk request; a failed load is forgotten so Retry can fetch again. */
let editorModulePromise

function loadEditorModule() {
  if (editorModulePromise !== undefined) return editorModulePromise
  const pending = Promise.resolve()
    .then(() => require.async(DOCX_CHUNK))
    .catch((error) => {
      if (editorModulePromise === pending) editorModulePromise = undefined
      throw error
    })
  editorModulePromise = pending
  return pending
}

/**
 * Read the session file named by a `dsh-resource://file/session/...` address
 * without depending on host runtime packages.
 * @param {string} address - Complete file resource address.
 * @returns {{ sessionId: string, path: string, hostId?: string } | null} Session, decoded path and optional execution host, or null.
 */
export function parseSessionFileAddress(address) {
  try {
    if (typeof address !== 'string' || !address.startsWith(FILE_PREFIX)) return null
    const end = address.search(/[?#]/)
    const parts = address.slice(FILE_PREFIX.length, end === -1 ? undefined : end).split('/')
    if (parts[0] !== 'session') return null
    const [encodedId, ...segments] = parts.slice(1)
    if (!encodedId || segments.length === 0) return null
    const hostId = parseHostId(address, end)
    return {
      sessionId: decodeURIComponent(encodedId),
      path: segments.map(decodeURIComponent).join('/'),
      ...(hostId === undefined ? {} : { hostId }),
    }
  } catch {
    return null
  }
}

/**
 * Read the optional `host` query parameter from a file address.
 * @param {string} address - Complete file resource address.
 * @param {number} end - Index of the first query/fragment character, or -1.
 * @returns {string | undefined} Non-empty execution host id, or undefined.
 */
function parseHostId(address, end) {
  if (end === -1 || address[end] !== '?') return undefined
  const hash = address.indexOf('#', end + 1)
  const query = address.slice(end + 1, hash === -1 ? undefined : hash)
  for (const part of query.split('&')) {
    if (!part.startsWith('host=')) continue
    const hostId = decodeURIComponent(part.slice(5))
    return hostId === '' ? undefined : hostId
  }
  return undefined
}

/**
 * Build the DSH 0.4 WorkspaceLocation for one addressed Session file.
 * @param {{ path: string, hostId?: string }} file - Parsed session file address.
 * @returns {{ path: string, hostId?: string }} Location accepted by workspaceFiles RPCs.
 */
export function workspaceLocationOf(file) {
  return file.hostId === undefined
    ? { path: file.path }
    : { hostId: file.hostId, path: file.path }
}

/**
 * Build a stable browser-storage key for one document's view state. Absolute
 * paths share view state across Sessions for the same file; relative paths are
 * scoped to their Session because they resolve against different roots.
 * @param {{ sessionId: string, path: string, hostId?: string } | null} file - Parsed session file address.
 * @returns {string} Storage key, or an empty string when no document is addressed.
 */
export function viewStateKeyFor(file) {
  if (!file || typeof file.path !== 'string' || file.path === '') return ''
  const absolute = file.path.startsWith('/')
    || /^[A-Za-z]:[\\/]/u.test(file.path)
    || file.path.startsWith('\\\\')
  return JSON.stringify(absolute
    ? [file.hostId ?? null, file.path]
    : [file.hostId ?? null, file.sessionId, file.path])
}

/** Opaque per-open-document id; the path and file_version remain the durable locators. */
function makeFileId() {
  try {
    const uuid = globalThis.crypto?.randomUUID?.()
    if (typeof uuid === 'string' && uuid !== '') return uuid
  } catch {
    // Fall through to the non-crypto id for restricted webviews.
  }
  return `so-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`
}

/**
 * Shared selection + session input-action state between the document body and
 * the root-scoped AI overlay. Knowledge of the Session's InputActions comes
 * from the document's own session slot, not from a mounted composer: a New
 * Session hero does not mount the composer dock, yet workspace files can still
 * be opened and edited there.
 */
function createAiStore() {
  let snapshot = { selection: null, actionsRevision: 0 }
  const listeners = new Set()
  const actionSets = new Map()
  const actionRefs = new Map()
  const emit = () => {
    for (const listener of [...listeners]) listener()
  }
  const bumpActions = () => {
    snapshot = { ...snapshot, actionsRevision: snapshot.actionsRevision + 1 }
    emit()
  }
  return {
    subscribe(listener) {
      listeners.add(listener)
      return () => { listeners.delete(listener) }
    },
    getSnapshot() { return snapshot },
    setSelection(selection) {
      if (snapshot.selection === selection) return
      snapshot = { ...snapshot, selection }
      emit()
    },
    clearSelection(owner) {
      if (snapshot.selection === null) return
      if (owner !== undefined && snapshot.selection.owner !== owner) return
      snapshot = { ...snapshot, selection: null }
      emit()
    },
    /**
     * Keep one Session's InputActions available while at least one document
     * holds them. Several tabs or panes may show the same Session, so release
     * only removes the action set once its last holder lets go.
     * @param {string} sessionId
     * @param {object} value
     * @returns {() => void}
     */
    retainActions(sessionId, value) {
      if (!sessionId || !value) return () => {}
      const current = actionRefs.get(sessionId)
      if (current && current.value === value) {
        current.count += 1
      } else {
        // A replaced binding supplies a new InputActions object. Old holders
        // become no-ops when they release because their value no longer matches.
        actionRefs.set(sessionId, { value, count: 1 })
        actionSets.set(sessionId, value)
        bumpActions()
      }
      let held = true
      return () => {
        if (!held) return
        held = false
        const entry = actionRefs.get(sessionId)
        if (!entry || entry.value !== value) return
        entry.count -= 1
        if (entry.count > 0) return
        actionRefs.delete(sessionId)
        if (actionSets.get(sessionId) !== value) return
        actionSets.delete(sessionId)
        bumpActions()
      }
    },
    actionsFor(sessionId) { return actionSets.get(sessionId) },
  }
}

function normalizeSelectionText(value) {
  return typeof value === 'string' ? value.replace(/\r\n?/gu, '\n') : ''
}

function isHighSurrogateUnit(unit) {
  return unit >= 0xD800 && unit <= 0xDBFF
}

function isLowSurrogateUnit(unit) {
  return unit >= 0xDC00 && unit <= 0xDFFF
}

/** Clip text to UTF-16 code units without cutting a surrogate pair in half. */
export function truncateSelectionText(text, limit = AI_QUOTE_LIMIT) {
  const value = normalizeSelectionText(text)
  const cap = Number.isFinite(limit) ? Math.max(0, Math.trunc(limit)) : AI_QUOTE_LIMIT
  if (value.length <= cap) return value
  let end = cap
  if (end > 0 && isHighSurrogateUnit(value.charCodeAt(end - 1))) end -= 1
  return value.slice(0, end)
}

function selectionContextBefore(text, offset) {
  const end = Math.max(0, Math.min(text.length, offset))
  let start = Math.max(0, end - SELECTION_CONTEXT_LIMIT)
  if (start > 0 && start < end && isLowSurrogateUnit(text.charCodeAt(start))) start += 1
  return text.slice(start, end)
}

function selectionContextAfter(text, offset) {
  const start = Math.max(0, Math.min(text.length, offset))
  let end = Math.min(text.length, start + SELECTION_CONTEXT_LIMIT)
  if (end > start && end < text.length && isHighSurrogateUnit(text.charCodeAt(end - 1))) end -= 1
  return text.slice(start, end)
}

function selectionPreview(text) {
  const collapsed = normalizeSelectionText(text).replace(/\s+/gu, ' ').trim()
  const clipped = truncateSelectionText(collapsed, SELECTION_PREVIEW_LIMIT)
  return clipped.length < collapsed.length ? `${clipped}…` : clipped
}

function locateSelectionParagraph(paragraphs, position) {
  if (!Number.isFinite(position) || position < 0) return null
  for (let index = 0; index < paragraphs.length; index += 1) {
    const paragraph = paragraphs[index]
    if (position > paragraph.end) continue
    if (position < paragraph.start) return null
    return { index, offset: position - paragraph.start }
  }
  return null
}

/**
 * Turn one DOCX selection plus the editor's paragraph model into the structured
 * payload sent to AI. Offsets are UTF-16 code units over the body paragraphs
 * joined by one LF. When that projection cannot be verified, the payload keeps
 * the selected text and context but omits the global range fields.
 * @param {object} input - Paragraphs, editor range, selected text, document identity, and capture metadata.
 * @returns {{ payload: object, text: string, originalLength: number, truncated: boolean, excerpt: string } | null} Resolved selection reference, or null when there is no text.
 */
export function buildSelectionReference(input) {
  if (!input || typeof input !== 'object') return null
  const selectedText = normalizeSelectionText(input.selectedText)
  if (selectedText.trim() === '') return null
  const limit = Number.isFinite(input.limit) ? Math.max(1, Math.trunc(input.limit)) : AI_QUOTE_LIMIT
  const paragraphs = []
  let cursor = 0
  for (const source of Array.isArray(input.paragraphs) ? input.paragraphs : []) {
    if (!source || typeof source.blockId !== 'string' || typeof source.text !== 'string') continue
    const text = normalizeSelectionText(source.text)
    const start = cursor
    const end = start + text.length
    paragraphs.push({ blockId: source.blockId, text, start, end })
    cursor = end + 1
  }
  const byBlock = new Map()
  for (let index = 0; index < paragraphs.length; index += 1) {
    if (!byBlock.has(paragraphs[index].blockId)) byBlock.set(paragraphs[index].blockId, index)
  }
  const resolveEndpoint = (endpoint) => {
    if (!endpoint || typeof endpoint !== 'object' || typeof endpoint.blockId !== 'string' || typeof endpoint.offset !== 'number' || !Number.isFinite(endpoint.offset)) return null
    const index = byBlock.get(endpoint.blockId)
    if (index === undefined) return null
    const paragraph = paragraphs[index]
    const offset = Math.max(0, Math.min(paragraph.text.length, Math.trunc(endpoint.offset)))
    return { index, offset, position: paragraph.start + offset }
  }
  const anchor = resolveEndpoint(input.range && input.range.anchor)
  const head = resolveEndpoint(input.range && input.range.head)
  const scope = input.range && input.range.scope
  const bodyScope = scope === undefined || scope === null || scope.kind === 'body'
  const hasEndpoints = anchor !== null && head !== null
  const startPosition = hasEndpoints ? Math.min(anchor.position, head.position) : null
  const endPosition = hasEndpoints ? Math.max(anchor.position, head.position) : null
  let globalRange = null
  if (hasEndpoints && bodyScope && endPosition > startPosition) {
    const projection = paragraphs.map(paragraph => paragraph.text).join('\n')
    const projected = projection.slice(startPosition, endPosition)
    if (projected === selectedText) {
      const text = truncateSelectionText(projected, limit)
      globalRange = {
        begin: startPosition,
        end: startPosition + text.length,
        text,
      }
    }
  }
  const text = globalRange ? globalRange.text : truncateSelectionText(selectedText, limit)
  const truncated = text.length < selectedText.length
  const contextStart = globalRange ? globalRange.begin : startPosition
  const contextEnd = globalRange ? globalRange.end : endPosition
  const startParagraph = contextStart === null ? null : locateSelectionParagraph(paragraphs, contextStart)
  const endParagraph = contextEnd === null ? null : locateSelectionParagraph(paragraphs, contextEnd)
  const contextBefore = startParagraph === null
    ? ''
    : selectionContextBefore(paragraphs[startParagraph.index].text, startParagraph.offset)
  const contextAfter = endParagraph === null || (!globalRange && truncated)
    ? ''
    : selectionContextAfter(paragraphs[endParagraph.index].text, endParagraph.offset)
  let paragraphRanges
  if (globalRange) {
    paragraphRanges = []
    for (let index = 0; index < paragraphs.length; index += 1) {
      const paragraph = paragraphs[index]
      const start = Math.max(globalRange.begin, paragraph.start)
      const end = Math.min(globalRange.end, paragraph.end)
      if (start < end) {
        paragraphRanges.push({
          block_id: paragraph.blockId,
          flattened_index: index,
          start: start - paragraph.start,
          end: end - paragraph.start,
        })
      } else if (paragraph.start === paragraph.end && paragraph.start > globalRange.begin && paragraph.start < globalRange.end) {
        paragraphRanges.push({ block_id: paragraph.blockId, flattened_index: index, start: 0, end: 0 })
      }
    }
  }
  const fileId = typeof input.fileId === 'string' ? input.fileId : ''
  const payload = {
    format: SELECTION_FORMAT,
    type: 'local',
    path: typeof input.path === 'string' ? input.path : '',
    file_id: fileId,
    ...(typeof input.fileVersion === 'string' && input.fileVersion !== '' ? { file_version: input.fileVersion } : {}),
    source: 'doc',
    timestamp: typeof input.timestamp === 'number' ? input.timestamp : Date.now(),
    ...(globalRange === null ? {} : {
      rangeId: `${fileId}#doc!${globalRange.begin}-${globalRange.end}`,
      ranges: [{ begin: globalRange.begin, end: globalRange.end, length: globalRange.text.length }],
      ...(paragraphRanges && paragraphRanges.length > 0 ? { paragraphs: paragraphRanges } : {}),
      coordinate: { ...SELECTION_COORDINATE },
    }),
    dirty: input.dirty === true,
    truncated,
    ...(truncated ? { full_length: selectedText.length } : {}),
    context_before: contextBefore,
    context_after: contextAfter,
    text,
  }
  return {
    payload,
    text,
    originalLength: selectedText.length,
    truncated,
    excerpt: selectionPreview(text),
  }
}

/**
 * Insert one structured, atomic selection quote at the composer's current
 * caret/selection end without replacing a selected draft and without
 * submitting. The user's comment is part of the quote payload and summary, so
 * removing the quote removes the comment with it.
 * @param {object} actions - The session's InputActions.
 * @param {{ text: string, summary?: object }} payload - Quote raw text and composer summary.
 * @returns {boolean} True when the quote reached the draft.
 */
export function appendQuoteToComposer(actions, payload) {
  if (!actions) return false
  const text = String((payload && payload.text) || '').trim()
  if (text === '') return false
  try {
    const capture = () => {
      try {
        return typeof actions.captureInsertion === 'function' ? actions.captureInsertion() : null
      } catch {
        return null
      }
    }
    // Never pass a non-collapsed composer selection to insertText: DSH retains
    // the composer's selection when it loses focus, and replacing that span
    // would delete draft text the user did not ask us to touch.
    const collapse = (span) => {
      if (!span) return null
      const end = typeof span.end === 'number' ? span.end : span.start
      if (typeof end !== 'number') return span
      return { ...span, start: end, end }
    }
    const insertPlain = (value) => {
      if (typeof actions.insertText !== 'function') return false
      for (let attempt = 0; attempt < 2; attempt += 1) {
        const span = collapse(capture())
        if (!span) return false
        if (actions.insertText(value, span) !== false) return true
      }
      return false
    }
    // A separator is needed when there is draft content before the insertion
    // point (or a non-collapsed selection). We insert it after the selection
    // with a collapsed span, preserving that selection.
    const hasContentBeforeInsertion = () => {
      const span = capture()
      return Boolean(span && (
        (typeof span.start === 'number' && span.start > 0)
        || (typeof span.start === 'number' && typeof span.end === 'number' && span.end > span.start)
      ))
    }

    if (hasContentBeforeInsertion()) insertPlain('\n')

    let inserted = false
    if (typeof actions.insertQuote === 'function') {
      try {
        inserted = actions.insertQuote(text, payload && payload.summary) !== false
      } catch (error) {
        console.error('[dsh-simple-office] insertQuote failed', error)
        inserted = false
      }
    }
    if (inserted) return true

    // A command claim or another composer lock can refuse the atomic chip; keep
    // the same content as plain text rather than losing the request.
    const quoted = text.split('\n').map(line => (line ? `> ${line}` : '>')).join('\n')
    return insertPlain(quoted)
  } catch (error) {
    console.error('[dsh-simple-office] adding the quote failed', error)
    return false
  }
}

/**
 * Spell a path using DSH's `@file` mention grammar. Whitespace needs quotes;
 * characters the grammar cannot represent safely return null.
 * @param {string} value - Path from the opened document address.
 * @returns {string | null} `@path`/`@"path with spaces"`, or null when unrepresentable.
 */
export function formatFileMentionForPath(value) {
  const path = typeof value === 'string' ? value : ''
  if (path === '' || /[\u0000-\u001f\u007f-\u009f"]/u.test(path)) return null
  return /\s/u.test(path) ? `@"${path}"` : `@${path}`
}

/**
 * Build the raw text of one selection quote: a file mention line, a readable
 * marker, and the structured payload. DSH's quote node adds the Markdown
 * blockquote prefix when the message is sent.
 * @param {object} payload - Structured selection reference.
 * @param {string} label - Localized marker label such as `文档选区`.
 * @returns {string} Complete quote text, or an empty string for an invalid payload.
 */
export function formatSelectionQuote(payload, label) {
  if (!payload || typeof payload !== 'object') return ''
  const marker = typeof label === 'string' && label !== '' ? label : 'Document selection'
  const lines = []
  const mention = formatFileMentionForPath(payload.path)
  if (mention !== null) lines.push(mention, '')
  lines.push(`[${marker}]`, JSON.stringify(payload, null, 2))
  return lines.join('\n')
}

/**
 * Add the user's comment to one prepared selection and build the raw quote
 * text and compact summary together. The comment is stored in the payload and
 * as the quote summary body, making the quote and comment one atomic draft
 * item: deleting the quote also deletes the comment.
 * @param {{ payload: object, excerpt: string, truncated: boolean }} prepared - Selection data before the comment.
 * @param {{ comment: string, label: string, title: string, truncatedLabel?: string }} meta - Comment and localized display labels.
 * @returns {{ payload: object, summary: { label: string, title: string, detail: string, body: string }, text: string } | null} Quote submission data, or null when invalid.
 */
export function composeSelectionQuote(prepared, meta) {
  if (!prepared || typeof prepared !== 'object' || !prepared.payload || typeof prepared.payload !== 'object') return null
  const comment = typeof meta?.comment === 'string' ? meta.comment.trim() : ''
  if (comment === '') return null
  const label = typeof meta?.label === 'string' && meta.label !== '' ? meta.label : 'Document selection'
  const title = typeof meta?.title === 'string' && meta.title !== '' ? meta.title : 'document.docx'
  const truncatedLabel = typeof meta?.truncatedLabel === 'string' ? meta.truncatedLabel.trim() : ''
  const payload = { ...prepared.payload, comment }
  const detail = `${typeof prepared.excerpt === 'string' ? prepared.excerpt : ''}${prepared.truncated && truncatedLabel !== '' ? ` ${truncatedLabel}` : ''}`
  return {
    payload,
    summary: { label, title, detail, body: comment },
    text: formatSelectionQuote(payload, label),
  }
}

/**
 * Rebuild the readable summary of a sent selection quote from its persisted
 * raw text. DSH keeps only the Markdown blockquote after sending and discards
 * the composer QuoteSummary, so the chat renderer needs this reconstruction.
 * @param {string} text - Decoded quote text (blockquote markers removed).
 * @returns {{ label: string, title: string, detail: string, body: string, truncated: boolean } | null} Summary, or null when this is not a supported selection quote.
 */
export function parseSelectionQuoteText(text) {
  if (typeof text !== 'string' || text === '') return null
  const lines = text.replace(/\r\n?/gu, '\n').split('\n')
  let jsonStart = -1
  for (let index = 0; index < lines.length; index += 1) {
    if (lines[index] === '{') {
      jsonStart = index
      break
    }
  }
  if (jsonStart < 1) return null
  const marker = /^\[([^\]\n]+)\]$/u.exec(lines[jsonStart - 1] ?? '')
  if (marker === null) return null
  let payload
  try {
    payload = JSON.parse(lines.slice(jsonStart).join('\n'))
  } catch {
    return null
  }
  if (!payload || typeof payload !== 'object' || Array.isArray(payload)) return null
  if (payload.format !== SELECTION_FORMAT) return null
  if (typeof payload.path !== 'string' || typeof payload.text !== 'string') return null
  const comment = typeof payload.comment === 'string' ? payload.comment.trim() : ''
  const label = marker[1].trim()
  if (comment === '' || label === '') return null
  const fileName = payload.path.split(/[\\/]/u).filter(Boolean).pop()
  return {
    label,
    title: fileName || payload.path || 'document.docx',
    detail: selectionPreview(payload.text),
    body: comment,
    truncated: payload.truncated === true,
  }
}

/**
 * Decode the `>` markers from one Markdown blockquote range.
 * @param {string} text - Blockquote source including markers.
 * @returns {string} Quote content with normalized line endings.
 */
function decodeSelectionQuote(text) {
  return text.replace(/\r\n?/gu, '\n').replace(/^ {0,3}>[ \t]?/gmu, '')
}

/**
 * User-text rule that claims only this plugin's sent selection blockquotes.
 * DSH's generic quote rule stays responsible for every other blockquote and
 * for the separators around these blocks.
 */
const selectionQuoteRule = {
  id: SELECTION_QUOTE_ID,
  order: -100,
  match(text, from) {
    const pattern = /^ {0,3}>[^\r\n]*(?:\r?\n {0,3}>[^\r\n]*)*/gmu
    for (const match of text.matchAll(pattern)) {
      const start = match.index
      const end = start + match[0].length
      if (start < from) continue
      const summary = parseSelectionQuoteText(decodeSelectionQuote(match[0]))
      if (summary === null) continue
      return { id: SELECTION_QUOTE_ID, start, end, data: summary }
    }
    return undefined
  },
}

/**
 * Whether one keyboard event should act like clicking the dialog's confirm
 * button. Shift+Enter and IME composition are left to the textarea.
 * @param {object} event - Keyboard event, including a React synthetic event.
 * @returns {boolean} True for an unmodified, non-composing Enter.
 */
export function isConfirmEnter(event) {
  if (!event || event.key !== 'Enter') return false
  if (event.shiftKey || event.ctrlKey || event.altKey || event.metaKey) return false
  const native = event.nativeEvent ?? event
  if (native?.isComposing === true || event.isComposing === true) return false
  if (native?.keyCode === 229 || event.keyCode === 229) return false
  return true
}

const FLUENT_AI_ICON = 'm14.88.28.35 1.07a2.2 2.2 0 0 0 1.4 1.4l1.07.35h.02a.42.42 0 0 1 0 .8l-1.07.35a2.2 2.2 0 0 0-1.4 1.4l-.35 1.07a.42.42 0 0 1-.8 0l-.35-1.07a2.2 2.2 0 0 0-1.4-1.4l-1.07-.35a.42.42 0 0 1 0-.8l1.07-.35a2.2 2.2 0 0 0 1.38-1.4l.35-1.07a.42.42 0 0 1 .8 0m4.9 7.93-.76-.25a1.6 1.6 0 0 1-1-1l-.25-.76a.3.3 0 0 0-.57 0l-.25.77a1.6 1.6 0 0 1-.98 1l-.77.24a.3.3 0 0 0 0 .57l.77.25a1.6 1.6 0 0 1 1 1l.24.77a.3.3 0 0 0 .58 0l.24-.77a1.6 1.6 0 0 1 1-1l.77-.24a.3.3 0 0 0 0-.57zM17.5 12q-.4 0-.73-.22a7 7 0 0 1-10.2 4.33l-.08-.04-.1-.02h-.18l-3.02.76.75-3.02.02-.1a.5.5 0 0 0-.07-.27A7 7 0 0 1 10.1 3a1.4 1.4 0 0 1 .86-.85l.22-.07A8 8 0 0 0 2 10v.35l.03.38q.15 1.53.83 2.89l.06.12-.9 3.64-.02.08v.08c.03.3.31.52.62.45l3.65-.91.12.06a8 8 0 0 0 11.37-5.16z'
const FLUENT_CHECK_ICON = 'M3.37 10.17a.5.5 0 0 0-.74.66l4 4.5c.19.22.52.23.72.02l10.5-10.5a.5.5 0 0 0-.7-.7L7.02 14.27z'
const FLUENT_CLOSE_ICON = 'm4.09 4.22.06-.07a.5.5 0 0 1 .63-.06l.07.06L10 9.29l5.15-5.14a.5.5 0 0 1 .63-.06l.07.06c.18.17.2.44.06.63l-.06.07L10.71 10l5.14 5.15c.18.17.2.44.06.63l-.06.07a.5.5 0 0 1-.63.06l-.07-.06L10 10.71l-5.15 5.14a.5.5 0 0 1-.63.06l-.07-.06a.5.5 0 0 1-.06-.63l.06-.07L9.29 10 4.15 4.85a.5.5 0 0 1-.06-.63l.06-.07z'

/** Fluent UI System Icons art shared by the trigger and the dialog chrome. */
function FluentGlyph({ className, children }) {
  return (
    <svg
      className={className}
      viewBox="0 0 20 20"
      fill="currentColor"
      aria-hidden="true"
      focusable="false"
    >
      {children}
    </svg>
  )
}

function AiSparkleGlyph({ className }) {
  return <FluentGlyph className={className}><path d={FLUENT_AI_ICON} /></FluentGlyph>
}

function errorMessage(error) {
  if (error instanceof Error) return error.message
  if (typeof error === 'string') return error
  if (error && typeof error.message === 'string') return error.message
  return ''
}

class EditorErrorBoundary extends React.Component {
  constructor(props) {
    super(props)
    this.state = { error: null }
  }

  static getDerivedStateFromError(error) {
    return { error }
  }

  componentDidCatch(error) {
    console.error('[dsh-simple-office] DOCX view crashed', error)
  }

  render() {
    if (this.state.error !== null) return this.props.fallback(this.state.error)
    return this.props.children
  }
}

function LoadingState({ label }) {
  return (
    <div className="dsh-simple-office-state" role="status" aria-live="polite">
      <span className="dsh-simple-office-spinner" aria-hidden="true" />
      <span>{label}</span>
    </div>
  )
}

function StateMessage({ title, hint, detail, actionLabel, onAction }) {
  return (
    <div className="dsh-simple-office-state" role="alert">
      <div className="dsh-simple-office-state-title">{title}</div>
      {hint ? <p className="dsh-simple-office-hint">{hint}</p> : null}
      {detail ? <code className="dsh-simple-office-detail">{detail}</code> : null}
      {onAction && actionLabel ? (
        <button type="button" className="dsh-simple-office-button outline" onClick={onAction}>
          {actionLabel}
        </button>
      ) : null}
    </div>
  )
}

/**
 * Register the DOCX document-preview definition and its body.
 * @param {import('@deepseek-ai/cordis').Context} ctx - Client context carrying the injected services.
 */
export function apply(ctx) {
  ctx.effect(() => ctx.locale.register(NS, { zh, en }), 'dsh-simple-office: dictionaries')
  const boundT = ctx.locale.bind(NS)

  ctx.effect(
    () => ctx.uiConversation.userText.register(selectionQuoteRule),
    'dsh-simple-office: sent selection quote rule',
  )

  ctx.effect(() => ctx.documentPreviews.register({
    id: IMPL_ID,
    extensions: ['docx'],
    binaryExtensions: ['docx'],
    priority: 'extension',
    title: () => boundT('renderer.title'),
    loading: 'renderer',
    wrap: false,
  }), 'dsh-simple-office: docx preview definition')

  const theme = {
    subscribe: listener => ctx.on('theme/change', () => { listener() }),
    get: () => (ctx.theme.getTheme().active.colorScheme === 'dark' ? 'dark' : 'light'),
  }
  const locale = {
    subscribe: listener => ctx.on('locale/change', () => { listener() }),
    get: () => ctx.locale.getLocale().active,
  }
  const ai = createAiStore()

  function DocxDocumentBody(props) {
    const { resourceAddress, content, t: injectedT } = props
    const tabInfo = props.useTabInfo()
    const tabSignal = tabInfo.tab.signal
    const colorMode = React.useSyncExternalStore(theme.subscribe, theme.get, theme.get)
    const activeLocale = React.useSyncExternalStore(locale.subscribe, locale.get, locale.get)
    const t = React.useMemo(() => {
      if (typeof injectedT === 'function') return injectedT
      return (key) => {
        const dict = ctx.locale.getLocale().active.toLowerCase().startsWith('zh') ? zh : en
        return dict[key] ?? key
      }
    }, [injectedT])

    const file = React.useMemo(() => parseSessionFileAddress(resourceAddress), [resourceAddress])
    const viewStateKey = React.useMemo(() => viewStateKeyFor(file), [file])
    const selectionOwnerId = React.useId()
    const sessionId = props.sessionId ?? (file === null ? null : file.sessionId)
    const inputActions = props.inputActions
    const inputAvailable = typeof props.useInput === 'function'
      ? props.useInput(state => state !== undefined)
      : inputActions !== undefined
    React.useEffect(() => {
      if (!sessionId || !inputActions || !inputAvailable) return undefined
      return ai.retainActions(sessionId, inputActions)
    }, [ai, inputActions, inputAvailable, sessionId])
    const selectionContextRef = React.useRef({})
    selectionContextRef.current = {
      owner: selectionOwnerId,
      sessionId,
      visible: tabInfo.tab.visible,
      filePath: file === null ? 'document.docx' : file.path,
      fileName: file === null ? 'document.docx' : (file.path.split('/').pop() || file.path),
    }

    const request = content && content.kind === 'renderer' ? content : null
    const revision = request === null ? -1 : request.revision
    const contentKind = content ? content.kind : 'none'

    const [view, setView] = React.useState({
      phase: 'loading', bytes: null, error: '', problem: '',
    })
    const viewRef = React.useRef(view)
    viewRef.current = view

    const [editor, setEditor] = React.useState({
      phase: 'loading', Component: null, error: '', retryable: false,
    })
    const [editorAttempt, setEditorAttempt] = React.useState(0)

    const [dirty, setDirty] = React.useState(false)
    const dirtyRef = React.useRef(false)
    const [saving, setSaving] = React.useState(false)
    const savingRef = React.useRef(false)
    const [saveError, setSaveError] = React.useState('')
    const [externalChange, setExternalChange] = React.useState(false)
    const [conflictBusy, setConflictBusy] = React.useState(false)
    const [zoomSlot, setZoomSlot] = React.useState(null)
    const conflictBusyRef = React.useRef(false)
    conflictBusyRef.current = conflictBusy

    const requestRef = React.useRef(request)
    requestRef.current = request
    const pendingRequestRef = React.useRef(null)
    const editorRef = React.useRef(null)
    const baseVersionRef = React.useRef(undefined)
    const loadedAddressRef = React.useRef(null)
    const absolutePathRef = React.useRef(null)
    const fileIdRef = React.useRef({ key: null, id: null })

    const publishSelection = React.useCallback((instance) => {
      const context = selectionContextRef.current
      if (!instance || !context.visible || !context.sessionId) {
        ai.clearSelection(context.owner)
        return
      }
      let text = ''
      let rect = null
      let range = null
      try {
        range = typeof instance.getSelectionRange === 'function' ? instance.getSelectionRange() : null
        const collapsed = range !== null
          && range.anchor.blockId === range.head.blockId
          && range.anchor.offset === range.head.offset
        if (!range || collapsed) {
          ai.clearSelection(context.owner)
          return
        }
        text = typeof instance.query === 'function' ? instance.query({ type: 'selectedText' }) : ''
        rect = typeof instance.getCaretRect === 'function' ? instance.getCaretRect() : null
      } catch (error) {
        console.error('[dsh-simple-office] reading the selection failed', error)
        ai.clearSelection(context.owner)
        return
      }
      const rawText = typeof text === 'string' ? text : ''
      if (rawText.trim() === '' || !rect) {
        ai.clearSelection(context.owner)
        return
      }
      const capturedRange = {
        anchor: { blockId: range.anchor.blockId, offset: range.anchor.offset },
        head: { blockId: range.head.blockId, offset: range.head.offset },
        ...(range.scope ? { scope: { ...range.scope } } : {}),
      }
      const owner = context.owner
      const sessionId = context.sessionId
      const filePath = context.filePath
      const fileName = context.fileName
      const fileKey = `${sessionId ?? ''}\u0000${filePath}`
      const retain = typeof instance.retainSelection === 'function'
        ? () => {
            try {
              return instance.retainSelection()
            } catch (error) {
              console.error('[dsh-simple-office] retaining the selection failed', error)
              return null
            }
          }
        : null
      const release = typeof instance.releaseSelection === 'function'
        ? (pin) => {
            try {
              instance.releaseSelection(pin)
            } catch (error) {
              console.error('[dsh-simple-office] releasing the selection failed', error)
            }
          }
        : null
      // The paragraph model can be much larger than the selected span. Read it
      // only when the user actually adds the quote, not while dragging a selection.
      const prepare = () => {
        let paragraphs = []
        try {
          const entries = typeof instance.getParagraphs === 'function' ? instance.getParagraphs() : []
          if (Array.isArray(entries)) {
            paragraphs = entries.map(entry => ({
              blockId: entry && entry.blockId,
              text: entry && entry.text,
            }))
          }
        } catch (error) {
          console.error('[dsh-simple-office] reading the paragraph model failed', error)
        }
        try {
          let identity = fileIdRef.current
          if (identity.key !== fileKey || typeof identity.id !== 'string' || identity.id === '') {
            identity = { key: fileKey, id: makeFileId() }
            fileIdRef.current = identity
          }
          return buildSelectionReference({
            paragraphs,
            range: capturedRange,
            selectedText: rawText,
            path: absolutePathRef.current || filePath,
            fileId: identity.id,
            fileVersion: baseVersionRef.current,
            dirty: dirtyRef.current,
            timestamp: Date.now(),
          })
        } catch (error) {
          console.error('[dsh-simple-office] building the selection reference failed', error)
          return null
        }
      }
      ai.setSelection({
        owner,
        sessionId,
        filePath,
        fileName,
        rect: { x: rect.x, y: rect.y, width: rect.width, height: rect.height, top: rect.top, right: rect.right, bottom: rect.bottom, left: rect.left },
        retain,
        release,
        prepare,
      })
    }, [])

    // Load the editor chunk lazily and independently from the file bytes.
    React.useEffect(() => {
      let active = true
      setEditor({ phase: 'loading', Component: null, error: '', retryable: false })
      loadEditorModule().then(
        (module) => {
          if (!active) return
          const Component = module && module.DocxEditorBody
          if (typeof Component !== 'function') {
            // The chunk is already materialized and cached by DSH; retrying the same build cannot fix a missing export.
            setEditor({
              phase: 'error', Component: null, retryable: false,
              error: 'client.docx.js did not export DocxEditorBody',
            })
            return
          }
          setEditor({ phase: 'ready', Component, error: '', retryable: false })
        },
        (error) => {
          if (active) setEditor({ phase: 'error', Component: null, error: errorMessage(error), retryable: true })
        },
      )
      return () => { active = false }
    }, [editorAttempt])

    // Read the current content revision, unless an editor with local edits must stay mounted.
    React.useEffect(() => {
      if (request === null) return undefined

      const sameAddress = loadedAddressRef.current === resourceAddress
      if (viewRef.current.phase === 'ready' && sameAddress) {
        if (savingRef.current) {
          pendingRequestRef.current = request
          return undefined
        }
        if (dirtyRef.current) {
          // The preview's automatic refresh replaced the content request. Keep the editor alive
          // and let the user choose between the external file and the local edits.
          pendingRequestRef.current = request
          setExternalChange(true)
          return undefined
        }
      }

      let active = true
      const controller = new AbortController()
      const abortFromTab = () => { controller.abort() }
      if (tabSignal.aborted) abortFromTab()
      else tabSignal.addEventListener('abort', abortFromTab, { once: true })

      dirtyRef.current = false
      savingRef.current = false
      conflictBusyRef.current = false
      pendingRequestRef.current = null
      editorRef.current = null
      baseVersionRef.current = undefined
      absolutePathRef.current = null
      setDirty(false)
      setSaving(false)
      setExternalChange(false)
      setSaveError('')
      setConflictBusy(false)
      setView({ phase: 'loading', bytes: null, error: '', problem: '' })
      ai.clearSelection(selectionOwnerId)

      const file = parseSessionFileAddress(resourceAddress)
      if (file === null) {
        if (requestRef.current) requestRef.current.failed()
        loadedAddressRef.current = resourceAddress
        setView({ phase: 'error', bytes: null, error: '', problem: 'address' })
      } else {
        ctx.remote.workspaceFiles.readBytes(
          file.sessionId,
          workspaceLocationOf(file),
          {},
          controller.signal,
        ).then(
          (result) => {
            if (!active || controller.signal.aborted) return
            if (result.ok) {
              baseVersionRef.current = result.value.version
              absolutePathRef.current = typeof result.value.absolutePath === 'string'
                ? result.value.absolutePath
                : null
              loadedAddressRef.current = resourceAddress
              pendingRequestRef.current = null
              if (requestRef.current) requestRef.current.loaded(result.value.version)
              setView({ phase: 'ready', bytes: result.value.data, error: '', problem: '' })
            } else {
              if (requestRef.current) requestRef.current.failed()
              loadedAddressRef.current = resourceAddress
              setView({
                phase: 'error', bytes: null, error: errorMessage(result.error && result.error.message),
                problem: 'read',
              })
            }
          },
          (error) => {
            if (!active || controller.signal.aborted) return
            if (requestRef.current) requestRef.current.failed()
            loadedAddressRef.current = resourceAddress
            setView({
              phase: 'error', bytes: null, error: errorMessage(error), problem: 'read',
            })
          },
        )
      }

      return () => {
        active = false
        controller.abort()
        tabSignal.removeEventListener('abort', abortFromTab)
      }
    }, [contentKind, revision, resourceAddress, tabSignal, selectionOwnerId])

    // A hidden tab or a replaced editor must not leave a stale floating trigger.
    React.useEffect(() => () => {
      ai.clearSelection(selectionOwnerId)
    }, [view.phase, editor.phase, tabInfo.tab.visible, selectionOwnerId, ai])

    // Warn before a page reload/close would drop unsaved edits.
    React.useEffect(() => {
      if (!dirty || typeof window === 'undefined') return undefined
      const onBeforeUnload = (event) => {
        event.preventDefault()
        event.returnValue = ''
      }
      window.addEventListener('beforeunload', onBeforeUnload)
      return () => window.removeEventListener('beforeunload', onBeforeUnload)
    }, [dirty])

    const handleEditorReady = React.useCallback((instance) => {
      editorRef.current = instance
    }, [])

    const handleEditorChange = React.useCallback((change) => {
      // Load/refresh/recovery replacements are not local edits.
      if (change && change.source) return
      if (!dirtyRef.current) {
        dirtyRef.current = true
        setDirty(true)
      }
      setSaveError('')
    }, [])

    const reloadDocument = () => {
      if (savingRef.current || conflictBusyRef.current) return
      dirtyRef.current = false
      editorRef.current = null
      baseVersionRef.current = undefined
      absolutePathRef.current = null
      pendingRequestRef.current = null
      setDirty(false)
      setExternalChange(false)
      setSaveError('')
      setView({ phase: 'loading', bytes: null, error: '', problem: '' })
      ai.clearSelection(selectionOwnerId)
      if (requestRef.current) requestRef.current.reload()
    }

    const keepLocalEdits = () => {
      if (savingRef.current || conflictBusyRef.current) return
      const file = parseSessionFileAddress(resourceAddress)
      if (file === null) {
        setSaveError(t('docx.badAddress'))
        return
      }
      conflictBusyRef.current = true
      setConflictBusy(true)
      ctx.remote.workspaceFiles.stat(
        file.sessionId,
        workspaceLocationOf(file),
        tabSignal,
      ).then(
        (result) => {
          if (tabSignal.aborted) return
          conflictBusyRef.current = false
          setConflictBusy(false)
          if (!result.ok) {
            console.error('[dsh-simple-office] could not read the external file version', result.error)
            setSaveError(t('docx.versionUnavailable'))
            return
          }
          baseVersionRef.current = result.value.version
          if (typeof result.value.absolutePath === 'string') absolutePathRef.current = result.value.absolutePath
          pendingRequestRef.current = null
          if (requestRef.current) requestRef.current.loaded(result.value.version)
          setExternalChange(false)
          setSaveError('')
        },
        (error) => {
          if (tabSignal.aborted) return
          conflictBusyRef.current = false
          setConflictBusy(false)
          console.error('[dsh-simple-office] could not read the external file version', error)
          setSaveError(t('docx.versionUnavailable'))
        },
      )
    }

    async function saveDocument() {
      if (!dirtyRef.current || savingRef.current || conflictBusyRef.current || externalChange) return
      const editor = editorRef.current
      const file = parseSessionFileAddress(resourceAddress)
      const expectedVersion = baseVersionRef.current
      if (!editor || typeof editor.save !== 'function') {
        setSaveError(t('docx.editorNotReady'))
        return
      }
      if (file === null) {
        setSaveError(t('docx.badAddress'))
        return
      }
      if (file.hostId !== undefined) {
        setSaveError(t('docx.saveRemoteUnsupported'))
        return
      }
      if (typeof expectedVersion !== 'string' || expectedVersion === '') {
        setSaveError(t('docx.versionUnavailable'))
        return
      }

      let before = null
      try {
        before = typeof editor.getDocumentHandle === 'function' ? editor.getDocumentHandle() : null
      } catch {
        before = null
      }

      savingRef.current = true
      setSaving(true)
      setSaveError('')
      let failureCode = ''

      try {
        const buffer = await editor.save()
        if (!(buffer instanceof ArrayBuffer) || buffer.byteLength === 0) {
          throw new Error('the editor returned no DOCX bytes')
        }
        const params = new URLSearchParams({
          sessionId: file.sessionId,
          path: file.path,
          expectedVersion,
        })
        const response = await fetch(`${SAVE_ROUTE}?${params.toString()}`, {
          method: 'POST',
          headers: { 'content-type': 'application/octet-stream' },
          body: buffer,
          signal: tabSignal,
        })
        let payload = null
        try {
          payload = await response.json()
        } catch {
          payload = null
        }
        if (!response.ok || !payload || payload.ok !== true) {
          failureCode = payload && typeof payload.code === 'string' ? payload.code : ''
          if (failureCode !== 'stale') {
            if (failureCode === 'sandbox' || failureCode === 'permission') {
              setSaveError(t('docx.saveDenied'))
            } else if (failureCode === 'not-found') {
              setSaveError(t('docx.fileMissing'))
            } else {
              const raw = payload && typeof payload.message === 'string' && payload.message !== ''
                ? payload.message
                : `HTTP ${response.status}`
              setSaveError(`${t('docx.saveFailed')} (${raw})`)
            }
          }
          console.error('[dsh-simple-office] save failed', {
            status: response.status,
            code: failureCode,
            message: payload && payload.message,
          })
          return
        }

        const newVersion = payload.version
        if (typeof newVersion !== 'string' || newVersion === '') {
          throw new Error('the save response did not include a new file version')
        }
        baseVersionRef.current = newVersion
        pendingRequestRef.current = null
        if (requestRef.current) requestRef.current.loaded(newVersion)

        let after = null
        try {
          after = editorRef.current && typeof editorRef.current.getDocumentHandle === 'function'
            ? editorRef.current.getDocumentHandle()
            : null
        } catch {
          after = null
        }
        // Edits made while the save was in flight belong to the next save.
        const unchanged = before !== null && after !== null
          && before.loadId === after.loadId && before.revision === after.revision
        if (unchanged) {
          dirtyRef.current = false
          setDirty(false)
        }
        setSaveError('')
      } catch (error) {
        if (tabSignal.aborted) return
        if (failureCode === '') {
          console.error('[dsh-simple-office] save request failed', error)
          setSaveError(t('docx.saveFailed'))
        }
      } finally {
        savingRef.current = false
        if (!tabSignal.aborted) {
          setSaving(false)
          // A content revision that arrived during the save is now either our own write
          // (settled through `loaded` above) or an external change that needs a choice.
          if (failureCode === 'stale' || pendingRequestRef.current !== null) {
            pendingRequestRef.current = null
            setExternalChange(true)
          }
        }
      }
    }

    const handleKeyDownCapture = (event) => {
      if (!(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey) return
      if (event.key.toLowerCase() !== 's') return
      event.preventDefault()
      event.stopPropagation()
      void saveDocument()
    }

    const canSave = dirty && !saving && !conflictBusy && !externalChange

    let body
    if (view.phase === 'error') {
      const addressProblem = view.problem === 'address'
      body = (
        <StateMessage
          title={t(addressProblem ? 'docx.badAddressTitle' : 'docx.readFailedTitle')}
          hint={t(addressProblem ? 'docx.badAddressHint' : 'docx.readFailedHint')}
          detail={view.error}
          actionLabel={addressProblem ? undefined : t('docx.retry')}
          onAction={addressProblem ? undefined : reloadDocument}
        />
      )
    } else if (view.phase === 'loading') {
      body = <LoadingState label={t('docx.loading')} />
    } else if (editor.phase === 'error') {
      body = (
        <StateMessage
          title={t('docx.editorFailedTitle')}
          hint={t('docx.editorFailedHint')}
          detail={editor.error}
          actionLabel={editor.retryable ? t('docx.retry') : undefined}
          onAction={editor.retryable ? () => { setEditorAttempt(value => value + 1) } : undefined}
        />
      )
    } else if (editor.phase === 'loading') {
      body = <LoadingState label={t('docx.loadingEditor')} />
    } else {
      const EditorBody = editor.Component
      body = (
        <EditorErrorBoundary
          key={resourceAddress}
          fallback={error => (
            <StateMessage
              title={t('docx.crashedTitle')}
              hint={t('docx.crashedHint')}
              detail={errorMessage(error)}
              actionLabel={t('docx.retry')}
              onAction={reloadDocument}
            />
          )}
        >
          <EditorBody
            bytes={view.bytes}
            colorMode={colorMode}
            locale={activeLocale}
            onReady={handleEditorReady}
            onChange={handleEditorChange}
            onSelectionChange={publishSelection}
            viewStateKey={viewStateKey}
            zoomPortalTarget={zoomSlot}
          />
        </EditorErrorBoundary>
      )
    }

    const editorReady = view.phase === 'ready' && editor.phase === 'ready'
    const saveDisabled = !canSave
    const handleScrollCapture = () => {
      ai.clearSelection(selectionOwnerId)
    }

    return (
      <div className="dsh-simple-office-root" onKeyDownCapture={handleKeyDownCapture} onScrollCapture={handleScrollCapture}>
        <style data-dsh-simple-office="shell">{shellCss}</style>
        {editorReady ? (
          <div className="dsh-simple-office-bar">
            <div className="dsh-simple-office-status">
              <span
                className="dsh-simple-office-dot"
                data-dirty={dirty ? 'true' : undefined}
                data-saving={saving ? 'true' : undefined}
                aria-hidden="true"
              />
              <span>{saving ? t('docx.saving') : dirty ? t('docx.unsaved') : t('docx.saved')}</span>
            </div>
            <div className="dsh-simple-office-bar-actions">
            <div ref={setZoomSlot} className="dsh-simple-office-zoom-slot" />
            <button
              type="button"
              className="dsh-simple-office-icon-button is-save"
              title={saving ? t('docx.saving') : t('docx.save')}
              aria-label={saving ? t('docx.saving') : t('docx.save')}
              disabled={saveDisabled}
              aria-keyshortcuts="Control+S Meta+S"
              onClick={() => { void saveDocument() }}
            >
              {saving ? (
                <span className="dsh-simple-office-spinner" aria-hidden="true" />
              ) : (
                <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" focusable="false">
                  <path d="M5 3h11l3 3v15H5z" />
                  <path d="M8 3v6h7V3" />
                  <rect x="8" y="13" width="8" height="8" rx="1" />
                </svg>
              )}
            </button>
            </div>
          </div>
        ) : null}
        {externalChange ? (
          <div className="dsh-simple-office-conflict" role="alert">
            <div className="dsh-simple-office-conflict-title">{t('docx.externalChangeTitle')}</div>
            <p className="dsh-simple-office-conflict-hint">{t('docx.externalChangeHint')}</p>
            <div className="dsh-simple-office-conflict-actions">
              <button
                type="button"
                className="dsh-simple-office-button outline"
                onClick={reloadDocument}
                disabled={saving || conflictBusy}
              >
                {t('docx.reloadDiscard')}
              </button>
              <button
                type="button"
                className="dsh-simple-office-button primary"
                onClick={keepLocalEdits}
                disabled={saving || conflictBusy}
              >
                {conflictBusy ? t('docx.conflictBusy') : t('docx.keepMine')}
              </button>
            </div>
          </div>
        ) : null}
        {saveError ? <div className="dsh-simple-office-save-error" role="alert">{saveError}</div> : null}
        {body}
      </div>
    )
  }

  function SentSelectionQuote(props) {
    const summary = props.node && typeof props.node.data === 'object' && props.node.data !== null
      ? props.node.data
      : {}
    const t = typeof props.t === 'function'
      ? props.t
      : (key) => {
          const dict = ctx.locale.getLocale().active.toLowerCase().startsWith('zh') ? zh : en
          return dict[key] ?? key
        }
    const label = typeof summary.label === 'string' && summary.label !== ''
      ? summary.label
      : t('ai.selectionLabel')
    const title = typeof summary.title === 'string' && summary.title !== ''
      ? summary.title
      : 'document.docx'
    const detailBase = typeof summary.detail === 'string' ? summary.detail : ''
    const body = typeof summary.body === 'string' ? summary.body : ''
    const detail = `${detailBase}${summary.truncated === true ? ` ${t('ai.selectionTruncated')}` : ''}`.trim()
    // The renderer's global standard prop portals the card beside the app root.
    const Portal = typeof props.useDocumentPortal === 'function' ? props.useDocumentPortal() : null
    const anchorRef = React.useRef(null)
    const hideTimerRef = React.useRef(null)
    const [position, setPosition] = React.useState(null)

    const cancelClose = React.useCallback(() => {
      if (hideTimerRef.current === null) return
      clearTimeout(hideTimerRef.current)
      hideTimerRef.current = null
    }, [])

    const scheduleClose = React.useCallback(() => {
      cancelClose()
      hideTimerRef.current = setTimeout(() => {
        hideTimerRef.current = null
        setPosition(null)
      }, 120)
    }, [cancelClose])

    const openCard = React.useCallback(() => {
      cancelClose()
      const anchor = anchorRef.current
      if (anchor === null || typeof window === 'undefined') return
      const rect = anchor.getBoundingClientRect()
      const margin = 8
      const gap = 8
      const width = Math.min(320, Math.max(120, window.innerWidth - margin * 2))
      const left = Math.min(Math.max(margin, rect.left), Math.max(margin, window.innerWidth - width - margin))
      const spaceBelow = Math.max(0, window.innerHeight - rect.bottom - margin - gap)
      const spaceAbove = Math.max(0, rect.top - margin - gap)
      const above = spaceBelow < 160 && spaceAbove > spaceBelow
      const maxHeight = Math.min(420, Math.max(96, above ? spaceAbove : spaceBelow))
      setPosition(above
        ? { left, bottom: window.innerHeight - rect.top + gap, width, maxHeight }
        : { left, top: rect.bottom + gap, width, maxHeight })
    }, [cancelClose])

    const handlePointerEnter = React.useCallback((event) => {
      if (event.pointerType === 'touch') return
      openCard()
    }, [openCard])

    React.useEffect(() => () => cancelClose(), [cancelClose])

    React.useEffect(() => {
      if (position === null) return undefined
      const close = () => { setPosition(null) }
      window.addEventListener('scroll', close, true)
      window.addEventListener('resize', close)
      return () => {
        window.removeEventListener('scroll', close, true)
        window.removeEventListener('resize', close)
      }
    }, [position])

    const card = position === null ? null : (
      <span
        className="dsh-simple-office-sent-quote-card"
        style={{ ...SENT_QUOTE_CARD_STYLE, ...position }}
        aria-hidden="true"
        onPointerEnter={cancelClose}
        onPointerLeave={scheduleClose}
      >
        <span style={SENT_QUOTE_TITLE_STYLE}>{title}</span>
        {detail === '' ? null : <span style={SENT_QUOTE_DETAIL_STYLE}>{detail}</span>}
        <span style={SENT_QUOTE_COMMENT_STYLE}>{body}</span>
      </span>
    )

    return (
      <>
        <span
          ref={anchorRef}
          className="dsh-simple-office-sent-quote"
          style={SENT_QUOTE_STYLE}
          onPointerEnter={handlePointerEnter}
          onPointerLeave={scheduleClose}
        >
          <span className="dsh-simple-office-sent-quote-mark" style={SENT_QUOTE_MARK_STYLE} aria-hidden="true">“</span>
          <span className="dsh-simple-office-sent-quote-source" style={SENT_QUOTE_SOURCE_STYLE}>
            <span aria-hidden="true">{label}</span>
            <span className="dsh-simple-office-sent-quote-sr" style={SENT_QUOTE_HIDDEN_STYLE}>
              {detail === '' ? title : `${title} ${detail}`}
            </span>
            {' '}
            <span className="dsh-simple-office-sent-quote-body" style={SENT_QUOTE_BODY_STYLE}>{body}</span>
          </span>
        </span>
        {card === null ? null : (Portal === null ? card : <Portal>{card}</Portal>)}
      </>
    )
  }

  function AiOverlay(props) {
    const snapshot = React.useSyncExternalStore(ai.subscribe, ai.getSnapshot, ai.getSnapshot)
    const t = typeof props.t === 'function'
      ? props.t
      : (key) => {
          const dict = ctx.locale.getLocale().active.toLowerCase().startsWith('zh') ? zh : en
          return dict[key] ?? key
        }
    // The renderer's global standard prop portals the modal beside the app root.
    const Portal = typeof props.useDocumentPortal === 'function' ? props.useDocumentPortal() : null
    const [dialog, setDialog] = React.useState(null)
    const [instruction, setInstruction] = React.useState('')
    const [dialogError, setDialogError] = React.useState('')
    const layerRef = React.useRef(null)
    const textareaRef = React.useRef(null)
    const previousFocusRef = React.useRef(null)
    const restoreFocusRef = React.useRef(false)
    const selectionPinRef = React.useRef(null)
    const titleId = React.useId()
    const shortcutHintId = React.useId()

    const selection = snapshot.selection
    const actions = selection === null ? undefined : ai.actionsFor(selection.sessionId)

    // A pinned selection keeps the original highlight visible while the dialog's
    // textarea has focus, so the user can still see what they are editing.
    const releaseSelectionPin = React.useCallback(() => {
      const held = selectionPinRef.current
      selectionPinRef.current = null
      if (held && typeof held.selection.release === 'function') held.selection.release(held.pin)
    }, [])

    React.useEffect(() => () => { releaseSelectionPin() }, [releaseSelectionPin])

    React.useEffect(() => {
      if (!dialog) return undefined
      previousFocusRef.current = typeof document === 'undefined' ? null : document.activeElement
      const frame = typeof requestAnimationFrame === 'function'
        ? requestAnimationFrame(() => { textareaRef.current?.focus() })
        : null
      return () => {
        if (frame !== null && typeof cancelAnimationFrame === 'function') cancelAnimationFrame(frame)
      }
    }, [dialog])

    React.useEffect(() => {
      if (dialog || !restoreFocusRef.current) return undefined
      restoreFocusRef.current = false
      const previous = previousFocusRef.current
      previousFocusRef.current = null
      if (previous && previous.isConnected && typeof previous.focus === 'function') previous.focus()
      return undefined
    }, [dialog])

    const openDialog = () => {
      if (!selection || !actions) return
      releaseSelectionPin()
      const pin = typeof selection.retain === 'function' ? selection.retain() : null
      selectionPinRef.current = pin === null || pin === undefined ? null : { selection, pin }
      setInstruction('')
      setDialogError('')
      restoreFocusRef.current = false
      setDialog(selection)
    }

    const closeDialog = (restoreFocus) => {
      releaseSelectionPin()
      restoreFocusRef.current = restoreFocus
      setDialogError('')
      setDialog(null)
    }

    const confirm = () => {
      if (!dialog) return
      const composerActions = ai.actionsFor(dialog.sessionId)
      if (!composerActions) {
        setDialogError(t('ai.composerUnavailable'))
        return
      }
      const note = instruction.trim()
      if (note === '') return
      let prepared = null
      try {
        prepared = typeof dialog.prepare === 'function' ? dialog.prepare() : null
      } catch (error) {
        console.error('[dsh-simple-office] preparing the selection reference failed', error)
      }
      if (!prepared || !prepared.payload) {
        setDialogError(t('ai.insertFailed'))
        return
      }
      const composed = composeSelectionQuote(prepared, {
        comment: note,
        label: t('ai.selectionLabel'),
        title: dialog.fileName || dialog.filePath || 'document.docx',
        truncatedLabel: t('ai.selectionTruncated'),
      })
      if (composed === null) {
        setDialogError(t('ai.insertFailed'))
        return
      }
      const inserted = appendQuoteToComposer(composerActions, {
        text: composed.text,
        summary: composed.summary,
      })
      if (!inserted) {
        setDialogError(t('ai.insertFailed'))
        return
      }
      releaseSelectionPin()
      ai.clearSelection(dialog.owner)
      restoreFocusRef.current = false
      setDialog(null)
      setInstruction('')
      setDialogError('')
    }

    const handleAddToComposer = () => { confirm() }
    const handleInstructionKeyDown = (event) => {
      if (!isConfirmEnter(event)) return
      event.preventDefault()
      handleAddToComposer()
    }

    const handleLayerKeyDown = (event) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        event.stopPropagation()
        closeDialog(true)
        return
      }
      if (event.key !== 'Tab') return
      const root = layerRef.current
      if (!root) return
      const nodes = Array.from(
        root.querySelectorAll('button:not([disabled]), textarea:not([disabled])'),
      ).filter(node => node instanceof HTMLElement)
      if (nodes.length === 0) {
        event.preventDefault()
        return
      }
      const first = nodes[0]
      const last = nodes[nodes.length - 1]
      const active = typeof document === 'undefined' ? null : document.activeElement
      const index = active === null ? -1 : nodes.indexOf(active)
      if (event.shiftKey) {
        if (index <= 0) {
          event.preventDefault()
          last.focus()
        }
      } else if (index === -1 || index === nodes.length - 1) {
        event.preventDefault()
        first.focus()
      }
    }

    let aiButton = null
    if (selection && actions && selection.rect) {
      const viewportWidth = typeof window === 'undefined' ? 1024 : window.innerWidth
      const viewportHeight = typeof window === 'undefined' ? 768 : window.innerHeight
      const rect = selection.rect
      const anchorRight = typeof rect.right === 'number' ? rect.right : rect.x + (rect.width || 0)
      const anchorBottom = typeof rect.bottom === 'number' ? rect.bottom : rect.y + (rect.height || 0)
      const left = Math.min(Math.max(8, anchorRight + 4), Math.max(8, viewportWidth - 76))
      let top = anchorBottom + 6
      if (top + 30 > viewportHeight - 8) top = Math.max(8, rect.y - 36)
      aiButton = (
        <button
          type="button"
          className="dsh-simple-office-ai-button"
          style={{ left: `${left}px`, top: `${top}px` }}
          aria-label={t('ai.buttonAria')}
          aria-haspopup="dialog"
          onPointerDown={(event) => { if (event.pointerType === 'mouse') event.preventDefault() }}
          onMouseDown={(event) => { event.preventDefault() }}
          onClick={openDialog}
        >
          <AiSparkleGlyph className="dsh-simple-office-ai-icon" />
          {t('ai.buttonLabel')}
        </button>
      )
    }

    let dialogNode = null
    if (dialog) {
      dialogNode = (
        <div
          ref={layerRef}
          className="dsh-simple-office-ai-layer"
          role="presentation"
          onKeyDownCapture={handleLayerKeyDown}
        >
          <div
            className="dsh-simple-office-ai-mask"
            aria-hidden="true"
            onMouseDown={(event) => {
              if (event.target === event.currentTarget) closeDialog(true)
            }}
          />
          <div
            className="dsh-simple-office-ai-dialog"
            role="dialog"
            aria-modal="true"
            aria-labelledby={titleId}
            tabIndex={-1}
          >
            <div className="dsh-simple-office-ai-header">
              <div className="dsh-simple-office-ai-heading">
                <span className="dsh-simple-office-ai-badge" aria-hidden="true">
                  <AiSparkleGlyph className="dsh-simple-office-ai-badge-icon" />
                </span>
                <h2 id={titleId} className="dsh-simple-office-ai-title">{t('ai.dialogTitle')}</h2>
              </div>
              <button
                type="button"
                className="dsh-simple-office-ai-close"
                aria-label={t('ai.dialogClose')}
                onClick={() => closeDialog(true)}
              >
                <FluentGlyph className="dsh-simple-office-ai-close-icon">
                  <path d={FLUENT_CLOSE_ICON} />
                </FluentGlyph>
              </button>
            </div>
            <textarea
              ref={textareaRef}
              className="dsh-simple-office-ai-textarea"
              rows={4}
              aria-label={t('ai.instructionPlaceholder')}
              aria-describedby={shortcutHintId}
              value={instruction}
              placeholder={t('ai.instructionPlaceholder')}
              enterKeyHint="done"
              onKeyDown={handleInstructionKeyDown}
              onChange={(event) => {
                setInstruction(event.target.value)
                if (dialogError !== '') setDialogError('')
              }}
            />
            {dialogError !== '' ? (
              <p className="dsh-simple-office-ai-error" role="alert">{dialogError}</p>
            ) : null}
            <div className="dsh-simple-office-ai-footer">
              <p id={shortcutHintId} className="dsh-simple-office-ai-shortcuts">
                {t('ai.keyboardHint')}
              </p>
              <div className="dsh-simple-office-ai-actions">
                <button
                  type="button"
                  className="dsh-simple-office-button outline"
                  onClick={() => closeDialog(true)}
                >
                  {t('ai.cancel')}
                </button>
                <button
                  type="button"
                  className="dsh-simple-office-button primary"
                  onClick={handleAddToComposer}
                  disabled={instruction.trim() === ''}
                >
                  <FluentGlyph className="dsh-simple-office-ai-button-icon">
                    <path d={FLUENT_CHECK_ICON} />
                  </FluentGlyph>
                  {t('ai.confirm')}
                </button>
              </div>
            </div>
          </div>
        </div>
      )
    }

    if (aiButton === null && dialogNode === null) return null
    const dialogWithStyle = dialogNode === null ? null : (
      <>
        {/* Keep the plugin's classes styled if the document body unmounted with this dialog open. */}
        <style data-dsh-simple-office="overlay">{shellCss}</style>
        {dialogNode}
      </>
    )
    return (
      <>
        {aiButton}
        {dialogWithStyle === null ? null : (Portal === null ? dialogWithStyle : <Portal>{dialogWithStyle}</Portal>)}
      </>
    )
  }

  ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document', () => ctx.slots.register({
    name: 'sidebar.right.tab.document',
    key: IMPL_ID,
    locale: NS,
  }, DocxDocumentBody)), 'dsh-simple-office: docx preview body')

  ctx.effect(() => ctx.slots.inject('shell.overlay', () => ctx.slots.register({
    name: 'shell.overlay',
    id: 'dsh-simple-office.ai',
    order: 100,
    locale: NS,
  }, AiOverlay)), 'dsh-simple-office: AI selection overlay')

  ctx.effect(() => ctx.slots.inject('conversation.user.text.node', () => ctx.slots.register({
    name: 'conversation.user.text.node',
    key: SELECTION_QUOTE_ID,
    priority: 100,
    locale: NS,
  }, SentSelectionQuote)), 'dsh-simple-office: sent selection quote')
}
