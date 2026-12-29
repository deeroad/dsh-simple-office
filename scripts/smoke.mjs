/**
 * Execute the built client.js in a Node VM with a fake DSH module loader and a
 * minimal Client context. This exercises plugin registration without needing a
 * browser: the DOCX chunk itself is not loaded here.
 */
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import vm from 'node:vm'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const hostRequire = createRequire(import.meta.url)
const React = hostRequire('react')
const { renderToStaticMarkup } = hostRequire('react-dom/server')
const code = await readFile(path.join(root, 'client.js'), 'utf8')

let loaded
const sandbox = {
  window: { __ModuleLoader__: { load(registration) { loaded = registration } } },
  console,
  setTimeout,
  clearTimeout,
  queueMicrotask,
  URL,
  URLSearchParams,
  TextEncoder,
  TextDecoder,
  AbortController,
  AbortSignal,
}
vm.runInNewContext(code, sandbox, { filename: 'client.js' })

assert.ok(loaded, 'client.js did not call window.__ModuleLoader__.load')
assert.equal(loaded.id, 'dsh-simple-office')
assert.equal(loaded.chunk, undefined)

const modules = new Map([
  ['react', hostRequire('react')],
  ['react/jsx-runtime', hostRequire('react/jsx-runtime')],
  ['react-dom', hostRequire('react-dom')],
])
const require = (specifier) => {
  if (!modules.has(specifier)) throw new Error(`unexpected host module request: ${specifier}`)
  return modules.get(specifier)
}
require.async = async (specifier) => {
  throw new Error(`unexpected async chunk request during registration: ${specifier}`)
}

const plugin = loaded.factory(require)
assert.equal(typeof plugin.apply, 'function')
assert.ok(Array.isArray(plugin.inject))
for (const service of ['slots', 'locale', 'documentPreviews', 'remote', 'remote:workspaceFiles', 'theme', 'uiConversation']) {
  assert.ok(plugin.inject.includes(service), `plugin does not inject ${service}`)
}
assert.ok(!plugin.inject.includes('remote.workspaceFiles'), 'plugin still injects the removed dotted association key')

const effects = []
const dictionaries = []
const definitions = []
const slots = []
const userTextRules = []
let boundNamespace
const dictionariesByNamespace = new Map()

const ctx = {
  effect(setup, label) {
    const dispose = setup()
    effects.push({ label, dispose })
    return dispose
  },
  on() {
    return () => {}
  },
  theme: {
    getTheme() {
      return { active: { colorScheme: 'dark' } }
    },
  },
  locale: {
    register(namespace, dicts) {
      dictionaries.push({ namespace, dicts })
      dictionariesByNamespace.set(namespace, dicts)
      return () => {}
    },
    bind(namespace) {
      boundNamespace = namespace
      return (key) => dictionariesByNamespace.get(namespace)?.en?.[key] ?? key
    },
    getLocale() {
      return { active: 'en', locales: [], revision: 0 }
    },
  },
  documentPreviews: {
    register(definition) {
      definitions.push(definition)
      return () => {}
    },
  },
  slots: {
    inject(owner, callback) {
      assert.ok(
        [
          'sidebar.right.tab.document',
          'conversation.composer.dock',
          'conversation.user.text.node',
          'shell.overlay',
        ].includes(owner),
        `unexpected slot owner ${owner}`,
      )
      return callback()
    },
    register(options, component) {
      slots.push({ owner: options.name, options, component })
      return () => {}
    },
  },
  uiConversation: {
    userText: {
      register(rule) {
        userTextRules.push(rule)
        return () => {}
      },
    },
  },
  remote: { workspaceFiles: {} },
}

assert.doesNotThrow(() => plugin.apply(ctx))
assert.equal(effects.length, 7, 'expected dictionaries, quote rule, preview definition, and four slot effects')
assert.equal(userTextRules.length, 1, 'sent selection quote rule was not registered')
assert.equal(userTextRules[0].id, 'simpleOfficeSelection')
assert.equal(dictionaries.length, 1)
assert.equal(dictionaries[0].namespace, 'simpleOffice')
for (const locale of ['en', 'zh']) {
  assert.ok(dictionaries[0].dicts[locale], `missing ${locale} dictionary`)
}
assert.equal(dictionaries[0].dicts.zh['ai.buttonLabel'], 'AI编辑')
assert.equal(dictionaries[0].dicts.zh['ai.dialogTitle'], 'AI编辑')
assert.equal(dictionaries[0].dicts.zh['ai.selectionLabel'], '文档选区')
assert.equal(dictionaries[0].dicts.zh['ai.selectionTruncated'], '（选区已截断）')
assert.equal(dictionaries[0].dicts.zh['ai.keyboardHint'], 'Enter 确定 · Shift+Enter 换行')
assert.equal(dictionaries[0].dicts.zh['ai.confirm'], '确定')
assert.equal(dictionaries[0].dicts.en['ai.selectionLabel'], 'Document selection')
assert.equal(dictionaries[0].dicts.en['ai.confirm'], 'Confirm')
assert.equal(dictionaries[0].dicts.en['ai.keyboardHint'], 'Enter to confirm · Shift+Enter for a new line')
assert.equal(dictionaries[0].dicts.zh['ai.instructionPlaceholder'], '说说你想怎么修改')
assert.equal(dictionaries[0].dicts.zh['ai.sendNow'], undefined)
assert.equal(dictionaries[0].dicts.zh['ai.applyFileLabel'], undefined)
assert.equal(dictionaries[0].dicts.zh['ai.quoteLabel'], undefined)
assert.equal(dictionaries[0].dicts.zh['ai.instructionPrefix'], undefined)
assert.equal(dictionaries[0].dicts.zh['ai.instructionLabel'], undefined)
assert.equal(dictionaries[0].dicts.zh['ai.confirmHint'], undefined)
assert.equal(dictionaries[0].dicts.zh['ai.insertFailed'], '没能把选区加入输入框，请重试。')
assert.equal(boundNamespace, 'simpleOffice')

assert.equal(definitions.length, 1)
const definition = definitions[0]
assert.equal(definition.id, 'dsh-simple-office/docx')
assert.deepEqual([...definition.extensions], ['docx'])
assert.deepEqual([...definition.binaryExtensions], ['docx'])
assert.equal(definition.priority, 'extension')
assert.equal(definition.loading, 'renderer')
assert.equal(definition.wrap, false)
assert.equal(definition.title(), 'Simple Office')

assert.equal(slots.length, 4)
const bodySlot = slots.find(slot => slot.owner === 'sidebar.right.tab.document')
const composerSlot = slots.find(slot => slot.owner === 'conversation.composer.dock')
const overlaySlot = slots.find(slot => slot.owner === 'shell.overlay')
const sentQuoteSlot = slots.find(slot => slot.owner === 'conversation.user.text.node')
assert.ok(bodySlot && composerSlot && overlaySlot && sentQuoteSlot,
  'missing one of the document/composer/overlay/sent-quote registrations')
assert.equal(bodySlot.options.key, definition.id)
assert.equal(bodySlot.options.locale, 'simpleOffice')
assert.equal(typeof bodySlot.component, 'function')
assert.equal(typeof composerSlot.component, 'function')
assert.equal(typeof overlaySlot.component, 'function')
assert.equal(overlaySlot.options.locale, 'simpleOffice')
assert.equal(sentQuoteSlot.options.key, 'simpleOfficeSelection')
assert.equal(sentQuoteSlot.options.locale, 'simpleOffice')
assert.equal(typeof sentQuoteSlot.component, 'function')

assert.deepEqual(
  { ...plugin.parseSessionFileAddress('dsh-resource://file/session/s1/notes/%E6%8A%A5%E5%91%8A.docx?x=1') },
  { sessionId: 's1', path: 'notes/报告.docx' },
)
assert.deepEqual(
  { ...plugin.parseSessionFileAddress('dsh-resource://file/session/s1//sdcard/Dev/report.docx?host=ssh-1#page=2') },
  { sessionId: 's1', path: '/sdcard/Dev/report.docx', hostId: 'ssh-1' },
)
assert.equal(plugin.parseSessionFileAddress('dsh-resource://file/absolute/tmp/a.docx'), null)
assert.equal(plugin.parseSessionFileAddress('dsh-resource://file/session/s1'), null)
assert.deepEqual(
  { ...plugin.workspaceLocationOf({ path: '/sdcard/Dev/report.docx' }) },
  { path: '/sdcard/Dev/report.docx' },
)
assert.deepEqual(
  { ...plugin.workspaceLocationOf({ path: '/remote/report.docx', hostId: 'ssh-1' }) },
  { hostId: 'ssh-1', path: '/remote/report.docx' },
)
assert.equal(
  plugin.viewStateKeyFor({ sessionId: 's1', path: '/sdcard/Dev/report.docx' }),
  JSON.stringify([null, '/sdcard/Dev/report.docx']),
)
assert.equal(
  plugin.viewStateKeyFor({ sessionId: 's1', path: '/remote/report.docx', hostId: 'ssh-1' }),
  JSON.stringify(['ssh-1', '/remote/report.docx']),
)
assert.equal(
  plugin.viewStateKeyFor({ sessionId: 's1', path: 'notes/report.docx' }),
  JSON.stringify([null, 's1', 'notes/report.docx']),
)
assert.equal(plugin.viewStateKeyFor(null), '')

{
  const longNote = `修改的内容用绿色文字，并且补充：${'这是一段很长的备注，'.repeat(20)}结尾。`
  const composed = plugin.composeSelectionQuote({
    payload: {
      format: 'simple-office/selection@1',
      type: 'local',
      path: '/sdcard/Dev/simple-office-test.docx',
      file_id: 'file-1',
      source: 'doc',
      timestamp: 1,
      dirty: false,
      truncated: false,
      context_before: '',
      context_after: '',
      text: '这是需要定位的句子。',
    },
    excerpt: '这是需要定位的句子。',
    truncated: false,
  }, {
    comment: longNote,
    label: '文档选区',
    title: 'simple-office-test.docx',
    truncatedLabel: '（选区已截断）',
  })
  assert.ok(composed)
  const quoted = composed.text.split('\n').map(line => `> ${line}`).join('\n')
  const node = userTextRules[0].match(`${quoted}\n\n后续说明`, 0, { read: () => undefined })
  assert.ok(node, 'sent selection quote was not recognized')
  assert.equal(node.id, 'simpleOfficeSelection')
  assert.equal(node.start, 0)
  assert.equal(node.end, quoted.length)
  assert.equal(node.data.label, '文档选区')
  assert.equal(node.data.title, 'simple-office-test.docx')
  assert.equal(node.data.detail, '这是需要定位的句子。')
  assert.equal(node.data.body, longNote)
  assert.equal(node.data.truncated, false)
  assert.equal(userTextRules[0].match('> 普通引用', 0, { read: () => undefined }), undefined)
  assert.equal(plugin.parseSelectionQuoteText('> 普通引用'), null)
  const markup = renderToStaticMarkup(React.createElement(sentQuoteSlot.component, {
    node: { id: node.id, start: node.start, end: node.end, data: node.data },
    t: key => ({ 'ai.selectionLabel': 'Document selection', 'ai.selectionTruncated': '(selection truncated)' }[key] ?? key),
  }))
  assert.match(markup, /文档选区/u)
  assert.ok(markup.includes(longNote), 'sent quote did not render the complete note')
  assert.ok(markup.includes('dsh-simple-office-sent-quote'))
  assert.ok(!markup.includes('text-overflow:ellipsis'), 'sent quote still ellipsizes the note')
  assert.ok(!markup.includes('/sdcard/Dev/simple-office-test.docx'), 'sent quote leaked the full path inline')
}

// Composer insertion: atomic quote chip + editable instruction, never a submit.
// The fake mirrors DSH's real selection behavior: captureInsertion returns the
// retained composer range (possibly non-collapsed), and insertText replaces
// its span. This proves we never delete selected draft text.
const buildActions = (initialDraft, refuseQuote = false, selection = null) => {
  let draft = initialDraft
  let range = selection === null
    ? { start: draft.length, end: draft.length }
    : { start: selection.start, end: selection.end }
  const calls = []
  const spans = []
  return {
    calls,
    spans,
    draft: () => draft,
    actions: {
      captureInsertion() {
        return { ...range, draftRev: calls.length }
      },
      insertQuote(text, summary) {
        calls.push(['quote', text, summary])
        if (refuseQuote) return false
        const at = range.end
        draft = draft.slice(0, at) + text + draft.slice(at)
        range = { start: at + text.length, end: at + text.length }
        return true
      },
      insertText(text, span) {
        calls.push(['text', text])
        spans.push(span)
        draft = draft.slice(0, span.start) + text + draft.slice(span.end)
        range = { start: span.start + text.length, end: span.start + text.length }
        return true
      },
    },
  }
}
const quoteSummary = { label: 'Document selection', title: 'a.docx', detail: 'hello', body: '把这段改得更简洁。' }
const quoteText = '@doc\n{\n  "type": "local"\n}'
const insertionPayload = (overrides = {}) => ({
  text: quoteText,
  summary: quoteSummary,
  ...overrides,
})
{
  const fixture = buildActions('')
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, insertionPayload()), true)
  assert.deepEqual(fixture.calls[0], ['quote', quoteText, quoteSummary])
  assert.equal(fixture.calls.length, 1)
  assert.ok(fixture.calls.every(call => call[0] !== 'submit'))
}
{
  const fixture = buildActions('existing draft')
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, insertionPayload()), true)
  assert.deepEqual(fixture.calls.map(call => call[0]), ['text', 'quote'])
  assert.deepEqual(fixture.calls[0], ['text', '\n'])
  assert.equal(fixture.draft(), `existing draft\n${quoteText}`)
}
{
  // A retained non-collapsed selection must survive; only the insertion point
  // after the selection is extended.
  const fixture = buildActions('keep this', false, { start: 0, end: 4 })
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, insertionPayload()), true)
  assert.equal(fixture.draft(), `keep\n${quoteText} this`)
  assert.ok(fixture.spans.length > 0)
  assert.ok(fixture.spans.every(span => span.start === span.end), 'insertText reused a non-collapsed selection')
  assert.ok(fixture.calls.every(call => call[0] !== 'submit'))
}
{
  // The same guarantee holds on the plain-text fallback when insertQuote refuses.
  const fixture = buildActions('keep this', true, { start: 0, end: 4 })
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, insertionPayload()), true)
  assert.equal(fixture.draft(), `keep\n${quoteText.split('\n').map(line => `> ${line}`).join('\n')} this`)
  assert.ok(fixture.spans.every(span => span.start === span.end), 'fallback insertText reused a non-collapsed selection')
}
{
  const fixture = buildActions('')
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, insertionPayload({ text: '   ' })), false)
  assert.equal(fixture.calls.length, 0)
}
assert.equal(plugin.appendQuoteToComposer(null, insertionPayload()), false)
assert.equal(plugin.isConfirmEnter({ key: 'Enter' }), true)
assert.equal(plugin.isConfirmEnter({ key: 'Enter', shiftKey: true }), false)
assert.equal(plugin.isConfirmEnter({ key: 'Enter', ctrlKey: true }), false)
assert.equal(plugin.isConfirmEnter({ key: 'a' }), false)
assert.equal(plugin.isConfirmEnter({ key: 'Enter', nativeEvent: { isComposing: true } }), false)
assert.equal(plugin.isConfirmEnter({ key: 'Enter', keyCode: 229 }), false)

// Structured selection reference, built without a browser. The paragraph list
// mirrors the editor's getParagraphs() order (including a table paragraph).
const paragraphs = [
  { blockId: 'p0', text: '引言。' },
  { blockId: 'p1', text: '第一处：这是需要定位的句子。后文。' },
  { blockId: 'p2', text: '第二处：这是需要定位的句子。后文。' },
  { blockId: 'p3', text: '包含表情 😀 和 English words。' },
  { blockId: 'p4', text: '' },
  { blockId: 'p5', text: '表格定位目标：这一格包含需要定位的文字。前文。' },
]
const projection = paragraphs.map(paragraph => paragraph.text).join('\n')
const paragraphStarts = []
{
  let cursor = 0
  for (const paragraph of paragraphs) {
    paragraphStarts.push(cursor)
    cursor += paragraph.text.length + 1
  }
}
const makeRange = (anchorId, anchorOffset, headId, headOffset, scope = { kind: 'body' }) => ({
  anchor: { blockId: anchorId, offset: anchorOffset },
  head: { blockId: headId, offset: headOffset },
  scope,
})
const makeReference = (range, selectedText, overrides = {}) => plugin.buildSelectionReference({
  paragraphs,
  range,
  selectedText,
  path: '/tmp/test.docx',
  fileId: 'file-1',
  fileVersion: 'version-1',
  dirty: false,
  timestamp: 1798296037990,
  ...overrides,
})
const needle = '这是需要定位的句子。'
const firstOffset = paragraphs[1].text.indexOf(needle)
const firstGlobal = paragraphStarts[1] + firstOffset
const firstRange = makeRange('p1', firstOffset, 'p1', firstOffset + needle.length)
{
  const result = makeReference(firstRange, needle)
  assert.ok(result)
  assert.equal(result.text, needle)
  assert.equal(result.truncated, false)
  assert.equal(result.payload.format, 'simple-office/selection@1')
  assert.equal(result.payload.type, 'local')
  assert.equal(result.payload.path, '/tmp/test.docx')
  assert.equal(result.payload.source, 'doc')
  assert.equal(result.payload.file_version, 'version-1')
  assert.equal(result.payload.dirty, false)
  assert.equal(result.payload.truncated, false)
  assert.equal(result.payload.coordinate.unit, 'utf16')
  assert.match(result.payload.coordinate.projection, /table-cell paragraphs/u)
  assert.equal(result.payload.coordinate.range, '[begin,end)')
  assert.deepEqual(
    JSON.parse(JSON.stringify(result.payload.ranges)),
    [{ begin: firstGlobal, end: firstGlobal + needle.length, length: needle.length }],
  )
  assert.equal(result.payload.rangeId, `file-1#doc!${firstGlobal}-${firstGlobal + needle.length}`)
  assert.deepEqual(
    JSON.parse(JSON.stringify(result.payload.paragraphs)),
    [{
      block_id: 'p1',
      flattened_index: 1,
      start: firstOffset,
      end: firstOffset + needle.length,
    }],
  )
  assert.equal(result.payload.context_before, '第一处：')
  assert.equal(result.payload.context_after, '后文。')
  assert.equal(result.payload.text, needle)
  assert.equal(result.payload.full_length, undefined)
  assert.equal(result.excerpt, needle)
}
{
  const secondOffset = paragraphs[2].text.indexOf(needle)
  const result = makeReference(
    makeRange('p2', secondOffset, 'p2', secondOffset + needle.length),
    needle,
  )
  assert.equal(result.payload.ranges[0].begin, paragraphStarts[2] + secondOffset)
  assert.equal(result.payload.paragraphs[0].block_id, 'p2')
  assert.equal(result.payload.context_before, '第二处：')
  assert.equal(result.payload.context_after, '后文。')
}
{
  const result = makeReference(
    makeRange('p1', firstOffset + needle.length, 'p1', firstOffset),
    needle,
  )
  assert.equal(result.payload.ranges[0].begin, firstGlobal)
  assert.equal(result.payload.ranges[0].end, firstGlobal + needle.length)
}
{
  const emoji = '表情 😀 和 English words'
  const offset = paragraphs[3].text.indexOf(emoji)
  const result = makeReference(
    makeRange('p3', offset, 'p3', offset + emoji.length),
    emoji,
  )
  assert.equal(emoji.length, 21, 'test expectation should stay in UTF-16 units')
  assert.equal(result.payload.ranges[0].length, 21)
  assert.equal(result.payload.text, emoji)
}
{
  const multiNeedle = projection.slice(
    paragraphStarts[1] + firstOffset,
    paragraphStarts[3] + paragraphs[3].text.indexOf('English words') + 'English words'.length,
  )
  const result = makeReference(
    makeRange(
      'p1', firstOffset,
      'p3', paragraphs[3].text.indexOf('English words') + 'English words'.length,
    ),
    multiNeedle,
  )
  assert.equal(result.payload.text, multiNeedle)
  assert.equal(result.payload.ranges[0].length, multiNeedle.length)
  assert.deepEqual(
    JSON.parse(JSON.stringify(result.payload.paragraphs)).map(part => part.block_id),
    ['p1', 'p2', 'p3'],
  )
  assert.equal(result.payload.context_before, '第一处：')
  assert.equal(result.payload.context_after, '。')
}
{
  const result = makeReference(firstRange, needle, { limit: 5 })
  assert.equal(result.truncated, true)
  assert.equal(result.text.length, 5)
  assert.ok(needle.startsWith(result.text))
  assert.equal(result.payload.truncated, true)
  assert.equal(result.payload.full_length, needle.length)
  assert.equal(result.payload.ranges[0].length, result.text.length)
  assert.equal(result.payload.ranges[0].end, result.payload.ranges[0].begin + result.text.length)
  assert.equal(result.payload.paragraphs[0].end, firstOffset + result.text.length)
}
{
  const headerRange = makeRange('p1', firstOffset, 'p1', firstOffset + needle.length, {
    kind: 'headerFooter',
    rId: 'rId1',
  })
  const result = makeReference(headerRange, needle)
  assert.equal(result.payload.ranges, undefined)
  assert.equal(result.payload.rangeId, undefined)
  assert.equal(result.payload.coordinate, undefined)
  assert.equal(result.payload.paragraphs, undefined)
  assert.equal(result.payload.text, needle)
  assert.equal(result.payload.context_before, '第一处：')
  assert.equal(result.payload.context_after, '后文。')
}
{
  const result = makeReference(firstRange, '不同的文本')
  assert.equal(result.payload.ranges, undefined)
  assert.equal(result.payload.text, '不同的文本')
  assert.equal(result.payload.context_before, '第一处：')
}
{
  const result = makeReference(firstRange, needle)
  assert.ok(result)
  const quote = plugin.formatSelectionQuote(result.payload, '文档选区')
  assert.ok(quote.startsWith('@/tmp/test.docx\n\n[文档选区]\n{'))
  const parsed = JSON.parse(quote.slice(quote.indexOf('{')))
  assert.equal(parsed.ranges[0].begin, firstGlobal)
  assert.equal(parsed.text, needle)
  assert.ok(plugin.formatSelectionQuote(result.payload, '').includes('[Document selection]'))
  assert.equal(plugin.formatSelectionQuote(null, '文档选区'), '')
}
{
  const result = makeReference(firstRange, needle)
  assert.ok(result)
  const composed = plugin.composeSelectionQuote(result, {
    comment: '  把这段改得更简洁。  ',
    label: '文档选区',
    title: 'test.docx',
    truncatedLabel: '（选区已截断）',
  })
  assert.ok(composed)
  assert.equal(composed.payload.comment, '把这段改得更简洁。')
  assert.deepEqual(
    JSON.parse(JSON.stringify(composed.summary)),
    { label: '文档选区', title: 'test.docx', detail: result.excerpt, body: '把这段改得更简洁。' },
  )
  assert.equal(composed.text, plugin.formatSelectionQuote(composed.payload, '文档选区'))
  const parsed = JSON.parse(composed.text.slice(composed.text.indexOf('{')))
  assert.equal(parsed.comment, '把这段改得更简洁。')
  assert.ok(composed.text.trimEnd().endsWith('}'), 'the comment should live inside the quoted JSON, not after it')
  assert.equal(plugin.composeSelectionQuote(result, { comment: '   ', label: '文档选区', title: 'test.docx' }), null)
  const multiline = plugin.composeSelectionQuote(result, {
    comment: '第一行\n第二行',
    label: '文档选区',
    title: 'test.docx',
    truncatedLabel: '（选区已截断）',
  })
  assert.equal(multiline.summary.body, '第一行\n第二行')
  assert.equal(multiline.payload.comment, '第一行\n第二行')
}
{
  const truncated = makeReference(firstRange, needle, { limit: 5 })
  assert.ok(truncated)
  const composed = plugin.composeSelectionQuote(truncated, {
    comment: '收紧',
    label: '文档选区',
    title: 'test.docx',
    truncatedLabel: '（选区已截断）',
  })
  assert.ok(composed)
  assert.equal(composed.summary.detail, `${truncated.excerpt} （选区已截断）`)
  assert.equal(composed.payload.truncated, true)
}
assert.equal(plugin.buildSelectionReference({ selectedText: '   ' }), null)
assert.equal(plugin.truncateSelectionText('a😀b', 2), 'a')
assert.equal(plugin.truncateSelectionText('a😀b', 3), 'a😀')
assert.equal(plugin.formatFileMentionForPath('/sdcard/Dev/dsh-simple-office/simple-office-test.docx'), '@/sdcard/Dev/dsh-simple-office/simple-office-test.docx')
assert.equal(plugin.formatFileMentionForPath('/sdcard/Dev/with space.docx'), '@"/sdcard/Dev/with space.docx"')
assert.equal(plugin.formatFileMentionForPath('/bad/"quote".docx'), null)
assert.equal(plugin.formatFileMentionForPath(''), null)

// Also evaluate the lazy chunk in a browser-like global sandbox. This verifies
// its registration format, host externals, and module evaluation without
// rendering React or pretending to be a browser.
const chunkCode = await readFile(path.join(root, 'client.docx.js'), 'utf8')
let chunkLoaded
const viewStateStorage = new Map()
const fakeLocalStorage = {
  getItem: key => (viewStateStorage.has(key) ? viewStateStorage.get(key) : null),
  setItem: (key, value) => { viewStateStorage.set(key, String(value)) },
  removeItem: key => { viewStateStorage.delete(key) },
  clear: () => { viewStateStorage.clear() },
}
const chunkSandbox = {
  window: { __ModuleLoader__: { load(registration) { chunkLoaded = registration } } },
  console,
  setTimeout,
  clearTimeout,
  setInterval,
  clearInterval,
  queueMicrotask,
  URL,
  URLSearchParams,
  TextEncoder,
  TextDecoder,
  AbortController,
  AbortSignal,
  performance,
  crypto,
  atob,
  btoa,
  localStorage: fakeLocalStorage,
}
vm.runInNewContext(chunkCode, chunkSandbox, { filename: 'client.docx.js' })
assert.ok(chunkLoaded, 'client.docx.js did not call window.__ModuleLoader__.load')
assert.equal(chunkLoaded.id, 'dsh-simple-office')
assert.equal(chunkLoaded.chunk, 'client.docx.js')
const chunkExports = chunkLoaded.factory(require)
assert.equal(typeof chunkExports.DocxEditorBody, 'function')
assert.equal(typeof chunkExports.readTrueTypeMetadata, 'function')
assert.equal(typeof chunkExports.mergeFontSources, 'function')
assert.equal(typeof chunkExports.mergeFontRegistrations, 'function')
assert.equal(typeof chunkExports.deriveFontRegistry, 'function')
assert.equal(typeof chunkExports.readStoredZoom, 'function')
assert.equal(typeof chunkExports.writeStoredZoom, 'function')
assert.equal(typeof chunkExports.readStoredScroll, 'function')
assert.equal(typeof chunkExports.writeStoredScroll, 'function')
assert.equal(typeof chunkExports.readStoredQuickExpanded, 'function')
assert.equal(typeof chunkExports.writeStoredQuickExpanded, 'function')
assert.equal(typeof chunkExports.applyFontFamilyToSelection, 'function')
assert.equal(typeof chunkExports.computeQuickLayout, 'function')
assert.equal(typeof chunkExports.makeStoredFontRecord, 'function')
assert.equal(typeof chunkExports.storedFontBytes, 'function')
assert.equal(typeof chunkExports.storedFontId, 'function')

chunkExports.writeStoredZoom('doc-a', 1.5)
assert.equal(chunkExports.readStoredZoom('doc-a'), 1.5)
chunkExports.writeStoredZoom('doc-a', 99)
assert.equal(chunkExports.readStoredZoom('doc-a'), 1.5, 'out-of-range zoom overwrote the stored scale')
chunkExports.writeStoredZoom('doc-a', 1.75)
assert.equal(chunkExports.readStoredZoom('doc-a'), 1.75)
chunkExports.writeStoredScroll('doc-a', { top: 1234.5, left: 12 })
assert.deepEqual(JSON.parse(JSON.stringify(chunkExports.readStoredScroll('doc-a'))), { top: 1234.5, left: 12 })
chunkExports.writeStoredScroll('doc-a', { top: -1, left: 0 })
assert.deepEqual(JSON.parse(JSON.stringify(chunkExports.readStoredScroll('doc-a'))), { top: 1234.5, left: 12 })
assert.equal(chunkExports.readStoredZoom('missing'), null)
assert.equal(chunkExports.readStoredScroll('missing'), null)
assert.equal(chunkExports.readStoredZoom(''), null)
assert.equal(chunkExports.readStoredQuickExpanded(), false)
chunkExports.writeStoredQuickExpanded(true)
assert.equal(chunkExports.readStoredQuickExpanded(), true)
assert.equal(viewStateStorage.get('dsh-simple-office:quick-expanded:v1'), 'true')
chunkExports.writeStoredQuickExpanded(false)
assert.equal(chunkExports.readStoredQuickExpanded(), false)

{
  const bytes = Uint8Array.from([1, 2, 3, 4])
  const aliases = ['FangSong', 'FangSong_GB2312']
  const record = chunkExports.makeStoredFontRecord({
    family: '仿宋_GB2312',
    weight: 400,
    style: 'normal',
    aliases,
    fileName: 'fangsong.ttf',
    bytes,
    order: 42,
  })
  assert.equal(record.id, chunkExports.storedFontId(' 仿宋_GB2312 ', 400, 'normal'))
  assert.equal(record.familyKey, '仿宋_gb2312')
  assert.equal(record.fileName, 'fangsong.ttf')
  assert.equal(record.order, 42)
  assert.deepEqual(JSON.parse(JSON.stringify(record.aliases)), ['FangSong', 'FangSong_GB2312'])
  assert.deepEqual(Array.from(chunkExports.storedFontBytes(record)), [1, 2, 3, 4])
  bytes[0] = 99
  aliases.push('extra')
  assert.equal(chunkExports.storedFontBytes(record)[0], 1, 'the stored font must copy its source bytes')
  assert.equal(record.aliases.length, 2, 'the stored font must copy its aliases')

  const source = new ArrayBuffer(4)
  const view = new Uint8Array(source, 1, 2)
  view.set([7, 8])
  const slice = chunkExports.makeStoredFontRecord({
    family: 'Arial',
    weight: 700,
    style: 'italic',
    bytes: view,
  })
  assert.deepEqual(Array.from(chunkExports.storedFontBytes(slice)), [7, 8], 'a typed-array view must keep only its own bytes')
  assert.equal(chunkExports.storedFontBytes(null), null)
  assert.equal(chunkExports.storedFontBytes({}), null)
}

function makeSfntTestFont({ family = 'Smoke Sans', weight = 400, italic = false, nameId = 16, names = [] }) {
  const nameRecords = [{ family, nameId }, ...names].map(entry => {
    const bytes = new Uint8Array(entry.family.length * 2)
    for (let index = 0; index < entry.family.length; index += 1) {
      const code = entry.family.charCodeAt(index)
      bytes[index * 2] = code >> 8
      bytes[index * 2 + 1] = code & 0xff
    }
    return {
      nameId: entry.nameId,
      languageId: typeof entry.languageId === 'number' ? entry.languageId : 0x0409,
      bytes,
    }
  })
  const stringOffset = 6 + nameRecords.length * 12
  const nameTable = new Uint8Array(stringOffset + nameRecords.reduce((total, entry) => total + entry.bytes.length, 0))
  const nameView = new DataView(nameTable.buffer)
  nameView.setUint16(0, 0, false)
  nameView.setUint16(2, nameRecords.length, false)
  nameView.setUint16(4, stringOffset, false)
  let stringCursor = stringOffset
  nameRecords.forEach((entry, index) => {
    const record = 6 + index * 12
    nameView.setUint16(record, 3, false)
    nameView.setUint16(record + 2, 1, false)
    nameView.setUint16(record + 4, entry.languageId, false)
    nameView.setUint16(record + 6, entry.nameId, false)
    nameView.setUint16(record + 8, entry.bytes.length, false)
    nameView.setUint16(record + 10, stringCursor - stringOffset, false)
    nameTable.set(entry.bytes, stringCursor)
    stringCursor += entry.bytes.length
  })
  const os2 = new Uint8Array(64)
  const os2View = new DataView(os2.buffer)
  os2View.setUint16(4, weight, false)
  os2View.setUint16(62, italic ? 1 : 0, false)
  const head = new Uint8Array(54)
  new DataView(head.buffer).setUint16(44, italic ? 2 : 0, false)
  const tableData = [
    ['OS/2', os2],
    ['head', head],
    ['name', nameTable],
  ]
  const directorySize = 12 + tableData.length * 16
  let cursor = directorySize
  const records = []
  for (const [tag, data] of tableData) {
    cursor = (cursor + 3) & ~3
    records.push({ tag, data, offset: cursor })
    cursor += data.length
  }
  const bytes = new Uint8Array(cursor)
  const view = new DataView(bytes.buffer)
  view.setUint32(0, 0x00010000, false)
  view.setUint16(4, records.length, false)
  records.forEach(({ tag, data, offset }, index) => {
    const record = 12 + index * 16
    for (let unit = 0; unit < 4; unit += 1) view.setUint8(record + unit, tag.charCodeAt(unit))
    view.setUint32(record + 8, offset, false)
    view.setUint32(record + 12, data.length, false)
    bytes.set(data, offset)
  })
  return bytes
}

assert.deepEqual(
  JSON.parse(JSON.stringify(chunkExports.readTrueTypeMetadata(makeSfntTestFont({ weight: 700, italic: true })))),
  { family: 'Smoke Sans', families: ['Smoke Sans'], weight: 700, style: 'italic' },
)
assert.deepEqual(
  JSON.parse(JSON.stringify(chunkExports.readTrueTypeMetadata(makeSfntTestFont({ family: 'Legacy Sans', nameId: 1 })))),
  { family: 'Legacy Sans', families: ['Legacy Sans'], weight: 400, style: 'normal' },
)
assert.deepEqual(
  JSON.parse(JSON.stringify(chunkExports.readTrueTypeMetadata(makeSfntTestFont({
    family: 'Legacy Sans',
    nameId: 1,
    names: [{ family: 'Typographic Sans', nameId: 16 }],
  })))),
  { family: 'Legacy Sans', families: ['Legacy Sans'], weight: 400, style: 'normal' },
)
assert.deepEqual(
  JSON.parse(JSON.stringify(chunkExports.readTrueTypeMetadata(makeSfntTestFont({
    family: 'FangSong_GB2312',
    nameId: 1,
    names: [{ family: '仿宋_GB2312', nameId: 1, languageId: 0x0804 }],
  })))),
  {
    family: '仿宋_GB2312',
    families: ['仿宋_GB2312', 'FangSong_GB2312'],
    weight: 400,
    style: 'normal',
  },
)
{
  const first = { id: 'a', request: { family: 'Smoke Sans', weight: 400, style: 'normal' } }
  const bold = { id: 'b', request: { family: 'Smoke Sans', weight: 700, style: 'normal' } }
  const replacement = { id: 'c', request: { family: 'Smoke Sans', weight: 400, style: 'normal' } }
  const merged = chunkExports.mergeFontSources([first, bold], [replacement])
  assert.deepEqual(JSON.parse(JSON.stringify(merged)).map(source => source.id), ['c', 'b'])
  const alias = { id: 'd', request: { family: '仿宋_GB2312', weight: 400, style: 'normal' } }
  const localized = chunkExports.mergeFontSources([first], [alias])
  assert.equal(localized.length, 2, 'localized family aliases were merged away')
  const registration = { source: first, aliases: ['Old Alias'] }
  const mergedRegistration = chunkExports.mergeFontRegistrations(
    [registration],
    [{ source: first, aliases: ['New Alias'] }],
  )
  assert.equal(mergedRegistration.length, 1, 'the same font face was registered twice')
  assert.deepEqual(JSON.parse(JSON.stringify(mergedRegistration[0].aliases)), ['New Alias'])
}
{
  const makeEntry = (family, weight, aliases) => ({
    source: { request: { family, weight, style: 'normal' } },
    aliases,
  })
  const registry = chunkExports.deriveFontRegistry([
    makeEntry('仿宋_GB2312', 400, ['FangSong_GB2312']),
    makeEntry('仿宋_GB2312', 700, ['FangSong_GB2312']),
  ])
  assert.deepEqual(JSON.parse(JSON.stringify(registry.registeredFamilies)), ['仿宋_GB2312'])
  assert.deepEqual(JSON.parse(JSON.stringify(registry.managerFonts)), [{ family: '仿宋_GB2312', faces: 2 }])
  assert.deepEqual(
    JSON.parse(JSON.stringify(registry.aliases)),
    [{ alias: 'FangSong_GB2312', family: '仿宋_GB2312' }],
    'the English alias should stay hidden behind the Chinese preferred name',
  )
  assert.deepEqual(JSON.parse(JSON.stringify(registry.substitutions)), [
    {
      from: { family: 'FangSong_GB2312', weight: 400, style: 'normal' },
      to: { family: '仿宋_GB2312', weight: 400, style: 'normal' },
      match: 'metric',
    },
    {
      from: { family: 'FangSong_GB2312', weight: 700, style: 'normal' },
      to: { family: '仿宋_GB2312', weight: 700, style: 'normal' },
      match: 'metric',
    },
  ])
}
{
  const registry = chunkExports.deriveFontRegistry([
    { source: { request: { family: '仿宋_GB2312', weight: 400, style: 'normal' } }, aliases: ['FangSong_GB2312'] },
    { source: { request: { family: 'FangSong_GB2312', weight: 400, style: 'normal' } }, aliases: ['仿宋_GB2312'] },
  ])
  assert.deepEqual(
    JSON.parse(JSON.stringify(registry.registeredFamilies)),
    ['仿宋_GB2312', 'FangSong_GB2312'],
  )
  assert.equal(registry.aliases.length, 0, 'an alias must not duplicate a separately registered preferred name')
  assert.equal(registry.substitutions.length, 0, 'an alias must not replace a separately registered preferred name')
}
{
  const calls = []
  const editor = {
    surface: {
      setRunProperty(localName, attributes) {
        calls.push([localName, attributes])
        return null
      },
    },
  }
  const font = { isEnabled: true, setValue() { throw new Error('fallback should not be used') } }
  assert.equal(chunkExports.applyFontFamilyToSelection(editor, font, '仿宋_GB2312'), true)
  assert.deepEqual(JSON.parse(JSON.stringify(calls)), [
    ['rFonts', { ascii: '仿宋_GB2312', hAnsi: '仿宋_GB2312', eastAsia: '仿宋_GB2312', cs: '仿宋_GB2312' }],
  ])
}
{
  let fallback = ''
  const editor = { surface: { setRunProperty() { return 'locked' } } }
  const font = { isEnabled: true, setValue(value) { fallback = value } }
  const warn = console.warn
  console.warn = () => {}
  try {
    assert.equal(chunkExports.applyFontFamilyToSelection(editor, font, 'Arial'), true)
    assert.equal(fallback, 'Arial')
  } finally {
    console.warn = warn
  }
}
{
  let called = false
  const editor = { surface: { setRunProperty() { called = true; return null } } }
  assert.equal(
    chunkExports.applyFontFamilyToSelection(editor, { isEnabled: false, setValue() { called = true } }, 'Arial'),
    false,
  )
  assert.equal(called, false)
}
{
  let fallback = ''
  assert.equal(
    chunkExports.applyFontFamilyToSelection({}, { isEnabled: true, setValue(value) { fallback = value } }, 'Arial'),
    true,
  )
  assert.equal(fallback, 'Arial')
}
{
  const input = {
    historyWidths: [26, 26, 26, 26],
    formatWidths: [26, 26, 26, 26],
    fixedWidths: [100, 50],
    toggleWidth: 26,
    separatorWidth: 1,
  }
  assert.deepEqual(
    JSON.parse(JSON.stringify(chunkExports.computeQuickLayout({ ...input, available: 400 }))),
    { visibleCount: 8, showToggle: false, width: 379 },
  )
  assert.deepEqual(
    JSON.parse(JSON.stringify(chunkExports.computeQuickLayout({ ...input, available: 330 }))),
    { visibleCount: 5, showToggle: true, width: 323 },
    'the visible icon prefix must reserve space for the overflow toggle',
  )
  assert.deepEqual(
    JSON.parse(JSON.stringify(chunkExports.computeQuickLayout({ ...input, available: 185 }))),
    { visibleCount: 0, showToggle: true, width: 180 },
    'a hidden history prefix must not leave a stray separator',
  )
}

// The shaper chunk uses top-level await and initializes HarfBuzz when its async
// factory runs. Node's vm gives it a browser-like window without inventing a
// full DOM; the WASM is fetched from the data URL embedded by the build.
const harfbuzzCode = await readFile(path.join(root, 'client.harfbuzz.js'), 'utf8')
let harfbuzzLoaded
const harfbuzzSandbox = {
  window: { __ModuleLoader__: { load(registration) { harfbuzzLoaded = registration } } },
  console,
  setTimeout,
  clearTimeout,
  setInterval,
  clearInterval,
  queueMicrotask,
  URL,
  URLSearchParams,
  TextEncoder,
  TextDecoder,
  AbortController,
  AbortSignal,
  performance,
  crypto,
  atob,
  btoa,
  fetch,
}
vm.runInNewContext(harfbuzzCode, harfbuzzSandbox, { filename: 'client.harfbuzz.js' })
assert.ok(harfbuzzLoaded, 'client.harfbuzz.js did not call window.__ModuleLoader__.load')
assert.equal(harfbuzzLoaded.chunk, 'client.harfbuzz.js')
const harfbuzzExports = await harfbuzzLoaded.factory(require)
assert.equal(typeof harfbuzzExports.versionString, 'function')
assert.match(harfbuzzExports.versionString(), /^\d+\.\d+\.\d+$/u)

console.log('smoke: client.js registers the DOCX preview; the lazy chunks evaluate, load HarfBuzz, and export font helpers')
