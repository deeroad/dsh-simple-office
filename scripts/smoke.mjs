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
for (const service of ['slots', 'locale', 'documentPreviews', 'remote.workspaceFiles', 'theme']) {
  assert.ok(plugin.inject.includes(service), `plugin does not inject ${service}`)
}

const effects = []
const dictionaries = []
const definitions = []
const slots = []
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
        ['sidebar.right.tab.document', 'conversation.composer.dock', 'shell.overlay'].includes(owner),
        `unexpected slot owner ${owner}`,
      )
      return callback()
    },
    register(options, component) {
      slots.push({ owner: options.name, options, component })
      return () => {}
    },
  },
  remote: { workspaceFiles: {} },
}

assert.doesNotThrow(() => plugin.apply(ctx))
assert.equal(effects.length, 5, 'expected dictionaries, preview definition, and three slot effects')
assert.equal(dictionaries.length, 1)
assert.equal(dictionaries[0].namespace, 'simpleOffice')
for (const locale of ['en', 'zh']) {
  assert.ok(dictionaries[0].dicts[locale], `missing ${locale} dictionary`)
}
assert.equal(dictionaries[0].dicts.zh['ai.buttonLabel'], 'AI编辑')
assert.equal(dictionaries[0].dicts.zh['ai.dialogTitle'], 'AI编辑')
assert.equal(dictionaries[0].dicts.zh['ai.sendNow'], '立即发送')
assert.equal(dictionaries[0].dicts.zh['ai.confirm'], '加入输入框')
assert.equal(dictionaries[0].dicts.en['ai.sendNow'], 'Send now')
assert.equal(dictionaries[0].dicts.zh['ai.applyFileLabel'], '是否引用')
assert.equal(dictionaries[0].dicts.zh['ai.instructionPlaceholder'], '说说你想怎么修改')
assert.equal(dictionaries[0].dicts.zh['ai.instructionLabel'], undefined)
assert.equal(dictionaries[0].dicts.zh['ai.confirmHint'], undefined)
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

assert.equal(slots.length, 3)
const bodySlot = slots.find(slot => slot.owner === 'sidebar.right.tab.document')
const composerSlot = slots.find(slot => slot.owner === 'conversation.composer.dock')
const overlaySlot = slots.find(slot => slot.owner === 'shell.overlay')
assert.ok(bodySlot && composerSlot && overlaySlot, 'missing one of the document/composer/overlay registrations')
assert.equal(bodySlot.options.key, definition.id)
assert.equal(bodySlot.options.locale, 'simpleOffice')
assert.equal(typeof bodySlot.component, 'function')
assert.equal(typeof composerSlot.component, 'function')
assert.equal(typeof overlaySlot.component, 'function')
assert.equal(overlaySlot.options.locale, 'simpleOffice')

assert.deepEqual(
  { ...plugin.parseSessionFileAddress('dsh-resource://file/session/s1/notes/%E6%8A%A5%E5%91%8A.docx?x=1') },
  { sessionId: 's1', path: 'notes/报告.docx' },
)
assert.equal(plugin.parseSessionFileAddress('dsh-resource://file/absolute/tmp/a.docx'), null)
assert.equal(plugin.parseSessionFileAddress('dsh-resource://file/session/s1'), null)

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
const quoteSummary = { label: 'Quote', title: 'a.docx', detail: 'Selected text · 5 characters', body: 'hello' }
const payload = (overrides = {}) => ({
  source: '来源文件：a.docx',
  text: '预览检查',
  summary: quoteSummary,
  instruction: '把这段改成一句对账的古诗',
  instructionPrefix: '修改意见：',
  ...overrides,
})
{
  const fixture = buildActions('')
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, payload()), true)
  assert.deepEqual(fixture.calls[0], ['text', '[来源文件：a.docx]\n'])
  assert.deepEqual(fixture.calls[1], ['quote', '预览检查', quoteSummary])
  assert.deepEqual(fixture.calls[2], ['text', '\n修改意见：把这段改成一句对账的古诗'])
  assert.equal(fixture.draft(), '[来源文件：a.docx]\n预览检查\n修改意见：把这段改成一句对账的古诗')
}
{
  // With the file reference turned off (source omitted), only the quote and
  // instruction are written.
  const fixture = buildActions('')
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, payload({ source: '' })), true)
  assert.deepEqual(fixture.calls.map(call => call[0]), ['quote', 'text'])
  assert.equal(fixture.draft(), '预览检查\n修改意见：把这段改成一句对账的古诗')
}
{
  const fixture = buildActions('existing draft')
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, payload({ instruction: 'tighten' })), true)
  assert.deepEqual(fixture.calls.map(call => call[0]), ['text', 'text', 'quote', 'text'])
  assert.deepEqual(fixture.calls[0], ['text', '\n'])
  assert.equal(fixture.draft(), 'existing draft\n[来源文件：a.docx]\n预览检查\n修改意见：tighten')
}
{
  // A retained non-collapsed selection must survive; only the insertion point
  // after the selection is extended.
  const fixture = buildActions('keep this', false, { start: 0, end: 4 })
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, payload({ instruction: 'tighten' })), true)
  assert.equal(fixture.draft(), 'keep\n[来源文件：a.docx]\n预览检查\n修改意见：tighten this')
  assert.ok(fixture.spans.length > 0)
  assert.ok(fixture.spans.every(span => span.start === span.end), 'insertText reused a non-collapsed selection')
  assert.ok(fixture.calls.every(call => call[0] !== 'submit'))
}
{
  // The same guarantee holds on the plain-text fallback when insertQuote refuses.
  const fixture = buildActions('keep this', true, { start: 0, end: 4 })
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, payload({ instruction: 'tighten' })), true)
  assert.equal(fixture.draft(), 'keep\n[来源文件：a.docx]\n> 预览检查\n修改意见：tighten this')
  assert.ok(fixture.spans.every(span => span.start === span.end), 'fallback insertText reused a non-collapsed selection')
}
{
  const fixture = buildActions('')
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, payload({ truncatedNotice: '（选区已截断到 8000 个字符）' })), true)
  assert.equal(fixture.draft(), '[来源文件：a.docx]\n预览检查\n修改意见：把这段改成一句对账的古诗\n（选区已截断到 8000 个字符）')
}
{
  const fixture = buildActions('')
  assert.equal(plugin.appendQuoteToComposer(fixture.actions, payload({ instruction: '   ' })), false)
  assert.equal(fixture.calls.length, 0)
}
assert.equal(plugin.appendQuoteToComposer(null, payload()), false)

// Also evaluate the lazy chunk in a browser-like global sandbox. This verifies
// its registration format, host externals, and module evaluation without
// rendering React or pretending to be a browser.
const chunkCode = await readFile(path.join(root, 'client.docx.js'), 'utf8')
let chunkLoaded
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
}
vm.runInNewContext(chunkCode, chunkSandbox, { filename: 'client.docx.js' })
assert.ok(chunkLoaded, 'client.docx.js did not call window.__ModuleLoader__.load')
assert.equal(chunkLoaded.id, 'dsh-simple-office')
assert.equal(chunkLoaded.chunk, 'client.docx.js')
const chunkExports = chunkLoaded.factory(require)
assert.equal(typeof chunkExports.DocxEditorBody, 'function')

console.log('smoke: client.js registers the DOCX preview; the lazy chunk evaluates and exports DocxEditorBody')
