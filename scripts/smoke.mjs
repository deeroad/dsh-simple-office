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
      assert.equal(owner, 'sidebar.right.tab.document')
      return callback()
    },
    register(options, component) {
      slots.push({ options, component })
      return () => {}
    },
  },
  remote: { workspaceFiles: {} },
}

assert.doesNotThrow(() => plugin.apply(ctx))
assert.equal(effects.length, 3, 'expected dictionaries, preview definition, and slot effects')
assert.equal(dictionaries.length, 1)
assert.equal(dictionaries[0].namespace, 'simpleOffice')
for (const locale of ['en', 'zh']) {
  assert.ok(dictionaries[0].dicts[locale], `missing ${locale} dictionary`)
}
assert.equal(boundNamespace, 'simpleOffice')

assert.equal(definitions.length, 1)
const definition = definitions[0]
assert.equal(definition.id, 'dsh-simple-office/docx')
assert.deepEqual([...definition.extensions], ['docx'])
assert.deepEqual([...definition.binaryExtensions], ['docx'])
assert.equal(definition.priority, 'extension')
assert.equal(definition.loading, 'renderer')
assert.equal(definition.wrap, false)
assert.equal(definition.title(), 'DOCX preview')

assert.equal(slots.length, 1)
assert.equal(slots[0].options.name, 'sidebar.right.tab.document')
assert.equal(slots[0].options.key, definition.id)
assert.equal(slots[0].options.locale, 'simpleOffice')
assert.equal(typeof slots[0].component, 'function')

assert.deepEqual(
  { ...plugin.parseSessionFileAddress('dsh-resource://file/session/s1/notes/%E6%8A%A5%E5%91%8A.docx?x=1') },
  { sessionId: 's1', path: 'notes/报告.docx' },
)
assert.equal(plugin.parseSessionFileAddress('dsh-resource://file/absolute/tmp/a.docx'), null)
assert.equal(plugin.parseSessionFileAddress('dsh-resource://file/session/s1'), null)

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
