/**
 * Build the DSH Client bundles.
 *
 * `client.js` is the plugin entry; `client.docx.js` is a package-local lazy
 * chunk holding DOCX Editor; `client.harfbuzz.js` is the package-local async
 * chunk holding the HarfBuzz shaper. All are emitted in the
 * `__ModuleLoader__.load` form DSH serves, with React supplied by the host
 * module table.
 */
import { build } from 'esbuild'
import { readFile, writeFile } from 'node:fs/promises'
import path from 'node:path'
import { ASYNC_IMPORT_HELPER, COMMON, ID, root } from './build-config.mjs'

async function bundle(entry, outfile) {
  const result = await build({ ...COMMON, entryPoints: [entry], outfile })
  const output = result.outputFiles.find(file => file.path.endsWith('.js'))
  if (!output) throw new Error(`build: ${entry} produced no JavaScript output`)
  return output.text
}

function wrap({ id, chunk, code, asyncImport = false }) {
  const chunkField = chunk === undefined ? '' : `,chunk:${JSON.stringify(chunk)}`
  const importHelper = asyncImport
    ? `const ${ASYNC_IMPORT_HELPER}=specifier=>require.async(specifier);`
    : ''
  return `window.__ModuleLoader__.load({id:${JSON.stringify(id)}${chunkField},factory:require=>{${importHelper}var module={exports:{}};var exports=module.exports;${code}\nreturn module.exports;}});\n`
}

/** Turn esbuild's single trailing ESM export list into an object returned by an async factory. */
function esmExportsToReturn(source) {
  const match = /export\{([^{}]*)\};?\s*$/u.exec(source)
  if (!match) {
    throw new Error(`build: HarfBuzz module did not end with a named export list: ${JSON.stringify(source.slice(-300))}`)
  }
  if (source.includes('import.meta') || /\bimport\(/u.test(source)) {
    throw new Error('build: HarfBuzz module still contains an unsupported import form')
  }
  const fields = match[1].split(',').map(part => {
    const names = part.trim().split(/\s+as\s+/u)
    const local = names[0].trim()
    const exported = (names[1] ?? names[0]).trim()
    return `${JSON.stringify(exported)}:${local}`
  })
  return `${source.slice(0, match.index)}\nreturn {${fields.join(',')}};`
}

/** Bundle the top-level-await HarfBuzz module as an async package-local chunk. */
async function buildHarfBuzzChunk() {
  const dist = path.join(root, 'node_modules/@docx-editor.dev/core/dist')
  const wasmBytes = await readFile(path.join(dist, 'harfbuzz.wasm'))
  const wasmUrl = JSON.stringify(`data:application/wasm;base64,${wasmBytes.toString('base64')}`)
  const browserEntry = {
    name: 'harfbuzz-browser-entry',
    setup(build) {
      build.onLoad({ filter: /dist-TAILTLUC\.js$/ }, async (args) => {
        let source = await readFile(args.path, 'utf8')
        source = source
          .split('new URL("harfbuzz.wasm",import.meta.url).href')
          .join(wasmUrl)
          .split('import.meta.url')
          .join('(globalThis.location?.href ?? "https://localhost/")')
        return { contents: source, loader: 'js' }
      })
    },
  }
  const result = await build({
    ...COMMON,
    format: 'esm',
    entryPoints: [path.join(dist, 'dist-TAILTLUC.js')],
    outfile: 'client.harfbuzz.js',
    plugins: [browserEntry],
  })
  const output = result.outputFiles.find(file => file.path.endsWith('.js'))
  if (!output) throw new Error('build: HarfBuzz chunk produced no JavaScript output')
  return esmExportsToReturn(output.text)
}

const main = await bundle('src/client/index.jsx', 'client.js')
const docx = await bundle('src/client/docx-editor.jsx', 'client.docx.js')
const harfbuzz = await buildHarfBuzzChunk()

const outputs = [
  ['client.js', wrap({ id: ID, code: main })],
  ['client.docx.js', wrap({ id: ID, chunk: 'client.docx.js', code: docx, asyncImport: true })],
  [
    'client.harfbuzz.js',
    `window.__ModuleLoader__.load({id:${JSON.stringify(ID)},chunk:"client.harfbuzz.js",factory:async require=>{${harfbuzz}\n}});\n`,
  ],
]

for (const [name, contents] of outputs) {
  await writeFile(path.join(root, name), contents)
  console.log(`${name}: ${(Buffer.byteLength(contents) / 1024 / 1024).toFixed(2)} MiB`)
}

// Report chunk references so an accidental additional lazy dependency is visible in the build log.
const chunkRefs = [...new Set([
  ...`${main}\n${docx}`.matchAll(/client\.[A-Za-z0-9._-]+\.js/gu),
].map(match => match[0]))]
console.log('client chunk references:', chunkRefs.join(', ') || 'none')
