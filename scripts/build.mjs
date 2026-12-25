/**
 * Build the DSH Client bundles.
 *
 * `client.js` is the plugin entry; `client.docx.js` is a package-local lazy
 * chunk holding DOCX Editor. Both are emitted in the `__ModuleLoader__.load`
 * factory form DSH serves, with React supplied by the host module table.
 */
import { build } from 'esbuild'
import { writeFile } from 'node:fs/promises'
import path from 'node:path'
import { COMMON, ID, root } from './build-config.mjs'

async function bundle(entry, outfile) {
  const result = await build({ ...COMMON, entryPoints: [entry], outfile })
  const output = result.outputFiles.find(file => file.path.endsWith('.js'))
  if (!output) throw new Error(`build: ${entry} produced no JavaScript output`)
  return output.text
}

function wrap({ id, chunk, code }) {
  const chunkField = chunk === undefined ? '' : `,chunk:${JSON.stringify(chunk)}`
  return `window.__ModuleLoader__.load({id:${JSON.stringify(id)}${chunkField},factory:require=>{var module={exports:{}};var exports=module.exports;${code}\nreturn module.exports;}});\n`
}

const main = await bundle('src/client/index.jsx', 'client.js')
const docx = await bundle('src/client/docx-editor.jsx', 'client.docx.js')

const outputs = [
  ['client.js', wrap({ id: ID, code: main })],
  ['client.docx.js', wrap({ id: ID, chunk: 'client.docx.js', code: docx })],
]

for (const [name, contents] of outputs) {
  await writeFile(path.join(root, name), contents)
  console.log(`${name}: ${(Buffer.byteLength(contents) / 1024 / 1024).toFixed(2)} MiB`)
}

// Report chunk references so an accidental additional lazy dependency is visible in the build log.
const chunkRefs = [...new Set([...main.matchAll(/client\.[A-Za-z0-9._-]+\.js/gu)].map(match => match[0]))]
console.log('client.js chunk references:', chunkRefs.join(', ') || 'none')
