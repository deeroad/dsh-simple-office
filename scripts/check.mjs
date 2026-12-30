/** Static checks for the plugin package and its generated Client bundles. */
import assert from 'node:assert/strict'
import { access, readFile } from 'node:fs/promises'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import vm from 'node:vm'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const file = name => path.join(root, name)
const exists = name => access(file(name)).then(() => true, () => false)
const read = name => readFile(file(name), 'utf8')

const pkg = JSON.parse(await read('package.json'))
assert.equal(pkg.name, 'dsh-simple-office')
assert.equal(pkg.type, 'module')
assert.equal(pkg.exports['.'], './index.js')
assert.equal(pkg.exports['./client'], './client.js')
assert.equal(pkg.exports['./icon'], './icon.png')
assert.equal(pkg.dsh.bundle.patch, './cordis.patch.yml')
assert.equal(pkg.dsh.client.platform, 'web')
assert.ok(pkg.dsh.client.inject.includes('@deepseek-ai/dsh-client-ui-sidebar-documentpreview'))
assert.equal(pkg.engines.dsh, '^0.4.0-rc.1')

for (const name of [
  'index.js', 'client.js', 'client.docx.js', 'client.harfbuzz.js', 'cordis.patch.yml', 'icon.png',
  'locale/en.json', 'locale/zh.json', 'README.md', 'THIRD_PARTY_NOTICES.md', 'docs/DESIGN.md',
  'licenses/Fluent-UI-System-Icons-MIT.txt',
]) {
  assert.ok(await exists(name), `missing required file: ${name}`)
  if (name.endsWith('.js')) {
    assert.ok(pkg.files.includes(name), `${name} is missing from package.json files`)
  }
}

for (const locale of ['en', 'zh']) {
  const data = JSON.parse(await read(`locale/${locale}.json`))
  assert.equal(data.meta.title, 'Simple Office')
  assert.ok(data.meta.description.length > 20)
  assert.ok(data.meta.description.length < 600)
}

const icon = await readFile(file('icon.png'))
assert.equal(icon.subarray(0, 8).toString('hex'), '89504e470d0a1a0a', 'icon is not a PNG image')
assert.equal(icon.readUInt32BE(16), 448, 'icon width changed unexpectedly')
assert.equal(icon.readUInt32BE(20), 448, 'icon height changed unexpectedly')
assert.ok(icon.length < 256 * 1024, 'icon exceeds DSH 256 KiB limit')

const patch = await read('cordis.patch.yml')
assert.ok(patch.includes('name: dsh-simple-office'))
assert.ok(patch.includes('id: dsh-simple-office'))

const main = await read('client.js')
const chunk = await read('client.docx.js')
const harfbuzz = await read('client.harfbuzz.js')
new vm.Script(main, { filename: 'client.js' })
new vm.Script(chunk, { filename: 'client.docx.js' })
new vm.Script(harfbuzz, { filename: 'client.harfbuzz.js' })

assert.ok(main.startsWith('window.__ModuleLoader__.load({id:"dsh-simple-office",'))
assert.ok(!main.includes('chunk:"client.docx.js"'))
assert.ok(main.includes('client.docx.js'))
assert.ok(main.includes('require.async'))
assert.ok(main.includes('api/simple-office/save'), 'client bundle does not call the Host save route')
assert.ok(main.includes('shell.overlay'), 'client bundle does not register the AI overlay')
assert.ok(main.includes('retainActions'), 'client bundle is missing document-level InputActions retention')
assert.ok(!main.includes('conversation.composer.dock'), 'client bundle still depends on the New Session-invisible composer dock')
assert.ok(main.includes('conversation.user.text.node'), 'client bundle does not register the sent quote renderer')
assert.ok(main.includes('simpleOfficeSelection'), 'client bundle is missing the sent selection rule id')
assert.ok(main.includes('uiConversation'), 'client bundle is missing the user-text rule registration')
assert.ok(main.includes('dsh-so-fluent-icon'), 'client bundle is missing the Fluent icon styles')
assert.ok(main.includes('simple-office/selection@1'), 'client bundle is missing the structured selection format')
assert.ok(main.includes('dsh-simple-office-ai-badge'), 'client bundle is missing the AI dialog badge styles')
assert.ok(main.includes('ai.keyboardHint'), 'client bundle is missing the dialog shortcut hint')
assert.ok(main.includes('dsh-simple-office-zoom-slot'), 'client bundle is missing the status-bar zoom slot')
assert.ok(chunk.includes('dsh-simple-office:last-color:'), 'lazy chunk is missing the color memory keys')
assert.ok(chunk.includes('fontManager'), 'lazy chunk is missing the font-manager menu action')
assert.ok(chunk.includes('字体管理...'), 'lazy chunk is missing the localized font-manager label')
assert.ok(chunk.includes('dsh-simple-office-font-dialog'), 'lazy chunk is missing the font-manager dialog')
assert.ok(chunk.includes('已导入字体'), 'lazy chunk is missing the import success prompt')
assert.ok(chunk.includes('该字体已导入'), 'lazy chunk is missing the duplicate-import message')
assert.ok(chunk.includes('该字体已存在（系统字体）'), 'lazy chunk is missing the system-font duplicate message')
assert.ok(chunk.includes('dsh-simple-office-fonts'), 'lazy chunk is missing the persistent font store')
assert.ok(chunk.includes('正在读取已保存的字体'), 'lazy chunk is missing the stored-font loading message')
assert.ok(chunk.includes('未能保存到浏览器'), 'lazy chunk is missing the font-persistence warning')
assert.ok(chunk.includes('dsh-so-quick'), 'lazy chunk is missing the responsive quick toolbar')
assert.ok(chunk.includes('显示隐藏的快捷图标'), 'lazy chunk is missing the quick-icon overflow toggle')
assert.ok(chunk.includes('dsh-so-table-grid'), 'lazy chunk is missing the insert-table size picker')
assert.ok(chunk.includes('分页与分节'), 'lazy chunk is missing the insert-menu hierarchy')
assert.ok(chunk.includes('dsh-so-flyout'), 'lazy chunk is missing the hover submenu flyout')
assert.ok(chunk.includes('dsh-simple-office:quick-expanded:v1'), 'lazy chunk is missing the quick-expansion preference key')
assert.ok(chunk.includes('readTrueTypeMetadata'), 'lazy chunk is missing the TrueType metadata reader')
assert.ok(chunk.includes('client.harfbuzz.js'), 'lazy chunk does not reference the async HarfBuzz chunk')
assert.ok(!chunk.includes('HarfBuzz shaping is unavailable'), 'lazy chunk still contains the HarfBuzz stub')
assert.ok(chunk.includes('dsh-simple-office:zoom:v1:'), 'lazy chunk is missing zoom persistence')
assert.ok(chunk.includes('dsh-simple-office:scroll:v1:'), 'lazy chunk is missing scroll persistence')
assert.ok(chunk.includes('docx-editor__scroll-container'), 'lazy chunk cannot locate the editor scroll container')
const host = await read('index.js')
assert.ok(host.includes('/api/simple-office/save'), 'Host module does not register the save route')
assert.ok(chunk.startsWith('window.__ModuleLoader__.load({id:"dsh-simple-office",chunk:"client.docx.js",'))
assert.ok(harfbuzz.startsWith('window.__ModuleLoader__.load({id:"dsh-simple-office",chunk:"client.harfbuzz.js",factory:async require=>{'))
assert.ok(!harfbuzz.includes('export{'), 'HarfBuzz chunk must be wrapped, not ESM')
assert.ok(!harfbuzz.includes('import.meta'), 'HarfBuzz chunk still references import.meta')

const allowedHostModules = new Set([
  'react', 'react-dom', 'react-dom/client', 'react-dom/server', 'react/jsx-runtime', 'react/jsx-dev-runtime',
])
for (const [name, source] of [['client.js', main], ['client.docx.js', chunk], ['client.harfbuzz.js', harfbuzz]]) {
  const requested = [...source.matchAll(/\brequire\("([^"]+)"\)/gu)].map(match => match[1])
  for (const specifier of new Set(requested)) {
    assert.ok(allowedHostModules.has(specifier), `${name} asks the host for unexpected module ${specifier}`)
  }
}

assert.ok(main.length < 200_000, 'client.js grew unexpectedly large; the editor should stay in the lazy chunk')
assert.ok(chunk.length < 12_000_000, 'client.docx.js exceeds the expected bound')
assert.ok(harfbuzz.length < 1_000_000, 'HarfBuzz chunk exceeds the expected bound')

console.log('check: package manifest, metadata, bundles, and registration format look valid')
