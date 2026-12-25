# dsh-simple-office 设计

> 状态：阶段一（右侧栏打开）与阶段二（编辑、保存）已实现；阶段三是设计，尚未实现。
> 本文代替最初基于 Univer 的方案；当前选型为 [EigenPal DOCX Editor](https://github.com/eigenpal/docx-editor)。

## 1. 目标与范围

**目标**：在 DSH 右侧栏中打开 AI 生成或工作区里的 Word（`.docx`）文档，支持直接查看、编辑，并从选区向输入框追加“引用 + 修改意见”，可多次累积后一次发送。

**已实现**：`.docx` 的右侧栏打开、编辑与保存。**后续**：阶段三的选区引用。

**暂不做**：`.xlsx`、`.pptx`、PDF、多人协作、批注/修订（DOCX Editor 的 Pro 模块）、导出 PDF。

## 2. 技术选型与依据

- 渲染/编辑引擎：`@docx-editor.dev/core` + `@docx-editor.dev/react` 2.46.0（Apache-2.0），界面翻译使用 `@docx-editor.dev/i18n` 2.46.0；不使用 `@docx-editor.dev/pro`、`editor-api`、`docx-to-pdf`、`telemetry` 等商业许可包。
- 选择这个库的原因：直接在浏览器解析与保存 `.docx`，支持富文本编辑、分页渲染和自定义 chrome；源码/文档在 GitHub 上可见；核心包开源。
- 采用 DSH 已有扩展点，而不是注册新的右侧栏页面：
  - `ctx.documentPreviews.register({ id, extensions: ['docx'], priority: 'extension', loading: 'renderer', ... })`：接管 `.docx` 的默认预览；DSH 自带的 Office/PDF 预览仍作为备选。
  - `sidebar.right.tab.document` 槽：承载我们的预览组件。文件卡片点击、文件链接、文件树打开的路径都不需要改。
- 读取：`ctx.remote.workspaceFiles.readBytes(sessionId, path, {}, signal)`。
- 写入：新增 Host 侧的 owner-authenticated Connection 路由 `POST /api/simple-office/save`，使用 `ctx.sandboxPolicy` 与 `ctx.fs.writeBytes` 在 Session 文件策略内原子写回原文件；不使用没有写方法的 `workspaceFiles`。
- 组件组合：`DocxEditor.Root` 接收 `mode`、`colorMode`、`locale`、`onReady`、`onChange`，内部组合 `Toolbar`、`Viewport`、`Content`、`OpenFailure` 和 `LocaleProvider`，由插件自己的状态条承载保存操作。
- 样式：编辑器的 `editor.css` 通过组件内 `<style>` 挂载，全部规则都在 `.docx-editor` 或 `.docx-*` 下，不会污染 DSH 宿主；我们自己的样式用 `.dsh-simple-office-*` 前缀，颜色只用 `--dsw-alias-*` 主题变量。
- 构建：esbuild 将 `src/client/index.jsx` 和 `src/client/docx-editor.jsx` 分别打包成 `client.js`（入口）和 `client.docx.js`（懒加载 chunk），封装进 DSH 的 `window.__ModuleLoader__.load` 工厂格式。React、React DOM 由宿主模块表提供，避免重复 React。

## 3. 阶段一：右侧栏打开与渲染（已实现）

行为：

1. 点击 `.docx` 交付文件或链接，DSH 打开右侧栏文档预览。
2. 文档预览按优先级选中 `DOCX editor` 渲染器；`sidebar.right.tab.document` 挂载本插件组件。
3. 组件以 `loading: 'renderer'` 读取文件：
   - 读取成功：调用 `content.loaded(version)`，把 `Uint8Array` 交给 `DocxEditor`；
   - 读取失败：调用 `content.failed()`，显示本地化的错误和重试按钮，重试调用 `content.reload()`；
   - 标签页关闭或重新加载时中止旧请求，防止过期结果写回。
4. 用 `DocxEditor.Root` 组合渲染：阶段一是无工具栏的 `view`；阶段二起改为 `edit`，加上 `Toolbar`、`LocaleProvider` 和插件自己的保存状态条。`Root` 接收 `colorMode`，使内嵌的 `Viewport` 自己带上 `docx-editor` / `dark` 作用域。重试、状态与布局由本插件负责。不直接用 `<DocxEditor chrome={false}>`，因为该简写不会把 `colorMode` 传给 `Root`，深色模式会失效。
5. 颜色模式取 DSH 当前主题的 `active.colorScheme`，通过 `useSyncExternalStore` 跟随主题切换。
6. 懒加载 `client.docx.js`；加载失败显示错误和重试；渲染异常有 Error Boundary 和回退界面。
7. 当前版本不加载字体：`fonts={[]}`，没有嵌入字体的文档会跳过字型处理，由浏览器测量文本。HarfBuzz 模块带顶层 await，不能放进同步的 DSH 工厂，阶段一用 stub 避开；带嵌入字体的文档会走到 stub，shaping 初始化失败后回退到浏览器测量。这是体验上的已知限制，不是长期方案。

布局约束：

- `.dsh-simple-office-root` 填满文档预览 `.body`（`height: 100%`），内部编辑器占据剩余高度并自己滚动。
- 不调用 `props.scrollportRef`，因为编辑器自己管理滚动视口；外层预览的滚动位置恢复在当前版本不适用。
- 不使用 `document.body` portal，不读写宿主 DOM。

## 4. 阶段二：编辑与保存（已实现）

- 编辑界面：`DocxEditor.Root` 使用 `mode="edit"`，组合 `DocxEditor.Toolbar`、`Viewport`/`Content` 和 `OpenFailure`；工具栏通过 `LocaleProvider` 跟随 DSH 的界面语言（中文/English）。Root 同时接收 `colorMode` 和 `locale`。
- 状态条：编辑器上方是插件自己的状态条（Saved / Unsaved changes / Saving…）和“保存”按钮；在插件区域内按 `Ctrl+S` / `Cmd+S` 会在捕获阶段触发保存并阻止浏览器自带保存对话框。保存不会自动发生。
- 脏状态：Root 的 `onChange` 中带 `source`（`load`、`refresh`、`recovery`）的事件是加载替换，不算本地编辑；其他变更把文档标记为未保存。`beforeunload` 在未保存时触发浏览器的离开确认。
- 保存入口（Host）：DSH 的 `workspaceFiles` Remote 只有 `read`、`readBytes`、`stat`、`list`、`search`、`changes`，没有写入方法。Host 侧 `index.js` 注册 owner-authenticated 的 Connection 路由 `POST /api/simple-office/save`，Client 以同源相对路径 `api/simple-office/save` 调用：
  - query：`sessionId`（资源地址所属 Session）、`path`（地址中的路径）、`expectedVersion`（上次读取或保存的文件版本）；
  - body：`editor.save()` 返回的 DOCX 原始字节（`application/octet-stream`），不经过 base64；路由以 `streaming` 方式读取，上限 64 MiB；
  - Host 校验必填参数、`.docx` 后缀、Session 是否活跃，调用 `ctx.sandboxPolicy.resolve({ session })`，用 `ctx.fs.lstat` 确认目标是已存在的普通文件，检查 ZIP 魔数 `PK`，再调用 `ctx.fs.writeBytes(target, bytes, { kind: 'replaceIfVersion', version: expectedVersion }, signal, policy)`；底层在策略内以临时文件原子替换并校验版本；
  - 成功返回 `{ ok: true, version }`；失败返回 `stale` (409)、`sandbox` / `permission` (403)、`not-found` (404)、`invalid` (400) 或 `failed` (500)，响应带 `cache-control: no-store`；
  - 只允许保存已存在的 `.docx`，不创建新文件；不写 `.bak` 备份。
- DSH 自动刷新与冲突：
  - DSH 文档预览在文件变化且自动刷新开启时会重置内容并递增 `revision`。插件在 `view.phase === 'ready'` 时检查：保存中则记录 pending revision；有未保存修改则不替换编辑器，而是显示冲突条：**重新加载（丢弃修改）** 与 **保留我的修改**。
  - 选“保留我的修改”时，用 `workspaceFiles.stat` 读取当前外部版本并调用 `content.loaded(version)` 结束这次刷新，同时把该版本记为下次保存的 `expectedVersion`；本地编辑保留，下次保存在文件再次变化时才会 stale。
  - 选“重新加载（丢弃修改）”时，清除本地修改、卸载编辑器并调用 `content.reload()` 重新读取。
  - 保存成功后调用 `content.loaded(newVersion)`。如果保存期间内容 `revision` 已经增加（例如本次写入触发了 watch），这会结算新的 revision，避免把自身写入当成外部更新。保存返回 `stale` 时也会进入冲突条。
  - 保存开始前记录 `getDocumentHandle()`，成功后比较编辑器的 `loadId` / `revision`；用户在保存期间继续编辑时仍保持未保存状态，下一次保存才包含这些修改。
  - 头部“Reload”按钮触发的 revision 同样会被当作外部变化：有未保存修改时进入冲突条，不会静默丢弃编辑。
- 已知限制（本阶段）：
  - 切换文档查看器或关闭右侧栏标签会卸载编辑器，未保存修改会丢失且不会弹出确认；目前只有页面关闭/刷新（`beforeunload`）和文件外部变化有保护。关闭标签前的确认留待后续处理。
  - 不做自动保存、版本历史或备份；保存保真度受 DOCX Editor 和字体重排限制。
  - 编辑器工具栏在窄侧栏中的折叠/溢出表现还需要在真实页面确认。
  - 编辑器仍使用 `fonts={[]}`，所以带嵌入字体的文档在保存时可能受字体回退影响（内容保留，布局可能与 Word 不同）。
- 验证重点：编辑保存后重新打开、含图片/表格/分页/中文的文档、只读策略拒绝、外部修改后的 stale、保存期间继续编辑、切换查看器前保存。

## 5. 阶段三：选区 → AI 对话框 → 回填输入框（设计）

引用逻辑参考 `dsh-sidebar-quote`，但不复用它对 DOM `.textLayer` 的选区捕获（DOCX Editor 的文档内容不是普通 DOM 选区）。

- 选区读取（DOCX Editor Core 的 `Editor` facade，均在 `@docx-editor.dev/core` 中）：
  - `getSelectionRange()`：选区锚点/焦点（段落 id + 偏移）和所在 story；
  - `query({ type: 'selectedText' })` 或按范围读取 `getParagraphText(blockId)`：引用正文；
  - `getCaretRect()` / `getSelectionPlacement()`：选区在视口中的位置，用于把按钮放在选区旁边；
  - 通过 `selectionChange` 事件更新按钮状态；没有有效选区或选区折叠时隐藏按钮。
- 交互：
  1. 选中一段文字后，在选区旁浮出“AI”按钮（选中态在 pointerdown 时先快照，点击按钮不能丢选区）。
  2. 点击打开对话框：显示将引用的内容预览、来源文件和位置，输入框填写修改意见。
  3. 点击“加入输入框”（不叫发送）：只追加到当前会话输入框草稿，不调用 submit。
- 组合输入框：
  - 在 `conversation.composer.dock` 放置一个 headless bridge，捕获当前会话的 `inputActions`（与 `dsh-sidebar-quote` 相同做法，因为根级槽拿不到它）。
  - 用 `captureInsertion()`、`insertQuote(text, summary)`、`insertText(text, span)` 追加：
    - `text` 是模型能读到、发送后变成 Markdown blockquote 的完整内容，必须包含来源文件路径与位置，例如 `[demo.docx] 第 3 段` 和原文；
    - `summary` 只控制输入框里的紧凑显示（`label`/`title`/`detail`/`body`），不改变发送内容；
    - 用户意见作为引用后的普通可编辑文字。
  - 多次执行时按“引用 + 意见”为一组追加，组间换行；不清空已有草稿，不调用 `setDraft`。
  - 超长选区按 8000 字符截断，并在对话框中提示；插入失败（输入框正处于提交/锁定状态）要给出提示而不是静默失败。
- 按钮与对话框的挂载：放在根级 `shell.overlay` 槽（由本插件共享状态驱动），避免右侧栏全屏或窄容器裁切；样式只用 DSH 主题变量。
- 后续如果支持其他格式，再把选区提取封装成按文档类型分派的适配层；本阶段只处理 `.docx`。

## 6. 验证方式

- 静态：`npm run check` 校验包清单、本地化 JSON、图标、产物语法、模块注册格式、懒加载 chunk 引用。
- 冒烟（Client）：`node scripts/smoke.mjs` 在 Node 的 `vm` 中执行 `client.js`，用假上下文调用 `apply`，断言文档编辑器定义、槽注册，并评估懒加载 chunk 的模块导出。
- 冒烟（Host）：`node scripts/smoke-host.mjs` 用假 Session、文件系统和策略调用保存路由，覆盖成功写入、`stale`、只读拒绝、非 `.docx`、目录目标、缺失 Session 和无效 DOCX 字节。
- 实机：安装到 DSH profile 后，确认插件激活、`documentPreviews` 与槽位挂载成功（在页面已连接时用 `cordis_inspect`）。阶段一的右侧栏预览已在真实页面验证；阶段二的编辑、保存、冲突和自动刷新交互仍需在真实页面验证。没有浏览器控制时报告该限制，不启动替代浏览器。
