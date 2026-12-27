# dsh-simple-office 设计

> 状态：三个阶段均已实现：右侧栏打开、编辑与保存、选区 AI 引用。后续工作主要是字体支持和其他 Office 格式。
> 本文代替最初基于 Univer 的方案；当前选型为 [EigenPal DOCX Editor](https://github.com/eigenpal/docx-editor)。

## 1. 目标与范围

**目标**：在 DSH 右侧栏中打开 AI 生成或工作区里的 Word（`.docx`）文档，支持直接查看、编辑，并从选区向输入框追加“引用 + 修改意见”，可多次累积后一次发送。

**已实现**：`.docx` 的右侧栏打开、编辑、保存，以及选区 → AI 意见 → 输入框回填。**后续**：字体支持与其他 Office 格式。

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
2. 文档预览按优先级选中 `Simple Office` 渲染器；`sidebar.right.tab.document` 挂载本插件组件。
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

- 编辑界面：`DocxEditor.Root` 使用 `mode="edit"`，组合自研的简约 `MinimalMenubar`（`src/client/menubar.jsx`）、`Viewport`/`Content` 和 `OpenFailure`；通过 `LocaleProvider` 跟随 DSH 的界面语言（中文/English），Root 同时接收 `colorMode` 和 `locale`。本插件没有接入 review 模块，固定编辑模式，不提供“编辑 / 建议 / 查看”切换。
- 菜单栏按精简清单排列：菜单 ▼ | 撤销 重做 格式刷 清除格式 | 字体 ▼ 字号 ▼ 加粗 底纹颜色 字体颜色 | ⋯ 更多；白底浅描边圆角单行，弱化的分隔线和小图标。图标采用 Microsoft Fluent UI System Icons 1.1.348（MIT）中与 Word 风格一致的线框图标。命令通过 `useEditorCommand`、`useEditorValueCommand`、`useFontFamily`、`useParagraphStyle` 执行并读取启用/选中状态；文字样式、段落样式、插入、对齐、列表、行距等其余命令放到「更多」下拉中。窄侧栏借助 CSS 容器查询逐步收起次要控件。底纹颜色复用 DOCX Editor 的 `text.highlight`（用合法的 ST_HighlightColor 名称）；该引擎没有可写的 `w:shd` 字符/段落底纹命令，因此不提供真正的段落底纹。
- 颜色记忆：底纹颜色和字体颜色把用户最后一次选择写入 `localStorage`（`dsh-simple-office:last-color:<slot>`），主按钮及其颜色条始终显示并应用该值，包含「无颜色」/「自动」选择；刷新页面或重新打开文档仍保持。
- 缩放：右下角浮条为「适应宽度 / 缩小 / 百分比（点击恢复 100%）/ 放大」（`useZoom()`）。打开文档时读取默认适应宽度的比例并调用 `setZoom()` 固定，退出 fit 模式，因此拖动侧栏或窗口不会自动重排；点「适应宽度」时先 `fitToWidth()` 计算当前宽度的比例，再立即 `setZoom()` 固定。比例变化只由用户主动点击触发。
- 状态条：编辑器上方是插件自己的状态条（Saved / Unsaved changes / Saving…），右侧为刷新与保存两个图标按钮。刷新调用 `reloadDocument()` 从磁盘重新读取并丢弃未保存修改；保存写入文件。在插件区域内按 `Ctrl+S` / `Cmd+S` 会在捕获阶段触发保存并阻止浏览器自带保存对话框。保存不会自动发生。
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

## 5. 阶段三：选区 → AI 对话框 → 回填输入框（已实现）

选区读取使用 DOCX Editor 的 Editor facade，不依赖 DOM 选区：

- 在 `DocxEditor.Root` 内放一个不渲染界面的 `SelectionWatcher`，通过 `useDocxEditor()` + `useEditorEvent('selectionChange')` 把每次选区变化交给主组件。
- 主组件用 `getSelectionRange()` 判断是否折叠，用 `query({ type: 'selectedText' })` 取原文，用 `getCaretRect()` 取选区光标端的矩形（反向选区时为选区起点）；空选区、折叠选区或读取失败会清除发布。
- 发布内容包含当前 Session、文件路径/文件名、组件 owner id、选区文字、原始长度、截断标记和 client 坐标。owner id 防止旧标签页的清理误删新选区。
- 标签页隐藏、view/editor 不可用、组件卸载或用户滚动时清除选区；新的 `selectionChange` 会再次发布。选区超过 8000 字符时只保存前 8000 字符，并保留原始长度供提示。

交互：

1. 有有效选区且该 Session 的输入框 action 已就绪时，`shell.overlay` 槽中的根级组件在选区光标端（`getCaretRect` 右下角；反向选区时是选区起点）显示 **AI编辑** 悬浮按钮（白底浅灰描边、小圆角、黑色文字，前面带聊天气泡图标）；找不到输入框时按钮不显示，输入框挂载后随 store 更新出现。
2. 点击按钮打开对话框；按钮在 pointerdown/mousedown 阻止鼠标按下造成的编辑器失焦，选区快照存进对话框状态。打开时调用编辑器的 `retainSelection()` 固定当前选区，关闭/确认时用对应的 `releaseSelection(pin)` 释放；这样意见框获得焦点后，文档中仍保留选区的可视高亮，用户能看到自己选了什么。
3. 对话框标题为 **AI编辑**，通过 `useDocumentPortal()` 渲染，只保留：来源文件路径（路径末尾带「是否引用」checkbox）、无标签意见 textarea（占位提示「说说你想怎么修改」）、错误提示，以及取消/加入输入框/立即发送按钮。不再显示「来源文件：」前缀、选区标题/字符数/内容预览、「希望 AI 怎么修改？」标签。checkbox 写入 `localStorage` 自动记住上次选择；默认勾选。支持 Escape、点击遮罩、Tab 焦点循环；取消时恢复原焦点，确认成功后不抢回输入框焦点。
4. 意见为空时“加入输入框”与“立即发送”都禁用；“加入输入框”只调用插入 action，不调用 `submit()`；“立即发送”在插入成功后调用 `submit()`，提交的是输入框当前全部内容（含之前累积的引用与草稿）。
5. checkbox 不勾选时不插入文件引用；勾选时通过 `ctx.conversation.input.for(binding.ctx).addReferences()` 往输入框插入一个真正的 DSH 文件引用芯片：`ReferenceInsert = { source: 'reference', ref: '@<path>' 或 '@"<path with spaces>"', label: 文件名, appearance: 'file', clipboardText: 同 ref }`。composer 桥接组件用 `useInput` 订阅 `occurrences`，把当前消息是否已有 `appearance: 'file'` 的引用写入共享 store；已有则跳过，因此同一消息最多写一次。文件引用插入失败时在对话框显示错误，不继续插入选区引用。

组合输入框：

- 在 `conversation.composer.dock` 放一个 headless 桥接组件，按 `sessionId` 把当前会话的 `inputActions` 与 `occurrences` 中的文件引用状态写入插件共享 store；卸载时只移除自己写入的那份。根级 overlay 因此能按选区所属 Session 找到对应输入框，并判断同一消息是否已有文件引用。
- `appendQuoteToComposer(actions, { text, summary, instruction, instructionPrefix, truncatedNotice })` 的顺序与 `dsh-sidebar-quote` 一致：
  1. 插入点之前已有内容或存在非折叠选区时，先用折叠 span 在选区末尾插入 `\n` 分组，不替换被选中的草稿文字；
  2. `insertQuote(text, summary)` 只把纯选区原文写入原子引用块，`summary` 只控制输入框中的紧凑卡片（`label`/`title`/`detail`/`body`）；
  3. 重新 `captureInsertion()` 并折叠到选区末尾后用 `insertText("\n修改意见：" + instruction, span)` 把带标签的意见写在引用块外，失败最多重试三次；
  4. 若 `insertQuote` 被拒绝（例如输入框处于命令或提交锁定），降级为普通 Markdown 引用文本 + 意见，内容不丢；
  5. 不使用 `setDraft()`，不覆盖已有草稿；`submit()` 仅在用户点“立即发送”时调用。
- 文件引用芯片与「修改意见」刻意放在引用块之外，避免模型把文件引用或操作指令误认为选中原文的一部分；截断提示附在意见行末尾。
- 插入位置遵循 DSH 的 `insertQuote` 语义：输入框当前光标/选区末尾，而不是插件可指定的草稿最末尾；确认后光标停在本组末尾，因此连续确认会按顺序累积。
- 每次确认成功后清除该 owner 的选区发布，用户可重新选择下一段继续追加；取消时保留选区。
- 输入框尚未就绪或写入失败时在对话框内显示错误，不静默失败。

已知限制：

- AI 按钮只在有有效选区、标签页可见、当前 Session 输入框桥已挂载时出现；滚动编辑器会先隐藏按钮，需要重新选择。
- 引用正文包含选中文字，但不含段落编号等位置信息；文件引用是否写入由「是否引用」checkbox 决定，且同一消息至多一次。
- 引用不一定写入整段草稿的最末尾；若输入框当前光标位于草稿中间，新内容会落在该光标/选区末尾。
- 引用写入成功但意见文字连续插入失败时，只在控制台记录，意见需要手动补上。
- 目前仅处理 `.docx` 文档；如果以后支持其他格式，再把选区提取封装成按文档类型分派的适配层。

## 6. 验证方式

- 静态：`npm run check` 校验包清单、本地化 JSON、图标、产物语法、模块注册格式、懒加载 chunk 引用。
- 冒烟（Client）：`node scripts/smoke.mjs` 在 Node 的 `vm` 中执行 `client.js`，用假上下文调用 `apply`，断言文档编辑器定义、文档正文/输入框桥/浮层槽注册，并评估懒加载 chunk 的模块导出；同时验证 `appendQuoteToComposer` 的引用与意见写入、已有草稿分组、拒绝 quote 时的纯文本降级和空意见拒绝。
- 冒烟（Host）：`node scripts/smoke-host.mjs` 用假 Session、文件系统和策略调用保存路由，覆盖成功写入、`stale`、只读拒绝、非 `.docx`、目录目标、缺失 Session 和无效 DOCX 字节。
- 实机：安装到 DSH profile 后，确认插件激活、`documentPreviews` 与槽位挂载成功（在页面已连接时用 `cordis_inspect`）。阶段一的右侧栏预览和阶段二的编辑/保存已在真实页面验证；阶段三的选区、AI 对话框、输入框回填和冲突提示仍需在真实页面验证。没有浏览器控制时报告该限制，不启动替代浏览器。
