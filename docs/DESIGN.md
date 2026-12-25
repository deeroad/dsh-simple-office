# dsh-simple-office 设计

> 状态：阶段一已实现（`.docx` 右侧栏只读预览）。阶段二、三是设计，尚未实现。
> 本文代替最初基于 Univer 的方案；当前选型为 [EigenPal DOCX Editor](https://github.com/eigenpal/docx-editor)。

## 1. 目标与范围

**目标**：在 DSH 右侧栏中打开 AI 生成或工作区里的 Word（`.docx`）文档，支持直接查看、编辑，并从选区向输入框追加“引用 + 修改意见”，可多次累积后一次发送。

**当前先做的部分**：`.docx` 的右侧栏显示。后续依次做编辑保存和选区引用。

**暂不做**：`.xlsx`、`.pptx`、PDF、多人协作、批注/修订（DOCX Editor 的 Pro 模块）、导出 PDF。

## 2. 技术选型与依据

- 渲染/编辑引擎：`@docx-editor.dev/core` + `@docx-editor.dev/react` 2.46.0（Apache-2.0），不使用 `@docx-editor.dev/pro`、`editor-api`、`docx-to-pdf`、`telemetry` 等商业许可包。
- 选择这个库的原因：直接在浏览器解析与保存 `.docx`，支持富文本编辑、分页渲染和自定义 chrome；源码/文档在 GitHub 上可见；核心包开源。
- 采用 DSH 已有扩展点，而不是注册新的右侧栏页面：
  - `ctx.documentPreviews.register({ id, extensions: ['docx'], priority: 'extension', loading: 'renderer', ... })`：接管 `.docx` 的默认预览；DSH 自带的 Office/PDF 预览仍作为备选。
  - `sidebar.right.tab.document` 槽：承载我们的预览组件。文件卡片点击、文件链接、文件树打开的路径都不需要改。
- 字节读取：`ctx.remote.workspaceFiles.readBytes(sessionId, path, {}, signal)`。无新增 Host 读写接口，不绕过 DSH 的会话文件权限。
- 样式：编辑器的 `editor.css` 通过组件内 `<style>` 挂载，全部规则都在 `.docx-editor` 或 `.docx-*` 下，不会污染 DSH 宿主；我们自己的样式用 `.dsh-simple-office-*` 前缀，颜色只用 `--dsw-alias-*` 主题变量。
- 构建：esbuild 将 `src/client/index.jsx` 和 `src/client/docx-editor.jsx` 分别打包成 `client.js`（入口）和 `client.docx.js`（懒加载 chunk），封装进 DSH 的 `window.__ModuleLoader__.load` 工厂格式。React、React DOM 由宿主模块表提供，避免重复 React。

## 3. 阶段一：右侧栏显示（已实现）

行为：

1. 点击 `.docx` 交付文件或链接，DSH 打开右侧栏文档预览。
2. 文档预览按优先级选中 `DOCX preview` 渲染器；`sidebar.right.tab.document` 挂载本插件组件。
3. 组件以 `loading: 'renderer'` 读取文件：
   - 读取成功：调用 `content.loaded(version)`，把 `Uint8Array` 交给 `DocxEditor`；
   - 读取失败：调用 `content.failed()`，显示本地化的错误和重试按钮，重试调用 `content.reload()`；
   - 标签页关闭或重新加载时中止旧请求，防止过期结果写回。
4. 用 `DocxEditor.Root` 组合 `Viewport`/`Content` 渲染（`mode="view"`，不渲染自带 chrome），只显示文档内容；`Root` 接收 `colorMode`，使内嵌的 `Viewport` 自己带上 `docx-editor` / `dark` 作用域。重试、状态与布局由本插件负责。不直接用 `<DocxEditor chrome={false}>`，因为该简写不会把 `colorMode` 传给 `Root`，深色模式会失效。
5. 颜色模式取 DSH 当前主题的 `active.colorScheme`，通过 `useSyncExternalStore` 跟随主题切换。
6. 懒加载 `client.docx.js`；加载失败显示错误和重试；渲染异常有 Error Boundary 和回退界面。
7. 首版不加载字体：`fonts={[]}`，没有嵌入字体的文档会跳过字型处理，由浏览器测量文本。HarfBuzz 模块带顶层 await，不能放进同步的 DSH 工厂，阶段一用 stub 避开；带嵌入字体的文档会走到 stub，shaping 初始化失败后回退到浏览器测量。这是体验上的已知限制，不是长期方案。

布局约束：

- `.dsh-simple-office-root` 填满文档预览 `.body`（`height: 100%`），内部编辑器占据剩余高度并自己滚动。
- 不调用 `props.scrollportRef`，因为编辑器自己管理滚动视口；外层预览的滚动位置恢复在阶段一不适用。
- 不使用 `document.body` portal，不读写宿主 DOM。

## 4. 阶段二：编辑与保存（设计）

目标：在右侧栏直接编辑 `.docx` 并写回原文件，同时不破坏用户已有草稿或外部修改。

- 模式：从 `view` 切换到 `edit`。界面可以用 `DocxEditor.Root` 组合自带的 Toolbar（受限于侧栏宽度时折叠溢出），也可以保留一个精简的自定义工具条；具体在实现前用真实页面确认。
- 脏状态：订阅编辑器的 `onChange` / revision。只有实际修改才显示“未保存”，保留未保存的会话内草稿。
- 保存入口：DSH 现有的 `workspaceFiles` Remote 只有读取方法（`read`、`readBytes`、`stat`、`list`、`search`、`changes`），没有写文件的方法。因此阶段二必须先增加一个 Host 侧写操作。首选为插件注册会话命令（例如 `simple-office-save`），由 Client 通过 `ctx.remote.commands.execute()` 调用；若实际载荷大小或传输不适合命令通道，再换成专用的 Host 服务 + Remote。这个写操作是保存的唯一实现，后续若需要 agent 工具也只调用它。
- 保存流程：
  - 显式保存（按钮 + `Ctrl/Cmd+S`），不默认自动保存；
  - Client 只把 `editor.save()` 得到的字节交给 Host，并带上当前文件标识；Host 用调用所属的 agent/session 解析 workspace root，确认目标属于该 Session 且符合写权限策略，先写临时文件再原子替换，并返回新的 `version`；
  - 保存成功后调用 `content.loaded(version)` 更新预览版本，避免把自身写入当成外部改动；
  - 写回原文件前可保留一份 `.bak` 备份（是否默认开启待定）；
- 外部变化：文件被 AI 或其他进程改写时，如果本地没有修改则自动重载；本地有未保存修改则提示“重新加载/保留本地编辑”，不能静默覆盖。需要确保 DSH 自动刷新触发的 `reload` 在脏状态下被拦截或改走提示。
- 保真风险：DOCX Editor 会尽量保留未识别 OOXML，但保存必然重写 ZIP 和部分部件。写回前允许用户切回 DSH 自带 Office 预览核对；如果用户要求最高保真，应优先“另存为副本”。
- 验证重点：编辑后保存再打开、空文档、含图片/表格/分页/中文的文档、只读权限文件、外部修改冲突。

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
- 冒烟：`node scripts/smoke.mjs` 在 Node 的 `vm` 中执行 `client.js`，用假上下文调用 `apply`，断言文档预览定义、槽注册和调用参数。
- 实机：安装到 DSH profile 后，确认插件激活、`documentPreviews` 与槽位挂载成功（在页面已连接时用 `cordis_inspect`）。实际打开 `.docx` 的视觉与交互验证需要已认证的 DSH 页面；没有连接页时报告限制，不启动替代浏览器。
