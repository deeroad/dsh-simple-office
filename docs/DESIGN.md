# dsh-simple-office 设计

> 状态：三个阶段均已实现：右侧栏打开、编辑与保存、选区 AI 引用，并支持在菜单中注册本机 `.ttf` / `.otf` 字体和 HarfBuzz shaping。后续工作主要是打包字体和其他 Office 格式。
> 本文代替最初基于 Univer 的方案；当前选型为 [EigenPal DOCX Editor](https://github.com/eigenpal/docx-editor)。

## 1. 目标与范围

**目标**：在 DSH 右侧栏中打开 AI 生成或工作区里的 Word（`.docx`）文档，支持直接查看、编辑，并从选区向输入框追加“引用 + 修改意见”，可多次累积后一次发送。

**已实现**：`.docx` 的右侧栏打开、编辑、保存、本机字体导入与管理，以及选区 → AI 意见 → 输入框回填。**后续**：打包字体与其他 Office 格式。

**暂不做**：`.xlsx`、`.pptx`、PDF、多人协作、批注/修订（DOCX Editor 的 Pro 模块）、导出 PDF。

## 2. 技术选型与依据

- 渲染/编辑引擎：`@docx-editor.dev/core` + `@docx-editor.dev/react` 2.46.0（Apache-2.0），界面翻译使用 `@docx-editor.dev/i18n` 2.46.0；不使用 `@docx-editor.dev/pro`、`editor-api`、`docx-to-pdf`、`telemetry` 等商业许可包。
- 选择这个库的原因：直接在浏览器解析与保存 `.docx`，支持富文本编辑、分页渲染和自定义 chrome；源码/文档在 GitHub 上可见；核心包开源。
- 采用 DSH 已有扩展点，而不是注册新的右侧栏页面：
  - `ctx.documentPreviews.register({ id, extensions: ['docx'], priority: 'extension', loading: 'renderer', ... })`：接管 `.docx` 的默认预览；DSH 自带的 Office/PDF 预览仍作为备选。
  - `sidebar.right.tab.document` 槽：承载我们的预览组件。文件卡片点击、文件链接、文件树打开的路径都不需要改。
  - `uiConversation.userText.register` 与 `conversation.user.text.node` 槽：只接管本插件已发送的选区引用，从引用原文重建摘要，让聊天记录的展示与输入框一致。
- 读取：`ctx.remote.workspaceFiles.readBytes(sessionId, { path, hostId? }, {}, signal)`。DSH 0.4 起文件坐标由资源地址中的绝对路径和可选 `?host=` 查询参数组成；插件的 `remote:workspaceFiles` 服务键沿用 Cordis 的 `:` 关联键语法。
- 写入：新增 Host 侧的 owner-authenticated Connection 路由 `POST /api/simple-office/save`，使用 `ctx.sandboxPolicy` 与 `ctx.fs.writeBytes` 在 Session 文件策略内原子写回原文件；不使用没有写方法的 `workspaceFiles`。该路由只处理本地文件系统。
- 组件组合：`DocxEditor.Root` 接收 `mode`、`colorMode`、`locale`、`onReady`、`onChange`，内部组合 `Toolbar`、`Viewport`、`Content`、`OpenFailure` 和 `LocaleProvider`，由插件自己的状态条承载保存操作。
- 样式：编辑器的 `editor.css` 通过组件内 `<style>` 挂载，全部规则都在 `.docx-editor` 或 `.docx-*` 下，不会污染 DSH 宿主；我们自己的样式用 `.dsh-simple-office-*` 前缀，颜色只用 `--dsw-alias-*` 主题变量。
- 构建：esbuild 将 `src/client/index.jsx` 和 `src/client/docx-editor.jsx` 分别打包成 `client.js`（入口）和 `client.docx.js`（懒加载 chunk），封装进 DSH 的 `window.__ModuleLoader__.load` 工厂格式。React、React DOM 由宿主模块表提供，避免重复 React。HarfBuzz 另编成异步 factory chunk `client.harfbuzz.js`，把 WASM 内嵌为 data URL；`client.docx.js` 通过注入的 async import helper 使用 DSH 的 `require.async()` 加载它。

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
6. 懒加载 `client.docx.js`；加载失败显示错误和重试；渲染异常有 Error Boundary 和回退界面。需要字体 shaping 时再加载包内 `client.harfbuzz.js`。
7. 默认不加载字体文件：初始 `fonts=[]`，没有导入字体或嵌入字体的文档会跳过字型处理。HarfBuzz 模块带顶层 await，构建成独立的异步 factory chunk `client.harfbuzz.js`；`@docx-editor.dev/core` 对 `./dist-TAILTLUC.js` 的动态 import 由构建插件改写为 `require.async('./client.harfbuzz.js')`。HarfBuzz 15.0.0 的 WASM 以 data URL 嵌入该 chunk，首次需要 font 时初始化；不再使用 stub，也不依赖宿主提供字体资源。

布局约束：

- `.dsh-simple-office-root` 填满文档预览 `.body`（`height: 100%`），内部编辑器占据剩余高度并自己滚动。
- 不调用 `props.scrollportRef`，因为编辑器自己管理滚动视口；外层预览的滚动位置恢复在当前版本不适用。
- 不使用 `document.body` portal，不读写宿主 DOM。

## 4. 阶段二：编辑与保存（已实现）

- 编辑界面：`DocxEditor.Root` 使用 `mode="edit"`，组合自研的简约 `MinimalMenubar`（`src/client/menubar.jsx`）、`Viewport`/`Content` 和 `OpenFailure`；通过 `LocaleProvider` 跟随 DSH 的界面语言（中文/English），Root 同时接收 `colorMode` 和 `locale`。本插件没有接入 review 模块，固定编辑模式，不提供“编辑 / 建议 / 查看”切换。
- 菜单栏由左侧 **菜单** 下拉和右侧快捷图标条组成，白底浅描边圆角单行；窄侧栏中图标会自动收纳。**菜单** 下拉只保留 **插入** 多级菜单：图片（复用 `ImageInsertProvider` 的共享文件选择器与错误提示）、文本框、6×6 表格尺寸网格、常用图表类型、页面字段（当前页码、总页数、第 X 页共 Y 页、本节页数）、页眉、页脚、分页与分节、链接、书签、定位、目录、更新目录和脚注/尾注；图表类型、表格尺寸、分页与分节、页码字段是第 3 级子菜单。鼠标悬停“插入”会在同一菜单内展开插入项；悬停“表格/图表/页码/分页与分节”会延迟打开子菜单。子菜单通过 React Portal 渲染到 `document.body` 并固定定位，避免被窄侧栏裁剪；父级列表保持可见。点击仍可打开，触屏可用；移出后延迟关闭，Escape/外部点击关闭整个菜单。菜单使用 `MenuPortalContext` 让顶层 Dropdown 的外部点击判断包含子菜单。DOCX Editor 不提供插入形状的命令，因此菜单不放形状项。图标采用 Microsoft Fluent UI System Icons 1.1.348（MIT）20px 线框图标。命令通过 `useEditorCommand`、`useEditorValueCommand`、`useFontFamily` 执行并读取启用/选中状态。字体管理入口移到字体下拉底部；旧菜单的打印、页面设置、全选，以及旧“更多”的段落样式、列表、上下标、行距等入口已移除。
- 快捷图标保留撤销/重做、格式刷、清除格式、字体/字号、加粗、底纹颜色、字体颜色，并新增倾斜、下划线、删除线、左对齐、居中、右对齐和两端对齐图标（全部按钮只有图标和 tooltip）。图标数量按容器宽度动态调整：`ResizeObserver` 测量快捷区宽度和图标宽度，`computeQuickLayout()` 在“历史图标 → 分隔线 → 字体/字号 → 格式图标”的固定顺序下选择能放下的最大前缀，并为溢出切换按钮预留位置；字体和字号保持可见。溢出时行末显示图标按钮 `...`，点击后在快捷区下方换行显示隐藏图标，按钮变为向上收起图标；宽度足够后自动收起。展开/收起选择保存在 `localStorage` 的 `dsh-simple-office:quick-expanded:v1`（全局，不按文档区分）；宽度足够不显示溢出按钮时保留偏好，下次出现溢出时按偏好展开。不再使用 CSS `@container` 硬编码隐藏图标，极窄时只隐藏“菜单”文字标签。
- 颜色和字体：底纹颜色复用 DOCX Editor 的 `text.highlight`（合法的 ST_HighlightColor 名称）；该引擎没有可写的 `w:shd` 字符/段落底纹命令，因此不提供真正的段落底纹。字体切换通过 `editor.surface.setRunProperty('rFonts', { ascii, hAnsi, eastAsia, cs })` 一次写入全部脚本槽，确保中文等东亚文字也应用所选字体；`surface` 不可用或拒绝时回退到 `useFontFamily().setValue()`（仅拉丁槽）并记录控制台警告。打开字体下拉或字体管理对话框前，`FontSelect`/`DocxEditorBody` 保存 `surface.state()` 的 `selection` 与 `cellSelection`；应用字体或关闭管理对话框后用 `surface.setSelection(..., { preventScroll: true })`、`surface.setCellSelection(...)` 和 `editor.focus()` 恢复，避免点击菜单或导入字体导致选区丢失、写入变成待输入格式。
- 颜色记忆：底纹颜色和字体颜色把用户最后一次选择写入 `localStorage`（`dsh-simple-office:last-color:<slot>`），主按钮及其颜色条始终显示并应用该值，包含「无颜色」/「自动」选择；刷新页面或重新打开文档仍保持。
- 缩放：状态条保存按钮左侧的缩放控件为「适应宽度 / 缩小 / 百分比（点击恢复 100%）/ 放大」（`useZoom()`）。`ZoomControl` 仍在编辑器 `Root` 上下文内以使用 `useZoom()`，但通过 `createPortal()` 渲染到 `index.jsx` 状态条中的 `dsh-simple-office-zoom-slot`（`zoomPortalTarget` 传入）；不要放回编辑器右下角的绝对定位浮层。首次打开且没有保存记录时，读取默认适应宽度的比例并调用 `setZoom()` 固定，退出 fit 模式，因此拖动侧栏或窗口不会自动重排；点「适应宽度」时先 `fitToWidth()` 计算当前宽度的比例，再立即 `setZoom()` 固定。缩放比例按文档保存在 `localStorage`（`dsh-simple-office:zoom:v1:`），自动加载或刷新后优先恢复保存值；恢复后的用户缩放（包括编辑器 Viewport 的键盘快捷键）也会持续写入。写入在初始恢复完成后再启用，避免把初始自动适应比例覆盖掉已有记录。
- 文档位置：编辑器 Viewport 的 `.docx-editor__scroll-container` 的 `scrollTop` / `scrollLeft` 按同一文档键保存在 `localStorage`（`dsh-simple-office:scroll:v1:`）。滚动监听以 160ms 节流写入；编辑器卸载、页面关闭/刷新前也会更新；重新加载时等页面绘制稳定后恢复，并把偏移限制在当前可滚动范围内。没有记录时从顶部开始。
- 状态条：编辑器上方是插件自己的状态条（Saved / Unsaved changes / Saving…），右侧为缩放控件和保存图标按钮。重新加载文档不再在状态条重复放置按钮，改由宿主预览菜单的刷新入口，以及外部修改提示/加载失败状态中的 `reloadDocument()` 触发（从磁盘重新读取并丢弃未保存修改）；保存写入文件。在插件区域内按 `Ctrl+S` / `Cmd+S` 会在捕获阶段触发保存并阻止浏览器自带保存对话框。保存不会自动发生。
- 脏状态：Root 的 `onChange` 中带 `source`（`load`、`refresh`、`recovery`）的事件是加载替换，不算本地编辑；其他变更把文档标记为未保存。`beforeunload` 在未保存时触发浏览器的离开确认。
- 保存入口（Host）：DSH 的 `workspaceFiles` Remote 只有 `read`、`readBytes`、`stat`、`list`、`search`、`changes`，没有写入方法。Host 侧 `index.js` 注册 owner-authenticated 的 Connection 路由 `POST /api/simple-office/save`，Client 以同源相对路径 `api/simple-office/save` 调用：
  - query：`sessionId`（资源地址所属 Session）、`path`（地址中的绝对路径）、`expectedVersion`（上次读取或保存的文件版本）；插件当前不保存远程执行主机上的文件，客户端在资源地址带 `hostId` 时直接提示不支持，Host 路由也会拒绝显式传入的 `hostId`；
  - body：`editor.save()` 返回的 DOCX 原始字节（`application/octet-stream`），不经过 base64；路由以 `streaming` 方式读取，上限 64 MiB；
  - Host 校验必填参数、`.docx` 后缀、Session 是否活跃，调用 `ctx.sandboxPolicy.resolve({ session })`，用 `ctx.fs.lstat` 确认目标是已存在的普通文件，检查 ZIP 魔数 `PK`，再调用 `ctx.fs.writeBytes(target, bytes, { kind: 'replaceIfVersion', version: expectedVersion }, signal, policy)`；底层在策略内以临时文件原子替换并校验版本；
  - 成功返回 `{ ok: true, version }`；失败返回 `stale` (409)、`sandbox` / `permission` (403)、`not-found` (404)、`invalid` (400) 或 `failed` (500)，响应带 `cache-control: no-store`；
  - 只允许保存已存在的 `.docx`，不创建新文件；不写 `.bak` 备份。
- DSH 自动刷新与冲突：
  - DSH 文档预览在文件变化且自动刷新开启时会重置内容并递增 `revision`。插件在 `view.phase === 'ready'` 时检查：保存中则记录 pending revision；有未保存修改则不替换编辑器，而是显示冲突条：**重新加载（丢弃修改）** 与 **保留我的修改**。
  - 选“保留我的修改”时，用 `workspaceFiles.stat(sessionId, { path, hostId? }, signal)` 读取当前外部版本并调用 `content.loaded(version)` 结束这次刷新，同时把该版本记为下次保存的 `expectedVersion`；本地编辑保留，下次保存在文件再次变化时才会 stale。
  - 选“重新加载（丢弃修改）”时，清除本地修改、卸载编辑器并调用 `content.reload()` 重新读取。
  - 保存成功后调用 `content.loaded(newVersion)`。如果保存期间内容 `revision` 已经增加（例如本次写入触发了 watch），这会结算新的 revision，避免把自身写入当成外部更新。保存返回 `stale` 时也会进入冲突条。
  - 保存开始前记录 `getDocumentHandle()`，成功后比较编辑器的 `loadId` / `revision`；用户在保存期间继续编辑时仍保持未保存状态，下一次保存才包含这些修改。
  - 头部“Reload”按钮触发的 revision 同样会被当作外部变化：有未保存修改时进入冲突条，不会静默丢弃编辑。
- 已知限制（本阶段）：
  - 切换文档查看器或关闭右侧栏标签会卸载编辑器，未保存修改会丢失且不会弹出确认；目前只有页面关闭/刷新（`beforeunload`）和文件外部变化有保护。关闭标签前的确认留待后续处理。
  - 不做自动保存、版本历史或备份；保存保真度受 DOCX Editor 和字体重排限制。
  - 编辑器工具栏在窄侧栏中的折叠/溢出表现还需要在真实页面确认。
  - 编辑器初始使用 `fonts=[]`，默认只有用户手动注册的 `.ttf` / `.otf` 才进入字体配置；字体 shaping 已接入 HarfBuzz，但只注册了部分字重/样式时，粗体、斜体或其他字重仍可能与 Word 的显示不同。
  - 保存路由只支持本地执行主机；远程执行主机上的文件即使能通过 `workspaceFiles` 读取，保存也会明确提示不支持，不会写入本机同名路径。
  - 缩放和滚动位置只保存在当前浏览器的 `localStorage` 中，按文档的 host 和路径区分；不跨浏览器或设备同步。文档内容大幅变化时，恢复的滚动位置可能只是近似位置。
- 验证重点：编辑保存后重新打开、缩放与滚动位置在自动加载/刷新后的恢复、缩放控件在状态条中的布局、刷新后导入字体恢复与删除、删除字体后快捷字体列表清理、重复导入拒绝、字体切换后的实际渲染、字体菜单/字体管理关闭后的选区保持、含图片/表格/分页/中文的文档、只读策略拒绝、外部修改后的 stale、保存期间继续编辑、切换查看器前保存、侧栏宽度变化时快捷图标的动态收纳/展开与展开偏好、插入菜单悬停展开和子菜单切换。

### 4.1 本机字体导入与管理（补充，已实现）

- 菜单位置：字体下拉菜单底部的 **字体管理...** 打开字体管理对话框。对话框只列出通过本插件导入的字体（包括此前保存在当前浏览器的导入字体），显示首选族名和同一族的 face 数量，每项提供 **删除**；底部提供 **关闭** 与 **导入字体**。导入按钮触发对话框内隐藏的 `<input type="file" multiple>`，由系统文件选择框一次选择多个 `.ttf` / `.otf` 文件，选中后直接处理，不增加确认弹窗。`accept` 属性被移除：Android 文件提供方常把同一类字体标记成不同的 MIME 类型，按 MIME 过滤会只显示部分文件；扩展名和字体内容改由插件校验。启动恢复期间若列表为空，对话框显示“正在读取已保存的字体…”。
- 导入反馈：每次导入结束后在对话框内显示结果；成功列出已导入字体名，失败列出文件名和原因，不再使用浏览器 `alert`。重复导入（已导入的同一 face，或系统/文档中已存在的字体族）也会在失败列表中显示原因并跳过。已成功导入的文件即使同一批中有失败也会保留。导入成功后同时把字体源写入 IndexedDB；如果写入失败，会在同一结果区追加未保存警告，但已导入字体仍可在当前编辑器使用。启动恢复期间禁用导入和删除，避免恢复与用户操作产生竞态。导入期间禁用导入、删除和关闭操作；没有进行导入时可用 Escape 或点击遮罩关闭。重新打开对话框会清空上一次的结果提示。
- 读取流程：
  1. `src/client/font-file.js` 的 `readTrueTypeMetadata()` 读取 SFNT 目录的 `name`、`OS/2`、`head` 表，提取首选字体族名、全部本地化族名、字重和斜体标记；拒绝 `.ttc`、非字体和截断文件。首选族名优先取 Windows/Unicode 中文语言（languageID 低 10 位为 0x04）的 family 名，其次取含汉字的名称，最后才按得分排序；返回值中的 `families` 也把首选名放在第一位。使用 nameID 1 是为了像 Word 一样把 "Noto Sans SC Thin" 等独立字重列成单独的字体族，而不是把整个字重家族折叠成一个下拉项。
  2. 用 `@docx-editor.dev/core/editor` 的 `createFontSource(bytes, { family, weight, style }, { maxFontBytes: 64 MiB })` 只为首选族名创建一个带字节和哈希的 `FontSource`；其余本地化名称作为隐藏别名保存在该注册项中。文件读取前也会拒绝大于 64 MiB 的字体；该上限与传给 Root 的 `fontShaping.maxFontBytes` 一致。这样 `FangSong_GB2312` / `仿宋_GB2312` 等中英双名只显示和注册中文名，避免字体列表出现重复项。
  3. `mergeFontRegistrations()` 按首选 `family + weight + style` 合并注册项，后选的文件替换同 face 的旧来源并同时替换其别名；不同字重/样式可同时存在。`deriveFontRegistry()` 从注册项派生管理列表的 `managerFonts`（含 face 数量）、下拉列表用的 `registeredFamilies`、以及隐藏别名的替换规则 `substitutions`。如果某个别名恰好也是另一个已导入字体的首选名，该别名会被忽略，不会覆盖真正的首选字体。
  4. 每个隐藏别名都映射为 `{ from: { family: alias, weight, style }, to: { family: preferred, weight, style }, match: 'metric' }`，随 `{ sources, supportedFamilies, substitutions }` 作为 `FontConfigurationFragment` 传给 `DocxEditor.Root` 的 `fonts` prop。文档仍写英文名时，引擎按替换规则解析到已导入的中文名字体。`fonts` 引用变化时 Root 在原位替换字体配置（`setFonts`），引用该字体的文字和字体下拉列表随之更新。
  5. `DocxEditorBody` 用 `useState` 保存注册项，并维护字体管理对话框的开关、导入中状态、导入结果和字体存储的加载状态。`FontSelect` 把全部 `registeredFamilies` 放在候选列表最前并去重，同时过滤隐藏别名；还读取 `useEditorSnapshot().fontSubstitutions`，从常用字体和引擎字体候选中过滤引擎报告为缺失的字体（已注册的导入字体始终保留）。删除字体后，即使文档仍引用该字体、引擎的 `getAvailableFonts()` 仍把它作为 document font 列出，快捷字体列表也不会再显示它。当前字体若是某个别名，触发器标签会显示对应的首选名。不足 40 项时再用常用字体和引擎字体补足。
- 重复导入检查：每个文件读取字体元数据后、创建 `FontSource` 前，用首选族名和全部别名构造候选名集合。已导入检查比较现有注册项的 `family + weight + style`（包括别名），同一 face 已导入（含同一批中前面已接受的文件）就拒绝并提示 `alreadyImported`；同族但不同字重/样式仍允许补充。系统字体检查在字体族尚未导入时，把候选名与引擎 `snapshot().installedFontFamilies`、`editor.getDocumentFonts()` 比较，并排除 `snapshot().fontSubstitutions` 中报告为缺失的字体；命中则拒绝并提示 `alreadyInstalled`。仅作为引擎标准候选名称、但没有安装或嵌入的字体不视为系统字体，仍允许导入以便在设备上补齐。被拒绝的文件不创建 `FontSource`、不写 IndexedDB、不进入字体管理列表。
- 持久化：每个成功导入的 face 都会在 `src/client/font-store.js` 中生成记录，字段为 `id`（规范化 family + weight + style）、`family`、`familyKey`、`weight`、`style`、`aliases`、`fileName`、`order` 和源字节副本，写入 IndexedDB 数据库 `dsh-simple-office-fonts` 的 `fontFiles` 对象仓库；`id` 作主键，同一 face 重新导入会覆盖旧记录，`familyKey` 索引用于按首选族名删除。每次打开编辑器时，`DocxEditorBody` 调用 `loadStoredFontFiles()` 按 `order` 读取记录，用记录中的族名、字重、样式和别名重新调用 `createFontSource()`，再与当前内存注册合并；当前会话的新导入优先，避免异步恢复覆盖。损坏或无法重建的记录会被清理。IndexedDB 不可用、配额不足或事务失败时，仍保留当前内存注册，并在导入对话框显示未保存警告。Root 的 `fonts` 引用变化会调用 `editor.setFonts()`；此外 `DocxEditorBody` 在编辑器 `onReady` 后再次调用 `setFonts()`，确保文档打开过程不会丢掉挂载早期恢复的字体配置；字体加载失败通过 `onFontError` 记录到控制台。持久化范围仅当前浏览器源，不跨浏览器、设备或源同步；字体字节不会进入 `localStorage`、DOCX、系统或网络。
- 删除字体时按首选族名移除该族的全部 face 及其别名/替换规则，同时按 `familyKey` 删除 IndexedDB 中的对应记录；不写入 `localStorage`、DOCX 或系统。刷新页面、重新打开文档或切换查看器后不会恢复已删除字体。
- 该功能只把字体文件交给 DOCX Editor 的字体系统，不负责字体授权；用户需确保所选字体允许在本机使用。项目仍不随包分发字体。
- HarfBuzz 加载链：构建脚本把 `dist-TAILTLUC.js` 单独编成 `client.harfbuzz.js`；因为源码含顶层 await，chunk 的 factory 是 `async`，由 DSH 的模块加载器异步执行并返回 module namespace。构建还把源码中的 `import.meta.url` 改写为安全的浏览器基准，并把 `harfbuzz.wasm` 作为 data URL 嵌入，因此无需新增 Host 路由。`client.docx.js` 工厂开头注入 `require.async` 包装器，引擎的字体初始化在第一次实际需要时加载该 chunk。

## 5. 阶段三：选区 → AI 对话框 → 回填输入框（已实现）

选区读取使用 DOCX Editor 的 Editor facade，不依赖 DOM 选区：

- 在 `DocxEditor.Root` 内放一个不渲染界面的 `SelectionWatcher`，通过 `useDocxEditor()` + `useEditorEvent('selectionChange')` 把每次选区变化交给主组件。
- 主组件用 `getSelectionRange()` 判断是否折叠，用 `query({ type: 'selectedText' })` 取原文，用 `getCaretRect()` 取选区光标端的矩形（反向选区时为选区起点）；空选区、折叠选区或读取失败会清除发布。
- 发布内容只包含轻量信息：当前 Session、文件路径/文件名、组件 owner id、client 坐标、固定选区的 retain/release 闭包以及一个 `prepare` 闭包。owner id 防止旧标签页的清理误删新选区。拖动选区时不会反复调用 `getParagraphs()` 或构建整份文档投影。
- 标签页隐藏、view/editor 不可用、组件卸载或用户滚动时清除选区；新的 `selectionChange` 会再次发布。
- 用户确认加入时，`prepare` 才读取 `getParagraphs()` 并调用 `buildSelectionReference()`。选区超过 8000 个 UTF-16 单元时，`text` 与 `ranges` 只覆盖前 8000 个单元（不切半代理对），并写入 `truncated`、`full_length`；截断信息只在 JSON 中，不另加说明。

交互：

1. 有有效选区且文档所在 Session 的输入操作（`inputActions`）已就绪时，`shell.overlay` 槽中的根级组件在选区光标端（`getCaretRect` 右下角；反向选区时是选区起点）显示 **AI编辑** 悬浮按钮（白底浅灰描边、小圆角、黑色文字，前面带 Fluent AI 图标）。文档打开但所在 Session 尚无可用的输入操作时按钮不显示；操作就绪或输入框随后出现时，按钮随 store 更新出现。
2. 点击按钮打开对话框；按钮在 pointerdown/mousedown 阻止鼠标按下造成的编辑器失焦，选区快照存进对话框状态。打开时调用编辑器的 `retainSelection()` 固定当前选区，关闭/确认时用对应的 `releaseSelection(pin)` 释放；这样意见框获得焦点后，文档中仍保留选区的可视高亮，用户能看到自己选了什么。
3. 对话框标题为 **AI编辑**，通过 `useDocumentPortal()` 渲染；标题左侧是同套 Fluent `chat_sparkle` 徽标，右上角是 Fluent dismiss 图标。正文只保留无标签意见 textarea（占位提示「说说你想怎么修改」）、错误提示，以及 **取消 / 确定** 两个按钮；底部左侧用灰色小字显示「Enter 确定 · Shift+Enter 换行」。不再显示来源路径、选区预览、「是否引用」选项或「立即发送」按钮。支持 Escape、点击遮罩、Tab 焦点循环；取消时恢复原焦点，确认成功后不抢回输入框焦点。
4. 意见为空时 **确定** 禁用；Enter 等价于点击确定，Shift+Enter 由 textarea 插入换行。`isConfirmEnter()` 负责排除 Shift/Ctrl/Alt/Meta 和 IME 组合中的 Enter。点击或按 Enter 时调用对话框持有的 `prepare` 生成选区 payload；失败则在对话框显示错误并保留输入。`composeSelectionQuote()` 把意见加入 payload 并生成 `summary`，随后 `insertQuote` 一次写入原子引用块，**不调用 `submit()`**。不再有「是否引用」checkbox 或对应的 `localStorage` 记忆。
5. 每次加入都会自动引用当前文档：引用块原文包含文件引用行、`path`、`file_id` 和选区信息，不另外插入可见的 DSH 文件引用芯片。`file_id` 在每个打开实例中生成一次，同一实例的多个选区共用；`file_version` 取最近读取/保存的 DSH 文件版本，`dirty` 标记该选区是否基于未保存的本地修改。

组合输入框与发送格式：

- 文档正文所在的 `sidebar.right.tab.document` 是 session 槽位，直接从标准 props 读取该 Session 的 `inputActions`（并用 `useInput` 确认输入状态可用），在文档挂载期间登记到共享 store。不要改回挂在 `conversation.composer.dock` 的桥接组件：DSH 在“新会话”的 hero 形态输入框中不渲染该 dock，而用户仍可从工作区文件树打开并编辑文档，导致选区存在但 **AI编辑** 不显示。同一 Session 可以同时打开多个文档标签/窗格，因此 store 对 `inputActions` 做引用计数，全部文档卸载后才移除 action；绑定被替换后旧文档释放时不能误删新 action。根级 overlay 仍按选区所属 Session 取 action。
- 选区数据由 `buildSelectionReference()` 生成；`formatSelectionQuote(payload, label)` 再组装成引用块原文：
  - 第一行是 `@绝对路径`（有空格时 `@"..."`）；空一行后写 `[文档选区]`（英文界面为 `[Document selection]`）和格式化 JSON。
  - JSON 字段：`format`、`type`、`path`、`file_id`、`file_version`（可用时）、`source`、`timestamp`、`dirty`、`truncated`、`context_before`、`context_after`、`text`、`comment`；正文映射校验通过时再写 `rangeId`、`ranges`、`paragraphs`、`coordinate`，截断时写 `full_length`。
  - `ranges` 是 UTF-16 半开区间 `[begin,end)`；投影是 `editor.getParagraphs()` 的正文段落按文档顺序用单个 LF 拼接，包含表格单元格内段落。`paragraphs` 带 `block_id`、`flattened_index` 和段内 UTF-16 `start`/`end`。接收方必须按 UTF-16 截取（例如 JS slice）；Python 字符串按 Unicode 码点索引，有 emoji 时不能直接拿来切偏移。
  - 只有选区 `scope.kind === 'body'` 且 `query({type:'selectedText'})` 与投影切片完全一致时才写全局范围。非正文选区或投影不一致时省略 `ranges`/`rangeId`/`paragraphs`/`coordinate`，保留文本、上下文和文件信息，**不伪造偏移**。`context_before`/`context_after` 各最多 120 个 UTF-16 单元，分别位于起始段和结束段；截断时后文按截断后的结束位置。`full_length` 是原始选区长度。
  - `file_id` 是本次打开实例生成的 UUID/回退标识；`file_version` 是 DSH 文件版本令牌；`dirty` 表示选区可能包含未保存内容。它们只是辅助信息，不是可从文件内部验证的标识。
- `composeSelectionQuote(prepared, meta)` 把用户意见写入 payload 的 `comment`，并生成 `summary`：`label = t('ai.selectionLabel')`、`title = 文件名`、`detail = 选区摘要`、`body = 意见`。因此意见是引用块的一部分，点引用块的 × 会连同意见一起删除；悬停卡片的 `detail` 显示选区摘要、`body` 显示完整意见。
- 发送给 AI 的引用块原文以 `insertQuote(raw, summary)` 写入；不再用 `insertText` 写意见。DSH 的引用序列化会把整段原文变成 Markdown 引用块。
- `appendQuoteToComposer(actions, { text, summary })`：
  1. 插入点前已有内容或存在非折叠选区时，先在选区末尾插入 `\n` 分组，不替换草稿里已选中的文字；
  2. `insertQuote(text, summary)` 写入结构化引用块；
  3. 若 `insertQuote` 被拒绝，降级为纯文本 Markdown 引用块（每行加 `> `）；
  4. 不 `setDraft()`、不提交、不删除已有草稿；`submit()` 不再由插件调用。
- `summary` 的悬停卡片由 DSH 原生 `QuotePreview` 渲染，显示文件名、选区摘要和意见，没有额外的文件图标。插入后要修改意见，需要删除整个引用块后重新添加。
- 发送后的聊天记录：DSH 在发送时只保留引用块的原始 Markdown 文本，输入框使用的 `QuoteSummary` 不会随消息保存，因此默认记录只显示被截断的原始文本。插件注册 `uiConversation.userText` 规则 `simpleOfficeSelection`（order `-100`，早于 DSH 的普通 blockquote 规则）和 `conversation.user.text.node` 渲染器：从 `[文档选区]` 标记及其后的 JSON payload 恢复 `label`、文件名、选区摘要和备注。聊天记录中的每条选区引用内联显示 **文档选区** 和完整备注；备注不截断，按消息宽度换行；悬停卡片显示文件名、选区摘要和完整备注。没有插件 JSON 的普通引用仍由 DSH 原生渲染。解析只接受当前 `simple-office/selection@1` 格式，解析失败时回退到 DSH 原生引用显示。该规则只影响展示，不改变发送给 AI 的引用原文；因为摘要从原文重建，升级前已发送的选区引用刷新页面后也会按新格式显示。
- 插入位置遵循 DSH 的 `insertQuote` 语义：输入框当前光标/选区末尾，而不是插件可指定的草稿最末尾；确认后光标停在本组末尾，因此连续确认会按顺序累积。
- 每次确认成功后清除该 owner 的选区发布，用户可重新选择下一段继续追加；取消时保留选区。
- 输入框尚未就绪或写入失败时在对话框内显示错误，不静默失败。

已知限制：

- AI 按钮只在有有效选区、标签页可见、当前 Session 输入框桥已挂载时出现；滚动编辑器会先隐藏按钮，需要重新选择。
- 选区范围是生成引用时的快照。接收方能否直接按偏移命中，取决于它是否按 `coordinate.projection` 复现正文投影（包含表格单元格段落）；复现不了时应回退到 `text` + `context_before`/`context_after` + `paragraphs`。不包含表格内段落的读取器无法验证表格选区；页眉/页脚、脚注等非正文选区不写全局范围。
- 偏移单位是 UTF-16 码元。Python 等按 Unicode 码点索引的运行时不能直接切片；有 emoji 或代理对时要正确转换，并先用 `text` 验证。
- 悬停卡片使用 DSH 原生 `QuotePreview`，没有截图里单独的文件图标。意见属于原子引用块，删除引用块会连同意见一起删除；插入后要修改意见需删除后重新添加。输入框里的引用块宽度受限，长意见会被截断显示，悬停卡片可显示完整内容。
- `file_id` 是每个打开实例的临时分组标识；`file_version`、`dirty` 只是时效提示，不是文件内可验证的标识。未保存的本地修改在磁盘上不存在，接收 AI 读取旧文件时可能无法理解未保存内容。
- “文档选区”与意见不一定写入整段草稿的最末尾；若输入框当前光标位于草稿中间，新内容会落在该光标/选区末尾。
- 目前仅处理 `.docx` 文档；如果以后支持其他格式，再把选区提取封装成按文档类型分派的适配层。

## 6. 验证方式

- 静态：`npm run check` 校验包清单、本地化 JSON、图标、三个产物的语法、模块注册格式、`client.docx.js` 对 HarfBuzz chunk 的引用、字体存储与恢复标记、缩放/滚动持久化键与滚动容器选择器，以及 HarfBuzz chunk 不含 `import.meta` 或 ESM `export` 语句。
- 冒烟（Client）：`node scripts/smoke.mjs` 在 Node 的 `vm` 中执行 `client.js`，用假上下文调用 `apply`，断言文档编辑器定义、文档正文/输入框桥/浮层槽和发送后引用槽注册、`uiConversation` user-text 规则注册、`remote:workspaceFiles` 注入键、文件地址的绝对路径与 `?host=` 解析，以及 WorkspaceLocation 组装；同时用合成的段落模型验证 `buildSelectionReference` 的正文投影、重复文本上下文、表格内段落、UTF-16/emoji、跨段选区、截断、非正文/不一致回退，`composeSelectionQuote` 把意见写入 payload 与摘要，`parseSelectionQuoteText` 从原始引用文本重建摘要，`isConfirmEnter` 对 Enter/Shift+Enter/IME 的判定，以及 `appendQuoteToComposer` 的原子引用写入、已有草稿分组和拒绝 quote 时的纯文本降级。发送后引用渲染器还会用 React 服务端渲染检查内联摘要与**完整**备注可见、备注不出现省略截断样式、完整路径不出现在内联文本中。视图状态部分用假 `localStorage` 验证缩放与滚动位置的读写、越界值忽略和缺失键回退，并检查文档键包含 host 与路径（相对路径附加 Session）。字体部分用合成的 SFNT 文件验证 `name`/`OS/2`/`head` 元数据读取（字重、斜体、nameID 16 与 1、中英文本地化族名），验证 `mergeFontSources` 的 face 去重/覆盖、字体持久化记录的主键/`order` 字段/字节与别名复制，以及字体切换会向 `ascii`/`hAnsi`/`eastAsia`/`cs` 四个槽写入同一族名；快捷图标部分验证 `computeQuickLayout` 会为溢出切换按钮预留空间、在没有可见历史图标时移除空分隔线，并验证展开偏好的读写；HarfBuzz chunk 会在 vm 中完成真实的异步初始化并返回可用的 `versionString()`，以确认 WASM、`export` 转换和 async factory 能执行。
- 定位数据往返（临时脚本，不提交）：用一份含普通段落、重复句、表格单元格、emoji、空段和跨段内容的临时 DOCX 取出段落文本，调用构建后的 `buildSelectionReference` 生成 payload，再只根据带引用块的消息复现投影并定位；另让独立子代理独立解析同一消息。普通、重复、表格、emoji、跨段均可用偏移直接命中；插入段落后旧偏移失效，但用 `text` + 前后文仍能改到新的 `189–231`；截断在代理对边界不会切半。结果确认命中偏移依赖接收方复现同一投影，复现不了时回退到文本和上下文。
- 字体存储往返（临时脚本，不提交）：用 `fake-indexeddb` 验证保存两个 face 后按 `order` 读取、按首选族名删除、按 ID 清理，以及在无 `indexedDB` 环境下安全返回空列表和失败状态。
- 引擎字体渲染（临时 Node + jsdom 测试，不提交）：用真实 `@docx-editor.dev/core/editor` 打开测试 DOCX，验证文档打开后 `setFonts()` 能加载中文字体源，`surface.setRunProperty('rFonts', ...)` 写入四槽后格式状态与渲染 DOM 的 `font-family` 都改变；选区折叠后用 `surface.setSelection()` 可恢复原范围并再次成功写入；删除字体源后，仍被文档引用的字体保留在 `getAvailableFonts()`/`getDocumentFonts()` 中，但会出现在 `snapshot().fontSubstitutions` 中，供快捷字体列表过滤。
- 菜单与字体菜单交互（临时 jsdom 测试，不提交）：渲染 `MinimalMenubar`（模拟引擎），验证打开字体菜单前保存选区、应用字体前恢复、引擎报告的缺失字体从快捷字体列表过滤、悬停“插入/表格/图表”自动展开且父列表保持、点击子菜单不会误关顶层菜单，以及快捷图标展开偏好跨重挂载保持。
- 冒烟（Host）：`node scripts/smoke-host.mjs` 用假 Session、文件系统和策略调用保存路由，覆盖成功写入、`stale`、只读拒绝、非 `.docx`、目录目标、缺失 Session、无效 DOCX 字节和远程主机拒绝。
- 实机：安装到 DSH profile 后，确认插件激活、`documentPreviews` 与槽位挂载成功（在页面已连接时用 `cordis_inspect`）。阶段一的右侧栏预览和阶段二的编辑/保存已在真实页面验证；缩放/滚动位置在自动加载与刷新后的恢复、缩放控件在状态条中的布局、阶段三的选区、AI 对话框、输入框回填、发送后聊天记录中的摘要展示和冲突提示、HarfBuzz async chunk 的浏览器加载与字体注册/切换、刷新后从 IndexedDB 恢复导入字体并在管理列表删除、删除字体后快捷字体列表清理、重复导入拒绝、字体切换后的实际渲染、字体菜单/字体管理关闭后的选区恢复、存储失败警告仍需在真实页面验证；本次的悬停子菜单、图片插入、动态快捷图标和展开偏好持久化也需刷新后实机确认。没有浏览器控制时报告该限制，不启动替代浏览器。
