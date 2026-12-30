# dsh-simple-office 项目约定

## 基本信息

- 这是一个 DSH Client 插件：在右侧栏打开、编辑和保存 `.docx`，并把文档选区与修改意见一起加入输入框。包名 `dsh-simple-office`，作者字段 `deeroad`。
- 界面跟随 DSH 的主题（明暗模式）和界面语言；中英文文案在 `src/client/strings.js` 中成对维护。

## 版本与提交

- 不要自动修改 `package.json` 的 `version`；只有用户明确要求升级版本时才改。
- 完成一个阶段性改动后检查 diff 并执行 `git commit`，只提交本阶段相关文件。
- 默认只在本地使用 git：正常开发只做本地 `git commit`，不要自动 `git push`、同步 GitHub 或修改远端。只有用户明确要求推送到 GitHub 时才推送，且一次明确请求只推送一次；后续提交继续保持本地，除非用户再次明确要求推送。
- `client.js`、`client.docx.js` 和 `client.harfbuzz.js` 是必须提交的构建产物。不要手工修改它们；改完源文件后运行构建。
- 不要提交本地测试用 DOCX（`.gitignore` 已忽略 `/test*.docx`、`/*-test.docx`、`*.test.docx`）。

## 开发网络与构建环境

- 在这台机器上 `/sdcard` 挂载为 noexec，esbuild 的可执行文件需要放在 `$HOME/.cache/dsh-simple-office-build/esbuild`，并在运行构建或生成许可清单时设置：
  `ESBUILD_BINARY_PATH=$HOME/.cache/dsh-simple-office-build/esbuild`
- 在这个环境安装依赖使用 `npm install --no-bin-links --ignore-scripts --no-audit --no-fund`，不要安装或探测 bwrap/Landlock 沙箱。
- 不要直接 `require` DSH 内部包进客户端产物；浏览器代码只通过 DSH 提供的槽位、服务和 Host 模块表交互。

## 验证流程

- 改动源码后至少运行：`npm run build`、`npm run check`、`npm run smoke`。不要只检查源码而跳过构建产物检查。
- 涉及 DOCX Editor 或其他打包依赖、第三方图标许可时，运行 `npm run notices`，同步更新 `THIRD_PARTY_NOTICES.md`。
- `README.md` 是项目功能的入口清单：**每次新增、修改或移除功能，都必须在同一次改动中同步更新 `README.md`**；交互、数据协议或已知限制变化时同时更新 `docs/DESIGN.md`，中英文界面文案保持同步。
- 改完插件后重新把它应用到当前 DSH profile，并明确告诉用户需要刷新 DSH 页面才能看到 UI 变化。没有浏览器控制时，不要声称已做视觉验证；单元测试和模拟只代表逻辑验证。

## 关键实现约束

- 选区 AI 引用的数据协议见 `docs/DESIGN.md` 第 5 节。正文偏移是 UTF-16 码元；投影按编辑器段落顺序用单个 LF 拼接，包含表格单元格内段落。复现不了投影或选区不在正文时，省略全局范围，保留文本、上下文和文件信息作为回退，不能伪造偏移。**AI 编辑** 所需的 `inputActions` 必须从文档 `sidebar.right.tab.document` 的 session 标准 props 获取并在文档挂载期间引用计数登记；不要挂到 `conversation.composer.dock`，因为 DSH 的 New Session hero 输入框不渲染它，从工作区直接打开文档时会导致选区存在但按钮不出现。
- 用户意见同时写入引用 payload 的 `comment` 和引用摘要的 `body`，与引用块是一个原子单元；点引用块上的删除按钮时要连意见一起删除。
- 对话框的 Enter / Shift+Enter 行为由 `isConfirmEnter()` 统一判定，需排除输入法组合状态；对话框按钮与图标沿用 Fluent UI System Icons（MIT），不要引入 Word 专有图标素材。
- 修改 `buildSelectionReference`、`formatSelectionQuote`、`composeSelectionQuote`、`isConfirmEnter` 或 `appendQuoteToComposer` 时，同步更新 `scripts/smoke.mjs` 和外部模拟测试。
- 字体导入通过 `src/client/font-file.js` 读取 `.ttf` / `.otf` 元数据（包含所有 Windows/Unicode 本地化 family 名），只为首选族名（有中文名时优先中文）创建一个 `FontSource`，其他本地化名作为隐藏别名并由 `deriveFontRegistry()` 转成 metric substitutions；不要同时显示中英双名，也不要为每个别名重复注册。字体下拉底部的 **字体管理...** 打开只列用户导入字体的管理对话框，必须列出当前浏览器已保存的导入字体，支持导入和删除；导入成功/失败必须在对话框内提示，不要用 `window.alert`。导入前必须检查重复：同一 `family + weight + style` 已导入（含同一批中前面已接受的文件），或字体族尚未导入但已在 `installedFontFamilies`/`getDocumentFonts()` 中且不在 `fontSubstitutions` 中（系统/文档已有字体），要拒绝并在结果列表中提示原因；同族不同字重/样式仍允许补充。切换字体必须同时写入 `rFonts` 的 `ascii`/`hAnsi`/`eastAsia`/`cs` 四个槽（当前通过 `editor.surface.setRunProperty`，不可用或被拒绝时回退 `font.setValue`）。打开字体下拉或字体管理对话框前要保存 `surface.state()` 的文本/单元格选区，应用字体或关闭对话框后恢复并让编辑器重新聚焦，避免点击菜单或导入字体丢失选区。快捷字体列表必须过滤 `snapshot.fontSubstitutions` 中引擎报告为缺失的字体，删除字体后不能继续列出；已注册的导入字体始终保留在管理列表。不要只写拉丁槽，也不要用 CSS 伪造字体列表或把用户字体嵌入 DOCX。字体源只允许通过 `src/client/font-store.js` 保存在当前浏览器源的 IndexedDB（数据库 `dsh-simple-office-fonts`，对象仓库 `fontFiles`）；启动时要恢复已保存字体，并在编辑器 `onReady` 后再次调用 `setFonts`，避免文档打开重置挂载早期恢复的配置；删除字体时要按 `familyKey` 同步清理存储记录，导入时保存失败要在对话框提示；不要写入 `localStorage`、DOCX、系统或远端，也不跨浏览器、设备或源同步。升级 `@docx-editor.dev/core` 时先验证 `surface.setRunProperty` 仍可用。
- 顶部菜单保留 **菜单** 按钮，下拉只放 **插入** 多级菜单；插入项必须来自 DOCX Editor 真实支持的插入命令。引擎没有任意形状插入命令，不要伪造形状入口。有子菜单的项在鼠标悬停时自动展开：插入项在同一菜单内展开，表格/图表/页码/分页与分节用 Portal 固定定位的侧边子菜单，父级列表保持可见；点击仍可打开，触屏可用，不要退回“点击后整页替换 + 返回”的逐级导航。顶层 Dropdown 的外部点击判断必须包含 Portal 子菜单（`MenuPortalContext`），否则点击子菜单会误关菜单。快捷图标条按容器宽度动态收纳：字体/字号保持固定，其余图标超出后收进 `...`；点击 `...` 在快捷区下方换行展开隐藏图标并切换为收起图标，不要用固定 `@container` 隐藏图标，也不要改回弹出“更多”下拉列表。展开偏好保存在 `localStorage`（`dsh-simple-office:quick-expanded:v1`），宽度足够时保留偏好。图标按钮使用 Fluent UI System Icons。
- HarfBuzz 模块不能用同步 CJS 或 stub 代替：构建将它编成 `client.harfbuzz.js` 异步 factory，编辑器通过包装层注入的 `require.async("./client.harfbuzz.js")` 加载；`client.docx.js` 内的调用点由 `scripts/build-config.mjs` 改写。升级 `@docx-editor.dev/core` 时先重新验证这条加载链和 HarfBuzz 版本检查。
- 选区引用格式在 payload 中带 `format` 版本；不兼容地改动字段或偏移约定时，要提升该格式版本并同步更新文档与测试。
- DSH 发送消息时只保留引用原文，输入框的 `QuoteSummary` 不会随消息保存；聊天记录中的选区摘要由 `simpleOfficeSelection` user-text 规则加 `conversation.user.text.node` 渲染器从 `[marker]` 和 JSON 重建。修改 `formatSelectionQuote` 或 payload 字段时，要同步更新解析、渲染、`scripts/smoke.mjs` 和 `docs/DESIGN.md`。
- DSH 0.4 起 `workspaceFiles` 的调用参数为 `(sessionId, { path, hostId? }, …)`，关联服务注入键为 `remote:workspaceFiles`；读取与 `stat` 必须传 WorkspaceLocation。保存路由只支持本地文件系统，带 `hostId` 的远程文件要明确拒绝，不能退回成本地同名路径。
- 缩放比例和文档滚动位置按文档的 host + 路径保存在当前浏览器 `localStorage`（`dsh-simple-office:zoom:v1:` / `dsh-simple-office:scroll:v1:`）；快捷图标展开偏好全局保存在 `dsh-simple-office:quick-expanded:v1`。缩放控件位于状态条保存按钮左侧，通过 Portal 渲染到状态条槽位，不要放回编辑器右下角。首次打开仍固定自动适应宽度；初始恢复完成后才启用缩放写入，避免覆盖已保存值。滚动恢复要等页面渲染后执行，并在卸载、`pagehide` 和 `beforeunload` 前保存；视图状态不能触发文档 dirty 或保存，也不能写进 DOCX。

## 文档入口

- 功能、安装与已知限制：`README.md`
- 架构、数据协议与验证方式：`docs/DESIGN.md`
- 自动化检查：`scripts/check.mjs`、`scripts/smoke.mjs`、`scripts/smoke-host.mjs`
