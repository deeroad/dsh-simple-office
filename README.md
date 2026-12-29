# dsh-simple-office

DeepSeek Harness 的 Word 文档插件：在右侧栏打开、编辑、保存 `.docx`，并把文档选区与修改意见作为可定位的引用加入 AI 输入框。

> 维护约定：功能新增、修改或移除时，必须同步更新本文件；架构、选区协议与实现细节见 [docs/DESIGN.md](docs/DESIGN.md)。

## 技术栈

- **DSH Client 插件**：使用 `documentPreviews`、`sidebar.right.tab.document`、`shell.overlay`、`conversation.composer.dock` 等扩展点；界面跟随 DSH 的明暗主题和语言。当前要求 `engines.dsh: ^0.4.0-rc.1`。
- **DOCX 引擎**：EigenPal [DOCX Editor](https://github.com/eigenpal/docx-editor) `@docx-editor.dev/core`、`react`、`i18n` 2.46.0（Apache-2.0），负责解析、分页渲染、编辑命令和保存；未使用 Pro 包。
- **字体 shaping**：需要字体时按需加载同包内的 HarfBuzz 15.0.0 WASM；`client.harfbuzz.js` 是带顶层 await 的异步 chunk，由 DOCX Editor 的字体加载路径触发，不在打开文档时预先加载。
- **文件读写**：用 DSH `workspaceFiles.readBytes(sessionId, { path, hostId? }, …)` 读取文件字节；用插件自己的 Host 路由 `POST /api/simple-office/save` 保存，并校验 Session、文件版本、`.docx` 类型与沙箱策略。保存路由目前只支持本地文件系统。
- **构建**：esbuild 0.28.2。`client.js` 是插件入口，`client.docx.js` 是按需加载的编辑器 chunk，`client.harfbuzz.js` 是字体 shaping chunk；React 由 DSH 宿主提供，不重复打包。
- **图标**：Microsoft Fluent UI System Icons 1.1.348（MIT）；菜单栏、AI 触发按钮和 AI 对话框统一使用。
- **测试**：Node.js 22+；静态检查、Client 冒烟、Host 冒烟分别由 `scripts/check.mjs`、`scripts/smoke.mjs`、`scripts/smoke-host.mjs` 执行。

## 核心功能

### 打开与编辑

- 从对话交付卡片、文件链接或文件树打开 `.docx`，右侧栏默认使用 **Simple Office** 渲染器；DSH 自带的 **Office** 预览仍可在文档查看器下拉菜单中切换。
- 固定为编辑模式，不显示“编辑 / 建议 / 查看”切换。顶部菜单栏提供精简的 Word 风格操作：撤销/重做、格式刷、清除格式、字体、字号、加粗、底纹颜色、字体颜色和“更多”命令。
- **菜单 → 字体管理...** 打开字体管理对话框，点击 **导入字体** 可一次选择多个 `.ttf` / `.otf` 文件。对话框只列出用户导入的字体，每项可以删除；导入成功时显示字体名，失败时列出文件名和原因。文件选择器不再用 `accept` 限制 MIME（Android 文件提供方常把字体标记成不同类型，会漏掉文件），选中后由插件校验扩展名和内容。
- 导入时读取字体的族、本地化别名、字重和斜体信息，每个字体验证通过后加入字体下拉列表顶部。为避免重复，每个字体只显示一个首选名称，有中文本地化名称时优先显示中文；例如 `FangSong_GB2312` 显示为 `仿宋_GB2312`，英文和其他本地化名称保留为隐藏替换别名，旧文档引用这些别名时仍会解析到同一字体。字体注册不持久化、不嵌入 DOCX，也不会安装到系统；刷新或重新打开编辑器后需要重新导入。
- 切换字体时同时写入拉丁、东亚和复杂文本字体槽，选中文文本后切换字体也会实际应用（不再只改变西文字符的字体）。
- 底纹颜色和字体颜色会记住最后一次选择；右下角提供缩放控制，缩放比例按文档保存在当前浏览器的 `localStorage` 中，自动加载和刷新页面后会恢复；首次打开时按当前宽度固定初始比例。文档的滚动位置也会记住并在刷新后恢复。
- 保存状态条显示已保存/未保存/保存中；有加载失败、编辑器异常和保存失败状态及重试入口。

### 保存与冲突

- 显式保存：点击 **保存** 或按 `Ctrl+S` / `Cmd+S`；不会自动保存。
- 保存采用版本保护；文件在打开或上次保存后被改动时返回冲突，不会静默覆盖。
- 外部修改与本地未保存内容同时存在时，提供 **重新加载（丢弃修改）** 和 **保留我的修改** 两种选择。
- 页面关闭/刷新时拦截未保存修改；保存不保留 `.bak` 备份。

### AI 选区引用

- 在编辑器中选中文字，点击浮出的 **AI编辑** 按钮，在对话框填写意见。对话框只保留意见输入框、**取消 / 确定** 按钮和底部灰色快捷键提示；`Enter` 等价于 **确定**，`Shift+Enter` 换行。标题与按钮使用与菜单栏一致的 Fluent 图标。
- 打开对话框和输入意见期间保持选区高亮。每次确认都会把当前文档作为引用，不再显示/保存“是否引用”选项，也没有“立即发送”按钮；多次确认可累积多个选区。
- 每次确认插入一个原子引用块：行内显示 **文档选区** 和修改意见；意见同时写入引用摘要和 payload 的 `comment` 字段，删除引用块会一并删除意见。悬停可见文件名、选区摘要和完整意见；插入后要改意见需删除后重新添加。
- 发送后的聊天记录仍以 **文档选区** 加完整备注的形式内联显示引用；备注不会截断，按消息宽度换行，鼠标悬停可查看文件名、选区摘要和完整备注。该摘要从引用原文中的 JSON 重建，因此刷新页面后历史引用也会按此格式显示，且不改变发给 AI 的原始引用内容。
- 引用内容默认带 `@绝对路径` 和结构化 JSON（当前格式 `simple-office/selection@1`），包含路径、`file_id`、`file_version`、范围、段落坐标、上下文、选区文本和 `comment`。同时不再插入单独的 DSH 文件引用芯片。
- 选区定位优先使用 UTF-16 偏移和正文段落投影（正文段落按顺序用单个 LF 拼接，包含表格单元格内段落）；投影无法复现或选区不在正文时，省略全局范围，改用选区文本与上下文定位，不伪造偏移。超过 8000 个 UTF-16 单元时截断并标记 `truncated` / `full_length`。
- AI 定位所需的完整字段、投影定义和回退规则见 [docs/DESIGN.md](docs/DESIGN.md) 第 5 节。

## 安装

本插件是标准 DSH bundle：

```sh
dsh plugin --profile web add <path-to-this-checkout>
```

也可以在 DSH 的 **插件 > 添加插件** 中添加目录。重新构建或修改源码后，需要重新应用插件并刷新 DSH 页面。

## 使用

1. 在 DSH 中启用 **Simple Office**。
2. 打开一个 `.docx`；默认在右侧栏打开，也可以切换到 DSH 自带的只读 **Office** 查看器。
3. 需要额外字体时，点击 **菜单 → 字体管理...**，在对话框中点击 **导入字体** 选择本机 `.ttf` / `.otf` 文件；导入后从字体下拉列表选择并应用，也可以在同一对话框中删除字体。
4. 编辑后用 **保存** 或 `Ctrl+S` / `Cmd+S` 写回文件。
5. 出现外部修改提示时，选择重新加载或保留本地修改。
6. 选中文字，点击 **AI编辑**，填写意见后按 `Enter` 或点 **确定** 加入输入框；重复操作可累积多个引用，最后在输入框中手动发送。
7. 切换到其他查看器或关闭标签页前请先保存，未保存修改不会被保留。

## 开发

```sh
npm install
npm run build
npm run notices
npm run check
npm run smoke
```

- 改源码后必须重新构建；`client.js`、`client.docx.js` 和 `client.harfbuzz.js` 是提交到 git 的产物，不要手工编辑。
- 本机 `/sdcard` 为 noexec 时，把 esbuild 二进制放到可执行目录并通过 `ESBUILD_BINARY_PATH` 指定（具体命令见 [AGENTS.md](AGENTS.md)）。
- `npm run check` 检查包清单、本地化文件、图标、bundle 语法和模块注册格式。
- `npm run smoke` 检查 Client 注册、选区 payload/意见/storage 逻辑、快捷键判定、TTF 元数据解析与字体合并、HarfBuzz chunk 初始化，以及 Host 保存路由的成功、冲突、拒绝（含远程主机）和非法输入路径。
- 改动第三方依赖或图标许可说明时运行 `npm run notices`。

## 已知限制

- 仅支持编辑 `.docx`；`.xlsx`、`.pptx`、PDF、修订/批注/协作等 DOCX Editor Pro 功能尚未支持。
- 保存路由只支持本地执行主机；资源地址带 `?host=` 的远程 `.docx` 暂不支持保存，插件会明确提示且不会改写到本机同名路径。
- 默认不打包字体。通过 **字体管理...** 导入的 `.ttf` / `.otf` 只保存在当前编辑器的内存中，不会嵌入或写入 DOCX，也不会安装到系统；刷新页面、重新打开文档或切换查看器后需重新导入。单字体 face 上限为 64 MiB；`.ttc` 集合、非字体文件或损坏文件会在字体管理对话框中显示错误。只导入部分字重/样式时，粗体、斜体或文档里的其他字重仍可能使用最近字重、合成样式或回退字体。
- 保存会覆盖原文件且没有备份；只保护页面关闭/刷新，切换查看器或关闭标签页会丢弃未保存修改。
- 缩放比例和文档滚动位置保存在当前浏览器的 `localStorage` 中（按文件路径区分），不会跨浏览器或设备同步；文档内容大幅变化后，恢复的滚动位置可能只是近似。
- AI 引用中的偏移是生成时的快照，且单位是 UTF-16 码元；接收方必须能复现对应投影，否则应回退到 `text` + `context_before`/`context_after`。页眉/脚注等非正文选区不提供全局范围，表格选区要求读取器包含表格段落。
- `file_id` 是每次打开实例的临时标识；`file_version` 与 `dirty` 只是时效提示，不能从 DOCX 内部独立验证。未保存的本地修改在磁盘上还不存在。
- 输入框中“文档选区”引用块宽度有限，长意见会被截断显示，可在悬停卡片查看全文；聊天记录中的引用会显示完整备注。意见只能在插入前修改。
- “底纹颜色”实际使用文本高亮（背景色）命令，不是段落底纹（`w:shd`）。

## 第三方软件

DOCX Editor 由 EigenPal 开发，使用 Apache-2.0；核心、React 适配和 i18n 包未包含 Pro 功能。界面图标改编自 Microsoft Fluent UI System Icons（1.1.348，MIT）。许可文本和完整声明见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) 与 `licenses/`（图标许可：[Fluent-UI-System-Icons-MIT.txt](licenses/Fluent-UI-System-Icons-MIT.txt)）。
