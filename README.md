# dsh-simple-office

一个把 Office 文档带进 DeepSeek Harness 右侧栏的 DSH 插件。目前支持的第一种格式是 Word（`.docx`），使用 EigenPal 的开源 [DOCX Editor](https://github.com/eigenpal/docx-editor) 打开和编辑。

## 当前阶段：DOCX 编辑、保存与 AI 引用

已实现：

- 点击对话里的 `.docx` 交付卡片、文件链接或文件树条目，在 DSH 右侧栏打开文档。默认选中 **Simple Office** 渲染器；DSH 自带的 **Office** 预览仍保留在文档查看器下拉菜单里。
- 编辑器上方是一条精简单行菜单栏，顺序为：**菜单 ▼ | 撤销 重做 格式刷 清除格式 | 字体 ▼ 字号 ▼ B 底纹颜色 字体颜色 | ⋯ 更多**；白底浅描边、紧凑图标，文案跟随 DSH 中英文界面。文字样式、段落样式、插入、对齐、列表、行距等其余命令集中在「更多」里。文档固定以编辑模式打开，没有“编辑 / 建议 / 查看”切换；窄侧栏会自动把次要按钮收起。
- 菜单栏图标使用 Microsoft 开源的 Fluent UI System Icons（MIT）中与最新 Word 视觉风格一致的线框图标；Word 应用自带图标是微软的专有资源，没有直接再分发。底纹颜色与字体颜色会记住最后一次选择，刷新后仍作为菜单栏按钮的默认颜色。右下角有缩放浮条：适应宽度、缩小、百分比（点击恢复 100%）、放大。文档打开时按当前宽度计算一次缩放比例并固定，之后调整侧栏宽度不会自动重排；只有手动点击缩放按钮或适应宽度图标才会改变比例。
- 显式保存：点击 **保存** 按钮或按 `Ctrl+S` / `Cmd+S`，把修改写回原文件，不会自动保存。
- 顶部细状态条左侧显示 **已保存**、**未保存** 或 **保存中…**，右侧是刷新和保存两个图标按钮：刷新会重新从磁盘加载文档（丢弃未保存修改），保存写入原文件。保存进行中继续做的修改，仍会记为下一次保存的未保存内容。
- 保存通过插件自己的鉴权 Host 路由完成；它遵循会话的 DSH 文件策略，并要求文件自打开或上次保存后没有被改动。如果文件已在磁盘上变化，保存会被拒绝，不会静默覆盖。
- 有未保存修改时，如果收到外部更新，编辑器会保持打开并显示提示条，可选择 **重新加载（丢弃修改）** 或 **保留我的修改**。关闭或刷新页面时如有未保存修改，浏览器会提示确认离开。
- 清晰的加载中、无法读取、编辑器加载失败、视图异常和保存失败状态；在能帮上忙的地方提供重试。
- 在编辑器里选中一段文字，选区端点旁会浮出 **AI编辑** 按钮，打开标题同为 **AI编辑** 的对话框。填写意见后有两个动作：**加入输入框** 只写入当前输入框，不发送，可重复多次；**立即发送** 则写入后直接提交输入框里的全部内容。
- 打开对话框时，文档中的选区会保持可见（插件通过 DOCX Editor 的 `retainSelection()` 固定当前选区），输入焦点进入意见框后仍能看到选中了哪段文字；关闭对话框时释放。
- 对话框顶部显示来源文件路径，路径末尾有 **是否引用** 复选框：勾选时会在输入框中插入一个 DSH 文件引用（`@/路径`，发送后和对话里的文件引用一样显示成文件卡片），不勾选时只写入选区引用和意见；选择会自动记住（保存在浏览器本地）。同一消息中文件引用只写一次，后续追加不再重复。对话框本身不再显示选中的标题、正文预览和「来源文件：」前缀，意见输入框的占位提示为「说说你想怎么修改」。
- 写入输入框（也就是发送给 AI）的文本为清晰的三段式（选了引用文件时），例如：

  ```text
  @/sdcard/.../demo.docx
  > 预览检查
  修改意见：把这段改成一句对账的古诗
  ```

  文件引用、选区引用块与「修改意见」彼此分开，避免 AI 把意见当成原文的一部分；文件引用是真正的 DSH 引用芯片，不只是普通文字。
- 发送时引用正文包含选中文字；文件引用由「是否引用」复选框决定，且同一消息只写入一次。输入框里的选区引用卡片只显示文件、字符数和内容摘要。选区超过 8000 个字符会截断，截断说明会附在发送的引用文本里。

尚未实现：

- 打包字体或中日韩字体（当前传入 `fonts={[]}`，使用浏览器测量文本）；
- `.xlsx`、`.pptx` 等其他 Office 格式；
- DOCX Editor 商业 Pro 模块中的修订、批注和协作功能。

详细设计与路线图见 [docs/DESIGN.md](docs/DESIGN.md)。

## 使用方法

1. 如果已安装但被禁用，先在 DSH 的 **插件** 页启用 **Simple Office**。
2. 从对话交付卡片、文件链接或文件树打开一个 `.docx` 文件。
3. 在右侧栏中编辑。用工具栏修改格式，用 **保存** 按钮或 `Ctrl+S` / `Cmd+S` 写回文件。
4. 如果提示条显示 **文件已在外部修改**，选择 **重新加载（丢弃修改）** 采用外部版本，或选择 **保留我的修改** 继续基于本地修改编辑。保留修改后再次保存，会有意覆盖磁盘上的版本。
5. 选中一段文字，点击浮出的 **AI编辑** 按钮，填写修改意见。点 **加入输入框** 可多次累积引用和意见，最后统一发送；点 **立即发送** 则写入当前引用和意见后立刻提交输入框中的全部内容。
6. 想用 DSH 自带的 Office 渲染器查看时，使用预览头部的文档查看器下拉菜单。**切换前先保存**：切换查看器或关闭标签页会卸载编辑器并丢弃未保存的修改。

保存状态条、AI 按钮和对话框都使用 DSH 主题；DOCX Editor 工具栏跟随 DSH 的浅色/深色配色和界面语言。

## 安装

本插件是标准 DSH bundle。在终端安装本地目录：

```sh
dsh plugin --profile web add <path-to-this-checkout>
```

也可以在 **插件** > **添加插件** 里添加该目录。本地代码改动后，重新构建并重新组合插件（或重启 DSH），然后刷新浏览器页面。

## 工作原理

- **Client 入口**（`src/client/index.jsx` → `client.js`）：注册 `.docx` 文档渲染器以及 `sidebar.right.tab.document` 的正文组件。正文通过已有的授权 `workspaceFiles.readBytes` Remote 读取文件字节，懒加载编辑器 chunk，并在有未保存修改时让当前编辑器跨过预览的自动重载继续保留。
- **懒加载编辑器 chunk**（`src/client/docx-editor.jsx` → `client.docx.js`）：打包 DOCX Editor 及其样式。`client.js` 保持很小；只有真正打开 `.docx` 时才下载编辑器引擎。React、React DOM 和 JSX runtime 来自 DSH 模块表，不会打包第二份 React。
- **渲染与缩放**：`DocxEditor.Root` 组合简约菜单栏（`src/client/menubar.jsx`）、可滚动的 `Viewport`/`Content`、右下角缩放浮条以及打开失败对话框。打开文档时 `useStableInitialZoom()` 读取 DOCX Editor 的默认适应宽度比例并立即调用 `setZoom()` 固定；用户点「适应宽度」时也是先计算当前宽度再固定，因此不会随窗口或侧栏变化自动缩放。菜单栏通过 `useEditorCommand`、`useEditorValueCommand`、`useFontFamily`、`useParagraphStyle` 与文档状态同步，不使用 DOCX Editor 的默认工具栏与三态模式切换。Root 接收 `colorMode`、界面语言和编辑器回调；`editor.css` 在插件组件内渲染，卸载时移除。插件自己的样式使用 `.dsh-simple-office-*` 与 `.dsh-so-*` 类名，颜色取自 DOCX Editor 的 `--doc-*` 主题变量，随明暗模式变化。
- **保存**：Host 半部（`index.js`）注册一个要求 owner 鉴权的 Connection 路由 `POST /api/simple-office/save`。它只接受已存在的普通 `.docx` 文件，校验活跃 Session 及其解析出的沙箱策略，检查 DOCX 文件签名，然后以 `replaceIfVersion` 版本保护调用 `ctx.fs.writeBytes` 写入字节。Client 发送 `editor.save()` 得到的字节，收到新文件版本后回报给预览，避免自动刷新把本次保存误认为外部变化。
- **冲突**：文件变化时预览可能重建内容请求。只要存在未保存修改或保存正在进行，新的 revision 会被记下而不是替换编辑器；用户通过「保留/重新加载」提示条决定。过期保存会返回 `stale`，并进入同一提示条。
- **AI 引用**：编辑器里的选区变化通过 DOCX Editor 的 `selectionChange` 事件传给主组件。AI 按钮由 `shell.overlay` 槽渲染，对话框通过文档 portal 显示；`conversation.composer.dock` 里的无界面桥接组件按会话捕获输入框 action 和引用 occurrence，用于判断同一消息是否已有文件引用。勾选「是否引用」且当前消息尚无文件引用时，通过 `ctx.conversation.input.for(binding.ctx).addReferences()` 插入真正的 DSH 文件引用芯片（`@/路径` / `@"带空格的路径"`）；随后用 `insertQuote` 写入纯选区原文（只读引用块），最后用 `insertText` 在块外写入带标签的「修改意见：…」。**加入输入框** 不调用 `submit()`，**立即发送** 随后调用 `submit()` 提交当前输入框；草稿已有内容时先插入换行分组。

## 开发

需要 Node.js 22 或更高版本以及 npm。安装依赖并构建两个 Client bundle：

```sh
npm install
npm run build
npm run notices
npm run check
npm run smoke
```

`client.js` 和 `client.docx.js` 是仓库根目录下的生成产物，已提交到 git，因此该目录可以直接加载到 DSH。不要手工编辑它们；每完成一组可工作的改动就提交。

`npm run check` 校验包清单、本地化文件、图标、bundle 语法和模块加载器注册格式。`npm run smoke` 运行两项检查：

- 在 Node VM 里以假模块加载器执行 Client 入口，检查文档渲染器、输入框桥、AI 浮层、字典以及懒加载 chunk 的模块求值（用假宿主模块），并验证 `appendQuoteToComposer` 的引用/意见写入、已有草稿分组、拒绝 quote 时的纯文本降级和空意见拒绝；
- 用假文件系统和策略调用 Host 保存路由，覆盖成功写入、`stale`、只读拒绝、非法路径、目录目标、缺失 Session 和无效 DOCX 字节。不会触碰真实工作区文件。

在这台设备上，工作区位于 `/sdcard`，挂载时禁止执行，npm 无法运行 `node_modules` 里的原生 esbuild 二进制：

```sh
npm install --no-bin-links --ignore-scripts
cp node_modules/@esbuild/linux-arm64/bin/esbuild ~/.cache/dsh-simple-office-build/esbuild
chmod +x ~/.cache/dsh-simple-office-build/esbuild
ESBUILD_BINARY_PATH=~/.cache/dsh-simple-office-build/esbuild npm run build
ESBUILD_BINARY_PATH=~/.cache/dsh-simple-office-build/esbuild npm run notices
```

把可执行副本放在允许执行的路径（例如 `$HOME` 下），并用 `ESBUILD_BINARY_PATH` 指向它。在普通文件系统上，直接 `npm install` 和 `npm run build` 即可，不需要这个变通。改动 DOCX Editor 依赖后运行 `npm run notices`，刷新打包依赖清单和许可文本。

## 已知限制

- 仅支持编辑 `.docx`。不包含 DOCX Editor Pro 的修订、批注、协作和自动化 API。
- 编辑器有意传入空字体列表。没有字体字节时，换行和分页可能与 Word 或 LibreOffice 不同，中日韩文字依赖浏览器字体回退。打包字体和 CJK 字体源计划配合静态资源服务后续加入。
- 上游 HarfBuzz WASM 模块带顶层 await，不能直接在同步的 DSH Client 模块工厂里运行。普通文档在 `fonts={[]}` 下不进行 shaping，因此该模块被替换为一个小 stub；带嵌入字体的文档会走到 stub 并回退到浏览器测量。集成打包字体时还需要真正的异步 shaping 路径。
- 保存会覆盖原文件，不保留 `.bak` 备份。大改前如需退路，请先自行复制文件。保存路由要求 Session 当前解析出的 DSH 文件策略允许写入。
- 关闭或刷新页面时会提示未保存修改，但切换文档查看器或关闭右侧栏标签仍会卸载编辑器且不弹提示。做这两件事前请先保存。
- AI 按钮只在有有效选区、当前标签页可见且当前会话的输入框已挂载时出现；滚动编辑器会先隐藏按钮，重新选择后即可再次使用。
- 引用与意见按 DSH 当前输入框的光标/选区末尾插入，不保证总是落在整段草稿的最末尾；输入框原本有非折叠选区时，会先在该选区末尾补分隔换行，不替换被选中的文字。
- 引用正文包含选中文字、不包含段落编号；文件引用是否写入以及是否只写一次由「是否引用」复选框决定。如果文件引用插入失败，对话框会显示错误并保留输入；如果引用写入成功但意见文字连续插入失败，意见需要手动补上（不会重复插入引用）。
- 「底纹颜色」使用 DOCX Editor 现有的文本高亮（背景色）命令和调色板；该引擎不提供可写的字符/段落底纹（`w:shd`）命令。如果你需要的是段落底纹而不是文本底色，可以告诉我，我会删除这个按钮。
- DSH 的 **Office** 查看器仍是用高保真只读方式查看复杂排版的更好选择。

## 第三方软件

DOCX Editor 由 EigenPal 开发。`@docx-editor.dev/core`、`@docx-editor.dev/react` 和 `@docx-editor.dev/i18n` 使用 Apache-2.0，未使用 Pro 包。菜单栏图标改编自 Microsoft Fluent UI System Icons（`@fluentui/svg-icons` 1.1.348，MIT）。许可文本和声明见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) 以及 `licenses/` 目录（图标许可见 [Fluent-UI-System-Icons-MIT.txt](licenses/Fluent-UI-System-Icons-MIT.txt)）。
