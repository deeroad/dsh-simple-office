# dsh-simple-office

A DeepSeek Harness plugin that brings Office documents into the right sidebar. The first
supported format is Word (`.docx`), opened with the open-source
[DOCX Editor](https://github.com/eigenpal/docx-editor) by EigenPal.

## Current phase: DOCX editing and saving

Implemented:

- Clicking a `.docx` deliverable, file link, or file-tree entry opens it in DSH's right
  sidebar. The **DOCX editor** renderer is selected by default; DSH's own **Office** preview
  remains available in the document-viewer dropdown.
- A formatting toolbar for the editor, with Chinese or English labels following the DSH UI
  language.
- Explicit saving: the **Save** button or `Ctrl+S`/`Cmd+S` writes the edited document back
  to the original file. There is no automatic save.
- A slim status strip shows **Saved**, **Unsaved changes**, or **Saving…**. Edits made while
  a save is still in flight stay marked as unsaved for the next save.
- Saving goes through the plugin's authenticated Host route, which enforces the Session's
  DSH filesystem policy and requires the file to be unchanged since it was opened or last
  saved. If the file changed on disk, saving is refused instead of silently overwriting it.
- If an external change arrives while there are unsaved edits, the editor stays open and a
  bar offers **Reload (discard edits)** or **Keep my edits**. Closing or reloading the page
  with unsaved edits shows the browser's leave warning.
- Clear loading, unreadable-file, editor-load, editor-crash, and save-error states, with
  retry where it can help.

Not implemented yet:

- selecting text and using an **AI** button to add a quote plus an instruction to the
  composer;
- packaged or CJK fonts (the editor passes `fonts={[]}` and uses browser text measurement);
- `.xlsx`, `.pptx`, and other Office formats;
- tracked changes, comments, and collaboration from DOCX Editor's commercial Pro modules.

The detailed design and roadmap are in [docs/DESIGN.md](docs/DESIGN.md).

## Usage

1. Enable **Simple Office** in the DSH **Plugins** page if it is installed but disabled.
2. Open a `.docx` file from a conversation deliverable, a file link, or the file tree.
3. Edit in the right sidebar. Use the formatting toolbar for document editing and the
   **Save** button (or `Ctrl+S`/`Cmd+S`) to write the file back.
4. If the bar reports **The file changed on disk**, choose **Reload (discard edits)** to
   take the external version, or **Keep my edits** to continue from your local edits. The
   next save after keeping edits intentionally replaces the version on disk.
5. To view the file with DSH's built-in Office renderer, use the document-viewer dropdown
   in the preview header. Save first: switching viewers or closing the tab unmounts the
   editor and drops unsaved changes.

Buttons and status text in the save strip use the DSH theme. The DOCX Editor toolbar uses
the DSH light/dark colour scheme and follows the DSH UI language.

## Install

The plugin is a standard DSH bundle. Install the local directory from the terminal:

```sh
dsh plugin --profile web add <path-to-this-checkout>
```

or add the directory from **Plugins** > **Add plugin**. After a local code change, run the
build, recompose the plugin (or restart DSH), and refresh the browser page.

## How it works

- **Client entry** (`src/client/index.jsx` → `client.js`): registers the `.docx` document
  renderer and its `sidebar.right.tab.document` body. The body reads file bytes through the
  existing authorized `workspaceFiles.readBytes` Remote, loads the editor chunk lazily,
  and keeps the live editor across the preview's automatic reloads while local edits are
  unsaved.
- **Lazy editor chunk** (`src/client/docx-editor.jsx` → `client.docx.js`): bundles DOCX
  Editor and its stylesheet. `client.js` is small; the editor engine is only downloaded
  when a `.docx` window actually opens. React, React DOM, and the JSX runtime come from the
  DSH module table, not a second React copy.
- **Rendering**: `DocxEditor.Root` composes the formatting `Toolbar`, the scrollable
  `Viewport`/`Content`, and the open-failure dialog. The Root receives `colorMode`, the
  locale, and editor callbacks; `editor.css` is rendered inside the plugin component and
  removed on unmount. All plugin-owned styles use `.dsh-simple-office-*` classes and DSH
  theme tokens.
- **Saving**: the Host half (`index.js`) registers an owner-authenticated Connection route,
  `POST /api/simple-office/save`. It accepts only an existing regular `.docx` file, checks
  the live Session and its resolved sandbox policy, validates the DOCX package signature,
  and writes the bytes with `ctx.fs.writeBytes` under a `replaceIfVersion` guard. The
  Client sends the bytes from `editor.save()` and receives the new file version, which it
  reports back to the preview so its automatic refresh does not mistake the save for an
  external change.
- **Conflicts**: the preview can rebuild its content request when the file changes. While
  edits are unsaved or a save is in flight, that new revision is held instead of replacing
  the editor. The user resolves it with the keep/reload choice; stale saves from another
  device or process fail with `stale` and surface the same choice.

## Development

Requirements: Node.js 22 or newer and npm. Install dependencies and build the two Client
bundles:

```sh
npm install
npm run build
npm run notices
npm run check
npm run smoke
```

`client.js` and `client.docx.js` are generated build artifacts at the repository root and are
committed so the directory can be loaded directly by DSH. Do not edit them by hand. Commit
each working change set.

`npm run check` validates the manifest, locale files, icon, bundle syntax, and loader
registration. `npm run smoke` runs two checks:

- the Client entry is executed in a Node VM with a fake module loader; registration,
  dictionaries, and the lazy chunk's module evaluation (with fake host modules) are checked;
- the Host save route is exercised with a fake filesystem and policy for success, stale
  version, read-only denial, invalid paths, missing sessions, and invalid DOCX bytes. It
  does not touch real workspace files.

On this device the workspace is on `/sdcard`, which is mounted without execute permission.
npm cannot run the native esbuild binary from `node_modules`:

```sh
npm install --no-bin-links --ignore-scripts
cp node_modules/@esbuild/linux-arm64/bin/esbuild ~/.cache/dsh-simple-office-build/esbuild
chmod +x ~/.cache/dsh-simple-office-build/esbuild
ESBUILD_BINARY_PATH=~/.cache/dsh-simple-office-build/esbuild npm run build
ESBUILD_BINARY_PATH=~/.cache/dsh-simple-office-build/esbuild npm run notices
```

Keep the executable copy on an exec-capable filesystem (for example under `$HOME`) and point
`ESBUILD_BINARY_PATH` at it. On a normal filesystem, plain `npm install` and `npm run build`
work without this workaround. Run `npm run notices` after changing a DOCX Editor dependency
to refresh the bundled-package list and license texts.

## Known limitations

- Only `.docx` is supported for editing. DOCX Editor's Pro features (tracked changes,
  comments, collaboration, automation API) are not included.
- The editor passes an empty font list on purpose. Without font bytes, line and page breaks
  can differ from Word or LibreOffice, and Chinese/Japanese/Korean text relies on browser
  fallback fonts. Packaged fonts and a CJK font source are planned with an asset-serving
  path.
- The upstream HarfBuzz WASM module uses top-level await and cannot execute directly inside a
  synchronous DSH Client module factory. Ordinary documents skip shaping under `fonts={[]}`,
  so its module is replaced with a small stub; a document carrying embedded fonts reaches the
  stub and falls back to browser measurement. Integrating packaged fonts will also need a
  real asynchronous shaping path.
- Saving overwrites the original file without keeping a `.bak` copy. If you need a fallback,
  copy the file before large edits. The save route requires write permission under the
  Session's resolved DSH filesystem policy.
- Closing or reloading the page warns about unsaved edits, but switching the document
  viewer or closing the sidebar tab still unmounts the editor without a prompt. Save before
  doing either.
- DSH's **Office** viewer remains the better choice for a faithful read-only rendering of
  complex layouts.

## Third-party software

DOCX Editor is developed by EigenPal. The `@docx-editor.dev/core`, `@docx-editor.dev/react`,
and `@docx-editor.dev/i18n` packages are Apache-2.0; the Pro packages are not used. See
[THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) and the `licenses/` directory for license
texts and notices.
