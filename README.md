# dsh-simple-office

A DeepSeek Harness plugin that brings Office documents into the right sidebar. The first
supported format is Word (`.docx`), opened with the open-source
[DOCX Editor](https://github.com/eigenpal/docx-editor) by EigenPal.

## Current phase: DOCX preview

The first milestone is implemented:

- Clicking a `.docx` deliverable or file link opens it in DSH's right sidebar as before.
- `dsh-simple-office` registers a **DOCX preview** renderer for `.docx` files. DSH's own
  **Office** preview stays available in the document viewer dropdown.
- The editor loads lazily, only when a `.docx` file is opened.
- The view is read-only (`mode="view"`), uses no host-page DOM, and follows the DSH light or
  dark color scheme.
- Loading, unreadable-file, editor-load, and editor-crash states offer a clear message and a
  retry action where it helps.

Not implemented yet:

- editing and saving the document;
- packaged or CJK fonts (the preview passes `fonts={[]}` and uses browser text measurement);
- selecting a passage, asking AI to revise it, and adding the quote plus instruction to the
  composer;
- `.xlsx`, `.pptx`, and other Office formats.

The detailed design and roadmap are in [docs/DESIGN.md](docs/DESIGN.md).

## Usage

1. Enable **Simple Office** in the DSH **Plugins** page if it is installed but disabled.
2. Open a `.docx` file from a conversation deliverable, a file link, or the file tree.
3. The file opens in the right sidebar with the **DOCX preview** renderer selected. Use the
   document-viewer dropdown in the preview header to switch back to DSH's **Office** view.

## Install

The plugin is a standard DSH bundle. Install the local directory from the terminal:

```sh
dsh plugin --profile web add <path-to-this-checkout>
```

or add the directory from **Plugins** > **Add plugin**. After a local code change, run the
build, recompose the plugin (or restart DSH), and refresh the browser page.

## How it works

- The Client entry registers a `documentPreviews` implementation for `.docx` with the
  `extension` priority and supplies its body through the keyed
  `sidebar.right.tab.document` slot. No Host-side editing service is needed for preview.
- File bytes come from the existing authorized `workspaceFiles.readBytes` Remote. Loading is
  owned by the renderer (`loading: 'renderer'`), so a reload or tab close aborts stale reads
  and the preview can report success or failure to DSH.
- `client.js` is a small plugin entry. `client.docx.js` is a package-local lazy chunk that
  bundles DOCX Editor and its styles; React and React DOM come from the DSH module table.
- The editor stylesheet is rendered inside the plugin component and removed on unmount.
  All other layout and state styles use `.dsh-simple-office-*` classes and DSH theme tokens.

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
committed so the directory can be loaded directly by DSH. Do not edit them by hand.

On this device the workspace is on `/sdcard`, which is mounted without execute permission.
npm therefore cannot run the native esbuild binary from `node_modules`:

```sh
npm install --no-bin-links --ignore-scripts
cp node_modules/@esbuild/linux-arm64/bin/esbuild ~/.cache/dsh-simple-office-build/esbuild
chmod +x ~/.cache/dsh-simple-office-build/esbuild
ESBUILD_BINARY_PATH=~/.cache/dsh-simple-office-build/esbuild npm run build
```

Keep the executable copy on an exec-capable filesystem (for example under `$HOME`) and point
`ESBUILD_BINARY_PATH` at it. On a normal filesystem, plain `npm install` and `npm run build`
work without this workaround. Run `npm run notices` after changing either SDK dependency to
refresh the bundled-package list and license texts.

## Known limitations

- Phase 1 is read-only. Edits cannot be made or saved yet.
- The preview passes an empty font list on purpose. Without font bytes, line and page breaks
  can differ from Word or LibreOffice, and Chinese/Japanese/Korean text relies on browser
  fallback fonts. Packaged fonts and a CJK font source are planned with an asset-serving
  path.
- The upstream HarfBuzz WASM module uses top-level await and cannot execute directly inside a
  synchronous DSH Client module factory. Ordinary documents skip shaping under `fonts={[]}`,
  so its module is replaced with a small stub; a document carrying embedded fonts reaches the
  stub and falls back to browser measurement. Integrating packaged fonts will also need a real
  asynchronous shaping path.
- DSH's **Office** preview remains the right choice for a faithful read-only rendering of
  complex layouts.

## Third-party software

DOCX Editor is developed by EigenPal. The `@docx-editor.dev/core`, `@docx-editor.dev/react`,
and `@docx-editor.dev/i18n` packages are Apache-2.0; the Pro packages are not used. See
[THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) and the `licenses/` directory for license
texts and notices.
