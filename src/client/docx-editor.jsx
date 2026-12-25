/**
 * Lazy DOCX renderer chunk.
 *
 * Kept separate from the plugin entry so the editor engine only loads when a
 * Word document is actually opened. React is supplied by the host module table
 * through the factory's `require`; everything else is bundled here.
 */
import * as React from 'react'
import { DocxEditor } from '@docx-editor.dev/react'
import editorCss from '@docx-editor.dev/core/styles/editor.css'

/** One stable empty font list: browser measurement, no packaged font files yet. */
const EMPTY_FONTS = []

/** The scroll container takes the remaining height under the Root context. */
const VIEWPORT_STYLE = { flex: '1 1 auto', minHeight: 0, minWidth: 0 }

/**
 * Render the read-only DOCX view.
 *
 * Composition is deliberate: the packaged `<DocxEditor chrome={false}>` does
 * not forward `colorMode` to its Root, while Root here lets the viewport follow
 * DSH's light/dark scheme and leaves room for our own toolbar and selection
 * controls in later phases.
 *
 * @param {{ bytes: Uint8Array, colorMode: 'light' | 'dark' }} props - Document bytes and host appearance.
 */
export function DocxEditorBody({ bytes, colorMode }) {
  return (
    <>
      <style data-dsh-simple-office="docx-editor">{editorCss}</style>
      <div className="dsh-simple-office-editor-host">
        <DocxEditor.Root
          document={bytes}
          fonts={EMPTY_FONTS}
          mode="view"
          colorMode={colorMode}
        >
          <DocxEditor.Viewport className="dsh-simple-office-editor" style={VIEWPORT_STYLE}>
            <DocxEditor.Content />
            <DocxEditor.HyperLink />
            <DocxEditor.ContextMenu />
          </DocxEditor.Viewport>
          <DocxEditor.OpenFailure />
        </DocxEditor.Root>
      </div>
    </>
  )
}
