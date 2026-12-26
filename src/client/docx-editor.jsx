/**
 * Lazy DOCX renderer chunk.
 *
 * Kept separate from the plugin entry so the editor engine only loads when a
 * Word document is actually opened. React is supplied by the host module table
 * through the factory's `require`; everything else is bundled here.
 */
import * as React from 'react'
import { DocxEditor, LocaleProvider, useDocxEditor, useEditorEvent } from '@docx-editor.dev/react'
import { en } from '@docx-editor.dev/i18n/en'
import { zhCN } from '@docx-editor.dev/i18n/zh-CN'
import editorCss from '@docx-editor.dev/core/styles/editor.css'
import { MinimalMenubar, ZoomControl, useStableInitialZoom } from './menubar.jsx'

/** One stable empty font list: browser measurement, no packaged font files yet. */
const EMPTY_FONTS = []

/** The scroll container takes the remaining height under the Root context. */
const VIEWPORT_STYLE = { flex: '1 1 0%', minHeight: 0, minWidth: 0 }

/** Headless child of Root that forwards every selection change with the live editor. */
function SelectionWatcher({ onSelectionChange }) {
  const editor = useDocxEditor()
  useEditorEvent('selectionChange', () => {
    if (editor && typeof onSelectionChange === 'function') onSelectionChange(editor)
  })
  return null
}

/** Pin the initial fit-to-width scale once; later changes are user-driven only. */
function ZoomInitializer() {
  useStableInitialZoom()
  return null
}

/**
 * Render the DOCX editor with its formatting toolbar and document surface.
 *
 * Composition is deliberate: the packaged `<DocxEditor>` does not give us the
 * slim save strip owned by the sidebar preview. Root here forwards `colorMode`,
 * `locale`, and the editor callbacks while Toolbar + Viewport fill the body.
 *
 * @param {{
 *   bytes: Uint8Array,
 *   colorMode: 'light' | 'dark',
 *   locale: string | undefined,
 *   onReady: (editor: unknown) => void,
 *   onChange: (change: unknown) => void,
 *   onSelectionChange: (editor: unknown) => void,
 *   onSave: () => void,
 *   canSave: boolean,
 * }} props - Document bytes, host appearance/locale, and editor lifecycle callbacks.
 */
export function DocxEditorBody({ bytes, colorMode, locale, onReady, onChange, onSelectionChange, onSave, canSave }) {
  const chinese = typeof locale === 'string' && locale.toLowerCase().startsWith('zh')
  const catalog = chinese ? zhCN : en
  const editorLocale = chinese ? 'zh-CN' : 'en-US'

  return (
    <>
      <style data-dsh-simple-office="docx-editor">{editorCss}</style>
      <div className="dsh-simple-office-editor-host">
        <LocaleProvider i18n={catalog}>
          <DocxEditor.Root
            document={bytes}
            fonts={EMPTY_FONTS}
            mode="edit"
            colorMode={colorMode}
            locale={editorLocale}
            onReady={onReady}
            onChange={onChange}
          >
            <MinimalMenubar locale={locale} onSave={onSave} canSave={canSave} />
            <SelectionWatcher onSelectionChange={onSelectionChange} />
            <ZoomInitializer />
            <DocxEditor.Viewport className="dsh-simple-office-editor" style={VIEWPORT_STYLE}>
              <DocxEditor.Content />
              <DocxEditor.HyperLink />
              <DocxEditor.ContextMenu />
            </DocxEditor.Viewport>
            <DocxEditor.OpenFailure />
            <ZoomControl locale={locale} />
          </DocxEditor.Root>
        </LocaleProvider>
      </div>
    </>
  )
}
