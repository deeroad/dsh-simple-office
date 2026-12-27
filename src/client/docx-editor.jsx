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
import { createFontSource } from '@docx-editor.dev/core/editor'
import { MinimalMenubar, ZoomControl, useStableInitialZoom } from './menubar.jsx'
import { mergeFontSources, readTrueTypeMetadata } from './font-file.js'

/** One stable empty font list until the reader registers a local font. */
const EMPTY_FONTS = []

/** The engine's hard ceiling per font face; the default shaping limit is lower. */
const MAX_FONT_BYTES = 64 * 1024 * 1024
const FONT_SHAPING = { maxFontBytes: MAX_FONT_BYTES }

const FONT_REGISTRATION_TEXT = {
  zh: {
    title: '无法注册字体',
    onlyFont: '仅支持 .ttf / .otf 字体文件',
    unsupported: '不是有效的 TrueType/OpenType 字体',
    truncated: '字体文件不完整',
    collection: '不支持字体集合（.ttc）文件',
    missingName: '字体文件缺少名称表',
    missingFamily: '无法读取字体族名',
    overLimit: '字体文件过大',
    malformed: '字体文件格式无效',
    failed: '无法导入字体',
  },
  en: {
    title: 'Could not register fonts',
    onlyFont: 'Only .ttf / .otf font files are supported',
    unsupported: 'Not a valid TrueType/OpenType font',
    truncated: 'The font file is incomplete',
    collection: 'Font collections (.ttc) are not supported',
    missingName: 'The font has no name table',
    missingFamily: 'The font family name could not be read',
    overLimit: 'The font file is too large',
    malformed: 'The font file is malformed',
    failed: 'The font could not be imported',
  },
}

function fontFailureReason(code, text) {
  switch (code) {
    case 'unsupported': return text.unsupported
    case 'truncated': return text.truncated
    case 'collection': return text.collection
    case 'missing-name': return text.missingName
    case 'missing-family': return text.missingFamily
    case 'overLimit':
    case 'overLimitBytes': return text.overLimit
    case 'malformed':
    case 'invalidRequest':
    case 'hashInvalid':
    case 'hashMismatch': return text.malformed
    default: return text.failed
  }
}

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
  const [registeredFonts, setRegisteredFonts] = React.useState([])
  const registeredFamilies = React.useMemo(() => {
    const seen = new Set()
    const families = []
    for (const source of registeredFonts) {
      const family = source.request.family
      const key = family.toLowerCase()
      if (seen.has(key)) continue
      seen.add(key)
      families.push(family)
    }
    return families
  }, [registeredFonts])
  const fonts = React.useMemo(() => {
    if (registeredFonts.length === 0) return EMPTY_FONTS
    return { sources: registeredFonts, supportedFamilies: registeredFamilies }
  }, [registeredFonts, registeredFamilies])

  const registerFontFiles = React.useCallback(async (files) => {
    const selected = Array.from(files ?? [])
    if (selected.length === 0) return
    const text = chinese ? FONT_REGISTRATION_TEXT.zh : FONT_REGISTRATION_TEXT.en
    const accepted = []
    const failures = []
    for (const file of selected) {
      const name = typeof file?.name === 'string' && file.name !== '' ? file.name : 'font.ttf'
      if (!/\.(?:ttf|otf)$/iu.test(name)) {
        failures.push(`${name}: ${text.onlyFont}`)
        continue
      }
      if (typeof file.size === 'number' && file.size > MAX_FONT_BYTES) {
        failures.push(`${name}: ${text.overLimit}`)
        continue
      }
      try {
        const bytes = new Uint8Array(await file.arrayBuffer())
        const metadata = readTrueTypeMetadata(bytes)
        const result = createFontSource(bytes, metadata, { maxFontBytes: MAX_FONT_BYTES })
        if ('source' in result) {
          accepted.push(result.source)
        } else {
          failures.push(`${name}: ${fontFailureReason(result.failure?.reason, text)}`)
        }
      } catch (error) {
        failures.push(`${name}: ${fontFailureReason(error && error.code, text)}`)
      }
    }
    if (accepted.length > 0) {
      setRegisteredFonts(current => mergeFontSources(current, accepted))
    }
    if (failures.length > 0) {
      console.error('[dsh-simple-office] font registration failed', failures)
      if (typeof window !== 'undefined' && typeof window.alert === 'function') {
        window.alert(`${text.title}\n\n${failures.join('\n')}`)
      }
    }
  }, [chinese])

  return (
    <>
      <style data-dsh-simple-office="docx-editor">{editorCss}</style>
      <div className="dsh-simple-office-editor-host">
        <LocaleProvider i18n={catalog}>
          <DocxEditor.Root
            document={bytes}
            fonts={fonts}
            fontShaping={FONT_SHAPING}
            mode="edit"
            colorMode={colorMode}
            locale={editorLocale}
            onReady={onReady}
            onChange={onChange}
          >
            <MinimalMenubar
              locale={locale}
              onSave={onSave}
              canSave={canSave}
              onRegisterFonts={registerFontFiles}
              registeredFamilies={registeredFamilies}
            />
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

export { mergeFontSources, readTrueTypeMetadata } from './font-file.js'
