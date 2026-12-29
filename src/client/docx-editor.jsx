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
import { readStoredScroll, writeStoredScroll } from './view-state.js'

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

/** Restore the saved zoom, or pin the initial fit-to-width scale once. */
function ZoomInitializer({ storageKey }) {
  useStableInitialZoom(storageKey)
  return null
}

/**
 * Remember the DOCX viewport's scroll offset and restore it after the editor
 * has painted its pages. The key covers host and document path so an automatic
 * reload, tab remount, or page refresh keeps the reader's place.
 * @param {{ hostRef: { current: HTMLElement | null }, storageKey: string }} props - Editor host element ref and document key.
 */
function ViewPositionKeeper({ hostRef, storageKey }) {
  const editor = useDocxEditor()
  React.useEffect(() => {
    if (!editor || typeof storageKey !== 'string' || storageKey === '') return undefined
    const host = hostRef.current
    if (host === null) return undefined
    const scroller = host.querySelector('.docx-editor__scroll-container')
    if (scroller === null) return undefined

    const stored = readStoredScroll(storageKey)
    let disposed = false
    let ready = false
    let last = stored
    let tries = 0
    let settleFrames = 0
    let frame = null
    let saveTimer = null

    const writeNow = () => {
      if (saveTimer !== null) {
        clearTimeout(saveTimer)
        saveTimer = null
      }
      if (last !== null) writeStoredScroll(storageKey, last)
    }

    const flushCurrent = () => {
      if (!ready) return
      last = { top: scroller.scrollTop, left: scroller.scrollLeft }
      writeNow()
    }

    const onScroll = () => {
      if (!ready) return
      last = { top: scroller.scrollTop, left: scroller.scrollLeft }
      if (saveTimer !== null) return
      saveTimer = setTimeout(() => {
        saveTimer = null
        if (!disposed) writeNow()
      }, 160)
    }

    const waitForLayout = () => {
      if (disposed) return
      if (!scroller.isConnected) return
      if (scroller.querySelector('.docx-page') === null) {
        if (tries >= 600) return
        tries += 1
        frame = requestAnimationFrame(waitForLayout)
        return
      }
      if (settleFrames < 2) {
        settleFrames += 1
        frame = requestAnimationFrame(waitForLayout)
        return
      }
      if (stored !== null) {
        const maxTop = Math.max(0, scroller.scrollHeight - scroller.clientHeight)
        const maxLeft = Math.max(0, scroller.scrollWidth - scroller.clientWidth)
        scroller.scrollTop = Math.min(stored.top, maxTop)
        scroller.scrollLeft = Math.min(stored.left, maxLeft)
      }
      last = { top: scroller.scrollTop, left: scroller.scrollLeft }
      ready = true
    }

    scroller.addEventListener('scroll', onScroll, { passive: true })
    frame = requestAnimationFrame(waitForLayout)
    const onPageHide = () => { flushCurrent() }
    window.addEventListener('pagehide', onPageHide)
    window.addEventListener('beforeunload', onPageHide)

    return () => {
      disposed = true
      if (frame !== null) cancelAnimationFrame(frame)
      if (saveTimer !== null) clearTimeout(saveTimer)
      scroller.removeEventListener('scroll', onScroll)
      window.removeEventListener('pagehide', onPageHide)
      window.removeEventListener('beforeunload', onPageHide)
      if (ready) writeStoredScroll(storageKey, last)
    }
  }, [editor, hostRef, storageKey])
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
 *   viewStateKey: string,
 * }} props - Document bytes, host appearance/locale, and editor lifecycle callbacks.
 */
export function DocxEditorBody({ bytes, colorMode, locale, onReady, onChange, onSelectionChange, onSave, canSave, viewStateKey }) {
  const chinese = typeof locale === 'string' && locale.toLowerCase().startsWith('zh')
  const catalog = chinese ? zhCN : en
  const editorLocale = chinese ? 'zh-CN' : 'en-US'
  const [registeredFonts, setRegisteredFonts] = React.useState([])
  const hostRef = React.useRef(null)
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
        const families = Array.isArray(metadata.families) && metadata.families.length > 0
          ? metadata.families
          : [metadata.family]
        let acceptedHere = 0
        let firstFailure = null
        for (const family of families) {
          const result = createFontSource(bytes, {
            family,
            weight: metadata.weight,
            style: metadata.style,
          }, { maxFontBytes: MAX_FONT_BYTES })
          if ('source' in result) {
            accepted.push(result.source)
            acceptedHere += 1
          } else if (firstFailure === null) {
            firstFailure = result.failure
          }
        }
        if (acceptedHere === 0) {
          failures.push(`${name}: ${fontFailureReason(firstFailure?.reason, text)}`)
        } else if (acceptedHere < families.length) {
          console.warn('[dsh-simple-office] only some font family names were registered', name, families, firstFailure)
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
      <div ref={hostRef} className="dsh-simple-office-editor-host">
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
            <ZoomInitializer storageKey={viewStateKey} />
            <DocxEditor.Viewport className="dsh-simple-office-editor" style={VIEWPORT_STYLE}>
              <DocxEditor.Content />
              <DocxEditor.HyperLink />
              <DocxEditor.ContextMenu />
            </DocxEditor.Viewport>
            <DocxEditor.OpenFailure />
            <ViewPositionKeeper hostRef={hostRef} storageKey={viewStateKey} />
            <ZoomControl locale={locale} />
          </DocxEditor.Root>
        </LocaleProvider>
      </div>
    </>
  )
}

export { mergeFontSources, readTrueTypeMetadata } from './font-file.js'
export { applyFontFamilyToSelection } from './menubar.jsx'
export { readStoredScroll, readStoredZoom, writeStoredScroll, writeStoredZoom } from './view-state.js'
