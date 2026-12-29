/**
 * Lazy DOCX renderer chunk.
 *
 * Kept separate from the plugin entry so the editor engine only loads when a
 * Word document is actually opened. React is supplied by the host module table
 * through the factory's `require`; everything else is bundled here.
 */
import * as React from 'react'
import { DocxEditor, ImageInsertProvider, LocaleProvider, useDocxEditor, useEditorEvent } from '@docx-editor.dev/react'
import { en } from '@docx-editor.dev/i18n/en'
import { zhCN } from '@docx-editor.dev/i18n/zh-CN'
import editorCss from '@docx-editor.dev/core/styles/editor.css'
import { createFontSource } from '@docx-editor.dev/core/editor'
import { MinimalMenubar, ZoomControl, useStableInitialZoom } from './menubar.jsx'
import { deriveFontRegistry, mergeFontRegistrations, readTrueTypeMetadata } from './font-file.js'
import { readStoredScroll, writeStoredScroll } from './view-state.js'

/** One stable empty font list until the reader registers a local font. */
const EMPTY_FONTS = []

/** The engine's hard ceiling per font face; the default shaping limit is lower. */
const MAX_FONT_BYTES = 64 * 1024 * 1024
const FONT_SHAPING = { maxFontBytes: MAX_FONT_BYTES }

const FONT_REGISTRATION_TEXT = {
  zh: {
    managerTitle: '字体管理',
    managerEmpty: '还没有导入字体',
    import: '导入字体',
    importing: '正在导入…',
    close: '关闭',
    remove: '删除',
    importSuccess: '已导入字体：',
    importFailure: '字体导入失败：',
    listSeparator: '、',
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
    managerTitle: 'Font manager',
    managerEmpty: 'No fonts imported yet',
    import: 'Import fonts',
    importing: 'Importing…',
    close: 'Close',
    remove: 'Delete',
    importSuccess: 'Imported fonts: ',
    importFailure: 'Fonts that could not be imported:',
    listSeparator: ', ',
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

/**
 * Dialog for user-imported fonts. The list is intentionally separate from the
 * editor's full font catalog: only registrations made through this plugin are
 * shown, and each family can be removed as one unit.
 */
function FontManagerDialog({
  text,
  fonts,
  notice,
  importing,
  onImport,
  onRemove,
  onClose,
}) {
  const titleId = React.useId()
  const inputRef = React.useRef(null)
  const importButtonRef = React.useRef(null)

  React.useEffect(() => {
    importButtonRef.current?.focus()
  }, [])

  React.useEffect(() => {
    const onKeyDown = (event) => {
      if (event.key !== 'Escape' || importing) return
      event.preventDefault()
      event.stopPropagation()
      onClose()
    }
    window.addEventListener('keydown', onKeyDown, true)
    return () => window.removeEventListener('keydown', onKeyDown, true)
  }, [importing, onClose])

  const handleFiles = (event) => {
    const input = event.currentTarget
    const files = Array.from(input.files ?? [])
    input.value = ''
    if (files.length > 0) onImport(files)
  }

  return (
    <div
      className="dsh-simple-office-font-layer"
      role="presentation"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget && !importing) onClose()
      }}
    >
      <div
        className="dsh-simple-office-ai-dialog dsh-simple-office-font-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
      >
        <div className="dsh-simple-office-ai-header">
          <h2 id={titleId} className="dsh-simple-office-ai-title">{text.managerTitle}</h2>
          <button
            type="button"
            className="dsh-simple-office-ai-close"
            aria-label={text.close}
            disabled={importing}
            onClick={onClose}
          >
            <span aria-hidden="true" style={{ fontSize: 18, lineHeight: 1 }}>×</span>
          </button>
        </div>
        {notice === null ? null : (
          <div className="dsh-simple-office-font-notice" role="status" aria-live="polite">
            {notice.accepted.length > 0 ? (
              <div className="dsh-simple-office-font-notice-line" data-kind="success">
                {text.importSuccess}{notice.accepted.join(text.listSeparator)}
              </div>
            ) : null}
            {notice.failures.length > 0 ? (
              <>
                <div className="dsh-simple-office-font-notice-line" data-kind="error">{text.importFailure}</div>
                <ul className="dsh-simple-office-font-notice-list">
                  {notice.failures.map((failure, index) => (
                    <li key={`${index}:${failure}`}>{failure}</li>
                  ))}
                </ul>
              </>
            ) : null}
          </div>
        )}
        <div className="dsh-simple-office-font-list" role="list">
          {fonts.length === 0 ? (
            <div className="dsh-simple-office-font-empty">{text.managerEmpty}</div>
          ) : fonts.map(item => (
            <div className="dsh-simple-office-font-row" role="listitem" key={item.family}>
              <span className="dsh-simple-office-font-name" title={item.family}>{item.family}</span>
              {item.faces > 1 ? <span className="dsh-simple-office-font-count">×{item.faces}</span> : null}
              <button
                type="button"
                className="dsh-simple-office-button outline dsh-simple-office-font-remove"
                aria-label={`${text.remove} ${item.family}`}
                disabled={importing}
                onClick={() => onRemove(item.family)}
              >
                {text.remove}
              </button>
            </div>
          ))}
        </div>
        <div className="dsh-simple-office-font-dialog-footer">
          <button
            type="button"
            className="dsh-simple-office-button outline"
            disabled={importing}
            onClick={onClose}
          >
            {text.close}
          </button>
          <button
            ref={importButtonRef}
            type="button"
            className="dsh-simple-office-button primary"
            disabled={importing}
            onClick={() => inputRef.current?.click()}
          >
            {importing ? text.importing : text.import}
          </button>
          <input ref={inputRef} type="file" multiple hidden onChange={handleFiles} />
        </div>
      </div>
    </div>
  )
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
 *   viewStateKey: string,
 * }} props - Document bytes, host appearance/locale, and editor lifecycle callbacks.
 */
export function DocxEditorBody({ bytes, colorMode, locale, onReady, onChange, onSelectionChange, viewStateKey }) {
  const chinese = typeof locale === 'string' && locale.toLowerCase().startsWith('zh')
  const catalog = chinese ? zhCN : en
  const editorLocale = chinese ? 'zh-CN' : 'en-US'
  const [fontRegistrations, setFontRegistrations] = React.useState([])
  const [fontManagerOpen, setFontManagerOpen] = React.useState(false)
  const [fontImporting, setFontImporting] = React.useState(false)
  const [fontImportNotice, setFontImportNotice] = React.useState(null)
  const hostRef = React.useRef(null)
  const fontRegistry = React.useMemo(() => deriveFontRegistry(fontRegistrations), [fontRegistrations])
  const registeredFamilies = fontRegistry.registeredFamilies
  const fonts = React.useMemo(() => {
    if (fontRegistrations.length === 0) return EMPTY_FONTS
    return {
      sources: fontRegistrations.map(entry => entry.source),
      supportedFamilies: registeredFamilies,
      substitutions: fontRegistry.substitutions,
    }
  }, [fontRegistrations, fontRegistry, registeredFamilies])

  const registerFontFiles = React.useCallback(async (files) => {
    const selected = Array.from(files ?? [])
    if (selected.length === 0) return
    const text = chinese ? FONT_REGISTRATION_TEXT.zh : FONT_REGISTRATION_TEXT.en
    const accepted = []
    const acceptedFamilies = new Set()
    const failures = []
    setFontImporting(true)
    setFontImportNotice(null)
    try {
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
          const family = metadata.family ?? families[0]
          const result = createFontSource(bytes, {
            family,
            weight: metadata.weight,
            style: metadata.style,
          }, { maxFontBytes: MAX_FONT_BYTES })
          if ('source' in result) {
            const registeredFamily = result.source.request.family
            accepted.push({
              source: result.source,
              aliases: families.filter(alias => alias.toLowerCase() !== registeredFamily.toLowerCase()),
            })
            acceptedFamilies.add(registeredFamily)
          } else {
            failures.push(`${name}: ${fontFailureReason(result.failure?.reason, text)}`)
          }
        } catch (error) {
          failures.push(`${name}: ${fontFailureReason(error && error.code, text)}`)
        }
      }
      if (accepted.length > 0) {
        setFontRegistrations(current => mergeFontRegistrations(current, accepted))
      }
      setFontImportNotice({ accepted: [...acceptedFamilies], failures })
      if (failures.length > 0) {
        console.error('[dsh-simple-office] font registration failed', failures)
      }
    } finally {
      setFontImporting(false)
    }
  }, [chinese])
  const openFontManager = React.useCallback(() => {
    setFontImportNotice(null)
    setFontManagerOpen(true)
  }, [])
  const closeFontManager = React.useCallback(() => {
    if (fontImporting) return
    setFontManagerOpen(false)
  }, [fontImporting])
  const removeFontFamily = React.useCallback((family) => {
    const key = String(family).toLowerCase()
    setFontRegistrations(current => current.filter(entry => entry.source.request.family.toLowerCase() !== key))
    setFontImportNotice(null)
  }, [])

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
            <ImageInsertProvider>
              <MinimalMenubar
                locale={locale}
                onOpenFontManager={openFontManager}
                registeredFamilies={registeredFamilies}
                fontAliases={fontRegistry.aliases}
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
            </ImageInsertProvider>
          </DocxEditor.Root>
        </LocaleProvider>
        {fontManagerOpen ? (
          <FontManagerDialog
            text={chinese ? FONT_REGISTRATION_TEXT.zh : FONT_REGISTRATION_TEXT.en}
            fonts={fontRegistry.managerFonts}
            notice={fontImportNotice}
            importing={fontImporting}
            onImport={registerFontFiles}
            onRemove={removeFontFamily}
            onClose={closeFontManager}
          />
        ) : null}
      </div>
    </>
  )
}

export { deriveFontRegistry, mergeFontRegistrations, mergeFontSources, readTrueTypeMetadata } from './font-file.js'
export { applyFontFamilyToSelection, computeQuickLayout } from './menubar.jsx'
export { readStoredScroll, readStoredZoom, writeStoredScroll, writeStoredZoom } from './view-state.js'
