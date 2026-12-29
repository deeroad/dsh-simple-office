/**
 * A compact, single-row formatting bar for the right sidebar.
 *
 * Order and visual language follow the requested minimal ribbon: 菜单 ▼ | undo redo
 * painter clear | font size B highlight font color | ⋯ 更多. Menu icons are
 * adapted from Microsoft Fluent UI System Icons 1.1.348 (MIT); see THIRD_PARTY_NOTICES.md.
 * All editor commands go through DOCX Editor's command hooks so active/disabled
 * states and execution stay in sync with the document.
 */
import * as React from 'react'
import {
  useDocxEditor,
  useEditorCommand,
  useEditorValueCommand,
  useFontFamily,
  useParagraphStyle,
  useZoom,
} from '@docx-editor.dev/react'
import { readStoredZoom, writeStoredZoom } from './view-state.js'

const LABELS = {
  zh: {
    menu: '菜单', insert: '插入', more: '更多',
    save: '保存', print: '打印', pageSetup: '页面设置', fontManager: '字体管理...', selectAll: '全选',
    undo: '撤销', redo: '重做', clear: '清除格式', painter: '格式刷',
    image: '图片', table: '表格', pageBreak: '分页符', sectionBreak: '分节符',
    pageNumbers: '页码', header: '页眉', footer: '页脚', bookmark: '书签',
    hyperlink: '超链接', toc: '目录', footnote: '脚注', endnote: '尾注', textBox: '文本框',
    bold: '加粗', italic: '倾斜', underline: '下划线', strike: '删除线',
    superscript: '上标', subscript: '下标', highlight: '底纹颜色', fontColor: '字体颜色',
    alignLeft: '左对齐', alignCenter: '居中', alignRight: '右对齐', alignJustify: '两端对齐',
    bulletList: '项目符号', numberedList: '编号', decreaseIndent: '减少缩进', increaseIndent: '增加缩进',
    lineSpacing: '行距', paragraph: '段落', normal: '正文',
    textStyle: '文字样式', alignmentGroup: '对齐', listGroup: '列表',
    fontFamily: '字体', fontSize: '字号', paragraphStyle: '段落样式',
    none: '无', noColor: '无颜色', automatic: '自动', themeColors: '主题颜色', standardColors: '标准颜色',
    goTo: '定位到书签', refreshToc: '更新目录',
  },
  en: {
    menu: 'Menu', insert: 'Insert', more: 'More',
    save: 'Save', print: 'Print', pageSetup: 'Page setup', fontManager: 'Font manager...', selectAll: 'Select all',
    undo: 'Undo', redo: 'Redo', clear: 'Clear formatting', painter: 'Format painter',
    image: 'Image', table: 'Table', pageBreak: 'Page break', sectionBreak: 'Section break',
    pageNumbers: 'Page numbers', header: 'Header', footer: 'Footer', bookmark: 'Bookmark',
    hyperlink: 'Link', toc: 'Table of contents', footnote: 'Footnote', endnote: 'Endnote', textBox: 'Text box',
    bold: 'Bold', italic: 'Italic', underline: 'Underline', strike: 'Strikethrough',
    superscript: 'Superscript', subscript: 'Subscript', highlight: 'Highlight color', fontColor: 'Font color',
    alignLeft: 'Align left', alignCenter: 'Center', alignRight: 'Align right', alignJustify: 'Justify',
    bulletList: 'Bullets', numberedList: 'Numbering', decreaseIndent: 'Decrease indent', increaseIndent: 'Increase indent',
    lineSpacing: 'Line spacing', paragraph: 'Paragraph', normal: 'Normal',
    textStyle: 'Text style', alignmentGroup: 'Alignment', listGroup: 'Lists',
    fontFamily: 'Font', fontSize: 'Size', paragraphStyle: 'Style',
    none: 'None', noColor: 'No color', automatic: 'Automatic', themeColors: 'Theme colors', standardColors: 'Standard colors',
    goTo: 'Go to bookmark', refreshToc: 'Refresh TOC',
    fit: 'Fit width', zoomIn: 'Zoom in', zoomOut: 'Zoom out', resetZoom: 'Reset to 100%',
  },
}

const CHINESE_FONT_SIZES = {
  8: '小五', 9: '五号', 10: '小四', 10.5: '五号', 11: '小四',
  12: '小四', 13: '四号', 14: '四号', 15: '小三', 16: '三号',
  18: '小二', 20: '二号', 22: '二号', 24: '小一', 26: '一号', 28: '一号', 36: '小初', 42: '初号',
}

const HIGHLIGHT_COLORS = [
  ['yellow', '#ffff00'], ['green', '#00ff00'], ['cyan', '#00ffff'], ['magenta', '#ff00ff'],
  ['blue', '#0000ff'], ['red', '#ff0000'], ['darkBlue', '#000080'], ['darkCyan', '#008080'],
  ['darkGreen', '#008000'], ['darkMagenta', '#800080'], ['darkRed', '#800000'], ['darkYellow', '#808000'],
  ['darkGray', '#808080'], ['lightGray', '#c0c0c0'], ['black', '#000000'], ['white', '#ffffff'],
]
const FONT_COLORS = [
  ['C00000', '#c00000'], ['FF0000', '#ff0000'], ['ED7D31', '#ed7d31'], ['FFC000', '#ffc000'],
  ['70AD47', '#70ad47'], ['00B0F0', '#00b0f0'], ['4472C4', '#4472c4'], ['7030A0', '#7030a0'],
  ['000000', '#000000'], ['595959', '#595959'], ['808080', '#808080'], ['BFBFBF', '#bfbfbf'],
]

const CloseMenuContext = React.createContext(() => {})
const SELECT_ALL_COMMAND = { type: 'selectAll' }
const INCREASE_FONT_COMMAND = { type: 'increaseFontSize' }
const DECREASE_FONT_COMMAND = { type: 'decreaseFontSize' }
const LAST_COLOR_PREFIX = 'dsh-simple-office:last-color:'

function readStoredColor(slot, colors, clearValue, fallback) {
  try {
    if (typeof localStorage === 'undefined') return fallback
    const stored = localStorage.getItem(`${LAST_COLOR_PREFIX}${slot}`)
    if (stored === null) return fallback
    if (stored === clearValue) return clearValue
    const match = colors.find(([value]) => value.toLowerCase() === stored.toLowerCase())
    return match ? match[0] : fallback
  } catch {
    return fallback
  }
}

function writeStoredColor(slot, value) {
  try {
    if (typeof localStorage !== 'undefined') localStorage.setItem(`${LAST_COLOR_PREFIX}${slot}`, value)
  } catch {
    // Storage can be unavailable in private or restricted webviews.
  }
}

function noopMouseDown(event) {
  event.preventDefault()
}

function Icon({ children, className }) {
  return (
    <svg
      className={className}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.8"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
      focusable="false"
    >
      {children}
    </svg>
  )
}

function FluentIcon({ children }) {
  return (
    <svg className="dsh-so-fluent-icon" viewBox="0 0 20 20" fill="currentColor" aria-hidden="true" focusable="false">
      {children}
    </svg>
  )
}

const ICONS = {
  menu: <FluentIcon><path d="M2 4.5c0-.28.22-.5.5-.5h15a.5.5 0 0 1 0 1h-15a.5.5 0 0 1-.5-.5m0 5c0-.28.22-.5.5-.5h15a.5.5 0 0 1 0 1h-15a.5.5 0 0 1-.5-.5m.5 4.5a.5.5 0 0 0 0 1h15a.5.5 0 0 0 0-1z" /></FluentIcon>,
  undo: <FluentIcon><path d="M5 2.5a.5.5 0 0 0-1 0v4.9c0 .33.27.6.6.6h4.9a.5.5 0 0 0 0-1H5.9l3.48-3.02a4 4 0 0 1 5.25 6.04l-8.17 7.1a.5.5 0 0 0 .65.76l8.17-7.1a5 5 0 0 0-6.56-7.55L5 6.46z" /></FluentIcon>,
  redo: <FluentIcon><path d="M15 2.5a.5.5 0 0 1 1 0v4.9a.6.6 0 0 1-.6.6h-4.9a.5.5 0 0 1 0-1h3.6l-3.48-3.02a4 4 0 1 0-5.24 6.04l8.17 7.1a.5.5 0 1 1-.66.76l-8.17-7.1a5 5 0 1 1 6.56-7.55L15 6.46z" /></FluentIcon>,
  clear: <FluentIcon><path d="M6 2c.2 0 .4.13.47.32l3.5 8.95a.5.5 0 0 1-.94.37L8.01 9H4l-1.04 2.68a.5.5 0 1 1-.94-.36l3.5-9A.5.5 0 0 1 6 2m0 1.88L4.4 8H7.6zM11.5 2c.28 0 .5.22.5.5v3.52a2.5 2.5 0 0 1 2.26-1.3q1.33 0 2.15 1 .82.99.82 2.64l-.01.42-.05-.05a2.5 2.5 0 0 0-1.15-.65 3 3 0 0 0-.53-1.62q-.54-.7-1.48-.7-.9 0-1.47.72-.44.56-.54 1.37v1.03q.08.64.37 1.12L11 11.37V2.5c0-.28.22-.5.5-.5M9.44 16.47a1.5 1.5 0 0 1 0-2.13l4.9-4.9a1.5 1.5 0 0 1 2.13 0l2.1 2.1a1.5 1.5 0 0 1-.01 2.12L14.22 18h2.53a.5.5 0 1 1 0 1h-4.1a1.5 1.5 0 0 1-1.12-.44zm5.61-6.32-3.6 3.6 2.8 2.8 3.6-3.6a.5.5 0 0 0 0-.7l-2.1-2.1a.5.5 0 0 0-.7 0m-1.5 7.1-2.8-2.8-.6.6a.5.5 0 0 0 0 .7l2.1 2.1c.19.2.5.2.7 0z" /></FluentIcon>,
  painter: <FluentIcon><path d="M5.5 2a.5.5 0 0 0-.5.5V11c0 1.1.9 2 2 2h1v3a2 2 0 1 0 4 0v-3h1a2 2 0 0 0 2-2V2.5a.5.5 0 0 0-.5-.5zm.5 8h8v1a1 1 0 0 1-1 1h-1.5a.5.5 0 0 0-.5.5V16a1 1 0 1 1-2 0v-3.5a.5.5 0 0 0-.5-.5H7a1 1 0 0 1-1-1zm8-1H6V3h4v1.5a.5.5 0 0 0 1 0V3h1v2.5a.5.5 0 0 0 1 0V3h1z" /></FluentIcon>,
  highlight: <FluentIcon><path d="M3.5 2c.28 0 .5.22.5.5v4c0 .28.22.5.5.5h11a.5.5 0 0 0 .5-.5v-4a.5.5 0 0 1 1 0v4c0 .65-.42 1.2-1 1.41V9a2 2 0 0 1-2 2v2.07a2 2 0 0 1-1.1 1.8l-6.18 3.08A.5.5 0 0 1 6 17.5V11a2 2 0 0 1-2-2V7.91c-.58-.2-1-.76-1-1.41v-4c0-.28.22-.5.5-.5M5 8v1a1 1 0 0 0 1 1h8a1 1 0 0 0 1-1V8zm2 3v5.7l5.45-2.73a1 1 0 0 0 .55-.9V11z" /></FluentIcon>,
  bold: <FluentIcon><path d="M5.5 4.25C5.5 3.56 6.06 3 6.75 3h3.5a4 4 0 0 1 3.17 6.44c.9.7 1.58 1.8 1.58 3.31A4.23 4.23 0 0 1 10.75 17h-4c-.69 0-1.25-.56-1.25-1.25zM8 11v3.5h2.75c.81 0 1.75-.62 1.75-1.75S11.56 11 10.75 11zm0-2.5h2.25a1.5 1.5 0 1 0 0-3H8z" /></FluentIcon>,
  more: <FluentIcon><path d="M6.25 10a1.25 1.25 0 1 1-2.5 0 1.25 1.25 0 0 1 2.5 0m5 0a1.25 1.25 0 1 1-2.5 0 1.25 1.25 0 0 1 2.5 0M15 11.25a1.25 1.25 0 1 0 0-2.5 1.25 1.25 0 0 0 0 2.5" /></FluentIcon>,
  chevron: <FluentIcon><path d="M15.85 7.65c.2.2.2.5 0 .7l-5.46 5.49a.55.55 0 0 1-.78 0L4.15 8.35a.5.5 0 1 1 .7-.7L10 12.8l5.15-5.16c.2-.2.5-.2.7 0" /></FluentIcon>,
  fit: <Icon className="dsh-so-icon"><path d="M8 3H3v5M16 3h5v5M3 16v5h5M21 16v5h-5" /></Icon>,
}

function Dropdown({ label, icon, children, align = 'start', className = '' }) {
  const [open, setOpen] = React.useState(false)
  const rootRef = React.useRef(null)
  const close = React.useCallback(() => setOpen(false), [])
  React.useEffect(() => {
    if (!open) return undefined
    const onDown = (event) => {
      if (rootRef.current && !rootRef.current.contains(event.target)) setOpen(false)
    }
    const onKey = (event) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        event.stopPropagation()
        setOpen(false)
      }
    }
    document.addEventListener('pointerdown', onDown, true)
    document.addEventListener('keydown', onKey, true)
    return () => {
      document.removeEventListener('pointerdown', onDown, true)
      document.removeEventListener('keydown', onKey, true)
    }
  }, [open])
  return (
    <div ref={rootRef} className={`dsh-so-menu ${className}`}>
      <button
        type="button"
        className={`dsh-so-trigger${open ? ' is-open' : ''}`}
        aria-haspopup="menu"
        aria-expanded={open}
        onMouseDown={noopMouseDown}
        onClick={() => setOpen(value => !value)}
      >
        {icon}
        <span>{label}</span>
        <span className="dsh-so-caret" aria-hidden="true">{ICONS.chevron}</span>
      </button>
      {open ? (
        <CloseMenuContext.Provider value={close}>
          <div className={`dsh-so-dropdown dsh-so-dropdown--${align}`} role="menu">
            {typeof children === 'function' ? children(close) : children}
          </div>
        </CloseMenuContext.Provider>
      ) : null}
    </div>
  )
}

function ActionMenuRow({ label, onSelect, disabled = false, active = false, shortcut }) {
  const close = React.useContext(CloseMenuContext)
  return (
    <button
      type="button"
      role="menuitem"
      className="dsh-so-row"
      disabled={disabled}
      aria-checked={active ? 'true' : undefined}
      onMouseDown={noopMouseDown}
      onClick={() => {
        if (onSelect) onSelect()
        close()
      }}
    >
      <span className="dsh-so-row-label">{label}</span>
      {shortcut ? <span className="dsh-so-row-shortcut">{shortcut}</span> : null}
    </button>
  )
}

function CommandMenuRow({ label, slot, command, onSelect, disabled = false, active = false, shortcut }) {
  const close = React.useContext(CloseMenuContext)
  const state = useEditorCommand(slot || command)
  const isDisabled = disabled || !state.isEnabled
  const isActive = active || state.isActive
  const tooltip = state.disabledReason ? state.disabledReason : undefined
  return (
    <button
      type="button"
      role="menuitem"
      className="dsh-so-row"
      disabled={isDisabled}
      title={tooltip}
      aria-checked={isActive ? 'true' : undefined}
      onMouseDown={noopMouseDown}
      onClick={() => {
        if (onSelect) onSelect()
        else state.execute()
        close()
      }}
    >
      <span className="dsh-so-row-label">{label}</span>
      {shortcut ? <span className="dsh-so-row-shortcut">{shortcut}</span> : null}
    </button>
  )
}

function MenuRow(props) {
  if (props.slot || props.command) return <CommandMenuRow {...props} />
  return <ActionMenuRow {...props} />
}

function MenuGroup({ label, children }) {
  return (
    <div className="dsh-so-group" role="group" aria-label={label}>
      {label ? <div className="dsh-so-group-label" aria-hidden="true">{label}</div> : null}
      {children}
    </div>
  )
}

function MenuSeparator() {
  return <div className="dsh-so-separator" role="separator" />
}

function CommandButton({ slot, command, label, icon, active, className = '' }) {
  const state = useEditorCommand(slot || command)
  const tooltip = state.disabledReason ? state.disabledReason : label
  return (
    <button
      type="button"
      className={`dsh-so-button${state.isActive || active ? ' is-active' : ''}${className ? ` ${className}` : ''}`}
      disabled={!state.isEnabled}
      title={tooltip}
      aria-label={label}
      aria-pressed={state.isActive}
      onMouseDown={noopMouseDown}
      onClick={() => state.execute()}
    >
      {icon}
    </button>
  )
}

function SplitColorButton({ slot, label, icon, colors, clearValue, clearLabel, defaultValue }) {
  const state = useEditorValueCommand(slot)
  const [lastValue, setLastValue] = React.useState(() => readStoredColor(slot, colors, clearValue, defaultValue))
  const lower = lastValue.toLowerCase()
  const active = colors.find(([value]) => value.toLowerCase() === lower)
  const isClear = lastValue === clearValue
  const mainValue = active ? active[0] : (isClear ? clearValue : colors[0][0])
  const currentCss = active ? active[1] : 'transparent'
  const apply = (value) => {
    setLastValue(value)
    writeStoredColor(slot, value)
    state.execute(value)
  }
  return (
    <div className="dsh-so-split">
      <button
        type="button"
        className="dsh-so-button dsh-so-split-main"
        disabled={!state.isEnabled}
        title={label}
        aria-label={label}
        onMouseDown={noopMouseDown}
        onClick={() => apply(mainValue)}
      >
        {icon}
        <span className="dsh-so-color-bar" style={{ background: currentCss }} />
      </button>
      <Dropdown
        label=""
        align="end"
        className="dsh-so-split-caret-wrap"
      >
        {(close) => (
          <MenuGroup label={label}>
            <div className="dsh-so-swatches">
              <button
                type="button"
                className={`dsh-so-swatch dsh-so-swatch--none${isClear ? ' is-active' : ''}`}
                title={clearLabel}
                aria-label={clearLabel}
                onMouseDown={noopMouseDown}
                onClick={() => { apply(clearValue); close() }}
              >
                <span aria-hidden="true">⊘</span>
              </button>
              {colors.map(([value, css]) => (
                <button
                  key={value}
                  type="button"
                  className={`dsh-so-swatch${lower === value.toLowerCase() ? ' is-active' : ''}`}
                  style={{ background: css }}
                  title={value}
                  aria-label={value}
                  onMouseDown={noopMouseDown}
                  onClick={() => { apply(value); close() }}
                />
              ))}
            </div>
          </MenuGroup>
        )}
      </Dropdown>
    </div>
  )
}

function formatSizeLabel(halfPoints, labels) {
  if (halfPoints === null || halfPoints === undefined) return labels.fontSize
  const pt = halfPoints / 2
  const chinese = CHINESE_FONT_SIZES[pt]
  if (labels === LABELS.zh && chinese) return chinese
  return Number.isInteger(pt) ? String(pt) : pt.toFixed(1)
}

function ParagraphStyleMenu({ labels }) {
  const style = useParagraphStyle()
  return (
    <MenuGroup label={labels.paragraphStyle}>
      {style.options.map(option => (
        <MenuRow
          key={option.styleId}
          label={option.name}
          active={option.styleId === style.value}
          disabled={!style.isEnabled}
          onSelect={() => style.setValue(option.styleId)}
        />
      ))}
    </MenuGroup>
  )
}

/**
 * Apply one font family to every OOXML script slot in the selection. The
 * high-level `useFontFamily().setValue()` only writes ascii/hAnsi, leaving
 * East Asian text on its previous `w:rFonts/@w:eastAsia` face. The editor
 * surface is the only current API that can write all four slots in one undo
 * step, so use it when available and fall back to the public command.
 * @param {object | null} editor - Editor facade from `useDocxEditor()`.
 * @param {{ isEnabled?: boolean, setValue?: (family: string) => void } | null} font - Public font-family hook result.
 * @param {string} family - Chosen font family.
 * @returns {boolean} Whether a write was attempted.
 */
export function applyFontFamilyToSelection(editor, font, family) {
  if (!editor || !font || font.isEnabled === false || typeof family !== 'string' || family === '') return false
  const surface = editor.surface
  if (surface && typeof surface.setRunProperty === 'function') {
    try {
      const refusal = surface.setRunProperty('rFonts', {
        ascii: family,
        hAnsi: family,
        eastAsia: family,
        cs: family,
      })
      if (refusal === null || refusal === undefined) return true
      console.warn('[dsh-simple-office] the editor refused the font change', refusal)
    } catch (error) {
      console.error('[dsh-simple-office] setting all font script slots failed', error)
    }
  }
  if (typeof font.setValue === 'function') {
    try {
      font.setValue(family)
    } catch (error) {
      console.error('[dsh-simple-office] setting the font family failed', error)
      return false
    }
  }
  return true
}

function FontSelect({ labels, registeredFamilies = [], fontAliases = [] }) {
  const editor = useDocxEditor()
  const font = useFontFamily()
  const common = ['微软雅黑', '宋体', '黑体', '楷体', '仿宋', 'Arial', 'Calibri', 'Times New Roman']
  const available = Array.isArray(font.options) ? font.options : []
  const aliasToFamily = new Map()
  for (const entry of fontAliases) {
    if (entry && typeof entry.alias === 'string' && typeof entry.family === 'string' && entry.alias !== '') {
      aliasToFamily.set(entry.alias.toLowerCase(), entry.family)
    }
  }
  const seen = new Set()
  const candidates = []
  const add = (name) => {
    if (typeof name !== 'string') return
    const key = name.toLowerCase()
    if (key === '' || seen.has(key) || aliasToFamily.has(key)) return
    seen.add(key)
    candidates.push(name)
  }
  for (const name of registeredFamilies) add(name)
  for (const name of common) {
    const match = available.find(option => option.toLowerCase() === name.toLowerCase())
    if (match !== undefined) add(match)
  }
  for (const name of available) add(name)
  const list = candidates.slice(0, Math.max(40, registeredFamilies.length))
  const rawCurrent = typeof font.value === 'string' ? font.value : ''
  const currentLabel = aliasToFamily.get(rawCurrent.toLowerCase()) ?? rawCurrent
  const current = currentLabel.toLowerCase()
  return (
    <Dropdown label={currentLabel || labels.fontFamily} className="dsh-so-select dsh-so-select--font">
      <MenuGroup label={labels.fontFamily}>
        {list.map(name => (
          <MenuRow
            key={name}
            label={name}
            active={name.toLowerCase() === current}
            disabled={!font.isEnabled}
            onSelect={() => applyFontFamilyToSelection(editor, font, name)}
          />
        ))}
      </MenuGroup>
    </Dropdown>
  )
}

function SizeSelect({ labels }) {
  const size = useEditorValueCommand('font.size')
  const options = size.options && size.options.length > 0 ? size.options : [16, 18, 20, 21, 24, 28, 32, 36, 44, 52, 72]
  return (
    <Dropdown label={formatSizeLabel(size.value, labels)} className="dsh-so-select dsh-so-select--size">
      <MenuGroup label={labels.fontSize}>
        {options.map(value => (
          <MenuRow
            key={value}
            label={formatSizeLabel(value, labels)}
            active={value === size.value}
            disabled={!size.isEnabled}
            onSelect={() => size.execute(value)}
          />
        ))}
      </MenuGroup>
    </Dropdown>
  )
}

/**
 * @param {{
 *   locale: string | undefined,
 *   onSave: () => void,
 *   canSave: boolean,
 *   onOpenFontManager: () => void,
 *   registeredFamilies: readonly string[],
 *   fontAliases: readonly { alias: string, family: string }[],
 * }} props - DSH UI locale and the plugin's own save action.
 */
export function MinimalMenubar({ locale, onSave, canSave, onOpenFontManager, registeredFamilies = [], fontAliases = [] }) {
  const labels = String(locale || 'zh').toLowerCase().startsWith('zh') ? LABELS.zh : LABELS.en
  return (
    <div className="dsh-so-menubar" role="toolbar" aria-label={labels.menu}>
      <Dropdown label={labels.menu} icon={ICONS.menu} className="dsh-so-menu-trigger">
        <MenuGroup label={labels.menu}>
          <MenuRow label={labels.save} disabled={!canSave} onSelect={onSave} shortcut="Ctrl+S" />
          <MenuRow label={labels.print} slot="file.print" />
          <MenuRow label={labels.pageSetup} slot="file.pageSetup" />
          <MenuRow
            label={labels.fontManager}
            onSelect={onOpenFontManager}
            disabled={typeof onOpenFontManager !== 'function'}
          />
          <MenuSeparator />
          <MenuRow label={labels.undo} slot="history.undo" />
          <MenuRow label={labels.redo} slot="history.redo" />
          <MenuRow label={labels.painter} slot="format.painter" />
          <MenuRow label={labels.clear} slot="format.clear" />
          <MenuSeparator />
          <MenuRow label={labels.selectAll} command={SELECT_ALL_COMMAND} />
        </MenuGroup>
      </Dropdown>

      <span className="dsh-so-divider" aria-hidden="true" />

      <div className="dsh-so-group-inline dsh-so-history-group">
        <CommandButton slot="history.undo" label={labels.undo} icon={ICONS.undo} />
        <CommandButton slot="history.redo" label={labels.redo} icon={ICONS.redo} />
        <CommandButton slot="format.painter" label={labels.painter} icon={ICONS.painter} />
        <CommandButton slot="format.clear" label={labels.clear} icon={ICONS.clear} />
      </div>

      <span className="dsh-so-divider" aria-hidden="true" />

      <FontSelect labels={labels} registeredFamilies={registeredFamilies} fontAliases={fontAliases} />
      <SizeSelect labels={labels} />

      <CommandButton slot="text.bold" label={labels.bold} icon={ICONS.bold} />
      <SplitColorButton
        slot="text.highlight"
        label={labels.highlight}
        clearValue="none"
        clearLabel={labels.noColor}
        colors={HIGHLIGHT_COLORS}
        defaultValue="yellow"
        icon={ICONS.highlight} />
      <SplitColorButton
        slot="text.color"
        label={labels.fontColor}
        clearValue="auto"
        clearLabel={labels.automatic}
        colors={FONT_COLORS}
        defaultValue="FF0000"
        icon={<span className="dsh-so-glyph dsh-so-glyph--color">A</span>} />

      <Dropdown label={labels.more} icon={ICONS.more} align="end" className="dsh-so-more">
        <MenuGroup label={labels.textStyle}>
          <MenuRow label={labels.italic} slot="text.italic" />
          <MenuRow label={labels.underline} slot="text.underline" />
          <MenuRow label={labels.strike} slot="text.strike" />
          <MenuRow label={labels.superscript} slot="script.super" />
          <MenuRow label={labels.subscript} slot="script.sub" />
        </MenuGroup>
        <MenuSeparator />
        <ParagraphStyleMenu labels={labels} />
        <MenuSeparator />
        <MenuGroup label={labels.insert}>
          <MenuRow label={labels.image} slot="image.insert" />
          <MenuRow label={labels.table} slot="table.insert" shortcut="Ctrl+F12" />
          <MenuRow label={labels.pageBreak} slot="insert.pageBreak" />
          <MenuRow label={labels.sectionBreak} slot="insert.sectionBreakNextPage" />
          <MenuRow label={labels.pageNumbers} slot="insert.pageNumbers" />
          <MenuRow label={labels.header} slot="insert.header" />
          <MenuRow label={labels.footer} slot="insert.footer" />
          <MenuRow label={labels.textBox} slot="insert.textBox" />
          <MenuRow label={labels.toc} slot="insert.toc" />
          <MenuRow label={labels.bookmark} slot="insert.bookmark" />
          <MenuRow label={labels.hyperlink} slot="text.link" />
          <MenuRow label={labels.footnote} slot="insert.footnote" />
          <MenuRow label={labels.endnote} slot="insert.endnote" />
        </MenuGroup>
        <MenuSeparator />
        <MenuGroup label={labels.alignmentGroup}>
          <MenuRow label={labels.alignLeft} slot="alignment.left" />
          <MenuRow label={labels.alignCenter} slot="alignment.center" />
          <MenuRow label={labels.alignRight} slot="alignment.right" />
          <MenuRow label={labels.alignJustify} slot="alignment.justify" />
        </MenuGroup>
        <MenuSeparator />
        <MenuGroup label={labels.listGroup}>
          <MenuRow label={labels.bulletList} slot="list.bullet" />
          <MenuRow label={labels.numberedList} slot="list.numbered" />
          <MenuRow label={labels.decreaseIndent} slot="list.outdent" />
          <MenuRow label={labels.increaseIndent} slot="list.indent" />
        </MenuGroup>
        <MenuSeparator />
        <MenuRow label={labels.paragraph} slot="paragraph.dialog" />
        <MenuRow label="A+" command={INCREASE_FONT_COMMAND} />
        <MenuRow label="A-" command={DECREASE_FONT_COMMAND} />
        <MenuRow label={labels.lineSpacing} slot="list.lineSpacing" />
        <MenuRow label={labels.refreshToc} slot="insert.refreshToc" />
        <MenuRow label={labels.goTo} slot="insert.goToBookmark" />
      </Dropdown>
    </div>
  )
}

/**
 * Restore a saved fixed zoom, or pin the initial auto fit-to-width scale when
 * none is saved. DOCX Editor's `setZoom()` leaves fit mode, so a sidebar
 * resize never rescales the page.
 * @param {string} storageKey - Per-document view-state key.
 */
export function useStableInitialZoom(storageKey) {
  const editor = useDocxEditor()
  const zoom = useZoom()
  const liveRef = React.useRef(false)

  React.useEffect(() => {
    liveRef.current = false
    if (!editor) return undefined
    let cancelled = false
    let firstFrame = null
    let secondFrame = null
    firstFrame = requestAnimationFrame(() => {
      if (cancelled) return
      const stored = readStoredZoom(storageKey)
      if (stored !== null) {
        let applied = false
        try {
          const result = editor.setZoom(stored)
          applied = result ? result.ok !== false : true
        } catch {
          applied = false
        }
        if (applied) {
          secondFrame = requestAnimationFrame(() => {
            if (!cancelled) liveRef.current = true
          })
          return
        }
      }
      const fit = editor.getZoom()
      if (Number.isFinite(fit) && fit > 0) editor.setZoom(fit)
      secondFrame = requestAnimationFrame(() => {
        if (!cancelled) liveRef.current = true
      })
    })
    return () => {
      cancelled = true
      if (firstFrame !== null) cancelAnimationFrame(firstFrame)
      if (secondFrame !== null) cancelAnimationFrame(secondFrame)
      liveRef.current = false
    }
  }, [editor, storageKey])

  // Persist every user zoom change, including the keyboard shortcuts handled
  // by DOCX Editor's Viewport. The two-frame arming above keeps the initial
  // auto-fit from being written back before a restored value settles.
  React.useEffect(() => {
    if (!editor || !liveRef.current) return
    if (!Number.isFinite(zoom.zoom) || zoom.zoom < 0.1 || zoom.zoom > 5) return
    writeStoredZoom(storageKey, zoom.zoom)
  }, [editor, storageKey, zoom.zoom])
}

/**
 * Bottom-right zoom pill: fit width, zoom out, percentage (reset to 100%), zoom in.
 * @param {{ locale: string | undefined }} props - UI locale.
 */
export function ZoomControl({ locale }) {
  const labels = String(locale || 'zh').toLowerCase().startsWith('zh') ? LABELS.zh : LABELS.en
  const editor = useDocxEditor()
  const zoom = useZoom()
  const fitWidth = () => {
    zoom.fitToWidth()
    // Leaving fit mode immediately pins the computed scale against future resizes.
    const fitted = editor?.getZoom()
    if (editor && Number.isFinite(fitted) && fitted > 0) editor.setZoom(fitted)
  }
  const percent = Number.isFinite(zoom.zoom) ? `${Math.round(zoom.zoom * 100)}%` : '100%'
  return (
    <div className="dsh-simple-office-zoom" role="group" aria-label={labels.fontSize}>
      <button
        type="button"
        className="dsh-simple-office-zoom-btn"
        title={labels.fit || 'Fit width'}
        aria-label={labels.fit || 'Fit width'}
        onMouseDown={noopMouseDown}
        onClick={fitWidth}
      >
        {ICONS.fit}
      </button>
      <button
        type="button"
        className="dsh-simple-office-zoom-btn"
        title={labels.zoomOut || 'Zoom out'}
        aria-label={labels.zoomOut || 'Zoom out'}
        disabled={!zoom.canZoomOut}
        onMouseDown={noopMouseDown}
        onClick={() => zoom.zoomOut()}
      >
        <span aria-hidden="true">−</span>
      </button>
      <button
        type="button"
        className="dsh-simple-office-zoom-value"
        title={labels.resetZoom || 'Reset to 100%'}
        onMouseDown={noopMouseDown}
        onClick={() => zoom.reset()}
      >
        {percent}
      </button>
      <button
        type="button"
        className="dsh-simple-office-zoom-btn"
        title={labels.zoomIn || 'Zoom in'}
        aria-label={labels.zoomIn || 'Zoom in'}
        disabled={!zoom.canZoomIn}
        onMouseDown={noopMouseDown}
        onClick={() => zoom.zoomIn()}
      >
        <span aria-hidden="true">+</span>
      </button>
    </div>
  )
}
