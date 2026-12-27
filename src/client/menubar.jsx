/**
 * A compact, single-row formatting bar for the right sidebar.
 *
 * Order and visual language follow the requested minimal ribbon: 菜单 ▼ | undo redo
 * painter clear | font size B highlight font color | ⋯ 更多.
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

const LABELS = {
  zh: {
    menu: '菜单', insert: '插入', more: '更多',
    save: '保存', print: '打印', pageSetup: '页面设置', selectAll: '全选',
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
    save: 'Save', print: 'Print', pageSetup: 'Page setup', selectAll: 'Select all',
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

const ICONS = {
  menu: <Icon className="dsh-so-icon"><path d="M4 7h16M4 12h16M4 17h16" /></Icon>,
  undo: <Icon className="dsh-so-icon"><path d="M9 14 4 9l5-5" /><path d="M4 9h10a6 6 0 0 1 0 12h-2" /></Icon>,
  redo: <Icon className="dsh-so-icon"><path d="m15 14 5-5-5-5" /><path d="M20 9H10a6 6 0 0 0 0 12h2" /></Icon>,
  clear: <Icon className="dsh-so-icon"><path d="M6 19h12" /><path d="m8 15 8-8-3-3-8 8 3 3Z" /><path d="m11 8 3 3" /><path d="m14 11 4-4a2 2 0 0 0-3-3l-4 4" /></Icon>,
  painter: <Icon className="dsh-so-icon"><path d="m14 4 6 6-4 4-6-6 4-4Z" /><path d="m10 8-5 5 3 3 5-5" /><path d="m8 16-2 4 4-2" /></Icon>,
  more: <Icon className="dsh-so-icon"><circle cx="5" cy="12" r="1.2" fill="currentColor" stroke="none" /><circle cx="12" cy="12" r="1.2" fill="currentColor" stroke="none" /><circle cx="19" cy="12" r="1.2" fill="currentColor" stroke="none" /></Icon>,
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
        <span className="dsh-so-caret" aria-hidden="true">▾</span>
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

function SplitColorButton({ slot, label, icon, colors, clearValue, clearLabel }) {
  const state = useEditorValueCommand(slot)
  const current = typeof state.value === 'string' ? state.value : ''
  const lower = current.toLowerCase()
  const active = colors.find(([value]) => value.toLowerCase() === lower)
  const currentHex = /^[0-9A-Fa-f]{6}$/u.test(current) ? current : null
  // text.color stores a 6-hex value; text.highlight stores an ST_HighlightColor name.
  const useCurrentHex = slot === 'text.color' && currentHex !== null
  const mainValue = active ? active[0] : (useCurrentHex ? currentHex : colors[0][0])
  const currentCss = active ? active[1] : (useCurrentHex ? `#${currentHex}` : 'transparent')
  const apply = (value) => {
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
                className="dsh-so-swatch dsh-so-swatch--none"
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

function FontSelect({ labels }) {
  const font = useFontFamily()
  const common = ['微软雅黑', '宋体', '黑体', '楷体', '仿宋', 'Arial', 'Calibri', 'Times New Roman']
  const candidates = [...common.filter(name => font.options.includes(name)), ...font.options.filter(name => !common.includes(name))]
  const list = candidates.slice(0, 30)
  return (
    <Dropdown label={font.value || labels.fontFamily} className="dsh-so-select dsh-so-select--font">
      <MenuGroup label={labels.fontFamily}>
        {list.map(name => (
          <MenuRow
            key={name}
            label={name}
            active={name === font.value}
            disabled={!font.isEnabled}
            onSelect={() => font.setValue(name)}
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
 * }} props - DSH UI locale and the plugin's own save action.
 */
export function MinimalMenubar({ locale, onSave, canSave }) {
  const labels = String(locale || 'zh').toLowerCase().startsWith('zh') ? LABELS.zh : LABELS.en
  return (
    <div className="dsh-so-menubar" role="toolbar" aria-label={labels.menu}>
      <Dropdown label={labels.menu} icon={ICONS.menu} className="dsh-so-menu-trigger">
        <MenuGroup label={labels.menu}>
          <MenuRow label={labels.save} disabled={!canSave} onSelect={onSave} shortcut="Ctrl+S" />
          <MenuRow label={labels.print} slot="file.print" />
          <MenuRow label={labels.pageSetup} slot="file.pageSetup" />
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

      <FontSelect labels={labels} />
      <SizeSelect labels={labels} />

      <CommandButton slot="text.bold" label={labels.bold} icon={<span className="dsh-so-glyph dsh-so-glyph--bold">B</span>} />
      <SplitColorButton
        slot="text.highlight"
        label={labels.highlight}
        clearValue="none"
        clearLabel={labels.noColor}
        colors={HIGHLIGHT_COLORS}
        icon={<Icon className="dsh-so-icon"><path d="m9 14 7-7 3 3-7 7H9v-3Z" /><path d="M5 20h14" /></Icon>} />
      <SplitColorButton
        slot="text.color"
        label={labels.fontColor}
        clearValue="auto"
        clearLabel={labels.automatic}
        colors={FONT_COLORS}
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
 * Pin the initial auto fit-to-width zoom, then let only explicit user actions change it.
 * DOCX Editor's `setZoom()` leaves fit mode, so a sidebar resize never rescales the page.
 */
export function useStableInitialZoom() {
  const editor = useDocxEditor()
  React.useEffect(() => {
    if (!editor) return undefined
    const frame = requestAnimationFrame(() => {
      const fit = editor.getZoom()
      if (Number.isFinite(fit) && fit > 0) editor.setZoom(fit)
    })
    return () => cancelAnimationFrame(frame)
  }, [editor])
}

/** Bottom-right zoom pill: fit width, zoom out, percentage (reset to 100%), zoom in. */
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
