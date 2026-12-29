/**
 * A compact formatting bar for the right sidebar.
 *
 * The top-left 菜单 controls the insert hierarchy; the rest is a responsive row of
 * quick controls. Quick icons that do not fit move behind a "..." toggle and wrap
 * into a row beneath the quick icons when expanded. Menu icons are adapted from
 * Microsoft Fluent UI System Icons 1.1.348 (MIT); see THIRD_PARTY_NOTICES.md.
 * All editor commands go through DOCX Editor's command hooks so active/disabled
 * states and execution stay in sync with the document.
 */
import * as React from 'react'
import { createPortal } from 'react-dom'
import {
  ImageInsertTrigger,
  useDocxEditor,
  useEditorCommand,
  useEditorSnapshot,
  useEditorValueCommand,
  useFontFamily,
  useZoom,
} from '@docx-editor.dev/react'
import {
  readStoredQuickExpanded,
  readStoredZoom,
  writeStoredQuickExpanded,
  writeStoredZoom,
} from './view-state.js'

const LABELS = {
  zh: {
    menu: '菜单', insert: '插入', fontManager: '字体管理...',
    undo: '撤销', redo: '重做', clear: '清除格式', painter: '格式刷',
    image: '图片', table: '表格', chart: '图表', textBox: '文本框',
    breaks: '分页与分节', pageBreak: '分页符',
    sectionBreakNextPage: '下一页分节符', sectionBreakContinuous: '连续分节符',
    pageNumbers: '页码', pageNumber: '当前页码', totalPages: '总页数',
    pageXofY: '第 X 页，共 Y 页', sectionPages: '本节页数',
    header: '页眉', footer: '页脚', bookmark: '书签',
    hyperlink: '超链接', toc: '目录', footnote: '脚注', endnote: '尾注',
    bold: '加粗', italic: '倾斜', underline: '下划线', strike: '删除线',
    highlight: '底纹颜色', fontColor: '字体颜色',
    alignLeft: '左对齐', alignCenter: '居中', alignRight: '右对齐', alignJustify: '两端对齐',
    chartColumn: '柱形图', chartBar: '条形图', chartLine: '折线图', chartPie: '饼图',
    chartDoughnut: '圆环图', chartArea: '面积图', chartRadar: '雷达图', chartScatter: '散点图',
    fontFamily: '字体', fontSize: '字号',
    noColor: '无颜色', automatic: '自动',
    showHidden: '显示隐藏的快捷图标', hideHidden: '收起隐藏的快捷图标',
    goTo: '定位到书签', refreshToc: '更新目录',
    zoom: '缩放', fit: '适应宽度', zoomIn: '放大', zoomOut: '缩小', resetZoom: '恢复 100%',
  },
  en: {
    menu: 'Menu', insert: 'Insert', fontManager: 'Font manager...',
    undo: 'Undo', redo: 'Redo', clear: 'Clear formatting', painter: 'Format painter',
    image: 'Image', table: 'Table', chart: 'Chart', textBox: 'Text box',
    breaks: 'Breaks', pageBreak: 'Page break',
    sectionBreakNextPage: 'Section break (next page)', sectionBreakContinuous: 'Section break (continuous)',
    pageNumbers: 'Page numbers', pageNumber: 'Current page', totalPages: 'Total pages',
    pageXofY: 'Page X of Y', sectionPages: 'Section pages',
    header: 'Header', footer: 'Footer', bookmark: 'Bookmark',
    hyperlink: 'Link', toc: 'Table of contents', footnote: 'Footnote', endnote: 'Endnote',
    bold: 'Bold', italic: 'Italic', underline: 'Underline', strike: 'Strikethrough',
    highlight: 'Highlight color', fontColor: 'Font color',
    alignLeft: 'Align left', alignCenter: 'Center', alignRight: 'Align right', alignJustify: 'Justify',
    chartColumn: 'Column chart', chartBar: 'Bar chart', chartLine: 'Line chart', chartPie: 'Pie chart',
    chartDoughnut: 'Doughnut chart', chartArea: 'Area chart', chartRadar: 'Radar chart', chartScatter: 'Scatter chart',
    fontFamily: 'Font', fontSize: 'Size',
    noColor: 'No color', automatic: 'Automatic',
    showHidden: 'Show hidden quick icons', hideHidden: 'Hide quick icons',
    goTo: 'Go to bookmark', refreshToc: 'Refresh TOC',
    zoom: 'Zoom', fit: 'Fit width', zoomIn: 'Zoom in', zoomOut: 'Zoom out', resetZoom: 'Reset to 100%',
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

/** Quick controls in display order. Only icons may move into the overflow row. */
const QUICK_HISTORY_SPECS = [
  { id: 'undo', kind: 'command', slot: 'history.undo', labelKey: 'undo', iconKey: 'undo' },
  { id: 'redo', kind: 'command', slot: 'history.redo', labelKey: 'redo', iconKey: 'redo' },
  { id: 'painter', kind: 'command', slot: 'format.painter', labelKey: 'painter', iconKey: 'painter' },
  { id: 'clear', kind: 'command', slot: 'format.clear', labelKey: 'clear', iconKey: 'clear' },
]

const QUICK_FORMAT_SPECS = [
  { id: 'bold', kind: 'command', slot: 'text.bold', labelKey: 'bold', iconKey: 'bold' },
  {
    id: 'highlight', kind: 'color', slot: 'text.highlight', labelKey: 'highlight', iconKey: 'highlight',
    colors: HIGHLIGHT_COLORS, clearValue: 'none', clearLabelKey: 'noColor', defaultValue: 'yellow',
  },
  {
    id: 'fontColor', kind: 'color', slot: 'text.color', labelKey: 'fontColor', iconKey: 'fontColor',
    colors: FONT_COLORS, clearValue: 'auto', clearLabelKey: 'automatic', defaultValue: 'FF0000',
  },
  { id: 'italic', kind: 'command', slot: 'text.italic', labelKey: 'italic', iconKey: 'italic' },
  { id: 'underline', kind: 'command', slot: 'text.underline', labelKey: 'underline', iconKey: 'underline' },
  { id: 'strike', kind: 'command', slot: 'text.strike', labelKey: 'strike', iconKey: 'strike' },
  { id: 'alignLeft', kind: 'command', slot: 'alignment.left', labelKey: 'alignLeft', iconKey: 'alignLeft' },
  { id: 'alignCenter', kind: 'command', slot: 'alignment.center', labelKey: 'alignCenter', iconKey: 'alignCenter' },
  { id: 'alignRight', kind: 'command', slot: 'alignment.right', labelKey: 'alignRight', iconKey: 'alignRight' },
  { id: 'alignJustify', kind: 'command', slot: 'alignment.justify', labelKey: 'alignJustify', iconKey: 'alignJustify' },
]

const QUICK_ICON_SPECS = [...QUICK_HISTORY_SPECS, ...QUICK_FORMAT_SPECS]
const QUICK_HISTORY_COUNT = QUICK_HISTORY_SPECS.length
const QUICK_ICON_COUNT = QUICK_ICON_SPECS.length

const INSERT_CHART_ITEMS = [
  ['columnClustered', 'chartColumn'],
  ['barClustered', 'chartBar'],
  ['line', 'chartLine'],
  ['area', 'chartArea'],
  ['pie', 'chartPie'],
  ['doughnut', 'chartDoughnut'],
  ['radar', 'chartRadar'],
  ['scatter', 'chartScatter'],
].map(([chartType, labelKey]) => ({
  labelKey,
  command: { type: 'insertChart', chartType },
}))

const INSERT_PAGE_FIELD_ITEMS = [
  ['pageNumber', 'PAGE'],
  ['totalPages', 'NUMPAGES'],
  ['pageXofY', 'PAGE_X_OF_Y'],
  ['sectionPages', 'SECTIONPAGES'],
].map(([labelKey, field]) => ({
  labelKey,
  command: { type: 'insertPageField', field },
}))

const INSERT_BREAK_ITEMS = [
  { labelKey: 'pageBreak', slot: 'insert.pageBreak' },
  { labelKey: 'sectionBreakNextPage', slot: 'insert.sectionBreakNextPage' },
  { labelKey: 'sectionBreakContinuous', slot: 'insert.sectionBreakContinuous' },
]
const INSERT_TABLE_PROBE = { type: 'insertTable', rows: 1, cols: 1 }

const CloseMenuContext = React.createContext(() => {})
const MenuPortalContext = React.createContext(null)

const SUBMENU_OPEN_DELAY = 120
const SUBMENU_CLOSE_DELAY = 220
const SUBMENU_THEME_VARIABLES = [
  '--doc-surface',
  '--doc-border',
  '--doc-border-light',
  '--doc-text',
  '--doc-text-muted',
  '--doc-bg-hover',
  '--doc-primary',
  '--doc-focus-ring',
  '--doc-shadow-lg',
  '--doc-font-ui',
]
const QUICK_ICON_GAP = 2
const LAST_COLOR_PREFIX = 'dsh-simple-office:last-color:'

/**
 * Choose the largest prefix of quick icons that fits next to the fixed font and
 * size controls, reserving the final slot for the overflow toggle when needed.
 * @param {{
 *   available: number,
 *   historyWidths: readonly number[],
 *   formatWidths: readonly number[],
 *   fixedWidths: readonly number[],
 *   toggleWidth: number,
 *   separatorWidth: number,
 *   gap?: number,
 * }} input - Measured widths in CSS pixels.
 * @returns {{ visibleCount: number, showToggle: boolean, width: number }} The prefix that fits.
 */
export function computeQuickLayout({
  available,
  historyWidths,
  formatWidths,
  fixedWidths,
  toggleWidth,
  separatorWidth,
  gap = QUICK_ICON_GAP,
}) {
  const totalIcons = historyWidths.length + formatWidths.length
  const layoutFor = (iconCount) => {
    const historyCount = Math.min(iconCount, historyWidths.length)
    const formatCount = Math.max(0, iconCount - historyWidths.length)
    const widths = [
      ...historyWidths.slice(0, historyCount),
      ...(historyCount > 0 ? [separatorWidth] : []),
      ...fixedWidths,
      ...formatWidths.slice(0, formatCount),
      ...(iconCount < totalIcons ? [toggleWidth] : []),
    ]
    const width = widths.reduce((sum, value) => sum + value, 0)
      + Math.max(0, widths.length - 1) * gap
    return { width, showToggle: iconCount < totalIcons }
  }
  if (!Number.isFinite(available) || available <= 0) {
    const layout = layoutFor(totalIcons)
    return { visibleCount: totalIcons, ...layout }
  }
  for (let iconCount = totalIcons; iconCount >= 0; iconCount -= 1) {
    const layout = layoutFor(iconCount)
    if (layout.width <= available) return { visibleCount: iconCount, ...layout }
  }
  const fallback = layoutFor(0)
  return { visibleCount: 0, ...fallback }
}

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
  italic: <FluentIcon><path d="M16 3C16.2761 3 16.5 3.22386 16.5 3.5C16.5 3.77614 16.2761 4 16 4H12.843L8.227 16H11.5C11.7761 16 12 16.2239 12 16.5C12 16.7761 11.7761 17 11.5 17H4C3.72386 17 3.5 16.7761 3.5 16.5C3.5 16.2239 3.72386 16 4 16H7.156L11.771 4H8.5C8.22386 4 8 3.77614 8 3.5C8 3.22386 8.22386 3 8.5 3H16Z" /></FluentIcon>,
  underline: <FluentIcon><path d="M6 3.5C6 3.22386 5.77614 3 5.5 3C5.22386 3 5 3.22386 5 3.5V9.95455C5 12.7363 7.23385 15 10 15C12.7661 15 15 12.7363 15 9.95455V3.5C15 3.22386 14.7761 3 14.5 3C14.2239 3 14 3.22386 14 3.5V9.95455C14 12.1935 12.2044 14 10 14C7.79559 14 6 12.1935 6 9.95455V3.5ZM5 16.5C5 16.2239 5.22386 16 5.5 16H14.5C14.7761 16 15 16.2239 15 16.5C15 16.7761 14.7761 17 14.5 17H5.5C5.22386 17 5 16.7761 5 16.5Z" /></FluentIcon>,
  strike: <FluentIcon><path d="M6.52795 4.0264C7.42823 3.40313 8.65353 3 10.0001 3C12.6884 3 14.3259 4.43446 14.9001 5.2C15.0657 5.42091 15.021 5.73431 14.8001 5.9C14.5791 6.06569 14.2657 6.02091 14.1001 5.8C13.6742 5.23221 12.3117 4 10.0001 4C8.84657 4 7.82188 4.34687 7.09716 4.8486C6.35928 5.35944 6.00005 5.9758 6.00005 6.5C6.00005 7.40887 6.43221 7.98368 7.16703 8.43273C7.5285 8.65363 7.95091 8.83593 8.4155 9H6.23017C5.49804 8.43014 5.00005 7.63702 5.00005 6.5C5.00005 5.5242 5.64083 4.64056 6.52795 4.0264ZM16.5 10C16.7761 10 17 10.2239 17 10.5C17 10.7761 16.7761 11 16.5 11H13.7699C14.5021 11.5699 15.0001 12.363 15.0001 13.5C15.0001 14.7277 14.2789 15.6202 13.3235 16.1812C12.3776 16.7366 11.1598 17 10.0001 17C8.87386 17 7.92209 16.8723 7.10718 16.5218C6.27999 16.166 5.63015 15.5965 5.08403 14.7774C4.93085 14.5476 4.99294 14.2372 5.2227 14.084C5.45247 13.9308 5.7629 13.9929 5.91608 14.2226C6.36995 14.9035 6.87636 15.334 7.5023 15.6032C8.14051 15.8777 8.93875 16 10.0001 16C11.0278 16 12.0601 15.7634 12.8172 15.3188C13.5649 14.8798 14.0001 14.2723 14.0001 13.5C14.0001 12.5911 13.5679 12.0163 12.8331 11.5673C12.4716 11.3464 12.0492 11.1641 11.5846 11H3.5C3.22386 11 3 10.7761 3 10.5C3 10.2239 3.22386 10 3.5 10H16.5Z" /></FluentIcon>,
  alignLeft: <FluentIcon><path d="M2 4.5C2 4.22386 2.22386 4 2.5 4H13.5C13.7761 4 14 4.22386 14 4.5C14 4.77614 13.7761 5 13.5 5H2.5C2.22386 5 2 4.77614 2 4.5ZM2 9.5C2 9.22386 2.22386 9 2.5 9H17.5C17.7761 9 18 9.22386 18 9.5C18 9.77614 17.7761 10 17.5 10H2.5C2.22386 10 2 9.77614 2 9.5ZM2.5 14C2.22386 14 2 14.2239 2 14.5C2 14.7761 2.22386 15 2.5 15H11.5C11.7761 15 12 14.7761 12 14.5C12 14.2239 11.7761 14 11.5 14H2.5Z" /></FluentIcon>,
  alignCenter: <FluentIcon><path d="M4 4.5C4 4.22386 4.22386 4 4.5 4H15.5C15.7761 4 16 4.22386 16 4.5C16 4.77614 15.7761 5 15.5 5H4.5C4.22386 5 4 4.77614 4 4.5ZM2 9.5C2 9.22386 2.22386 9 2.5 9H17.5C17.7761 9 18 9.22386 18 9.5C18 9.77614 17.7761 10 17.5 10H2.5C2.22386 10 2 9.77614 2 9.5ZM6.5 14C6.22386 14 6 14.2239 6 14.5C6 14.7761 6.22386 15 6.5 15H13.5C13.7761 15 14 14.7761 14 14.5C14 14.2239 13.7761 14 13.5 14H6.5Z" /></FluentIcon>,
  alignRight: <FluentIcon><path d="M6 4.5C6 4.22386 6.22386 4 6.5 4H17.5C17.7761 4 18 4.22386 18 4.5C18 4.77614 17.7761 5 17.5 5H6.5C6.22386 5 6 4.77614 6 4.5ZM2 9.5C2 9.22386 2.22386 9 2.5 9H17.5C17.7761 9 18 9.22386 18 9.5C18 9.77614 17.7761 10 17.5 10H2.5C2.22386 10 2 9.77614 2 9.5ZM9.5 14C9.22386 14 9 14.2239 9 14.5C9 14.7761 9.22386 15 9.5 15H17.5C17.7761 15 18 14.7761 18 14.5C18 14.2239 17.7761 14 17.5 14H9.5Z" /></FluentIcon>,
  alignJustify: <FluentIcon><path d="M2 4.5C2 4.22386 2.22386 4 2.5 4H17.5C17.7761 4 18 4.22386 18 4.5C18 4.77614 17.7761 5 17.5 5H2.5C2.22386 5 2 4.77614 2 4.5ZM2 9.5C2 9.22386 2.22386 9 2.5 9H17.5C17.7761 9 18 9.22386 18 9.5C18 9.77614 17.7761 10 17.5 10H2.5C2.22386 10 2 9.77614 2 9.5ZM2.5 14C2.22386 14 2 14.2239 2 14.5C2 14.7761 2.22386 15 2.5 15H17.5C17.7761 15 18 14.7761 18 14.5C18 14.2239 17.7761 14 17.5 14H2.5Z" /></FluentIcon>,
  fontColor: <span className="dsh-so-glyph dsh-so-glyph--color" aria-hidden="true">A</span>,
  more: <FluentIcon><path d="M6.25 10a1.25 1.25 0 1 1-2.5 0 1.25 1.25 0 0 1 2.5 0m5 0a1.25 1.25 0 1 1-2.5 0 1.25 1.25 0 0 1 2.5 0M15 11.25a1.25 1.25 0 1 0 0-2.5 1.25 1.25 0 0 0 0 2.5" /></FluentIcon>,
  chevron: <FluentIcon><path d="M15.85 7.65c.2.2.2.5 0 .7l-5.46 5.49a.55.55 0 0 1-.78 0L4.15 8.35a.5.5 0 1 1 .7-.7L10 12.8l5.15-5.16c.2-.2.5-.2.7 0" /></FluentIcon>,
  fit: <Icon className="dsh-so-icon"><path d="M8 3H3v5M16 3h5v5M3 16v5h5M21 16v5h-5" /></Icon>,
}

function Dropdown({
  label,
  icon,
  children,
  align = 'start',
  className = '',
  onTriggerPointerDown,
  onTriggerFocus,
  onTriggerClick,
}) {
  const [open, setOpen] = React.useState(false)
  const rootRef = React.useRef(null)
  const portalsRef = React.useRef(new Set())
  const close = React.useCallback(() => setOpen(false), [])
  const registerPortal = React.useCallback((element) => {
    portalsRef.current.add(element)
    return () => {
      portalsRef.current.delete(element)
    }
  }, [])
  React.useEffect(() => {
    if (!open) return undefined
    const onDown = (event) => {
      const target = event.target
      const inside = (rootRef.current && rootRef.current.contains(target)) ||
        [...portalsRef.current].some(portal => portal.contains(target))
      if (!inside) setOpen(false)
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
        aria-label={label || undefined}
        aria-haspopup="menu"
        aria-expanded={open}
        onPointerDown={onTriggerPointerDown}
        onFocus={onTriggerFocus}
        onMouseDown={noopMouseDown}
        onClick={() => {
          onTriggerClick?.()
          setOpen(value => !value)
        }}
      >
        {icon}
        <span>{label}</span>
        <span className="dsh-so-caret" aria-hidden="true">{ICONS.chevron}</span>
      </button>
      {open ? (
        <CloseMenuContext.Provider value={close}>
          <MenuPortalContext.Provider value={registerPortal}>
            <div className={`dsh-so-dropdown dsh-so-dropdown--${align}`} role="menu">
              {typeof children === 'function' ? children(close) : children}
            </div>
          </MenuPortalContext.Provider>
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

function MenuNavRow({
  label,
  onSelect,
  open = false,
  inline = false,
  onMouseEnter,
  onMouseLeave,
  ariaControls,
  rowRef,
}) {
  return (
    <button
      ref={rowRef}
      type="button"
      role="menuitem"
      className={`dsh-so-row dsh-so-nav-row${open ? ' is-open' : ''}`}
      aria-haspopup="menu"
      aria-expanded={open}
      aria-controls={ariaControls}
      onMouseDown={noopMouseDown}
      onMouseEnter={onMouseEnter}
      onMouseLeave={onMouseLeave}
      onClick={onSelect}
    >
      <span className="dsh-so-row-label">{label}</span>
      <span
        className={`dsh-so-row-caret${inline && open ? '' : ' dsh-so-row-caret--forward'}`}
        aria-hidden="true"
      >
        {ICONS.chevron}
      </span>
    </button>
  )
}

function ImageMenuRow({ label }) {
  const close = React.useContext(CloseMenuContext)
  return (
    <ImageInsertTrigger asChild>
      <button
        type="button"
        role="menuitem"
        className="dsh-so-row"
        onClickCapture={close}
      >
        <span className="dsh-so-row-label">{label}</span>
      </button>
    </ImageInsertTrigger>
  )
}

/** A 6×6 table-size picker for the third level of the insert hierarchy. */
function TableGridPicker({ labels }) {
  const editor = useDocxEditor()
  const close = React.useContext(CloseMenuContext)
  const probe = useEditorCommand(INSERT_TABLE_PROBE)
  const [size, setSize] = React.useState({ rows: 2, cols: 2 })
  return (
    <div className="dsh-so-table-picker" role="group" aria-label={labels.table}>
      <div className="dsh-so-table-grid">
        {Array.from({ length: 6 }, (_, rowIndex) => {
          const rows = rowIndex + 1
          return Array.from({ length: 6 }, (_, columnIndex) => {
            const cols = columnIndex + 1
            const active = rows <= size.rows && cols <= size.cols
            return (
              <button
                key={`${rows}x${cols}`}
                type="button"
                role="menuitem"
                className={`dsh-so-table-cell${active ? ' is-active' : ''}`}
                aria-label={`${rows} × ${cols}`}
                title={`${rows} × ${cols}`}
                disabled={!probe.isEnabled}
                onMouseDown={noopMouseDown}
                onMouseEnter={() => setSize({ rows, cols })}
                onFocus={() => setSize({ rows, cols })}
                onClick={() => {
                  if (!editor) return
                  const command = { type: 'insertTable', rows, cols }
                  if (!editor.can(command).ok) return
                  editor.exec(command)
                  editor.focus?.()
                  close()
                }}
              >
                <span aria-hidden="true" />
              </button>
            )
          })
        })}
      </div>
      <div className="dsh-so-table-size" aria-live="polite">{size.rows} × {size.cols}</div>
    </div>
  )
}

/**
 * A submenu row whose flyout opens on hover. The flyout is portaled so a narrow
 * sidebar does not clip it; click still opens it for touch and keyboard users.
 */
function HoverSubmenu({ label, open, onOpen, onClose, children }) {
  const rowRef = React.useRef(null)
  const hostRef = React.useRef(null)
  const flyoutRef = React.useRef(null)
  const openTimerRef = React.useRef(null)
  const closeTimerRef = React.useRef(null)
  const registerPortal = React.useContext(MenuPortalContext)
  const flyoutId = React.useId()
  const [position, setPosition] = React.useState(null)

  const clearOpenTimer = () => {
    if (openTimerRef.current !== null) {
      clearTimeout(openTimerRef.current)
      openTimerRef.current = null
    }
  }
  const clearCloseTimer = () => {
    if (closeTimerRef.current !== null) {
      clearTimeout(closeTimerRef.current)
      closeTimerRef.current = null
    }
  }
  const cancelOpen = () => clearOpenTimer()
  const cancelClose = () => clearCloseTimer()
  const openNow = () => {
    cancelOpen()
    cancelClose()
    onOpen()
  }
  const scheduleOpen = () => {
    cancelClose()
    if (open) return
    cancelOpen()
    openTimerRef.current = setTimeout(() => {
      openTimerRef.current = null
      onOpen()
    }, SUBMENU_OPEN_DELAY)
  }
  const scheduleClose = () => {
    cancelOpen()
    cancelClose()
    closeTimerRef.current = setTimeout(() => {
      closeTimerRef.current = null
      onClose()
    }, SUBMENU_CLOSE_DELAY)
  }

  React.useEffect(() => () => {
    cancelOpen()
    cancelClose()
  }, [])

  React.useEffect(() => {
    if (!open) setPosition(null)
  }, [open])

  React.useLayoutEffect(() => {
    if (!open) return undefined
    const row = rowRef.current
    const host = hostRef.current
    const flyout = flyoutRef.current
    if (!row || !host || !flyout) return undefined
    const styles = window.getComputedStyle(row)
    for (const name of SUBMENU_THEME_VARIABLES) {
      const value = styles.getPropertyValue(name).trim()
      if (value) host.style.setProperty(name, value)
    }
    if (styles.font) host.style.font = styles.font
    else {
      if (styles.fontFamily) host.style.fontFamily = styles.fontFamily
      if (styles.fontSize) host.style.fontSize = styles.fontSize
      if (styles.fontWeight) host.style.fontWeight = styles.fontWeight
      if (styles.lineHeight) host.style.lineHeight = styles.lineHeight
    }
    if (styles.color) host.style.color = styles.color

    const updatePosition = () => {
      const rowRect = row.getBoundingClientRect()
      const flyoutRect = flyout.getBoundingClientRect()
      const margin = 8
      let left = rowRect.right + 4
      if (left + flyoutRect.width > window.innerWidth - margin) {
        left = rowRect.left - flyoutRect.width - 4
      }
      left = Math.max(margin, Math.min(left, window.innerWidth - flyoutRect.width - margin))
      let top = rowRect.top
      if (top + flyoutRect.height > window.innerHeight - margin) {
        top = window.innerHeight - flyoutRect.height - margin
      }
      top = Math.max(margin, top)
      setPosition({ top, left })
    }
    updatePosition()
    window.addEventListener('resize', updatePosition)
    const scrollParent = row.closest('.dsh-so-dropdown')
    scrollParent?.addEventListener('scroll', updatePosition)
    const ResizeObserverCtor = window.ResizeObserver
    let observer = null
    if (typeof ResizeObserverCtor === 'function') {
      observer = new ResizeObserverCtor(updatePosition)
      observer.observe(row)
      if (scrollParent) observer.observe(scrollParent)
    }
    const cleanupPortal = registerPortal ? registerPortal(flyout) : null
    return () => {
      window.removeEventListener('resize', updatePosition)
      scrollParent?.removeEventListener('scroll', updatePosition)
      observer?.disconnect()
      cleanupPortal?.()
    }
  }, [open, registerPortal])

  return (
    <>
      <MenuNavRow
        label={label}
        rowRef={rowRef}
        open={open}
        ariaControls={open ? flyoutId : undefined}
        onSelect={openNow}
        onMouseEnter={scheduleOpen}
        onMouseLeave={scheduleClose}
      />
      {open ? createPortal(
        <div ref={hostRef} className="dsh-simple-office-editor-host dsh-simple-office-flyout-host">
          <div
            ref={flyoutRef}
            id={flyoutId}
            className="dsh-so-flyout"
            role="menu"
            aria-label={label}
            style={position ? { top: position.top, left: position.left } : { visibility: 'hidden' }}
            onMouseEnter={() => {
              cancelOpen()
              cancelClose()
            }}
            onMouseLeave={scheduleClose}
          >
            {children}
          </div>
        </div>,
        document.body,
      ) : null}
    </>
  )
}

/**
 * Insert menu content. Hovering "插入" expands its items inline; rows with a
 * third level open a flyout without replacing the parent list.
 */
function InsertMenu({ labels }) {
  const [insertOpen, setInsertOpen] = React.useState(false)
  const [openSubmenu, setOpenSubmenu] = React.useState(null)
  const insertMenuId = React.useId()
  const submenu = id => ({
    open: openSubmenu === id,
    onOpen: () => setOpenSubmenu(id),
    onClose: () => setOpenSubmenu(current => current === id ? null : current),
  })

  return (
    <div className="dsh-so-inline-submenu" onMouseEnter={() => setInsertOpen(true)}>
      <MenuNavRow
        label={labels.insert}
        inline
        open={insertOpen}
        ariaControls={insertOpen ? insertMenuId : undefined}
        onSelect={() => setInsertOpen(true)}
      />
      {insertOpen ? (
        <div id={insertMenuId} className="dsh-so-inline-children" role="menu" aria-label={labels.insert}>
          <ImageMenuRow label={labels.image} />
          <HoverSubmenu label={labels.table} {...submenu('table')}>
            <TableGridPicker labels={labels} />
          </HoverSubmenu>
          <HoverSubmenu label={labels.chart} {...submenu('chart')}>
            {INSERT_CHART_ITEMS.map(item => (
              <MenuRow key={item.labelKey} label={labels[item.labelKey]} command={item.command} />
            ))}
          </HoverSubmenu>
          <MenuRow label={labels.textBox} slot="insert.textBox" />
          <MenuSeparator />
          <HoverSubmenu label={labels.pageNumbers} {...submenu('pageNumbers')}>
            {INSERT_PAGE_FIELD_ITEMS.map(item => (
              <MenuRow key={item.labelKey} label={labels[item.labelKey]} command={item.command} />
            ))}
          </HoverSubmenu>
          <MenuRow label={labels.header} slot="insert.header" />
          <MenuRow label={labels.footer} slot="insert.footer" />
          <HoverSubmenu label={labels.breaks} {...submenu('breaks')}>
            {INSERT_BREAK_ITEMS.map(item => (
              <MenuRow key={item.labelKey} label={labels[item.labelKey]} slot={item.slot} />
            ))}
          </HoverSubmenu>
          <MenuSeparator />
          <MenuRow label={labels.hyperlink} slot="text.link" />
          <MenuRow label={labels.bookmark} slot="insert.bookmark" />
          <MenuRow label={labels.goTo} slot="insert.goToBookmark" />
          <MenuRow label={labels.toc} slot="insert.toc" />
          <MenuRow label={labels.refreshToc} slot="insert.refreshToc" />
          <MenuSeparator />
          <MenuRow label={labels.footnote} slot="insert.footnote" />
          <MenuRow label={labels.endnote} slot="insert.endnote" />
        </div>
      ) : null}
    </div>
  )
}

function QuickIcon({ spec, labels }) {
  if (spec.kind === 'color') {
    return (
      <SplitColorButton
        slot={spec.slot}
        label={labels[spec.labelKey]}
        icon={ICONS[spec.iconKey]}
        colors={spec.colors}
        clearValue={spec.clearValue}
        clearLabel={labels[spec.clearLabelKey]}
        defaultValue={spec.defaultValue}
      />
    )
  }
  return <CommandButton slot={spec.slot} label={labels[spec.labelKey]} icon={ICONS[spec.iconKey]} />
}

function QuickMeasurePlaceholder({ spec }) {
  if (spec.kind === 'color') {
    return (
      <span data-quick-width={spec.id} className="dsh-so-split">
        <span className="dsh-so-button dsh-so-split-main" />
        <span className="dsh-so-menu dsh-so-split-caret-wrap">
          <span className="dsh-so-trigger" />
        </span>
      </span>
    )
  }
  return <span data-quick-width={spec.id} className="dsh-so-button" />
}

function QuickToolbar({ labels, onOpenFontManager, registeredFamilies, fontAliases }) {
  const quickRef = React.useRef(null)
  const quickRowRef = React.useRef(null)
  const measureRef = React.useRef(null)
  const fontControlRef = React.useRef(null)
  const sizeControlRef = React.useRef(null)
  const [visibleCount, setVisibleCount] = React.useState(QUICK_ICON_COUNT)
  const [expandedPreference, setExpandedPreference] = React.useState(readStoredQuickExpanded)

  const recalc = React.useCallback(() => {
    const quick = quickRef.current
    const measure = measureRef.current
    const fontControl = fontControlRef.current
    const sizeControl = sizeControlRef.current
    if (!quick || !measure || !fontControl || !sizeControl) return
    const widths = new Map()
    for (const node of measure.querySelectorAll('[data-quick-width]')) {
      widths.set(node.getAttribute('data-quick-width'), node.getBoundingClientRect().width)
    }
    const historyWidths = QUICK_HISTORY_SPECS.map(spec => widths.get(spec.id) ?? 0)
    const formatWidths = QUICK_FORMAT_SPECS.map(spec => widths.get(spec.id) ?? 0)
    const toggleWidth = widths.get('toggle') ?? 0
    const separatorWidth = widths.get('separator') ?? 0
    if (toggleWidth <= 0 || separatorWidth <= 0 || [...historyWidths, ...formatWidths].some(width => width <= 0)) return
    const layout = computeQuickLayout({
      available: quick.clientWidth - 1,
      historyWidths,
      formatWidths,
      fixedWidths: [
        fontControl.getBoundingClientRect().width,
        sizeControl.getBoundingClientRect().width,
      ],
      toggleWidth,
      separatorWidth,
    })
    setVisibleCount(current => current === layout.visibleCount ? current : layout.visibleCount)
  }, [])

  React.useLayoutEffect(() => {
    recalc()
  }, [recalc])

  React.useEffect(() => {
    if (typeof ResizeObserver !== 'function') {
      window.addEventListener('resize', recalc)
      return () => window.removeEventListener('resize', recalc)
    }
    const observer = new ResizeObserver(recalc)
    for (const element of [quickRef.current, quickRowRef.current, fontControlRef.current, sizeControlRef.current]) {
      if (element) observer.observe(element)
    }
    return () => observer.disconnect()
  }, [recalc])

  const showToggle = visibleCount < QUICK_ICON_COUNT
  const expanded = expandedPreference && showToggle

  const historyCount = Math.min(visibleCount, QUICK_HISTORY_COUNT)
  const formatCount = Math.max(0, visibleCount - QUICK_HISTORY_COUNT)
  const exposedHistory = QUICK_HISTORY_SPECS.slice(0, historyCount)
  const exposedFormat = QUICK_FORMAT_SPECS.slice(0, formatCount)
  const hiddenSpecs = [
    ...QUICK_HISTORY_SPECS.slice(historyCount),
    ...QUICK_FORMAT_SPECS.slice(formatCount),
  ]
  const toggleLabel = expanded ? labels.hideHidden : labels.showHidden

  return (
    <>
      <div ref={quickRef} className="dsh-so-quick">
        <div ref={quickRowRef} className="dsh-so-quick-row">
          {exposedHistory.map(spec => <QuickIcon key={spec.id} spec={spec} labels={labels} />)}
          {historyCount > 0 ? <span key="quick-separator" className="dsh-so-quick-sep" aria-hidden="true" /> : null}
          <span key="quick-font" ref={fontControlRef} className="dsh-so-quick-control">
            <FontSelect
              labels={labels}
              registeredFamilies={registeredFamilies}
              fontAliases={fontAliases}
              onOpenFontManager={onOpenFontManager}
            />
          </span>
          <span key="quick-size" ref={sizeControlRef} className="dsh-so-quick-control">
            <SizeSelect labels={labels} />
          </span>
          {exposedFormat.map(spec => <QuickIcon key={spec.id} spec={spec} labels={labels} />)}
          {showToggle ? (
            <button
              key="quick-toggle"
              type="button"
              className={`dsh-so-button dsh-so-quick-toggle${expanded ? ' is-expanded' : ''}`}
              title={toggleLabel}
              aria-label={toggleLabel}
              aria-expanded={expanded}
              onMouseDown={noopMouseDown}
              onClick={() => setExpandedPreference((value) => {
                const next = !value
                writeStoredQuickExpanded(next)
                return next
              })}
            >
              <span className="dsh-so-quick-toggle-icon" aria-hidden="true">
                {expanded ? ICONS.chevron : ICONS.more}
              </span>
            </button>
          ) : null}
        </div>
        {expanded && showToggle ? (
          <div className="dsh-so-quick-overflow">
            {hiddenSpecs.map(spec => <QuickIcon key={spec.id} spec={spec} labels={labels} />)}
          </div>
        ) : null}
      </div>
      <div ref={measureRef} className="dsh-so-quick-measure" aria-hidden="true">
        <span data-quick-width="separator" className="dsh-so-quick-sep" />
        <span data-quick-width="toggle" className="dsh-so-button dsh-so-quick-toggle" />
        {QUICK_ICON_SPECS.map(spec => <QuickMeasurePlaceholder key={spec.id} spec={spec} />)}
      </div>
    </>
  )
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

function FontSelect({ labels, registeredFamilies = [], fontAliases = [], onOpenFontManager }) {
  const editor = useDocxEditor()
  const font = useFontFamily()
  const snapshot = useEditorSnapshot()
  const savedSelectionRef = React.useRef(null)
  const captureSelection = React.useCallback(() => {
    const surface = editor?.surface
    if (!surface || typeof surface.state !== 'function') return
    try {
      const state = surface.state()
      if (!state) return
      savedSelectionRef.current = {
        selection: state.selection,
        cellSelection: state.cellSelection,
      }
    } catch (error) {
      console.warn('[dsh-simple-office] could not read the selection before changing the font', error)
    }
  }, [editor])
  const restoreSelection = React.useCallback(() => {
    const saved = savedSelectionRef.current
    const surface = editor?.surface
    if (!saved || !surface) return
    savedSelectionRef.current = null
    try {
      surface.setSelection(saved.selection, { preventScroll: true })
      if (typeof surface.setCellSelection === 'function') {
        surface.setCellSelection(saved.cellSelection)
      }
      editor.focus?.()
    } catch (error) {
      console.warn('[dsh-simple-office] could not restore the selection before changing the font', error)
    }
  }, [editor])
  const common = ['微软雅黑', '宋体', '黑体', '楷体', '仿宋', 'Arial', 'Calibri', 'Times New Roman']
  const available = Array.isArray(font.options) ? font.options : []
  const aliasToFamily = new Map()
  for (const entry of fontAliases) {
    if (entry && typeof entry.alias === 'string' && typeof entry.family === 'string' && entry.alias !== '') {
      aliasToFamily.set(entry.alias.toLowerCase(), entry.family)
    }
  }
  const missingFamilies = new Set()
  if (Array.isArray(snapshot?.fontSubstitutions)) {
    for (const name of snapshot.fontSubstitutions) {
      if (typeof name !== 'string') continue
      const key = name.toLowerCase()
      missingFamilies.add(key)
      const mapped = aliasToFamily.get(key)
      if (mapped) missingFamilies.add(mapped.toLowerCase())
    }
  }
  const seen = new Set()
  const candidates = []
  const add = (name, allowMissing = false) => {
    if (typeof name !== 'string') return
    const key = name.toLowerCase()
    if (key === '' || seen.has(key) || aliasToFamily.has(key)) return
    if (!allowMissing && missingFamilies.has(key)) return
    seen.add(key)
    candidates.push(name)
  }
  for (const name of registeredFamilies) add(name, true)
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
    <Dropdown
      label={currentLabel || labels.fontFamily}
      className="dsh-so-select dsh-so-select--font"
      onTriggerPointerDown={captureSelection}
      onTriggerFocus={captureSelection}
      onTriggerClick={captureSelection}
    >
      <MenuGroup label={labels.fontFamily}>
        {list.map(name => (
          <MenuRow
            key={name}
            label={name}
            active={name.toLowerCase() === current}
            disabled={!font.isEnabled}
            onSelect={() => {
              restoreSelection()
              applyFontFamilyToSelection(editor, font, name)
            }}
          />
        ))}
      </MenuGroup>
      {typeof onOpenFontManager === 'function' ? (
        <>
          <MenuSeparator />
          <MenuRow label={labels.fontManager} onSelect={onOpenFontManager} />
        </>
      ) : null}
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
 *   onOpenFontManager: () => void,
 *   registeredFamilies: readonly string[],
 *   fontAliases: readonly { alias: string, family: string }[],
 * }} props - DSH UI locale and the plugin's own font-management action.
 */
export function MinimalMenubar({ locale, onOpenFontManager, registeredFamilies = [], fontAliases = [] }) {
  const labels = String(locale || 'zh').toLowerCase().startsWith('zh') ? LABELS.zh : LABELS.en
  return (
    <div className="dsh-so-menubar" role="toolbar" aria-label={labels.menu}>
      <Dropdown label={labels.menu} icon={ICONS.menu} className="dsh-so-menu-trigger">
        <InsertMenu labels={labels} />
      </Dropdown>
      <span className="dsh-so-divider" aria-hidden="true" />
      <QuickToolbar
        labels={labels}
        onOpenFontManager={onOpenFontManager}
        registeredFamilies={registeredFamilies}
        fontAliases={fontAliases}
      />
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
export function ZoomControl({ locale, portalTarget }) {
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
  const content = (
    <div className="dsh-simple-office-zoom" role="group" aria-label={labels.zoom || 'Zoom'}>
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
  return portalTarget ? createPortal(content, portalTarget) : null
}
