/**
 * Browser-local view state for one DOCX document.
 *
 * Zoom and scroll position are kept in localStorage under the document's
 * absolute path (and execution host) so a DSH auto-reload, editor remount, or
 * page refresh restores the same view. Storage failures are ignored: the
 * document still opens at its default fit-to-width view when local storage is
 * unavailable.
 */

const ZOOM_PREFIX = 'dsh-simple-office:zoom:v1:'
const SCROLL_PREFIX = 'dsh-simple-office:scroll:v1:'
const QUICK_EXPANDED_KEY = 'dsh-simple-office:quick-expanded:v1'
const MIN_ZOOM = 0.1
const MAX_ZOOM = 5

function storage() {
  try {
    return typeof globalThis.localStorage === 'undefined' ? null : globalThis.localStorage
  } catch {
    return null
  }
}

function storageName(prefix, key) {
  return typeof key === 'string' && key !== '' ? `${prefix}${key}` : null
}

/**
 * Read the last user-selected zoom for one document.
 * @param {string} key - Stable per-document view-state key.
 * @returns {number | null} Stored scale, or null when absent or invalid.
 */
export function readStoredZoom(key) {
  const store = storage()
  const name = storageName(ZOOM_PREFIX, key)
  if (store === null || name === null) return null
  try {
    const raw = store.getItem(name)
    if (raw === null) return null
    const value = Number(raw)
    return Number.isFinite(value) && value >= MIN_ZOOM && value <= MAX_ZOOM ? value : null
  } catch {
    return null
  }
}

/**
 * Save one user-selected zoom.
 * @param {string} key - Stable per-document view-state key.
 * @param {number} zoom - Scale in the editor's accepted 0.1..5 range.
 */
export function writeStoredZoom(key, zoom) {
  const store = storage()
  const name = storageName(ZOOM_PREFIX, key)
  if (store === null || name === null) return
  if (!Number.isFinite(zoom) || zoom < MIN_ZOOM || zoom > MAX_ZOOM) return
  try {
    store.setItem(name, String(zoom))
  } catch {
    // Storage can be unavailable in private or restricted webviews.
  }
}

/**
 * Read the last scroll offset for one document.
 * @param {string} key - Stable per-document view-state key.
 * @returns {{ top: number, left: number } | null} Scroll offsets, or null when absent or invalid.
 */
export function readStoredScroll(key) {
  const store = storage()
  const name = storageName(SCROLL_PREFIX, key)
  if (store === null || name === null) return null
  try {
    const raw = store.getItem(name)
    if (raw === null) return null
    const parsed = JSON.parse(raw)
    if (parsed === null || typeof parsed !== 'object') return null
    const top = Number(parsed.top)
    const left = Number(parsed.left)
    if (!Number.isFinite(top) || !Number.isFinite(left) || top < 0 || left < 0) return null
    return { top, left }
  } catch {
    return null
  }
}

/**
 * Save one document scroll offset.
 * @param {string} key - Stable per-document view-state key.
 * @param {{ top: number, left: number }} position - Finite non-negative scroll offsets.
 */
export function writeStoredScroll(key, position) {
  const store = storage()
  const name = storageName(SCROLL_PREFIX, key)
  if (store === null || name === null || position === null || typeof position !== 'object') return
  const top = Number(position.top)
  const left = Number(position.left)
  if (!Number.isFinite(top) || !Number.isFinite(left) || top < 0 || left < 0) return
  try {
    store.setItem(name, JSON.stringify({ top, left }))
  } catch {
    // Storage can be unavailable in private or restricted webviews.
  }
}

/**
 * Read the user's choice to show all hidden quick-toolbar icons. The choice is
 * global for this browser, not tied to one document.
 * @returns {boolean} True when the overflow row should stay expanded.
 */
export function readStoredQuickExpanded() {
  const store = storage()
  if (store === null) return false
  try {
    return store.getItem(QUICK_EXPANDED_KEY) === 'true'
  } catch {
    return false
  }
}

/**
 * Save the user's quick-toolbar overflow choice for later editor instances.
 * @param {boolean} expanded - Whether the hidden quick icons should be shown.
 */
export function writeStoredQuickExpanded(expanded) {
  const store = storage()
  if (store === null) return
  try {
    store.setItem(QUICK_EXPANDED_KEY, expanded ? 'true' : 'false')
  } catch {
    // Storage can be unavailable in private or restricted webviews.
  }
}
