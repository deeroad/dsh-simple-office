/**
 * Local persistence for fonts imported through the font manager.
 *
 * Font bytes are kept in IndexedDB on this browser origin: they are not written
 * into the DOCX, the system, localStorage, or any remote service. The source
 * bytes remain available after a reload so the user can keep using and manage
 * (remove) the same imported fonts.
 */

const DATABASE_NAME = 'dsh-simple-office-fonts'
const DATABASE_VERSION = 1
const STORE_NAME = 'fontFiles'
const FAMILY_INDEX = 'familyKey'

let databasePromise = null

function getIndexedDb() {
  if (typeof globalThis !== 'object') return undefined
  return globalThis.indexedDB
}

function isArrayBufferValue(value) {
  return value instanceof ArrayBuffer || Object.prototype.toString.call(value) === '[object ArrayBuffer]'
}

function openFontDatabase() {
  if (databasePromise !== null) return databasePromise
  const factory = getIndexedDb()
  if (!factory || typeof factory.open !== 'function') {
    databasePromise = Promise.resolve(null)
    return databasePromise
  }
  databasePromise = new Promise((resolve) => {
    let request
    try {
      request = factory.open(DATABASE_NAME, DATABASE_VERSION)
    } catch (error) {
      console.warn('[dsh-simple-office] could not open the font store', error)
      resolve(null)
      return
    }
    request.onupgradeneeded = () => {
      const db = request.result
      const transaction = request.transaction
      if (!transaction) return
      const store = db.objectStoreNames.contains(STORE_NAME)
        ? transaction.objectStore(STORE_NAME)
        : db.createObjectStore(STORE_NAME, { keyPath: 'id' })
      if (!store.indexNames.contains(FAMILY_INDEX)) {
        store.createIndex(FAMILY_INDEX, 'familyKey', { unique: false })
      }
    }
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => {
      console.warn('[dsh-simple-office] could not open the font store', request.error)
      resolve(null)
    }
    request.onblocked = () => resolve(null)
  })
  return databasePromise
}

function transactionFinished(transaction) {
  return new Promise((resolve) => {
    transaction.oncomplete = () => resolve(true)
    transaction.onerror = () => resolve(false)
    transaction.onabort = () => resolve(false)
  })
}

/** Stable primary key for one imported face. */
export function storedFontId(family, weight, style) {
  return JSON.stringify([String(family).trim().toLowerCase(), weight, style])
}

/**
 * Build the plain record written to IndexedDB. The source bytes are copied so
 * the stored data stays valid after the caller's view or buffer is released.
 * @param {{
 *   family: string,
 *   weight: number,
 *   style: string,
 *   aliases?: readonly string[],
 *   fileName?: string,
 *   bytes: Uint8Array | ArrayBuffer,
 *   order?: number,
 * }} input - Imported font data.
 * @returns {object} A structured-clone-safe font record.
 */
export function makeStoredFontRecord({ family, weight, style, aliases = [], fileName = '', bytes, order }) {
  let buffer
  if (isArrayBufferValue(bytes)) {
    buffer = bytes
  } else if (bytes && ArrayBuffer.isView(bytes)) {
    buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
  } else {
    buffer = new ArrayBuffer(0)
  }
  return {
    id: storedFontId(family, weight, style),
    family: String(family).trim(),
    familyKey: String(family).trim().toLowerCase(),
    weight,
    style,
    aliases: Array.isArray(aliases) ? [...aliases] : [],
    fileName: typeof fileName === 'string' ? fileName : '',
    order: Number.isFinite(order) ? order : Date.now(),
    bytes: buffer.slice(0),
  }
}

/** Read font bytes from either a stored ArrayBuffer or a typed array. */
export function storedFontBytes(record) {
  const value = record && record.bytes
  if (isArrayBufferValue(value)) return new Uint8Array(value)
  if (value && ArrayBuffer.isView(value)) {
    return new Uint8Array(value.buffer, value.byteOffset, value.byteLength)
  }
  return null
}

/** Read every stored font record, oldest import first. */
export async function loadStoredFontFiles() {
  const db = await openFontDatabase()
  if (!db) return []
  return new Promise((resolve) => {
    let transaction
    let request
    try {
      transaction = db.transaction(STORE_NAME, 'readonly')
      request = transaction.objectStore(STORE_NAME).getAll()
    } catch (error) {
      console.warn('[dsh-simple-office] could not read stored fonts', error)
      resolve([])
      return
    }
    request.onsuccess = () => {
      const records = Array.isArray(request.result) ? request.result : []
      records.sort((left, right) => {
        const order = (Number(left?.order) || 0) - (Number(right?.order) || 0)
        if (order !== 0) return order
        return String(left?.id ?? '').localeCompare(String(right?.id ?? ''))
      })
      resolve(records)
    }
    request.onerror = () => {
      console.warn('[dsh-simple-office] could not read stored fonts', request.error)
      resolve([])
    }
  })
}

/**
 * Store records, replacing any existing face with the same fontFace key.
 * @param {readonly object[]} records - Structured-clone-safe font records.
 * @returns {Promise<boolean>} Whether the IndexedDB transaction completed.
 */
export async function saveStoredFontFiles(records) {
  if (!Array.isArray(records) || records.length === 0) return false
  const db = await openFontDatabase()
  if (!db) return false
  try {
    const transaction = db.transaction(STORE_NAME, 'readwrite')
    const store = transaction.objectStore(STORE_NAME)
    for (const record of records) store.put(record)
    const result = await transactionFinished(transaction)
    if (!result) console.warn('[dsh-simple-office] the font store transaction did not complete')
    return result
  } catch (error) {
    console.warn('[dsh-simple-office] could not save stored fonts', error)
    return false
  }
}

/** Remove all stored faces of one preferred font family. */
export async function deleteStoredFontFamily(family) {
  const familyKey = String(family).trim().toLowerCase()
  const db = await openFontDatabase()
  if (!db) return false
  try {
    const transaction = db.transaction(STORE_NAME, 'readwrite')
    const index = transaction.objectStore(STORE_NAME).index(FAMILY_INDEX)
    const request = index.openCursor()
    request.onsuccess = () => {
      const cursor = request.result
      if (!cursor) return
      if (cursor.value?.familyKey === familyKey) cursor.delete()
      cursor.continue()
    }
    const result = await transactionFinished(transaction)
    if (!result) console.warn('[dsh-simple-office] could not remove the stored font', familyKey)
    return result
  } catch (error) {
    console.warn('[dsh-simple-office] could not remove the stored font', familyKey, error)
    return false
  }
}

/** Remove specific stored records, for example entries that no longer load. */
export async function deleteStoredFontFiles(ids) {
  if (!Array.isArray(ids) || ids.length === 0) return false
  const db = await openFontDatabase()
  if (!db) return false
  try {
    const transaction = db.transaction(STORE_NAME, 'readwrite')
    const store = transaction.objectStore(STORE_NAME)
    for (const id of ids) store.delete(id)
    const result = await transactionFinished(transaction)
    return result
  } catch (error) {
    console.warn('[dsh-simple-office] could not clean up stored fonts', error)
    return false
  }
}
