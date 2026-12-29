/** Read the family, weight, and style from a TrueType/OpenType font file. */

const SFNT_TRUETYPE = 0x00010000
const SFNT_OTTO = 0x4f54544f
const SFNT_TRUE = 0x74727565
const SFNT_TYP1 = 0x74797031
const SFNT_TTCF = 0x74746366
const SUPPORTED_SIGNATURES = new Set([SFNT_TRUETYPE, SFNT_OTTO, SFNT_TRUE, SFNT_TYP1])

/** Parse failures reported to the caller. */
export class FontFileError extends Error {
  /** @param {'truncated'|'collection'|'unsupported'|'missing-name'|'missing-family'} code - Stable failure kind. */
  constructor(code) {
    super(code)
    this.name = 'FontFileError'
    this.code = code
  }
}

function need(view, offset, size) {
  if (!Number.isInteger(offset) || offset < 0 || offset + size > view.byteLength) {
    throw new FontFileError('truncated')
  }
}

function tagAt(view, offset) {
  return String.fromCharCode(
    view.getUint8(offset),
    view.getUint8(offset + 1),
    view.getUint8(offset + 2),
    view.getUint8(offset + 3),
  )
}

function decodeUtf16Be(view, offset, length) {
  let text = ''
  const end = offset + (length - (length % 2))
  for (let index = offset; index < end; index += 2) {
    text += String.fromCharCode(view.getUint16(index, false))
  }
  return text
}

function decodeMacRoman(view, offset, length) {
  try {
    const raw = new Uint8Array(view.buffer, view.byteOffset + offset, length)
    if (typeof TextDecoder === 'function') return new TextDecoder('macintosh').decode(raw)
  } catch {
    // Fall through to one byte per code unit for names in the ASCII range.
  }
  let text = ''
  for (let index = offset; index < offset + length; index += 1) {
    text += String.fromCharCode(view.getUint8(index))
  }
  return text
}

function decodeNameRecord(view, platformId, length, offset) {
  if (platformId === 0 || platformId === 3) {
    return length % 2 === 0 && length > 0 ? decodeUtf16Be(view, offset, length) : null
  }
  if (platformId === 1) return length > 0 ? decodeMacRoman(view, offset, length) : null
  if (platformId === 2) {
    if (length === 0) return null
    let text = ''
    for (let index = offset; index < offset + length; index += 1) {
      text += String.fromCharCode(view.getUint8(index))
    }
    return text
  }
  return null
}

function nameScore(platformId, languageId, nameId) {
  let score = platformId === 3
    ? (languageId === 0x0409 ? 500 : 300)
    : platformId === 0
      ? 250
      : platformId === 1
        ? (languageId === 0 ? 200 : 100)
        : 50
  // Word exposes the legacy family name per face (for example "Noto Sans SC
  // Light"), so an installed face stays selectable as its own font. Typographic
  // Family (16) would merge several of those faces into one dropdown entry.
  if (nameId === 1) score += 50
  return score
}

function readFamilyNames(view, table) {
  if (table === undefined || table.length < 6) throw new FontFileError('missing-name')
  need(view, table.offset, 6)
  const count = view.getUint16(table.offset + 2, false)
  const stringOffset = view.getUint16(table.offset + 4, false)
  const stringsStart = table.offset + stringOffset
  const tableEnd = table.offset + table.length
  need(view, table.offset, 6 + count * 12)
  const records = []
  for (let index = 0; index < count; index += 1) {
    const record = table.offset + 6 + index * 12
    const platformId = view.getUint16(record, false)
    const languageId = view.getUint16(record + 4, false)
    const nameId = view.getUint16(record + 6, false)
    if (nameId !== 16 && nameId !== 1) continue
    const length = view.getUint16(record + 8, false)
    const relativeOffset = view.getUint16(record + 10, false)
    const start = stringsStart + relativeOffset
    const end = start + length
    if (start < stringsStart || end > tableEnd || end > view.byteLength) continue
    const decoded = decodeNameRecord(view, platformId, length, start)
    if (decoded === null) continue
    const family = decoded.replace(/[\u0000-\u001f]/gu, '').trim()
    if (family === '') continue
    const score = nameScore(platformId, languageId, nameId)
    records.push({ family, languageId, nameId, platformId, score })
  }
  if (records.length === 0) throw new FontFileError('missing-family')

  // Keep face names from nameID 1 when the font provides them, as Word does;
  // nameID 16 would merge weight-specific faces into one family. Within that
  // set, collect all Windows/Unicode localizations so a font such as
  // FangSong_GB2312 is also selectable as 仿宋_GB2312.
  const legacy = records.filter(record => record.nameId === 1)
  let pool = legacy.length > 0 ? legacy : records
  const unicode = pool.filter(record => record.platformId === 0 || record.platformId === 3)
  if (unicode.length > 0) pool = unicode

  const byName = new Map()
  for (const record of pool) {
    const key = record.family.toLowerCase()
    const current = byName.get(key)
    if (current === undefined || record.score > current.score) byName.set(key, record)
  }
  const sorted = [...byName.values()].sort((left, right) =>
    right.score - left.score || (left.family < right.family ? -1 : left.family > right.family ? 1 : 0))
  if (sorted.length === 0) throw new FontFileError('missing-family')
  // Prefer a Chinese-localized family name over its English alias, then fall
  // back to any Chinese-looking name, so Chinese fonts such as FangSong_GB2312
  // are displayed and registered under 仿宋_GB2312 while the other names stay
  // available as hidden resolution aliases.
  const preferred = sorted.find(record =>
    (record.platformId === 3 || record.platformId === 0) && (record.languageId & 0x03ff) === 0x04)
    ?? sorted.find(record => /[\u3400-\u9fff\uf900-\ufaff]/u.test(record.family))
    ?? sorted[0]
  const families = [preferred, ...sorted.filter(record => record !== preferred)]
  return { family: preferred.family, families: families.map(entry => entry.family) }
}

/**
 * Read the metadata needed by `createFontSource()` from a font file.
 * `.ttc` collections and non-SFNT files are rejected; a single face is required.
 * @param {Uint8Array} bytes - Complete `.ttf`/OpenType font bytes.
 * @returns {{ family: string, families: string[], weight: number, style: 'normal'|'italic' }} Primary face request and its localized family aliases.
 */
export function readTrueTypeMetadata(bytes) {
  if (!bytes || typeof bytes.byteLength !== 'number' || !bytes.buffer) throw new FontFileError('unsupported')
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (view.byteLength < 12) throw new FontFileError('truncated')
  const signature = view.getUint32(0, false)
  if (signature === SFNT_TTCF) throw new FontFileError('collection')
  if (!SUPPORTED_SIGNATURES.has(signature)) throw new FontFileError('unsupported')
  const tableCount = view.getUint16(4, false)
  if (tableCount === 0 || tableCount > 256) throw new FontFileError('truncated')
  need(view, 12, tableCount * 16)
  const tables = new Map()
  for (let index = 0; index < tableCount; index += 1) {
    const record = 12 + index * 16
    const tag = tagAt(view, record)
    const offset = view.getUint32(record + 8, false)
    const length = view.getUint32(record + 12, false)
    if (offset > view.byteLength || length > view.byteLength - offset) throw new FontFileError('truncated')
    if (!tables.has(tag)) tables.set(tag, { offset, length })
  }
  const { family, families } = readFamilyNames(view, tables.get('name'))
  const os2 = tables.get('OS/2')
  const head = tables.get('head')
  let weight = null
  let italic = null
  if (os2 !== undefined && os2.length >= 6) {
    const os2Weight = view.getUint16(os2.offset + 4, false)
    if (os2Weight >= 1 && os2Weight <= 1000) weight = os2Weight
  }
  if (os2 !== undefined && os2.length >= 64) {
    italic = (view.getUint16(os2.offset + 62, false) & 0x0001) !== 0
  }
  if (head !== undefined && head.length >= 46) {
    const macStyle = view.getUint16(head.offset + 44, false)
    if (weight === null) weight = (macStyle & 0x0001) !== 0 ? 700 : 400
    if (italic === null) italic = (macStyle & 0x0002) !== 0
  }
  return {
    family,
    families,
    weight: weight === null ? 400 : weight,
    style: italic === true ? 'italic' : 'normal',
  }
}

/** Stable identity for replacing an already registered face in place. */
export function fontFaceKey(source) {
  return `${source.request.family.trim().toLowerCase()}\u0000${source.request.weight}\u0000${source.request.style}`
}

/**
 * Merge newly imported sources over the existing ones without duplicating the
 * same family/weight/style. Later registrations win, matching editor precedence.
 * @param {readonly object[]} existing - Previously registered font sources.
 * @param {readonly object[]} incoming - Newly imported font sources.
 * @returns {object[]} Merged sources in first-seen order.
 */
export function mergeFontSources(existing, incoming) {
  const byFace = new Map(existing.map(source => [fontFaceKey(source), source]))
  for (const source of incoming) byFace.set(fontFaceKey(source), source)
  return [...byFace.values()]
}

/**
 * Merge imported font registrations, replacing the same family/weight/style
 * and keeping each face's hidden localized aliases with its source.
 * @param {readonly { source: object, aliases: readonly string[] }[]} existing - Current registrations.
 * @param {readonly { source: object, aliases: readonly string[] }[]} incoming - New registrations.
 * @returns {{ source: object, aliases: string[] }[]} Merged registrations in first-seen order.
 */
export function mergeFontRegistrations(existing, incoming) {
  const byFace = new Map(existing.map(entry => [fontFaceKey(entry.source), entry]))
  for (const entry of incoming) byFace.set(fontFaceKey(entry.source), entry)
  return [...byFace.values()]
}

/**
 * Build the selectable font names, manager rows, and replacement rules from
 * imported registrations. A registration contributes one visible preferred
 * name; its other localized names stay hidden as metric substitutions so
 * existing documents still resolve to the imported face.
 * @param {readonly { source: object, aliases?: readonly string[] }[]} registrations - Imported font entries.
 * @returns {{
 *   aliases: { alias: string, family: string }[],
 *   managerFonts: { family: string, faces: number }[],
 *   registeredFamilies: string[],
 *   substitutions: object[],
 * }} Visible names and hidden aliases.
 */
export function deriveFontRegistry(registrations) {
  const imported = new Map()
  for (const entry of registrations) {
    const family = entry.source.request.family
    const key = family.toLowerCase()
    const item = imported.get(key)
    if (item) item.faces += 1
    else imported.set(key, { family, faces: 1 })
  }
  const managerFonts = [...imported.values()]
  const registeredFamilies = managerFonts.map(item => item.family)
  const preferredFamilies = new Set(registeredFamilies.map(family => family.toLowerCase()))
  const aliases = []
  const aliasFamilies = new Set()
  const substitutions = []
  const substitutionFaces = new Set()
  for (const entry of registrations) {
    const request = entry.source.request
    const family = request.family
    const familyKey = family.toLowerCase()
    for (const alias of entry.aliases ?? []) {
      const aliasKey = alias.toLowerCase()
      if (aliasKey === familyKey || preferredFamilies.has(aliasKey)) continue
      if (!aliasFamilies.has(aliasKey)) {
        aliasFamilies.add(aliasKey)
        aliases.push({ alias, family })
      }
      const faceKey = `${aliasKey}\u0000${request.weight}\u0000${request.style}`
      if (substitutionFaces.has(faceKey)) continue
      substitutionFaces.add(faceKey)
      substitutions.push({
        from: { family: alias, weight: request.weight, style: request.style },
        to: { family, weight: request.weight, style: request.style },
        match: 'metric',
      })
    }
  }
  return { aliases, managerFonts, registeredFamilies, substitutions }
}
