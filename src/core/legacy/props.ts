/**
 * The properties of a document (title, author, dates…): what each converted format says of them, and the parts of a
 * package that hold them (`docProps/core.xml`, `app.xml`, `custom.xml`).
 */
import { inTimeZone } from '../draw/zone'
import { type OoxmlPack, XML_HEAD } from '../ooxml'
import { escAttr, escText } from '../raw'
import type { Cfb } from './cfb'
import { decode } from './rtf/codepage'

/** an ISO date (time), as ODF writes one → W3C date time in UTC, seconds precision ('' when not one) */
export function isoDate(v: string): string {
  const m = /^((\d{4})-(\d{2})-(\d{2}))(T(\d{2}):(\d{2}):(\d{2}))?/.exec(v)
  if (!m) return ''
  const [y, mo, d, h, min, s] = [2, 3, 4, 6, 7, 8].map((i) => Number(m[i] ?? 0))
  // (day 0 of the month after: the last day of this one; `setUTCFullYear` takes the years below 100 as they are)
  const last = new Date(0)
  last.setUTCFullYear(y, mo, 0)
  if (!(y > 0 && mo >= 1 && mo <= 12 && d >= 1 && d <= last.getUTCDate() && h < 24 && min < 60 && s < 60)) return ''
  return `${m[1]}${m[5] ?? 'T00:00:00'}Z`
}

export type CustomValue = string | number | boolean | { date: string }

export interface DocProps {
  title?: string
  subject?: string
  creator?: string
  keywords?: string
  description?: string
  category?: string
  lastModifiedBy?: string
  /** W3C date and time (`2026-01-15T10:00:00Z`) */
  created?: string
  modified?: string
  company?: string
  manager?: string
  custom?: [string, CustomValue][]
}

/** as long as a property is kept, and as many of the user's own */
const MAX_TEXT = 32767
const MAX_CUSTOM = 1000

const BAD = /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g
const clean = (s: string | undefined) => (s ?? '').slice(0, MAX_TEXT).replace(BAD, '').trim()
const xml = (s: string) => escText(s).replace(/\r/g, '&#13;')

const CORE: [keyof DocProps, string][] = [
  ['title', 'dc:title'], ['subject', 'dc:subject'], ['creator', 'dc:creator'], ['keywords', 'cp:keywords'], ['description', 'dc:description'],
  ['category', 'cp:category'], ['lastModifiedBy', 'cp:lastModifiedBy'], ['created', 'dcterms:created'], ['modified', 'dcterms:modified'],
]

const PKG = 'application/vnd.openxmlformats-package'
const DOC = 'application/vnd.openxmlformats-officedocument'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = 'http://schemas.openxmlformats.org/officeDocument/2006'

/** adds the parts for what `p` says (none for what it does not) to a package */
export function addDocProps(pack: OoxmlPack, p: DocProps | undefined): void {
  if (!p) return
  let core = ''
  for (const [key, tag] of CORE) {
    const v = clean(p[key] as string | undefined)
    if (v) core += `<${tag}${tag.startsWith('dcterms') ? ' xsi:type="dcterms:W3CDTF"' : ''}>${xml(v)}</${tag}>`
  }
  if (core)
    pack.addRoot(
      'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
      'docProps/core.xml',
      `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" ` +
        `xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${core}</cp:coreProperties>`,
      `${PKG}.core-properties+xml`,
    )
  let app = ''
  for (const [tag, v] of [['Manager', p.manager], ['Company', p.company]] as const) if (clean(v)) app += `<${tag}>${xml(clean(v))}</${tag}>`
  if (app) pack.addRoot(`${REL}/extended-properties`, 'docProps/app.xml', `${XML_HEAD}<Properties xmlns="${NS}/extended-properties">${app}</Properties>`, `${DOC}.extended-properties+xml`)
  let custom = ''
  const names = new Set<string>()
  for (const [rawName, v] of p.custom ?? []) {
    const name = clean(rawName).slice(0, 255)
    // (names are unique, whatever their case)
    if (!name || names.has(name.toLowerCase()) || names.size >= MAX_CUSTOM) continue
    const value =
      typeof v === 'boolean'
        ? `<vt:bool>${v}</vt:bool>`
        : typeof v === 'number'
          ? Number.isFinite(v)
            ? Number.isInteger(v) && Math.abs(v) < 2 ** 31
              ? `<vt:i4>${v}</vt:i4>`
              : `<vt:r8>${v}</vt:r8>`
            : ''
          : typeof v === 'string'
            ? `<vt:lpwstr>${xml(clean(v))}</vt:lpwstr>`
            : v.date
              ? `<vt:filetime>${v.date}</vt:filetime>`
              : ''
    if (!value) continue
    names.add(name.toLowerCase())
    custom += `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${names.size + 1}" name="${escAttr(name)}">${value}</property>`
  }
  if (custom)
    pack.addRoot(
      `${REL}/custom-properties`,
      'docProps/custom.xml',
      `${XML_HEAD}<Properties xmlns="${NS}/custom-properties" xmlns:vt="${NS}/docPropsVTypes">${custom}</Properties>`,
      `${DOC}.custom-properties+xml`,
    )
}

// ---------------------------------------------------------------- the property sets of compound files ([MS-OLEPS])

type OleValue = string | number | boolean | { ms: number }

interface PropertySet {
  values: Map<number, OleValue>
  /** the names of the user's own properties */
  names: Map<number, string>
}

/** the property sets of a stream, in their order; what is damaged is left out */
function propertySets(cfb: Cfb, stream: string): PropertySet[] {
  const out: PropertySet[] = []
  try {
    const b = cfb.stream(stream)
    if (!b || b.length < 48) return out
    const v = new DataView(b.buffer, b.byteOffset, b.byteLength)
    const count = Math.min(v.getUint32(24, true), 2)
    for (let s = 0; s < count; s++) out.push(propertySet(b, v, v.getUint32(44 + s * 20, true)))
  } catch {
    // (a damaged stream says no more than was read)
  }
  return out
}

function propertySet(b: Uint8Array, v: DataView, from: number): PropertySet {
  const set: PropertySet = { values: new Map(), names: new Map() }
  if (from + 8 > b.length) return set
  const end = from + v.getUint32(from, true)
  // (a set longer than its stream is damaged)
  if (end > b.length) return set
  const count = Math.min(v.getUint32(from + 4, true), MAX_CUSTOM + 100)
  const at = new Map<number, number>()
  for (let i = 0; i < count && from + 16 + i * 8 <= end; i++) at.set(v.getUint32(from + 8 + i * 8, true), from + v.getUint32(from + 12 + i * 8, true))
  const c = at.get(1)
  const cp = c !== undefined && c + 6 <= end && v.getUint16(c, true) === 2 ? v.getUint16(c + 4, true) : 1252
  const wide = cp === 1200
  /** `n` bytes at `p` as text of the set's code page (UTF-16 when `utf16`), up to its terminating NUL */
  const text = (p: number, n: number, utf16: boolean) => {
    const bytes = b.subarray(p, Math.min(end, p + Math.min(n, MAX_TEXT * 4)))
    const s = decode(bytes, utf16 ? 1200 : cp)
    const nul = s.indexOf('\0')
    return nul < 0 ? s : s.slice(0, nul)
  }
  for (const [pid, p] of at) {
    if (pid === 1 || p + 8 > end) continue
    if (pid === 0) {
      // the dictionary: how many, then each id with its name
      let q = p + 4
      for (let n = Math.min(v.getUint32(p, true), MAX_CUSTOM); n > 0 && q + 8 <= end; n--) {
        const len = v.getUint32(q + 4, true)
        const size = wide ? len * 2 : len
        set.names.set(v.getUint32(q, true), text(q + 8, size, wide))
        q += 8 + (wide ? (size + 3) & ~3 : size)
      }
      continue
    }
    const type = v.getUint16(p, true)
    const q = p + 4
    if (type === 0x1e) set.values.set(pid, text(q + 4, v.getUint32(q, true), wide))
    else if (type === 0x1f) set.values.set(pid, text(q + 4, v.getUint32(q, true) * 2, true))
    else if (type === 2) set.values.set(pid, v.getInt16(q, true))
    else if (type === 3) set.values.set(pid, v.getInt32(q, true))
    else if (type === 0x13) set.values.set(pid, v.getUint32(q, true))
    else if (type === 0x0b) set.values.set(pid, v.getUint16(q, true) !== 0)
    else if (type === 4) set.values.set(pid, v.getFloat32(q, true))
    else if (type === 5 && q + 8 <= end) set.values.set(pid, v.getFloat64(q, true))
    else if (type === 0x40 && q + 8 <= end) {
      // VT_FILETIME: 100 ns since 1601 (0: not set)
      const t = v.getBigUint64(q, true)
      const ms = Number(t / 10000n) - 11644473600000
      if (t > 0n && ms < 253402300800000) set.values.set(pid, { ms })
    }
  }
  return set
}

const SUMMARY = '\u0005SummaryInformation'
const DOC_SUMMARY = '\u0005DocumentSummaryInformation'

/**
 * When the file was last saved, by its summary information (property 13); undefined when it does not say. Its "local"
 * parts are those of UTC, so they are the same on every machine.
 */
export function savedDate(cfb: Cfb): Date | undefined {
  const t = propertySets(cfb, SUMMARY)[0]?.values.get(13)
  return typeof t === 'object' && t.ms > 0 ? inTimeZone(new Date(t.ms), 'UTC') : undefined
}

const stamp = (ms: number) => new Date(ms).toISOString().replace(/\.\d+Z$/, 'Z')

/** the properties of a Word, Excel or PowerPoint 97-2003 file */
export function oleProps(cfb: Cfb): DocProps {
  const summary = propertySets(cfb, SUMMARY)[0]?.values
  const [doc, user] = propertySets(cfb, DOC_SUMMARY)
  const text = (m: Map<number, OleValue> | undefined, id: number) => {
    const x = m?.get(id)
    return typeof x === 'string' ? x : undefined
  }
  const date = (id: number) => {
    const x = summary?.get(id)
    return typeof x === 'object' && x.ms > 0 ? stamp(x.ms) : undefined
  }
  const custom: [string, CustomValue][] = []
  for (const [id, name] of user?.names ?? []) {
    const x = user.values.get(id)
    // (names that start with "_" are the program's own, such as those of the links in the file)
    if (x === undefined || name.startsWith('_')) continue
    custom.push([name, typeof x === 'object' ? { date: stamp(x.ms) } : x])
  }
  return {
    title: text(summary, 2),
    subject: text(summary, 3),
    creator: text(summary, 4),
    keywords: text(summary, 5),
    description: text(summary, 6),
    lastModifiedBy: text(summary, 8),
    created: date(12),
    modified: date(13),
    category: text(doc?.values, 2),
    manager: text(doc?.values, 14),
    company: text(doc?.values, 15),
    custom,
  }
}
