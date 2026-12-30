/**
 * A text file read and written (source code, Markdown, HTML, SVG, diagrams). Reading gives the text and the file's
 * form; writing takes the file's own bytes, that form and the text as it is now: what was not edited is saved byte
 * for byte (its own line break included), what was edited is written the way the file is written. Nothing else
 * encodes a text file that is saved. (CSV is read by xlsx/import.ts and written by `XlsxWorkbook.text`, with the encoders here.)
 */
import { composes, isMostlyUtf8, isWindows1258, knownEncoding, UTF8_REPLACEMENT_WARNING } from './encoding'
import { decodeWhole } from './limits'

export interface TextForm {
  /** the encoding the bytes were read in, as `TextDecoder` names it */
  encoding: string
  /** the file starts with a byte order mark */
  bom: boolean
  /** a web page: its `<meta>` may name the encoding (an XML declaration may, in any file) */
  html: boolean
  /** the transport or the host named the encoding: it was not found in the bytes or what they declare */
  told?: true
}

export interface Written {
  bytes: Uint8Array
  /** what the bytes are in */
  encoding: string
  /** the encoding to be written cannot hold the text: the whole file is UTF-8 instead. Its name */
  unfit?: string
}

// ---------------------------------------------------------------- the declaration

interface Declared {
  /** the encoding named, as `TextDecoder` names it */
  encoding: string
  /** where its name is in the text */
  start: number
  end: number
  /** in an XML declaration, not a `<meta>` */
  xml?: true
}

/** how much of a file is looked at for the declaration it is read by, as browsers do */
const PRESCAN = 1024
/** and for the ones that are kept true when it is written (a browser's parser heeds a later `<meta>` too) */
const WHOLE_HEAD = 1 << 16

/** a tag's attribute, or (no name) what ends the tag */
const ATTRIBUTE = /[\s/]*(?:>|([^\s/>][^\s/>=]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>"'][^\s>]*)))?)/y

/**
 * The encodings a text names itself, in order: an XML declaration, and (`html`) every `<meta charset>` or
 * `<meta http-equiv="content-type">` with a label that is known. Comments, and what is in a script or a style, are
 * no declarations.
 */
function declarations(text: string, html: boolean, limit = WHOLE_HEAD): Declared[] {
  const head = text.slice(0, limit)
  const out: Declared[] = []
  const named = (label: string, at: number, xml?: true) => {
    const encoding = knownEncoding(label)
    if (encoding) out.push({ encoding, start: at, end: at + label.length, ...(xml ? { xml } : {}) })
  }
  const xml = /^(\uFEFF?<\?xml\s[^>]*?\bencoding\s*=\s*["'])([A-Za-z][\w.:-]*)["']/.exec(head)
  if (xml) named(xml[2], xml[1].length, true)
  if (!html) return out
  for (let i = head.indexOf('<'); i >= 0; i = head.indexOf('<', i)) {
    if (head.startsWith('<!--', i)) {
      const end = head.indexOf('-->', i + 2)
      if (end < 0) break
      i = end + 3
      continue
    }
    const tag = /^<\/?([a-z][^\s/>]*)/i.exec(head.slice(i, i + 64))
    if (!tag) {
      const end = /^<[!?/]/.test(head.slice(i, i + 2)) ? head.indexOf('>', i) : i
      if (end < 0) break
      i = end + 1
      continue
    }
    const name = head[i + 1] === '/' ? '' : tag[1].toLowerCase()
    const attrs = new Map<string, [value: string, at: number]>()
    ATTRIBUTE.lastIndex = i + tag[0].length
    let m: RegExpExecArray | null
    while ((m = ATTRIBUTE.exec(head)) && m[1] !== undefined) {
      const value = m[2] ?? m[3] ?? m[4] ?? ''
      const at = ATTRIBUTE.lastIndex - value.length - (m[2] !== undefined || m[3] !== undefined ? 1 : 0)
      if (!attrs.has(m[1].toLowerCase())) attrs.set(m[1].toLowerCase(), [value, at])
    }
    // (a tag cut short, or not one)
    if (!m) break
    i = ATTRIBUTE.lastIndex
    if (name === 'meta') {
      const charset = attrs.get('charset')
      const content = attrs.get('content')
      if (charset) named(charset[0].trim(), charset[1] + charset[0].length - charset[0].trimStart().length)
      else if (content && attrs.get('http-equiv')?.[0].toLowerCase() === 'content-type') {
        const c = /(charset\s*=\s*["']?)([^"';\s]+)/i.exec(content[0])
        if (c) named(c[2], content[1] + c.index + c[1].length)
      }
    } else if (/^(script|style|title|textarea)$/.test(name)) {
      const close = new RegExp(`</${name}[\\s/>]`, 'ig')
      close.lastIndex = i
      const end = close.exec(head)
      if (!end) break
      i = end.index
    }
  }
  return out
}

/** the declaration a file is read by */
export const declaredEncoding = (text: string, html: boolean): Declared | null => declarations(text, html, PRESCAN)[0] ?? null

/** what a declaration asks a file to be written in (`form`: what it is in) */
function meantBy(d: Declared, form: string): string {
  // (only an XML declaration can ask for UTF-16: a `<meta>` that says so is read as UTF-8)
  if (d.encoding.startsWith('utf-16')) return !d.xml ? 'utf-8' : form.startsWith('utf-16') ? form : 'utf-16le'
  return d.encoding === 'x-user-defined' ? 'windows-1252' : d.encoding
}

/** whether a declaration is true of a file in `encoding` (in a UTF-16 file the byte order mark is what counts) */
const agrees = (d: Declared, encoding: string) => meantBy(d, encoding) === encoding || (d.encoding.startsWith('utf-16') && encoding.startsWith('utf-16'))

/** the text with every declaration that is not true of `encoding` naming `label` */
export function redeclare(text: string, label: string, html: boolean, encoding = label): string {
  for (const d of declarations(text, html).reverse()) if (!agrees(d, encoding)) text = text.slice(0, d.start) + label + text.slice(d.end)
  return text
}

/** the first declaration of `now` that `before` did not have: one that was edited or typed */
function editedDeclaration(before: string, now: string, html: boolean): Declared | undefined {
  const had = declarations(before, html).map((d) => `${!!d.xml} ${d.encoding}`)
  return declarations(now, html).find((d) => {
    const k = had.indexOf(`${!!d.xml} ${d.encoding}`)
    if (k >= 0) had.splice(k, 1)
    return k < 0
  })
}

/** the encoding a file without a byte order mark says it is in, to be read in (the HTML standard's sniffing) */
function fromDeclaration(b: Uint8Array, html: boolean): string | null {
  const found = declaredEncoding(new TextDecoder('windows-1252').decode(b.subarray(0, PRESCAN)), html)?.encoding
  // (a declaration that could be read as ASCII is not in UTF-16)
  if (!found || found.startsWith('utf-16')) return null
  const encoding = found === 'x-user-defined' ? 'windows-1252' : found
  // UTF-8 is tried first anyway, and bytes that are not it are guessed: many files say UTF-8 and are not
  if (encoding === 'utf-8') return null
  // A file that says "iso-8859-1" and is UTF-8 is common; the other way round does not happen by chance (a letter
  // outside ASCII would have to be followed by the right punctuation every time). Browsers show mojibake there, and
  // an edit saved in the declared encoding would mix two encodings in one file.
  if (b.some((x) => x > 0x7f) && isUtf8(b)) return null
  return encoding
}

function isUtf8(b: Uint8Array): boolean {
  try {
    new TextDecoder('utf-8', { fatal: true }).decode(b)
    return true
  } catch {
    return false
  }
}

// ---------------------------------------------------------------- reading

const charsetOf = (type?: string) => /;\s*charset=["']?([^;"'\s]+)/i.exec(type ?? '')?.[1]

/** the bytes in `encoding`, a byte order mark kept as a character */
function decode(b: Uint8Array, encoding: string): string {
  if (encoding === 'utf-16be') {
    const swapped = new Uint8Array(b.length)
    for (let k = 0; k < b.length; k += 2) {
      swapped[k] = b[k + 1] ?? 0
      swapped[k + 1] = b[k]
    }
    return decodeWhole(new TextDecoder('utf-16le', { ignoreBOM: true }), swapped, 'The file', 'of text')
  }
  const text = decodeWhole(new TextDecoder(encoding, { ignoreBOM: true }), b, 'The file', 'of text')
  return composes(encoding) ? text.normalize('NFC') : text
}

const BOMS: Record<string, number[]> = { 'utf-8': [0xef, 0xbb, 0xbf], 'utf-16le': [0xff, 0xfe], 'utf-16be': [0xfe, 0xff] }

const startsWith = (b: Uint8Array, head: number[] | undefined) => !!head && head.every((x, k) => b[k] === x)

/**
 * The text of a file and its form. The encoding: the one asked for (`encoding`, a `TextDecoder` label), else the byte
 * order mark, then the declared charset of the transport (`type`), then what the file declares (`<meta>` of a web page,
 * an XML declaration), then UTF-8, then Windows-1258 (Excel's CSV on Vietnamese Windows) when the bytes read as
 * Vietnamese in it, then Windows-1252 (Excel's CSV on other Windows).
 */
export function readText(b: Uint8Array, type?: string, encoding?: string, onWarning?: (text: string) => void, html = false): { text: string; form: TextForm } {
  const read = (label: string, told?: boolean) => {
    const bom = startsWith(b, BOMS[label])
    const form: TextForm = { encoding: label, bom, html, ...(told && !bom ? { told: true as const } : {}) }
    return { text: decode(bom ? b.subarray(BOMS[label].length) : b, label), form }
  }
  if (encoding) {
    const label = knownEncoding(encoding)
    if (!label) throw new Error(`Unknown text encoding “${encoding}”`)
    return read(label, true)
  }
  const marked = Object.keys(BOMS).find((label) => startsWith(b, BOMS[label]))
  if (marked) return read(marked)
  const charset = charsetOf(type)
  const named = charset && knownEncoding(charset)
  if (named) return read(named, true)
  // (an unknown label: what the file says, else a guess)
  const label = fromDeclaration(b, html)
  if (label) return read(label)
  if (isUtf8(b)) return read('utf-8')
  if (isMostlyUtf8(b)) {
    onWarning?.(UTF8_REPLACEMENT_WARNING)
    return read('utf-8')
  }
  return read(isWindows1258(b) ? 'windows-1258' : 'windows-1252')
}

// ---------------------------------------------------------------- encoders

/** the bytes of a text, or null for one with a character the encoding cannot hold */
export type Encoder = (text: string) => Uint8Array | null

const DOUBLE_BYTE = new Set(['gbk', 'gb18030', 'big5', 'euc-jp', 'euc-kr', 'shift_jis'])
/** the state of an ISO-2022 stream runs across characters: not written here */
const STATEFUL = new Set(['iso-2022-jp', 'replacement'])

const encoders = new Map<string, Encoder | null>()

/** a writer of `encoding`, or null when it is not written; a legacy one is made of its decoder, when first asked for */
export function encoderOf(encoding: string): Encoder | null {
  let e = encoders.get(encoding)
  if (e === undefined) encoders.set(encoding, (e = makeEncoder(encoding)))
  return e
}

function makeEncoder(encoding: string): Encoder | null {
  if (encoding === 'utf-8') return (text) => new TextEncoder().encode(text)
  if (encoding === 'utf-16le' || encoding === 'utf-16be') {
    const le = encoding === 'utf-16le'
    return (text) => {
      const out = new Uint8Array(text.length * 2)
      const view = new DataView(out.buffer)
      for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), le)
      return out
    }
  }
  if (STATEFUL.has(encoding)) return null
  return tableEncoder(encoding)
}

/** every `[lead][trail]` pair */
function pairs(from: number, to: number, out: number[][] = []): number[][] {
  for (let a = from; a <= to; a++) for (let b = 0x40; b <= 0xfe; b++) out.push([a, b])
  return out
}

/** the sequences of an encoding, those the WHATWG encoder writes for a character before the others that give it */
function sequences(encoding: string): number[][][] {
  const singles = Array.from({ length: 256 }, (_, k) => [k])
  if (!DOUBLE_BYTE.has(encoding)) return [singles]
  const ascii = singles.slice(0, 128)
  const high = singles.slice(128)
  // (the Hong Kong additions below 0xA1 are read, and written only for a character that has no other bytes)
  if (encoding === 'big5') return [ascii, pairs(0xa1, 0xfe), pairs(0x81, 0xa0), high]
  // (NEC's copy of IBM's characters, rows 0xED and 0xEE: IBM's own are written)
  if (encoding === 'shift_jis') return [ascii, pairs(0x81, 0xec), pairs(0xef, 0xfc), pairs(0xed, 0xee), high]
  if (encoding === 'euc-jp') {
    // half-width kana after 0x8E, JIS X 0212 after 0x8F
    const kana: number[][] = []
    const more: number[][] = []
    for (let a = 0xa1; a <= 0xfe; a++) {
      kana.push([0x8e, a])
      for (let b = 0xa1; b <= 0xfe; b++) more.push([0x8f, a, b])
    }
    return [ascii, kana, pairs(0xa1, 0xfe), more, high]
  }
  // (GBK writes € as 0x80, GB 18030 as A2 E3)
  if (encoding === 'gbk') return [ascii, high, pairs(0x81, 0xfe)]
  if (encoding === 'gb18030') {
    const four: number[][] = []
    for (let p = 0; p < 39420; p++) four.push(gbFour(p))
    return [ascii, pairs(0x81, 0xfe), four, high]
  }
  return [ascii, pairs(0x81, 0xfe), high]
}

/** GB 18030's four bytes for a pointer */
const gbFour = (p: number) => [0x81 + Math.floor(p / 12600), 0x30 + (Math.floor(p / 1260) % 10), 0x81 + (Math.floor(p / 10) % 126), 0x30 + (p % 10)]

/** the characters for which the WHATWG Big5 encoder writes the last of their pointers */
const BIG5_LAST = new Set(['\u2550', '\u255e', '\u2561', '\u256a', '\u5341', '\u5345'])
/** Windows-1258's tone marks */
const TONES = /[\u0300\u0301\u0303\u0309\u0323]/g

function tableEncoder(encoding: string): Encoder {
  /** a character (or, in Big5, a letter with its mark) → its bytes, the first highest */
  const table = new Map<string, number>()
  const decoder = new TextDecoder(encoding, { ignoreBOM: true })
  for (const group of sequences(encoding)) {
    // decoded in one call, a line each: a sequence that is none ends before the line break
    const all: number[] = []
    for (const s of group) {
      // (a line break in a sequence would be taken for the one after it)
      if (s.length === 1 && (s[0] === 10 || s[0] === 13)) all.push(0x20)
      else all.push(...s)
      all.push(10)
    }
    const texts = decoder.decode(new Uint8Array(all)).split('\n')
    group.forEach((s, k) => {
      const t = s.length === 1 && (s[0] === 10 || s[0] === 13) ? String.fromCharCode(s[0]) : texts[k]
      const one = [...t].length === 1 || (encoding === 'big5' && /^.[\u0304\u030c]$/.test(t))
      // (a single byte that begins a pair decodes to nothing by itself)
      if (!one || t.includes('\uFFFD') || (table.has(t) && !(encoding === 'big5' && BIG5_LAST.has(t) && s[0] >= 0xa1))) return
      table.set(t, s.reduce((n, x) => n * 256 + x, 0))
    })
  }
  const bytesOf = (c: string): number | undefined => {
    const found = table.get(c)
    if (found !== undefined || encoding !== 'gb18030') return found
    const cp = c.codePointAt(0)!
    return cp < 0x10000 ? undefined : gbFour(189000 + cp - 0x10000).reduce((n, x) => n * 256 + x, 0)
  }
  return (text) => {
    const out: number[] = []
    const put = (n: number) => {
      if (n > 0xffffff) out.push(Math.floor(n / 0x1000000))
      if (n > 0xffff) out.push((n >>> 16) & 0xff)
      if (n > 0xff) out.push((n >>> 8) & 0xff)
      out.push(n & 0xff)
    }
    const chars = Array.from(text)
    for (let i = 0; i < chars.length; i++) {
      const pair = encoding === 'big5' && i + 1 < chars.length ? table.get(chars[i] + chars[i + 1]) : undefined
      if (pair !== undefined) {
        put(pair)
        i++
        continue
      }
      let n = bytesOf(chars[i])
      if (n !== undefined) {
        put(n)
        continue
      }
      if (!composes(encoding)) return null
      // Windows-1258 has the letter (â, ơ…) and its tone mark apart
      const apart = chars[i].normalize('NFD')
      const tones = apart.match(TONES)
      n = tones ? bytesOf(apart.replace(TONES, '').normalize('NFC')) : undefined
      if (n === undefined) return null
      put(n)
      for (const t of tones!) put(bytesOf(t)!)
    }
    return new Uint8Array(out)
  }
}

// ---------------------------------------------------------------- lines and their differences

interface Line {
  text: string
  /** its line break, '' at the end of a file without one */
  eol: string
}

function linesOf(text: string): Line[] {
  const out: Line[] = []
  const breaks = /\r\n|\r|\n/g
  let at = 0
  for (let m = breaks.exec(text); m; m = breaks.exec(text)) {
    out.push({ text: text.slice(at, m.index), eol: m[0] })
    at = breaks.lastIndex
  }
  if (at < text.length) out.push({ text: text.slice(at), eol: '' })
  return out
}

/** Myers' algorithm is run over so many differences at a time */
const MAX_DIFFERENCES = 1000

/**
 * For each of `b` the index in `a` it is the same as, in order (-1: none). The common head and tail, then the items
 * found once on each side as anchors (patience diff), and Myers' algorithm between them where there are none.
 */
export function matchItems(a: string[], b: string[]): Int32Array {
  const match = new Int32Array(b.length).fill(-1)
  const todo = [[0, a.length, 0, b.length]]
  while (todo.length) {
    let [a0, a1, b0, b1] = todo.pop()!
    while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) match[b0++] = a0++
    while (a0 < a1 && b0 < b1 && a[a1 - 1] === b[b1 - 1]) match[--b1] = --a1
    if (a0 === a1 || b0 === b1) continue
    const anchors = uniqueInBoth(a, a0, a1, b, b0, b1)
    if (!anchors.length) {
      common(a, a0, a1, b, b0, b1, match)
      continue
    }
    for (const [x, y] of anchors) {
      match[y] = x
      todo.push([a0, x, b0, y])
      a0 = x + 1
      b0 = y + 1
    }
    todo.push([a0, a1, b0, b1])
  }
  return match
}

/** the longest run, in order on both sides, of the items that are once in each */
function uniqueInBoth(a: string[], a0: number, a1: number, b: string[], b0: number, b1: number): [number, number][] {
  /** an item → where it is in `a` and in `b` (-1: not yet, -2: more than once) */
  const at = new Map<string, [number, number]>()
  for (let x = a0; x < a1; x++) {
    const found = at.get(a[x])
    if (found) found[0] = -2
    else at.set(a[x], [x, -1])
  }
  for (let y = b0; y < b1; y++) {
    const found = at.get(b[y])
    if (found) found[1] = found[1] === -1 ? y : -2
  }
  const both: [number, number][] = []
  for (let y = b0; y < b1; y++) {
    const found = at.get(b[y])
    if (found && found[0] >= 0 && found[1] === y) both.push([found[0], y])
  }
  // longest increasing run of the places in `a`
  const ends: number[] = []
  const before = new Array<number>(both.length)
  both.forEach(([x], k) => {
    let lo = 0
    let hi = ends.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (both[ends[mid]][0] < x) lo = mid + 1
      else hi = mid
    }
    before[k] = lo ? ends[lo - 1] : -1
    ends[lo] = k
  })
  const out: [number, number][] = []
  for (let k = ends.length ? ends[ends.length - 1] : -1; k >= 0; k = before[k]) out.push(both[k])
  return out.reverse()
}

/** pairs what two stretches have in common: what only one side has is set aside first, as it pairs with nothing */
function common(a: string[], a0: number, a1: number, b: string[], b0: number, b1: number, match: Int32Array): void {
  const inB = new Set<string>()
  for (let y = b0; y < b1; y++) inB.add(b[y])
  const xs: number[] = []
  const inA = new Set<string>()
  for (let x = a0; x < a1; x++) {
    if (!inB.has(a[x])) continue
    xs.push(x)
    inA.add(a[x])
  }
  const ys: number[] = []
  for (let y = b0; y < b1; y++) if (inA.has(b[y])) ys.push(y)
  myers(
    xs.map((x) => a[x]),
    ys.map((y) => b[y]),
    (x, y) => (match[ys[y]] = xs[x]),
  )
}

/**
 * Myers' shortest edit script, `pair` told of the items kept. Past `MAX_DIFFERENCES` the path that has kept the most
 * so far is taken and the search goes on from its end, so any number of differences is followed in time that grows
 * with the input, not with its square.
 */
function myers(a: string[], b: string[], pair: (x: number, y: number) => void): void {
  let a0 = 0
  let b0 = 0
  while (a0 < a.length && b0 < b.length) {
    const n = a.length - a0
    const m = b.length - b0
    const max = Math.min(n + m, MAX_DIFFERENCES)
    /** the furthest x of each diagonal k = x - y, at k + max + 1 */
    const v = new Int32Array(2 * max + 3)
    /** for each number of differences d, v's diagonals -d … d */
    const trace: Int32Array[] = []
    let endX = -1
    let endY = -1
    let d = 0
    search: for (; d <= max; d++) {
      for (let k = -d; k <= d; k += 2) {
        let x = k === -d || (k !== d && v[k + max] < v[k + max + 2]) ? v[k + max + 2] : v[k + max] + 1
        let y = x - k
        while (x < n && y < m && a[a0 + x] === b[b0 + y]) x++, y++
        v[k + max + 1] = x
        // the end; or, out of differences, the furthest point inside (x + y - d: twice the items kept)
        if ((x >= n && y >= m) || (d === max && x <= n && y <= m && x + y > endX + endY)) {
          endX = x
          endY = y
          if (x >= n && y >= m) break search
        }
      }
      trace.push(v.slice(max + 1 - d, max + 2 + d))
    }
    // (no point inside to go on from: what is left pairs with nothing)
    if (endX + endY <= 0) return
    // back along the way there
    let x = endX
    let y = endY
    for (let e = Math.min(d, max); e > 0; e--) {
      const last = trace[e - 1]
      const get = (j: number) => last[j + e - 1] ?? 0
      const j = x - y
      const down = j === -e || (j !== e && get(j - 1) < get(j + 1))
      const px = get(down ? j + 1 : j - 1)
      const py = px - (down ? j + 1 : j - 1)
      const sx = down ? px : px + 1
      while (x > sx) pair(a0 + --x, b0 + --y)
      x = px
      y = py
    }
    while (x > 0 && y > 0) pair(a0 + --x, b0 + --y)
    a0 += endX
    b0 += endY
  }
}

// ---------------------------------------------------------------- writing

/** where each line of `b` (from `from`) ends, its break included, and where the break starts */
function byteLines(b: Uint8Array, from: number, encoding: string): [start: number, brk: number, end: number][] {
  const wide = encoding.startsWith('utf-16')
  const unit = wide ? 2 : 1
  const low = encoding === 'utf-16be' ? 1 : 0
  const code = (i: number) => (!wide ? b[i] : i + 1 < b.length && b[i + 1 - low] === 0 ? b[i + low] : -1)
  const out: [number, number, number][] = []
  let start = from
  for (let i = from; i < b.length; i += unit) {
    const c = code(i)
    if (c !== 10 && c !== 13) continue
    const brk = i
    if (c === 13 && i + unit < b.length && code(i + unit) === 10) i += unit
    out.push([start, brk, i + unit])
    start = i + unit
  }
  if (start < b.length) out.push([start, b.length, b.length])
  return out
}

/**
 * Where a line is cut to keep what of an edited one was not edited: after ASCII punctuation and spaces, which are
 * never a part of another character's bytes (digits are, in GB 18030).
 */
const CUT = /[^\t !-/:-?]*[\t !-/:-?]|[^\t !-/:-?]+/g
const cutsAfter = (c: number) => c === 9 || (c >= 32 && c < 48) || (c >= 58 && c < 64)

/** the pieces of a line's text and, when they are as many, the bytes of each */
function pieces(text: string, b: Uint8Array, encoding: string): { text: string; bytes: Uint8Array }[] {
  const texts = text.match(CUT) ?? []
  const wide = encoding.startsWith('utf-16')
  const low = encoding === 'utf-16be' ? 1 : 0
  const cuts: number[] = []
  for (let i = 0; i < b.length; i += wide ? 2 : 1) {
    if (wide ? b[i + 1 - low] === 0 && cutsAfter(b[i + low]) : cutsAfter(b[i])) cuts.push(i + (wide ? 2 : 1))
  }
  if (cuts[cuts.length - 1] !== b.length && b.length) cuts.push(b.length)
  // (not as many: nothing of it is kept apart from the rest)
  return cuts.length === texts.length ? texts.map((text, k) => ({ text, bytes: b.subarray(k ? cuts[k - 1] : 0, cuts[k]) })) : [{ text, bytes: b }]
}

/** the line break most of the lines end in (the first of them when as many do), '\n' for a file with none */
function usualBreak(lines: Line[]): string {
  const count = new Map<string, number>()
  for (const l of lines) if (l.eol) count.set(l.eol, (count.get(l.eol) ?? 0) + 1)
  let best = '\n'
  let n = 0
  for (const [eol, k] of count) if (k > n) [best, n] = [eol, k]
  return best
}

function joined(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of parts) {
    out.set(p, at)
    at += p.length
  }
  return out
}

interface Original {
  b: Uint8Array
  lines: Line[]
  /** the bytes of each line; null when they cannot be told apart (ISO-2022-JP) */
  at: ReturnType<typeof byteLines> | null
}

/**
 * The file's lines `now` in `encoding`. A line that the file has keeps its bytes and its line break; in one that was
 * edited, the words the file has keep their bytes; the rest is encoded. `copy` false: the encoding is not the file's, all
 * is encoded (each line still ends as it did). null when a character does not fit.
 */
function assemble(now: Line[], old: Original, encoding: string, bom: boolean, copy: boolean): Uint8Array | null {
  const encode = encoderOf(encoding)
  if (!encode) return null
  const match = matchItems(
    old.lines.map((l) => l.text),
    now.map((l) => l.text),
  )
  const usual = usualBreak(old.lines)
  const out: Uint8Array[] = []
  if (bom) out.push(new Uint8Array(BOMS[encoding] ?? []))
  const breaks = new Map<string, Uint8Array>()
  const brk = (eol: string) => {
    let b = breaks.get(eol)
    if (!b) breaks.set(eol, (b = encode(eol)!))
    return b
  }
  // A lone CR, an empty line, then LF would read as one CRLF, and the empty line would be gone: such a line ends in CR
  // too.
  let cr = false
  const end = (empty: boolean, eol: string, had?: Uint8Array) => {
    const merges = cr && empty && eol === '\n'
    out.push(merges ? brk('\r') : (had ?? brk(eol)))
    cr = merges || eol === '\r'
  }
  /** lines of `now` with none in the file, and the file's lines they took the place of */
  const rewrite = (from: number, to: number, a0: number, a1: number): boolean => {
    const had = copy && old.at ? old.at.slice(a0, a1).flatMap(([s, e], k) => pieces(old.lines[a0 + k].text, old.b.subarray(s, e), encoding)) : []
    const want = now.slice(from, to).map((l) => l.text.match(CUT) ?? [])
    const kept = matchItems(
      had.map((p) => p.text),
      want.flat(),
    )
    let k = 0
    for (let y = from; y < to; y++) {
      let typed = ''
      const flush = () => {
        const bytes = typed ? encode(typed) : null
        if (typed && !bytes) return false
        if (bytes) out.push(bytes)
        typed = ''
        return true
      }
      for (const piece of want[y - from]) {
        const x = kept[k++]
        if (x < 0) typed += piece
        else if (!flush()) return false
        else out.push(had[x].bytes)
      }
      if (!flush()) return false
      // (a line edited where it was keeps its break, which was not edited; lines added or merged take the usual one)
      if (now[y].eol) end(!now[y].text, (to - from === a1 - a0 && old.lines[a0 + y - from].eol) || usual)
    }
    return true
  }
  /** the first line of `now`, and of the file, not yet written */
  let y = 0
  let x = 0
  for (let j = 0; j <= now.length; j++) {
    const i = j < now.length ? match[j] : old.lines.length
    if (i < 0) continue
    if (j > y && !rewrite(y, j, x, i)) return null
    y = j + 1
    x = i + 1
    if (j === now.length) break
    const line = old.lines[i]
    const at = copy ? old.at?.[i] : undefined
    if (at) out.push(old.b.subarray(at[0], at[1]))
    else {
      const bytes = encode(line.text)
      if (!bytes) return null
      out.push(bytes)
    }
    // (the file ends as the text does: with a line break or without)
    if (!now[j].eol) continue
    end(!line.text, line.eol || usual, at && at[2] > at[1] ? old.b.subarray(at[1], at[2]) : undefined)
  }
  return joined(out)
}

/** a text for what it says: whatever its line breaks are */
const inOneBreak = (text: string) => text.replace(/\r\n?/g, '\n')

/**
 * The bytes of the file `original`, read as `form`, with `text` as its text now. An unchanged text gives the original
 * bytes. An edited one is written so that it reads as `text` and says what it is in: a declaration that was edited is
 * followed, one that was not true is made true, and a character the encoding cannot hold makes the whole file UTF-8.
 */
export function writeText(original: Uint8Array, form: TextForm, text: string): Written {
  const skip = form.bom ? (BOMS[form.encoding]?.length ?? 0) : 0
  const before = decode(original.subarray(skip), form.encoding)
  // (a Markdown file's text is given with its byte order mark)
  let now = form.bom && text.startsWith('\uFEFF') && !before.startsWith('\uFEFF') ? text.slice(1) : text
  // (half a surrogate pair is no character: written as U+FFFD, as UTF-8 writes it)
  now = now.replace(/\p{Surrogate}/gu, '\uFFFD')
  if (composes(form.encoding)) now = now.normalize('NFC')
  if (inOneBreak(now) === inOneBreak(before)) return { bytes: original, encoding: form.encoding }

  let encoding = form.encoding
  let bom = form.bom
  const edited = editedDeclaration(before, now, form.html)
  const first = declarations(before, form.html)[0]
  if (edited) {
    encoding = meantBy(edited, form.encoding)
    if (encoding !== form.encoding) bom = encoding.startsWith('utf-16')
    // the others, brought in line with it (as it was typed, where that is a name for it)
    const typed = now.slice(edited.start, edited.end)
    now = redeclare(now, knownEncoding(typed) === encoding ? typed : encoding, form.html, encoding)
  } else if (!form.told && first && meantBy(first, encoding) === 'utf-8' && !encoding.startsWith('utf-')) {
    // it says UTF-8 and was read by a guess: all of it is UTF-8 from now on
    encoding = 'utf-8'
    bom = false
    now = redeclare(now, encoding, form.html)
  } else if (!form.told && encoding === 'utf-8') {
    // it says something else and is UTF-8: what is shown here is what others should see
    now = redeclare(now, encoding, form.html)
  }
  if (composes(encoding)) now = now.normalize('NFC')

  const lines = linesOf(before)
  const at = byteLines(original, skip, form.encoding)
  const old: Original = { b: original, lines, at: at.length === lines.length ? at : null }
  /** the bytes, if they read as the text: asked of them, not inferred from how they were put together */
  const written = (next: string, encoding: string, bom: boolean, copy: boolean) => {
    const bytes = assemble(linesOf(next), old, encoding, bom, copy)
    return bytes && inOneBreak(decode(bytes.subarray(bom ? BOMS[encoding].length : 0), encoding)) === inOneBreak(next) ? bytes : null
  }
  // with the file's own bytes where nothing was edited; if those would read otherwise there (a character cut short
  // that now ends the file, or takes what follows it), every line afresh
  const bytes = (encoding === form.encoding ? written(now, encoding, bom, true) : null) ?? written(now, encoding, bom, false)
  if (bytes) return { bytes, encoding }
  // UTF-8. A web page that does not say what it is in gets a byte order mark, which browsers go by; in other files a
  // mark would be bytes nobody typed, which break a script's `#!`, JSON and configuration files
  const mark = form.html && !declarations(now, form.html).length
  return { bytes: assemble(linesOf(redeclare(now, 'utf-8', form.html)), old, 'utf-8', mark, false)!, encoding: 'utf-8', unfit: encoding }
}
