/**
 * Right-to-left text in the PDFs, for documents, sheets and slides alike: which characters stand which way, and the order
 * the pieces of a line are drawn in (the Unicode bidirectional algorithm, UAX #9). The views have this from the browser.
 */

/**
 * Characters that are strong right to left: the blocks of the right-to-left scripts (Hebrew, Arabic, Syriac, Thaana, N'Ko,
 * Samaritan, Mandaic…; their presentation forms), those of the supplementary planes (Phoenician, Adlam, Mende Kikakui,
 * Arabic mathematical symbols…), and the marks U+200F and U+061C. Every test of a direction goes by these ranges.
 */
const RTL_RANGES: [number, number][] = [[0x590, 0x8ff], [0x200f, 0x200f], [0xfb1d, 0xfdff], [0xfe70, 0xfeff], [0x10800, 0x10fff], [0x1e800, 0x1efff]]
export const isRtlCp = (cp: number) => cp >= 0x590 && RTL_RANGES.some(([a, b]) => cp >= a && cp <= b)
/** text with a right-to-left character in it (a surrogate pair is one character: the `u` flag) */
export const RTL = new RegExp(`[${RTL_RANGES.map(([a, b]) => `\\u{${a.toString(16)}}-\\u{${b.toString(16)}}`).join('')}]`, 'u')

/** the bidirectional classes of UAX #9 that the implicit rules use (explicit embeddings and isolates are passed over, as BN) */
type Class = 'L' | 'R' | 'AL' | 'EN' | 'ES' | 'ET' | 'AN' | 'CS' | 'NSM' | 'BN' | 'B' | 'S' | 'WS' | 'ON'

/** [first, last] of the code points of a class that no general category of Unicode gives (DerivedBidiClass.txt, Unicode 15.1) */
const LISTED: [Class, number[]][] = [
  ['EN', [0x30, 0x39, 0xb2, 0xb3, 0xb9, 0xb9, 0x6f0, 0x6f9, 0x2070, 0x2070, 0x2074, 0x2079, 0x2080, 0x2089, 0x2488, 0x249b, 0xff10, 0xff19, 0x102e1, 0x102fb, 0x1d7ce, 0x1d7ff, 0x1f100, 0x1f10a, 0x1fbf0, 0x1fbf9]],
  ['ES', [0x2b, 0x2b, 0x2d, 0x2d, 0x207a, 0x207b, 0x208a, 0x208b, 0x2212, 0x2212, 0xfb29, 0xfb29, 0xfe62, 0xfe63, 0xff0b, 0xff0b, 0xff0d, 0xff0d]],
  ['ET', [0x23, 0x25, 0xa2, 0xa5, 0xb0, 0xb1, 0x58f, 0x58f, 0x609, 0x60a, 0x66a, 0x66a, 0x9f2, 0x9f3, 0x9fb, 0x9fb, 0xaf1, 0xaf1, 0xbf9, 0xbf9, 0xe3f, 0xe3f, 0x17db, 0x17db, 0x2030, 0x2034, 0x20a0, 0x20cf, 0x212e, 0x212e, 0x2213, 0x2213, 0xa838, 0xa839, 0xfe5f, 0xfe5f, 0xfe69, 0xfe6a, 0xff03, 0xff05, 0xffe0, 0xffe1, 0xffe5, 0xffe6]],
  ['AN', [0x600, 0x605, 0x660, 0x669, 0x66b, 0x66c, 0x6dd, 0x6dd, 0x890, 0x891, 0x8e2, 0x8e2, 0x10d30, 0x10d39, 0x10e60, 0x10e7e]],
  ['CS', [0x2c, 0x2c, 0x2e, 0x2f, 0x3a, 0x3a, 0xa0, 0xa0, 0x60c, 0x60c, 0x202f, 0x202f, 0x2044, 0x2044, 0xfe50, 0xfe50, 0xfe52, 0xfe52, 0xfe55, 0xfe55, 0xff0c, 0xff0c, 0xff0e, 0xff0f, 0xff1a, 0xff1a]],
  ['B', [0xa, 0xa, 0xd, 0xd, 0x1c, 0x1e, 0x85, 0x85, 0x2029, 0x2029]],
  ['S', [0x9, 0x9, 0xb, 0xb, 0x1f, 0x1f]],
  // (neutrals that are no punctuation or symbol by their category, and those in the blocks of right-to-left letters)
  ['ON', [0xbc, 0xbe, 0x2b9, 0x2ba, 0x2c6, 0x2cf, 0x374, 0x374, 0x606, 0x607, 0x60e, 0x60f, 0x6de, 0x6de, 0x6e9, 0x6e9, 0x7f6, 0x7f9, 0xfd3e, 0xfd4f, 0xfdcf, 0xfdcf, 0xfdfd, 0xfdff, 0x2150, 0x215f, 0x2189, 0x2189, 0x2460, 0x2487, 0x24ea, 0x24ff, 0x2776, 0x2793, 0x3008, 0x3020, 0x3251, 0x325f, 0x32b1, 0x32bf, 0x10b39, 0x10b3f, 0x1091f, 0x1091f]],
  ['WS', [0xc, 0xc, 0x20, 0x20, 0x1680, 0x1680, 0x2000, 0x200a, 0x2028, 0x2028, 0x205f, 0x205f, 0x3000, 0x3000]],
]
/** the blocks of right-to-left letters that are class R; the others of `RTL_RANGES` are Arabic letters (AL) */
const HEBREW_LIKE: [number, number][] = [[0x590, 0x5ff], [0x7c0, 0x85f], [0xfb1d, 0xfb4f], [0x10800, 0x10cff], [0x10d40, 0x10f2f], [0x10f70, 0x10fff], [0x1e800, 0x1ec6f], [0x1ecc0, 0x1ecff], [0x1ed50, 0x1edff], [0x1ef00, 0x1efff]]

function classOf(cp: number): Class {
  // (letters first: most of any text)
  if ((cp >= 0x61 && cp <= 0x7a) || (cp >= 0x41 && cp <= 0x5a) || cp === 0x200e) return 'L'
  if (cp === 0x200f) return 'R'
  if (cp === 0x61c) return 'AL'
  for (const [c, r] of LISTED) for (let i = 0; i < r.length; i += 2) if (cp >= r[i] && cp <= r[i + 1]) return c
  const ch = String.fromCodePoint(cp)
  if (/[\p{Mn}\p{Me}]/u.test(ch)) return 'NSM'
  if (/[\p{Cc}\p{Cf}]/u.test(ch)) return 'BN'
  if (isRtlCp(cp)) return HEBREW_LIKE.some(([a, b]) => cp >= a && cp <= b) ? 'R' : 'AL'
  // (the punctuation of the other scripts is left-to-right, as their letters are)
  return NEUTRAL_BLOCKS.some(([a, b]) => cp >= a && cp <= b) && /[\p{P}\p{S}]/u.test(ch) ? 'ON' : 'L'
}

/** where punctuation and symbols are neutral: the general ones, not those of one left-to-right script */
const NEUTRAL_BLOCKS: [number, number][] = [[0, 0x482], [0x58a, 0x58e], [0xf3a, 0xf3d], [0x1390, 0x1400], [0x169b, 0x169c], [0x1800, 0x180a], [0x1fbd, 0x2bff], [0x2ce5, 0x2cff], [0x2e00, 0x303f], [0x30a0, 0x30a0], [0x30fb, 0x30fb], [0x31c0, 0x33ff], [0x4dc0, 0x4dff], [0xa490, 0xa4cf], [0xfe10, 0xfe6f], [0xff00, 0xffff], [0x10100, 0x101ff], [0x1d100, 0x1d35f], [0x1eef0, 0x1eef1], [0x1f000, 0x1fbff]]

/** the pairs of brackets of the rule N0 (BidiBrackets.txt), each opening one before its closing one */
const BRACKETS = '()[]{}༺༻༼༽᚛᚜⁅⁆⁽⁾₍₎⌈⌉⌊⌋〈〉❨❩❪❫❬❭❮❯❰❱❲❳❴❵⟅⟆⟦⟧⟨⟩⟪⟫⟬⟭⟮⟯⦃⦄⦅⦆⦇⦈⦉⦊⦋⦌⦍⦐⦏⦎⦑⦒⦓⦔⦕⦖⦗⦘⧘⧙⧚⧛⧼⧽⸢⸣⸤⸥⸦⸧⸨⸩〈〉《》「」『』【】〔〕〖〗〘〙〚〛﹙﹚﹛﹜﹝﹞（）［］｛｝｟｠｢｣'

/** the other characters that are drawn mirrored right to left (BidiMirroring.txt), in pairs; the brackets are too */
const MIRRORED = '<>«»‹›≤≥≦≧≪≫≮≯∈∋∉∌⊂⊃⊆⊇⊊⊋⊰⊱⋖⋗⋘⋙﹤﹥＜＞'
const mirrors = new Map<number, number>()
for (const list of [BRACKETS, MIRRORED]) for (let i = 0; i < list.length; i += 2) mirrors.set(list.charCodeAt(i), list.charCodeAt(i + 1)).set(list.charCodeAt(i + 1), list.charCodeAt(i))

/** the character drawn for `cp` in right-to-left text (rule L4): "(" for ")" and the like */
export const mirrored = (cp: number): number => mirrors.get(cp) ?? cp

/**
 * The embedding level of each UTF-16 unit of the text of a paragraph whose level is `base` (1: right to left), by the
 * rules of UAX #9 from W1 to I2, and L1 for tabs and paragraph separators (the spaces that end a line are the line's).
 * The explicit embeddings, overrides and isolates (U+202A…U+202E, U+2066…U+2069) are not followed: files of office
 * programs say a direction by the paragraph. The two units of a surrogate pair get the same level.
 */
export function resolveBidi(text: string, base: 0 | 1): Uint8Array {
  const n = text.length
  const levels = new Uint8Array(n).fill(base)
  // the characters that count (not the BN ones), their first unit and class as it is resolved
  const at: number[] = []
  const cls: Class[] = []
  const was: Class[] = []
  for (let i = 0; i < n; ) {
    const cp = text.codePointAt(i)!
    const c = classOf(cp)
    if (c !== 'BN') at.push(i), cls.push(c), was.push(c)
    i += cp > 0xffff ? 2 : 1
  }
  const m = cls.length
  const edge: Class = base ? 'R' : 'L'
  // W1 to W3: a mark goes as what it is on; a number after Arabic letters is an Arabic one
  let strong: Class = edge
  for (let i = 0; i < m; i++) {
    if (cls[i] === 'NSM') cls[i] = i ? cls[i - 1] : edge
    const c = cls[i]
    if (c === 'L' || c === 'R' || c === 'AL') strong = c
    else if (c === 'EN' && strong === 'AL') cls[i] = 'AN'
  }
  for (let i = 0; i < m; i++) if (cls[i] === 'AL') cls[i] = 'R'
  // W4: one separator between two numbers
  for (let i = 1; i + 1 < m; i++) {
    const [a, b] = [cls[i - 1], cls[i + 1]]
    if (a === b && ((cls[i] === 'ES' && a === 'EN') || (cls[i] === 'CS' && (a === 'EN' || a === 'AN')))) cls[i] = a
  }
  // W5: terminators beside a European number (100%, $5) are of it
  for (let i = 0; i < m; ) {
    if (cls[i] !== 'ET') {
      i++
      continue
    }
    let j = i
    while (j < m && cls[j] === 'ET') j++
    if (cls[i - 1] === 'EN' || cls[j] === 'EN') cls.fill('EN', i, j)
    i = j
  }
  // W6, W7
  strong = edge
  for (let i = 0; i < m; i++) {
    const c = cls[i]
    if (c === 'ES' || c === 'ET' || c === 'CS') cls[i] = 'ON'
    else if (c === 'L' || c === 'R') strong = c
    else if (c === 'EN' && strong === 'L') cls[i] = 'L'
  }
  brackets(text, at, cls, was, edge)
  // N1, N2: neutrals between two of one direction go as they do (a number counts as right to left), else as the paragraph
  const side = (c: Class): Class => (c === 'L' ? 'L' : 'R')
  const neutral = (c: Class) => c === 'ON' || c === 'WS' || c === 'S' || c === 'B'
  for (let i = 0; i < m; ) {
    if (!neutral(cls[i])) {
      i++
      continue
    }
    let j = i
    while (j < m && neutral(cls[j])) j++
    const left = i ? side(cls[i - 1]) : edge
    const right = j < m ? side(cls[j]) : edge
    cls.fill(left === right ? left : edge, i, j)
    i = j
  }
  // I1, I2
  for (let i = 0; i < m; i++) {
    const c = cls[i]
    levels[at[i]] = c === 'L' ? base * 2 : c === 'R' ? 1 : 2
  }
  // L1: tabs and separators, and the spaces before them, stand at the paragraph's level
  for (let i = 0, spaces = -1; i < m; i++) {
    if (was[i] === 'S' || was[i] === 'B') {
      for (let k = spaces < 0 ? i : spaces; k <= i; k++) levels[at[k]] = base
      spaces = -1
    } else if (was[i] === 'WS') spaces = spaces < 0 ? i : spaces
    else spaces = -1
  }
  // what was passed over goes with what is before it (the second half of a surrogate pair too)
  for (let i = 0, k = 0, level: number = base; i < n; i++) {
    if (k < m && at[k] === i) level = levels[at[k++]]
    else levels[i] = level
  }
  return levels
}

/** N0: a pair of brackets goes as one, by what it holds, else by what is before it */
function brackets(text: string, at: number[], cls: Class[], was: Class[], edge: Class): void {
  const pairs: [number, number][] = []
  /** the opening brackets not closed yet, at most 63 (BD16) */
  const open: { close: string; i: number }[] = []
  // (〈 and 〈 are one bracket: U+2329 and U+3008 are canonically equivalent)
  const same = (c: string) => (c === '\u2329' ? '\u3008' : c === '\u232a' ? '\u3009' : c)
  for (let i = 0; i < cls.length; i++) {
    if (cls[i] !== 'ON') continue
    const ch = same(text[at[i]])
    const k = BRACKETS.indexOf(ch)
    if (k < 0) continue
    if (!(k & 1)) {
      if (open.length === 63) break
      open.push({ close: BRACKETS[k + 1], i })
      continue
    }
    for (let s = open.length - 1; s >= 0; s--) {
      if (open[s].close !== ch) continue
      pairs.push([open[s].i, i])
      open.length = s
      break
    }
  }
  if (!pairs.length) return
  pairs.sort((a, b) => a[0] - b[0])
  const dir = (c: Class): Class | null => (c === 'L' ? 'L' : c === 'R' || c === 'EN' || c === 'AN' ? 'R' : null)
  // the last strong direction before each place, carried along as the pairs are passed (they are in order of opening)
  let before: Class = edge
  let seen = 0
  /** how many characters of each direction are before a place: what a pair holds is a difference of two */
  const count = (want: Class) => {
    const out = new Int32Array(cls.length + 1)
    for (let i = 0; i < cls.length; i++) out[i + 1] = out[i] + (dir(cls[i]) === want ? 1 : 0)
    return out
  }
  const other: Class = edge === 'L' ? 'R' : 'L'
  const withIt = count(edge)
  const against = count(other)
  for (const [a, b] of pairs) {
    for (; seen < a; seen++) before = dir(cls[seen]) ?? before
    let to: Class
    if (withIt[b] > withIt[a + 1]) to = edge
    else if (against[b] > against[a + 1]) to = before === other ? other : edge
    else continue
    for (const k of [a, b]) {
      cls[k] = to
      // (the marks on a bracket go with it)
      for (let i = k + 1; i < cls.length && was[i] === 'NSM'; i++) cls[i] = to
    }
  }
}

/** the items of a line in the order they are drawn from the left: the reversals of the bidirectional algorithm's rule L2 */
function visualOrder<T>(items: T[], levels: number[]): T[] {
  let max = 0
  let minOdd = Infinity
  for (const l of levels) {
    if (l > max) max = l
    if (l & 1 && l < minOdd) minOdd = l
  }
  const out = items.slice()
  const lv = levels.slice()
  for (let l = max; l >= minOdd; l--) {
    for (let i = 0; i < out.length; ) {
      if (lv[i] < l) {
        i++
        continue
      }
      let j = i
      while (j < out.length && lv[j] >= l) j++
      out.splice(i, j - i, ...out.slice(i, j).reverse())
      lv.splice(i, j - i, ...lv.slice(i, j).reverse())
      i = j
    }
  }
  return out
}

/** a part of a line: what it is of, and the characters [from, to) of it */
type LinePart = [unknown, number, number, ...unknown[]]

/**
 * The parts of a line in the order they are drawn from the left (L2), each at its level. The spaces that end the line
 * stand at the paragraph's level (L1), so at its end of the line: `cut` says where in a part they begin, and they come
 * back in `trail` too, for the caller to hang them out of the line.
 */
export function orderLine<T extends LinePart>(parts: T[], base: number, level: (p: T) => number, cut: (p: T) => number): { parts: T[]; trail: T[] } {
  const ordered: T[] = []
  const levels: number[] = []
  const trail: T[] = []
  for (const part of parts) {
    const [, a, b] = part
    const at = cut(part)
    if (at > a) ordered.push([part[0], a, at, ...part.slice(3)] as T), levels.push(level(part))
    if (at < b) {
      const rest = [part[0], at, b, ...part.slice(3)] as T
      ordered.push(rest), levels.push(base), trail.push(rest)
    }
  }
  return { parts: visualOrder(ordered, levels), trail }
}
