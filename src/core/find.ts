/**
 * Find in a document or a sheet: text and query are compared in NFC, lower case unless `matchCase`, so "Việt" typed composed matches "Việt" pasted
 * decomposed (macOS file names, web text). Positions are those of the original text.
 */

/** what is compared of a text, without the positions of `findAll`; one sigma: lower case writes the last one of a word as ς, by what is around it */
export const comparable = (text: string, matchCase = false) => {
  const t = text.normalize('NFC')
  return matchCase ? t : t.toLowerCase().replaceAll('ς', 'σ')
}

/** a base character with the combining marks (and Hangul vowel / final jamo) that follow it: the unit canonical composition works on */
const CLUSTER = /[^\p{M}\u1160-\u11ff\ud7b0-\ud7ff][\p{M}\u1160-\u11ff\ud7b0-\ud7ff]*|[\p{M}\u1160-\u11ff\ud7b0-\ud7ff]+/gu

/** a cluster longer than this is not cut: no writing stacks so many marks (Unicode's Stream-Safe Text stops at 30), and each cut normalizes the rest */
const MAX_CUT = 32

/** a cluster cut wherever composing does not reach across: "e" + U+0301 stays whole, a vowel sign that never composes is a piece of its own */
function pieces(cluster: string): string[] {
  const chars = [...cluster]
  if (chars.length === 1 || cluster.normalize('NFC') === cluster) return chars
  if (chars.length > MAX_CUT) return [cluster]
  const out: string[] = []
  let piece = ''
  let rest = cluster
  for (const c of chars) {
    piece += c
    const after = rest.slice(piece.length)
    if (piece.normalize('NFC') + after.normalize('NFC') !== rest.normalize('NFC')) continue
    out.push(piece)
    piece = ''
    rest = after
  }
  return out
}

/** `text` in NFC, lower case unless `matchCase`; `at[i]`, `end[i]`: where the original text of character i starts / ends */
function fold(text: string, matchCase: boolean): { s: string; at: number[]; end: number[] } {
  let s = ''
  const at: number[] = []
  const end: number[] = []
  for (const m of text.matchAll(CLUSTER)) {
    let from = m.index
    for (const piece of pieces(m[0])) {
      const f = comparable(piece, matchCase)
      for (let i = 0; i < f.length; i++) {
        at.push(from)
        end.push(from + piece.length)
      }
      from += piece.length
      s += f
    }
  }
  return { s, at, end }
}

/** [start, end) of each non-overlapping match of `query` in `text`, at most `max` */
export function findAll(text: string, query: string, max = 5000, matchCase = false): [number, number][] {
  const q = fold(query, matchCase).s
  if (!q) return []
  const t = fold(text, matchCase)
  const out: [number, number][] = []
  for (let i = t.s.indexOf(q); i >= 0 && out.length < max; i = t.s.indexOf(q, i + q.length)) out.push([t.at[i], t.end[i + q.length - 1]])
  return out
}

/** a stretch of a pattern without `*`: its characters, `null` for any one */
type Piece = { chars: (string | null)[]; text?: string }

/** the end of `p` in `s` when it stands at `i`, else -1 */
function endAt(s: string, p: Piece, i: number): number {
  if (p.text !== undefined) return s.startsWith(p.text, i) ? i + p.text.length : -1
  for (const c of p.chars) {
    if (i >= s.length) return -1
    if (c === null) i += s.codePointAt(i)! > 0xffff ? 2 : 1
    else if (s.startsWith(c, i)) i += c.length
    else return -1
  }
  return i
}

/** the first place from `from` on where `p` stands in `s` */
function firstOf(s: string, p: Piece, from: number): number {
  if (p.text !== undefined) return s.indexOf(p.text, from)
  for (let i = from; i < s.length; i++) if (endAt(s, p, i) >= 0) return i
  return -1
}

/** the last place not before `from` where `p` stands in `s` */
function lastOf(s: string, p: Piece, from: number): number {
  if (p.text !== undefined) {
    const i = s.lastIndexOf(p.text)
    return i >= from ? i : -1
  }
  for (let i = s.length - 1; i >= from; i--) if (endAt(s, p, i) >= 0) return i
  return -1
}

/** what is looked for in cells: see `searcher` */
export interface Searcher {
  /** whether it is in `text`; `whole`: whether it is all of it. (`text` as `comparable` gives it) */
  has(text: string, whole?: boolean): boolean
  /** [start, end) of each non-overlapping place of the original `text` */
  all(text: string): [number, number][]
  /** the characters looked for, without those that stand for others */
  literal: string
}

/**
 * A query with the wildcards of Excel: `*` stands for any characters, also none, `?` for one, and `~*`, `~?`, `~~`
 * for the character after the tilde. `*` takes as much as there is ("(*)" is from the first bracket to the last). The
 * pieces between the `*` are looked for one after the other, never again from the start: no pattern is slow on a long text.
 */
export function searcher(query: string, matchCase = false): Searcher {
  const pieces: Piece[] = [{ chars: [] }]
  const chars = [...comparable(query, matchCase)]
  for (let i = 0; i < chars.length; i++) {
    const c = chars[i]
    const last = pieces[pieces.length - 1].chars
    if (c === '~' && /^[*?~]$/.test(chars[i + 1] ?? '')) last.push(chars[++i])
    else if (c === '*') pieces.push({ chars: [] })
    else last.push(c === '?' ? null : c)
  }
  for (const p of pieces) if (!p.chars.includes(null)) p.text = p.chars.join('')
  const literal = pieces.map((p) => p.chars.filter((c) => c !== null).join('')).join('')
  const plain = pieces.length === 1 ? pieces[0].text : undefined
  const [first, last] = [pieces[0], pieces[pieces.length - 1]]
  const middle = pieces.slice(1, -1).filter((p) => p.chars.length)
  /** where the first match from `from` on is */
  const next = (s: string, from: number): [number, number] | undefined => {
    const start = firstOf(s, first, from)
    if (start < 0) return undefined
    let end = endAt(s, first, start)
    if (pieces.length === 1) return [start, end]
    for (const p of middle) {
      const i = firstOf(s, p, end)
      if (i < 0) return undefined
      end = endAt(s, p, i)
    }
    if (!last.chars.length) return [start, s.length]
    const i = lastOf(s, last, end)
    return i < 0 ? undefined : [start, endAt(s, last, i)]
  }
  const has = (s: string, whole = false) => {
    if (plain !== undefined) return whole ? s === plain : s.includes(plain)
    if (!s) return false
    if (!whole) return !!next(s, 0)
    const end = endAt(s, first, 0)
    if (end < 0) return false
    if (pieces.length === 1) return end === s.length
    const m = next(s, 0)
    // (what stands last may also stand over the end, as "??" does: the place that ends the text)
    if (!m || !last.chars.length) return !!m
    for (let i = Math.max(m[1] - last.chars.length * 2, 0); i < s.length; i++) if (endAt(s, last, i) === s.length && fits(s, end, i)) return true
    return false
  }
  /** whether the pieces between the first and the last stand between `from` and `to` */
  const fits = (s: string, from: number, to: number) => {
    for (const p of middle) {
      const i = firstOf(s, p, from)
      if (i < 0) return false
      from = endAt(s, p, i)
    }
    return from <= to
  }
  const all = (text: string): [number, number][] => {
    if (plain !== undefined) return findAll(text, plain, Infinity, matchCase)
    const t = fold(text, matchCase)
    const out: [number, number][] = []
    for (let m = next(t.s, 0); m && m[1] > m[0]; m = m[1] < t.s.length ? next(t.s, m[1]) : undefined) out.push([t.at[m[0]], t.end[m[1] - 1]])
    return out
  }
  return { has, all, literal }
}
