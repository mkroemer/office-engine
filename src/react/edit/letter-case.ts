/**
 * Change case (Shift+F3 of Word and PowerPoint): the letters themselves, of the runs of a paragraph, each run keeping
 * its look, links, comments and marks. By the language of each run (the dotted and dotless i of Turkish), and a text may
 * get longer (`ß` in capitals is `SS`).
 */
import { normalize, quiet, rlen, splitRuns, type RRun } from './rich'

export type LetterCase = 'lower' | 'title' | 'upper'

/** text that can be changed: not struck out as deleted, and not computed (a field, a note's number, an equation) */
const typed = (r: RRun): r is RRun & { t: 'text'; text: string } => r.t === 'text' && (r as { tc?: { k: string } }).tc?.k !== 'del'

/**
 * The paragraph's text as its words are read: without what is not seen (marks, what was deleted), which would cut a word
 * in two, and with anything else that is no text as one sign. `at`: an offset in the runs, as one in that text.
 */
function reading(runs: RRun[]) {
  let text = ''
  const spans: [from: number, to: number, at: number, seen: boolean][] = []
  let o = 0
  for (const r of runs) {
    const n = rlen(r)
    const unseen = quiet(r) || (r as { tc?: { k: string } }).tc?.k === 'del'
    spans.push([o, o + n, text.length, !unseen])
    if (!unseen) text += typed(r) ? r.text : '\uFFFC'.repeat(n)
    o += n
  }
  const at = (p: number) => {
    const s = spans.find(([from, to]) => p >= from && p < to)
    return !s ? text.length : s[3] ? s[2] + p - s[0] : s[2]
  }
  /** and back: where the character `i` of the text is in the runs (`end`: the place behind the one before it) */
  const back = (i: number, end: boolean) => {
    const s = spans.find(([from, to, t, seen]) => seen && (end ? i > t && i <= t + to - from : i >= t && i < t + to - from))
    return s ? s[0] + i - s[2] : o
  }
  return { text, at, back }
}

type Segments = { index: number; segment: string; isWordLike?: boolean }
const segments = (text: string): Segments[] => {
  const Segmenter = (Intl as unknown as { Segmenter: new (l?: string, o?: object) => { segment(s: string): Iterable<Segments> } }).Segmenter
  return [...new Segmenter(undefined, { granularity: 'word' }).segment(text)]
}

/** the word the caret at `o` is in or beside, as offsets in the runs */
export function wordAt(runs: RRun[], o: number): [number, number] | undefined {
  const r = reading(runs)
  const i = r.at(o)
  const words = segments(r.text).filter((s) => s.isWordLike)
  // (between two words that touch, the one that begins there)
  const w = words.find((s) => i >= s.index && i < s.index + s.segment.length) ?? words.find((s) => i === s.index + s.segment.length)
  return w && [r.back(w.index, false), r.back(w.index + w.segment.length, true)]
}

/** the text of [a, b) that a change of case would change */
export const caseText = (runs: RRun[], a: number, b: number): string =>
  splitRuns(splitRuns(runs, b)[0], a)[1].map((r) => (typed(r) ? r.text : ' ')).join('')

/**
 * The case the key goes to from what `text` is, as Word goes round: lower, Each Word, UPPER. Mixed text (a sentence, or
 * words that begin with capitals) goes to capitals. Undefined: no letter that has a case.
 */
export function nextCase(text: string): LetterCase | undefined {
  const [lower, upper] = [text.toLowerCase(), text.toUpperCase()]
  if (lower === upper) return undefined
  return text === lower ? 'title' : text === upper ? 'lower' : 'upper'
}

/** (a language tag the file says may be none the browser knows) */
function cased(text: string, how: 'toLocaleLowerCase' | 'toLocaleUpperCase', lang: string | undefined): string {
  try {
    return text[how](lang || 'und')
  } catch {
    return text[how]('und')
  }
}

/** the letters that have a title case of their own, between their two other forms */
const TITLE = new Map(['Ǆǅǆ', 'Ǉǈǉ', 'Ǌǋǌ', 'Ǳǲǳ'].flatMap(([u, t, l]) => [[u, t], [t, t], [l, t]]))

/** the first character of a word as a title has it */
function titled(ch: string, lang: string | undefined): string {
  const own = TITLE.get(ch)
  // (Georgian has capitals for a whole word only)
  if (own || /\p{sc=Georgian}/u.test(ch)) return own ?? ch
  const [first, ...rest] = cased(ch, 'toLocaleUpperCase', lang)
  return first + cased(rest.join(''), 'toLocaleLowerCase', lang)
}

/** [from, to) of `word` in small letters, by what stands around it there (a Greek sigma at the end of a word is `ς`) */
function lowerIn(word: string, from: number, to: number, lang: string | undefined): string {
  const low = (s: string) => cased(s, 'toLocaleLowerCase', lang)
  const all = low(word)
  return all.slice(low(word.slice(0, from)).length, all.length - low(word.slice(to)).length)
}

/** [a, b) of the runs, all of one run, which `text` takes the place of */
export interface CaseEdit {
  a: number
  b: number
  text: string
}

/**
 * `runs` with the text of [a, b) in case `to`, and by how much longer that is; `langOf`: the language of a run.
 * `edits`: what of it changed, a word (or what a run has of it) at a time, in order: a tracked change marks no more.
 */
export function recase<R extends RRun>(runs: R[], a: number, b: number, to: LetterCase, langOf: (r: R) => string | undefined): { runs: R[]; grown: number; changed: boolean; edits: CaseEdit[] } {
  const edits: CaseEdit[] = []
  const read = reading(runs)
  const words = segments(read.text)
  const [left, rest] = splitRuns(runs, a)
  const [mid, right] = splitRuns(rest, b - a)
  let o = a
  let grown = 0
  let changed = false
  // (the first word that ends after the run looked at: runs and words both go forward)
  let w = 0
  const next = mid.map((r) => {
    const start = o
    o += rlen(r)
    if (!typed(r)) return r
    const lang = langOf(r)
    const from = read.at(start)
    const end = from + r.text.length
    let text = ''
    while (w < words.length && words[w].index + words[w].segment.length <= from) w++
    for (let k = w; k < words.length && words[k].index < end; k++) {
      const s = words[k]
      const [i, j] = [Math.max(from, s.index), Math.min(end, s.index + s.segment.length)]
      if (i >= j) continue
      const [x, y] = [i - s.index, j - s.index]
      const before = text.length
      if (to === 'upper') text += cased(s.segment.slice(x, y), 'toLocaleUpperCase', lang)
      else if (to === 'lower' || x || !s.isWordLike) text += lowerIn(s.segment, x, y, lang)
      else {
        // (Dutch writes `IJ` as one letter)
        const first = /^nl\b/i.test(lang ?? '') && /^ij/i.test(s.segment) ? s.segment.slice(0, Math.min(2, y)) : String.fromCodePoint(s.segment.codePointAt(0)!)
        text += (first.length === 2 && /^ij$/i.test(first) ? 'IJ' : titled(first, lang)) + lowerIn(s.segment, first.length, y, lang)
      }
      const chunk = text.slice(before)
      if (chunk !== s.segment.slice(x, y)) edits.push({ a: start + i - from, b: start + j - from, text: chunk })
    }
    if (text === r.text) return r
    changed = true
    grown += text.length - r.text.length
    return { ...r, text }
  })
  return { runs: changed ? normalize([...left, ...next, ...right]) : runs, grown, changed, edits }
}
