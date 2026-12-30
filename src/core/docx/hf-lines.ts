/**
 * What the header / footer dialog changed, by its text before and after: which line is which, and what of a line is
 * another. Text only: `writer.ts` does to the part what these say.
 */

/** a field in the text of the dialog: `{PAGE}`, `{DATE \@ "d MMM"}`, `{DATE #2}`, `{= 2 + 3}` */
export const FIELD_TOKEN = '\\{(?:[A-Z]{1,20}|=)(?:[ #][^{}]*)?\\}'

const ATOM = new RegExp(`${FIELD_TOKEN}|[\\p{L}\\p{M}\\p{N}]+|[^]`, 'gu')
const atomsOf = (text: string): string[] => text.match(ATOM) ?? []

/** how much of two lines is the same: 0 (nothing) to 1; words and signs, in any order */
export function likeness(a: string, b: string): number {
  if (a === b) return 1
  const words = (s: string) => atomsOf(s).filter((x) => x.trim())
  const [x, y] = [words(a), words(b)]
  const left = new Map<string, number>()
  for (const w of x) left.set(w, (left.get(w) ?? 0) + 1)
  let same = 0
  for (const w of y) {
    const n = left.get(w) ?? 0
    if (n) same++, left.set(w, n - 1)
  }
  return x.length + y.length ? (2 * same) / (x.length + y.length) : 0
}

/**
 * For each line of `now` the line of `was` it is, in their order; -1: a new one. The most text stays where it was; a line
 * that has nothing of the old one at its place is still that line, typed over.
 */
export function pairLines(was: string[], now: string[]): number[] {
  const [n, m] = [was.length, now.length]
  const out: number[] = now.map(() => -1)
  const score = (i: number, j: number) => (was[i] === now[j] ? (now[j].trim() ? 3 : 1) : 0.01 + likeness(was[i], now[j]))
  const own = was.map((_, i) => now.map((_, j) => score(i, j)))
  const best = Array.from({ length: n + 1 }, () => new Float64Array(m + 1))
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) best[i][j] = Math.max(own[i][j] + best[i + 1][j + 1], best[i + 1][j], best[i][j + 1])
  for (let i = 0, j = 0; i < n && j < m; ) {
    if (best[i][j] === own[i][j] + best[i + 1][j + 1]) out[j++] = i++
    else if (best[i][j] === best[i + 1][j]) i++
    else j++
  }
  return out
}

/** `del` characters from `at` on give way to `ins` */
export interface LineEdit {
  at: number
  del: number
  ins: string
}

/** the most cells of the table that compares two lines word by word: past it, all between what they begin and end with is another */
const MAX_CELLS = 4_000_000

/**
 * What makes `was` into `now`, in order, with a kept character between each two. `whole`: the places of `was` that stay or
 * go as one (its fields). A token of `now` that `isField` takes, and that is not all there already, is typed: it is in one
 * `ins`.
 */
export function lineEdits(was: string, now: string, whole: readonly { at: number; len: number }[], isField: (token: string) => boolean): LineEdit[] {
  if (was === now) return []
  /** for each character of `was`, the one of `now` it is (-1: gone) */
  const to = new Int32Array(was.length).fill(-1)
  const keep = (i: number, j: number, len: number) => {
    for (let k = 0; k < len; k++) to[i + k] = j + k
  }
  const x = atomsOf(was)
  const y = atomsOf(now)
  let head = 0
  let [i0, j0] = [0, 0]
  while (head < x.length && head < y.length && x[head] === y[head]) keep(i0, j0, x[head].length), (i0 += x[head].length), (j0 += x[head++].length)
  let tail = 0
  let [i1, j1] = [was.length, now.length]
  while (tail < x.length - head && tail < y.length - head && x[x.length - 1 - tail] === y[y.length - 1 - tail]) {
    const len = x[x.length - 1 - tail++].length
    keep((i1 -= len), (j1 -= len), len)
  }
  const a = x.slice(head, x.length - tail)
  const b = y.slice(head, y.length - tail)
  if (a.length && b.length && a.length * b.length <= MAX_CELLS) {
    const w = b.length + 1
    const len = new Uint16Array((a.length + 1) * w)
    for (let i = a.length - 1; i >= 0; i--) for (let j = b.length - 1; j >= 0; j--) len[i * w + j] = a[i] === b[j] ? len[(i + 1) * w + j + 1] + 1 : Math.max(len[(i + 1) * w + j], len[i * w + j + 1])
    let [p, q] = [i0, j0]
    for (let i = 0, j = 0; i < a.length && j < b.length; ) {
      if (a[i] === b[j]) keep(p, q, a[i].length), (p += a[i++].length), (q += b[j++].length)
      else if (len[(i + 1) * w + j] >= len[i * w + j + 1]) p += a[i++].length
      else q += b[j++].length
    }
  }
  // inside a word that is another, the letters it begins and ends with stay
  const gaps = (fn: (i: number, iEnd: number, j: number, jEnd: number) => void) => {
    for (let i = 0, j = 0; i <= was.length; i++) {
      const next = i < was.length ? to[i] : now.length
      if (next < 0) continue
      let from = i
      while (from && to[from - 1] < 0) from--
      if (from < i || j < next) fn(from, i, j, next)
      j = next + 1
    }
  }
  gaps((i, iEnd, j, jEnd) => {
    while (i < iEnd && j < jEnd && was[i] === now[j]) to[i++] = j++
    while (i < iEnd && j < jEnd && was[iEnd - 1] === now[jEnd - 1]) to[--iEnd] = --jEnd
  })
  // a field, and a character of two units, whole or not at all
  const apart = ({ at, len }: { at: number; len: number }) => {
    let all = to[at] >= 0
    for (let k = 1; k < len; k++) all &&= to[at + k] === to[at] + k
    if (!all) to.fill(-1, at, at + len)
  }
  whole.forEach(apart)
  for (let i = 0; i + 1 < was.length; i++) if (/[\uD800-\uDBFF]/.test(was[i]) && /[\uDC00-\uDFFF]/.test(was[i + 1])) apart({ at: i, len: 2 })
  // of a line typed over whole the spaces are not what is left of the old one (tabs are: they part its places)
  if (!to.some((j) => j >= 0 && /[^ \u00A0]/.test(now[j]))) to.fill(-1)
  // braces that become a token by what is typed in them
  const typed = new Uint8Array(now.length).fill(1)
  for (const j of to) if (j >= 0) typed[j] = 0
  const drop = new Set<number>()
  for (const m of now.matchAll(new RegExp(FIELD_TOKEN, 'g'))) {
    const at = [...m[0]].map((_, k) => m.index + k)
    if (isField(m[0]) && at.some((j) => typed[j])) for (const j of at) drop.add(j)
  }
  if (drop.size) for (let i = 0; i < to.length; i++) if (drop.has(to[i])) to[i] = -1
  const out: LineEdit[] = []
  gaps((i, iEnd, j, jEnd) => out.push({ at: i, del: iEnd - i, ins: now.slice(j, jEnd) }))
  return out
}
