/**
 * Two changes of the same paragraphs, both made of them as they were, put together: two people join or split them at the
 * same moment, or one's edit is undone after another's. What neither took out stays, what one took out goes, and what
 * each put in stands at its place, whoever comes first.
 *
 * The paragraphs are seen as one text, with a character between two of them that stands for the start of the second: a
 * place in it is a paragraph and an offset. A join takes out the start of a paragraph, an Enter puts one in: a paragraph
 * is there (with its id, its style) as long as its start is, and holds the text from there to the next start.
 */
import type { Inline, Paragraph } from '../../core/docx/types'
import { normalize, plen, runsText, sliceRuns, textDiff, type RRun } from '../edit/rich'

/** what a change replaced: `del` characters at `at` of the paragraphs as one text, by `ins` others */
export type Cut = [at: number, del: number, ins: number]

/** a change of paragraphs, and all of what it replaced: the rest is as it was */
export interface ParaEdit {
  before: number[]
  /** the text of each of `before` */
  base: string[]
  next: Paragraph[]
  /** in order, apart from each other */
  cuts: Cut[]
  /** it gave text or paragraphs it kept another look: any of them, or the text of a range */
  look?: true | [from: number, to: number]
  /** a change of the text of one paragraph: `next` is that paragraph only where the change put something */
  text?: true
}

/** stands between two paragraphs; not a character XML can hold */
const SEP = '\uFFFF'

const textOf = (p: Paragraph) => runsText(p.runs as RRun[])
/** where each paragraph starts */
function startsOf(texts: string[]): number[] {
  let at = 0
  return texts.map((t) => (at += t.length + 1) - t.length - 1)
}
const lengthOf = (texts: string[]) => texts.reduce((n, t) => n + t.length + 1, -1)
/** the paragraph that holds place `g` (one between two: the first of them) */
function rowAt(starts: number[], g: number): number {
  let lo = 0
  let hi = starts.length - 1
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1
    if (starts[mid] <= g) lo = mid
    else hi = mid - 1
  }
  return lo
}
/** whether entry `i` is another part of the paragraph before it, which a page break cuts */
const isPart = (pids: (number | undefined)[], i: number) => i > 0 && pids[i] === pids[i - 1]
/** whether entry `i` of the one starts the same paragraph as entry `j` of the other (a part goes with the paragraph it follows) */
const sameStart = (a: number[], i: number, b: number[], j: number) => (isPart(a, i) ? isPart(b, j) : !isPart(b, j) && a[i] === b[j])

/** what a change of paragraphs replaced, as the paragraphs and their texts tell it (of equal characters, the last ones) */
function told(before: number[], base: string[], pids: number[], texts: string[]): Cut[] {
  if (before.length === pids.length && before.every((p, i) => p === pids[i])) {
    // the same paragraphs: each has its own change (changes accepted in several of them)
    const starts = startsOf(base)
    return base.flatMap((t, i): Cut[] => {
      const d = textDiff(t, texts[i])
      return d ? [[starts[i] + d.at, d.del, d.ins]] : []
    })
  }
  let head = 0
  for (let i = 0; ; i++) {
    const d = textDiff(base[i], texts[i])
    head += d ? d.at : base[i].length
    if (d || i + 1 >= base.length || i + 1 >= texts.length || !sameStart(before, i + 1, pids, i + 1)) break
    head++
  }
  const total = lengthOf(base)
  const made = lengthOf(texts)
  let tail = 0
  for (let i = base.length - 1, j = texts.length - 1; ; i--, j--) {
    const a = base[i]
    const b = texts[j]
    let n = 0
    while (n < a.length && n < b.length && a[a.length - 1 - n] === b[b.length - 1 - n]) n++
    tail += n
    if (n < a.length || n < b.length || !i || !j || !sameStart(before, i, pids, j)) break
    tail++
  }
  tail = Math.min(tail, total - head, made - head)
  return [[head, total - head - tail, made - head - tail]]
}

/** whether `cuts` can be what a change replaced: the rest is the same text and the same paragraphs */
function holds(cuts: unknown, before: number[], base: string[], pids: number[], texts: string[]): cuts is Cut[] {
  if (!Array.isArray(cuts)) return false
  const a = base.join(SEP)
  const b = texts.join(SEP)
  const as = startsOf(base)
  const bs = startsOf(texts)
  let i = 0
  let j = 0
  let row = 1
  let made = 1
  const kept = (n: number) => {
    if (a.slice(i, i + n) !== b.slice(j, j + n)) return false
    while (made < bs.length && bs[made] <= j) made++
    for (; row < as.length && as[row] <= i + n; row++, made++) if (as[row] > i && !(bs[made] - j === as[row] - i && sameStart(before, row, pids, made))) return false
    return !(made < bs.length && bs[made] > j && bs[made] <= j + n)
  }
  for (const c of cuts as unknown[]) {
    if (!Array.isArray(c) || c.length !== 3 || !c.every((n) => Number.isSafeInteger(n) && n >= 0)) return false
    const [at, del, ins] = c as Cut
    if (at < i || at + del > a.length || !kept(at - i)) return false
    j += at - i + ins
    i = at + del
    while (row < as.length && as[row] <= i) row++
    if (j > b.length) return false
  }
  return a.length - i === b.length - j && kept(a.length - i)
}

/** cuts that touch made one, those that replace nothing left out */
function tidy(cuts: Cut[]): Cut[] {
  const out: Cut[] = []
  for (const [at, del, ins] of cuts) {
    if (!del && !ins) continue
    const last = out[out.length - 1]
    if (last && last[0] + last[1] === at) out[out.length - 1] = [last[0], last[1] + del, last[2] + ins]
    else out.push([at, del, ins])
  }
  return out
}

/**
 * A change of paragraphs as `mergeParas` takes it; `cuts`: what it replaced, where that is known (it is checked).
 * Undefined: it cannot be told (the texts are not known).
 */
export function paraEdit(before: unknown, base: unknown, next: unknown, cuts?: unknown, look?: unknown): ParaEdit | undefined {
  if (!Array.isArray(before) || !Array.isArray(base) || !Array.isArray(next) || !before.length || !next.length || base.length !== before.length) return undefined
  if (!base.every((t) => typeof t === 'string') || !next.every((p) => Array.isArray(p?.runs) && typeof p.pid === 'number')) return undefined
  const pids = next.map((p) => p.pid as number)
  const texts = next.map(textOf)
  const known = holds(cuts, before, base, pids, texts)
  const all = tidy(known ? (cuts as Cut[]) : told(before, base, pids, texts))
  return { before, base, next, cuts: all, ...(look || !all.length ? { look: true } : {}) }
}

/** whether what a change replaced has to be said: the paragraphs and their texts tell another thing */
export function untold(e: ParaEdit): boolean {
  return JSON.stringify(tidy(told(e.before, e.base, e.next.map((p) => p.pid!), e.next.map(textOf)))) !== JSON.stringify(e.cuts)
}

/** the change of `before` to `next` that left only `head` characters at the start and `tail` at the end in place */
export function cutOf(before: Paragraph[], next: Paragraph[], [head, tail]: [number, number]): Cut[] | undefined {
  const del = lengthOf(before.map(textOf)) - head - tail
  const ins = lengthOf(next.map(textOf)) - head - tail
  return del >= 0 && ins >= 0 ? [[head, del, ins]] : undefined
}

const lookOf = (p: Paragraph) => JSON.stringify([p.sid, p.pd, p.ps])
/** `p` with the style, list and spacing of `like` */
const withLook = (p: Paragraph, { sid, pd, ps, lst, ilvl, marker, markSz, markFont, code }: Paragraph): Paragraph => ({ ...p, sid, pd, ps, lst, ilvl, marker, markSz, markFont, code })

/** whether the change of `before` to `next`, besides replacing `cuts`, gave what it kept another look */
export function relooked(before: Paragraph[], next: Paragraph[], cuts: Cut[]): boolean {
  /** [x, y) of the paragraphs: the look of its text, and of the paragraphs that start in it */
  const looks = (ps: Paragraph[], starts: number[]) => (x: number, y: number) => {
    const out: unknown[] = []
    for (let j = rowAt(starts, x); j < ps.length && starts[j] <= y; j++) {
      if (starts[j] > x) out.push(lookOf(ps[j]))
      // (not the run of the file each comes from: runs alike become one, which has that of the first)
      out.push(normalize(sliceRuns(ps[j].runs as RRun[], Math.max(0, x - starts[j]), y - starts[j]).map((r) => (r.t === 'text' ? { ...r, src: undefined } : r))))
    }
    return JSON.stringify(out)
  }
  const a = looks(before, startsOf(before.map(textOf)))
  const b = looks(next, startsOf(next.map(textOf)))
  let i = 0
  let j = 0
  for (const [at, del, ins] of [...cuts, [lengthOf(before.map(textOf)), 0, 0] as Cut]) {
    if (a(i, at) !== b(j, j + at - i)) return true
    j += at - i + ins
    i = at + del
  }
  return lookOf(before[0]) !== lookOf(next[0])
}

/** a change of the text of one paragraph, `ins` in place of `del` characters at `at` (`typed`: be they the same), as `mergeParas` takes it */
export function textEdit(pid: number, text: string, at: number, del: number, ins: Inline[], typed = false): ParaEdit {
  const a = Math.max(0, Math.min(at, text.length))
  const d = Math.max(0, Math.min(del, text.length - a))
  const t = (s: string) => (s ? [{ t: 'text', text: s } as Inline] : [])
  const next = [{ t: 'p', pid, ps: {}, runs: [...t(text.slice(0, a)), ...ins, ...t(text.slice(a + d))] } as Paragraph]
  // (the same characters with another look: they are the ones that were there)
  if (d && !typed && runsText(ins as RRun[]) === text.slice(a, a + d)) return { before: [pid], base: [text], next, cuts: [], look: [a, a + d], text: true }
  const n = plen(ins as RRun[])
  return { before: [pid], base: [text], next, cuts: d || n ? [[a, d, n]] : [], text: true }
}

/**
 * The undo or redo of a step (`from` → `to`; `keep`: see `ReplaceOpts.keep`) whose paragraphs others changed since: they
 * are `now`. The change of `now` that does it and leaves theirs, and the paragraph and offset it ends at. Undefined: the
 * two are of the same text, or it changes a look only, and cannot be told from theirs.
 */
export function mergeStep(from: Paragraph[], to: Paragraph[], now: Paragraph[], keep?: [number, number]): { edit: ParaEdit; at: { j: number; o: number } } | undefined {
  const pids = from.map((p) => p.pid)
  const base = from.map(textOf)
  const mine = paraEdit(pids, base, to, keep && cutOf(from, to, keep))
  const theirs = paraEdit(pids, base, now)
  if (!mine?.cuts.length || !theirs) return undefined
  const total = lengthOf(base)
  for (const [x, del] of mine.cuts)
    for (const [y, gone, put] of theirs.cuts) {
      // (what is gone at the end may be in a paragraph of its own by now: an Enter of theirs)
      const after = gone && !put && y + gone === total ? y > x + del : y >= x + del
      if (!after && y + gone > x) return undefined
    }
  const edit = mergeParas(mine, theirs)
  if (!edit?.cuts.length) return undefined
  const end = edit.cuts.reduce((n, [, del, ins]) => n + ins - del, 0) + edit.cuts[edit.cuts.length - 1][0] + edit.cuts[edit.cuts.length - 1][1]
  const starts = startsOf(edit.next.map(textOf))
  const j = rowAt(starts, end)
  return { edit, at: { j, o: end - starts[j] } }
}

// ---------------------------------------------------------------- the two put together

/** one of the changes while the two are gone through; places in it are places in the paragraphs of both */
interface Side extends ParaEdit {
  /** its first paragraph, and where its text starts and ends */
  first: number
  from: number
  to: number
  pids: number[]
  starts: number[]
  /** the next of its cuts, where the last one ends, and how much longer the text is by then */
  k: number
  until: number
  shift: number
  lookFrom: number
  lookTo: number
  /** its first paragraph comes back under another id */
  renamed: boolean
}

function sideOf(e: ParaEdit, first: number, starts: number[]): Side {
  const from = starts[first]
  const to = from + lengthOf(e.base)
  const look = e.look === true ? [from, to] : e.look ? [from + e.look[0], from + e.look[1]] : [0, -1]
  return { ...e, first, from, to, pids: e.next.map((p) => p.pid!), starts: startsOf(e.next.map(textOf)), k: 0, until: -1, shift: 0, lookFrom: look[0], lookTo: look[1], renamed: e.next[0].pid !== e.before[0] }
}

/** what a cut put in: the paragraphs it starts, and its text */
function putIn(s: Side, at: number, ins: number): { pids: number[]; text: string; runs: () => string } {
  const rows: [number, number, number][] = []
  for (let j = rowAt(s.starts, at); j < s.starts.length && s.starts[j] <= at + ins; j++) rows.push([j, Math.max(0, at - s.starts[j]), at + ins - s.starts[j]])
  return {
    pids: rows.slice(1).map(([j]) => s.pids[j]),
    text: rows.map(([j, a, b]) => textOf(s.next[j]).slice(a, b)).join(SEP),
    runs: () => JSON.stringify(rows.map(([j, a, b]) => sliceRuns(s.next[j].runs as RRun[], a, b))),
  }
}

type Put = ReturnType<typeof putIn>
/** whether what `a` put in comes before what `b` did, at the same place: asked the other way round, the same one is first */
function isFirst(a: Side, x: Put, xDel: number, b: Side, y: Put, yDel: number): boolean {
  // (what took the place of something goes with what comes after)
  if (!xDel !== !yDel) return !xDel
  // typing at the place of an Enter stays in the first half
  if (!a.text !== !b.text) return a.text ? !xDel : !!yDel
  const p = x.pids.length ? Math.min(...x.pids) : -1
  const q = y.pids.length ? Math.min(...y.pids) : -1
  if (p !== q) return p < q
  return x.text !== y.text ? x.text < y.text : x.runs() <= y.runs()
}

/** a paragraph of the result: the one its start comes from, and its text */
interface Row {
  p: Paragraph
  /** a part of the paragraph before it, after a page break */
  part: boolean
  /** one of the two put it in */
  made: boolean
  runs: Inline[]
}

/**
 * `a` moved past `b`: the change that makes of the paragraphs as `b` left them those with both changes in them (the same
 * as `b` moved past `a` makes). Of a look both gave the same text, that of `a` stays, or that of `b` with `earlier`.
 * Null: nothing of `a` is left to do; undefined: they are not of the same paragraphs, or what each is of the others is
 * not known.
 */
export function mergeParas(a: ParaEdit, b: ParaEdit, earlier = false): ParaEdit | null | undefined {
  // the paragraphs of both in a row
  const inB = b.before.indexOf(a.before[0])
  const inA = inB < 0 ? a.before.indexOf(b.before[0]) : 0
  if (inA < 0) return undefined
  const a0 = Math.max(inB, 0)
  const b0 = inA
  const count = Math.max(a0 + a.before.length, b0 + b.before.length)
  const ids: number[] = []
  const texts: string[] = []
  for (let i = 0; i < count; i++) {
    const p = a.before[i - a0]
    const q = b.before[i - b0]
    if (p !== undefined && q !== undefined && (p !== q || a.base[i - a0] !== b.base[i - b0])) return undefined
    ids.push(p ?? q)
    texts.push(p !== undefined ? a.base[i - a0] : b.base[i - b0])
  }
  const starts = startsOf(texts)
  const A = sideOf(a, a0, starts)
  const B = sideOf(b, b0, starts)

  const rows: Row[] = []
  /** the paragraph of the result each of `ids` is in, or that its text went to */
  const into: number[] = []
  /** adds [x, y) of what `s` made, a paragraph that starts in it by `start` */
  const put = (s: Side, x: number, y: number, start: (j: number) => void) => {
    for (let j = rowAt(s.starts, x); x < y; j++) {
      const end = j + 1 < s.starts.length ? s.starts[j + 1] - 1 : Infinity
      const to = Math.min(y, end)
      if (to > x) {
        const { runs } = s.next[j]
        const whole = x === s.starts[j] && to - x === plen(runs as RRun[])
        for (const r of whole ? runs : (sliceRuns(runs as RRun[], x - s.starts[j], to - s.starts[j]) as Inline[])) rows[rows.length - 1].runs.push(r)
      }
      if (y <= end) return
      start(j + 1)
      x = end + 1
    }
  }
  /** whose the look of what both kept is, there being one of the two (the last one's, when both or neither gave it one) */
  const pick = (inALook: boolean, inBLook: boolean) => (inALook !== inBLook ? (inALook ? A : B) : earlier ? B : A)
  const looks = (s: Side, g: number) => s.lookFrom <= g && g < s.lookTo
  /** how `s` left each of `ids` that it kept */
  const left = (s: Side, i: number): Paragraph | undefined => {
    const g = starts[i]
    if (s.text || i < s.first || g > s.to) return undefined
    return i === s.first ? s.next[0] : s.next[rowAt(s.starts, g - s.from + s.shift)]
  }
  /** the paragraph the last start gone past is of, as each of the two left it */
  let now: [Paragraph | undefined, Paragraph | undefined] = [undefined, undefined]
  /** the paragraph `ids[i]`, still there, starts in the result */
  const open = (i: number) => {
    const [p, q] = (now = [left(A, i), left(B, i)])
    const renamed = (s: Side) => s.renamed && i === s.first
    const mine = renamed(A) !== renamed(B) ? renamed(A) : pick(A.look === true, B.look === true) === A
    into[i] = rows.length
    rows.push({ p: (p && q ? (mine ? p : q) : (p ?? q))!, part: isPart(ids, i), made: false, runs: [] })
  }
  const insert = (s: Side, at: number, ins: number) =>
    put(s, at, at + ins, (j) => {
      const p = s.next[j]
      // (the second half of a paragraph that the other gave a style, or made a list item: that too)
      const [mine, theirs] = s === A ? now : [now[1], now[0]]
      const alike = (s === A ? B : A).look === true && !s.look && mine && theirs && p.from === (mine.from ?? mine.pid) && lookOf(p) === lookOf(mine)
      rows.push({ p: alike ? withLook(p, theirs) : p, part: isPart(s.pids, j), made: true, runs: [] })
    })

  const stops = new Set([0, lengthOf(texts), A.from, A.to, B.from, B.to])
  for (const s of [A, B]) {
    for (const [at, del] of s.cuts) stops.add(s.from + at).add(s.from + at + del)
    if (s.lookTo > s.lookFrom) stops.add(s.lookFrom).add(s.lookTo)
  }
  const at = [...stops].sort((x, y) => x - y)
  // `a` as a change of what `b` made: `q` is the place there
  const cuts: Cut[] = []
  const looked: [number, number][] = []
  const touched: [number, number][] = []
  let q = 0
  let lookAt = 0
  let i = 0
  open(i++)
  for (let n = 0; n < at.length; n++) {
    const g = at[n]
    if (g === A.from) {
      lookAt = q
      if (A.renamed) touched.push([q, q])
    }
    if (g === A.to && A.look === true) looked.push([lookAt, q])
    const cutAt = (s: Side) => (s.k < s.cuts.length && s.from + s.cuts[s.k][0] === g ? s.cuts[s.k] : undefined)
    const x = cutAt(A)
    const y = cutAt(B)
    const ax = x && A.shift + x[0]
    const by = y && B.shift + y[0]
    const mine = () => {
      if (!x?.[2]) return
      insert(A, ax!, x[2])
      cuts.push([q, 0, x[2]])
    }
    const theirs = () => {
      if (!y?.[2]) return
      insert(B, by!, y[2])
      q += y[2]
    }
    if (x?.[2] && y?.[2]) {
      const pa = putIn(A, ax!, x[2])
      const pb = putIn(B, by!, y[2])
      // the same paragraphs brought back by both (each undid the same join): once
      if (pa.pids.length && pa.text === pb.text && pa.pids.every((p, k) => p === pb.pids[k])) theirs()
      else if (isFirst(A, pa, x[1], B, pb, y[1])) mine(), theirs()
      else theirs(), mine()
    } else mine(), theirs()
    for (const [s, c] of [[A, x], [B, y]] as const) {
      if (!c) continue
      s.k++
      s.until = g + c[1]
      s.shift += c[2] - c[1]
    }
    const to = at[n + 1]
    if (to === undefined) break
    const outA = g < A.until
    const outB = g < B.until
    if (!outA && !outB) {
      const isIn = (s: Side) => g >= s.from && g < s.to && (!s.text || looks(s, g))
      const s = isIn(A) && isIn(B) ? pick(looks(A, g), looks(B, g)) : isIn(A) ? A : B
      put(s, g - s.from + s.shift, to - s.from + s.shift, () => open(i++))
      if (A.text && looks(A, g)) looked.push([q, q + to - g])
    } else {
      for (; i < starts.length && starts[i] <= to; i++) {
        into[i] = rows.length - 1
        now = [undefined, undefined]
      }
      if (!outB) cuts.push([q, to - g, 0])
    }
    if (!outB) q += to - g
  }

  const next = finish(rows, ids, into, A, B)
  if (!next) return undefined
  const were = [...ids.slice(0, b0), ...B.pids, ...ids.slice(b0 + b.before.length)]
  const had = [...texts.slice(0, b0), ...b.next.map(textOf), ...texts.slice(b0 + b.before.length)]
  return within(were, had, next, tidy(cuts), looked, touched, a.text)
}

/** the paragraphs of the result, each with its id and what of the file it carries; undefined: one of them would be there twice */
function finish(rows: Row[], ids: number[], into: number[], A: Side, B: Side): Paragraph[] | undefined {
  const out: Paragraph[] = []
  const seen = new Set<number>()
  // whose bookmarks, comments and section break of the file each paragraph has: they are where the text of theirs went
  const carried = (p: Paragraph) => p.orig ?? (p.pid === (p.from ?? p.pid) ? [p.pid!] : [])
  const home = new Map<number, number>()
  ids.forEach((pid, i) => !isPart(ids, i) && home.set(pid, into[i]))
  const has = rows.map((): number[] => [])
  const at = new Map(rows.map((r, k) => [r.p, k]))
  const placed = new Set<number>()
  // (one that came back has its own again)
  for (const p of [...rows.filter((r) => r.made), ...rows].map((r) => r.p).concat(A.text ? [] : A.next, B.text ? [] : B.next))
    for (const id of carried(p)) {
      const k = home.get(id) ?? at.get(p) ?? home.get(p.pid!)
      if (k === undefined || placed.has(id)) continue
      placed.add(id)
      has[k].push(id)
    }
  const last = lastOf(rows, A, B)
  // one that is as in the file is written as the file has it, all the parts a page break cuts it in: not when they are others
  const parts = new Map<Paragraph, number>()
  for (const s of [A, B]) for (let j = s.next.length - 1, n = 0; j >= 0; j--) isPart(s.pids, j) ? n++ : (parts.set(s.next[j], n), (n = 0))
  const cut = (k: number) => {
    let n = 0
    while (rows[k + n + 1]?.part) n++
    return n !== (parts.get(rows[k].p) ?? 0)
  }
  for (const [k, r] of rows.entries()) {
    const { p } = r
    const same = r.runs.length === p.runs.length && r.runs.every((x, i) => x === p.runs[i])
    const runs = same ? p.runs : (normalize(r.runs as RRun[]) as Inline[])
    if (r.part) {
      // a part after a page break goes with the paragraph before it
      const head = out[k - 1]
      out.push(same && head.pid === p.pid ? p : { ...p, ...(head.pid === p.pid ? {} : { pid: head.pid, from: head.from ?? head.pid }), runs, edited: true })
      continue
    }
    if (seen.has(p.pid!)) return undefined
    seen.add(p.pid!)
    const mine = new Set(carried(p))
    const extra: Partial<Paragraph> = {}
    if (has[k].length !== mine.size || has[k].some((id) => !mine.has(id))) extra.orig = has[k]
    if (!p.edited && cut(k)) extra.edited = true
    const sect = last(k)
    if (sect !== undefined) extra.keepSect = sect
    out.push(same && !Object.keys(extra).length ? p : { ...p, ...extra, runs, edited: true, ...(p.caret && r.runs.length ? { caret: undefined } : {}) })
  }
  return out
}

/** of the paragraphs made of one of the file, the last has its section break: what `keepSect` is to be, where that is another */
function lastOf(rows: Row[], A: Side, B: Side): (k: number) => boolean | undefined {
  const from = (p: Paragraph) => p.from ?? p.pid
  const keeps = (p: Paragraph) => p.keepSect ?? p.pid === from(p)
  const kept = new Set([...(A.text ? [] : A.next), ...(B.text ? [] : B.next)].filter(keeps).map(from))
  const last = new Map(rows.flatMap((r, k) => (r.part ? [] : [[from(r.p), k] as const])))
  return (k) => {
    const { p } = rows[k]
    if (!kept.has(from(p))) return undefined
    const want = last.get(from(p)) === k
    return want === keeps(p) ? undefined : want
  }
}

/** the change without the paragraphs around it that it leaves as they are; null: it changes nothing */
function within(before: number[], base: string[], next: Paragraph[], cuts: Cut[], looked: [number, number][], touched: [number, number][], text?: true): ParaEdit | null {
  const ends = [...cuts.map(([at, del]): [number, number] => [at, at + del]), ...looked, ...touched]
  if (!ends.length) return null
  const starts = startsOf(base)
  let lo = rowAt(starts, ends.reduce((n, [x]) => Math.min(n, x), Infinity))
  let hi = rowAt(starts, ends.reduce((n, [, y]) => Math.max(n, y), 0))
  while (isPart(before, lo)) lo--
  while (isPart(before, hi + 1)) hi++
  const s = starts[lo]
  const look = !looked.length ? undefined : text && looked.length === 1 ? ([looked[0][0] - s, looked[0][1] - s] as [number, number]) : (true as const)
  return {
    before: before.slice(lo, hi + 1),
    base: base.slice(lo, hi + 1),
    next: next.slice(lo, next.length - (before.length - 1 - hi)),
    cuts: cuts.map(([at, del, ins]) => [at - s, del, ins]),
    ...(look ? { look } : {}),
  }
}
