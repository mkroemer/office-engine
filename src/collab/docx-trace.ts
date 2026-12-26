/**
 * What the changes of a document's text took out and put in, told so that undo and redo can go through them again (#477).
 *
 * The paragraphs a change is of are seen as one row of elements: the start of a paragraph, its characters, a table. What
 * an op takes out has numbers, in order, as the op was made. An op moved past another one that took out some of the same
 * says so (`also`), and one that typed inside such text says where that was (`in`): the op alone, as it is by then, no
 * longer tells.
 */
import type { Block } from '../core/docx/types'
import { paraEdit, type Cut } from '../react/docx/merge'
import { plen, runsText, type RRun } from '../react/edit/rich'
import { toldBy } from './docx-blocks'
import { parts, type Splice } from './docx-text'
import type { DocxOp } from './docx'

/** what every op that changes text carries for this */
export interface Traced {
  /** the op's name: `site:…` */
  id?: string
  /** `n` of what it took out, from its `own`th on, are what op `id`, sequenced first, took out from its `k`th on */
  also?: [id: string, k: number, own: number, n: number][]
  /** it put something right after what was the `k`th that op `id` took out */
  in?: [id: string, k: number]
}

export type Edit = Extract<DocxOp, { t: 'text' | 'paras' | 'blocks' }>
export const isEdit = (op: DocxOp): op is Edit => op.t === 'text' || op.t === 'paras' || op.t === 'blocks'

const isCount = (n: unknown): n is number => Number.isSafeInteger(n) && (n as number) >= 0
const read = new WeakMap<DocxOp, Traced>()
/** what an op says of the above, as far as it can be: it comes from anyone */
export function tracedBy(op: DocxOp): Traced {
  if (typeof op !== 'object' || !op) return {}
  let told = read.get(op)
  if (told) return told
  const { id, also, in: at } = op as Traced
  const ok = (x: unknown): boolean => Array.isArray(x) && typeof x[0] === 'string' && x.slice(1).every(isCount)
  told = {
    ...(typeof id === 'string' ? { id } : {}),
    ...(Array.isArray(also) && also.every((x) => ok(x) && x.length === 4) ? { also } : {}),
    ...(ok(at) && at!.length === 2 ? { in: at } : {}),
  }
  read.set(op, told)
  return told
}

const tableName = (t: { tid?: number; item?: number }) => `T${t.item ?? 'n' + t.tid}`
/** the name of a paragraph's start; of a further part of it, after a page break */
const PART = '¶+'
const isStart = (u: string) => u.length > 1

/** blocks as names of elements; undefined: one of them has none (a section break) */
function unitsOf(blocks: Block[]): string[] | undefined {
  const out: string[] = []
  for (const [i, b] of blocks.entries()) {
    const prev = blocks[i - 1]
    if (b.t === 'tbl') out.push(tableName(b))
    else if (b.t !== 'p' || b.pid === undefined) return undefined
    else {
      out.push(prev?.t === 'p' && prev.pid === b.pid ? PART : `¶${b.pid}`)
      for (const c of runsText(b.runs as RRun[]).split('')) out.push(c)
    }
  }
  return out
}

/** what was replaced, as the elements before and after tell it: of the same paragraphs, each its own */
function diff(a: string[], b: string[]): Cut[] {
  const [sa, sb] = [a, b].map((x) => x.flatMap((u, i) => (isStart(u) ? [i] : [])))
  if (sa.length > 1 && sa.length === sb.length && sa.every((x, i) => a[x] === b[sb[i]])) return sa.flatMap((x, i) => diff(a.slice(x, sa[i + 1]), b.slice(sb[i], sb[i + 1])).map(([at, d, n]): Cut => [at + x, d, n]))
  let pre = 0
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++
  if (pre === a.length && pre === b.length) return []
  if (/^[\uD800-\uDBFF]$/.test(a[pre - 1] ?? '')) pre--
  let suf = 0
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++
  if (/^[\uDC00-\uDFFF]$/.test(a[a.length - suf] ?? '')) suf--
  return [[pre, a.length - pre - suf, b.length - pre - suf]]
}

/** what a change of the text of one paragraph replaced */
function textCuts(op: Splice): Cut[] {
  if (op.look) return []
  let grown = 0
  return parts(op).map((p): Cut => {
    const cut: Cut = [p.at - grown, p.del, plen(p.ins as RRun[])]
    grown += cut[2] - cut[1]
    return cut
  })
}

/**
 * What a change of blocks replaced, `a` being its paragraphs and tables as it found them. Where it moved text between
 * paragraphs it says which characters it kept (`moved`): the texts do not tell that of equal ones.
 */
function blockCuts(op: Extract<Edit, { t: 'blocks' }>, a: string[]): Cut[] {
  const b = unitsOf(op.next)
  if (!b) return []
  const spans = toldBy(op).moved
  /** paragraph or table → where it starts, and its text */
  const rowsOf = (x: string[]) => {
    const starts = x.flatMap((u, i) => (isStart(u) && u !== PART ? [i] : []))
    return new Map(starts.map((s, k) => [x[s], { at: s, text: x.slice(s + 1, starts[k + 1]) }]))
  }
  const [was, now] = [rowsOf(a), rowsOf(b)]
  const kept: Cut[] = []
  for (const [u, { at, text }] of was) {
    const same = now.get(u)
    if (same) kept.push([at, same.at, 1])
    const its = spans.filter(([from]) => u === `¶${from}`)
    for (const [, x, y, to, o] of its) if (y > x) kept.push([at + 1 + x, (now.get(`¶${to}`)?.at ?? -1) + 1 + o, y - x])
    if (its.length || !same) continue
    if (text.join('') !== same.text.join('')) return diff(a, b)
    kept.push([at + 1, same.at + 1, text.length])
  }
  const cuts: Cut[] = []
  let [i, j] = [0, 0]
  for (const [x, y, n] of [...kept.sort((p, q) => p[0] - q[0]), [a.length, b.length, 0]]) {
    // (its text went elsewhere than in order, or it is not of these blocks)
    if (x < i || y < j) return diff(a, b)
    if (x > i || y > j) cuts.push([i, x - i, y - j])
    ;[i, j] = [x + n, y + n]
  }
  return cuts
}

/** `n` elements from the `a`th of paragraph `of` on (-1: its start), taken out: the `k`th on of what the op took out */
interface Range {
  of: string
  a: number
  n: number
  k: number
}
interface Places {
  out: Range[]
  /** where it puts something in, if at one place alone; what it takes out there comes after that */
  put?: { of: string; at: number }
}
const places = new WeakMap<Edit, Places>()

/** where the changes of an op are, in the paragraphs as it found them */
function placesOf(op: Edit): Places {
  let p = places.get(op)
  if (!p) places.set(op, (p = findPlaces(op)))
  return p
}

/** the paragraphs and tables an op is of */
const namesOf = (op: Edit) => (op.t === 'text' ? [`¶${op.pid}`] : op.before.map((x) => (typeof x === 'number' ? `¶${x}` : 'p' in x ? `¶${x.p}` : 's' in x ? 'Ts' : tableName(x))))

/** the one of `cuts` that puts something in, if it is one alone */
function putAlone(cuts: Cut[]): Cut | undefined {
  const some = cuts.filter(([, , n]) => n)
  return some.length === 1 ? some[0] : undefined
}

function findPlaces(op: Edit): Places {
  const out: Range[] = []
  let k = 0
  if (op.t === 'text') {
    const of = `¶${op.pid}`
    const cuts = textCuts(op)
    for (const [a, n] of cuts) if (n > 0) out.push({ of, a, n, k }), (k += n)
    const only = putAlone(cuts)
    return numbered(op, { out, ...(only ? { put: { of, at: only[0] } } : {}) })
  }
  if (!Array.isArray(op.base) || op.base.length !== op.before.length || !op.base.every((t) => typeof t === 'string' || (t === null && op.t === 'blocks'))) return { out }
  // (a text that starts with its paragraph's start: a place in it is one more than in the paragraphs of `paraEdit`)
  // (a paragraph that is not there any more is none of them)
  const names = namesOf(op).filter((_, i) => op.base![i] !== null)
  const base = (op.base as (string | null)[]).filter((t) => t !== null)
  const part = (i: number) => i > 0 && names[i] === names[i - 1] && names[i][0] === '¶'
  const cuts = op.t === 'paras' ? (paraEdit(op.before, base, op.next, op.cuts, op.look)?.cuts ?? []).map(([at, d, n]): Cut => [at + 1, d, n]) : blockCuts(op, names.flatMap((u, i) => [part(i) ? PART : u, ...base[i].split('')]))
  const only = putAlone(cuts)
  let put: Places['put']
  // the row the place is in, and where it and its paragraph start
  let [i, start, from] = [0, 0, 0]
  const next = () => {
    start += base[i].length + 1
    if (!part(++i)) from = start
  }
  for (const cut of cuts) {
    const [at, d] = cut
    if (cut === only) {
      while (i < names.length - 1 && at > start + base[i].length + 1) next()
      put = { of: names[i], at: at - from - 1 }
    }
    for (let g = at; g < at + d; ) {
      while (i < names.length && g > start + base[i].length) next()
      if (i >= names.length) break
      const n = Math.min(at + d, start + base[i].length + 1) - g
      out.push({ of: names[i], a: g - from - 1, n, k })
      g += n
      k += n
    }
  }
  return numbered(op, { out, put })
}

/** the numbers an op's elements have: those it still takes out are the ones not told by `also`. The `k`th of them → its number, and how many follow it */
export function numbersOf(op: DocxOp): (k: number) => [k: number, n: number] {
  const gaps = [...(tracedBy(op).also ?? [])].map(([, , own, n]) => [own, n]).sort((x, y) => x[0] - y[0])
  return (k) => {
    for (const [own, n] of gaps) {
      if (k < own) return [k, own - k]
      k += n
    }
    return [k, Infinity]
  }
}

function numbered(op: Edit, p: Places): Places {
  if (!tracedBy(op).also) return p
  const number = numbersOf(op)
  const out = p.out.flatMap((r) => {
    const some: Range[] = []
    for (let i = 0; i < r.n; ) {
      const [k, free] = number(r.k + i)
      const n = Math.min(r.n - i, free)
      some.push({ of: r.of, a: r.a + i, n, k })
      i += n
    }
    return some
  })
  return { ...p, out }
}

/** `out`, which is `op` moved past `prior`, with what `prior` took out of its text already (of an op without a name: '') */
export function linked(out: DocxOp, op: DocxOp, prior: DocxOp): DocxOp {
  const mine = tracedBy(op)
  if (!isEdit(op) || mine.id === undefined) return out
  let told: Traced & { base?: (string | null)[] } = {}
  if (isEdit(prior)) {
    try {
      told = metBy(op, prior)
    } catch {
      // (a peer's op that is not as it should be: only `merge` says whether that matters)
    }
  }
  const at = mine.in ?? told.in
  if (out === op && !told.also && at === mine.in) return op
  const also = [...(mine.also ?? []), ...(told.also ?? [])]
  return { ...out, id: mine.id, ...(also.length ? { also } : {}), ...(at ? { in: at } : {}), ...(told.base && out.t === 'blocks' ? { base: told.base } : {}) } as DocxOp
}

/** what `linked` adds to `op` */
function metBy(op: Edit, prior: Edit): Traced & { base?: (string | null)[] } {
  const its = new Set(namesOf(prior))
  if (!namesOf(op).some((x) => its.has(x))) return {}
  const { id: name = '' } = tracedBy(prior)
  const [a, b] = [placesOf(op), placesOf(prior)]
  const also: NonNullable<Traced['also']> = []
  // (both go through a paragraph from its start on)
  const by = new Map<string, { list: Range[]; i: number }>()
  for (const t of b.out) by.get(t.of)?.list.push(t) ?? by.set(t.of, { list: [t], i: 0 })
  for (const m of a.out) {
    const row = by.get(m.of)
    if (!row) continue
    const { list } = row
    while (row.i < list.length && list[row.i].a + list[row.i].n <= m.a) row.i++
    for (let i = row.i; i < list.length && list[i].a < m.a + m.n; i++) {
      const lo = Math.max(m.a, list[i].a)
      also.push([name, list[i].k + lo - list[i].a, m.k + lo - m.a, Math.min(m.a + m.n, list[i].a + list[i].n) - lo])
    }
  }
  const { put } = a
  const t = put && by.get(put.of)?.list.find((x) => x.a < put.at && put.at <= x.a + x.n)
  return { ...(also.length ? { also } : {}), ...(t ? { in: [name, t.k + put!.at - t.a - 1] } : {}), ...(op.t === 'blocks' ? { base: baseAfter(op, prior) } : {}) }
}

/** the text of the paragraphs a change of blocks is of, after `prior`; null: `prior` took the paragraph, or the table, away */
function baseAfter(op: Extract<Edit, { t: 'blocks' }>, prior: Edit): (string | null)[] | undefined {
  if (!op.base || op.base.length !== op.before.length) return op.base
  const names = namesOf(op)
  if (prior.t === 'text') return op.base.map((was, i) => (was !== null && names[i] === `¶${prior.pid}` ? parts(prior).reduce((t, p) => t.slice(0, p.at) + runsText(p.ins as RRun[]) + t.slice(p.at + p.del), was) : was))
  // paragraph or table → the text of each of its parts, those told already taken off
  const now = new Map(namesOf(prior).map((x) => [x, [] as string[]]))
  for (const b of prior.next as Block[]) now.get(b.t === 'p' ? `¶${b.pid}` : b.t === 'tbl' ? tableName(b) : '')?.push(b.t === 'p' ? runsText(b.runs as RRun[]) : '')
  now.forEach((texts) => texts.reverse())
  return op.base.map((was, i) => (was !== null && now.has(names[i]) ? (now.get(names[i])!.pop() ?? null) : was))
}
