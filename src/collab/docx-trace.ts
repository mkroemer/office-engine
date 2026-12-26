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

/** a change of the document as it was made in this copy */
export interface Change {
  before: Block[]
  next: Block[]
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

/** the name of a paragraph's start; of a further part of it, after a page break */
const PART = '¶+'
const isStart = (u: string) => u.length > 1

/** blocks as names of elements; undefined: one of them has none (a section break) */
function unitsOf(blocks: Block[]): string[] | undefined {
  const out: string[] = []
  for (const [i, b] of blocks.entries()) {
    const prev = blocks[i - 1]
    if (b.t === 'tbl') out.push(`T${b.item ?? 'n' + b.tid}`)
    else if (b.t !== 'p' || b.pid === undefined) return undefined
    else out.push(prev?.t === 'p' && prev.pid === b.pid ? PART : `¶${b.pid}`, ...runsText(b.runs as RRun[]).split(''))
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
  /** nothing taken out: where it puts something in */
  put?: { of: string; at: number }
}
const places = new WeakMap<Edit, Places>()

/** where the changes of an op are, in the paragraphs as it found them */
function placesOf(op: Edit): Places {
  let p = places.get(op)
  if (!p) places.set(op, (p = findPlaces(op)))
  return p
}

function findPlaces(op: Edit): Places {
  const out: Range[] = []
  let k = 0
  if (op.t === 'text') {
    const of = `¶${op.pid}`
    const cuts = textCuts(op)
    for (const [a, n] of cuts) if (n > 0) out.push({ of, a, n, k }), (k += n)
    return numbered(op, { out, ...(cuts.length === 1 && !cuts[0][1] ? { put: { of, at: op.at } } : {}) })
  }
  if (!Array.isArray(op.base) || op.base.length !== op.before.length || !op.base.every((t) => typeof t === 'string')) return { out }
  // (a text that starts with its paragraph's start: a place in it is one more than in the paragraphs of `paraEdit`)
  const names = op.before.map((x) => (typeof x === 'number' ? `¶${x}` : 'p' in x ? `¶${x.p}` : `T${'s' in x ? 's' : (x.item ?? 'n' + x.tid)}`))
  const part = (i: number) => i > 0 && names[i] === names[i - 1] && names[i][0] === '¶'
  const cuts = op.t === 'paras' ? (paraEdit(op.before, op.base, op.next, op.cuts, op.look)?.cuts ?? []).map(([at, d, n]): Cut => [at + 1, d, n]) : blockCuts(op, names.flatMap((u, i) => [part(i) ? PART : u, ...op.base![i].split('')]))
  let put: Places['put']
  // the row the place is in, and where it and its paragraph start
  let [i, start, from] = [0, 0, 0]
  const next = () => {
    start += op.base![i].length + 1
    if (!part(++i)) from = start
  }
  for (const [at, d] of cuts) {
    for (let g = at; g < at + d; ) {
      while (i < names.length && g > start + op.base[i].length) next()
      if (i >= names.length) break
      const n = Math.min(at + d, start + op.base[i].length + 1) - g
      out.push({ of: names[i], a: g - from - 1, n, k })
      g += n
      k += n
    }
    if (d || cuts.length > 1) continue
    while (i < names.length - 1 && at > start + op.base[i].length + 1) next()
    put = { of: names[i], at: at - from - 1 }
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

/** `out`, which is `op` moved past `prior`, with what `prior` took out of its text already */
export function linked(out: DocxOp, op: DocxOp, prior: DocxOp): DocxOp {
  const [mine, theirs] = [tracedBy(op), tracedBy(prior)]
  if (!isEdit(op) || !isEdit(prior) || mine.id === undefined || theirs.id === undefined) return out
  const [a, b] = [placesOf(op), placesOf(prior)]
  const more: NonNullable<Traced['also']> = []
  let at = mine.in
  for (const t of b.out) {
    for (const m of a.out) {
      if (m.of !== t.of) continue
      const lo = Math.max(m.a, t.a)
      const n = Math.min(m.a + m.n, t.a + t.n) - lo
      if (n > 0) more.push([theirs.id, t.k + lo - t.a, m.k + lo - m.a, n])
    }
    if (!at && a.put?.of === t.of && t.a < a.put.at && a.put.at <= t.a + t.n) at = [theirs.id, t.k + a.put.at - t.a - 1]
  }
  if (out === op && !more.length && at === mine.in) return op
  const also = [...(mine.also ?? []), ...more]
  return { ...out, id: mine.id, ...(also.length ? { also } : {}), ...(at ? { in: at } : {}), ...(out.t === 'blocks' && op.t === 'blocks' ? { base: baseAfter(op, prior) } : {}) } as DocxOp
}

/** the text of the paragraphs a change of blocks is of, after `prior` */
function baseAfter(op: Extract<Edit, { t: 'blocks' }>, prior: Edit): string[] | undefined {
  if (!op.base || op.base.length !== op.before.length) return op.base
  return op.before.map((x, i) => {
    const was = op.base![i]
    if (!('p' in x)) return was
    if (prior.t === 'text') return prior.pid === x.p ? parts(prior).reduce((t, p) => t.slice(0, p.at) + runsText(p.ins as RRun[]) + t.slice(p.at + p.del), was) : was
    if (!prior.before.some((k) => (typeof k === 'number' ? k : 'p' in k ? k.p : undefined) === x.p)) return was
    const now = (prior.next as Block[]).filter((b) => b.t === 'p' && b.pid === x.p)
    const nth = op.before.slice(0, i).filter((k) => 'p' in k && k.p === x.p).length
    return now[nth]?.t === 'p' ? runsText((now[nth] as Extract<Block, { t: 'p' }>).runs as RRun[]) : ''
  })
}
