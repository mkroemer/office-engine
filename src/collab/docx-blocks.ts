/**
 * A change of top-level blocks (a table pasted into a paragraph, a deletion across a table, the undo of one) and typing
 * in the paragraphs it takes apart or joins, made at the same time. The op says where the text of those paragraphs went
 * (`moved`), character by character: found by comparing texts it would be uncertain where equal characters stand next to
 * the cut. Typing on either side of it then finds its place, and typing in what was taken out is put there. (What the
 * cells of a changed table hold is not a matter of the op at all: see `keepCells`.)
 */
import type { Block, Inline, Paragraph } from '../core/docx/types'
import { normalize, plen, runsText, sliceRuns, splitRuns, textDiff, type RRun } from '../react/edit/rich'
import type { Moved } from '../react/docx/DocxEditor'
import { followedCells, type Into } from '../react/docx/cells'
import { paraEdit, type Cut, type ParaEdit } from '../react/docx/merge'
import type { DocxOp } from './docx'
import { asOne, largest, parts as partsOf } from './docx-text'

type BlocksOp = Extract<DocxOp, { t: 'blocks' }>
type TextOp = Extract<DocxOp, { t: 'text' }>
type ParasOp = Extract<DocxOp, { t: 'paras' }>

/**
 * The characters `a` to `b` of paragraph `from`, as the op found it, are in paragraph `to` of its `next`, from `at` on: in
 * the order they have there. A paragraph nothing is left of has an empty one, where the text around it was joined
 */
export type Span = [from: number, a: number, b: number, to: number, at: number]

const isPara = (b: Block): b is Paragraph => b.t === 'p'
const textOf = (p: Paragraph) => runsText(p.runs as RRun[])
const editOf = (op: ParasOp) => paraEdit(op.before, op.base, op.next, op.cuts, op.look, op.given)

/** what a change of blocks says beyond its blocks (see `DocxOp`), as far as it can be: an op comes from anyone */
interface Told {
  /** ids only */
  set: Set<number>
  put: Set<number>
  gone: Set<number>
  cells: boolean
  /** a paragraph taken away, one in a cell of the op's tables, and the text the first had: by the first */
  into: Map<number, Into>
  /** from paragraphs the op replaces to ones it puts, each inside the text there, in order; else none at all */
  moved: Span[]
}

const isId = (x: unknown): x is number => Number.isSafeInteger(x)
const list = (x: unknown): unknown[] => (Array.isArray(x) ? x : [])
const read = new WeakMap<BlocksOp, Told>()

/** The one reader of those fields, the same in every copy: what makes no sense is as if it was not said. */
export function toldBy(op: BlocksOp): Told {
  let told = read.get(op)
  if (!told) read.set(op, (told = { set: new Set(list(op.set).filter(isId)), put: new Set(list(op.put).filter(isId)), gone: new Set(list(op.gone).filter(isId)), cells: op.cells === true, into: new Map(), moved: movedOf(op) }))
  else return told
  const pairs = list(op.into)
  if (!pairs.length) return told
  const inCells = new Set<number>()
  for (const t of op.next) if (t.t === 'tbl') for (const r of t.rows) for (const c of r.cells) for (const b of c.blocks) if (isPara(b) && b.pid !== undefined) inCells.add(b.pid)
  // (none leads to another: a paragraph is taken away or in a cell, not both)
  for (const p of pairs) if (Array.isArray(p) && (p.length === 2 || (p.length === 3 && typeof p[2] === 'string')) && told.gone.has(p[0]) && !inCells.has(p[0]) && inCells.has(p[1]) && !told.into.has(p[0])) told.into.set(p[0], p as Into)
  return told
}

function movedOf(op: BlocksOp): Span[] {
  const spans = list(op.moved)
  if (!spans.length) return []
  const was = new Set(op.before.flatMap((k) => ('p' in k ? [k.p] : [])))
  // (a paragraph a page break cuts is several blocks: one text, with a character for the break)
  const now = new Map<number, number>()
  for (const b of op.next) if (isPara(b) && b.pid !== undefined) now.set(b.pid, (now.get(b.pid) ?? -1) + 1 + textOf(b).length)
  // where the last span ended, in the paragraph it is from and in the one it is in
  const [ends, puts] = [new Map<number, number>(), new Map<number, number>()]
  const ok = (s: unknown): s is Span => {
    if (!Array.isArray(s) || s.length !== 5 || !s.every((n) => isId(n) && n >= 0)) return false
    const [from, a, b, to, at] = s as Span
    if (!was.has(from) || a > b || a < (ends.get(from) ?? 0) || at < (puts.get(to) ?? 0) || at + b - a > (now.get(to) ?? -1)) return false
    ends.set(from, b)
    puts.set(to, at + b - a)
    return true
  }
  return spans.every(ok) ? (spans as Span[]) : []
}

/** whether an edit of text says it only gave the text another look, and the cell paragraph it goes after if its own is gone */
export const looksOnly = (op: TextOp): boolean => op.look === true
export const goesInto = (op: TextOp | ParasOp): number | undefined => (isId(op.into) ? op.into : undefined)

/** the paragraphs a change of blocks wrote, of those it found: in both, and another object (the others it only kept in place) */
export function writtenIn(before: Block[], next: Block[]): number[] {
  const [was, now] = [before, next].map((list) => {
    const by = new Map<number, Block[]>()
    for (const b of list) if (isPara(b) && b.pid !== undefined) by.set(b.pid, [...(by.get(b.pid) ?? []), b])
    return by
  })
  return [...now].flatMap(([pid, now]) => {
    const had = was.get(pid)
    return had && (had.length !== now.length || had.some((b, i) => b !== now[i])) ? [pid] : []
  })
}

/** Where a change of `before` to `next` that moved text between paragraphs left it; undefined: that is not known. `set`: see `DocxOp` */
export function movedIn(before: Block[], next: Block[], m: Moved, set: number[]): Span[] | undefined {
  // (a paragraph a page break cuts is several: one text, with a character for the break)
  const find = (blocks: Block[], pids: number[]) => pids.map((pid) => blocks.filter((b): b is Paragraph => isPara(b) && b.pid === pid))
  const [was, now] = [find(before, m.from), find(next, m.to)]
  // (one the change only kept in place is not written by it)
  if ([...was, ...now].some((ps) => !ps.length) || m.to.some((pid) => m.from.includes(pid) && !set.includes(pid))) return undefined
  const [old, texts] = [was, now].map((of) => of.map((ps) => ps.map(textOf).join('\n')))
  const [a, b] = [old.join('\n'), texts.join('\n')]
  const d = textDiff(a, b) ?? { at: a.length, del: 0, ins: 0 }
  // (of equal characters around the cut the comparison takes the last place there is)
  const at = d.at - m.slack
  const head = at >= 0 && a.slice(0, at) + a.slice(at + d.del) === b.slice(0, at) + b.slice(at + d.ins) ? at : d.at
  const tail = head + d.del
  const out: Span[] = []
  const put = (i: number, s: number, x: number, y: number, shift: number) => {
    if (x > y) return
    let g = x + shift
    let j = 0
    while (j < texts.length - 1 && g > texts[j].length) g -= texts[j++].length + 1
    out.push([m.from[i], x - s, y - s, m.to[j], g])
  }
  let s = 0
  old.forEach((t, i) => {
    const e = s + t.length
    const n = out.length
    put(i, s, s, Math.min(e, head), 0)
    put(i, s, Math.max(s, tail), e, d.ins - d.del)
    if (out.length === n) put(i, s, s, s, head - s)
    s = e + 1
  })
  return out
}

/**
 * The same for a change that keeps all its paragraphs as they are but empty ones, which go with a table (*Insert table*
 * taken back): what is typed in one meanwhile goes to the end of the paragraph before; undefined: it is another change
 */
export function withoutEmpty(before: Block[], next: Block[]): Span[] | undefined {
  const kept = new Set(next.filter(isPara))
  const had = new Set(before)
  if (!before.some((b) => isPara(b) && !kept.has(b)) || ![...kept].every((p) => had.has(p))) return undefined
  const out: Span[] = []
  let last: Paragraph | undefined
  for (const b of before) {
    if (!isPara(b)) continue
    if (b.pid === undefined || (last && last.pid === b.pid)) return undefined
    if (kept.has(b)) out.push([b.pid, 0, textOf(b).length, (last = b).pid!, 0])
    else if (last && !textOf(b).length) out.push([b.pid, 0, 0, last.pid!, textOf(last).length])
    else return undefined
  }
  return out
}

/** what a change of text in a paragraph is once the text is where `spans` say */
interface Placed {
  /** the parts of what it replaces that are still there: span, and the range in the paragraph as the op found it */
  parts: { i: number; x: number; y: number }[]
  /** it gives the text another look: each part has its own of what it puts */
  look: boolean
  /** else the span what it puts goes in, and where (-1: it puts nothing, or gave a look to what is gone) */
  host: number
  at: number
  /** it was put in text taken out: it goes after the span before that (1), or before the one after it (-1); 0: in the span */
  out: -1 | 0 | 1
}

function place(op: TextOp, spans: Span[]): Placed {
  const end = op.at + op.del
  const parts = spans.flatMap(([from, a, b], i) => {
    const [x, y] = [Math.max(a, op.at), Math.min(b, end)]
    return from === op.pid && x < y ? [{ i, x, y }] : []
  })
  if (parts.length) return { parts, look: looksOnly(op) && plen(op.ins as RRun[]) === op.del, host: parts[0].i, at: parts[0].x, out: 0 }
  let [host, out]: [number, Placed['out']] = [-1, 0]
  if (!looksOnly(op) && plen(op.ins as RRun[])) {
    const find = (is: (a: number, b: number) => boolean) => spans.flatMap(([from, a, b], i) => (from === op.pid && is(a, b) ? [i] : []))
    // (at the cut: still in the text before it, or after it)
    const inside = find((a, b) => a <= op.at && op.at <= b)
    const before = find((_, b) => b < op.at)
    if (inside.length) host = inside[0]
    else if (before.length) [host, out] = [before[before.length - 1], 1]
    else [host, out] = [find((a) => a > op.at)[0] ?? -1, -1]
  }
  return { parts, look: false, host, at: host < 0 ? op.at : Math.max(spans[host][1], Math.min(op.at, spans[host][2])), out }
}

/** `op` with the text `prior` (sequenced first) put in one of the paragraphs it takes apart or joins, where that text is now */
export function blocksOverText(op: BlocksOp, prior: TextOp): BlocksOp {
  const spans = toldBy(op).moved
  if (!spans.some(([from]) => from === prior.pid)) return op
  const { parts, look, host, at, out } = place(prior, spans)
  const put = plen(prior.ins as RRun[])
  const next = op.next.slice()
  const moved = spans.map((s): Span => [...s])
  // (`o` in the paragraph as the op found it; the spans after the place, from `after` on, are moved along)
  const splice = (i: number, o: number, del: number, ins: Inline[], after = i + 1): number => {
    const [, a, , to] = spans[i]
    const g = moved[i][4] + o - a
    const k = next.findIndex((b) => isPara(b) && b.pid === to)
    if (k < 0) return g
    const p = next[k] as Paragraph
    const [left, rest] = splitRuns(p.runs as RRun[], g)
    next[k] = { ...p, runs: normalize([...left, ...(ins as RRun[]), ...splitRuns(rest, del)[1]]) as Inline[], edited: true }
    for (let j = after; j < moved.length; j++) if (moved[j][3] === to) moved[j][4] += plen(ins as RRun[]) - del
    return g
  }
  if (look) {
    for (const { i, x, y } of parts) splice(i, x, y - x, sliceRuns(prior.ins as RRun[], x - prior.at, y - prior.at) as Inline[])
    return { ...op, next }
  }
  for (const { i, x, y } of parts) splice(i, x, y - x, i === host ? prior.ins : [])
  const g = !parts.length && host >= 0 ? splice(host, at, 0, prior.ins, out < 0 ? host : host + 1) : 0
  // the spans in the paragraph as it is with the text in it
  const end = prior.at + prior.del
  const shift = put - prior.del
  moved.forEach((s, i) => {
    const [from, a, b] = s
    if (from !== prior.pid) return
    if (i === host && !out) [s[1], s[2]] = [Math.min(a, prior.at), Math.max(b, end) + shift]
    else if (end <= a) [s[1], s[2]] = [a + shift, b + shift]
    else if (b > prior.at) [s[1], s[2]] = [prior.at + put, Math.max(b, end) + shift]
  })
  if (out) moved.splice(out < 0 ? host : host + 1, 0, [prior.pid, prior.at, prior.at + put, spans[host][3], g])
  return { ...op, next, moved }
}

/** what a change of paragraphs did to the text paragraph `pid` keeps, as a change of that text; undefined: it isn't in both */
function textIn(op: ParasOp, pid: number): TextOp | undefined {
  const base = op.base?.length === op.before.length ? op.base.filter((_, i) => op.before[i] === pid) : []
  const now = op.next.filter((p) => p.pid === pid)
  // (the parts of one a page break cuts, as lines)
  if (!base.length || base.length !== now.length) return undefined
  const [was, runs] = [base.join('\n'), now.flatMap((p, i) => [...(i ? [{ t: 'text', text: '\n' } as RRun] : []), ...(p.runs as RRun[])])]
  const d = textDiff(was, runsText(runs))
  const [at, del, ins] = d ? [d.at, d.del, d.ins] : [0, was.length, was.length]
  return { t: 'text', pid, at, del, ins: sliceRuns(runs, at, at + ins) as Inline[], ...(d ? {} : { look: true }) }
}

/** stands for the start of a paragraph in a text; not a character XML can hold */
const BREAK = '\uFFFF'

/** paragraphs as one text, with a `BREAK` where each but the first starts: it knows which one, by its place in `all` */
function asRow(ps: Paragraph[], all: Paragraph[]): { runs: RRun[]; starts: number[] } {
  const runs: RRun[] = []
  const starts: number[] = []
  let at = 0
  for (const p of ps) {
    if (starts.length) {
      runs.push({ t: 'text', text: BREAK, s: { start: all.push(p) - 1 } } as unknown as RRun)
      at++
    }
    starts.push(at)
    runs.push(...(p.runs as RRun[]))
    at += plen(p.runs as RRun[])
  }
  return { runs, starts }
}

/**
 * the paragraphs of such a text, the first being `p`; what `e` did is in it. Where `e` put another paragraph in front of
 * the first it took (lines pasted over one, whose id the last of them keeps), the one that was there is that one now:
 * with the old id still it would be there twice, and two paragraphs of one id are one to the engine.
 */
function ofRow(p: Paragraph, runs: RRun[], all: Paragraph[], e: ParaEdit): Paragraph[] {
  const out: [Paragraph, RRun[]][] = [[p, []]]
  for (const r of runs) {
    const start = r.t === 'text' && r.text === BREAK ? (r.s as { start?: number } | undefined)?.start : undefined
    if (start === undefined) out[out.length - 1][1].push(r)
    else out.push([all[start], []])
  }
  const front = e.next[0]
  if (front && front.pid !== e.before[0]) {
    // (the first of its parts where a page break cuts it, and not the one `e` itself put further on)
    const was = out.find(([q]) => q.pid === e.before[0] && !e.next.includes(q))
    if (was) was[0] = front
  }
  return out.map(([q, rs]) => ({ ...q, runs: normalize(rs) as Inline[], edited: true }))
}

interface Joined {
  /** the op as if the paragraphs `e` is of were one, and those next to each other in its `next` */
  op: BlocksOp
  /** what `e` did to that one, in order: apart from each other, in the text as it was */
  typed: TextOp[]
  /** where `e`'s paragraphs are in `before` */
  first: number
  /** the paragraphs in each of `next`, by the id of the first of them, and where they start */
  rows: Map<number, { ps: Paragraph[]; starts: number[] }>
  /** see `asRow` */
  all: Paragraph[]
}

/**
 * A change `e` that splits, joins or adds paragraphs `op` takes apart or joins, seen as one of the text of a single
 * paragraph: typing and deleting there are merged already. Undefined: it is no such change, or `op` does not say enough.
 */
function joined(op: BlocksOp, e: ParaEdit | undefined): Joined | undefined {
  const spans = toldBy(op).moved
  // (one a page break cuts is several here too)
  if (!e?.cuts.length || (e.next.length === e.before.length && e.next.every((p, i) => p.pid === e.before[i] && p.pid !== e.before[i - 1]))) return undefined
  const [pid] = e.before
  const first = op.before.findIndex((k) => 'p' in k && k.p === pid)
  const within = (p: number, i: number) => {
    const k = op.before[first + i]
    return k !== undefined && 'p' in k && k.p === p && spans.some(([from]) => from === p)
  }
  if (first < 0 || !e.before.every(within)) return undefined
  // (an undo that brings back a paragraph `op` has too: it is moved, not there twice)
  const has = (pid: number) => op.before.some((k) => 'p' in k && k.p === pid) || op.next.some((b) => isPara(b) && b.pid === pid)
  if (e.next.some((p) => !e.before.includes(p.pid!) && has(p.pid!))) return undefined
  const all: Paragraph[] = []
  const rows: Joined['rows'] = new Map()
  const next: Block[] = []
  /** paragraph → the one of `next` it is in by now, and where it starts there */
  const now = new Map<number, { to: number; row: number; at: number }>()
  for (let i = 0; i < op.next.length; ) {
    const ps: Paragraph[] = []
    for (let b = op.next[i]; b && isPara(b) && b.pid !== undefined; b = op.next[++i]) ps.push(b)
    if (!ps.length) {
      next.push(op.next[i++])
      continue
    }
    const { runs, starts } = asRow(ps, all)
    const to = ps[0].pid!
    ps.forEach((p, k) => now.has(p.pid!) || now.set(p.pid!, { to, row: next.length, at: starts[k] }))
    rows.set(to, { ps, starts })
    next.push({ ...ps[0], runs: runs as Inline[] })
  }
  const starts = e.base.map((_, i) => e.base.slice(0, i).reduce((n, t) => n + t.length + 1, 0))
  const placed = spans.map(([from, a, b, to, at]) => {
    const { to: id, row, at: start } = now.get(to)!
    const o = starts[e.before.indexOf(from)]
    return { row, k: op.before.findIndex((x) => 'p' in x && x.p === from), span: (o === undefined ? [from, a, b, id, start + at] : [pid, o + a, o + b, id, start + at]) as Span }
  })
  // (the start of a paragraph that is one still)
  e.before.forEach((p, i) => {
    const is = p !== e.before[i - 1] ? now.get(p) : undefined
    if (i && is?.at) placed.push({ row: is.row, k: first + i - 0.5, span: [pid, starts[i] - 1, starts[i], is.to, is.at - 1] })
  })
  placed.sort((x, y) => x.row - y.row || x.span[4] - y.span[4] || x.k - y.k || x.span[1] - y.span[1])
  const { runs } = asRow(e.next, all)
  let grown = 0
  const typed = e.cuts.map(([at, del, n]): TextOp => {
    const ins = sliceRuns(runs, at + grown, at + grown + n) as Inline[]
    grown += n - del
    return { t: 'text', pid, at, del, ins }
  })
  const before = [...op.before.slice(0, first), { p: pid }, ...op.before.slice(first + e.before.length)]
  const one = { ...op, before, next, moved: placed.map((x) => x.span) }
  return toldBy(one).moved.length ? { op: one, typed, first, rows, all } : undefined
}

/** whether `joined` knows the place of what `e` did */
export const isWithin = (op: BlocksOp, e: ParaEdit) => joined(op, e) !== undefined

/** `op` after `prior`, sequenced first, which split, joined or added paragraphs of it: see `joined` */
function blocksOverStarts(op: BlocksOp, prior: ParasOp): BlocksOp | undefined {
  const e = editOf(prior)
  const j = joined(op, e)
  if (!e || !j) return undefined
  const out = j.typed.reduceRight(blocksOverText, j.op)
  const set = new Set([...toldBy(op).set, ...e.next.map((p) => p.pid!)])
  /** where the paragraphs in one of `next` start by now (a further part of one that a page break cuts: with that) */
  type Starts = { at: number; pid: number }[]
  const startsIn = (ps: Paragraph[]): Starts => asRow(ps, []).starts.map((at, i) => ({ at, pid: ps[i].pid! })).filter((x, i, xs) => x.pid !== xs[i - 1]?.pid)
  const rows = new Map<number, Starts>()
  const next = out.next.flatMap((b): Block[] => {
    const row = isPara(b) && b.pid !== undefined ? j.rows.get(b.pid) : undefined
    if (!row) return [b]
    const ps = ofRow(row.ps[0], (b as Paragraph).runs as RRun[], j.all, e)
    rows.set(row.ps[0].pid!, startsIn(ps))
    // (those it only keeps in place are as they were)
    return ps.map((p) => (set.has(p.pid!) ? p : (row.ps.find((q) => q.pid === p.pid && textOf(q) === textOf(p)) ?? p)))
  })
  const now = startsIn(e.next)
  const place = (starts: Starts | undefined, id: number, o: number): [number, number] => {
    const s = starts?.filter((x) => x.at <= o).pop()
    return s ? [s.pid, o - s.at] : [id, o]
  }
  const moved: Span[] = []
  for (const [from, a, b, to, at] of out.moved ?? []) {
    const ours = from === e.before[0]
    const cuts = ours ? now.map((x) => x.at - 1).filter((o) => o >= a && o < b) : []
    ;[a, ...cuts.map((o) => o + 1)].forEach((x, i) => {
      const n = (cuts[i] ?? b) - x
      const [f, o] = place(ours ? now : undefined, from, x)
      const [t, g] = place(rows.get(to), to, at + x - a)
      const last = moved[moved.length - 1]
      if (last && last[0] === f && last[2] === o && last[3] === t && last[4] + last[2] - last[1] === g) last[2] += n
      else moved.push([f, o, o + n, t, g])
    })
  }
  const before = [...op.before.slice(0, j.first), ...e.next.map((p) => ({ p: p.pid! })), ...op.before.slice(j.first + e.before.length)]
  // (a paragraph of `prior` this one has nothing to do with is kept in place, not written: a style given to it since stays; its
  // place is still told, for what is typed there and for an Enter in it)
  const wrote = toldBy(op).set
  /** the paragraphs of a list by id (null: more than one has it) */
  const byId = (list: Block[]) => {
    const all = new Map<number, Paragraph | null>()
    for (const b of list) if (isPara(b) && b.pid !== undefined) all.set(b.pid, all.has(b.pid) ? null : b)
    return all
  }
  const [made, is] = [byId(e.next), byId(next)]
  const touched = new Set<number>()
  for (const [from, a, b, to, at] of moved) {
    const p = made.get(from)
    if (from !== to || a || at || (p && b !== textOf(p).length)) touched.add(from).add(to)
  }
  for (const [pid, p] of made) {
    const q = is.get(pid)
    if (p && q && !wrote.has(pid) && !touched.has(pid) && textOf(q) === textOf(p)) set.delete(pid)
  }
  return { ...out, before, next, set: [...set], moved }
}

/**
 * The other way round: `op` split, joined or added paragraphs that `prior`, sequenced first, takes apart or joins. It is
 * a change of those its places are in now. Null: nothing of it is left. Undefined: see `joined`
 */
export function startsOverBlocks(op: ParasOp, prior: BlocksOp): ParaEdit | null | undefined {
  const e = editOf(op)
  const j = joined(prior, e)
  if (!e || !j) return undefined
  const spans = toldBy(j.op).moved
  const found = j.typed.flatMap((t) => {
    const { parts, host, at } = place(t, spans)
    const some = parts.map(({ i, x, y }) => ({ i, at: x, del: y - x, ins: i === host ? t.ins : [] }))
    if (!some.length && host >= 0) some.push({ i: host, at, del: 0, ins: t.ins })
    return some.map((c) => ({ ...c, to: spans[c.i][3], at: spans[c.i][4] + c.at - spans[c.i][1] }))
  })
  // (a table pasted between them: it is of one side)
  const to = (found.find((c) => c.ins.length) ?? found[0])?.to
  if (to === undefined) return null
  const cuts = found.filter((c) => c.to === to).sort((x, y) => x.at - y.at)
  const { ps, starts } = j.rows.get(to)!
  const holds = (o: number) => starts.filter((x) => x <= o).length - 1
  let [from, last] = [holds(cuts[0].at), Math.max(...cuts.map((c) => holds(c.at + c.del)))]
  while (ps[from - 1]?.pid === ps[from].pid) from--
  while (ps[last + 1]?.pid === ps[last].pid) last++
  const were = ps.slice(from, last + 1)
  let runs = asRow(were, j.all).runs
  for (const c of [...cuts].reverse()) {
    const at = c.at - starts[from]
    runs = [...sliceRuns(runs, 0, at), ...(c.ins as RRun[]), ...sliceRuns(runs, at + c.del, plen(runs))]
  }
  const next = ofRow(ps[from], runs, j.all, e).map((p) => ({ ...(e.next.find((q) => q.pid === p.pid) ?? p), runs: p.runs, edited: true }))
  return {
    before: were.map((p) => p.pid!),
    base: were.map(textOf),
    next,
    cuts: cuts.map((c): Cut => [c.at - starts[from], c.del, plen(c.ins as RRun[])]),
    ...(op.look === 'paras' ? { look: op.look, ...(e.given ? { given: e.given } : {}) } : {}),
  }
}

/**
 * The same for a change of paragraphs (`prior`: Enter in one of them, the next one joined to it, bold over several): what
 * it did to the text each of them keeps under its id.
 */
export function blocksOverParas(changed: BlocksOp, prior: ParasOp): BlocksOp {
  const op = cellsFollow(changed, prior)
  // (the paragraphs it put in a cell that is taken away go with the cell; merged into another, the cell isn't empty now)
  const { gone, into, moved } = toldBy(op)
  const made = prior.before.some((pid) => gone.has(pid) && !into.has(pid)) ? prior.next.flatMap((p) => (p.pid !== undefined && !gone.has(p.pid) ? [p.pid] : [])) : []
  let out = made.length ? { ...op, gone: [...gone, ...made] } : op
  const starts = blocksOverStarts(out, prior)
  if (starts) return starts
  for (const pid of new Set(moved.map(([from]) => from))) {
    const typed = textIn(prior, pid)
    if (typed) out = blocksOverText(out, typed)
  }
  return out
}

/**
 * The cells of the tables the change is of, and the paragraphs a merge of them leaves out or puts others after (`into`),
 * by the paragraphs `prior` left of them
 */
function cellsFollow(op: BlocksOp, prior: ParasOp): BlocksOp {
  const { cells, set, gone, into } = toldBy(op)
  const now = prior.next.filter((p) => p.pid !== undefined)
  const lost = new Set(prior.before.filter((pid) => !now.some((p) => p.pid === pid)))
  if (!cells || !lost.size) return op
  const next = op.next.map((b) => followedCells(b, prior.before, now, set))
  // (those left of a paragraph the merge takes away: none of them is in a cell of it)
  const there = new Set(op.next.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap((x) => (x.t === 'p' ? [x.pid] : [])))) : [])))
  const made = [...new Set(now.flatMap((p) => (there.has(p.pid) || into.has(p.pid!) ? [] : [p.pid!])))]
  let renamed = false
  const pairs = [...into.values()].flatMap(([pid, to, text]): Into[] => {
    const host = lost.has(to) ? (now[now.length - 1]?.pid ?? to) : to
    const left = lost.has(pid) && made.length > 0
    renamed ||= left || host !== to
    // (the text the first had is not that of those left of it: each that holds any goes along)
    return left ? made.map((m): Into => [m, host]) : [text === undefined ? [pid, host] : [pid, host, text]]
  })
  if (!renamed && next.every((b, i) => b === op.next[i])) return op
  return { ...op, next, ...(renamed ? { into: pairs, gone: [...new Set([...gone, ...pairs.map(([pid]) => pid)])] } : {}) }
}

/**
 * Typing in a paragraph that a change of blocks sequenced first (`prior`) took apart or joined to another: it goes where
 * its place is now, or that of the text it was in; null: nothing of it is left. Undefined: `prior` does not say.
 */
export function textOverBlocks(op: TextOp, prior: BlocksOp): TextOp | null | undefined {
  const spans = toldBy(prior).moved
  if (!spans.some(([from]) => from === op.pid)) return undefined
  const { parts, look, host, at } = place(op, spans)
  const to = (i: number, o: number, del: number, ins: Inline[]): TextOp => {
    const [, a, , pid, start] = spans[i]
    return { ...op, pid, at: start + o - a, del, ins }
  }
  // an op is one range of one paragraph: what it puts with the part that goes there, else the longest part
  const [first] = parts
  if (!look && plen(op.ins as RRun[])) return host < 0 ? null : to(host, at, first ? first.y - first.x : 0, op.ins)
  if (!first) return null
  const { i, x, y } = parts.reduce((m, p) => (p.y - p.x > m.y - m.x ? p : m))
  return to(i, x, y - x, look ? (sliceRuns(op.ins as RRun[], x - op.at, y - op.at) as Inline[]) : [])
}

/** The same for one that keeps text in the middle of it, which `prior` took some of: each of its parts goes where its place is now */
export function partsOverBlocks(op: TextOp, prior: BlocksOp): TextOp | null {
  let now = prior
  const did = partsOf(op).flatMap((p) => {
    const t = textOverBlocks(p, now)
    now = blocksOverText(now, p)
    return t && (t.del || t.ins.length) ? [t] : []
  })
  if (did.length < 2) return did[0] ?? null
  const p = now.next.find((b): b is Paragraph => isPara(b) && b.pid === did[0].pid)
  // (in several paragraphs, a table was pasted between: one op is of one of them)
  if (!p || did.some((t) => t.pid !== p.pid)) return textOverBlocks(largest(op), prior) ?? null
  const last = did[did.length - 1]
  return { ...asOne(op, did, sliceRuns(p.runs as RRun[], did[0].at, last.at + plen(last.ins as RRun[])) as Inline[]), pid: did[0].pid }
}

/**
 * A change of paragraphs `op` and one of blocks sequenced first (`prior`) that took apart or joined paragraphs of it.
 * `cut`: what that did to the text those that are still there keep, and all the text of the others (`gone`; not told when
 * the op joins paragraphs). When none of them is still there: what the op put in them (`text`), or the paragraph their
 * text was joined to (`to`): what the op made of them goes after it.
 */
export function parasInBlocks(op: ParasOp, prior: BlocksOp): { cut: TextOp[]; gone?: number[]; text?: TextOp | null; to?: number } {
  const spans = toldBy(prior).moved
  const of = (pid: number) => spans.find(([from]) => from === pid)
  const now = (pid: number) => prior.next.find((b): b is Paragraph => isPara(b) && b.pid === pid)
  const pids = [...new Set(op.before)]
  const gone = pids.filter((pid) => of(pid) && !now(pid))
  if (pids.length && gone.length === pids.length) {
    const typed = pids.length === 1 ? textIn(op, pids[0]) : undefined
    return { cut: [], to: of(pids[pids.length - 1])![3], ...(typed ? { text: textOverBlocks(typed, prior) } : {}) }
  }
  const joins = pids.some((pid) => !op.next.some((p) => p.pid === pid))
  const cut = pids.flatMap((pid): TextOp[] => {
    const [i, p] = [op.before.indexOf(pid), of(pid) && now(pid)]
    if (op.base?.[i] && !joins && gone.includes(pid)) return [{ t: 'text', pid, at: 0, del: op.base[i].length, ins: [] }]
    const d = p && op.base && textDiff(op.base[i], textOf(p))
    return d ? [{ t: 'text', pid, at: d.at, del: d.del, ins: sliceRuns(p.runs as RRun[], d.at, d.at + d.ins) as Inline[] }] : []
  })
  return { cut, gone: joins ? [] : gone }
}
