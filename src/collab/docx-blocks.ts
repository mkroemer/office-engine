/**
 * A change of top-level blocks (a table pasted into a paragraph, a deletion across a table, the undo of one) and typing
 * in the paragraphs it takes apart or joins, made at the same time. The op says where the text of those paragraphs went
 * (`moved`), character by character: found by comparing texts it would be uncertain where equal characters stand next to
 * the cut. Typing on either side of it then finds its place, and typing in what was taken out is put there. (What the cells of a changed table hold is not a matter of
 * the op at all: see `keepCells`.)
 */
import type { Block, Inline, Paragraph } from '../core/docx/types'
import { normalize, plen, runsText, sliceRuns, splitRuns, textDiff, type RRun } from '../react/edit/rich'
import type { Moved } from '../react/docx/DocxEditor'
import type { DocxOp } from './docx'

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

/** the spans of an op as received */
function spansOf(op: BlocksOp): Span[] {
  const ok = (s: unknown): s is Span => Array.isArray(s) && s.length === 5 && s.every((n) => Number.isSafeInteger(n) && n >= 0) && s[1] <= s[2]
  return Array.isArray(op.moved) ? op.moved.filter(ok) : []
}

/** Where a change of `before` to `next` that moved text between paragraphs left it; undefined: that is not known. `set`: see `DocxOp` */
export function movedIn(before: Block[], next: Block[], m: Moved, set: number[]): Span[] | undefined {
  // (a paragraph a page break cuts is several: it is not typed in by `text` ops, and can only go, or come, as a whole)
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
  let whole = true
  const put = (i: number, s: number, x: number, y: number, shift: number) => {
    if (x > y) return
    let g = x + shift
    let j = 0
    while (j < texts.length - 1 && g > texts[j].length) g -= texts[j++].length + 1
    if (now[j].length > 1 || (x < y && was[i].length > 1)) whole = false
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
  return whole ? out : undefined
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
  if (parts.length) return { parts, look: op.look === true && plen(op.ins as RRun[]) === op.del, host: parts[0].i, at: parts[0].x, out: 0 }
  let [host, out]: [number, Placed['out']] = [-1, 0]
  if (op.look !== true && plen(op.ins as RRun[])) {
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
  const spans = spansOf(op)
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

/**
 * The same for a change of paragraphs (`prior`: Enter in one of them, the next one joined to it, bold over several): what
 * it did to the text each of them keeps under its id.
 */
export function blocksOverParas(op: BlocksOp, prior: ParasOp): BlocksOp {
  // (the paragraphs it put in a cell that is taken away, or merged into another when it was empty, go with the cell)
  const gone = new Set(Array.isArray(op.gone) ? op.gone : [])
  const made = prior.before.some((pid) => gone.has(pid)) ? prior.next.flatMap((p) => (p.pid !== undefined && !gone.has(p.pid) ? [p.pid] : [])) : []
  const to = Array.isArray(op.into) ? op.into.find(([pid]) => prior.before.includes(pid)) : undefined
  let out = made.length ? { ...op, gone: [...gone, ...made], ...(to ? { into: [...op.into!, ...made.map((pid): [number, number] => [pid, to[1]])] } : {}) } : op
  for (const pid of new Set(spansOf(op).map(([from]) => from))) {
    const typed = textIn(prior, pid)
    if (typed) out = blocksOverText(out, typed)
  }
  return out
}

/**
 * Typing in a paragraph that a change of blocks sequenced first (`prior`) took apart or joined to another: it goes where
 * its place is now, or that of the text it was in; null: nothing of it is left. Undefined: `prior` does not say.
 */
export function textOverBlocks(op: TextOp, prior: BlocksOp): TextOp | null | undefined {
  const spans = spansOf(prior)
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

/**
 * A change of paragraphs `op` and one of blocks sequenced first (`prior`) that took apart or joined paragraphs of it.
 * `cut`: what that did to the text those that are still there keep; else, when none of them is, what the op put in them
 * (`text`), or the paragraph their text was joined to (`to`): what the op made of them goes after it.
 */
export function parasInBlocks(op: ParasOp, prior: BlocksOp): { cut: TextOp[]; text?: TextOp | null; to?: number } {
  const spans = spansOf(prior)
  const of = (pid: number) => spans.find(([from]) => from === pid)
  const now = (pid: number) => prior.next.find((b): b is Paragraph => isPara(b) && b.pid === pid)
  const pids = [...new Set(op.before)]
  if (pids.length && pids.every((pid) => of(pid) && !now(pid))) {
    const typed = pids.length === 1 ? textIn(op, pids[0]) : undefined
    return { cut: [], to: of(pids[pids.length - 1])![3], ...(typed ? { text: textOverBlocks(typed, prior) } : {}) }
  }
  const cut = pids.flatMap((pid): TextOp[] => {
    const [i, p] = [op.before.indexOf(pid), of(pid) && now(pid)]
    const d = p && op.base && textDiff(op.base[i], textOf(p))
    return d ? [{ t: 'text', pid, at: d.at, del: d.del, ins: sliceRuns(p.runs as RRun[], d.at, d.at + d.ins) as Inline[] }] : []
  })
  return { cut }
}
