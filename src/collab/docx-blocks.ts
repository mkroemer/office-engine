/**
 * A change of top-level blocks (a table pasted into a paragraph, a deletion across a table, the undo of one) and typing
 * in the paragraphs it takes apart or joins, made at the same time. The op says where the text of those paragraphs went
 * (`moved`), character by character: found by comparing texts it would be uncertain where equal characters stand next to
 * the cut. Typing on either side of it then finds its place. (What the cells of a changed table hold is not a matter of
 * the op at all: see `keepCells`.)
 */
import type { Block, Inline, Paragraph } from '../core/docx/types'
import { normalize, plen, runsText, sliceRuns, splitRuns, textDiff, type RRun } from '../react/edit/rich'
import type { Moved } from '../react/docx/DocxEditor'
import type { DocxOp } from './docx'

type BlocksOp = Extract<DocxOp, { t: 'blocks' }>
type TextOp = Extract<DocxOp, { t: 'text' }>
type ParasOp = Extract<DocxOp, { t: 'paras' }>

/** the characters `a` to `b` of paragraph `from`, as the op found it, are in paragraph `to` of its `next`, from `at` on */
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
  const find = (blocks: Block[], pids: number[]) => pids.map((pid) => blocks.filter((b): b is Paragraph => isPara(b) && b.pid === pid))
  const was = find(before, m.from)
  const now = find(next, m.to)
  // (a paragraph a page break cuts is not typed in by `text` ops; one the change only kept in place is not written by it)
  if ([...was, ...now].some((ps) => ps.length !== 1) || m.to.some((pid) => m.from.includes(pid) && !set.includes(pid))) return undefined
  const [old, texts] = [was, now].map((ps) => ps.map(([p]) => textOf(p)))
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
    put(i, s, s, Math.min(e, head), 0)
    put(i, s, Math.max(s, tail), e, d.ins - d.del)
    s = e + 1
  })
  return out
}

/** what a change of text in a paragraph is once the text is where `spans` say */
interface Placed {
  /** the parts of what it replaces that are still there: span, and the range in the paragraph as the op found it */
  parts: { i: number; x: number; y: number }[]
  /** it gives the text another look: each part has its own of what it puts */
  look: boolean
  /** else the span what it puts goes in, and where (-1: its place was taken away) */
  host: number
  at: number
}

function place(op: TextOp, spans: Span[], next: Block[]): Placed {
  const end = op.at + op.del
  const parts = spans.flatMap(([from, a, b], i) => {
    const [x, y] = [Math.max(a, op.at), Math.min(b, end)]
    return from === op.pid && x < y ? [{ i, x, y }] : []
  })
  const same = ({ i, x, y }: Placed['parts'][number]) => {
    const [, a, , to, at] = spans[i]
    const p = next.find((b): b is Paragraph => isPara(b) && b.pid === to)
    return !!p && textOf(p).slice(at + x - a, at + y - a) === runsText(sliceRuns(op.ins as RRun[], x - op.at, y - op.at))
  }
  const look = parts.length > 0 && plen(op.ins as RRun[]) === op.del && parts.every(same)
  if (parts.length) return { parts, look, host: parts[0].i, at: parts[0].x }
  // (at the cut: still in the text before it, or after it. Put over text that is gone: gone too)
  const host = op.del ? -1 : spans.findIndex(([from, a, b]) => from === op.pid && a <= op.at && op.at <= b)
  return { parts, look, host, at: op.at }
}

/** `op` with the text `prior` (sequenced first) put in one of the paragraphs it takes apart or joins, where that text is now */
export function blocksOverText(op: BlocksOp, prior: TextOp): BlocksOp {
  const spans = spansOf(op)
  if (!spans.some(([from]) => from === prior.pid)) return op
  const { parts, look, host, at } = place(prior, spans, op.next)
  const put = plen(prior.ins as RRun[])
  const next = op.next.slice()
  const moved = spans.map((s): Span => [...s])
  // (`o` in the paragraph as the op found it; the spans after this one are moved along)
  const splice = (i: number, o: number, del: number, ins: Inline[]) => {
    const [, a, , to] = spans[i]
    const k = next.findIndex((b) => isPara(b) && b.pid === to)
    if (k < 0) return
    const p = next[k] as Paragraph
    const [left, rest] = splitRuns(p.runs as RRun[], moved[i][4] + o - a)
    next[k] = { ...p, runs: normalize([...left, ...(ins as RRun[]), ...splitRuns(rest, del)[1]]) as Inline[], edited: true }
    for (let j = i + 1; j < moved.length; j++) if (moved[j][3] === to) moved[j][4] += plen(ins as RRun[]) - del
  }
  if (look) {
    for (const { i, x, y } of parts) splice(i, x, y - x, sliceRuns(prior.ins as RRun[], x - prior.at, y - prior.at) as Inline[])
    return { ...op, next }
  }
  for (const { i, x, y } of parts) splice(i, x, y - x, i === host ? prior.ins : [])
  if (!parts.length && host >= 0 && put) splice(host, at, 0, prior.ins)
  // the spans in the paragraph as it is with the text in it
  const end = prior.at + prior.del
  const shift = put - prior.del
  moved.forEach((s, i) => {
    const [from, a, b] = s
    if (from !== prior.pid) return
    if (i === host) [s[1], s[2]] = [Math.min(a, prior.at), Math.max(b, end) + shift]
    else if (end <= a) [s[1], s[2]] = [a + shift, b + shift]
    else if (b > prior.at) [s[1], s[2]] = [prior.at + put, Math.max(b, end) + shift]
  })
  return { ...op, next, moved }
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
    const i = prior.before.indexOf(pid)
    const now = prior.next.filter((p) => p.pid === pid)
    if (i < 0 || prior.before.indexOf(pid, i + 1) >= 0 || prior.base?.length !== prior.before.length || now.length !== 1) continue
    const d = textDiff(prior.base[i], textOf(now[0])) ?? { at: 0, del: prior.base[i].length, ins: prior.base[i].length }
    out = blocksOverText(out, { t: 'text', pid, at: d.at, del: d.del, ins: sliceRuns(now[0].runs as RRun[], d.at, d.at + d.ins) as Inline[] })
  }
  return out
}

/**
 * Typing in a paragraph that a change of blocks sequenced first (`prior`) took apart or joined to another: it goes where
 * its place is now; null: that was taken away. Undefined: `prior` does not say.
 */
export function textOverBlocks(op: TextOp, prior: BlocksOp): TextOp | null | undefined {
  const spans = spansOf(prior)
  if (!spans.some(([from]) => from === op.pid)) return undefined
  const { parts, look, host, at } = place(op, spans, prior.next)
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
