/**
 * Where a caret goes when somebody else's operation comes in: it stays at the text it stands in, whatever became of the
 * paragraph (joined to another, split before it, a table put in the middle of it).
 */
import type { Block, Paragraph } from '../core/docx/types'
import { editPos, editTakes, mapByDiff, takesAll, type Written } from '../react/docx/merge'
import { parasOf } from '../react/docx/whole'
import { plen, runsText, textDiff, type RRun } from '../react/edit/rich'
import type { DocxOp, DPos } from './docx'
import { toldBy } from './docx-blocks'
import { parts } from './docx-text'

/** a place, the text of the paragraph (of its part `k`) it is in, and how much of the whole paragraph is before that part */
export interface Place extends DPos {
  text: string
  from: number
}

/** where the entry of a place is among the paragraphs a change found (-1: not there) */
const rowOf = (op: Extract<DocxOp, { t: 'paras' }>, d: Place) => (op.before[op.before.indexOf(d.pid) + d.k] === d.pid ? op.before.indexOf(d.pid) + d.k : -1)

const textOf = (p: Paragraph) => runsText(p.runs as RRun[])
const isPara = (b: Block | undefined): b is Paragraph => b?.t === 'p' && b.pid !== undefined

/** the place `o` in part `k` of the paragraph that has these parts (a page break cuts it: one text, with a character for each break) */
export const placeIn = (parts: Paragraph[], k: number, o: number): Place => ({
  pid: parts[k].pid!, k, o, text: textOf(parts[k]), from: parts.slice(0, k).reduce((n, p) => n + textOf(p).length + 1, 0),
})

/**
 * What `op`, of a paragraph that reads `text`, replaced, in order, each place as it was. Text that only got another look
 * is sent again with what was typed beside it: the texts tell what was put in then, unless the op says that it was more
 * (`over`: written over with some of the same characters).
 */
function cutsIn(op: Extract<DocxOp, { t: 'text' }>, text: string): Written[] {
  let grown = 0
  return parts(op).flatMap((p) => {
    const at = p.at - grown
    const [was, put] = [text.slice(at, at + p.del), runsText(p.ins as RRun[])]
    grown += put.length - was.length
    const d = textDiff(was, put)
    if (op.over === true) return [{ at, was, put }]
    return d ? [{ at: at + d.at, was: was.slice(d.at, d.at + d.del), put: put.slice(d.at, d.at + d.ins) }] : []
  })
}

/**
 * `d` as it is after `op`, which found the document as `d` has it. `start`: it is the start of a selection, which what
 * is put in there is not part of (a caret, and the end of a selection, stay before it)
 */
export function caretPast(d: Place, op: DocxOp, start = false): Place {
  if (op.t === 'text' && op.pid === d.pid) {
    let { o } = d
    let text = ''
    let from = 0
    for (const { at, was, put } of cutsIn(op, d.text)) {
      const del = was.length
      if (d.o > at && d.o < at + del) o = text.length + at - from + mapByDiff(d.o - at, was, put)
      else if (d.o > at || (d.o === at && !del && start)) o += put.length - del
      text += d.text.slice(from, at) + put
      from = at + del
    }
    return { ...d, o, text: text + d.text.slice(from) }
  }
  if (op.t === 'paras' && op.before.includes(d.pid)) {
    const row = rowOf(op, d)
    const to = row < 0 ? undefined : editPos(op, row, d.o, start)
    const last = op.next.length - 1
    // (an operation of an older version, which does not say what it found: the text joined to another is at its end)
    const [i, o] = to ?? (op.next.some((p) => p.pid === d.pid) || last < 0 ? [-1, 0] : [last, Math.max(0, plen(op.next[last].runs as RRun[]) - d.text.length + d.o)])
    const p = op.next[i]
    if (p?.pid === undefined) return d
    let k = 0
    while (op.next[i - k - 1]?.pid === p.pid) k++
    return placeIn(op.next.slice(i - k, i + 1), k, o)
  }
  if (op.t !== 'blocks') return d
  const { moved, into } = toldBy(op)
  const at = (pid: number, o: number): Place => {
    const its = op.next.filter((b): b is Paragraph => isPara(b) && b.pid === pid)
    let k = 0
    for (let n; k < its.length - 1 && o > (n = textOf(its[k]).length); k++) o -= n + 1
    return its.length ? placeIn(its, k, o) : { ...d, pid, k: 0, o, from: 0 }
  }
  // (an empty cell merged into another)
  const cell = into.get(d.pid)
  if (cell) return at(cell[1], Infinity)
  const spans = moved.filter(([from]) => from === d.pid)
  if (!spans.length) return d
  // (at the cut it stays with the text before it, at the start of the paragraph with the text)
  const after = start || (!d.o && !!d.text)
  const o = d.from + d.o
  const here = spans.filter(([, a, b]) => a <= o && o <= b)
  const [, a, b, pid, g] = (after ? here[here.length - 1] : here[0]) ?? spans.filter(([, , b]) => b < o).pop() ?? spans[0]
  return at(pid, g + Math.max(a, Math.min(b, o)) - a)
}

/**
 * The text from `a` to `f`, in the paragraphs `pids`, after `op`. An end whose paragraph was taken out is where the text
 * begins, or ends, that is left of the others, if that is in another paragraph now.
 */
export function rangePast(a: Place, f: Place, pids: number[], op: DocxOp): [Place, Place] {
  const [start, end] = [caretPast(a, op, true), caretPast(f, op)]
  if (op.t !== 'blocks') return [start, end]
  const { moved, gone } = toldBy(op)
  const left = by(moved.filter(([, x, y]) => x < y), ([from]) => from)
  const there = new Set(op.next.flatMap((b) => (isPara(b) ? b.pid! : [])))
  const was = new Set(op.before.flatMap((k) => ('p' in k ? [k.p] : [])))
  const out = (pid: number) => !left.has(pid) && !there.has(pid) && (was.has(pid) || gone.has(pid))
  const next = (from: number[], first: boolean): Place | undefined => {
    const pid = from.find((x) => !out(x))
    const spans = pid !== undefined && left.get(pid)
    return spans ? caretPast({ pid: pid!, k: 0, o: first ? spans[0][1] : spans[spans.length - 1][2], text: '', from: 0 }, op, first) : undefined
  }
  return [(out(a.pid) && next(pids, true)) || start, (out(f.pid) && next([...pids].reverse(), false)) || end]
}

/**
 * Whether `op` took out all of the text from `a` to `f`, places as it found them, `pids` the paragraphs that text is in:
 * what stands there then is another text, however alike the two are
 */
export function takesOut(a: Place, f: Place, pids: number[], op: DocxOp): boolean {
  if (op.t === 'text') {
    if (a.pid !== op.pid || f.pid !== op.pid) return false
    return takesAll(a.text, cutsIn(op, a.text), a.o, f.o)
  }
  if (op.t === 'paras') {
    const [i, j] = [rowOf(op, a), rowOf(op, f)]
    return i >= 0 && j >= 0 && editTakes(op, [i, a.o], [j, f.o])
  }
  if (op.t !== 'blocks') return false
  const { moved, gone } = toldBy(op)
  const spans = by(moved, ([from]) => from)
  const found = new Set(op.before.flatMap((k) => ('p' in k ? [k.p] : [])))
  let now: Map<number, Paragraph[]> | undefined
  return !pids.some((pid) => {
    const ends = [a, f].filter((d) => d.pid === pid)
    if (moved.length && found.has(pid)) {
      const [from, to] = [pid === a.pid ? a.from + a.o : 0, pid === f.pid ? f.from + f.o : Infinity]
      return !!spans.get(pid)?.some(([, x, y]) => Math.max(x, from) < Math.min(y, to))
    }
    // (where the op does not say where the text went, what stands there tells)
    const its = (now ??= by(parasOf(op.next), (p) => p.pid!)).get(pid)
    if (!its) return !gone.has(pid)
    const one = a.pid === f.pid && a.k === f.k
    return !ends.length || ends.some((d) => {
      // (its part is there no more: what is left of it is in the last one)
      const text = textOf(its[d.k] ?? its[its.length - 1])
      const cut = textDiff(d.text, text)
      const [from, to] = [d === a || one ? a.o : 0, d === f || one ? f.o : d.text.length]
      return !cut || !takesAll(d.text, [{ at: cut.at, was: d.text.slice(cut.at, cut.at + cut.del), put: text.slice(cut.at, cut.at + cut.ins) }], from, to)
    })
  })
}

const by = <T>(list: T[], key: (x: T) => number): Map<number, T[]> => {
  const out = new Map<number, T[]>()
  for (const x of list) {
    const its = out.get(key(x))
    if (its) its.push(x)
    else out.set(key(x), [x])
  }
  return out
}
