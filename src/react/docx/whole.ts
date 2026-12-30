/** Paragraphs whole: one a page break cuts is several blocks (parts) of one id, and an edit gives only those it changed. */
import type { Block, Paragraph } from '../../core/docx/types'

/** a block of a paragraph, where it is: the list it stands in, its index there, its address */
export interface Part {
  list: Block[]
  index: number
  pa: string
  p: Paragraph
}

/** the paragraphs, or parts of them, that `pick` picks by their id, in the order of the document */
export function partsIn(blocks: Block[], pick: (pid: number) => boolean): Part[] {
  const out: Part[] = []
  const add = (list: Block[], index: number, ...cell: number[]) => {
    const p = list[index]
    if (p.t === 'p' && p.pid !== undefined && pick(p.pid)) out.push({ list, index, pa: [...cell, index].join('.'), p })
  }
  blocks.forEach((b, bi) => {
    if (b.t !== 'tbl') return add(blocks, bi)
    b.rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.blocks.forEach((_, pi) => add(c.blocks, pi, bi, ri, ci))))
  })
  return out
}

/** the paragraphs, or parts of them, of `blocks`, those of its tables too */
export const parasOf = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'p' ? b : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => parasOf(c.blocks))) : []))

/** every block of paragraph `pid` with its address */
export const partsAt = (blocks: Block[], pid: number): Part[] => partsIn(blocks, (x) => x === pid)

/**
 * An edit's paragraphs, whole, once it is made in `blocks`. A copy that receives the op replaces every part of its pids:
 * one part sent made the others go, the page break with them. The parts of those pids around the edited ones are added,
 * before and after.
 */
export function wholeParas(blocks: Block[], before: Paragraph[], next: Paragraph[]): { before: Paragraph[]; next: Paragraph[] } {
  if (!next.length || next[0].pid === undefined) return { before, next }
  const at = partsAt(blocks, next[0].pid).find((l) => l.p === next[0])
  if (!at) return { before, next }
  const list = at.list
  const end = at.index + next.length - 1
  if (next.some((p, i) => list[at.index + i] !== p)) return { before, next }
  const pids = new Set([...before, ...next].flatMap((p) => (p.pid !== undefined ? [p.pid] : [])))
  const ours = (b: Block | undefined) => b?.t === 'p' && b.pid !== undefined && pids.has(b.pid)
  let s = at.index
  let e = end
  while (s > 0 && ours(list[s - 1])) s--
  while (e < list.length - 1 && ours(list[e + 1])) e++
  if (s === at.index && e === end) return { before, next }
  return {
    before: [...(list.slice(s, at.index) as Paragraph[]), ...before, ...(list.slice(end + 1, e + 1) as Paragraph[])],
    next: list.slice(s, e + 1) as Paragraph[],
  }
}

/**
 * A change of top-level blocks, its paragraphs whole (see `wholeParas`): a copy that receives it finds them by pid, every
 * part of one, and a table put after the last part of a paragraph a page break cuts took the first part away there.
 * The parts of the paragraphs at its two ends that it left out are added, before and after.
 */
export function wholeBlocks(blocks: Block[], bi: number, before: Block[], next: Block[]): { bi: number; before: Block[]; next: Block[] } {
  const pidOf = (b: Block | undefined) => (b?.t === 'p' ? b.pid : undefined)
  const first = pidOf(next[0] ?? before[0])
  const last = pidOf(next[next.length - 1] ?? before[before.length - 1])
  let s = bi
  let e = bi + next.length
  while (first !== undefined && s > 0 && pidOf(blocks[s - 1]) === first) s--
  while (last !== undefined && e < blocks.length && pidOf(blocks[e]) === last) e++
  if (s === bi && e === bi + next.length) return { bi, before, next }
  return { bi: s, before: [...blocks.slice(s, bi), ...before, ...blocks.slice(bi + next.length, e)], next: blocks.slice(s, e) }
}
