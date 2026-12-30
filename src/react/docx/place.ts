import type { Block } from '../../core/docx/types'
import { runsText, type RRun } from '../edit/rich'

/**
 * Where a reader is in a document, for the document built again from its edited source: the block at the top of the
 * view, found again by what the blocks read, whatever was typed or removed before it.
 */
export interface Place {
  /** what each block of the document read (see `readsAs`) */
  sigs: string[]
  /** the block at the top, and the paragraph of it (a table's: its cell) */
  bi: number
  sub: string
  /** how far into the block (px at zoom 1): the top of its part on a later page */
  line: number
  /** how far below the top of the view that is */
  dy: number
  left: number
}

/** what a block reads, to know it again in another build of the document */
export const readsAs = (b: Block): string =>
  b.t === 'p' ? runsText(b.runs as RRun[]) : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map(readsAs).join('\r')).join('\t')).join('\n') : b.t

/** how many blocks in a row tell one of several that read the same from the others */
const CONTEXT = 4

/**
 * The index in `now` of the block that was at `at` in `was`. Before the first change it is where it was, after the last
 * one as far from the end; between two, the nearest that reads the same with most of what follows it, else the same
 * index (the block being typed in).
 */
export function sameBlock(was: readonly string[], at: number, now: readonly string[]): number {
  const n = was.length
  const m = now.length
  let head = 0
  while (head < n && head < m && was[head] === now[head]) head++
  if (at < head) return at
  let tail = 0
  while (tail < n - head && tail < m - head && was[n - 1 - tail] === now[m - 1 - tail]) tail++
  if (at >= n - tail) return at - n + m
  let best = -1
  let most = 0
  for (let j = head; j < m - tail; j++) {
    if (now[j] !== was[at]) continue
    let alike = 1
    while (alike < CONTEXT && at + alike < n && was[at + alike] === now[j + alike]) alike++
    if (alike > most || (alike === most && Math.abs(j - at) < Math.abs(best - at))) [best, most] = [j, alike]
  }
  return best >= 0 ? best : Math.max(0, Math.min(at, m - 1))
}
