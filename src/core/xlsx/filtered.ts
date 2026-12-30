/**
 * Which cells of a selection a command works on, where a filter hides rows: the sheet's own, or that of a table on it.
 * It works on the rows shown and leaves the others as they are. A row hidden within the range of a filter counts as
 * hidden by it, also one hidden by hand; elsewhere rows hidden by hand are worked on like any other (a sort apart). A
 * row is hidden across the sheet, so it counts for every column of a selection, beside the list too. The one rule for
 * the editor, the view and `SUBTOTAL`.
 */
import type { Merge, Range } from './types'
import { MAX_ROWS } from './workbook'

/** rows as runs [first, last], in order and apart */
export type RowRuns = [number, number][]

/** whether one of the `filters` has row `r` hidden; `hidden`: the row is */
export const filteredRow = (filters: readonly Merge[], r: number, hidden: boolean): boolean => hidden && filters.some((f) => r > f.r0 && r <= f.r1)

/**
 * Of several filtered lists, the one a block from row `r` in the columns `c0..c1` goes through: the one it starts in,
 * else one on that row it reaches into, else one beside it there; else the next one down, in its columns first. Of two
 * alike the one that ends first. None: all of them end above it.
 */
export function listFor(filters: readonly Merge[], r: number, c0: number, c1: number): Merge | undefined {
  const rank = (f: Merge) => {
    const meets = c1 >= f.c0 && c0 <= f.c1
    if (r >= f.r0) return meets ? (c0 >= f.c0 ? 0 : 1) : 2
    return meets ? 3 : 4
  }
  return filters.filter((f) => f.r1 >= r).sort((a, b) => rank(a) - rank(b) || (rank(a) > 2 ? a.r0 - b.r0 : 0) || a.r1 - b.r1 || a.c0 - b.c0)[0]
}

/** the runs of the rows given (in any order) */
export function runsOf(rows: number[]): RowRuns {
  const out: RowRuns = []
  for (const r of rows.sort((a, b) => a - b)) {
    const last = out[out.length - 1]
    if (last && last[1] === r - 1) last[1] = r
    else out.push([r, r])
  }
  return out
}

/** whether `x` is runs of rows of a sheet (one from a peer or a host is checked before it is used: rows past a sheet's last would be walked one by one). `rows`: the sheet's `rowLimit` (`MAX_TEXT_ROWS` where the sheet is not known) */
export function isRuns(x: unknown, rows = MAX_ROWS): x is RowRuns {
  let at = -1
  return Array.isArray(x) && x.every((r) => Array.isArray(r) && r.length === 2 && Number.isInteger(r[0]) && Number.isInteger(r[1]) && r[0] > at && r[1] >= r[0] && r[1] < rows && ((at = r[1]), true))
}

export function inRuns(runs: RowRuns, r: number): boolean {
  let lo = 0
  let hi = runs.length - 1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (runs[mid][1] < r) lo = mid + 1
    else if (runs[mid][0] > r) hi = mid - 1
    else return true
  }
  return false
}

/** `range` less the rows of `skip`: the blocks of rows left, top to bottom */
export function rowsLeft(range: Range, skip: RowRuns): Range[] {
  const out: Range[] = []
  let from = range.r0
  for (const [a, b] of skip) {
    if (b < from || a > range.r1) continue
    if (a > from) out.push({ ...range, r0: from, r1: a - 1 })
    from = b + 1
  }
  if (from <= range.r1) out.push({ ...range, r0: from })
  return out
}

/** the first `n` rows from `from` on that are not in `skip`: where the rows of a block pasted there go */
export function rowsFrom(from: number, n: number, skip: RowRuns): number[] {
  const out: number[] = []
  for (let r = from, k = 0; out.length < n; r++) {
    while (k < skip.length && skip[k][1] < r) k++
    if (k < skip.length && skip[k][0] <= r) r = skip[k][1]
    else out.push(r)
  }
  return out
}
