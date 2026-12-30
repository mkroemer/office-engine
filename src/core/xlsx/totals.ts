/**
 * Where the functions menu (`Alt+=`) writes, and what each formula covers. The worker answers it: the view holds only
 * the rows that were scrolled to, and took the others for empty ones.
 */
import { filteredRow } from './filtered'
import type { Range } from './types'
import { MAX_COL, MAX_ROWS, T_EMPTY, T_NUM, T_STR, type SheetData } from './workbook'

/** a formula to write at (`r`, `c`) over the cells `of` */
export interface TotalAt {
  r: number
  c: number
  of: Range
}

/** rows read at a time from a file that is not in memory */
const STEP = 2000

/**
 * One cell (or one merged cell) selected: a formula there over the numbers right above it, else over those right to its
 * left.
 *
 * Several: a formula for each column that has numbers, over its selected rows, in the first row after the last filled
 * one where all of them find an empty cell. That row may be one selected (the empty one at the end, left for the
 * totals); rows hidden by the filters of `lists` are passed over. The column selected after the last that has
 * numbers takes the totals of the rows that have some, where those are empty in it (not when whole rows or columns are
 * selected: `whole`). Of cells in one row, one formula at their end.
 *
 * Empty: there is nothing to add up, or no room.
 */
export async function totalsFor(d: SheetData, range: Range, whole: boolean, lists: Range[], ensure: (r0: number, r1: number) => Promise<void>): Promise<TotalAt[]> {
  /** the kind of what a cell holds; undefined: nothing */
  const kind = (r: number, c: number): number | undefined => {
    const row = d.rows[r]
    for (let k = 0; row && k < row.length; k += 4) {
      if (row[k] !== c) continue
      const t = row[k + 1] as number
      return (t === T_EMPTY || (t === T_STR && row[k + 2] === '')) && !d.formulas.has(r * MAX_COL + c) ? undefined : t
    }
    return undefined
  }
  const free = (r: number, c: number) => kind(r, c) === undefined && !d.merges.some((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1)
  const { r0, c0 } = range

  if ((r0 === range.r1 && c0 === range.c1) || d.merges.some((m) => m.r0 === r0 && m.c0 === c0 && m.r1 === range.r1 && m.c1 === range.c1)) {
    let a = r0
    for (let read = r0; a > 0; a--) {
      if (a - 1 < read) await ensure((read = Math.max(0, a - STEP)), a - 1)
      if (kind(a - 1, c0) !== T_NUM) break
    }
    if (a < r0) return [{ r: r0, c: c0, of: { r0: a, c0, r1: r0 - 1, c1: c0 } }]
    await ensure(r0, r0)
    let b = c0
    while (b > 0 && kind(r0, b - 1) === T_NUM) b--
    return b < c0 ? [{ r: r0, c: c0, of: { r0, c0: b, r1: r0, c1: c0 - 1 } }] : []
  }

  const last = Math.min(MAX_ROWS - 1, Math.max(d.maxRow, d.rows.length - 1))
  const nums = new Set<number>()
  const filled = new Set<number>()
  /** the last filled row, and the rows that have numbers */
  let r1 = -1
  const numRows: number[] = []
  let c1 = -1
  for (let at = r0; at <= Math.min(range.r1, last); at += STEP) {
    const end = Math.min(range.r1, last, at + STEP - 1)
    await ensure(at, end)
    for (let r = at; r <= end; r++) {
      const row = d.rows[r]
      let any = false
      for (let k = 0; row && k < row.length; k += 4) {
        const c = row[k] as number
        if (c < c0 || c > range.c1 || kind(r, c) === undefined) continue
        r1 = r
        filled.add(c)
        if (c > c1) c1 = c
        if (row[k + 1] !== T_NUM) continue
        any = true
        nums.add(c)
      }
      if (any) numRows.push(r)
    }
  }
  if (!filled.size) return []
  if (r0 === range.r1) {
    let c = c1 + 1
    while (c < MAX_COL && !free(r0, c)) c++
    return c < MAX_COL ? [{ r: r0, c, of: { r0, c0, r1: r0, c1 } }] : []
  }
  const end = Math.max(...nums, -1)
  const across = !whole && nums.size > 0 && range.c1 > end && numRows.every((k) => free(k, end + 1))
  const under = [...(nums.size ? nums : filled), ...(across ? [end + 1] : [])].sort((a, b) => a - b)
  let r = r1 + 1
  for (let read = r1; r < MAX_ROWS; r++) {
    if (r > read && r <= last) await ensure(r, (read = Math.min(last, r + STEP)))
    if (!filteredRow(lists, r, d.rowHidden(r)) && under.every((c) => free(r, c))) break
  }
  if (r >= MAX_ROWS) return []
  return [
    ...(across ? numRows.map((k) => ({ r: k, c: end + 1, of: { r0: k, c0, r1: k, c1: end } })) : []),
    ...under.map((c) => ({ r, c, of: { r0, c0: c, r1, c1: c } })),
  ]
}
