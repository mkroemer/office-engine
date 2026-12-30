/** Tab in a protected sheet: from one cell that can be typed in to the next, as a form is filled in. */
import { MAX_ROWS } from '../../core/xlsx/limits'
import type { Merge, UnlockedRows } from '../../core/xlsx/types'
import type { Axis } from './axis'

/** the index of the first run of rows that ends at row `r` or after */
function runAt(list: readonly UnlockedRows[], r: number): number {
  let lo = 0
  let hi = list.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (list[mid].r1 < r) lo = mid + 1
    else hi = mid
  }
  return lo
}

export function isUnlocked(list: readonly UnlockedRows[], r: number, c: number): boolean {
  const run = list[runAt(list, r)]
  return !!run && run.r0 <= r && run.cols.some(([a, b]) => a <= c && c <= b)
}

export interface Form {
  unlocked?: UnlockedRows[]
  merges: readonly Merge[]
  rowAxis: Pick<Axis, 'size' | 'count'>
  colAxis: Pick<Axis, 'size' | 'count'>
  /** the rows and columns that have cells */
  rows: number
  cols: number
}

/**
 * The unlocked cell after `at` (`back`: before it), along the rows, the first one after the last. Hidden cells and those
 * under a merged one are passed over. Undefined: the sheet is not protected, or no other cell is unlocked.
 */
export function nextUnlocked(s: Form, at: { r: number; c: number }, back: boolean): { r: number; c: number } | undefined {
  const list = s.unlocked
  if (!list?.length) return undefined
  // Rows with a format of their own may be unlocked below the last cell. A run that goes to the end of the sheet is of
  // whole columns: going back starts from the last cell there is, not from there.
  const own = list.at(list.at(-1)!.r1 < MAX_ROWS - 1 ? -1 : -2)?.r1 ?? 0
  const lastR = back ? Math.max(s.rows - 1, at.r, own) : Math.max(s.rowAxis.count - 1, own)
  const lastC = back ? Math.max(s.cols - 1, at.c) : s.colAxis.count - 1
  /** the first cell of row `r` that will do, after `from` (before it, going back); true: another row like it may have one */
  const inRow = (r: number, cols: UnlockedRows['cols'], from: number): number | boolean => {
    let covers: Merge[] | undefined
    const fits = (c: number) => {
      if (!s.colAxis.size(c)) return false
      covers ??= s.merges.filter((m) => m.r0 <= r && r <= m.r1)
      return !covers.some((m) => m.c0 <= c && c <= m.c1 && (m.r0 !== r || m.c0 !== c))
    }
    if (!back) {
      for (const [a, b] of cols) for (let c = Math.max(a, from + 1); c <= Math.min(b, lastC); c++) if (fits(c)) return c
    } else for (let i = cols.length - 1; i >= 0; i--) for (let c = Math.min(cols[i][1], from - 1, lastC); c >= cols[i][0]; c--) if (fits(c)) return c
    return !!covers
  }
  /** the next row that other merged cells lie on than on row `r` */
  const past = (r: number): number => {
    let to = back ? -1 : Infinity
    for (const m of s.merges) for (const x of back ? [m.r1, m.r0, m.r0 - 1] : [m.r0, m.r0 + 1, m.r1 + 1]) if (back ? x < r && x > to : x > r && x < to) to = x
    return to
  }
  const start = Math.min(runAt(list, at.r), back ? list.length - 1 : list.length)
  // the runs once around: the one `at` is in comes first and last
  for (let n = 0; n <= list.length; n++) {
    const i = back ? start - n : start + n
    const run = list[((i % list.length) + list.length) % list.length]
    const around = back ? i < 0 : i >= list.length
    const step = back ? -1 : 1
    // (rows of the first pass: from the one of `at` on; of the second: up to it)
    let r = back ? Math.min(run.r1, around ? lastR : at.r) : Math.max(run.r0, around ? 0 : at.r)
    const end = back ? Math.max(run.r0, around ? at.r : 0) : Math.min(run.r1, around ? at.r : lastR)
    while (back ? r >= end : r <= end) {
      const part = r === at.r && !around
      const c = s.rowAxis.size(r) ? inRow(r, run.cols, part ? at.c : back ? Infinity : -1) : undefined
      if (typeof c === 'number') return r === at.r && c === at.c ? undefined : { r, c }
      // (a row without one: nor have those after it with the same merged cells, nor any of these rows when its columns are hidden)
      if (c === false && !part) break
      r = c === undefined || part ? r + step : past(r)
    }
  }
  return undefined
}
