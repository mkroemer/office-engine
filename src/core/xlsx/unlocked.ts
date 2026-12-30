/**
 * The cells a protected sheet lets one type in: those whose format is not locked. A form is filled in with Tab, from one
 * of them to the next, so a view needs to know them all, also in rows it has not read.
 */
import { MAX_COL, MAX_ROWS } from './limits'
import type { UnlockedRows } from './types'
import { defaultStyle } from './structure'
import type { XfInfo } from './styles'
import type { SheetData } from './workbook'

type Cols = [number, number][]

const adjoin = (cols: Cols, a: number, b: number) => {
  const last = cols[cols.length - 1]
  if (last && last[1] === a - 1) last[1] = b
  else cols.push([a, b])
}

const same = (a: Cols, b: Cols) => a === b || (a.length === b.length && a.every(([x, y], i) => x === b[i][0] && y === b[i][1]))

/** the unlocked cells of a sheet: runs of rows that have the same ones, in order; a row in none has none */
export function unlockedCells(d: SheetData, xfs: readonly XfInfo[]): UnlockedRows[] {
  const locked = (style: number) => xfs[style]?.locked ?? true
  const out: UnlockedRows[] = []
  const add = (r0: number, r1: number, cols: Cols) => {
    const last = out[out.length - 1]
    if (!cols.length || r1 < r0) return
    if (last && last.r1 === r0 - 1 && same(last.cols, cols)) last.r1 = r1
    else out.push({ r0, r1, cols })
  }
  // the cells that are not there have the format of their column
  const plain: Cols = []
  let at = 0
  for (const ci of [...d.colInfo].sort((x, y) => x.min - y.min)) {
    const [a, b] = [Math.max(at, ci.min), Math.min(ci.max, MAX_COL - 1)]
    if (b < a) continue
    if (a > at && !locked(0)) adjoin(plain, at, a - 1)
    if (!locked(defaultStyle(d, -1, ci.x?.style))) adjoin(plain, a, b)
    at = b + 1
  }
  if (at < MAX_COL && !locked(0)) adjoin(plain, at, MAX_COL - 1)
  const all: Cols = [[0, MAX_COL - 1]]
  const none: Cols = []
  /** what row `r` has where no cell is there: its own format comes before the columns' */
  const blanks = (r: number): Cols => {
    const x = d.rowAttrs.size ? d.rowAttrs.get(r)?.x : undefined
    return x && (x.customFormat === '1' || x.customFormat === 'true') ? (locked(defaultStyle(d, r, undefined)) ? none : all) : plain
  }
  const rowOf = (r: number, row: unknown[]): Cols => {
    const rest = blanks(r)
    const cols: Cols = []
    let i = 0
    let from = 0
    /** the blank cells before column `to` */
    const upTo = (to: number) => {
      for (; i < rest.length && rest[i][0] < to; i++) {
        const [a, b] = [Math.max(rest[i][0], from), Math.min(rest[i][1], to - 1)]
        if (a <= b) adjoin(cols, a, b)
        if (rest[i][1] >= to) break
      }
    }
    for (let k = 0; k < row.length; k += 4) {
      const c = row[k] as number
      if (c > from && i < rest.length) upTo(c)
      if (!locked(row[k + 3] as number)) adjoin(cols, c, c)
      from = c + 1
    }
    if (from < MAX_COL) upTo(MAX_COL)
    return cols
  }
  let r = 0
  for (; r < d.rows.length; r++) add(r, r, d.rows[r] ? rowOf(r, d.rows[r]!) : blanks(r))
  // (rows past the last cell: those with a format of their own, and the others between and after them)
  for (const own of [...d.rowAttrs.keys()].filter((k) => k >= r).sort((a, b) => a - b)) {
    add(r, own - 1, plain)
    add(own, own, blanks(own))
    r = own + 1
  }
  add(r, MAX_ROWS - 1, plain)
  return out
}
