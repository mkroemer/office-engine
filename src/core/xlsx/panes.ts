/** The frozen panes of a sheet: read from its view, compared, moved along with rows and columns. */
import { colIndex } from './formula/refs'
import { MAX_COL, MAX_ROWS, ooxmlInt } from './limits'
import type { FrozenPanes } from './types'

/** panes as `rows`, `cols`, and `top` and `left` where these say something: below what is frozen, and not the first */
export function panesOf(rows: number, cols: number, top = 0, left = 0): FrozenPanes {
  if (rows <= top) rows = top = 0
  if (cols <= left) cols = left = 0
  return { rows, cols, ...(top ? { top } : {}), ...(left ? { left } : {}) }
}

export const samePanes = (a: FrozenPanes, b: FrozenPanes): boolean =>
  a.rows === b.rows && a.cols === b.cols && (a.top ?? 0) === (b.top ?? 0) && (a.left ?? 0) === (b.left ?? 0)

/**
 * The panes a `<sheetView>` freezes: `ySplit` rows are seen, from the row of the view's `topLeftCell` on (18.3.1.66).
 * Along an axis that is not frozen that cell says only where the view is scrolled to.
 */
export function panesRead(ySplit: string | undefined, xSplit: string | undefined, topLeft: string | undefined): FrozenPanes {
  const [rows, cols] = [ooxmlInt(ySplit, 0, MAX_ROWS - 1) ?? 0, ooxmlInt(xSplit, 0, MAX_COL - 1) ?? 0]
  const at = /^\$?([A-Z]{1,3})\$?(\d{1,7})$/i.exec(topLeft?.trim() ?? '')
  const top = rows && at ? (ooxmlInt(at[2], 1, MAX_ROWS) ?? 1) - 1 : 0
  const left = cols && at ? Math.min(colIndex(at[1]), MAX_COL - 1) : 0
  return panesOf(Math.min(MAX_ROWS - 1, top + rows), Math.min(MAX_COL - 1, left + cols), top, left)
}

/** the frozen panes after rows / columns moved */
export function shiftPanes(f: FrozenPanes, axis: 'row' | 'col', at: number, delta: number): FrozenPanes {
  const by = (n = 0) => (n > at ? Math.max(0, n + (delta > 0 ? delta : Math.max(delta, at - n))) : n)
  return axis === 'row' ? panesOf(by(f.rows), f.cols, by(f.top), f.left) : panesOf(f.rows, by(f.cols), f.top, by(f.left))
}
