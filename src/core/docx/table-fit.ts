import type { XEl } from '../xml'
import type { Table, TableCell, TableFit } from './types'

/** a column too narrow for any text in it (pt): the narrowest the editor lets a column be dragged to */
const NARROW = 12
/** the widest a file can say a table or cell is (pt): Word's widest page */
const WIDEST = 1584
/** the width of the text where nothing says it (pt): a Letter page with margins of an inch */
export const TEXT_WIDTH = 468

/** a width as w:tblW and w:tcW say it: in pt, or a share of what is around it (1: all of it). Neither: left to Word */
export interface SaidWidth {
  pt?: number
  pct?: number
}

export function saidWidth(el: XEl | undefined): SaidWidth {
  const m = /^\s*(\d+(?:\.\d+)?)(%?)\s*$/.exec(el?.a.w ?? '')
  const n = m ? Number(m[1]) : 0
  if (!(n > 0)) return {}
  const type = el!.a.type ?? 'dxa'
  // ("50%", and 2500: fiftieths of a percent)
  if (m![2] || type === 'pct') {
    const pct = m![2] ? n / 100 : n / 5000
    return pct <= 2 ? { pct } : {}
  }
  return type === 'dxa' && n / 20 <= WIDEST ? { pt: n / 20 } : {}
}

/**
 * Whether the columns of a grid are placeholders in a table that is `said` wide: some programs write a grid of 100
 * twips a column, or of none, and leave the widths to Word, which makes the grid anew from the table and its cells.
 * (Many narrow columns are a grid when they add up to about the table.)
 */
export const noGrid = (cols: number[], said: number): boolean => said > 0 && cols.every((w) => !(w >= NARROW)) && said >= 2 * cols.reduce((a, b) => a + (b || 0), 0)

/**
 * The widths of a table whose grid holds only placeholders: the table's own (w:tblW), else what its cells add up to; a
 * column's is the widest cell in it alone, a cell over several shares the rest of its width among those that have none.
 * Undefined: the grid is one, or nothing says better. `blank`: columns a row leaves out (w:gridBefore, w:gridAfter), as
 * wide as it says of them; those no cell stands in and nothing speaks of stay as narrow as the grid has them. `room`: about how wide the text around the table is.
 */
export function tableFit(grid: number[], cells: { g: number; span: number; w: SaidWidth; blank?: boolean }[], table: SaidWidth, fixed: boolean, room: number): TableFit | undefined {
  if (grid.some((w) => w >= NARROW)) return undefined
  const n = cells.reduce((a, c) => Math.max(a, c.g + c.span), 0)
  // (a crafted span is no table)
  if (!n || n > 1000) return undefined
  // (shares and points do not add up: the cells' shares are taken where any has one)
  const kind = cells.some((c) => c.w.pct) ? 'pct' : 'pt'
  const cols = new Array<number>(n).fill(0)
  const over: { g: number; span: number; w: number }[] = []
  for (const { g, span, w } of cells) {
    const v = w[kind]
    if (!v) continue
    if (span === 1) cols[g] = Math.max(cols[g], v)
    else over.push({ g, span, w: v })
  }
  for (const { g, span, w } of over.sort((a, b) => a.span - b.span)) {
    const open: number[] = []
    let rest = w
    for (let k = g; k < g + span; k++) {
      if (cols[k]) rest -= cols[k]
      else open.push(k)
    }
    if (rest > 0) for (const k of open) cols[k] = rest / open.length
  }
  if (cells.some((c) => c.blank)) {
    const held = new Set(cells.flatMap((c) => (c.blank ? [] : Array.from({ length: c.span }, (_, k) => c.g + k))))
    for (let k = 0; k < n; k++) if (!cols[k] && !held.has(k)) cols[k] = Math.max(1, grid[k] ?? 0) / (kind === 'pct' ? room : 1)
  }
  const known = cols.reduce((a, b) => a + b, 0)
  const open = cols.filter((w) => !w).length
  if (open) {
    // the columns nothing speaks of share what the others leave of the table, else are as wide as those are
    const rest = (kind === 'pct' ? 1 : (table.pt ?? 0)) - known
    const each = rest > 0 ? rest / open : known / (n - open) || 1
    for (let k = 0; k < n; k++) cols[k] ||= each
  }
  const sum = cols.reduce((a, b) => a + b, 0)
  const total: SaidWidth = table.pt || table.pct ? table : known ? (kind === 'pct' ? { pct: Math.min(1, sum) } : { pt: Math.min(WIDEST, sum) }) : !fixed && grid.some((w) => w > 0) ? { pct: 1 } : {}
  if (!noGrid(grid, total.pt ?? (total.pct ?? 0) * room)) return undefined
  return { ...total, cols: cols.map((w) => w / sum) }
}

/** the widths (pt) of a table's columns where the text is `width` pt wide */
export function columnWidths(t: Table, width: number): number[] {
  const { fit } = t
  if (!fit) return t.cols
  const total = fit.pt ?? (fit.pct ?? 1) * width
  return fit.cols.map((c) => +(c * total).toFixed(2))
}

/**
 * The width (pt) a cell gives its content: the columns of the grid it spans (from column `g`, `span` of them), less its
 * margins. (A line of its border stands in the margin.) `cols`: the table's columns where the text is, see `columnWidths`.
 */
export const cellRoom = (cols: number[], g: number, span: number, pad: TableCell['pad']): number =>
  Math.max(1, cols.slice(g, g + Math.max(1, span)).reduce((a, b) => a + b, 0) - (pad?.[1] ?? 0) - (pad?.[3] ?? 0))
