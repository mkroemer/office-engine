/**
 * How a table looks: what its table style gives to each part of it (the whole table, bands, first and last row and
 * column, corners), what the table says itself (w:tblPr) and what each cell says (w:tcPr). The reader, the editor after
 * a command that moves cells, and the writer's reading back of paragraphs all go by the functions here, so that the
 * page shows what the saved file shows when it is opened again. ECMA-376 17.7.6.
 */
import type { CellBorders, CellOwn, Table, TableCell, TableLook, TableRegion, TableRow, TableSide } from './types'

/** the columns at most a table is worked out for: Word has 63, a crafted span more than this counts as this */
const MOST = 1000

/** where each cell starts in the grid: its row, its place in the row and its column (row spans occupy following rows) */
export function placeCells<C extends { colSpan: number; rowSpan: number }>(rows: { cells: C[]; before?: number }[], fn: (cell: C, ri: number, ci: number, g: number) => void) {
  /** per grid column, the row after the last that a merged cell covers */
  const until: number[] = []
  rows.forEach((row, ri) => {
    let g = row.before ?? 0
    row.cells.forEach((cell, ci) => {
      while (until[g] > ri) g++
      fn(cell, ri, ci, g)
      const span = Math.max(1, Math.min(cell.colSpan, MOST))
      if (cell.rowSpan > 1) for (let k = g; k < g + span; k++) until[k] = Math.max(until[k] ?? 0, ri + cell.rowSpan)
      g += span
    })
  })
}

/** the columns of the grid: those of w:tblGrid, more where a row reaches further */
export function columnsOf(cols: number, rows: { cells: { colSpan: number; rowSpan: number }[]; before?: number }[]): number {
  let n = cols
  placeCells(rows, (c, _ri, _ci, g) => (n = Math.max(n, g + Math.min(c.colSpan, MOST))))
  return n
}

/** a part of a table with a format of its own, and the rows and columns it covers */
type Part = [type: string, r0: number, r1: number, g0: number, g1: number]

/**
 * The parts of the table the cell at (ri, g) is in, each over those before it: bands, first and last column, first and
 * last row, corners. Bands count from the first row and column after the first one, where that is set apart.
 */
export function partsAt(look: TableLook, ri: number, g: number, span: number, rows: number, cols: number): Part[] {
  const { on } = look
  const out: Part[] = []
  const band = (i: number, first: boolean, size: number, names: [string, string], put: (name: string, from: number, to: number) => Part) => {
    const k = i - (first ? 1 : 0)
    if (k < 0) return
    const n = Math.floor(k / size)
    const from = n * size + (first ? 1 : 0)
    out.push(put(names[n % 2], from, from + size - 1))
  }
  const right = cols - 1
  const bottom = rows - 1
  if (on.vBand) band(g, on.firstCol, look.band[1], ['band1Vert', 'band2Vert'], (name, a, b) => [name, 0, bottom, a, Math.min(b, right)])
  if (on.hBand) band(ri, on.firstRow, look.band[0], ['band1Horz', 'band2Horz'], (name, a, b) => [name, a, Math.min(b, bottom), 0, right])
  const firstCol = on.firstCol && g === 0
  const lastCol = on.lastCol && cols > 0 && g + span >= cols
  const firstRow = on.firstRow && ri === 0
  const lastRow = on.lastRow && ri === bottom
  if (firstCol) out.push(['firstCol', 0, bottom, 0, 0])
  if (lastCol) out.push(['lastCol', 0, bottom, right, right])
  if (firstRow) out.push(['firstRow', 0, 0, 0, right])
  if (lastRow) out.push(['lastRow', bottom, bottom, 0, right])
  const corner = (name: string, row: boolean, col: boolean) => {
    if (row && col) out.push([name, ri, ri, g, g + span - 1])
  }
  corner('nwCell', firstRow, firstCol)
  corner('neCell', firstRow, lastCol)
  corner('swCell', lastRow, firstCol)
  corner('seCell', lastRow, lastCol)
  return out
}

const SIDES = [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']] as const
/** the lines of a cell that stands apart from the others: the table's outer ones are around the table (`tableFrame`) */
const INSIDE = { t: 'insideH', b: 'insideH', l: 'insideV', r: 'insideV' } as const
const OPPOSITE = { t: 'b', b: 't', l: 'r', r: 'l' } as const

/** what a cell is worked out from, and what comes out */
interface Worked {
  cell: TableCell
  ri: number
  g: number
  span: number
  rows: number
  borders: CellBorders
  /** for each side, which part of the style gave its line (0: the table's own lines, or none; -1: the cell or the table said it) */
  rank: Record<TableSide, number>
}

/** `over` put on `under`: what it says (`null` too: none) wins */
const put = <T extends object>(under: T, over: T | undefined): T => (over ? { ...under, ...over } : under)

/**
 * The lines around a table whose cells stand apart (they have lines of their own then), by the sides of the page as
 * `shownCell`; undefined: it has none of its own
 */
export function tableFrame(t: Table): CellBorders | undefined {
  const { look } = t
  if (!look?.gap) return undefined
  const of = { ...look.style.wholeTable?.borders, ...look.own.borders }
  const [r, l] = t.bidi ? [of.left, of.right] : [of.right, of.left]
  return { t: of.top ?? undefined, r: r ?? undefined, b: of.bottom ?? undefined, l: l ?? undefined }
}

/** whether a row is left out. One in which a merged cell begins that goes on below stays: what the cell holds stands there */
export const isHidden = (row: TableRow): boolean => !!row.hidden && !row.cells.some((c) => c.rowSpan > 1)

/** how many of the rows [from, to) are shown */
export function shownRows(t: Table, from: number, to: number): number {
  let n = 0
  for (let r = from; r < to; r++) if (!isHidden(t.rows[r])) n++
  return n
}

const shownTables = new WeakMap<Table, Table>()

/** the table without its hidden rows: as it is on the page (the same one for the same table) */
export function withoutHidden(t: Table): Table {
  if (!t.rows.some(isHidden)) return t
  const have = shownTables.get(t)
  if (have) return have
  const out: Table = {
    ...t,
    rows: t.rows.flatMap((row, ri) => (isHidden(row) ? [] : [row.cells.some((c) => c.rowSpan > 1) ? { ...row, cells: row.cells.map((c) => (c.rowSpan > 1 ? { ...c, rowSpan: shownRows(t, ri, Math.min(t.rows.length, ri + c.rowSpan)) } : c)) } : row])),
  }
  shownTables.set(t, out)
  return out
}

/**
 * The fill, the vertical alignment, the margins and the lines of every cell of `t`, worked out from its look and what each
 * cell says itself. A cell with nothing new stays the object it is, so does a table without any new cell.
 */
export function dressTable(t: Table): Table {
  const { look } = t
  if (!look) return t
  const rows = t.rows.length
  const cols = columnsOf(t.cols.length, t.rows)
  const all: Worked[] = []
  /** whether any part of the style draws lines: only then can two cells say different things of the line between them */
  let lined = false
  const out = new Map<TableCell, TableCell>()
  const dressed: { w: Worked; shd?: string; vAlign?: TableCell['vAlign']; pad: TableCell['pad'] }[] = []
  placeCells(t.rows, (cell, ri, _ci, g) => {
    const span = Math.max(1, Math.min(cell.colSpan, MOST))
    const down = Math.max(1, Math.min(cell.rowSpan, rows - ri))
    const own: CellOwn = cell.own ?? {}
    const w: Worked = { cell, ri, g, span, rows: down, borders: {}, rank: { t: 0, r: 0, b: 0, l: 0 } }
    let shd: string | null | undefined
    let vAlign: CellOwn['vAlign']
    let pad: TableRegion['mar'] = { top: 0, right: 5.4, bottom: 0, left: 5.4 }
    const parts: Part[] = [['wholeTable', 0, rows - 1, 0, cols - 1], ...partsAt(look, ri, g, span, rows, cols)]
    parts.forEach(([type, r0, r1, g0, g1], rank) => {
      const region = look.style[type]
      if (!region) return
      if (region.shd !== undefined) shd = region.shd
      if (region.vAlign) vAlign = region.vAlign
      pad = put(pad!, region.mar)
      if (!region.borders) return
      // (inside the part, the lines between its cells are its insideH and insideV)
      const edge = !rank && look.gap ? INSIDE : ({ t: ri <= r0 ? 'top' : 'insideH', b: ri + down - 1 >= r1 ? 'bottom' : 'insideH', l: g <= g0 ? 'left' : 'insideV', r: g + span - 1 >= g1 ? 'right' : 'insideV' } as const)
      for (const [s] of SIDES) {
        const line = region.borders[edge[s]]
        if (line === undefined) continue
        w.borders[s] = line
        w.rank[s] = rank
        if (rank) lined = true
      }
    })
    // the table's own lines and margins, over the style's
    const edge = look.gap ? INSIDE : ({ t: ri === 0 ? 'top' : 'insideH', b: ri + down >= rows ? 'bottom' : 'insideH', l: g === 0 ? 'left' : 'insideV', r: g + span >= cols ? 'right' : 'insideV' } as const)
    for (const [s] of SIDES) {
      const line = look.own.borders?.[edge[s]]
      if (line !== undefined) (w.borders[s] = line), (w.rank[s] = -1)
    }
    pad = put(put(pad!, look.own.mar), own.mar)
    // what the cell says itself
    for (const [s] of SIDES) {
      const line = own.borders?.[s]
      if (line !== undefined) (w.borders[s] = line), (w.rank[s] = -1)
    }
    if (own.shd !== undefined) shd = own.shd
    if (own.vAlign) vAlign = own.vAlign
    all.push(w)
    dressed.push({
      w,
      // (what the user set here is the cell's own)
      shd: cell.set?.shd ? cell.shd : (shd ?? undefined),
      vAlign: cell.set?.vAlign ? cell.vAlign : vAlign === 'top' ? undefined : vAlign,
      pad: [pad!.top!, pad!.right!, pad!.bottom!, pad!.left!],
    })
  })
  if (lined && !look.gap) shareLines(all, cols)
  for (const { w, shd, vAlign, pad } of dressed) {
    const { cell, borders } = w
    if (cell.shd === shd && cell.vAlign === vAlign && cell.pad?.every((v, i) => v === pad[i]) && SIDES.every(([s]) => cell.borders[s] === borders[s])) continue
    out.set(cell, { ...cell, shd, vAlign, pad, borders })
  }
  if (!out.size) return t
  return {
    ...t,
    rows: t.rows.map((row): TableRow => (row.cells.some((c) => out.has(c)) ? { ...row, cells: row.cells.map((c) => out.get(c) ?? c) } : row)),
  }
}

/**
 * Two cells side by side share a line. Where a part of the style gave one of them a line there, the other takes the
 * same: else the one drawn later would cover it (the line under a first row, by the table's lines of the row below).
 */
function shareLines(all: Worked[], cols: number) {
  /** the last cell at each column, in the order of the rows */
  const at: (Worked | undefined)[] = new Array(cols)
  const meet = (a: Worked, sa: TableSide, b: Worked) => {
    const sb = OPPOSITE[sa]
    const [ra, rb] = [a.rank[sa], b.rank[sb]]
    if (ra === rb || ra < 0 || rb < 0) return
    const [from, side, to, other] = ra > rb ? [a, sa, b, sb] : [b, sb, a, sa]
    // (no line is not one that wins: where one cell says nil, the other's line shows, ECMA-376 17.4.66)
    if (from.borders[side] === 'none') return
    to.borders[other] = from.borders[side]
    to.rank[other] = from.rank[side]
  }
  for (const w of all) {
    const left = w.g > 0 ? at[w.g - 1] : undefined
    if (left && left.g + left.span === w.g && left.ri + left.rows > w.ri) meet(left, 'r', w)
    for (let k = w.g; k < w.g + w.span; k++) {
      const up = at[k]
      if (up && up !== w && up.ri + up.rows === w.ri) meet(up, 'b', w)
      at[k] = w
    }
  }
}

/**
 * The lines and margins of a cell by the sides of the page. A right-to-left table is said as if it were not one and shown
 * mirrored: the left of a cell is on its right. Screen and PDF both take them from here.
 */
export function shownCell(t: Table, c: TableCell): Pick<TableCell, 'borders' | 'pad'> {
  if (!t.bidi) return c
  const [top, right, bottom, left] = c.pad
  return { borders: { t: c.borders.t, r: c.borders.l, b: c.borders.b, l: c.borders.r }, pad: [top, left, bottom, right] }
}

/** the side of the text a table is at; its indent (`indL`, of one with no `align`) is from that side */
export const tableSide = (t: Table): 'left' | 'center' | 'right' => (t.align === 'center' ? 'center' : (t.align === 'right') !== !!t.bidi ? 'right' : 'left')
