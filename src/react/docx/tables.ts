import type { Block, Paragraph, Table, TableCell, TableRow } from '../../core/docx/types'
import { normalize, plen, rebaseRuns, runsText, sliceRuns, textDiff, type RRun } from '../edit/rich'

export interface GridCell {
  ri: number
  ci: number
  g: number
  cell: TableCell
}

/** Grid positions of every cell (row spans occupy following rows). */
export function gridOf(t: Table): { cells: GridCell[]; nCols: number; at: (ri: number, g: number) => GridCell | undefined } {
  const occ: boolean[][] = []
  const cells: GridCell[] = []
  t.rows.forEach((row, ri) => {
    let g = 0
    row.cells.forEach((cell, ci) => {
      while (occ[ri]?.[g]) g++
      for (let r = ri; r < ri + Math.max(1, cell.rowSpan); r++) for (let k = g; k < g + Math.max(1, cell.colSpan); k++) (occ[r] ??= [])[k] = true
      cells.push({ ri, ci, g, cell })
      g += Math.max(1, cell.colSpan)
    })
  })
  const nCols = Math.max(t.cols.length, ...cells.map((c) => c.g + c.cell.colSpan))
  const at = (ri: number, g: number) => cells.find((c) => ri >= c.ri && ri < c.ri + c.cell.rowSpan && g >= c.g && g < c.g + c.cell.colSpan)
  return { cells, nCols, at }
}

export type NewPara = (template: TableCell) => Paragraph

function blankCell(tpl: TableCell, mk: NewPara, colSpan = 1): TableCell {
  return { ...tpl, blocks: [mk(tpl)], colSpan, rowSpan: 1 }
}

function scaleCols(cols: number[], total: number): number[] {
  const sum = cols.reduce((a, b) => a + b, 0) || 1
  return cols.map((w) => +((w * total) / sum).toFixed(2))
}

export function insertRow(t: Table, ri: number, below: boolean, mk: NewPara): Table {
  const { cells, nCols, at } = gridOf(t)
  const target = below ? ri + 1 : ri
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  const newCells: TableCell[] = []
  for (let g = 0; g < nCols; ) {
    const above = at(below ? ri : ri, g)
    if (!above) {
      g++
      continue
    }
    const spansInto = above.ri < target && above.ri + above.cell.rowSpan > target
    if (spansInto) {
      const r = rows[above.ri]
      r.cells[above.ci] = { ...r.cells[above.ci], rowSpan: r.cells[above.ci].rowSpan + 1 }
    } else newCells.push(blankCell(above.cell, mk, above.cell.colSpan))
    g += above.cell.colSpan
  }
  void cells
  const tplRow = t.rows[ri]
  const row: TableRow = { ...tplRow, cells: newCells }
  rows.splice(target, 0, row)
  return { ...t, rows }
}

export function deleteRow(t: Table, ri: number): Table | null {
  if (t.rows.length <= 1) return null
  const { cells } = gridOf(t)
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  // (no further than the table's last row: a span an older editor, or a collaborator's, left may pass it)
  const spanOf = (c: GridCell) => Math.min(c.cell.rowSpan, t.rows.length - c.ri)
  for (const c of cells) {
    if (c.ri < ri && c.ri + spanOf(c) > ri) rows[c.ri].cells[c.ci] = { ...rows[c.ri].cells[c.ci], rowSpan: spanOf(c) - 1 }
  }
  // a merged cell that starts in the row goes on in the next one (alone there when one row of it is left): else that row loses its column
  const next = ri + 1
  const starts = cells.filter((c) => c.ri === ri && spanOf(c) > 1).sort((a, b) => b.g - a.g)
  for (const c of starts) {
    const before = cells.filter((x) => x.ri === next && x.g < c.g).length
    rows[next].cells.splice(before, 0, { ...c.cell, rowSpan: spanOf(c) - 1 })
  }
  rows.splice(ri, 1)
  return { ...t, rows }
}

export function insertCol(t: Table, g0: number, right: boolean, mk: NewPara): Table {
  const { cells, nCols, at } = gridOf(t)
  const g = right ? g0 + 1 : g0
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  const total = t.cols.reduce((a, b) => a + b, 0)
  t.rows.forEach((_, ri) => {
    const rowCells = cells.filter((c) => c.ri === ri)
    const crossing = cells.find((c) => c.ri <= ri && ri < c.ri + c.cell.rowSpan && c.g < g && c.g + c.cell.colSpan > g)
    if (crossing) {
      if (crossing.ri === ri) rows[ri].cells[crossing.ci] = { ...rows[ri].cells[crossing.ci], colSpan: crossing.cell.colSpan + 1 }
      return
    }
    const before = rowCells.filter((c) => c.g < g).length
    // (a row that merged cells from above cover whole has none of its own: made from the one beside the new column, or
    // the column would have a hole in that row)
    const tpl = (rowCells[Math.max(0, before - 1)] ?? at(ri, g - 1) ?? at(ri, g))?.cell
    if (tpl) rows[ri].cells.splice(before, 0, blankCell(tpl, mk))
  })
  const cols = [...(t.cols.length ? t.cols : new Array(nCols).fill(total / Math.max(1, nCols)))]
  cols.splice(g, 0, cols[Math.min(g0, cols.length - 1)] ?? 72)
  return { ...t, rows, cols: total ? scaleCols(cols, total) : cols }
}

export function deleteCol(t: Table, g: number): Table | null {
  const { cells, nCols } = gridOf(t)
  if (nCols <= 1) return null
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  const remove = new Set<string>()
  for (const c of cells) {
    if (g < c.g || g >= c.g + c.cell.colSpan) continue
    if (c.cell.colSpan > 1) rows[c.ri].cells[c.ci] = { ...rows[c.ri].cells[c.ci], colSpan: c.cell.colSpan - 1 }
    else remove.add(`${c.ri}:${c.ci}`)
  }
  rows.forEach((r, ri) => (r.cells = r.cells.filter((_, ci) => !remove.has(`${ri}:${ci}`))))
  // a row left without cells of its own goes: the merged cells over it cover that much less, else they would reach into
  // the rows after it, or past the last one
  rows.forEach((r, ri) => {
    r.cells = r.cells.map((c) => {
      const rowSpan = rows.slice(ri, ri + c.rowSpan).filter((x) => x.cells.length).length
      return rowSpan === c.rowSpan ? c : { ...c, rowSpan }
    })
  })
  const left = rows.filter((r) => r.cells.length)
  // (short rows: no cell stood in another column)
  if (!left.length) return null
  const total = t.cols.reduce((a, b) => a + b, 0)
  const cols = [...t.cols]
  cols.splice(g, 1)
  return { ...t, rows: left, cols: total && cols.length ? scaleCols(cols, total) : cols }
}

/** whether two top-level blocks are the same one: a paragraph by its id, a table by its id or its body item, a section break by the paragraph of the file that has it */
export function sameBlock(a: Block, b: Block): boolean {
  if (a.t === 'p') return b.t === 'p' && a.pid !== undefined && a.pid === b.pid
  if (a.t === 'tbl') return b.t === 'tbl' && ((a.tid !== undefined && a.tid === b.tid) || (a.item !== undefined && a.item === b.item))
  return b.t === 'sect' && a.from !== undefined && a.from === b.from
}

/** the ids `sameBlock` goes by: two blocks are the same one when they have one in common */
export function idsOf(b: Block): string[] {
  if (b.t === 'p') return b.pid === undefined ? [] : ['p' + b.pid]
  if (b.t === 'tbl') return [...(b.tid === undefined ? [] : ['t' + b.tid]), ...(b.item === undefined ? [] : ['i' + b.item])]
  return b.from === undefined ? [] : ['s' + b.from]
}

/**
 * `next`, to take the place of `body[bi, bi + count)`, without the blocks the body already holds elsewhere: a table, or a
 * paragraph none of whose parts is in that range. An undo, a redo or a collaborator's table edit brings back blocks it
 * saw taken away; when another edit kept them meanwhile (a collaborator's table put between them), they would be there
 * twice: two tables in the editor and one in the file. Nor one block of `next` two times: of a paragraph a page break cut
 * in two when the step saw it, and that is whole by now, it holds the whole one for each part.
 */
export function notElsewhere(body: Block[], bi: number, count: number, next: Block[]): Block[] {
  const range = body.slice(bi, bi + count)
  const outside = [...body.slice(0, bi), ...body.slice(bi + count)]
  return next.filter((b, i) => next.indexOf(b) === i && (!outside.some((x) => sameBlock(x, b)) || (b.t === 'p' && range.some((x) => sameBlock(x, b)))))
}

/** the text of paragraphs, or of the parts of one a page break cuts, one after the other */
export const linesOf = (ps: Block[]) => ps.map((p) => (p.t === 'p' ? runsText(p.runs as RRun[]) : '')).join('\n')

/**
 * The blocks of `list`, which take the place of `now`: a step taken back, or made again, that had put `put` there. A
 * paragraph the step kept stays as it is now. One it wrote becomes what `list` has, with what was changed in it since
 * (`same`: nothing) where that can be told apart, else it stays too. A paragraph a page break cuts is one paragraph,
 * whichever side has it cut.
 *
 * A step moves text from one paragraph to another (a join, a split). Where one that text goes to stays as it is, or is
 * `held` elsewhere in the document, those the text comes from stay as well: it may be there twice, but it is not lost.
 * (One held that the step had taken away is there because another edit kept it, with its text.)
 *
 * What the text of a paragraph reads like does not say whose it is. `others` knows of the other editors' edits since the
 * step: whether one `gave` a paragraph back with this very text (it is there already), and, where one made its text out
 * of that of others (a join), the `origin` of each character: where it was in the text the step put there, -1 for one of
 * theirs. Theirs stay, those of the step go. Null: that can't be told, the paragraph stays as it is.
 *
 * A paragraph of the step's own goes. What others put in it since stays: in the paragraph the step had split it off, else
 * in what is left of it.
 */
export function putBack(list: Block[], put: Block[], now: Block[], same: (was: Block, now: Block) => boolean, held: Block[] = [], others?: { gave(pid: number, text: string): boolean; origin(pid: number, put: string, now: string): number[] | null | undefined }): Block[] {
  const byPid = (blocks: Block[]) => {
    const out = new Map<number, Paragraph[]>()
    for (const b of blocks) if (b.t === 'p' && b.pid !== undefined) out.set(b.pid, [...(out.get(b.pid) ?? []), b])
    return out
  }
  const [cur, was, had, away] = [now, put, list, held].map(byPid)
  const text = (parts: Paragraph[] = []) => linesOf(parts)
  const gets = (pid: number, to: Paragraph[]) => !!textDiff(text(was.get(pid)), text(to))?.ins
  const out = new Map<number, Paragraph[]>()
  let short = [...away].some(([pid, parts]) => was.has(pid) && gets(pid, parts))
  const origins = new Map([...cur].map(([pid, parts]) => {
    const [w, now] = [text(was.get(pid)), text(parts)]
    const from = w && w !== now ? others?.origin(pid, w, now) : undefined
    // (nor where a page break cuts it)
    return [pid, from && from.some((i) => i < 0) && parts.length + was.get(pid)!.length > 2 ? null : from] as const
  }))
  // others took all the paragraphs away that go, which the text it moves comes from
  const goes = [...was.keys()].filter((pid) => !had.has(pid))
  const taken = goes.length > 0 && !goes.some((pid) => cur.has(pid))
  // the paragraphs that go and have been given text since
  const left = new Map([...cur].filter(([pid, parts]) => !had.has(pid) && was.has(pid) && !!text(parts) && (origins.get(pid)?.some((i) => i < 0) ?? (origins.get(pid) === null || !!textDiff(text(was.get(pid)), text(parts))?.ins))))
  for (const [pid, parts] of cur) {
    const [w, to] = [was.get(pid), had.get(pid)]
    if (!to) continue
    const half = w && left.size === 1 ? [...left][0] : undefined
    if (half && parts.length + to.length + half[1].length === 3 && text(was.get(half[0])) && text(to) === text(w) + text(was.get(half[0]))) {
      out.set(pid, [{ ...parts[0], runs: normalize([...parts[0].runs, ...half[1][0].runs] as RRun[]) as Paragraph['runs'], orig: to[0].orig, edited: true }])
      left.clear()
      continue
    }
    const changed = w && (w.length !== to.length || w.some((p, i) => p !== to[i])) && !others?.gave(pid, text(to))
    const back = !changed ? parts : w.length === parts.length && w.every((p, i) => same(p, parts[i])) ? to : origins.get(pid) === null ? undefined : withChange(parts, w, to, origins.get(pid) ?? undefined, taken)
    out.set(pid, back ?? parts)
    if (!back && gets(pid, to)) short = true
  }
  if (short) {
    if ([...cur].some(([pid, parts]) => !had.has(pid) && text(parts))) return now
    for (const [pid, parts] of cur) if (had.has(pid) && textDiff(text(was.get(pid)), text(had.get(pid)))?.del) out.set(pid, parts)
  }
  const next = list.flatMap((b) => {
    const parts = b.t === 'p' && b.pid !== undefined ? out.get(b.pid) : undefined
    return !parts ? [b] : b === had.get((b as Paragraph).pid!)![0] ? parts : []
  })
  for (const [pid, parts] of left) {
    const w = was.get(pid)!
    const from = origins.get(pid)
    const r = from ? { runs: pick(parts[0].runs as RRun[], (i) => from[i] < 0) } : text(w) && from !== null && parts.length + w.length === 2 ? rebaseRuns(parts[0].runs as RRun[], w[0].runs as RRun[], []) : null
    if (r && !r.runs.length) continue
    // after the block it follows now
    let at = 0
    for (let i = now.indexOf(parts[0]) - 1; i >= 0 && !at; i--) at = next.map((b) => b === now[i] || sameBlock(b, now[i])).lastIndexOf(true) + 1
    next.splice(at, 0, ...(r ? [{ ...parts[0], runs: r.runs as Paragraph['runs'], edited: true }] : parts))
  }
  return next
}

/** the content of `runs` at the places `keep` says */
function pick(runs: RRun[], keep: (i: number) => boolean): RRun[] {
  const out: RRun[] = []
  const n = plen(runs)
  for (let a = 0; a < n; a++) {
    if (!keep(a)) continue
    let b = a + 1
    while (b < n && keep(b)) b++
    out.push(...sliceRuns(runs, a, b))
    a = b
  }
  return normalize(out)
}

/**
 * paragraph `to`, which a step takes back from `put`, with the change made to `put` since (it is `now`); nothing: the two
 * are of the same text. (That `now` has the characters of `to` in it says nothing: someone may have typed the same.)
 * `from`: where each character of `now` was in `put` (see `putBack`), when that is known. `taken`: others have deleted
 * the text the step moves here, it is not put in again.
 */
function withChange(now: Paragraph[], put: Paragraph[], to: Paragraph[], from?: number[], taken = false): Paragraph[] | undefined {
  if (linesOf(to) === linesOf(put)) return now
  const last = now[now.length - 1]
  // the step left it empty: what was put in since comes before what it had
  if (!linesOf(put)) return [...now.slice(0, -1), { ...to[0], pb: last.pb, runs: normalize([...last.runs, ...to[0].runs] as RRun[]) as Paragraph['runs'], edited: true }, ...to.slice(1)]
  if (from) {
    const d = textDiff(linesOf(put), linesOf(to))
    // (not where a page break cuts it)
    if (!d || now.length + put.length + to.length > 3) return undefined
    // what the step put in place of what `to` has goes, wherever theirs is in it; `to`'s goes where it began
    const next = from.findIndex((i) => i >= d.at)
    const at = next < 0 ? from.reduce((n, i, k) => (i >= 0 ? k + 1 : n), 0) : next
    const own = (k: number) => from[k] >= d.at && from[k] < d.at + d.del
    const more = taken ? [] : sliceRuns(to[0].runs as RRun[], d.at, d.at + d.ins)
    if (!more.length && !from.some((_, k) => own(k))) return now
    const [l, r] = [pick(last.runs as RRun[], (k) => k < at && !own(k)), pick(last.runs as RRun[], (k) => k >= at && !own(k))]
    return [{ ...last, runs: normalize([...l, ...more, ...r]) as Paragraph['runs'], orig: to[0].orig, edited: true }]
  }
  const r = now.length + put.length + to.length === 3 && rebaseRuns(last.runs as RRun[], put[0].runs as RRun[], to[0].runs as RRun[])
  return r ? [{ ...last, runs: r.runs as Paragraph['runs'], orig: to[0].orig, edited: true }] : undefined
}

/** New table model (rows × cols) with simple single borders. */
export function newTable(rowsN: number, colsN: number, width: number, mk: () => Paragraph): Table {
  const border = '0.5pt solid #000000'
  const w = +(width / colsN).toFixed(2)
  return {
    t: 'tbl',
    cols: new Array(colsN).fill(w),
    rows: Array.from({ length: rowsN }, () => ({
      cells: Array.from({ length: colsN }, () => ({ blocks: [mk()], colSpan: 1, rowSpan: 1, borders: { t: border, r: border, b: border, l: border }, pad: [0, 5.4, 0, 5.4] as [number, number, number, number] })),
    })),
  }
}

/** a cell of a table to build: what it holds and how many grid cells it covers */
export interface CellSeed {
  blocks: Block[]
  colSpan: number
  rowSpan: number
}

/**
 * A table from rows of cells as HTML has them (a cell with a row span is left out of the rows it covers; short rows are
 * filled up with empty cells), `width` pt wide, with the grid of a table the toolbar inserts.
 */
export function tableFromRows(seeds: CellSeed[][], width: number, mk: () => Paragraph): Table {
  const border = '0.5pt solid #000000'
  const occ: boolean[][] = []
  const rows: Table['rows'] = []
  let nCols = 1
  for (const row of seeds) nCols = Math.max(nCols, row.reduce((n, c) => n + c.colSpan, 0))
  const cell = (c: CellSeed): TableCell => ({ blocks: c.blocks.length ? c.blocks : [mk()], colSpan: c.colSpan, rowSpan: c.rowSpan, borders: { t: border, r: border, b: border, l: border }, pad: [0, 5.4, 0, 5.4] })
  seeds.forEach((row, ri) => {
    const cells: TableCell[] = []
    let g = 0
    const place = (c: CellSeed) => {
      while (occ[ri]?.[g]) g++
      // a column span that would pass the last column is cut
      const colSpan = Math.max(1, Math.min(c.colSpan, nCols - g))
      const rowSpan = Math.max(1, Math.min(c.rowSpan, seeds.length - ri))
      for (let r = ri; r < ri + rowSpan; r++) for (let k = g; k < g + colSpan; k++) (occ[r] ??= [])[k] = true
      cells.push(cell({ ...c, colSpan, rowSpan }))
      g += colSpan
    }
    for (const c of row) place(c)
    // what the row lacks of the grid
    for (;;) {
      while (occ[ri]?.[g]) g++
      if (g >= nCols) break
      place({ blocks: [], colSpan: 1, rowSpan: 1 })
    }
    rows.push({ cells })
  })
  const w = +(width / nCols).toFixed(2)
  return { t: 'tbl', cols: new Array(nCols).fill(w), rows }
}

// ---------------------------------------------------------------- cell ranges (merge, borders, shading)

/** a rectangle of grid positions, inclusive */
export interface CellRect {
  r0: number
  g0: number
  r1: number
  g1: number
}

/** The rectangle spanned by two cells, grown until no merged cell sticks out of it. */
export function rectOf(t: Table, a: [number, number], b: [number, number]): CellRect | null {
  const { cells } = gridOf(t)
  const ca = cells.find((c) => c.ri === a[0] && c.ci === a[1])
  const cb = cells.find((c) => c.ri === b[0] && c.ci === b[1])
  if (!ca || !cb) return null
  const r: CellRect = {
    r0: Math.min(ca.ri, cb.ri),
    g0: Math.min(ca.g, cb.g),
    r1: Math.max(ca.ri + ca.cell.rowSpan, cb.ri + cb.cell.rowSpan) - 1,
    g1: Math.max(ca.g + ca.cell.colSpan, cb.g + cb.cell.colSpan) - 1,
  }
  for (let grown = true; grown; ) {
    grown = false
    for (const c of cells) {
      const cr1 = c.ri + c.cell.rowSpan - 1
      const cg1 = c.g + c.cell.colSpan - 1
      if (c.ri > r.r1 || cr1 < r.r0 || c.g > r.g1 || cg1 < r.g0) continue
      if (c.ri < r.r0 || cr1 > r.r1 || c.g < r.g0 || cg1 > r.g1) {
        r.r0 = Math.min(r.r0, c.ri)
        r.r1 = Math.max(r.r1, cr1)
        r.g0 = Math.min(r.g0, c.g)
        r.g1 = Math.max(r.g1, cg1)
        grown = true
      }
    }
  }
  return r
}

/** cells whose top-left corner lies in the rectangle, in reading order */
export function cellsIn(t: Table, r: CellRect): GridCell[] {
  return gridOf(t).cells.filter((c) => c.ri >= r.r0 && c.ri <= r.r1 && c.g >= r.g0 && c.g <= r.g1)
}

const blankPara = (p: Block) => p.t === 'p' && !p.runs.some((x) => x.t !== 'text' || x.text.length > 0)

/** Merges every cell of the rectangle into its top-left one (contents kept, in reading order). Null: nothing to merge. */
export function mergeCells(t: Table, r: CellRect): Table | null {
  const inside = cellsIn(t, r)
  if (inside.length < 2) return null
  const first = inside[0]
  if (first.ri !== r.r0 || first.g !== r.g0) return null
  const filled = inside.filter((c) => !c.cell.blocks.every(blankPara))
  const blocks = filled.length ? filled.flatMap((c) => c.cell.blocks) : first.cell.blocks
  const drop = new Set(inside.slice(1).map((c) => `${c.ri}:${c.ci}`))
  const rows = t.rows.map((row, ri) => ({
    ...row,
    cells: row.cells.flatMap((cell, ci) => {
      if (drop.has(`${ri}:${ci}`)) return []
      if (ri === first.ri && ci === first.ci) {
        const last = inside.find((c) => c.ri === r.r0 && c.g + c.cell.colSpan - 1 === r.g1)?.cell ?? cell
        const bottom = inside.find((c) => c.ri + c.cell.rowSpan - 1 === r.r1)?.cell ?? cell
        return [{ ...cell, blocks, colSpan: r.g1 - r.g0 + 1, rowSpan: r.r1 - r.r0 + 1, borders: { ...cell.borders, r: last.borders.r, b: bottom.borders.b } }]
      }
      return [cell]
    }),
  }))
  return { ...t, rows }
}

/** Splits a merged cell back into single cells (the content stays in the top-left one). Null: the cell isn't merged. */
export function unmergeCell(t: Table, ri: number, ci: number, mk: NewPara): Table | null {
  const { cells } = gridOf(t)
  const gc = cells.find((c) => c.ri === ri && c.ci === ci)
  if (!gc || (gc.cell.colSpan <= 1 && gc.cell.rowSpan <= 1)) return null
  const { colSpan, rowSpan } = gc.cell
  const rows = t.rows.map((r) => ({ ...r, cells: [...r.cells] }))
  // the new cells look like the merged one (its properties as template, its changes marked to be written)
  const blank = (): TableCell => ({ ...gc.cell, blocks: [mk(gc.cell)], colSpan: 1, rowSpan: 1 })
  rows[ri].cells.splice(ci, 1, { ...gc.cell, colSpan: 1, rowSpan: 1 }, ...Array.from({ length: colSpan - 1 }, blank))
  for (let r = ri + 1; r < ri + rowSpan && r < rows.length; r++) {
    const at = cells.filter((c) => c.ri === r && c.g < gc.g).length
    rows[r].cells.splice(at, 0, ...Array.from({ length: colSpan }, blank))
  }
  return { ...t, rows }
}

export type BorderPreset = 'all' | 'outer' | 'inner' | 'none' | 'top' | 'bottom' | 'left' | 'right'

const SIDES = ['t', 'r', 'b', 'l'] as const
type Side = (typeof SIDES)[number]
const OPP: Record<Side, Side> = { t: 'b', b: 't', l: 'r', r: 'l' }

/**
 * Sets the borders of the cells in the rectangle. `css`: the line drawn ('0.5pt solid #000000').
 * Lines on the edge of the rectangle are also set on the neighbouring cells, so both sides agree.
 */
export function setBorders(t: Table, r: CellRect, preset: BorderPreset, css: string): Table {
  const { cells } = gridOf(t)
  const rows = t.rows.map((row) => ({ ...row, cells: [...row.cells] }))
  const put = (gc: GridCell, side: Side, v: string) => {
    const c = rows[gc.ri].cells[gc.ci]
    rows[gc.ri].cells[gc.ci] = { ...c, borders: { ...c.borders, [side]: v }, set: { ...c.set, borders: true } }
  }
  for (const gc of cellsIn(t, r)) {
    const edge: Record<Side, boolean> = {
      t: gc.ri === r.r0,
      b: gc.ri + gc.cell.rowSpan - 1 === r.r1,
      l: gc.g === r.g0,
      r: gc.g + gc.cell.colSpan - 1 === r.g1,
    }
    for (const side of SIDES) {
      let v: string | undefined
      if (preset === 'all') v = css
      else if (preset === 'none') v = 'none'
      else if (preset === 'outer') v = edge[side] ? css : undefined
      else if (preset === 'inner') v = edge[side] ? undefined : css
      else v = side === preset[0] && edge[side] ? css : undefined
      if (v === undefined) continue
      put(gc, side, v)
      if (!edge[side]) continue
      // the cells across that edge
      for (const n of cells) {
        const nr1 = n.ri + n.cell.rowSpan - 1
        const ng1 = n.g + n.cell.colSpan - 1
        const rowsMeet = n.ri <= gc.ri + gc.cell.rowSpan - 1 && nr1 >= gc.ri
        const colsMeet = n.g <= gc.g + gc.cell.colSpan - 1 && ng1 >= gc.g
        const touches =
          (side === 't' && nr1 === gc.ri - 1 && colsMeet) ||
          (side === 'b' && n.ri === gc.ri + gc.cell.rowSpan && colsMeet) ||
          (side === 'l' && ng1 === gc.g - 1 && rowsMeet) ||
          (side === 'r' && n.g === gc.g + gc.cell.colSpan && rowsMeet)
        if (touches) put(n, OPP[side], v)
      }
    }
  }
  return { ...t, rows }
}

/** Gives every cell of the rectangle the change `patch` (shading, vertical alignment). */
export function patchCells(t: Table, r: CellRect, patch: (c: TableCell) => TableCell): Table {
  const hit = new Set(cellsIn(t, r).map((c) => `${c.ri}:${c.ci}`))
  return { ...t, rows: t.rows.map((row, ri) => ({ ...row, cells: row.cells.map((c, ci) => (hit.has(`${ri}:${ci}`) ? patch(c) : c)) })) }
}

/** Same total width, columns of the rectangle (or all) made equal. */
export function distributeCols(t: Table, r?: CellRect): Table {
  const { nCols } = gridOf(t)
  const cols = t.cols.length === nCols ? [...t.cols] : new Array(nCols).fill(t.cols.reduce((a, b) => a + b, 0) / Math.max(1, nCols))
  const g0 = r && r.g1 > r.g0 ? r.g0 : 0
  const g1 = r && r.g1 > r.g0 ? r.g1 : nCols - 1
  const sum = cols.slice(g0, g1 + 1).reduce((a, b) => a + b, 0)
  for (let g = g0; g <= g1; g++) cols[g] = +(sum / (g1 - g0 + 1)).toFixed(2)
  return { ...t, cols }
}
