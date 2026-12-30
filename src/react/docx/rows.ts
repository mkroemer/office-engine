/** Tracked changes of the rows and cells of a table: a row put in or deleted, a cell of a column that was. */
import { goesWith } from '../../core/docx/spec'
import type { Block, Paragraph, Table, TableCell, TableRow, TrackMark } from '../../core/docx/types'
import { deleteRow, gridOf, keepShown, scaleCols, type NewPara } from './tables'
import { changeSpans, resolveRuns } from './track'

/** the tracked changes of row `r` itself and of its cells (a column that was put in is one in each of them) */
export const rowChanges = (r: TableRow): TrackMark[] => [r, ...r.cells].flatMap((x) => (x.tc ? [x.tc] : []))

export const like = (a: TrackMark, b: TrackMark) => a.k === b.k && a.author === b.author

/** what a review of a table decides of its own changes: rows, and cells (`row.cell`) */
export interface Marked {
  rows: Set<number>
  cells: Set<string>
}
/** the cells of `t` that were put in, or deleted, by column: such a change is of the whole column, whoever made it in a row */
export function changedCols(t: Table): { tc: TrackMark; cells: [ri: number, ci: number][] }[] {
  const cols: { tc: TrackMark; cells: [number, number][]; from: number; to: number }[] = []
  if (!t.rows.some((r) => r.cells.some((c) => c.tc))) return cols
  for (const { ri, ci, g, cell } of gridOf(t).cells) {
    if (!cell.tc) continue
    const now = { tc: cell.tc, cells: [[ri, ci]] as [number, number][], from: g, to: g + cell.colSpan }
    // (a cell over two of them makes them one)
    for (let i = cols.length - 1; i >= 0; i--) {
      const x = cols[i]
      if (x.tc.k !== now.tc.k || x.from >= now.to || now.from >= x.to) continue
      cols.splice(i, 1)
      Object.assign(now, { tc: x.tc, cells: [...x.cells, ...now.cells], from: Math.min(x.from, now.from), to: Math.max(x.to, now.to) })
    }
    cols.push(now)
  }
  return cols
}
/** the changes of the rows `row`, and those of the columns all of whose changed cells are `cell` */
export function markedIn(t: Table, row: (ri: number) => boolean, cell: (ri: number, ci: number) => boolean): Marked {
  const cols = changedCols(t).filter((x) => x.cells.every(([ri, ci]) => cell(ri, ci)))
  return { rows: new Set(t.rows.flatMap((r, ri) => (r.tc && row(ri) ? [ri] : []))), cells: new Set(cols.flatMap((x) => x.cells.map((at) => at.join('.')))) }
}
/** all of them */
export const markedAll = (t: Table): Marked => markedIn(t, () => true, () => true)

/** `p` with those of its changes decided that are what `tc`, its row's, is */
function decidedWith(p: Paragraph, tc: TrackMark, accept: boolean): Paragraph {
  const spans = changeSpans(p).filter((x) => !x.brk && like(x.tc, tc))
  if (!spans.length) return p
  let { runs, end } = p
  for (const x of spans.reverse()) {
    if (x.mark) end = undefined
    else runs = resolveRuns(runs, x.a, x.b, accept)
  }
  return { ...p, runs, end, edited: true }
}

/** in place of the change of a row or cell that goes: the commands that take it out copy it */
export const GOES: TrackMark = { k: 'del' }

/**
 * `t` without its rows and cells that are marked `GOES`; null when no row is left. `back`: they were put in, so that a row
 * with no other cell of its own, but under merged ones, was there before them.
 */
export function without(t: Table, back: boolean, mk: NewPara): Table | null {
  if (t.rows.every((r) => r.tc === GOES)) return null
  let out: Table | null = t
  for (let ri = t.rows.length - 1; ri >= 0 && out; ri--) if (out.rows[ri].tc === GOES) out = deleteRow(out, ri, mk)
  if (!out || !out.rows.some((r) => r.cells.some((c) => c.tc === GOES))) return out
  const { cells, nCols } = gridOf(out)
  // (a column that goes takes its width along; cells of some rows alone leave those shorter)
  const col = Array.from({ length: nCols }, () => [0, 0])
  for (const { g, cell } of cells) for (let k = g; k < g + cell.colSpan; k++) col[k][cell.tc === GOES ? 0 : 1]++
  const goes = col.map(([gone, stay]) => gone > 0 && !stay)
  const under = new Set(cells.flatMap(({ ri, cell }) => (cell.tc === GOES ? [] : Array.from({ length: cell.rowSpan - 1 }, (_, k) => ri + k + 1))))
  const rows = out.rows.map((r, ri): TableRow => {
    const left = r.cells.filter((c) => c.tc !== GOES)
    const before = r.before && r.before - goes.slice(0, r.before).filter(Boolean).length
    return { ...r, ...(r.before === undefined ? {} : { before }), cells: left, ...(left.length || (under.has(ri) && (back || (!r.cells.length && !goes.includes(true)))) ? {} : { tc: GOES }) }
  })
  keepShown(out, rows)
  const total = out.cols.reduce((a, b) => a + b, 0)
  const cols = out.cols.filter((_, g) => !goes[g])
  return cols.length ? without({ ...out, rows, cols: total ? scaleCols(cols, total) : cols }, back, mk) : null
}

/**
 * What was done to a row or a cell that stays was done to what is in it too: its paragraphs whose text was put in, or
 * deleted, with it (its changes `of` accepted or rejected), and what they are then. (Not where its row or its column is
 * changed in the same way still: the text is that one's too.)
 */
export function decidedText(t: Table, of: Marked, accept: boolean): Map<Paragraph, Paragraph> {
  const out = new Map<Paragraph, Paragraph>()
  t.rows.forEach((r, ri) =>
    r.cells.forEach((c, ci) => {
      const own = of.cells.has(`${ri}.${ci}`) ? c.tc : undefined
      const [tc, other] = of.rows.has(ri) && r.tc ? [r.tc, own ? undefined : c.tc] : [own, r.tc]
      if (!tc || goesWith(tc, accept) || other?.k === tc.k) return
      for (const b of c.blocks) {
        const p = b.t === 'p' ? decidedWith(b, tc, accept) : b
        if (p !== b) out.set(b as Paragraph, p as Paragraph)
      }
    }),
  )
  return out
}

/** `t` with the changes `of` its rows and cells themselves accepted or rejected; null when no row is left */
export function resolveRows(t: Table, of: Marked, accept: boolean, mk: NewPara): Table | null {
  const decided = (tc: TrackMark) => (goesWith(tc, accept) ? GOES : null)
  const rows = t.rows.map((r, ri): TableRow => {
    const cells = r.cells.map((c, ci) => (c.tc && of.cells.has(`${ri}.${ci}`) ? { ...c, tc: decided(c.tc) } : c))
    return { ...r, cells, ...(r.tc && of.rows.has(ri) ? { tc: decided(r.tc) } : {}) }
  })
  return without({ ...t, rows }, !accept, mk)
}

/** `blocks` without the rows and cells that are deleted as a tracked change, and the tables with nothing else */
export const live = (blocks: Block[]): Block[] =>
  blocks.flatMap((b): Block[] => {
    if (b.t !== 'tbl') return [b]
    const t = b.rows.some((r) => rowChanges(r).length) ? resolveRows(b, markedAll(b), true, () => ({ t: 'p', ps: {}, runs: [] })) : b
    return t ? [t] : []
  })

/**
 * Table `t` with the tables in its cells, and the paragraphs it does not edit, as `now` has them: the same table of the
 * file, read again after its XML changed. `look`: the look of its rows and cells too, while it is as the file has it.
 */
export function withNested(t: Table, now: Table, look = false): Table {
  const cell = (c: TableCell | undefined, own: TableCell | undefined): TableCell => {
    if (!c) return own!
    const blocks = c.blocks.map((b) => {
      if (b.t !== 'tbl' || !b.nest) return b
      const [ri, ci, k] = b.nest
      const x = now.rows[ri]?.cells.find((o) => o.src?.[1] === ci)?.blocks.find((n) => n.t === 'tbl' && n.nest?.[2] === k)
      return x ?? b
    })
    return own ? { ...own, blocks, tc: c.tc } : { ...c, blocks }
  }
  const asRead = look && t.tid === undefined && t.rows.length === now.rows.length
  const rows = t.rows.map((r, ri): TableRow => {
    const own = asRead ? now.rows[ri] : undefined
    return { ...(own ?? r), tc: r.tc, cells: own ? own.cells.map((o) => cell(r.cells.find((c) => c.src?.[1] === o.src?.[1]), o)) : r.cells.map((c) => cell(c, undefined)) }
  })
  return asRead ? { ...now, rows } : { ...t, rows }
}
