/**
 * Tracked changes of tables, and of a selection that goes over one: what a command puts in is marked inserted, what it
 * takes out stays, marked deleted. What the author of the mark had inserted goes for good. (Text alone is `track.ts`;
 * accepting and rejecting rows is `rows.ts`.)
 */
import { isHidden } from '../../core/docx/table-look'
import type { Block, Inline, Paragraph, Table, TableRow, TrackMark } from '../../core/docx/types'
import { normalize, splitRuns, staying, type RRun } from '../edit/rich'
import { GOES, without } from './rows'
import { gridOf, newRowAt, type NewPara } from './tables'
import { deletion } from './track'

type WithRuns = (p: Paragraph, runs: RRun[]) => Paragraph

const mine = (tc: TrackMark | null | undefined, mark: TrackMark) => tc?.k === 'ins' && tc.author === mark.author
const editable = (b: Block): b is Paragraph => b.t === 'p' && b.pid !== undefined && !b.ro

/** paragraph `p` with its text and objects from `a` to `b` deleted (not the marks of a field of which only a part is) */
export function struck(p: Paragraph, a: number, b: number, mark: TrackMark, withRuns: WithRuns): Paragraph {
  const [l, rest] = splitRuns(p.runs as RRun[], a)
  const [mid, r] = splitRuns(rest, Math.max(0, b - a))
  const stays = new Set(staying(p.runs as RRun[], a, b))
  if ((mid as Inline[]).every((x) => x.tc?.k === 'del' || stays.has(x as RRun))) return p
  const del = deletion(undefined, mark)
  const kept = (mid as Inline[]).flatMap((x) => (stays.has(x as RRun) ? [x] : mine(x.tc, mark) ? [] : [{ ...x, tc: x.tc ? deletion(x.tc, mark) : del } as Inline]))
  return withRuns(p, normalize([...l, ...(kept as RRun[]), ...r]))
}

/** whether nobody else has anything in these blocks */
const allMine = (blocks: Block[], mark: TrackMark) => blocks.every((b) => editable(b) && b.runs.every((r) => mine(r.tc, mark)) && (!b.end || mine(b.end, mark)))

/** `t` with its rows `gone` deleted (what is in them has been); null when none is left. A row someone deleted already is left as it is. */
export function strikeRows(t: Table, gone: (ri: number) => boolean, mark: TrackMark, mk: NewPara): Table | null {
  const rows = t.rows.map((r, ri): TableRow => {
    if (!gone(ri)) return r
    return { ...r, tc: mine(r.tc, mark) && r.cells.every((c) => allMine(c.blocks, mark)) ? GOES : deletion(r.tc, mark) }
  })
  return without({ ...t, rows }, false, mk)
}

/** `t` with the column at `g` deleted; undefined where the marks of cells cannot say so: a cell goes over more columns, or some of them are a change */
export function strikeCol(t: Table, g: number, mark: TrackMark, mk: NewPara): Table | null | undefined {
  const { cells } = gridOf(t)
  const col = cells.filter((c) => c.g <= g && g < c.g + c.cell.colSpan)
  if (col.some((c) => c.cell.colSpan > 1)) return undefined
  // (a cell of a row I put in is mine too)
  const own = col.every((c) => mine(c.cell.tc ?? t.rows[c.ri].tc, mark) && allMine(c.cell.blocks, mark))
  if (!own && col.some((c) => c.cell.tc)) return col.every((c) => c.cell.tc?.k === 'del') ? t : undefined
  const at = new Set(col.map((c) => c.cell))
  const tc = own ? GOES : deletion(undefined, mark)
  const next = { ...t, rows: t.rows.map((r) => ({ ...r, cells: r.cells.map((c) => (at.has(c) ? { ...c, tc } : c)) })) }
  return own ? without(next, true, mk) : next
}

/** `t`, a table put in, marked so: its rows, and what is in them (`ends`: the marks of its paragraphs too) */
export function insertedTable(t: Table, mark: TrackMark, ends: boolean): Table {
  const put = (b: Block, i: number, all: Block[]): Block =>
    b.t !== 'p' ? b : { ...b, runs: b.runs.map((r) => ({ ...r, tc: mark })), ...(ends && i < all.length - 1 ? { end: mark } : {}) }
  return insertedRows({ ...t, rows: t.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map(put) })) })) }, mark)
}

/** `t` with its rows from `from` to `to` (not that one) marked inserted */
export const insertedRows = (t: Table, mark: TrackMark, from = 0, to = t.rows.length): Table => ({ ...t, rows: t.rows.map((r, ri) => (ri >= from && ri < to ? { ...r, tc: mark } : r)) })

/** `next`, which is `t` with columns put in, with their cells marked so; undefined where a cell got wider instead */
export function insertedCells(t: Table, next: Table, mark: TrackMark): Table | undefined {
  const had = new Map(t.rows.flatMap((r) => r.cells.map((c) => [c.blocks, c.colSpan] as const)))
  if (next.rows.some((r) => r.cells.some((c) => had.has(c.blocks) && had.get(c.blocks) !== c.colSpan))) return undefined
  return { ...next, rows: next.rows.map((r) => ({ ...r, cells: r.cells.map((c) => (had.has(c.blocks) ? c : { ...c, tc: mark })) })) }
}

/** `next`, which is `t` grown at its end and its right side by a paste, with what it grew by marked inserted */
export function grownBy(t: Table, next: Table, mark: TrackMark): Table {
  const { nCols } = gridOf(t)
  // (hidden rows at the end may stand below the new ones)
  const from = newRowAt(t, t.rows.map((r) => !isHidden(r)).lastIndexOf(true), true)
  const to = from + next.rows.length - t.rows.length
  const more = new Set(gridOf(next).cells.flatMap((c) => (c.g >= nCols && (c.ri < from || c.ri >= to) ? [c.cell] : [])))
  return insertedRows({ ...next, rows: next.rows.map((r) => ({ ...r, cells: r.cells.map((c) => (more.has(c) ? { ...c, tc: mark } : c)) })) }, mark, from, to)
}

/**
 * Whether the mark of the paragraph that ends at `blocks[i]` can go with what follows it up to `hi`: a paragraph that
 * takes text comes next, maybe after tables, which go too. (Not one a section ends with, nor a part before a page break.)
 */
export function markGoes(blocks: readonly Block[], i: number, hi: number): boolean {
  const p = blocks[i] as Paragraph
  let j = i + 1
  while (blocks[j]?.t === 'tbl') j++
  const next = blocks[j]
  return j <= hi && !!next && editable(next) && next.pid !== p.pid
}
