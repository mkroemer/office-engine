/** What the cells of a table hold when the table is changed, undone or redone, while others edit the paragraphs in them. */
import type { Block, Paragraph, Table, TableCell } from '../../core/docx/types'
import { blankPara, gridOf } from './tables'

const cellsOf = (t: Table) => t.rows.flatMap((r) => r.cells)
const pidsOf = (c: TableCell | undefined) => (c?.blocks ?? []).flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [b.pid] : []))

/**
 * The paragraphs of cells of `was` that `now`, the table with those cells merged, leaves out (they were empty), each with
 * the last paragraph of the merged cell: text someone else puts in one meanwhile belongs in that cell
 */
export function mergedInto(was: Table, now: Table): [number, number][] {
  if (was.rows.length !== now.rows.length) return []
  const grid = gridOf(now)
  const over = new Map<number, TableCell>()
  for (const { ri, g, cell } of grid.cells) {
    if (cell.colSpan * cell.rowSpan < 2) continue
    for (let r = ri; r < Math.min(now.rows.length, ri + cell.rowSpan); r++) for (let k = g; k < g + cell.colSpan; k++) over.set(r * grid.nCols + k, cell)
  }
  const old = over.size ? gridOf(was) : undefined
  if (!old || old.nCols !== grid.nCols) return []
  const kept = new Set(cellsOf(now).flatMap(pidsOf))
  return old.cells.flatMap(({ ri, g, cell }) => {
    const last = pidsOf(over.get(ri * grid.nCols + g)).pop()
    if (last === undefined) return []
    return cell.blocks.flatMap((b): [number, number][] => (b.t === 'p' && b.pid !== undefined && !kept.has(b.pid) ? [[b.pid, last]] : []))
  })
}

/**
 * `next`, a change of table `cur` made before what its cells hold now (rows, columns, borders…): it is about the table,
 * so the paragraphs of the cells stay as they are now, wherever their cell is, with those put after them since (Enter,
 * lines pasted). `had`: the paragraphs the change found or put in the cells: another one is new since, and one of them
 * that is gone from a cell the others are still in was joined to them. `set`: those the change wrote itself. `into`: see
 * `mergedInto`: a cell that isn't empty any more, typed in or with a paragraph put in it, isn't left out.
 */
export function keepCells(next: Table, cur: Table, had: Set<number>, set: Set<number> = new Set(), into: Iterable<[number, number]> = []): Table {
  const now = new Map<number, Block[]>()
  for (const cell of cellsOf(cur)) {
    let group: Block[] = []
    let ahead = true
    for (const b of cell.blocks) {
      if (b.t !== 'p' || b.pid === undefined) continue
      if (had.has(b.pid) && !now.has(b.pid)) {
        // (new ones at the start of the cell go with the first that was there)
        group = ahead ? [...group, b] : [b]
        now.set(b.pid, group)
        ahead = false
      } else group.push(b)
    }
  }
  for (const [pid, to] of into) {
    const group = now.get(pid)
    const host = now.get(to)
    if (group && host && group !== host && group.some((b) => !blankPara(b) || (b as Paragraph).pid !== pid)) for (const b of group) host.push(b)
  }
  const cellNow = (cell: TableCell): TableCell => {
    // (a cell that is new, or that someone else took away: as the change has it)
    if (!pidsOf(cell).some((pid) => now.has(pid))) return cell
    const done = new Set<number>()
    const blocks = cell.blocks.flatMap((b) => {
      if (b.t !== 'p' || b.pid === undefined || set.has(b.pid)) return [b]
      if (done.has(b.pid)) return []
      done.add(b.pid)
      return now.get(b.pid) ?? []
    })
    return { ...cell, blocks }
  }
  return { ...next, rows: next.rows.map((r) => ({ ...r, cells: r.cells.map(cellNow) })) }
}
