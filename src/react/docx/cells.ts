/** What the cells of a table hold when the table is changed, undone or redone, while others edit the paragraphs in them. */
import { isHidden } from '../../core/docx/table-look'
import type { Block, Paragraph, Table, TableCell } from '../../core/docx/types'
import { tableSpec } from '../../core/docx/spec'
import { runsText, type RRun } from '../edit/rich'
import { blankPara, gridOf } from './tables'

const cellsOf = (t: Table) => t.rows.flatMap((r) => r.cells)
/** a paragraph a change left out of a merged cell, the last one of that cell, and the text the first had, if any */
export type Into = [pid: number, to: number, text?: string]

const pidsOf = (c: TableCell | undefined) => (c?.blocks ?? []).flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [b.pid] : []))
/** the text of paragraph `pid` in `blocks` (its page-break parts as lines) */
const textIn = (blocks: Block[], pid: number) => blocks.flatMap((b) => (b.t === 'p' && b.pid === pid ? [runsText(b.runs as RRun[])] : [])).join('\n')

/**
 * The paragraphs of cells of `was` that `now`, the table with those cells merged, leaves out (they were empty, or an Undo
 * takes them out), each with the last paragraph of the merged cell: text someone else puts in one meanwhile belongs in that
 * cell. (Not those of hidden rows: they are gone with what they hold, see `mergeCells`)
 */
export function mergedInto(was: Table, now: Table): Into[] {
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
    if (isHidden(was.rows[ri])) return []
    const last = pidsOf(over.get(ri * grid.nCols + g)).pop()
    if (last === undefined) return []
    return pidsOf(cell).flatMap((pid): Into[] => {
      const text = textIn(cell.blocks, pid)
      return kept.has(pid) ? [] : [text ? [pid, last, text] : [pid, last]]
    })
  })
}

/**
 * `t`, a table as a change or a step of Undo holds it, after an edit of its paragraphs it does not know of: `was` were
 * replaced by `now`. A cell is known by its paragraphs (see `keepCells`): where the edit took some of them away (all a
 * paste and a Backspace leave of a cell may be new), those it left stand in their place. `set`: those the change wrote.
 */
export function followedCells<T extends Block>(t: T, was: number[], now: Paragraph[], set?: Set<number>): T {
  if (t.t !== 'tbl') return t
  const lost = new Set(was.filter((pid) => !set?.has(pid) && !now.some((p) => p.pid === pid)))
  const has = (b: Block) => b.t === 'p' && lost.has(b.pid!)
  if (!lost.size || !cellsOf(t).some((c) => c.blocks.some(has))) return t
  const there = new Set(cellsOf(t).flatMap(pidsOf))
  const add = now.filter((p) => !there.has(p.pid!))
  if (!add.length) return t
  const cell = (c: TableCell): TableCell => {
    const at = c.blocks.findIndex(has)
    return at < 0 ? c : { ...c, blocks: [...c.blocks.slice(0, at), ...add, ...c.blocks.slice(at).filter((b) => !has(b))] }
  }
  return { ...t, rows: t.rows.map((r) => ({ ...r, cells: r.cells.map(cell) })) }
}

/**
 * `next`, a change of table `cur` made before what its cells hold now (rows, columns, borders…): it is about the table,
 * so the paragraphs of the cells stay as they are now, wherever their cell is, with those put after them since (Enter,
 * lines pasted). `had`: the paragraphs the change found or put in the cells: another one is new since, and one of them
 * that is gone from a cell the others are still in was joined to them. `set`: those the change wrote itself. `into`: see
 * `mergedInto`: one that isn't as it was any more, typed in or with a paragraph put after it, isn't left out. `put`: those the
 * change put in: not there now, nobody has joined them to another.
 */
export function keepCells(next: Table, cur: Table, had: Set<number>, set: Set<number> = new Set(), into: Iterable<Into> = [], put: Set<number> = new Set()): Table {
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
  for (const [pid, to, text] of into) {
    const group = now.get(pid)
    const host = now.get(to)
    if (group && host && group !== host && group.some((b) => (text ? textIn(group, pid) !== text : !blankPara(b)) || (b as Paragraph).pid !== pid)) for (const b of group) host.push(b)
  }
  const cellNow = (cell: TableCell): TableCell => {
    // (a cell that is new, or that someone else took away: as the change has it)
    if (!pidsOf(cell).some((pid) => now.has(pid))) return cell
    const done = new Set<number>()
    const blocks = cell.blocks.flatMap((b) => {
      if (b.t !== 'p' || b.pid === undefined || set.has(b.pid)) return [b]
      if (done.has(b.pid)) return []
      done.add(b.pid)
      return now.get(b.pid) ?? (put.has(b.pid) ? [b] : [])
    })
    return { ...cell, blocks }
  }
  return { ...next, rows: next.rows.map((r) => ({ ...r, cells: r.cells.map(cellNow) })) }
}

/** `b` as it is written, without what its cells hold */
const frame = (b: Table) => JSON.stringify(tableSpec({ ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: [] })) })) }))

/**
 * Whether a change leaves the table `cur` as it is (`next`: what `keepCells` gave), and only has it among the blocks
 * around it. Such a table is not put in anew: what is written of it would be what the page holds of its cells, which is
 * less than the file does where text is hidden, and it would be shown with the look it came with.
 */
export function leftAsIs(next: Table, cur: Table): boolean {
  if (next.rows.length !== cur.rows.length || frame(next) !== frame(cur)) return false
  const [a, b] = [cellsOf(next), cellsOf(cur)]
  // (a table inside a cell is a copy of its own: by what it says)
  const same = (x: Block, y: Block | undefined) => x === y || (!(x.t === 'p' && x.pid !== undefined) && JSON.stringify(x) === JSON.stringify(y))
  return a.every((c, i) => c.blocks.length === b[i].blocks.length && c.blocks.every((x, k) => same(x, b[i].blocks[k])))
}
