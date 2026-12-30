/**
 * The structures of a sheet that are one thing over several cells, and which edits would cut through one. A file that
 * says one thing of a range (an array formula, a pivot table) or of a block (a table) while its cells say another
 * disagrees with itself, so such an edit is refused before it changes anything. Every edit asks here, and only here:
 * what is an edit's own to say is only which cells it writes, merges or moves.
 */
import { dataTablesOf } from './datatable'
import type { PivotInfo, TableInfo } from './formula'
import { ARRAY_MERGE, ARRAY_PART, ARRAY_SORT, PIVOT_PART, PIVOT_WHOLE, TABLE_HEADER, TABLE_MERGE, type CellInput, type Range } from './types'
import { colAt, MAX_COL, T_EMPTY, type SheetData } from './workbook'

/** what an edit does to the cells of a sheet, as far as a structure cares */
export type CellEdit =
  /** these cells get a value (or lose theirs) */
  | { kind: 'cells'; cells: CellInput[] }
  /** every cell of `range` is written, but those of the rows `kept` says stay as they are */
  | { kind: 'write'; range: Range; kept?: (r: number) => boolean }
  | { kind: 'merge'; range: Range }
  | { kind: 'sort'; range: Range }
  /** `n` rows / columns inserted (n > 0) or deleted (n < 0) at `at` */
  | { kind: 'shift'; axis: 'row' | 'col'; at: number; n: number }

/** how much of `rg` an edit writes */
type Reach = (rg: Range) => 'none' | 'part' | 'whole'

const meets = (a: Range, b: Range) => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0

/** the first of the sorted `keys` that is not below `key` */
function seek(keys: Float64Array, key: number): number {
  let lo = 0
  let hi = keys.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (keys[mid] < key) lo = mid + 1
    else hi = mid
  }
  return lo
}

/** the places in the sorted `keys` of the cells inside `rg`, a cell named twice once */
function* inside(keys: Float64Array, rg: Range): Generator<number> {
  for (let i = seek(keys, rg.r0 * MAX_COL + rg.c0); i < keys.length; ) {
    const r = Math.floor(keys[i] / MAX_COL)
    if (r > rg.r1) return
    const c = keys[i] % MAX_COL
    if (c < rg.c0) i = seek(keys, r * MAX_COL + rg.c0)
    else if (c > rg.c1) i = seek(keys, (r + 1) * MAX_COL + rg.c0)
    else {
      if (keys[i] !== keys[i - 1]) yield i
      i++
    }
  }
}

/** the reach of a list of cells: they are sorted once, so that many structures and many cells are not compared pair by pair */
function listed(cells: { r: number; c: number }[]): Reach {
  const keys = new Float64Array(cells.length)
  const box: Range = { r0: Infinity, c0: Infinity, r1: -1, c1: -1 }
  cells.forEach(({ r, c }, i) => {
    keys[i] = r * MAX_COL + c
    box.r0 = Math.min(box.r0, r)
    box.c0 = Math.min(box.c0, c)
    box.r1 = Math.max(box.r1, r)
    box.c1 = Math.max(box.c1, c)
  })
  keys.sort()
  return (rg) => {
    if (!meets(rg, box)) return 'none'
    let count = 0
    for (const _ of inside(keys, rg)) count++
    return !count ? 'none' : count === (rg.r1 - rg.r0 + 1) * (rg.c1 - rg.c0 + 1) ? 'whole' : 'part'
  }
}

function written(range: Range, kept?: (r: number) => boolean): Reach {
  return (rg) => {
    if (!meets(rg, range)) return 'none'
    const inside = rg.r0 >= range.r0 && rg.r1 <= range.r1 && rg.c0 >= range.c0 && rg.c1 <= range.c1
    if (!kept) return inside ? 'whole' : 'part'
    let some = false
    let all = inside
    for (let r = Math.max(rg.r0, range.r0); r <= Math.min(rg.r1, range.r1) && (all || !some); r++) {
      if (kept(r)) all = false
      else some = true
    }
    return !some ? 'none' : all ? 'whole' : 'part'
  }
}

/**
 * The array formulas of a sheet that fill several cells: entered over a range (a dynamic array is not one: what it
 * fills is its result, and a cell typed in its way is the user's to type). One whose formula is gone is none.
 */
export function* arraysOf(d: SheetData): Generator<[number, Range]> {
  for (const [key, rg] of d.arrays) if ((rg.r1 > rg.r0 || rg.c1 > rg.c0) && !d.dynamic.has(key) && d.formulas.has(key)) yield [key, rg]
}

/** the ranges that are one formula: the arrays, and the what-if data tables */
function* blocksOf(d: SheetData): Generator<Range> {
  for (const [, rg] of arraysOf(d)) yield rg
  for (const { range } of dataTablesOf(d)) yield range
}

/**
 * The array formulas a change writes over, so that they are no more (by the key of their formula's cell). `changed`:
 * the cells it gives another content than they hold, the rest of what it writes does not count. `formula`: whether
 * what a cell gets is a formula. A change of the first cell's formula alone writes over nothing: it is the formula of
 * the whole range (a replacement in formulas makes one).
 */
export function writtenOver(d: SheetData, changed: number[], formula: (key: number) => boolean): [number, Range][] {
  const out: [number, Range][] = []
  if (!changed.length || arraysOf(d).next().done) return out
  const keys = Float64Array.from(changed).sort()
  for (const [key, rg] of arraysOf(d)) {
    for (const i of inside(keys, rg)) {
      if (keys[i] === key && formula(key)) continue
      out.push([key, rg])
      break
    }
  }
  return out
}

/** of `cells`, those that hold a result of an array formula over several cells, of a data table or of a pivot table: not for a replacement */
export function resultsAmong(d: SheetData, sheet: string, cells: { r: number; c: number }[], pivots: PivotInfo[]): Set<number> {
  const keys = Float64Array.from(cells, ({ r, c }) => r * MAX_COL + c).sort()
  const out = new Set<number>()
  // (the formula of an array is its own, not a result: it is skipped, or replaced in, as any formula)
  for (const [key, rg] of arraysOf(d)) for (const i of inside(keys, rg)) if (keys[i] !== key) out.add(keys[i])
  for (const { range } of dataTablesOf(d)) for (const i of inside(keys, range)) out.add(keys[i])
  for (const p of pivots) if (p.sheet === sheet) for (const i of inside(keys, p)) out.add(keys[i])
  return out
}

/**
 * Taking a change back where others work too: an array it brings back (`nextA`) comes back whole or not at all. Where
 * somebody has since filled a cell of its range that the change does not restore, the cells of the range are taken out
 * of `cells`, and stay as they are. `spilled`: the cell holds what a dynamic formula gave it, which nobody filled.
 */
export function wholeArrays(d: SheetData, cells: { key: number; nextA?: Range }[], spilled: (key: number) => boolean): void {
  if (!cells.some((c) => c.nextA)) return
  const keys = Float64Array.from(cells, (c) => c.key).sort()
  const restored = new Set(keys)
  const left = new Set<number>()
  for (const { nextA: rg } of cells) {
    if (!rg) continue
    let taken = false
    for (let r = rg.r0; r <= Math.min(rg.r1, d.rows.length - 1) && !taken; r++) {
      const row = d.rows[r]
      if (!row) continue
      for (let k = colAt(row, rg.c0); k < row.length && (row[k] as number) <= rg.c1 && !taken; k += 4) {
        const key = r * MAX_COL + (row[k] as number)
        taken = row[k + 1] !== T_EMPTY && !restored.has(key) && !spilled(key)
      }
    }
    if (taken) for (const i of inside(keys, rg)) left.add(keys[i])
  }
  if (!left.size) return
  let n = 0
  for (const c of cells) if (!left.has(c.key)) cells[n++] = c
  cells.length = n
}

/** why `edit` cannot be made to sheet `d` (undefined: it can) */
export function cutBy(d: SheetData, sheet: string, edit: CellEdit, tables: TableInfo[], pivots: PivotInfo[]): string | undefined {
  const mine = pivots.filter((p) => p.sheet === sheet)
  if (edit.kind === 'shift') {
    const { axis, at, n } = edit
    // (a table's header row names its columns: it goes with all of the table or not at all)
    if (axis === 'row' && n < 0 && tables.some((t) => t.sheet === sheet && t.headers && t.r0 >= at && t.r0 < at - n && t.r1 >= at - n)) return TABLE_HEADER
    const span = (rg: Range) => (axis === 'row' ? [rg.r0, rg.r1] : [rg.c0, rg.c1])
    // rows inserted inside a structure split it (before its first one they move it, after its last they miss it)
    const splits = (rg: Range) => at > span(rg)[0] && at <= span(rg)[1]
    const takes = (rg: Range) => span(rg)[0] < at - n && span(rg)[1] >= at
    for (const rg of blocksOf(d)) {
      // (deleted with all its cells, the formula goes with them: that is no part of it)
      if (n > 0 ? splits(rg) : takes(rg) && !(span(rg)[0] >= at && span(rg)[1] < at - n)) return ARRAY_PART
    }
    // (a pivot table cannot be deleted even whole: its definition would stay, over whatever moved into its place)
    const hit = mine.find(n > 0 ? splits : takes)
    return hit && (n < 0 && span(hit)[0] >= at && span(hit)[1] < at - n ? PIVOT_WHOLE : PIVOT_PART)
  }
  if (edit.kind === 'merge' || edit.kind === 'sort') {
    const hit = (rg: Range) => meets(rg, edit.range)
    // (nor is it sorted into the data)
    if (edit.kind === 'sort' && edit.range.r1 > edit.range.r0 && tables.some((t) => t.sheet === sheet && t.headers && hit({ ...t, r1: t.r0 }))) return TABLE_HEADER
    // (its cells are not cells to move or to join, all of them together neither)
    for (const rg of blocksOf(d)) if (hit(rg)) return edit.kind === 'merge' ? ARRAY_MERGE : ARRAY_SORT
    const R = edit.range
    const pivot = mine.find(hit)
    if (pivot) return pivot.r0 >= R.r0 && pivot.r1 <= R.r1 && pivot.c0 >= R.c0 && pivot.c1 <= R.c1 ? PIVOT_WHOLE : PIVOT_PART
    return edit.kind === 'merge' && tables.some((t) => t.sheet === sheet && hit(t)) ? TABLE_MERGE : undefined
  }
  if (edit.kind === 'cells' && !edit.cells.length) return undefined
  // (no structure to reach: the cells of a large edit are not gathered for nothing)
  if (!mine.length && blocksOf(d).next().done) return undefined
  let reach: Reach
  if (edit.kind === 'cells') reach = listed(edit.cells)
  else reach = written(edit.range, edit.kept)
  for (const rg of blocksOf(d)) if (reach(rg) === 'part') return ARRAY_PART
  for (const p of mine) {
    const how = reach(p)
    if (how !== 'none') return how === 'whole' ? PIVOT_WHOLE : PIVOT_PART
  }
  return undefined
}
