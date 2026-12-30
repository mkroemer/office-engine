/**
 * The selection of a sheet is a list of ranges, in the order they were made. One of them is the current one, with the
 * active cell: its fields are the selection's own, the others are `rest`. A selection made anew has no `rest`, so
 * whatever selects a cell or a range ends the others; whatever changes the current one (`{ ...sel, fr, fc }`) keeps them.
 */
import { joinRuns, overlaps, within, without } from '../../core/xlsx/areas'
import { MAX_COL, MAX_ROWS } from '../../core/xlsx/limits'
import type { Range, XlsxEditResult } from '../../core/xlsx/types'

export interface Area {
  /** the active cell: the corner the range was begun at, or where Enter and Tab went within it since (`from`) */
  ar: number
  ac: number
  fr: number
  fc: number
  /** the corner opposite `fr`, `fc`, once the active cell is another one */
  from?: { r: number; c: number }
  /** selected as whole columns / rows / the sheet (a header, Ctrl+Space…), not as the cells there are: a format goes to the columns / rows themselves */
  whole?: 'col' | 'row' | 'all'
}

export interface Selection extends Area {
  /** the other ranges, in the order they were made */
  rest?: Area[]
  /** the place of the current one among them all */
  at?: number
}

const alone = ({ rest: _, at: __, ...a }: Selection): Area => a

/** all ranges of a selection, in the order they were made */
export function areasOf(s: Selection): Area[] {
  if (!s.rest) return [s]
  const out = [...s.rest]
  out.splice(s.at ?? out.length, 0, alone(s))
  return out
}

/** the selection of these ranges, `at` the current one */
export function ofAreas(list: Area[], at = list.length - 1): Selection {
  const current = alone(list[at])
  return list.length === 1 ? current : { ...current, rest: list.filter((_, i) => i !== at).map(alone), at }
}

/** `s` with its current range replaced by `a` */
export const inPlace = (s: Selection, a: Area): Selection => (s.rest ? { ...alone(a), rest: s.rest, at: s.at } : a)

/** `s` with one more range, the current one from now on */
export const addArea = (s: Selection, a: Area): Selection => ofAreas([...areasOf(s), a])

/**
 * The ranges left when the cells of `hole` are taken out of `list` (`Ctrl`+click on a selected cell). `of`: the cells of
 * a range, a whole one to the end of a sheet. Undefined: not done. Whole columns (rows) are cut only by whole ones, and
 * the whole sheet by nothing: what was left of them otherwise would end at some row, and a format would stop there. Rows
 * that whole columns taken out go through (and columns whole rows do) stay as they are.
 */
export function takeOut(list: Area[], of: (a: Area) => Range, hole: Range, rows: number, cols: number, merges: Range[]): Area[] | undefined {
  const out: Area[] = []
  const wholeCols = hole.r0 <= 0 && hole.r1 >= MAX_ROWS - 1
  const wholeRows = hole.c0 <= 0 && hole.c1 >= MAX_COL - 1
  for (const a of list) {
    const had = of(a)
    if (!overlaps(had, hole)) {
      out.push(a)
      continue
    }
    const { whole } = a
    if (whole === 'all') return
    if (whole && !(whole === 'col' ? wholeCols : wholeRows)) {
      if (!wholeCols && !wholeRows) return
      out.push(a)
      continue
    }
    for (const g of whole ? without(had, hole) : cellsLeft(had, hole, merges)) {
      const fr = whole === 'col' ? Math.max(0, rows - 1) : g.r1
      const fc = whole === 'row' ? Math.max(0, cols - 1) : g.c1
      out.push({ ar: g.r0, ac: g.c0, fr, fc, ...(whole ? { whole } : {}) })
    }
  }
  return out
}

/**
 * What is left of the range of cells `had` beside `hole`, in pieces no merged cell reaches out of: a range is widened by
 * the merged cells it touches, so a piece that cut one would take back cells beside it, the ones taken out among them.
 */
function cellsLeft(had: Range, hole: Range, merges: Range[]): Range[] {
  let inside = merges.filter((m) => overlaps(m, had))
  // a merged cell the hole touches goes out whole
  let left = inside.filter((m) => overlaps(m, hole)).reduce((list, m) => list.flatMap((g) => without(g, m)), without(had, hole))
  inside = inside.filter((m) => !overlaps(m, hole))
  // one that a cut goes through is a range of its own (cutting it out may go through another: looked at again)
  const apart: Range[] = []
  for (;;) {
    const i = inside.findIndex((m) => left.some((g) => overlaps(g, m) && !(within(g, m.r0, m.c0) && within(g, m.r1, m.c1))))
    if (i < 0) return [...left, ...apart]
    const [m] = inside.splice(i, 1)
    left = left.flatMap((g) => without(g, m))
    apart.push({ r0: m.r0, c0: m.c0, r1: m.r1, c1: m.c1 })
  }
}

/**
 * Several ranges, after `n` rows (columns) from `at` were deleted: a range that had none but those goes from the list, so
 * that it does not become a cell nobody picked. All of them: the current one stays, as one range alone does.
 */
export function withoutDeleted(s: Selection, axis: 'row' | 'col', at: number, n: number): Selection {
  if (!s.rest) return s
  const list = areasOf(s)
  const left = list.filter((a) => {
    // (whole columns keep their rows, however many are deleted; whole rows their columns)
    if (a.whole === 'all' || a.whole === (axis === 'row' ? 'col' : 'row')) return true
    const ends = axis === 'row' ? [a.ar, a.fr, a.from?.r ?? a.ar] : [a.ac, a.fc, a.from?.c ?? a.ac]
    return Math.min(...ends) < at || Math.max(...ends) >= at + n
  })
  if (left.length === list.length) return s
  if (!left.length) return alone(s)
  const current = s.at ?? list.length - 1
  const kept = left.indexOf(list[current])
  // (`areasOf` makes the current one anew: it is not found by itself)
  const was = kept >= 0 ? kept : left.findIndex((a) => a.ar === s.ar && a.ac === s.ac && a.fr === s.fr && a.fc === s.fc)
  return ofAreas(left, was >= 0 ? was : left.length - 1)
}

/** `[a, b]` after `n` lines from `at` were put in (`n` > 0) or deleted; undefined: all of it was */
function runAfter(a: number, b: number, at: number, n: number): [number, number] | undefined {
  if (n >= 0) return [a >= at ? a + n : a, b >= at ? b + n : b]
  const end = at - n
  const [x, y] = [a < at ? a : a < end ? at : a + n, b < at ? b : b < end ? at - 1 : b + n]
  return y < x ? undefined : [x, y]
}

/**
 * Where the cells `list` of the sheet at `path` are after a change, for a command that was begun on them and is given
 * later (a dialog is open): they follow rows and columns put in and deleted, rows sorted and cells moved. Undefined: none
 * is left, or it is not known where they went.
 */
export function heldAfter(list: Range[], res: Pick<XlsxEditResult, 'relocated' | 'sorted' | 'keptRow'>, path: string | undefined): Range[] | undefined {
  const x = res.relocated
  if (!x) return list
  let out = list
  if (x.kind === 'shift' && x.sheet === path) {
    const rows = x.axis === 'row'
    // (the last data row of a table stays, emptied: what was in it is gone as well)
    const first = res.keptRow && rows ? x.at - 1 : x.at
    const end = (rows ? MAX_ROWS : MAX_COL) - 1
    out = list.flatMap((g) => {
      const [a, b] = rows ? [g.r0, g.r1] : [g.c0, g.c1]
      if (a <= 0 && b >= end) return [g]
      if (x.n < 0 && a >= first && b < x.at - x.n) return []
      const to = runAfter(a, b, x.at, x.n)
      if (!to || to[0] > end) return []
      return [rows ? { ...g, r0: to[0], r1: Math.min(end, to[1]) } : { ...g, c0: to[0], c1: Math.min(end, to[1]) }]
    })
  } else if (x.kind === 'sort' && x.sheet === path) {
    const at = x.range
    let to: number[] | undefined
    out = []
    for (const g of list) {
      if (!overlaps(g, at)) {
        out.push(g)
        continue
      }
      const [r0, r1, c0, c1] = [Math.max(g.r0, at.r0), Math.min(g.r1, at.r1), Math.max(g.c0, at.c0), Math.min(g.c1, at.c1)]
      // (all rows of it: whatever their order, they are the same cells)
      if (r0 === at.r0 && r1 === at.r1) {
        out.push(g)
        continue
      }
      if (!res.sorted) return undefined
      if (!to) {
        to = []
        for (const [i, was] of res.sorted.entries()) to[was] = i
      }
      const runs: [number, number][] = []
      for (let r = r0; r <= r1; r++) {
        const now = at.r0 + (to[r - at.r0] ?? r - at.r0)
        runs.push([now, now])
      }
      out.push(...without(g, { r0, c0, r1, c1 }), ...joinRuns(runs).map(([a, b]) => ({ r0: a, r1: b, c0, c1 })))
    }
  } else if (x.kind === 'move' && x.from === path) {
    out = list.flatMap((g) => {
      if (!overlaps(g, x.range)) return [g]
      const t = { r0: Math.max(g.r0, x.range.r0), c0: Math.max(g.c0, x.range.c0), r1: Math.min(g.r1, x.range.r1), c1: Math.min(g.c1, x.range.c1) }
      // (cells moved to another sheet are not the ones of this one)
      return [...without(g, x.range), ...(x.to === path ? [{ r0: t.r0 + x.dr, r1: t.r1 + x.dr, c0: t.c0 + x.dc, c1: t.c1 + x.dc }] : [])]
    })
  }
  return out.length ? out : undefined
}

/**
 * Cells something is asked for (a dialog, a menu, a comment being written), while the document goes on changing:
 * `XlsxStore.hold` keeps them where they are. No `cells`: none is left.
 */
export interface CellsHeld {
  /** the sheet, by its id (`XlsxStore.idOf`): a new sheet may be given the file name of a deleted one */
  sheet: string
  cells?: Range[]
}

/** the rows (or columns) of these ranges, as runs */
export const linesOf = (ranges: Range[], axis: 'row' | 'col') => joinRuns(ranges.map((g): [number, number] => (axis === 'row' ? [g.r0, g.r1] : [g.c0, g.c1])))

/** whether a command of the rows and columns menu is one on columns (else on rows) */
export const onColumns = (k: string) => k.startsWith('col') || k.endsWith('Cols') || k === 'delCol'

/** whether a click with these keys adds a range to the selection: `Ctrl`, `⌘` on a Mac (where `Ctrl`+click opens the menu) */
export const addsRange = (e: { ctrlKey: boolean; metaKey: boolean; shiftKey: boolean }, apple: boolean) => (apple ? e.metaKey : e.ctrlKey || e.metaKey) && !e.shiftKey

const isRange = (g: unknown) => {
  const x = g as Partial<Range> | null
  return !!x && [x.r0, x.c0, x.r1, x.c1].every((n) => Number.isInteger(n) && n! >= 0) && x.r0! <= x.r1! && x.c0! <= x.c1!
}

/** the ranges a collaborator says are selected, `own` where they say none that is one: what a peer says is checked before it is drawn */
export function peerRanges(said: unknown, own: Range, most: number): Range[] {
  const list = Array.isArray(said) ? (said.slice(0, most).filter(isRange) as Range[]) : []
  return list.length ? list : [own]
}
