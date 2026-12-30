/** Several ranges at once: what is left of one beside another, and the cells of all of them, each once. */
import type { Range } from './types'

export const within = (a: Range, r: number, c: number) => r >= a.r0 && r <= a.r1 && c >= a.c0 && c <= a.c1

/** whether two ranges share a cell */
export const overlaps = (a: Range, b: Range) => a.r0 <= b.r1 && b.r0 <= a.r1 && a.c0 <= b.c1 && b.c0 <= a.c1

/** what is left of `a` beside `hole`: the rows above and below it, then what is left and right of it */
export function without(a: Range, hole: Range): Range[] {
  if (!overlaps(a, hole)) return [a]
  const out: Range[] = []
  const r0 = Math.max(a.r0, hole.r0)
  const r1 = Math.min(a.r1, hole.r1)
  if (a.r0 < r0) out.push({ ...a, r1: r0 - 1 })
  if (a.c0 < hole.c0) out.push({ r0, r1, c0: a.c0, c1: hole.c0 - 1 })
  if (a.c1 > hole.c1) out.push({ r0, r1, c0: hole.c1 + 1, c1: a.c1 })
  if (a.r1 > r1) out.push({ ...a, r0: r1 + 1 })
  return out
}

/** the runs that hold the numbers of `runs` (each `[first, last]`), in order, none touching another */
export function joinRuns(runs: [number, number][]): [number, number][] {
  const out: [number, number][] = []
  for (const [a, b] of [...runs].sort((x, y) => x[0] - y[0])) {
    const last = out[out.length - 1]
    if (last && a <= last[1] + 1) last[1] = Math.max(last[1], b)
    else out.push([a, b])
  }
  return out
}

/** rows `r0`..`r1`, whose cells are those of the columns `cols` */
export interface Band {
  r0: number
  r1: number
  cols: [number, number][]
}

/** the cells of `ranges`, each once, as bands of rows from the top down */
export function bandsOf(ranges: Range[]): Band[] {
  const at = [...new Set(ranges.flatMap((g) => [g.r0, g.r1 + 1]))].sort((a, b) => a - b)
  const out: Band[] = []
  for (let i = 0; i + 1 < at.length; i++) {
    const cols = joinRuns(ranges.filter((g) => g.r0 <= at[i] && g.r1 >= at[i + 1] - 1).map((g): [number, number] => [g.c0, g.c1]))
    if (cols.length) out.push({ r0: at[i], r1: at[i + 1] - 1, cols })
  }
  return out
}
