/**
 * Where a line of text can stand beside the floating objects that text goes around. One rule for the pages of a PDF, the
 * cells of its tables, and (to come) the pages on screen. All lengths are px but the distances of a float (pt).
 */
import type { Float } from './types'

const PX = 96 / 72

/** a floating object where it stands */
export interface Placed {
  x: number
  y: number
  w: number
  h: number
  fl: Float
}

/**
 * Where a line from `top` (h high) can go in the column or cell that is `w` wide from `x`: the widest stretch the floats
 * leave of it, or below them. A float takes its frame and the distances around it, and the side of it that text does not
 * go on (w:wrapText): `x` of the result is measured from the column's.
 */
export function lineRoom(floats: readonly Placed[], x: number, w: number, top: number, h: number, column = w): { x: number; w: number; top: number } {
  const end = x + w
  let y = top
  for (let guard = 0; guard < 50; guard++) {
    let below = -Infinity
    const blocked: [number, number][] = []
    for (const f of floats) {
      const [dt, dr, db, dl] = f.fl.dist.map((d) => d * PX)
      if (y + h <= f.y - dt || y >= f.y + f.h + db) continue
      const from = f.x - dl
      const to = f.x + f.w + dr
      if (to <= x || from >= end) continue
      below = Math.max(below, f.y + f.h + db)
      if (f.fl.wrap === 'topAndBottom') {
        blocked.push([x, end])
        continue
      }
      // (text on one side only: the other one is taken as well. 'largest': on the side with more room)
      const side = f.fl.side === 'largest' ? (from - x >= end - to ? 'left' : 'right') : f.fl.side
      blocked.push([side === 'right' ? x : from, side === 'left' ? end : to])
    }
    if (!blocked.length) return { x: 0, w, top: y }
    blocked.sort((a, b) => a[0] - b[0])
    let best: [number, number] = [0, 0]
    let at = x
    for (const [a, b] of blocked) {
      if (a > at && a - at > best[1] - best[0]) best = [at, Math.min(a, end)]
      at = Math.max(at, b)
    }
    if (end - at > best[1] - best[0]) best = [at, end]
    // (a stretch narrower than an inch, or a third of a narrow column, is skipped: the line goes below the floats)
    if (best[1] - best[0] >= Math.min(96, column / 3)) return { x: best[0] - x, w: best[1] - best[0], top: y }
    if (!(below > y)) return { x: 0, w, top: y }
    y = below
  }
  return { x: 0, w, top: y }
}
