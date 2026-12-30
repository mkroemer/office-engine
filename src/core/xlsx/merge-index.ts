import type { Merge } from './types'

/**
 * The merged cells of a sheet by the rows they cover, built once: a page asks for those over its rows and looks at no
 * others. The merges sorted by their first row, and over them a tree of the greatest last row of each part: a part
 * that reaches no row asked for is skipped whole.
 */
export class MergeIndex {
  private sorted: { m: Merge; at: number }[]
  private last: Int32Array
  private size = 1

  constructor(merges: Merge[]) {
    this.sorted = merges.map((m, at) => ({ m, at })).sort((a, b) => a.m.r0 - b.m.r0)
    while (this.size < this.sorted.length) this.size *= 2
    this.last = new Int32Array(2 * this.size).fill(-1)
    this.sorted.forEach((e, i) => (this.last[this.size + i] = e.m.r1))
    for (let i = this.size - 1; i >= 1; i--) this.last[i] = Math.max(this.last[2 * i], this.last[2 * i + 1])
  }

  /** the merges with a row in [a, b], in the order the sheet lists them */
  over(a: number, b: number): Merge[] {
    // (those that start after b are the end of the sorted list)
    let lo = 0
    let hi = this.sorted.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (this.sorted[mid].m.r0 <= b) lo = mid + 1
      else hi = mid
    }
    const found: { m: Merge; at: number }[] = []
    const walk = (node: number, from: number, to: number) => {
      if (from >= lo || this.last[node] < a) return
      if (to - from === 1) {
        found.push(this.sorted[from])
        return
      }
      const half = (from + to) >> 1
      walk(2 * node, from, half)
      walk(2 * node + 1, half, to)
    }
    if (lo > 0) walk(1, 0, this.size)
    return found.sort((x, y) => x.at - y.at).map((e) => e.m)
  }
}
