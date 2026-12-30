/** Variable-size axis (rows or columns): default size + sparse overrides, O(log n) lookups. */
export class Axis {
  count = 0
  /** how many sizes were set: what was found from the sizes is found again when it moves on */
  version = 0
  private custom = new Map<number, number>()
  private keys: number[] = []
  private cum: number[] = [] // cumulative delta (size - def) up to and including keys[i]
  private dirty = false
  /** the runs of indexes that are not like the rest: shown ones where the rest are hidden, else hidden ones */
  private runs: [first: number, last: number][] = []
  private from = 0
  /** what the first `from` take, were they shown */
  private before = 0

  /** how much wider than in the sheet all of it is drawn (a sheet that shows its formulas); `own` and `set` are the sheet's */
  private factor = 1

  /**
   * `def`: the size of a row or column that says none. `rest`: that of one nothing was set for, 0 in a sheet that hides
   * the rows its file does not list (`zeroHeight`)
   */
  constructor(
    public def: number,
    private rest?: number,
  ) {}

  private get none(): number {
    return this.rest ?? this.def
  }

  get scale() {
    return this.factor
  }

  set scale(n: number) {
    if (n === this.factor) return
    this.factor = n
    this.version++
  }

  /** how many at the start are out of view (`FrozenPanes.top`): of no size here, whatever they are given */
  get skip() {
    return this.from
  }

  set skip(n: number) {
    if (n === this.from) return
    this.from = n
    this.version++
    this.dirty = true
  }

  /** the same axis with all of it in view and at the sheet's own sizes: the sheet as it is printed */
  whole(): Axis {
    if (!this.from && this.factor === 1) return this
    const all = new Axis(this.def, this.rest)
    all.count = this.count
    for (const [i, size] of this.custom) all.set(i, size)
    return all
  }

  set(i: number, size: number) {
    this.version++
    if (size === this.none) this.custom.delete(i)
    else this.custom.set(i, size)
    this.dirty = true
  }

  setRange(min: number, max: number, size: number) {
    const hi = Math.min(max, min + 20000)
    for (let i = min; i <= hi; i++) this.set(i, size)
  }

  private build() {
    if (!this.dirty) return
    this.keys = [...this.custom.keys()].sort((a, b) => a - b)
    let acc = 0
    this.cum = this.keys.map((k) => (acc += this.custom.get(k)! - this.none))
    this.runs = []
    for (const k of this.keys) {
      if (!this.custom.get(k) === !this.none) continue
      const run = this.runs[this.runs.length - 1]
      if (run && run[1] === k - 1) run[1] = k
      else this.runs.push([k, k])
    }
    this.dirty = false
    this.before = this.from ? this.start(this.from) : 0
  }

  /** the room it takes in the view: none when it is hidden, or out of view above or before the frozen ones */
  size(i: number): number {
    return i < this.from ? 0 : this.own(i) * this.factor
  }

  /** the size it has in the sheet, in view or not */
  own(i: number): number {
    return this.custom.get(i) ?? this.none
  }

  /** whether it is hidden (one that is only out of view is not) */
  hidden(i: number): boolean {
    return this.own(i) === 0
  }

  /** the first of the runs that does not end before `i` */
  private run(i: number): number {
    this.build()
    let lo = 0
    let hi = this.runs.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (this.runs[mid][1] < i) lo = mid + 1
      else hi = mid
    }
    return lo
  }

  /**
   * The first index from `i` on that takes room (Infinity: none does). A run of those that take none is passed over in
   * one step, however long it is: what goes over the rows or columns in view goes by this, `prev` and `shown`, and not
   * index by index. `from`: 0 for one that is only out of view to count as well.
   */
  next(i: number, from = this.from): number {
    const at = Math.max(i, from)
    // (the index first: asking for it builds the runs anew)
    const k = this.run(at)
    const run = this.runs[k]
    if (!this.none) return run ? Math.max(at, run[0]) : Infinity
    return run && run[0] <= at ? run[1] + 1 : at
  }

  /** the last index up to `i` that takes room (-1: none does) */
  prev(i: number): number {
    let k = this.run(i)
    let at = i
    const inRun = k < this.runs.length && this.runs[k][0] <= i
    if (!this.none) at = inRun ? i : k ? this.runs[--k][1] : -1
    else if (inRun) at = this.runs[k][0] - 1
    return at < this.from ? -1 : at
  }

  /** the indexes of `a`..`b` that take room */
  *shown(a: number, b: number): Generator<number> {
    for (let i = this.next(a); i <= b; i = this.next(i + 1)) yield i
  }

  /** Start offset of index i. */
  pos(i: number): number {
    this.build()
    return i <= this.from ? 0 : (this.start(i) - this.before) * this.factor
  }

  private start(i: number): number {
    let lo = 0
    let hi = this.keys.length - 1
    let k = -1
    while (lo <= hi) {
      const mid = lo + Math.floor((hi - lo) / 2)
      if (this.keys[mid] < i) {
        k = mid
        lo = mid + 1
      } else hi = mid - 1
    }
    return i * this.none + (k >= 0 ? this.cum[k] : 0)
  }

  /** one past the last index that is shown of those set, where the others are not (0 where they are) */
  end(): number {
    if (this.none) return 0
    this.build()
    for (let k = this.keys.length - 1; k >= 0; k--) if (this.custom.get(this.keys[k])) return this.keys[k] + 1
    return 0
  }

  total(): number {
    return this.pos(this.count)
  }

  /** Index containing offset px (clamped to [0, count-1]). */
  index(px: number): number {
    if (px <= 0 || Number.isNaN(px) || !Number.isSafeInteger(this.count)) return this.from < this.count ? this.from : 0
    let lo = 0
    let hi = Math.max(0, this.count - 1)
    while (lo < hi) {
      // Bitwise midpoints overflow at 2^31; large CSV axes intentionally exceed Excel's limits.
      const mid = lo + Math.ceil((hi - lo) / 2)
      if (this.pos(mid) <= px) lo = mid
      else hi = mid - 1
    }
    return lo
  }
}
