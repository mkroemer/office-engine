// Find in one sheet: the matches counted and those held, asked of the worker a slice at a time.

import type { FindMatch, FindPart, FindResult } from '../../core/xlsx/types'

/** the matches held at once, as many as the worker returns: the others are asked for when they are gone to */
export const FIND_HELD = 20_000
/** the worker searches for about this long at a time (ms): between two slices it does what else is asked */
const FIND_SLICE = 50

/** a count of the matches, as far as it has gone, and a window of them */
export interface FindState {
  total: number
  /** the rows counted: all those before this one */
  rows: number
  done: boolean
  /** the matches held are those from the `from`th on */
  from: number
  matches: FindMatch[]
}

export interface FinderIO {
  search(part: FindPart): Promise<FindResult>
  /** changes with every change of the sheet's cells or rows, whoever made it */
  stamp(): number
  /** changes when rows have come in */
  extent(): string
  /** the match the user is at */
  at(): number
  show(state: FindState): void
  /** a moment before the sheet is counted again, so that a run of changes is counted once */
  pause(): Promise<void>
}

/**
 * A count is of the sheet as it was while it was made. Rows that somebody inserts or deletes meanwhile move the others
 * under it, so that some are counted twice or not at all: a count made over a change is made again. It is never broken
 * off for one, so that a sheet that keeps changing is still counted, and what is shown is the last count completed.
 */
export class Finder {
  /** what is shown: the first count as it goes, then the last one completed */
  private shown?: FindState
  private stopped = false
  private woken?: () => void
  /** the match asked for last, and the look for it: one goes on until it has what is asked for by then */
  private want = 0
  private fetching?: Promise<void>

  constructor(private io: FinderIO) {}

  stop() {
    this.stopped = true
    this.wake()
  }

  /** told that the sheet changed or rows came in */
  wake() {
    this.woken?.()
    this.woken = undefined
  }

  private async until(is: () => boolean) {
    while (!this.stopped && !is()) await new Promise<void>((r) => (this.woken = r))
  }

  private publish() {
    if (!this.stopped && this.shown) this.io.show({ ...this.shown })
  }

  async run() {
    for (let first = true; !this.stopped; first = false) {
      const stamp = this.io.stamp()
      const count: FindState = { total: 0, rows: 0, done: false, from: Math.max(0, this.io.at() - FIND_HELD / 2), matches: [] }
      if (first) this.shown = count
      while (!count.done) {
        // (the list held goes on where it ends at the last match counted, or has yet to reach its first)
        const held = count.matches
        const open = count.from + held.length >= count.total && held.length < FIND_HELD
        const extent = this.io.extent()
        const res = await this.io.search({ ms: FIND_SLICE, r0: count.rows, from: Math.max(0, count.from + held.length - count.total), limit: open ? FIND_HELD - held.length : 0 })
        if (this.stopped) return
        // (not to a list that was swapped meanwhile for the matches somewhere else)
        if (count.matches === held && res.matches.length) count.matches = held.concat(res.matches)
        // (nothing new to search yet: rows are still to come)
        const waits = !res.done && res.rows === count.rows
        count.total += res.total
        count.rows = res.rows
        count.done = res.done
        if (first) this.publish()
        if (waits) await this.until(() => this.io.extent() !== extent)
      }
      // (fewer matches than the user was at: the last ones are held)
      if (!count.matches.length && count.total) {
        count.from = Math.max(0, count.total - FIND_HELD)
        const matches = await this.window(count.from, count.rows)
        if (!matches) return
        count.matches = matches
      }
      this.shown = count
      this.publish()
      await this.until(() => this.io.stamp() !== stamp)
      if (!this.stopped) await this.io.pause()
    }
  }

  /** the matches from the `from`th on, of those in the rows before `rows`; undefined: no longer wanted */
  private async window(from: number, rows: number): Promise<FindMatch[] | undefined> {
    const out: FindMatch[] = []
    for (let r0 = 0, skip = from; ; ) {
      const res = await this.io.search({ ms: FIND_SLICE, r0, from: skip, limit: FIND_HELD - out.length })
      if (this.stopped) return
      for (const m of res.matches) out.push(m)
      skip = Math.max(0, skip - res.total)
      if (out.length >= FIND_HELD || res.done || res.rows === r0 || res.rows >= rows) return out
      r0 = res.rows
    }
  }

  /**
   * The `i`th match of those shown: held, or asked for. Undefined when there is none, or another was asked for since
   * (then that one is the answer to who asked for it).
   */
  async matchAt(i: number): Promise<FindMatch | undefined> {
    this.want = i
    const held = () => this.shown?.matches[i - this.shown.from]
    if (!held()) await (this.fetching ??= this.fetch().finally(() => (this.fetching = undefined)))
    return this.want === i ? held() : undefined
  }

  private async fetch() {
    for (;;) {
      const i = this.want
      const shown = this.shown
      if (this.stopped || !shown || i < 0 || i >= shown.total || shown.matches[i - shown.from]) return
      // (those about it: before it when the way is up)
      const from = i < shown.from ? Math.max(0, i - FIND_HELD + 1) : i
      const matches = await this.window(from, shown.rows)
      if (!matches) return
      // (another count was completed meanwhile: its own list is looked at)
      if (this.shown !== shown) continue
      shown.from = from
      shown.matches = matches
      this.publish()
      if (this.want === i && !shown.matches[i - from]) return
    }
  }
}
