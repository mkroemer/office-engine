/**
 * The parts of a PDF file that pdf.js asks for, each kept until it has come. pdf.js waits for a part without a time
 * limit and never asks for it again, so a part that fails is asked for again here: a few times with a growing pause,
 * then given up (`fault` says why) until something asks once more: the reader (`retry`), a page scrolled to (`nudge`),
 * something that needs the file (`guard`). Whenever it comes, what waits for it goes on.
 */
import { SourceError, type SourceFault } from '../../core/source'

/** a `SourceFault`, or a file that could not be read otherwise */
export type Fault = SourceFault | 'unread'

export const faultOf = (e: unknown): Fault => (e instanceof SourceError ? e.fault : 'unread')

/** the faults that may pass on their own: the others are not asked about again unless somebody does */
const PASSING = new Set<Fault>(['network', 'server', 'unread'])
/** the pauses before a part is asked for again (ms) */
const PAUSES = [1000, 2000, 4000]
/** pages scrolled to ask again no more often than this (ms) */
const NUDGE_MS = 3000

interface Part {
  begin: number
  end: number
  tries: number
  busy: boolean
  timer?: ReturnType<typeof setTimeout>
  /** given up */
  fault?: Fault
  waiting: ((bytes: Uint8Array) => void)[]
}

export class Ranges {
  private parts = new Map<string, Part>()
  private watchers = new Set<() => void>()
  private guards = new Set<(e: Error) => void>()
  private closed = false
  private asked = 0

  constructor(
    private read: (begin: number, end: number) => Promise<Uint8Array>,
    private pauses = PAUSES,
    private nudgeMs = NUDGE_MS,
  ) {}

  /** the bytes [begin, end): does not reject, and once the file is closed does not settle (nothing is left to tell) */
  get(begin: number, end: number): Promise<Uint8Array> {
    return new Promise((resolve) => {
      if (this.closed) return
      const key = `${begin}-${end}`
      const have = this.parts.get(key)
      if (have) return void have.waiting.push(resolve)
      const part: Part = { begin, end, tries: 0, busy: false, waiting: [resolve] }
      this.parts.set(key, part)
      this.ask(part)
    })
  }

  private ask(part: Part) {
    clearTimeout(part.timer)
    part.busy = true
    part.fault = undefined
    this.asked = Date.now()
    this.changed()
    this.read(part.begin, part.end).then(
      (bytes) => {
        if (this.closed) return
        this.parts.delete(`${part.begin}-${part.end}`)
        // (each its own copy: pdf.js hands the buffer on to its worker)
        part.waiting.forEach((resolve, i) => resolve(i < part.waiting.length - 1 ? bytes.slice() : bytes))
        this.changed()
      },
      (e) => {
        if (this.closed) return
        part.busy = false
        const fault = faultOf(e)
        const pause = PASSING.has(fault) ? this.pauses[part.tries++] : undefined
        if (pause !== undefined) part.timer = setTimeout(() => this.ask(part), pause)
        else {
          part.fault = fault
          for (const give of this.guards) give(e as Error)
        }
        this.changed()
      },
    )
  }

  /** why a part was given up, while one is */
  fault = (): Fault | null => {
    for (const p of this.parts.values()) if (p.fault) return p.fault
    return null
  }

  subscribe = (watch: () => void): (() => void) => {
    this.watchers.add(watch)
    return () => void this.watchers.delete(watch)
  }

  private changed() {
    for (const w of this.watchers) w()
  }

  /** every part not being asked for now is, from the start of its tries */
  retry = () => {
    for (const p of this.parts.values()) {
      if (p.busy) continue
      p.tries = 0
      this.ask(p)
    }
  }

  /** one more try of the parts given up, not sooner than a while after the last request */
  nudge() {
    if (!this.fault() || Date.now() - this.asked < this.nudgeMs) return
    for (const p of this.parts.values()) {
      if (!p.fault) continue
      p.tries = this.pauses.length
      this.ask(p)
    }
  }

  /**
   * `work`, which may wait for any part of the file: rejects with the fault when a part is given up meanwhile (those
   * given up before are tried again first), so that nothing the reader asked for waits without end.
   */
  guard<T>(work: () => Promise<T>): Promise<T> {
    if (this.closed) return Promise.reject(new Error('Document closed'))
    for (const p of this.parts.values()) {
      if (!p.fault) continue
      p.tries = 0
      this.ask(p)
    }
    return new Promise<T>((resolve, reject) => {
      const give = (e: Error) => {
        this.guards.delete(give)
        reject(e)
      }
      this.guards.add(give)
      work().then(
        (v) => {
          this.guards.delete(give)
          resolve(v)
        },
        (e) => give(e as Error),
      )
    })
  }

  close() {
    this.closed = true
    for (const p of this.parts.values()) clearTimeout(p.timer)
    this.parts.clear()
    this.watchers.clear()
    for (const give of this.guards) give(new Error('Document closed'))
  }
}
