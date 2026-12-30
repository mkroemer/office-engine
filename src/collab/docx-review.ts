/** Tracked changes accepted or rejected, told as what was taken out and what was only marked: see `DocxCollab.onCommit`. */

import type { Inline, Paragraph } from '../core/docx/types'
import type { DocxCommit } from '../react/docx/DocxEditor'
import { cutOf, type Cut } from '../react/docx/merge'
import { goesWith } from '../core/docx/spec'
import { normalize, plen, type RRun } from '../react/edit/rich'
import { asOne, pieces, type Splice } from './docx-text'

/** a run or, without one, the place between two paragraphs */
interface Piece {
  run?: Inline
  n: number
  text: string
  /** all but the text, and without what a review takes off */
  key: string
  bare: string
}

function piecesOf(paras: Paragraph[]): Piece[] {
  return paras.flatMap((p, i) => {
    const runs = p.runs.map((run): Piece => {
      const { text: _t, src: _s, ...look } = run as Inline & { text?: string }
      const { tc: _c, other: _o, sides: _d, result: _r, rp: _p, ...bare } = look as Record<string, unknown>
      const text = run.t === 'text' ? run.text : ''
      return { run, n: plen([run as RRun]), text, key: JSON.stringify(look), bare: JSON.stringify(run.t === 'text' ? bare : { ...bare, text: _t }) }
    })
    const start = JSON.stringify([p.pid, !!p.pb])
    return i ? [{ n: 1, text: '', key: start, bare: start }, ...runs.filter((r) => r.n)] : runs.filter((r) => r.n)
  })
}

/** what was taken out of `before` to get `next`, when that is its changes accepted (or rejected), all or some of them */
function takenOut(before: Piece[], next: Piece[], accept: boolean): Cut[] | undefined {
  const out: Cut[] = []
  let [j, o, at] = [0, 0, 0]
  for (const b of before) {
    const goes = b.run?.tc ? goesWith(b.run.tc, accept) : !b.run
    for (let i = 0; i < b.n; ) {
      const to = next[j]
      const left = to ? to.n - o : 0
      // (one that goes, one character at a time: some of it may have stayed)
      const n = goes ? 1 : Math.min(b.n - i, left)
      const same = !!to && !b.run === !to.run && (goes ? b.key === to.key : b.bare === to.bare) && b.text.slice(i, i + n) === to.text.slice(o, o + n)
      if (same) {
        o += n
        if (o === to.n) [j, o] = [j + 1, 0]
      } else if (goes) {
        const last = out[out.length - 1]
        if (last && last[0] + last[1] === at) last[1]++
        else out.push([at, 1, 0])
      } else return undefined
      i += n
      at += n
    }
  }
  return j === next.length ? out : undefined
}

/**
 * What a review of `before` that made `next` replaced, or the undo of one: the places of the text that went, or came
 * back, in the paragraphs as one text (one character between two). Undefined: it is another change.
 */
export function reviewCuts(before: Paragraph[], next: Paragraph[]): Cut[] | undefined {
  const tracked = (ps: Paragraph[]) => ps.some((p) => p.end || p.br?.tc || p.runs.some((r) => r.tc))
  if (!tracked(before) && !tracked(next)) return undefined
  if (before[0].pid !== next[0].pid) return undefined
  const [a, b] = [piecesOf(before), piecesOf(next)]
  const gone = takenOut(a, b, true) ?? takenOut(a, b, false)
  if (gone) return gone
  let grown = 0
  return (takenOut(b, a, true) ?? takenOut(b, a, false))?.map(([at, n]): Cut => {
    grown += n
    return [at - (grown - n), 0, n]
  })
}

/** as many changes as one op says that it left text between them (`Kept`) */
const MOST = 1000

/** the text of `runs` in each of `ranges`, in order and apart from each other */
const within = (runs: Inline[], ranges: [from: number, to: number][]) => pieces(runs, ranges.flat()).filter((_, i) => i % 2)

/** `runs` after the changes `some`, made one after the other */
function made(runs: Inline[], some: Splice[]): Inline[] {
  let grown = 0
  const left = pieces(runs, some.flatMap((p) => {
    const at = p.at - grown
    grown += plen(p.ins as RRun[]) - p.del
    return [at, at + p.del]
  }))
  const out = left.flatMap((rs, i) => (i % 2 ? some[(i - 1) / 2].ins : rs))
  return normalize(out as RRun[]) as Inline[]
}

/** where the text of `a` has another look in `b`, which has the same text */
function relook(a: Inline[], b: Inline[]): Splice[] {
  const ranges: [number, number][] = []
  const looks = (runs: Inline[]) => runs.map((r) => [plen([r as RRun]), JSON.stringify(r.t === 'text' ? { ...r, text: '' } : r)] as const).filter(([n]) => n)
  const [x, y] = [looks(a), looks(b)]
  let [i, j, n, m, at] = [0, 0, 0, 0, 0]
  let open = -1
  while (i < x.length && j < y.length) {
    const step = Math.min(x[i][0] - n, y[j][0] - m)
    const same = x[i][1] === y[j][1]
    if (!same && open < 0) open = at
    if (same && open >= 0) {
      ranges.push([open, at])
      open = -1
    }
    at += step
    if ((n += step) === x[i][0]) [i, n] = [i + 1, 0]
    if ((m += step) === y[j][0]) [j, m] = [j + 1, 0]
  }
  if (open >= 0) ranges.push([open, at])
  const texts = within(b, ranges)
  return ranges.map(([from, to], i) => ({ at: from, del: to - from, ins: texts[i], look: true }))
}

/**
 * The same of one paragraph, as changes of its text to be made one after the other: the marks taken off (or put back),
 * and the text that went (or came back), each at its own places, so that what somebody types between them stays there.
 * Undefined: it is another change, or one place only.
 */
export function reviewSteps(before: Paragraph, next: Paragraph): { splice: Splice; runs: Inline[] }[] | undefined {
  const cuts = reviewCuts([before], [next])
  if (!cuts) return undefined
  const gone = cuts.some(([, del]) => del)
  let grown = 0
  const taken = cuts.map(([at, del, ins]): Splice => {
    const p = { at: at + grown, del, ins: [] }
    grown += ins - del
    return p
  })
  // the text with all the places in it: with the look it had, and with the one it has now
  const [short, long] = gone ? [next.runs, before.runs] : [before.runs, next.runs]
  const texts = within(long, cuts.map(([at, del, ins], i) => (gone ? [at, at + del] : [taken[i].at, taken[i].at + ins])))
  if (!gone) taken.forEach((p, i) => (p.ins = texts[i]))
  const back = cuts.map(([at], i): Splice => ({ at: gone ? at : taken[i].at, del: 0, ins: texts[i] }))
  const full = made(short, back)
  const looks = gone ? relook(before.runs, full) : relook(full, next.runs)
  const steps = gone ? [looks, taken] : [taken, looks]
  if (looks.length + taken.length < 2) return undefined
  const out: { splice: Splice; runs: Inline[] }[] = []
  let runs = before.runs
  for (const step of steps)
    for (let i = 0; i < step.length; i += MOST) {
      const some = step.slice(i, i + MOST)
      const [first, last] = [some[0], some[some.length - 1]]
      const after = made(runs, some)
      const upto = last.at + plen(last.ins as RRun[])
      out.push({ splice: asOne({ at: 0, del: 0, ins: [] } as Splice, some, within(after, [[first.at, upto]])[0]), runs: after })
      runs = after
    }
  return out
}

/**
 * What the edit `c` says it replaced, in its paragraphs as one text (`before`, `next`: with the other parts of them, see
 * `wholeParas`); of changes accepted or rejected each is its own. Undefined: the texts tell.
 */
export function cutsOf(before: Paragraph[], next: Paragraph[], c: Extract<DocxCommit, { kind: 'paras' }>): Cut[] | undefined {
  const size = (ps: Paragraph[]) => ps.reduce((n, p) => n + plen(p.runs as RRun[]) + 1, 0)
  const at = before.indexOf(c.before[0])
  const from = size(before.slice(0, at))
  const cuts = c.cuts?.map(([x, del, ins]): Cut => [from + x, del, ins]) ?? (c.keep && cutOf(before, next, [c.keep[0] + from, c.keep[1] + size(before.slice(at + c.before.length))]))
  return cuts ?? (c.over ? undefined : reviewCuts(before, next))
}
