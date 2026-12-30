/**
 * The review of a tracked move in a room (`t: 'review'` of `DocxOp`). It settles the move at both its ends, so of two
 * made at once, mixed, the text can go from one end by the first and from the other by the second, and be nowhere; or
 * come back at both. Such a review is therefore not made until the hub has ordered it (`DocxCollab.pessimistic`), and
 * it says only which moves and whether they are accepted: every copy works out what to do from the document as it is at
 * that point of the hub's order, the same in all of them. A move settled by then is left alone, by everybody.
 *
 * What the others did without having seen it (its author too, while it waited) is moved over it as over any change:
 * for that, applying it writes on it what it did (`rec`, see `Adapter.amends`) and which moves it settled (`settled`).
 *
 * A move settled stays settled: what was written without having seen the review can bring marks of it back (an undo of
 * typing writes the paragraph as it was, marks and all), which would leave one half of the move pending. Those are
 * reviewed as they come (`settle`).
 */
import type { DocxOp } from './docx'

export type ReviewOp = Extract<DocxOp, { t: 'review' }>

type Transform = (op: DocxOp, prior: DocxOp, seen: boolean) => DocxOp | null

/**
 * `merge`: the transform of two changes; `settle`: `op` with the marks it brings of the moves `names` accepted or
 * rejected. Returns the transform of any two ops (see `Adapter.transform`).
 */
export function withReviews(merge: Transform, settle: (op: DocxOp, names: readonly string[], accept: boolean) => DocxOp): Transform {
  return (op, prior, seen) => {
    const done = (o: DocxOp) => (o.t === 'review' && Array.isArray(o.rec) ? o.rec : [])
    if (op.t !== 'review') {
      if (prior.t !== 'review') return merge(op, prior, seen)
      let out: DocxOp | null = op
      for (const step of done(prior)) if (out) out = merge(out, step, seen)
      // (`seen`: `op` was made before the review, which was made from the document with it)
      return out && !seen && prior.settled?.length ? settle(out, prior.settled, prior.accept) : out
    }
    // (one not made yet is made wherever it lands, from the document there. `seen`: it is made, before `prior`: what it
    // did is carried over that, for the changes made after it)
    if (!seen || !done(op).length || prior.t === 'review') return op
    let past: DocxOp | null = prior
    const rec: DocxOp[] = []
    for (const step of done(op)) {
      const next: DocxOp | null = past ? merge(step, past, true) : step
      if (past) past = merge(past, step, false)
      if (next) rec.push(next)
    }
    return { ...op, rec }
  }
}
