/** PPTX collaboration operations. Slides are addressed by part path (indexes move), shapes by element id. */
import type { TextSize } from '../core/pptx/fit'
import type { PParaSpec, ShapeOp } from '../core/pptx/types'

export type PSlideOp =
  | { op: 'add'; after: string | null; layout?: string }
  | { op: 'duplicate'; path: string; after?: string | null }
  | { op: 'delete'; path: string }
  | { op: 'move'; path: string; to: number }
  | { op: 'hide'; path: string; hidden: boolean }

import type { CommentOp } from './comments'

/**
 * What one operation changed on its slide, as content: the shapes it touched before and after it (their XML, null: no
 * such shape), the drawing order and the background when it changed them. An operation that takes another back
 * carries it (see `POp` revert).
 */
export interface PRec {
  path: string
  shapes: [key: string, before: string | null, after: string | null][]
  /** individual table cells (`a:tc`) changed when the rest of the graphic frame stayed the same */
  cells?: [key: string, r: number, c: number, before: string, after: string][]
  order?: { before: string[]; after: string[] }
  bg?: { before: string | null; after: string | null }
  /** the part of the slide's layout */
  layout?: { before: string | null; after: string | null }
}

/**
 * An operation says what it does, as content: a copy applies it with the slide as it is and nothing else it would have
 * to hold from before (the templates of the texts, the records of older operations, the keys of the images). A copy
 * that joined from a snapshot holds none of that, and does what the others do.
 */
export type POp =
  /** a comment set / deleted */
  | (CommentOp & { id: string })
  /**
   * Whole text of shape `sid`, or of its table cell `cell` (last writer wins per shape). `paras`: the edit as the view
   * made it, with references into the templates of the copy it was made in (they mean nothing elsewhere). `xml`: the
   * paragraphs it gives there (`a:p` elements), which is what is shared and what every copy writes. None (`[]`): the
   * edit did nothing where it was made (its shape was gone), and does nothing anywhere. `size`: what the text takes as
   * laid out where it was typed, which a shape that grows to its text gets in every copy (from revision 24).
   */
  | { t: 'text'; id: string; slide: string; sid: number; cell?: [number, number]; paras?: PParaSpec[]; xml?: string[]; size?: TextSize }
  /** shape edits; an inserted picture refers to its image by `key`, and by the part that holds it (`media`) */
  | { t: 'shapes'; id: string; slide: string; ops: (ShapeOp & { key?: string; media?: string })[] }
  | { t: 'image'; id: string; key: string; slide: string; bytes: Uint8Array; ext: string; svg?: Uint8Array }
  | { t: 'slides'; id: string; op: PSlideOp }
  /**
   * Puts the slide touched by op `target` back to its state before (`prev`) / after (`next`) it. `rec`: what `target`
   * changed, said by the copy that takes it back (null: it holds no record of it, and nothing is taken back anywhere).
   * `follows`: it was made by an editor whose undo stays through slide list changes (from revision 12).
   */
  | { t: 'revert'; id: string; target: string; which: 'prev' | 'next'; rec?: PRec | null; follows?: true }

/** the largest shape id (`cNvPr@id` is an xsd:unsignedInt; tools that read it as a signed 32-bit integer stop here) */
const MAX_SHAPE_ID = 0x7fffffff

/**
 * The id of a shape about to be inserted or duplicated, or of a new group, chosen once by whoever creates it (the client making the edit,
 * before the operation is shared) and carried in the operation: every replica, a rebase and `compact` use it. Counted
 * up on each replica (the slide's largest id + 1) two people inserting at once both got 4, and the next edit of one
 * of them ("move my new shape") hit the other's shape after the merge. 31 random bits: practically unique on a slide
 * (on a slide of 1000 shapes, an id is taken once in about 2 million inserts); the rare collision falls back to counting (`allocIds`).
 */
export function newShapeId(): number {
  const a = new Uint32Array(1)
  do crypto.getRandomValues(a)
  while ((a[0] & MAX_SHAPE_ID) === 0)
  return a[0] & MAX_SHAPE_ID
}

/** whether `x` (it comes from the room) has the shape of a record: told by the operation alone, so every copy answers alike */
export function readableRec(x: unknown): x is PRec {
  const str = (v: unknown) => typeof v === 'string'
  const strOrNull = (v: unknown) => v === null || str(v)
  const idx = (v: unknown) => typeof v === 'number' && Number.isInteger(v) && v >= 0
  // (`every` passes over the holes of a sparse list, which the codec carries: see each entry)
  const list = (v: unknown, is: (v: unknown) => boolean) => Array.isArray(v) && Array.from(v).every(is)
  const sides = (v: unknown, is: (v: unknown) => boolean) => !!v && typeof v === 'object' && is((v as { before?: unknown }).before) && is((v as { after?: unknown }).after)
  const r = x as Partial<PRec> | null
  return (
    !!r &&
    typeof r === 'object' &&
    str(r.path) &&
    list(r.shapes, (s) => Array.isArray(s) && str(s[0]) && strOrNull(s[1]) && strOrNull(s[2])) &&
    (!r.cells || list(r.cells, (c) => Array.isArray(c) && str(c[0]) && idx(c[1]) && idx(c[2]) && str(c[3]) && str(c[4]))) &&
    (!r.order || sides(r.order, (l) => list(l, str))) &&
    (!r.bg || sides(r.bg, strOrNull)) &&
    (!r.layout || sides(r.layout, strOrNull))
  )
}

/**
 * Whether a record holds a shape or a background that jumps to a slide (a link, a zoom): with a slide deleted it may
 * name one that is no more, and putting it back would leave the file naming nothing.
 */
export const jumps = (rec: PRec): boolean =>
  [...rec.shapes.flatMap(([, before, after]) => [before, after]), ...(rec.cells?.flatMap(([, , , before, after]) => [before, after]) ?? []), rec.bg?.before, rec.bg?.after].some(
    (x) => !!x && /hlinksldjump|sldZm|sectionZm|summaryZm/.test(x),
  )

export function transformP(op: POp, prior: POp): POp | null {
  if (prior.t === 'slides' && prior.op.op === 'delete') {
    // what was done to the slide is gone with it, taking it back too (a slide added since may have its file name)
    if (op.t === 'revert' && op.follows && op.rec != null && (!readableRec(op.rec) || op.rec.path === prior.op.path || jumps(op.rec))) return null
    if ('slide' in op && op.slide === prior.op.path) return null
    // a comment on the deleted slide: deleting the slide took its comments, one set at the same time would bring one back
    // (in the replicas that applied the deletion first it was left in the list, with no slide to be written to)
    if (op.t === 'comment' && op.c?.at && 'slide' in op.c.at && op.c.at.slide === prior.op.path) return null
  }
  return op
}

/** whether remote ops interact with pending local ones (→ rebase) */
export function conflictsP(pending: POp[], remote: POp[]): boolean {
  if (remote.some((o) => o.t === 'slides' || o.t === 'revert') || pending.some((o) => o.t === 'revert')) return true
  // the same comment set on both sides: the one sequenced first is applied first everywhere
  const cids = new Set(pending.flatMap((o) => (o.t === 'comment' ? [o.cid] : [])))
  if (remote.some((o) => o.t === 'comment' && cids.has(o.cid))) return true
  const mine = new Set(pending.flatMap((o) => ('slide' in o && o.t !== 'image' ? [o.slide] : [])))
  return remote.some((o) => 'slide' in o && o.t !== 'image' && mine.has(o.slide))
}
