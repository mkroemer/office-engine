/**
 * What the commands of the editor can do with an element of a slide, told by the model: a button that is enabled here
 * changes something, and `editShapes` (edit.ts) does it to the same shapes.
 */
import { LINE_GEOMS } from './geometry'
import type { SlideEl, SlideModel, TextBody } from './types'

// (the elements of each shape, found once for a model: asked of every selected shape at every render)
const byTop = new WeakMap<SlideModel, Map<number, SlideEl[]>>()
function elsOf(model: SlideModel | undefined, top: number): SlideEl[] {
  if (!model) return []
  let held = byTop.get(model)
  if (!held) {
    byTop.set(model, (held = new Map()))
    for (const e of model.els) {
      if (e.top === undefined) continue
      const list = held.get(e.top)
      if (list) list.push(e)
      else held.set(e.top, [e])
    }
  }
  return held.get(top) ?? []
}

export interface Takes {
  /** a fill: of a shape or a picture, of a group each it holds. A table, a chart or a diagram has none of its own */
  fill: boolean
  /** an outline: color, weight and dash (a line has these and no fill) */
  line: boolean
  /** turning and flipping: not of a graphic frame (a table, a chart, a diagram) */
  turn: boolean
  /** the ids of the text boxes a vertical alignment is set on (of a group each it holds) */
  texts: number[]
}

export function takes(model: SlideModel | undefined, top: number): Takes {
  const frame = !!model?.frames?.includes(top)
  const els = frame ? [] : elsOf(model, top).filter((e) => !e.framed)
  return {
    fill: els.some((e) => e.t === 'pic' || (e.t === 'shape' && !LINE_GEOMS.has(e.geom))),
    line: els.some((e) => e.t === 'pic' || e.t === 'shape'),
    turn: !!model && !frame,
    texts: els.flatMap((e) => (e.t === 'shape' && e.sid !== undefined && e.text ? [e.sid] : [])),
  }
}

/** the texts a format of the element `top` goes to: of a shape, of those a group holds, of a table's cells */
export function textsIn(model: SlideModel | undefined, top: number): TextBody[] {
  return elsOf(model, top).flatMap((e) => {
    if (e.t === 'shape') return e.sid !== undefined && e.text ? [e.text] : []
    if (e.t === 'table' && e.sid !== undefined) return e.rows.flatMap((r) => r.cells.flatMap((c) => (c.text && !c.hidden ? [c.text] : [])))
    return []
  })
}
