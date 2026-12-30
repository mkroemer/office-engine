/** Where a group puts what it holds: the rule of DrawingML, for slides, documents and sheets */
import type { Box } from './types'

/**
 * A box of a group that is flipped or turned: where the group puts it, and how it is turned itself. The group turns
 * about its own centre; a flip mirrors where the box is, flips it, and turns it the other way.
 */
function turnedWith(b: Box, g: Box): Box {
  const gx = g.x + g.w / 2
  const gy = g.y + g.h / 2
  let dx = b.x + b.w / 2 - gx
  let dy = b.y + b.h / 2 - gy
  let rot = b.rot ?? 0
  let flipH = !!b.flipH
  let flipV = !!b.flipV
  if (g.flipH) {
    dx = -dx
    flipH = !flipH
    rot = -rot
  }
  if (g.flipV) {
    dy = -dy
    flipV = !flipV
    rot = -rot
  }
  const a = ((g.rot ?? 0) * Math.PI) / 180
  const out: Box = { x: gx + dx * Math.cos(a) - dy * Math.sin(a) - b.w / 2, y: gy + dx * Math.sin(a) + dy * Math.cos(a) - b.h / 2, w: b.w, h: b.h }
  rot = (((rot + (g.rot ?? 0)) % 360) + 360) % 360
  if (rot) out.rot = rot
  if (flipH) out.flipH = true
  if (flipV) out.flipV = true
  return out
}

/**
 * Where a group puts a box of one of its children. `frame` is the group's own place; `ch`: where its children's space
 * starts, and how much larger the group shows it. Of any one unit.
 */
export function throughGroup(b: Box, frame: Box, ch: { x: number; y: number; sx: number; sy: number }): Box {
  // a child turned in a group scaled more one way than the other: its sides scaled along their own directions (exact
  // for quarter turns; a box cannot be sheared, so between them it is the nearest box)
  const th = ((b.rot ?? 0) * Math.PI) / 180
  const kw = b.rot ? Math.hypot(ch.sx * Math.cos(th), ch.sy * Math.sin(th)) : ch.sx
  const kh = b.rot ? Math.hypot(ch.sx * Math.sin(th), ch.sy * Math.cos(th)) : ch.sy
  const mcx = frame.x + (b.x + b.w / 2 - ch.x) * ch.sx
  const mcy = frame.y + (b.y + b.h / 2 - ch.y) * ch.sy
  const placed: Box = { ...b, w: b.w * kw, h: b.h * kh, x: mcx - (b.w * kw) / 2, y: mcy - (b.h * kh) / 2 }
  return frame.rot || frame.flipH || frame.flipV ? turnedWith(placed, frame) : placed
}
