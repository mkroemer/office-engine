/**
 * Where a floating object stands on its page: from the page, the margins, the column or its paragraph, at its offsets or
 * aligned in that frame. One rule for the pages of a PDF and for the pages on screen. All lengths are px. `even`: an even
 * one of facing pages, whose inside is on its right.
 */
import type { Float, PageSetup } from '../types'

const PX = 96 / 72

export function placeFloat(fl: Float, w: number, h: number, colX: number, colW: number, paraTop: number, s: Pick<PageSetup, 'w' | 'h' | 'ml' | 'mr' | 'mt' | 'mb'>, even = false): { x: number; y: number } {
  const W = s.w * PX
  const H = s.h * PX
  const ml = s.ml * PX
  const mr = s.mr * PX
  const mt = s.mt * PX
  const mb = s.mb * PX
  const across = { page: [0, W], margin: [ml, W - ml - mr], column: [colX, colW], character: [colX, colW], text: [colX, colW], char: [colX, colW], leftMargin: [0, ml], rightMargin: [W - mr, mr], insideMargin: even ? [W - mr, mr] : [0, ml], outsideMargin: even ? [0, ml] : [W - mr, mr] } as Record<string, [number, number]>
  const down = { page: [0, H], margin: [mt, H - mt - mb], paragraph: [paraTop, 0], line: [paraTop, 0], text: [paraTop, 0], topMargin: [0, mt], bottomMargin: [H - mb, mb], insideMargin: [0, mt], outsideMargin: [H - mb, mb] } as Record<string, [number, number]>
  const [hx, hw] = across[fl.hRel] ?? across.column
  const [vy, vh] = down[fl.vRel] ?? down.paragraph
  const al = (a: string | undefined, start: number, size: number, own: number, off: number) =>
    a === 'center' ? start + (size - own) / 2 : a === 'right' || a === 'bottom' || a === 'outside' ? start + size - own : a === 'left' || a === 'top' || a === 'inside' ? start : start + off
  let x = al(even && fl.hAlign === 'inside' ? 'right' : even && fl.hAlign === 'outside' ? 'left' : fl.hAlign, hx, hw, w, fl.x * PX)
  let y = al(fl.vAlign, vy, vh, h, fl.y * PX)
  // (a float of a paragraph stays on its page)
  if ((fl.vRel === 'paragraph' || fl.vRel === 'line' || fl.vRel === 'text') && y + h > H) y = Math.max(0, H - h)
  if (x + w > W && fl.hRel !== 'page') x = Math.max(0, W - w)
  return { x, y }
}
