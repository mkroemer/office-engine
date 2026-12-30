import { DIGIT_PX, fitNumber, isGeneral, NUMBER_PAD, numberRoom, type Fitted } from '../../core/xlsx/fit'

/** px size of a CSS font size ('11pt', px number), `base` when unset */
export const fontPx = (v: string | number | undefined, base: number) =>
  typeof v === 'string' && v.endsWith('pt') ? (parseFloat(v) * 4) / 3 : typeof v === 'number' ? v : base

/** a digit's width where nothing measures the font (no canvas: a server, a test): Calibri 11 pt has 7 px of its 14.7 */
const DIGIT = 0.48

let ctx: CanvasRenderingContext2D | null | undefined
/** widths of the characters of numbers, by font (a CSS font) */
const widths = new Map<string, Map<string, number>>()

/** a font arrived: the widths measured before it are the fallback's */
export const forgetWidths = () => widths.clear()

/**
 * Width in px of a number in `font`: the sum of its characters' (digits and signs are not kerned), each measured once.
 * Undefined where there is no canvas.
 */
function measured(text: string, font: string): number | undefined {
  if (ctx === undefined) ctx = typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d')
  if (!ctx) return undefined
  let table = widths.get(font)
  if (!table) {
    if (widths.size > 200) widths.clear()
    widths.set(font, (table = new Map()))
  }
  let w = 0
  for (const ch of text) {
    let x = table.get(ch)
    if (x === undefined) {
      ctx.font = font
      table.set(ch, (x = ctx.measureText(ch).width))
    }
    w += x
  }
  return w
}

/** a cell a number is shown in */
export interface NumberCell {
  /** its width and height in px, the width without what an indent (`indentOf`) or an icon takes */
  w: number
  h: number
  /** its number format */
  format: string | undefined
  /** the decimal sign numbers are shown with (default a point) */
  decimal?: string
  /** px of its font, the font (CSS), and that of the workbook */
  px: number
  font: string
  baseFont: string
  /** degrees its text is turned by (255: stacked) */
  rot?: number
  /** its tilted text goes out over the cells beside it (`tiltsOut`) */
  out?: boolean
  /** px at the sides that its text leaves free on the page: one, by itself */
  free?: number
  /** shown whole, as narrow as that takes (a cell that shrinks its text) */
  whole?: boolean
}

/**
 * A number as its cell shows it (`fitNumber`). The text is measured: the font a browser has for a sheet's is not always
 * as narrow. Where nothing measures (a server), a digit counts for the width Calibri gives it.
 */
export function fitCell(text: string, { w, h, format, px, font, baseFont, rot = 0, out, free = NUMBER_PAD, whole, decimal }: NumberCell): Fitted {
  const size = (s: string) => measured(s, font) ?? s.length * px * DIGIT
  if (whole && !rot) return size(text) > w - free ? { text, squeeze: Math.max(0.2, (w - free) / size(text)) } : { text }
  const room = numberRoom(w, h, rot, px * 1.2, out)
  if (rot) return fitNumber(text, room, room, rot === 255 ? (s) => s.length * px * 1.2 : size, isGeneral(format), DIGIT_PX, decimal)
  return fitNumber(text, room, w - free, size, isGeneral(format), measured('0', baseFont) ?? DIGIT_PX, decimal)
}
