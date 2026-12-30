/** the color of a WordArt text the file gives none (silver, that of Word's watermarks) */
export const ART_COLOR = '#c0c0c0'

/**
 * The lines of a WordArt text in a shape `h` high: the size of each, and its baseline from the middle of the shape. The
 * shape is shared by the lines, an empty one too; a line is 1.1 of its size high, its baseline a third of the size below its middle.
 */
export function artLines(text: string, h: number): { text: string; size: number; base: number }[] {
  const all = text.split('\n', 100)
  const each = h / all.length
  const size = each / 1.1
  return all.flatMap((t, i) => (t.trim() ? [{ text: t.trim(), size, base: (i + 0.5) * each - h / 2 + size * 0.35 }] : []))
}
