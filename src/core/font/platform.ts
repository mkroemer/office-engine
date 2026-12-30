/**
 * Text measured by the platform, for text no font file serves on a page the platform itself paints: a browser draws
 * it in an installed font, and a canvas tells how wide it is in that font. There is no file, so such a page is no
 * PDF of the library's own.
 */

export interface PlatformText {
  text: string
  /** a CSS font-family list */
  font: string
  /** px */
  size: number
  weight: 400 | 700
  italic: boolean
}

export interface PlatformMeasure {
  /** where each cluster starts in the text (UTF-16), ascending */
  clusters: number[]
  /** how far each cluster moves the pen, in the unit of `size` */
  advances: number[]
  ascent: number
  descent: number
}

/** May answer later (a measurer on another thread): the layout awaits it. */
export type PlatformMeasurer = (t: PlatformText) => PlatformMeasure | Promise<PlatformMeasure>

/** what a 2D canvas context is used for here */
export interface MeasuringContext {
  font: string
  fontKerning?: string
  textRendering?: string
  measureText(text: string): { width: number; fontBoundingBoxAscent?: number; fontBoundingBoxDescent?: number }
}

/** words and characters remembered (a sheet repeats the same ones thousands of times) */
const MAX_CACHED = 20_000
/** text of one code unit to a cluster: no segmenter is asked (most of a sheet's) */
const ASCII = /^[\x20-\x7e\t\n]*$/
/** what is not kerned (as the numbers of a cell are measured, `draw.ts`): a number is as wide as its characters */
const NUMERIC = /^[\d.,:;+\-%()/$#]+$/

/**
 * A word measured as the sum of its characters here (a number, or numbers a no-break space groups), so that it has to
 * be drawn without kerning: with it a browser would end "111111" some pixels short of where "888888" ends.
 */
export function unkerned(word: string): boolean {
  const pieces = word.split(/\s/).filter((p) => p.length > 1)
  return pieces.length > 0 && pieces.every((p) => NUMERIC.test(p))
}

function context(): MeasuringContext | undefined {
  try {
    if (typeof OffscreenCanvas !== 'undefined') return (new OffscreenCanvas(1, 1).getContext('2d') as MeasuringContext | null) ?? undefined
    if (typeof document !== 'undefined') return (document.createElement('canvas').getContext('2d') as MeasuringContext | null) ?? undefined
  } catch {
    // no canvas here
  }
  return undefined
}

type Segmenter = new (locale?: string, options?: { granularity: 'grapheme' }) => { segment(text: string): Iterable<{ segment: string; index: number }> }

/** where the clusters of `text` start: graphemes, else code points with their combining marks */
function clusterStarts(text: string): number[] {
  const S = (Intl as unknown as { Segmenter?: Segmenter }).Segmenter
  if (S) return Array.from(new S(undefined, { granularity: 'grapheme' }).segment(text), (s) => s.index)
  return Array.from(text.matchAll(/\P{M}\p{M}*|\p{M}+/gu), (m) => m.index)
}

/**
 * A measurer on a canvas; undefined where there is none (a server): text no file serves is then set in Helvetica.
 *
 * A canvas is slow to ask (some 20 µs), and a sheet has its hundreds of thousands of numbers, nearly all different. So
 * each character is measured once in a font, and a word once (kerning inside it is in its width); its clusters share
 * that width as their characters are wide. A number is not asked for at all.
 */
export function canvasMeasurer(ctx: MeasuringContext | undefined = context()): PlatformMeasurer | undefined {
  if (!ctx) return undefined
  const fonts = new Map<string, { line: { ascent: number; descent: number }; chars: Map<string, number> }>()
  const words = new Map<string, number>()
  const remember = <T>(map: Map<string, T>, key: string, value: T) => {
    if (map.size >= MAX_CACHED) map.delete(map.keys().next().value!)
    map.set(key, value)
    return value
  }
  return ({ text, font, size, weight, italic }) => {
    const css = `${italic ? 'italic ' : ''}${weight} ${size}px ${font}`
    let used = false
    const width = (piece: string) => {
      if (!used) {
        // (a list the canvas cannot read leaves its font as it was: not the one measured before)
        ctx.font = `${size}px sans-serif`
        ctx.font = css
        ctx.fontKerning = 'normal'
        // (widths in fractions of a pixel on every system, as the picture asks for them: `draw/svg.ts`)
        ctx.textRendering = 'geometricPrecision'
        used = true
      }
      return ctx.measureText(piece).width
    }
    let of = fonts.get(css)
    if (!of) {
      width('x')
      const m = ctx.measureText('x')
      // (the line metrics of Arial, as the built-in Helvetica is given, where the canvas tells none)
      of = remember(fonts, css, { line: { ascent: m.fontBoundingBoxAscent ?? 0.905 * size, descent: m.fontBoundingBoxDescent ?? 0.212 * size }, chars: new Map() })
    }
    const ascii = ASCII.test(text)
    const clusters = ascii ? Array.from({ length: text.length }, (_, i) => i) : clusterStarts(text)
    const at = (k: number) => clusters[k] ?? text.length
    const advances: number[] = []
    const space = (k: number) => /^\s/.test(text[clusters[k]])
    for (let i = 0; i < clusters.length; ) {
      // a piece: a word, or one white space
      let j = i + 1
      if (!space(i)) while (j < clusters.length && !space(j)) j++
      let sum = 0
      for (let k = i; k < j; k++) {
        const c = text.slice(at(k), at(k + 1))
        const w = of.chars.get(c) ?? remember(of.chars, c, width(c))
        advances.push(w)
        sum += w
      }
      const piece = text.slice(at(i), at(j))
      if (j - i > 1 && !NUMERIC.test(piece)) {
        const key = `${css}\n${piece}`
        const whole = words.get(key) ?? remember(words, key, width(piece))
        for (let k = i; k < j; k++) advances[k] = sum > 0 ? (advances[k] * whole) / sum : whole / (j - i)
      }
      i = j
    }
    return { clusters, advances, ...of.line }
  }
}
