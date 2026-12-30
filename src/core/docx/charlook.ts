/** The looks of characters that no property of a font or of CSS gives by itself: the page and the PDF draw them from the same numbers. */
import { BLACK_INK, WHITE_INK } from '../color'
import type { RunStyle } from './types'

/** what an effect (w:outline, w:shadow, w:emboss, w:imprint) makes of the letters */
export interface Effect {
  /** the letters are only a line along their edges; how wide, em */
  line?: number
  /** the color of the letters in place of their own */
  ink?: string
  /** the letters once more under them: how far right and down (em), in which color */
  under?: [number, number, string][]
}

/**
 * What of its font's pairs and ligatures a run is set with, on screen and in the PDF alike: none, as Word sets text,
 * unless the run asks. `size`: the run's, pt (kerning is asked from a size on). Text of a script whose letters the font
 * joins keeps the font's ligatures all the same: they are how it is written, not a nicety (see `JOINS`).
 */
export const fontFeatures = (s: RunStyle, size: number, text = ''): { kerning: boolean; ligatures: boolean } => ({ kerning: s.kern !== undefined && size >= s.kern, ligatures: !!s.lig || JOINS.test(text) })

/**
 * Arabic and the other joined scripts have ligatures of the words themselves in `liga` (vowelled text, the word Allah);
 * Indic scripts, Sinhala, Tibetan, Myanmar and Khmer form conjuncts that some fonts keep in `clig`, which goes off with
 * the standard ligatures (CSS `no-common-ligatures`, and the PDF's rules alike).
 */
const JOINS = /[\p{Script=Arabic}\p{Script=Syriac}\p{Script=Nko}\p{Script=Mongolian}\p{Script=Adlam}\p{Script=Hanifi_Rohingya}\p{Script=Devanagari}\p{Script=Bengali}\p{Script=Gurmukhi}\p{Script=Gujarati}\p{Script=Oriya}\p{Script=Tamil}\p{Script=Telugu}\p{Script=Kannada}\p{Script=Malayalam}\p{Script=Sinhala}\p{Script=Tibetan}\p{Script=Myanmar}\p{Script=Khmer}]/u

const GREY = '#808080'
const PALE = '#d0d0d0'

/** the effect of a run; undefined: plain letters (as Word, one of them: raised or sunk letters have no outline or shadow) */
export function effectOf(s: RunStyle): Effect | undefined {
  if (s.emboss || s.imprint) {
    const k = s.emboss ? 1 : -1
    // (letters of the paper's color, seen by their edges; a color of their own stays)
    return { ...(!s.color || s.color === BLACK_INK ? { ink: WHITE_INK } : {}), under: [[0.04 * k, 0.04 * k, GREY], [-0.03 * k, -0.03 * k, PALE]] }
  }
  if (!s.outline && !s.shadow) return undefined
  return { ...(s.outline ? { line: 0.03 } : {}), ...(s.shadow ? { under: [[0.07, 0.07, '#a6a6a6']] } : {}) }
}
