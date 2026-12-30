/** Right-to-left text in the PDFs: levels and mirrored characters by UAX #9, and the forms of joining letters (#648, #211) */
import { describe, expect, test } from 'bun:test'
import { mirrored, resolveBidi } from '../src/core/bidi'
import { Font, layoutText } from '../src/core/font'
import { joinForms } from '../src/core/font/joining'
import { buildFont, layoutTable, singleSubst, type FontSpec } from './font-tables'

const levels = (text: string, base: 0 | 1) => [...resolveBidi(text, base)].join('')

describe('the levels of a text', () => {
  test('numbers keep their order, and what belongs to a number goes with it', () => {
    expect(levels('אב 50% גד', 1)).toBe('111222111')
    expect(levels('אב $1,5 ג', 1)).toBe('111222211')
    expect(levels('a 12 אב', 0)).toBe('0000011')
    // after Arabic letters a percent sign is not the number's (UAX #9, W2)
    expect(levels('مر 50%', 1)).toBe('111221')
  })

  test('a pair of brackets goes one way, by what it holds and what is before it', () => {
    expect(levels('אב (cd) ה', 1)).toBe('111122111')
    expect(levels('ab (אב) cd', 0)).toBe('0000110000')
    // Hebrew before the pair, and Latin inside it in a left-to-right paragraph: the brackets stay with the paragraph
    expect(levels('אב (cd)', 0)).toBe('1100000')
  })

  test('a tab and the spaces before it stand at the paragraph’s level', () => {
    expect(levels('אב \tגד', 0)).toBe('1100' + '11')
    expect(levels('ab\tcd', 1)).toBe('22122')
  })

  test('the two halves of a surrogate pair, and what is not drawn, go with their character', () => {
    expect(levels('\u{10900}\u{10901}', 0)).toBe('1111')
    expect(levels('א\u200dב', 0)).toBe('111')
  })

  test('brackets and the like are mirrored', () => {
    expect([...'()[]{}<>«»≤a'].map((c) => String.fromCodePoint(mirrored(c.codePointAt(0)!))).join('')).toBe(')(][}{><»«≥a')
  })
})

describe('letters that join', () => {
  const forms = (text: string) => [...(joinForms(text) ?? [])].sort((a, b) => a[0] - b[0]).map((x) => x[1])

  test('the form each letter takes by its neighbours; a mark is passed over, a space and a non-joiner are not', () => {
    // beh beh beh; then alef, which joins only to the letter before it
    expect(forms('ببب')).toEqual(['init', 'medi', 'fina'])
    expect(forms('باب')).toEqual(['init', 'fina', 'isol'])
    expect(forms('بَب')).toEqual(['init', 'fina'])
    expect(forms('ب ب')).toEqual(['isol', 'isol'])
    expect(forms('ب\u200cب')).toEqual(['isol', 'isol'])
    expect(forms('ب\u200d')).toEqual(['init'])
    expect(joinForms('abc אבג')).toBeNull()
  })

  // glyph 2 beh, 3–5 its final, medial and initial forms, 6 "(", 7 ")"
  const spec: FontSpec = {
    advances: [600, 250, 500, 400, 300, 200, 100, 120],
    chars: [[0x20, 1], [0x28, 6], [0x29, 7], [0x628, 2]],
    gsub: layoutTable(false, [['fina', [0]], ['init', [2]], ['medi', [1]]], [
      { type: 1, subtables: [singleSubst([[2, 3]])] },
      { type: 1, subtables: [singleSubst([[2, 4]])] },
      { type: 1, subtables: [singleSubst([[2, 5]])] },
    ], ['arab']),
  }

  test('the font’s forms are applied where no shaper is given, and the run says it is not a shaper’s', async () => {
    const font = await Font.open(buildFont(spec))
    const run = layoutText(font, 'ببب ب', { rtl: true })
    expect(run.glyphs).toEqual([5, 4, 3, 1, 2])
    expect(run.clusters).toEqual([0, 1, 2, 3, 4])
    expect(run.inexact).toEqual(['shaping'])
  })

  test('brackets of a right-to-left text are drawn mirrored', async () => {
    const font = await Font.open(buildFont(spec))
    expect(layoutText(font, '()', { rtl: true }).glyphs).toEqual([7, 6])
    expect(layoutText(font, '()').glyphs).toEqual([6, 7])
  })
})
