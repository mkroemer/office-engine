import { describe, expect, test } from 'bun:test'
import { convertFlatOdf } from '../src/core/legacy'
import { OdfStyles, parseOdfXml } from '../src/core/legacy/odf/common'
import { excelFormat } from '../src/core/legacy/odf/ods-format'
import { BlobSource } from '../src/core/source'
import { formatText, formatValue } from '../src/core/xlsx/numfmt'
import { ZipArchive } from '../src/core/zip'

const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" ' +
  'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ' +
  'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"'
const DIGITS = '<number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1"/>'
const GROUPED = DIGITS.replace('/>', ' number:grouping="true"/>')
const text = (s: string, blank = '') => `<number:text${blank && ` loext:blank-width-char="${blank}"`}>${s}</number:text>`
const FILL = '<number:fill-character> </number:fill-character>'
const TEXT = '<number:text-content/>'
/** `"-"??` as LibreOffice writes it */
const DASH = text('-') + '<number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="2" loext:max-blank-integer-digits="2"/>'

/** a data style N as LibreOffice writes one with conditions: [condition, content of the style it applies] */
const dataStyle = (kind: string, own: string, ...maps: [string, string][]) =>
  maps.map(([, body], i) => `<number:number-style style:name="NP${i}" style:volatile="true">${body}</number:number-style>`).join('') +
  `<number:${kind} style:name="N">${own}${maps.map(([c], i) => `<style:map style:condition="value()${c.replace(/</g, '&lt;').replace(/>/g, '&gt;')}" style:apply-style-name="NP${i}"/>`).join('')}</number:${kind}>`
const code = (...a: Parameters<typeof dataStyle>) => excelFormat(new OdfStyles(undefined, parseOdfXml(`<office:document-content ${NS}><office:automatic-styles>${dataStyle(...a)}</office:automatic-styles></office:document-content>`)), 'N')
const shown = (fmt: string | undefined) => [...[1250, -40, 0].map((v) => formatValue(v, fmt).text), formatText('abc', fmt)]

const ACCOUNTING: Parameters<typeof dataStyle> = [
  'text-style', text(' ', '(') + TEXT + text(' ', ')'),
  ['>0', text(' ', '(') + FILL + GROUPED + text(' ', ')')],
  ['<0', text(' ', '(') + FILL + text('(') + GROUPED + text(')')],
  ['=0', text(' ', '(') + FILL + DASH + text(' ', ')')],
]

// https://github.com/p10node/office-engine/issues/1302
describe('ods: a number format with four sections', () => {
  test('keeps the one for zero', () => {
    expect(code(...ACCOUNTING)).toBe('_(* #,##0_);_(* (#,##0);_(* -??_);_(@_)')
    expect(shown(code(...ACCOUNTING))).toEqual([' 1,250 ', ' (40)', ' -   ', ' abc '])
    const plain = (zero: string, own = TEXT) => code('text-style', own, ['>0', DIGITS], ['<0', text('-') + DIGITS], ['=0', zero])
    expect([plain(text('none')), shown(plain(text('none')))]).toEqual(['0;-0;"none";@', ['1250', '-40', 'none', 'abc']])
    // an empty one: 0 is not shown
    expect([plain(text('')), shown(plain(text('')))]).toEqual(['0;-0;;@', ['1250', '-40', '', 'abc']])
    expect(shown(plain(text('zero'), text('text: ') + TEXT))).toEqual(['1250', '-40', 'zero', 'text: abc'])
  })
  test('conditions of its own: the third is what the first two leave', () => {
    const own = code('text-style', TEXT, ['>100', text('big ') + DIGITS], ['<=5', text('small ') + DIGITS], ['>5', text('mid ') + DIGITS])
    expect(own).toBe('[>100]"big "0;[<=5]"small "0;"mid "0;@')
    expect([formatValue(1250, own).text, formatValue(3, own).text, formatValue(50, own).text, formatText('abc', own)]).toEqual(['big 1250', 'small 3', 'mid 50', 'abc'])
  })
  test('other styles are as they were', () => {
    expect(code('number-style', text('-'), ['>0', DIGITS], ['<0', text('-') + DIGITS])).toBe('0;-0;-')
    expect(code('text-style', TEXT, ['>=0', DIGITS], ['<0', text('-') + DIGITS])).toBe('[>=0]0;[<0]-0;@')
    expect(code('number-style', DIGITS)).toBe('0')
  })
  test('past the 255 characters of Excel it goes without the one for text', () => {
    const long = text('x'.repeat(70))
    const fmt = code('text-style', long + TEXT, ['>0', long + DIGITS], ['<0', long + DIGITS], ['=0', long])!
    expect(fmt.length).toBeLessThanOrEqual(255)
    expect([formatValue(0, fmt).text, formatText('abc', fmt)]).toEqual(['x'.repeat(70), 'abc'])
    // (too long still: as before, without the one for zero)
    const zero = code('text-style', TEXT, ['>0', DIGITS], ['<0', DIGITS], ['=0', text('x'.repeat(250))])
    expect(zero).toBe('0;0;@')
  })
  test('digits that are blank where the number has none (`?`), in any format', () => {
    const blank = (min: number, blanks: number, more = '') => code('number-style', `<number:number number:decimal-places="0" number:min-integer-digits="${min}" loext:max-blank-integer-digits="${blanks}"${more}/>`)
    expect([blank(3, 3), blank(3, 2), blank(4, 1, ' number:grouping="true"'), blank(1, 3)]).toEqual(['???', '??0', '?,000', '???'])
  })
  test('the workbook it is converted to has the four', async () => {
    const cell = '<table:table-cell table:style-name="ce" office:value-type="float" office:value="0"><text:p>-</text:p></table:table-cell>'
    const xml =
      `<?xml version="1.0" encoding="UTF-8"?><office:document ${NS} office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:automatic-styles>${dataStyle(...ACCOUNTING)}` +
      `<style:style style:name="ce" style:family="table-cell" style:data-style-name="N"/></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-row>${cell}</table:table-row></table:table></office:spreadsheet></office:body></office:document>`
    const out = await convertFlatOdf(new TextEncoder().encode(xml))
    const zip = await ZipArchive.open(new BlobSource(out!.file))
    expect(await zip.text('xl/styles.xml')).toContain('formatCode="_(* #,##0_);_(* (#,##0);_(* -??_);_(@_)"')
  })
})
