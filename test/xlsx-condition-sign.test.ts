import { describe, expect, test } from 'bun:test'
import { OdfStyles, parseOdfXml } from '../src/core/legacy/odf/common'
import { excelFormat } from '../src/core/legacy/odf/ods-format'
import { evaluateFormula } from '../src/core/xlsx/formula'
import { formatValue } from '../src/core/xlsx/numfmt'

const f = (v: number, fmt: string) => formatValue(v, fmt).text
const text = (v: number, fmt: string) => evaluateFormula(`TEXT(${v},"${fmt.replace(/"/g, '""')}")`, { provider: { value: () => null, bounds: () => ({ rows: 0, cols: 0 }), hasSheet: () => true }, r: 0, c: 0 })
const all = (fmt: string, ...values: number[]) => values.map((v) => f(v, fmt))

// https://github.com/p10node/office-engine/issues/1301
describe('the minus sign in a number format with conditions', () => {
  test('a section for negative numbers alone writes it itself (values of Excel)', () => {
    const table: [string, string[]][] = [
      ['[Color10][>0]▲0.0%;[Red][<0]▼0.0%;0.0%', ['▲25.0%', '▼25.0%', '0.0%', '▼30000.0%']],
      ['[Red][<0]-0.0%;[Green][>0]+0.0%;0.0%', ['+25.0%', '-25.0%', '0.0%', '-30000.0%']],
      ['[<0](0.0);0.0', ['0.3', '(0.3)', '0.0', '(300.0)']],
      ['[>=0]0.0;-0.0', ['0.3', '-0.3', '0.0', '-300.0']],
      ['[>0]0.0;[<0]-0.0;"none"', ['0.3', '-0.3', 'none', '-300.0']],
    ]
    for (const [fmt, want] of table) {
      expect([fmt, all(fmt, 0.25, -0.25, 0, -300)]).toEqual([fmt, want])
      expect([fmt, [0.25, -0.25, 0, -300].map((v) => text(v, fmt))]).toEqual([fmt, want])
    }
    expect(formatValue(-0.25, '[Color10][>0]▲0.0%;[Red][<0]▼0.0%;0.0%').color).toBe('#ff0000')
    expect(all('[>100]0.0;[<-100]0.0;0', 300, -300, -0.25, -50)).toEqual(['300.0', '300.0', '0', '-50'])
    expect([f(-5, '[=-5]"five "0;0'), f(-5, '[<=-1]General;0'), f(-5, '0;[<0]-0'), f(-0.5, '[<0]-# ?/?;0'), f(-1e21, '[<0](0);0')]).toEqual(['five 5', '5', '-5', '- 1/2', '(1000000000000000000000)'])
  })
  test('every other section gets it in front', () => {
    expect(all('[<5]▼0;0', -300, -1, 7)).toEqual(['-▼300', '-▼1', '7'])
    expect(all('[<1000]0;[<1000000]0.0,"K";0.0,,"M"', -5, 1500, 2.5e6)).toEqual(['-5', '1.5K', '2.5M'])
    // zero is one of its numbers, or two conditions are before it
    expect([f(-3, '[<=0](0);0'), f(-3, '[>0]0;(0)'), f(-3, '[>=0]0;[<-100]0;"C"0'), f(-3, '[<>5]0;0')]).toEqual(['-(3)', '-(3)', '-C3', '-3'])
    // its condition does not hold: only nothing else is there
    expect([f(-3, '[<-100]0'), f(-3, '[>0]0')]).toEqual(['-3', '-3'])
    expect(f(-3, '[<0]@;0')).toBe('-3')
    // without conditions
    expect([f(-3, '0'), f(-0.25, '0'), f(-3, '0;-0'), f(-3, '0;(0)'), text(-0.25, '0')]).toEqual(['-3', '-0', '-3', '(3)', '0'])
  })
  test('an .ods with a limit other than 0 keeps the sign LibreOffice shows', () => {
    const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"'
    const digits = '<number:number number:decimal-places="1" number:min-decimal-places="1" number:min-integer-digits="1"/>'
    const style = (name: string, body: string) => `<number:number-style style:name="${name}">${body}</number:number-style>`
    const map = (cond: string, to: string) => `<style:map style:condition="value()${cond}" style:apply-style-name="${to}"/>`
    const code = (...maps: [string, string][]) => {
      const parts = maps.map(([, body], i) => style(`P${i}`, body)).join('') + style('N', digits + maps.map(([c], i) => map(c.replace(/</g, '&lt;').replace(/>/g, '&gt;'), `P${i}`)).join(''))
      return excelFormat(new OdfStyles(undefined, parseOdfXml(`<office:document-content ${NS}><office:automatic-styles>${parts}</office:automatic-styles></office:document-content>`)), 'N')!
    }
    const red = '<style:text-properties fo:color="#ff0000"/>'
    const far = code(['>100', digits], ['<-100', red + digits])
    expect(far).toBe('[>100]0.0;[<-100][Red]-0.0;0.0')
    expect(all(far, 300, -300, -50)).toEqual(['300.0', '-300.0', '-50.0'])
    expect(f(-300, code(['<-100', digits]))).toBe('-300.0')
    // both limits 0: the section writes it, there too
    expect(f(-3, code(['>0', digits], ['<0', `<number:text>(</number:text>${digits}<number:text>)</number:text>`]))).toBe('(3.0)')
    // a text has no sign
    expect(code(['<-100', '<number:text>low</number:text>'])).toBe('[<-100]"low";0.0')
  })
})
