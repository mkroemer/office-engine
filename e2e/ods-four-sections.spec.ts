/** an .ods whose number format has four sections shows 0 by the one for zero (#1302) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

const NS = Object.entries({ office: 'office', style: 'style', text: 'text', table: 'table', number: 'datastyle' }).map(([k, v]) => `xmlns:${k}="urn:oasis:names:tc:opendocument:xmlns:${v}:1.0"`).join(' ')
const DIGITS = '<number:number number:decimal-places="0" number:min-integer-digits="1"/>'
const FILE =
  `<?xml version="1.0" encoding="UTF-8"?><office:document ${NS} office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:automatic-styles>` +
  `<number:number-style style:name="P0">${DIGITS}</number:number-style><number:number-style style:name="P1"><number:text>-</number:text>${DIGITS}</number:number-style><number:number-style style:name="P2"><number:text>none</number:text></number:number-style>` +
  `<number:text-style style:name="N"><number:text>text: </number:text><number:text-content/>${['&gt;', '&lt;', '='].map((c, i) => `<style:map style:condition="value()${c}0" style:apply-style-name="P${i}"/>`).join('')}</number:text-style>` +
  '<style:style style:name="ce" style:family="table-cell" style:data-style-name="N"/></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-row>' +
  [1250, -40, 0].map((v) => `<table:table-cell table:style-name="ce" office:value-type="float" office:value="${v}"><text:p>${v || 'none'}</text:p></table:table-cell>`).join('') +
  '<table:table-cell table:style-name="ce" office:value-type="string"><text:p>abc</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document>'

test('`0;-0;"none";"text: "@`: 0 is "none", also typed', async () => {
  const v = await viewer({ src: `data:application/vnd.oasis.opendocument.spreadsheet-flat-xml;base64,${Buffer.from(FILE).toString('base64')}`, name: 'b.fods', editable: true })
  await v.waitShown('C1', 'none')
  expect([await v.shown('A1'), await v.shown('B1'), await v.shown('D1')]).toEqual(['1250', '-40', 'text: abc'])
  await v.typeCell('A1', '0')
  await v.waitShown('A1', 'none')
  expect(v.errors).toEqual([])
})
