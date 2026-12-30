/** a section of a number format whose condition is for negative numbers writes the minus sign itself (#1301) */
import { expect, test } from 'bun:test'
import { book, rows, type CellSpec } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="[Color10][&gt;0]▲0.0%;[Red][&lt;0]▼0.0%;0.0%"/></numFmts>' +
  '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="170" applyNumberFormat="1"/></cellXfs></styleSheet>'

test('`[<0]▼0.0%` shows one sign, in a cell, in TEXT() and for a number typed', async () => {
  const n = (v: number): CellSpec => ({ s: 1, v })
  const blob = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([['Change', n(0.25), n(-0.25), n(0)], ['Text', { f: 'TEXT(C1,"[<0](0.00);0.00")', v: '(0.25)' }]]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.waitShown('B1', '▲25.0%')
  expect([await v.shown('C1'), await v.shown('D1')]).toEqual(['▼25.0%', '0.0%'])
  await v.typeCell('C1', '-0.5')
  await v.waitShown('C1', '▼50.0%')
  await v.waitShown('B2', '(0.50)')
  expect(v.errors).toEqual([])
})
