/** The table of a sheet for print and the web page: runs, the formats of columns and rows, how far a text runs (#654) */
import { expect, test } from 'bun:test'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DocumentClient } from '../src/core/worker/client'
import type { Merge, WorkbookMeta } from '../src/core/xlsx/types'
import { Axis } from '../src/react/xlsx/axis'
import { sheetPrintable } from '../src/react/xlsx/print'
import { en } from '../src/react/strings/en'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const STYLES = [{}, { background: '#ffe699' }, { background: '#ccffcc' }, { whiteSpace: 'pre-wrap' }]
async function table(xml: string, cols: number, o: { merges?: Merge[]; colStyles?: [number, number, number][]; hidden?: number[] } = {}) {
  const b = await openBook(await book({ sheets: [{ name: 'S', rows: xml }], styles: '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="4"><xf/><xf/><xf/><xf/></cellXfs></styleSheet>' }))
  const client = { call: (method: string, ...args: unknown[]) => b.engine.call(method as never, args as never) } as unknown as DocumentClient
  const meta = (await b.engine.call('xlsx.load' as never, [0] as never)) as unknown as WorkbookMeta
  const colAxis = new Axis(64)
  for (const c of o.hidden ?? []) colAxis.set(c, 0)
  const n = (xml.match(/<row/g) ?? []).length
  const out = await sheetPrintable(client, () => 0, { rows: n, cols, rowAxis: new Axis(20), colAxis, merges: o.merges ?? [], colStyles: o.colStyles ?? [], gridLines: false, done: true }, { ...meta, sheets: [], styles: STYLES as never, formats: [], baseFont: {} }, en)
  return [...renderToStaticMarkup(out.node as never).matchAll(/<tr[\s>].*?<\/tr>/g)].map(([tr]) =>
    [...tr.matchAll(/<td([^>]*)>(.*?)<\/td>/g)].map(([, a, html]) => ({ html, fill: /background:([^;"]+)/.exec(a)?.[1], fit: /data-de-fit="([^"]*)"/.exec(a)?.[1], over: /data-de-over="([^"]*)"/.exec(a)?.[1] })))
}
const RICH = '<c r="A1" t="inlineStr"><is><r><t>10</t></r><r><rPr><vertAlign val="superscript"/></rPr><t>6</t></r></is></c>'

test('each run has its own font, and is cut like other text', async () => {
  const [[a]] = await table(`<row r="1">${RICH}<c r="B1"><v>1</v></c></row>`, 2)
  expect(a.html).toBe('<span>10</span><span style="font-weight:400;font-style:normal;font-size:0.7em;vertical-align:super">6</span>')
  expect(a.fit).toBe('runs')
})

test('a place without a cell has the format of its row, else of its column; a cell has its own', async () => {
  const t = await table('<row r="1"><c r="A1"><v>1</v></c></row><row r="2" s="2" customFormat="1"/><row r="3"><c r="B3" s="0"><v>1</v></c><c r="C3"><v>1</v></c></row>', 3, { colStyles: [[1, 1, 1]] })
  expect(t.map((r) => r.map((c) => c.fill))).toEqual([[undefined, '#ffe699', undefined], ['#ccffcc', '#ccffcc', '#ccffcc'], [undefined, undefined, undefined]])
})

test('a text runs over the empty cells as far as the next that holds something', async () => {
  const line = (...cells: (string | number | null)[]): (CellSpec | null)[] => cells
  const of = async (row: (CellSpec | null)[], o = {}) => (await table(rows([row, ['a', 'b', 'c', 'd', 'e']]), 5, o))[0][0]
  expect(await of(line('text', null, 5))).toMatchObject({ fit: '', over: '64' })
  expect(await of(line('text', null, null, null, 5))).toMatchObject({ fit: '', over: '192' })
  expect(await of(line('text', 5))).toMatchObject({ fit: '', over: undefined })
  // past the last column there is nothing to stop it
  expect(await of(line('text'))).toMatchObject({ fit: undefined, over: undefined })
  // a hidden column has no width, and a merged cell ends it, empty or not
  expect(await of(line('text', null, null, 5), { hidden: [1] })).toMatchObject({ over: '64' })
  expect(await of(line('text', null, null, null, 5), { merges: [{ r0: 0, c0: 2, r1: 0, c1: 3 }] })).toMatchObject({ over: '64' })
  expect(await of([{ v: 'text', s: 3 }, null, 5])).toMatchObject({ fit: '', over: undefined })
})
