/**
 * An Excel table on screen and in the web page (#417): its style's fills, fonts and lines, and the look after an edit.
 */
import { describe, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** a dashed red line a rule gives on top of A3, which the table's solid line under A2 meets */
const STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>` +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><dxfs count="1"><dxf><border><top style="dashed"><color rgb="FFFF0000"/></top></border></dxf></dxfs></styleSheet>'
const RULE = '<conditionalFormatting sqref="A3"><cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting>'

async function open() {
  const grid = [['Item', 'Qty'], ['a', 1], ['b', 2], ['c', 3], ['Total', 6]]
  const table =
    `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="A1:B5" totalsRowCount="1">` +
    '<tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>'
  const blob = await book({
    styles: STYLES,
    sheets: [{ name: 'S', rows: rows(grid), tail: `${RULE}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>` }],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': table,
    },
  })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'table.xlsx', editable: true, onSave: true })
}

const at = (ref: string) => `.de-cell[aria-rowindex="${Number(ref.slice(1)) + 1}"][aria-colindex="${ref.charCodeAt(0) - 63}"]`
/** fill, font color and weight of a cell */
const painted = (v: Viewer, ref: string) =>
  v.page.locator(at(ref)).evaluate((el) => {
    const s = getComputedStyle(el)
    return [s.backgroundColor, s.color, s.fontWeight]
  })

const BLUE = 'rgb(68, 114, 196)'
const PALE = 'rgb(218, 227, 243)'
const NONE = 'rgba(0, 0, 0, 0)'
const WHITE = 'rgb(255, 255, 255)'
const BLACK = 'rgb(0, 0, 0)'

describe('a table on screen', () => {
  test('is drawn with its style and follows an edit', async () => {
    const v = await open()
    await v.page.locator(at('A1')).waitFor()
    expect(await painted(v, 'A1')).toEqual([BLUE, WHITE, '700'])
    expect(await painted(v, 'A2')).toEqual([PALE, BLACK, '400'])
    expect(await painted(v, 'A3')).toEqual([NONE, BLACK, '400'])
    expect(await painted(v, 'B5')).toEqual([NONE, BLACK, '700'])
    // the double line above the total row
    expect(await v.page.locator('.de-bd').evaluateAll((all) => all.filter((e) => getComputedStyle(e).borderTopStyle === 'double').length)).toBeGreaterThan(0)

    // the rule's line, not the table's, on the edge they share
    expect(await v.page.locator('.de-bd').evaluateAll((all) => all.filter((e) => getComputedStyle(e).borderTopStyle === 'dashed').length)).toBe(1)

    // a row inserted inside the table: the stripes go on through it
    await v.edit()
    await v.page.locator(at('A3')).click()
    await v.pick('Insert, delete or hide rows & columns', 'Insert row above')
    await v.page.waitForFunction((sel) => document.querySelector(sel)?.textContent === 'Total', at('A6'))
    expect(await painted(v, 'A4')).toEqual([PALE, BLACK, '400'])
    expect(await painted(v, 'A3')).toEqual([NONE, BLACK, '400'])
    expect(await painted(v, 'B6')).toEqual([NONE, BLACK, '700'])

    // and the web page of the sheet has it
    const html = await v.downloadAs('Web page (current sheet)')
    expect(html.text).toMatch(/<td style="[^"]*background:\s?(#4472c4|rgb\(68, 114, 196\))[^"]*">Item<\/td>/)
    // the two cells of that edge say the rule's line
    expect(html.text.match(/border-(top|bottom):\s?1px dashed/g)?.length).toBeGreaterThan(1)
    expect(v.errors).toEqual([])
  })
})
