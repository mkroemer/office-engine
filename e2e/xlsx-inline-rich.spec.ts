/** rich text stored in the cell itself (`<is><r>…`), as openpyxl writes it (#849) */
import { expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

test('its parts are bold and red in the grid, until the cell is typed over, and again after Undo', async () => {
  const rich = '<r><t xml:space="preserve">Total </t></r><r><rPr><b val="1"/><color rgb="FFFF0000"/></rPr><t>overdue</t></r><r><t xml:space="preserve"> items</t></r>'
  const file = await book({ sheets: [{ name: 'S', head: '<cols><col min="1" max="1" width="30" customWidth="1"/></cols>', rows: `<row r="1"><c r="A1" t="inlineStr"><is>${rich}</is></c></row>` }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.waitShown('A1', 'Total overdue items')
  // (the words of the cell that are set bold and red)
  const loud = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-cell span')].filter((s) => !s.children.length && Number(getComputedStyle(s).fontWeight) >= 600 && getComputedStyle(s).color === 'rgb(255, 0, 0)').map((s) => s.textContent))
  expect(await loud(v)).toEqual(['overdue'])
  await v.typeCell('A1', 'other')
  await v.waitShown('A1', 'other')
  expect(await loud(v)).toEqual([])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('A1', 'Total overdue items')
  expect(await loud(v)).toEqual(['overdue'])
  expect(v.errors).toEqual([])
})
