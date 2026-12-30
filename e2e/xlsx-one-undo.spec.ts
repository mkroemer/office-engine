/** One command, one Undo: today's date and the time by a key, the rows a filter shows deleted (#731) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'
const open = async (sheet: { rows: string; tail?: string }) => {
  const blob = await book({ sheets: [{ name: 'S', ...sheet }], styles: STYLES })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const undoOff = (v: Viewer) => v.page.waitForFunction(() => document.querySelector<HTMLButtonElement>('.de-ebar button[aria-label^="Undo"]')?.disabled)

test('the date and the time put in by a key are taken back by one Undo', async () => {
  const v = await open({ rows: '<row r="1"><c r="A1" s="1"><v>5</v></c></row>' })
  await v.waitShown('A1', '5')
  for (const [key, form] of [['ControlOrMeta+;', /^\d{4}-\d\d-\d\d$/], ['ControlOrMeta+Shift+Semicolon', /^\d\d:\d\d$/]] as const) {
    await v.clickCell('A1')
    await v.page.keyboard.press(key)
    await v.page.waitForFunction(() => !document.querySelector<HTMLButtonElement>('.de-ebar button[aria-label^="Undo"]')?.disabled)
    // (what is typed after it is written after it)
    await v.typeCell('C3', 'x')
    await v.waitShown('C3', 'x')
    expect(await v.shown('A1')).toMatch(form)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('C3', '')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('A1', '5')
    await undoOff(v)
  }
  expect(v.errors).toEqual([])
})

test('rows deleted under a filter, in four blocks, come back with one Undo; cells cut go where the rows take them', async () => {
  const list = [['Name', 'Area'], ...Array.from({ length: 8 }, (_, i) => [`Item ${i + 1}`, i % 2 ? 'South' : 'North']), [], ['cut me']]
  const xml = rows(list as never).replace(/<row r="([3579])"/g, '<row r="$1" hidden="1"')
  const v = await open({ rows: xml, tail: '<autoFilter ref="A1:B9"><filterColumn colId="1"><filters><filter val="North"/></filters></filterColumn></autoFilter>' })
  await v.waitShown('A8', 'Item 7')
  await v.clickCell('A11')
  await v.page.keyboard.press('ControlOrMeta+x')
  await v.selectRange('A2', 'A8')
  await v.pick('Insert, delete or hide rows & columns', /Delete row/)
  await v.waitShown('A7', 'cut me')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('A11', 'cut me')
  await undoOff(v)
  for (const [r, n] of [[2, 1], [4, 3], [6, 5], [8, 7]]) await v.waitShown(`A${r}`, `Item ${n}`)
  await v.page.keyboard.press('ControlOrMeta+y')
  await v.waitShown('A7', 'cut me')
  await v.clickCell('D1')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.waitShown('D1', 'cut me')
  await v.waitShown('A7', '')
  expect(v.errors).toEqual([])
})
