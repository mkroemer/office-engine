/** 40:00 typed in a cell is forty hours, which a total counts, and is forty hours when it is edited again (#1279) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const styles =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="[h]:mm"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
  '<cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="20" applyNumberFormat="1"/></cellXfs></styleSheet>'

test('hours typed week by week add up; typed over a time of day they are hours too; F2 offers the hours of a cell that shows 16:00', async () => {
  const file = await book({ sheets: [{ name: 'S', rows: rows([['Week', 'Hours'], ['1'], ['2'], ['3'], ['Total', { f: 'SUM(B2:B4)', s: 1 }], ['h:mm', { s: 2, v: 40 / 24 }]]) }], styles })
  const v = await viewer({ src: 'gen/hours.xlsx', name: 'hours.xlsx', editable: true }, { setup: async (v) => void (await v.page.route('**/gen/hours.xlsx', async (r) => r.fulfill({ body: Buffer.from(await file.arrayBuffer()) }))) })
  await v.typeCell('B2', '40:00')
  await v.typeCell('B3', '38:30')
  await v.typeCell('B4', '8:00')
  await v.waitShown('B2', '40:00:00')
  await v.waitShown('B5', '86:30')
  await v.typeCell('B4', '40:00')
  await v.waitShown('B4', '40:00:00')
  await v.waitShown('B5', '118:30')
  await v.waitShown('B6', '16:00')
  expect(await v.formula('B6')).toBe('40:00:00')
  // a second more, typed in the editor: the day stays
  await v.page.keyboard.press('F2')
  const editor = v.page.locator('textarea.de-cell-edit')
  await editor.waitFor()
  expect(await editor.inputValue()).toBe('40:00:00')
  await v.page.keyboard.press('Backspace')
  await v.page.keyboard.type('1')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'B7')
  await v.waitShown('B6', '40:00:01')
  expect(v.errors).toEqual([])
})
