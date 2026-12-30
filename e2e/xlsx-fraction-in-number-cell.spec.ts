/** 1/2 typed into a cell with a number format is a half, as the format shows it (#1280) */
import { expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const styles =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="# ?/?"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
  '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="2" applyNumberFormat="1"/></cellXfs></styleSheet>'

test('1/2 and 3/4 are counted in the total; in a cell without a format 1/2 is a day', async () => {
  const rows = [2, 3, 4].map((r) => `<row r="${r}"><c r="B${r}" s="1"/><c r="C${r}" s="2"/></row>`).join('') + '<row r="5"><c r="B5" s="1"><f>SUM(B2:B4)</f><v>0</v></c><c r="C5" s="2"><f>SUM(C2:C4)</f><v>0</v></c></row>'
  const file = Buffer.from(await (await book({ sheets: [{ name: 'S', rows }], styles })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${file}`, name: 'b.xlsx', editable: true, locale: 'en-US' })
  await v.page.locator('.de-ebar').first().waitFor()
  for (const [i, t] of ['1/2', '3/4', '1'].entries()) for (const c of 'BC') await v.typeCell(c + (i + 2), t)
  await v.waitShown('C2', '0.50')
  await v.waitShown('C5', '2.25')
  expect((await v.shown('B2')).trim()).toBe('1/2')
  expect((await v.shown('B5')).trim()).toBe('2 1/4')
  expect(await v.formula('B2')).toBe('0.5')
  await v.typeCell('E2', '1/2')
  await v.waitShown('E2', '2-Jan')
  expect(v.errors).toEqual([])
})
