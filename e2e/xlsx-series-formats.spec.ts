/** the formats of the cells the fill handle fills with a series (#714) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('a numbered list with banded rows goes on with its bands, and each number format has its turn', async () => {
  const styles =
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><borders count="1"><border/></borders>' +
    '<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" applyFill="1"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'
  const file = await book({ styles, sheets: [{ name: 'S', rows: rows([[{ s: 1, v: 1 }, { s: 2, v: 1 }], [2, { s: 3, v: 2 }]]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
  const drag = async (from: [string, string], to: string) => {
    await v.selectRange(...from)
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const end = await v.cellPoint(to)
    await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(end.x, end.y, { steps: 6 })
    await v.page.mouse.up()
  }
  await drag(['A1', 'B2'], 'B4')
  await v.waitShown('B4', '400%')
  await v.waitShown('B3', '3.00')
  await v.waitShown('A4', '4')
  // (the page is asked for the color at the cell: the fill may be drawn by the cell or under it)
  const yellow = async (ref: string) => {
    const p = await v.cellPoint(ref)
    return v.page.evaluate(({ x, y }) => document.elementsFromPoint(x, y).some((e) => getComputedStyle(e).backgroundColor === 'rgb(255, 255, 0)'), p)
  }
  await v.clickCell('D8')
  expect([await yellow('A1'), await yellow('A2'), await yellow('A3'), await yellow('A4')]).toEqual([true, false, true, false])
  expect(v.errors).toEqual([])
})
