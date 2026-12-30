import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills>` +
  '<borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
  '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'

/** waits until the cells of column B that are pink are those of `rows` */
const pinkAre = async (v: Viewer, rows: number[]) => {
  const pink = () => [...document.querySelectorAll<HTMLElement>('.de-cell[aria-colindex="3"]')].filter((el) => getComputedStyle(el).backgroundColor === 'rgb(255, 199, 206)').map((el) => Number(el.getAttribute('aria-rowindex')) - 1)
  const is = `String((${pink})().sort()) === '${rows}'`
  await v.page.waitForFunction(is, null, { timeout: 10_000 }).catch(() => {})
  // (not so in time: the comparison says what is there)
  expect((await v.page.evaluate(pink)).sort()).toEqual(rows)
}

test('a cell whose formula gives "" is not colored by "less than 10", until it gives a number (#1292)', async () => {
  const left = [30, 2, null, 35, null]
  const grid = left.map((x, i) => [x, { f: `IF(A${i + 1}="","",A${i + 1})`, v: x ?? '' }])
  const tail = '<conditionalFormatting sqref="B1:B5"><cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan"><formula>10</formula></cfRule></conditionalFormatting>'
  const blob = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(grid), tail }] })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'stock.xlsx', editable: true, onSave: true })
  await v.waitShown('B2', '2')
  await pinkAre(v, [2])
  await v.typeCell('A3', '7')
  await v.waitShown('B3', '7')
  await pinkAre(v, [2, 3])
  // (cleared again: the formula gives "" once more)
  await v.clickCell('A3')
  await v.page.keyboard.press('Delete')
  await pinkAre(v, [2])
  expect(v.errors).toEqual([])
})
