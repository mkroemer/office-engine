import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills>` +
  '<borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
  '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'

/** waits until the cells of column A that are pink are those of `rows` */
const pinkAre = async (v: Viewer, rows: number[]) => {
  const pink = () => [...document.querySelectorAll<HTMLElement>('.de-cell[aria-colindex="2"]')].filter((el) => getComputedStyle(el).backgroundColor === 'rgb(255, 199, 206)').map((el) => Number(el.getAttribute('aria-rowindex')) - 1)
  await v.page.waitForFunction(`String((${pink})().sort()) === '${rows}'`, null, { timeout: 10_000 }).catch(() => {})
  // (not so in time: the comparison says what is there)
  expect((await v.page.evaluate(pink)).sort()).toEqual(rows)
}

test('Duplicate Values finds a code that is a number in one cell and a text in another, also one just typed (#1293)', async () => {
  const tail = '<conditionalFormatting sqref="A1:A6"><cfRule type="duplicateValues" dxfId="0" priority="1"/></conditionalFormatting>'
  const blob = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([[10234], [10388], ['10234'], [10712], ['KT-1']]), tail }] })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'codes.xlsx', editable: true, onSave: true })
  await pinkAre(v, [1, 3])
  await v.typeCell('A6', "'010712")
  await pinkAre(v, [1, 3, 4, 6])
  await v.page.keyboard.press('ControlOrMeta+z')
  await pinkAre(v, [1, 3])
  expect(v.errors).toEqual([])
})
