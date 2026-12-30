import { describe, expect, test } from 'bun:test'
import { book, unzip } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><i/><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0000FF"/></patternFill></fill></fills>' +
  '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>' +
  '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0"/></cellXfs></styleSheet>'
const cell = (ref: string, s = 0) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>x</t></is></c>`

async function open() {
  const rows = `<row r="2">${cell('H2', 1)}${cell('J2')}${cell('L2')}</row><row r="3">${cell('H3', 2)}${cell('J3')}${cell('L3')}</row>`
  const blob = await book({ sheets: [{ name: 'S', rows }], styles: STYLES })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'paint.xlsx', editable: true, onSave: true })
  await v.page.locator('.de-cell').first().waitFor()
  const saved = async () => {
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    return Object.fromEntries([...xml.matchAll(/<c r="([A-Z]+\d+)"(?: s="(\d+)")?/g)].map((m) => [m[1], Number(m[2] ?? 0)]))
  }
  const brush = async () => {
    await v.selectRange('H2', 'H3')
    await v.btn('Paint format').click()
  }
  return { v, saved, brush }
}

describe('paint format from several cells (#718)', () => {
  test('dragged over a block of the same size, and clicked on one cell, one step of Undo each', async () => {
    const { v, saved, brush } = await open()
    await brush()
    await v.selectRange('J2', 'J3')
    await v.page.waitForTimeout(300)
    expect(await saved()).toMatchObject({ J2: 1, J3: 2 })
    expect(await v.btn('Paint format').getAttribute('aria-pressed')).toBe('false')
    await brush()
    await v.clickCell('L2')
    await v.page.waitForTimeout(300)
    expect(await saved()).toMatchObject({ L2: 1, L3: 2 })
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await saved()).toMatchObject({ J2: 1, J3: 2, L2: 0, L3: 0 })
    expect(v.errors).toEqual([])
  })

  test('on whole columns by their headers', async () => {
    const { v, saved, brush } = await open()
    await brush()
    await v.page.locator('.de-head-c[data-col="9"]').click()
    await v.page.waitForTimeout(300)
    // (a block of two rows is not repeated down a column: it goes to its first rows, as a paste does)
    expect(await saved()).toMatchObject({ J2: 2, J3: 0 })
    expect(v.errors).toEqual([])
  })
})
