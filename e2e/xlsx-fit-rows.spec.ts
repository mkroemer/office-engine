import { describe, expect, test } from 'bun:test'
import { book, unzip } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const MODK = process.platform === 'darwin' ? 'Meta' : 'Control'

const LONG = 'Taxi from the airport to the customer office and back again'
const WRAP =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf><alignment wrapText="1"/></xf></cellXfs></styleSheet>'

const text = (ref: string, v: string, s = 0) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c>`
const many = (n: number, row: (r: number) => string) => Array.from({ length: n }, (_, i) => row(i + 1)).join('')

/** a workbook of these rows, column A 20 characters wide */
async function open(rows: string, head = '', cols = '', tail = '', styles = WRAP) {
  const blob = await book({ sheets: [{ name: 'W', rows, head: `${head}<cols><col min="1" max="1" width="20" customWidth="1"/>${cols}</cols>`, tail }], styles })
  // (not in the address: a workbook of many rows is longer than the server takes there)
  const body = Buffer.from(await blob.arrayBuffer())
  const v = await viewer({ src: 'gen/fit.xlsx', name: 'fit.xlsx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.locator('.de-cell').first().waitFor()
  const xml = async () => (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
  /** the height (pt) the saved file gives each row */
  const heights = async () => new Map([...(await xml()).matchAll(/<row r="(\d+)"[^>]*?\sht="([\d.]+)"/g)].map((m) => [Number(m[1]), Number(m[2])]))
  /** the saved heights, once `done` says they are there */
  const until = async (done: (h: Map<number, number>) => boolean) => {
    let h = await heights()
    for (let i = 0; i < 100 && !done(h); i++) {
      await v.page.waitForTimeout(100)
      h = await heights()
    }
    return h
  }
  const undo = async () => {
    await v.page.locator('.de-grid').focus()
    await v.page.keyboard.press('ControlOrMeta+z')
  }
  const doubleClick = async (grip: string) => {
    const b = (await v.page.locator(grip).boundingBox())!
    await v.page.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2)
  }
  return { v, xml, heights, until, undo, doubleClick }
}

describe('rows and columns are fitted to the last one that is meant (#721)', () => {
  test('Wrap text where the default height was set by hand: all rows, taken back by the Undo of the wrap', async () => {
    const { v, xml, until, undo } = await open(many(1500, (r) => `<row r="${r}">${text(`A${r}`, `${r} ${LONG}`)}</row>`), '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>')
    await v.page.locator('.de-head-c[data-col="0"]').click()
    await v.btn('Wrap text').click()
    const h = await until((h) => h.get(1500)! > 15)
    for (const r of [1, 1000, 1001, 1500]) expect(h.get(r)).toBeGreaterThan(30)
    await undo()
    expect((await until((h) => !h.size)).size).toBe(0)
    expect(await xml()).not.toContain(' s="1"')
    expect(v.errors).toEqual([])
  })

  test('a double click on a row edge takes the heights of all selected rows away, in one step', async () => {
    // (every other row is wrapped; the heights are set by hand)
    const { v, xml, heights, until, undo, doubleClick } = await open(many(1500, (r) => `<row r="${r}" ht="60" customHeight="1">${text(`A${r}`, `${r} ${LONG}`, r % 2)}</row>`))
    const height = async (r: number) => (await v.page.locator(`.de-head-r[data-row="${r - 1}"]`).boundingBox())!.height
    expect([await height(1), await height(2)]).toEqual([80, 80])
    await v.page.locator('.de-corner').click()
    await doubleClick('.de-grip-r[data-grip-row="0"]')
    expect((await until((h) => !h.size)).size).toBe(0)
    expect(await xml()).not.toContain('customHeight')
    // each follows its text: the wrapped one as high as that, the plain one the default
    await v.page.waitForFunction(() => document.querySelector('.de-head-r[data-row="1"]')!.getBoundingClientRect().height === 20)
    const tall = await height(1)
    expect(tall).toBeGreaterThan(40)
    await v.typeCell('A1', 'x')
    await v.page.waitForFunction(() => document.querySelector('.de-head-r[data-row="0"]')!.getBoundingClientRect().height === 20)
    await undo()
    await undo()
    await until((h) => h.size === 1500)
    expect(new Set((await heights()).values())).toEqual(new Set([60]))
    expect(v.errors).toEqual([])
  })

  for (const [what, head, merge] of [
    ['in a sheet whose default height was set by hand', '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>', false],
    ['of wrapped merged cells', '', true],
  ] as const) {
    test(`a double click writes the heights of rows that are not fitted by themselves, ${what}: one step`, async () => {
      // (odd rows are wrapped, and merged over A and B where the case says so)
      const merges = merge ? `<mergeCells count="750">${many(750, (i) => `<mergeCell ref="A${2 * i - 1}:B${2 * i - 1}"/>`)}</mergeCells>` : ''
      // A and B together fit the original sentence in two lines with Carlito.
      const description = merge ? `${LONG} ${LONG}` : LONG
      const { v, heights, until, undo, doubleClick } = await open(many(1500, (r) => `<row r="${r}" ht="60" customHeight="1">${text(`A${r}`, `${r} ${description}`, r % 2)}</row>`), head, '', merges)
      await v.page.locator('.de-corner').click()
      await doubleClick('.de-grip-r[data-grip-row="0"]')
      const h = await until((h) => h.size === 750 && h.get(1499) !== 60)
      expect(h.size).toBe(750)
      for (const r of [1, 1001, 1499]) expect(h.get(r)).toBeGreaterThan(30)
      expect(h.get(1499)).not.toBe(60)
      await undo()
      await until((h) => h.size === 1500)
      expect(new Set((await heights()).values())).toEqual(new Set([60]))
      expect(v.errors).toEqual([])
    })
  }

  test('a double click writes the line of a large font where the default height was set by hand, Wrap text does not', async () => {
    // (rows 1 and 2 hold nothing but a font of 36 pt, in a cell with a text and in an empty one; row 3 a plain text)
    const big = WRAP.replace('<fonts count="1">', '<fonts count="2">').replace('</fonts>', '<font><sz val="36"/><name val="Calibri"/></font></fonts>').replace('<cellXfs count="2"><xf/>', '<cellXfs count="3"><xf/>').replace('</cellXfs>', '<xf fontId="1" applyFont="1"/></cellXfs>')
    const rows = `<row r="1" ht="90" customHeight="1">${text('A1', 'Large', 2)}</row><row r="2" ht="90" customHeight="1"><c r="A2" s="2"/></row><row r="3" ht="90" customHeight="1">${text('A3', 'plain')}</row>`
    const { v, heights, until, undo, doubleClick } = await open(rows, '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>', '', '', big)
    await v.page.locator('.de-corner').click()
    await doubleClick('.de-grip-r[data-grip-row="0"]')
    const h = await until((h) => h.has(1) && h.get(1) !== 90 && h.has(2) && h.get(2) !== 90)
    // (48 px: 1.2 of it and 3 are 61 px)
    expect([...h]).toEqual([[1, 45.75], [2, 45.75]])
    await undo()
    await until((h) => h.size === 3)
    expect([...(await heights()).values()]).toEqual([90, 90, 90])
    expect(v.errors).toEqual([])
  })

  test('a double click on a column edge fits all selected columns, to the last row, in one step', async () => {
    const col = (c: number) => (c < 26 ? '' : String.fromCharCode(64 + Math.floor(c / 26))) + String.fromCharCode(65 + (c % 26))
    // (more than 200 columns, the longest text of the first far below, and one column hidden: it is shown, as Excel does)
    const rows = `<row r="1">${Array.from({ length: 250 }, (_, c) => text(`${col(c)}1`, c ? LONG : 'x')).join('')}</row><row r="25000">${text('A25000', LONG)}</row>`
    const { v, xml, undo, doubleClick } = await open(rows, '', '<col min="100" max="100" width="0" hidden="1" customWidth="1"/>')
    const widths = async () => {
      const cols = [...(await xml()).matchAll(/<col min="(\d+)" max="(\d+)" width="([\d.]+)"/g)]
      return (c: number) => Number(cols.find((m) => Number(m[1]) <= c && c <= Number(m[2]))?.[3] ?? 0)
    }
    await v.page.locator('.de-corner').click()
    await doubleClick('.de-grip-c[data-grip-col="0"]')
    let w = await widths()
    for (let i = 0; i < 100 && !(w(250) > 30); i++) {
      await v.page.waitForTimeout(100)
      w = await widths()
    }
    for (const c of [1, 2, 200, 201, 250]) expect(w(c)).toBeGreaterThan(30)
    expect(w(100)).toBeGreaterThan(30)
    expect(await xml()).not.toMatch(/<col min="100"[^>]* hidden="1"/)
    await undo()
    for (let i = 0; i < 100 && w(250) !== 0; i++) {
      await v.page.waitForTimeout(100)
      w = await widths()
    }
    for (const c of [2, 200, 201, 250]) expect(w(c)).toBe(0)
    expect(w(1)).toBe(20)
    expect(v.errors).toEqual([])
  })

  test('rows put in while rows are measured: no height is written, and it is said', async () => {
    // (a sheet whose default height was set by hand, and enough rows of different texts that measuring takes seconds)
    const { v, heights, doubleClick } = await open(many(60_000, (r) => `<row r="${r}" ht="60" customHeight="1">${text(`A${r}`, `${r} ${LONG}`, 1)}</row>`), '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>')
    await v.page.locator('.de-corner').click()
    await doubleClick('.de-grip-r[data-grip-row="0"]')
    // (the heights are taken away first: then the measuring begins)
    await v.page.waitForFunction(() => document.querySelector('.de-head-r[data-row="0"]')!.getBoundingClientRect().height === 20)
    await v.page.locator('.de-head-r[data-row="0"]').click()
    await v.page.locator('.de-head-r[data-row="0"]').click({ button: 'right' })
    await v.page.getByRole('menuitem', { name: /Insert (1 )?row above/ }).click()
    await v.page.getByText('Fitting was not finished').waitFor()
    expect((await heights()).size).toBe(0)
    expect(v.errors).toEqual([])
  })

  /** clicks with Ctrl/⌘ held: the click adds a range */
  const adding = async (v: { page: { keyboard: { down(k: string): Promise<void>; up(k: string): Promise<void> } } }, click: () => Promise<unknown>) => {
    await v.page.keyboard.down('ControlOrMeta')
    await click()
    await v.page.keyboard.up('ControlOrMeta')
  }

  test('two ranges of columns: both fitted by one double click, one Undo (#411)', async () => {
    const { v, xml, undo, doubleClick } = await open(`<row r="1">${['A', 'B', 'C'].map((c) => text(`${c}1`, LONG)).join('')}</row>`)
    const own = async () => [...(await xml()).matchAll(/<col min="(\d+)" max="(\d+)" width="([\d.]+)"/g)].map((m) => [Number(m[1]), Number(m[2]), Number(m[3]) > 30])
    await v.page.locator('.de-head-c[data-col="0"]').click()
    await adding(v, () => v.page.locator('.de-head-c[data-col="2"]').click())
    await doubleClick('.de-grip-c[data-grip-col="0"]')
    for (let i = 0; i < 100 && (await own()).length < 2; i++) await v.page.waitForTimeout(100)
    expect(await own()).toEqual([[1, 1, true], [3, 3, true]])
    await undo()
    for (let i = 0; i < 100 && (await own()).length > 1; i++) await v.page.waitForTimeout(100)
    expect(await own()).toEqual([[1, 1, false]])
    expect(v.errors).toEqual([])
  })

  test('two ranges of rows, one with a wrapped merged cell: heights taken away and that row measured, one Undo (#411)', async () => {
    const { v, heights, until, undo, doubleClick } = await open(
      many(6, (r) => `<row r="${r}" ht="60" customHeight="1">${text(`A${r}`, r === 4 ? `${LONG} ${LONG} ${LONG}` : `${r} ${LONG}`, r === 4 ? 1 : 0)}</row>`),
      '', '<col min="2" max="3" width="20" customWidth="1"/>', '<mergeCells count="1"><mergeCell ref="A4:C4"/></mergeCells>')
    const head = (r: number) => v.page.locator(`.de-head-r[data-row="${r - 1}"]`)
    await head(1).click()
    await head(2).click({ modifiers: ['Shift'] })
    await adding(v, () => head(4).click())
    await doubleClick('.de-grip-r[data-grip-row="0"]')
    const h = await until((h) => !h.has(1) && h.has(4) && h.get(4) !== 60)
    expect([...h.keys()].sort()).toEqual([3, 4, 5, 6])
    // (three lines over the three columns of the merge: at the width of the first alone it would be eight or so)
    expect(h.get(4)).toBeGreaterThan(30)
    expect(h.get(4)).toBeLessThan(60)
    await undo()
    await until((h) => h.size === 6 && h.get(4) === 60)
    expect([...(await heights()).values()]).toEqual([60, 60, 60, 60, 60, 60])
    expect(v.errors).toEqual([])
  })

  for (const [what, second, wrapped] of [
    ['two ranges', ['A4', 'A5'], [1, 2, 4, 5]],
    ['ranges that overlap', ['A2', 'A4'], [1, 2, 3, 4]],
  ] as const) {
    test(`Wrap text on ${what} where the default height was set by hand: their rows, one Undo (#411)`, async () => {
      const { v, xml, until, undo } = await open(many(6, (r) => `<row r="${r}">${text(`A${r}`, `${r} ${LONG}`)}</row>`), '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>')
      const select = async (a: string, b: string) => {
        await v.clickCell(a)
        await v.page.keyboard.down('Shift')
        await v.clickCell(b)
        await v.page.keyboard.up('Shift')
      }
      await select('A1', what === 'two ranges' ? 'A2' : 'A3')
      await adding(v, () => v.clickCell(second[0]))
      await v.page.keyboard.down('Shift')
      await v.clickCell(second[1])
      await v.page.keyboard.up('Shift')
      await v.btn('Wrap text').click()
      const h = await until((h) => h.size === wrapped.length)
      expect([...h.keys()].sort()).toEqual([...wrapped])
      for (const x of h.values()) expect(x).toBeGreaterThan(30)
      await undo()
      expect((await until((h) => !h.size)).size).toBe(0)
      expect(await xml()).not.toContain(' s="1"')
      expect(v.errors).toEqual([])
    })
  }
})

describe('row heights after Wrap text, and rows a file does not list (#1156)', () => {
  test('a cell merged over several rows says the height of none', async () => {
    const rows = `<row r="1">${text('A1', `${LONG} ${LONG} ${LONG}`)}</row><row r="2"/><row r="3"/><row r="4"/><row r="5">${text('A5', LONG)}</row>`
    const { v, xml, until } = await open(rows, '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>', '', '<mergeCells count="1"><mergeCell ref="A1:A4"/></mergeCells>')
    await v.page.locator('.de-head-c[data-col="0"]').click()
    await v.btn('Wrap text').click()
    // (the row below, not merged, is fitted: the heights are written by then)
    const h = await until((h) => h.has(5))
    expect([...h.keys()]).toEqual([5])
    expect(await xml()).toContain('<mergeCell ref="A1:A4"/>')
    expect(v.errors).toEqual([])
  })

  test('a column made wider while rows are fitted: every row is measured for the new width', async () => {
    const rows = many(20_000, (r) => `<row r="${r}">${text(`A${r}`, `${LONG} ${LONG}`)}</row>`)
    const { v, heights, until } = await open(rows, '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>')
    await v.page.locator('.de-head-c[data-col="0"]').click()
    const grip = (await v.page.locator('.de-grip-c[data-grip-col="0"]').boundingBox())!
    await v.btn('Wrap text').click()
    // (once the cells wrap the rows are being measured; a moment of that passes before the column is dragged)
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-cell')].some((e) => getComputedStyle(e).whiteSpace === 'pre-wrap'), null, { polling: 20 })
    await v.page.waitForTimeout(100)
    await v.page.mouse.move(grip.x + grip.width / 2, grip.y + grip.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(grip.x + 300, grip.y + grip.height / 2)
    await v.page.mouse.up()
    await until((h) => h.has(20_000))
    const h = await heights()
    expect(new Set(h.values()).size).toBe(1)
    expect(h.size).toBe(20_000)
    // (for the 140 px it had they would be several lines higher)
    expect(h.get(1)).toBeLessThan(50)
    expect(v.errors).toEqual([])
  })

  test('the grid shows the listed rows alone under zeroHeight, and Unhide gives the others back', async () => {
    const { v, xml } = await open(`<row r="1">${text('A1', 'one')}</row><row r="2"/><row r="4">${text('A4', 'four')}</row>`, '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>')
    const shown = () => v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-head-r')].filter((e) => e.getBoundingClientRect().height > 1).map((e) => Number(e.dataset.row) + 1).sort((a, b) => a - b))
    expect(await shown()).toEqual([1, 2, 4])
    await v.page.locator('.de-head-r[data-row="0"]').click()
    await v.page.locator('.de-head-r[data-row="3"]').click({ modifiers: ['Shift'] })
    await v.page.locator('.de-head-r[data-row="1"]').click({ button: 'right' })
    await v.page.getByRole('menuitem', { name: 'Unhide rows' }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-head-r[data-row="2"]')?.getBoundingClientRect().height === 20)
    expect(await shown()).toEqual([1, 2, 3, 4])
    expect(await xml()).toContain('<row r="3"')
    expect(v.errors).toEqual([])
  })

  for (const [what, head, cols] of [
    ['rows a file does not list', '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>', ''],
    ['columns hidden to the end of the sheet', '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>', '<col min="3" max="16384" width="9" hidden="1"/>'],
  ] as const) {
    test(`no key moves the selection to a cell that does not show: ${what}`, async () => {
      const { v } = await open(`<row r="1">${text('A1', 'one')}${text('B1', 'b')}</row><row r="2">${text('A2', 'two')}</row>`, head, cols)
      const at = () => v.page.locator('.de-fx-ref').innerText()
      const press = async (...keys: string[]) => {
        for (const k of keys) await v.page.keyboard.press(k)
        return at()
      }
      await v.clickCell('A2')
      expect(await press('ArrowDown')).toBe('A2')
      expect(await press('PageDown')).toBe('A2')
      expect(await press(`${MODK}+ArrowDown`)).toBe('A2')
      await v.page.keyboard.type('typed')
      expect(await press('Enter')).toBe('A2')
      expect(await press('ArrowUp', 'ArrowUp')).toBe('A1')
      expect(await press('PageDown')).toBe('A2')
      if (cols) {
        await v.clickCell('B1')
        expect(await press('ArrowRight')).toBe('B1')
        expect(await press('Tab')).toBe('B1')
        expect(await press(`${MODK}+ArrowRight`)).toBe('B1')
        expect(await press('Alt+PageDown')).toBe('B1')
      }
      expect(v.errors).toEqual([])
    })
  }
})
