import { describe, expect, test } from 'bun:test'
import { book, unzip } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const cell = (ref: string, text: string) => `<c r="${ref}" t="inlineStr"><is><t>${text}</t></is></c>`
const row = (r: number, text: string, attrs = '') => `<row r="${r}"${attrs}>${cell(`A${r}`, text)}</row>`

/** a workbook of these rows, shown, with what the tests do in it */
async function open(rows: string | Blob) {
  const blob = typeof rows === 'string' ? await book({ sheets: [{ name: 'W', rows }] }) : rows
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'sizes.xlsx', editable: true, onSave: true })
  await v.page.locator('.de-cell').first().waitFor()
  const height = async (r: number) => (await v.page.locator(`.de-head-r[data-row="${r - 1}"]`).boundingBox())!.height
  return {
    v,
    height,
    /** the row's height once it is another than `was`: a row is fitted when its cells are read again */
    async changed(r: number, was: number) {
      const other = v.page.waitForFunction(([i, h]) => document.querySelector(`.de-head-r[data-row="${i}"]`)!.getBoundingClientRect().height !== h, [r - 1, was])
      await other.catch(async () => {
        // (which cell was meant, and what the rows are: a click beside its cell and a row that is not fitted look the same)
        const at = await v.page.evaluate(() => ({
          cell: document.querySelector('.de-fx-ref')?.textContent,
          size: document.querySelector<HTMLInputElement>('.de-size-input')?.value,
          rows: [...document.querySelectorAll('.de-head-r')].slice(0, 5).map((e) => e.getBoundingClientRect().height),
          fonts: [...document.querySelectorAll('.de-cell')].slice(0, 6).map((e) => `${(e as HTMLElement).innerText}: ${getComputedStyle(e).fontSize}`),
        }))
        throw new Error(`row ${r} stayed at ${was}: ${JSON.stringify(at)}`)
      })
      return height(r)
    },
    async size(ref: string, pt: string) {
      await v.clickCell(ref)
      const box = v.page.locator('input[aria-label="Font size"]').first()
      await box.click()
      await box.fill(pt)
      await box.press('Enter')
    },
    async saved() {
      const file = new Blob([(await v.save()).bytes])
      return { file, xml: await (await unzip(file)).text('xl/worksheets/sheet1.xml') }
    },
  }
}

describe('a row is as high as its largest font (#650)', () => {
  test('as the size is changed, undone and the text taken out; no height is saved', async () => {
    const { v, height, changed, size, saved } = await open(row(2, 'Large') + row(3, 'plain') + row(4, 'its own', ' ht="15" customHeight="1"'))
    expect(await height(2)).toBe(20)
    await size('A2', '36')
    const large = await changed(2, 20)
    // (36 pt are 48 px)
    expect(large).toBeGreaterThan(48)
    expect(await height(3)).toBe(20)

    // a smaller one in the row changes nothing; the large one made small, the row is lower
    await v.typeCell('B2', 'Mid')
    await size('B2', '20')
    await v.page.waitForTimeout(300)
    expect(await height(2)).toBe(large)
    await size('A2', '11')
    const mid = await changed(2, large)
    expect(mid).toBeGreaterThan(26)
    expect(mid).toBeLessThan(large)
    await v.page.locator('.de-grid').focus()
    await v.page.keyboard.press('ControlOrMeta+z')
    expect(await changed(2, mid)).toBe(large)

    // a height the file says stays; an empty cell keeps its font, and the row its height
    await size('A4', '36')
    await v.clickCell('A2')
    await v.page.keyboard.press('Delete')
    await v.page.waitForTimeout(300)
    expect(await height(4)).toBe(20)
    expect(await height(2)).toBe(large)

    // nothing is written, and the saved file shows the same
    const { file, xml } = await saved()
    expect(xml).toMatch(/<row r="2"(?![^>]* ht=)[^>]*>/)
    const again = await open(file)
    await again.changed(2, 20)
    expect([await again.height(2), await again.height(3), await again.height(4)]).toEqual([large, 20, 20])
    expect([...v.errors, ...again.v.errors]).toEqual([])
  })

  test('Wrap text, a text of two lines and a double click on its edge leave it high enough', async () => {
    const { v, height, changed, size, saved } = await open(row(2, 'Large') + row(3, 'Large too') + row(4, 'Large as well'))
    // (each row has grown before the next is clicked: what is below it moves)
    let large = 0
    for (const r of [2, 3, 4]) {
      await size(`A${r}`, '36')
      large = await changed(r, 20)
    }
    await v.typeCell('B2', 'two words')
    await v.clickCell('B2')
    await v.btn('Wrap text').click()
    await v.clickCell('B3')
    await v.page.keyboard.type('one')
    await v.page.keyboard.press('Alt+Enter')
    await v.page.keyboard.type('two')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B3', 'one\ntwo')
    await v.page.waitForTimeout(300)
    expect([await height(2), await height(3)]).toEqual([large, large])
    expect((await saved()).xml).not.toContain(' ht=')
    const b = (await v.page.locator('.de-grip-r[data-grip-row="3"]').boundingBox())!
    await v.page.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2)
    await v.page.waitForTimeout(300)
    // (a double click writes no height either: the row goes on following what it holds)
    expect(await height(4)).toBe(large)
    expect((await saved()).xml).not.toContain(' ht=')
    // more lines than the large font needs: the row grows
    await v.clickCell('B3')
    await v.page.keyboard.type('1')
    for (const n of '2345') {
      await v.page.keyboard.press('Alt+Enter')
      await v.page.keyboard.type(n)
    }
    await v.page.keyboard.press('Enter')
    expect(await changed(3, large)).toBeGreaterThan(large)
    expect(v.errors).toEqual([])
  })

  test('a row with a height set by hand keeps it (#726); a double click takes it away, and a second one is no step of Undo', async () => {
    const { v, height, changed, size } = await open([2, 3, 4].map((r) => row(r, 'Large', ' ht="15" customHeight="1"')).join(''))
    for (const r of [2, 3, 4]) await size(`A${r}`, '36')
    await v.page.waitForTimeout(300)
    expect(await height(2)).toBe(20)
    await v.clickCell('A2')
    await v.btn('Wrap text').click()
    await v.clickCell('B3')
    await v.page.keyboard.type('one')
    await v.page.keyboard.press('Alt+Enter')
    await v.page.keyboard.type('two')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B3', 'one\ntwo')
    await v.page.waitForTimeout(300)
    expect([await height(2), await height(3)]).toEqual([20, 20])
    const twice = async () => {
      const b = (await v.page.locator('.de-grip-r[data-grip-row="3"]').boundingBox())!
      await v.page.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2)
    }
    await twice()
    const followed = await changed(4, 20)
    expect(followed).toBeGreaterThan(48)
    await v.typeCell('C1', 'q')
    await twice()
    await v.page.waitForTimeout(300)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('C1', '')
    expect(await height(4)).toBe(followed)
    expect(v.errors).toEqual([])
  })

  test('an empty row keeps the height it has or is given, and stays hidden', async () => {
    const { v, height, changed } = await open([row(2, 'a'), '<row r="3" ht="60" customHeight="1"/><row r="4" hidden="1"/><row r="5" ht="6" customHeight="1"/>', row(6, 'b')].join(''))
    expect([await height(3), await height(5), await height(6)]).toEqual([80, 8, 20])
    expect(await v.page.locator('.de-head-r[data-row="3"]').count()).toBe(0)
    const grip = async (r: number) => {
      const b = (await v.page.locator(`.de-grip-r[data-grip-row="${r - 1}"]`).boundingBox())!
      return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
    }
    const { x, y } = await grip(8)
    await v.page.mouse.move(x, y)
    await v.page.mouse.down()
    await v.page.mouse.move(x, y + 30)
    await v.page.mouse.up()
    const dragged = await changed(8, 20)
    expect(dragged).toBeGreaterThan(40)
    await v.page.waitForTimeout(300)
    expect(await height(8)).toBe(dragged)
    const edge = await grip(8)
    await v.page.mouse.dblclick(edge.x, edge.y)
    expect(await changed(8, dragged)).toBe(20)
    await v.page.locator('.de-head-r[data-row="8"]').click({ button: 'right' })
    await v.page.getByText(/^Hide row/).first().click()
    await v.page.locator('.de-head-r[data-row="8"]').waitFor({ state: 'detached' })
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-head-r[data-row="8"]').count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('a sheet whose default row height was set by hand: a wrapped cell gets its lines, though the row was read high', async () => {
    const styles =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="36"/><name val="Calibri"/></font></fonts>' +
      '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf fontId="1" applyFont="1"/></cellXfs></styleSheet>'
    const rows = `<row r="2">${cell('A2', 'Large').replace('<c ', '<c s="1" ')}${cell('B2', 'two words')}</row>`
    const { v, changed, size } = await open(await book({ sheets: [{ name: 'W', rows, head: '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>' }], styles }))
    expect(await changed(2, 20)).toBe(65)
    await size('A2', '11')
    expect(await changed(2, 65)).toBe(20)
    await v.clickCell('B2')
    await v.btn('Wrap text').click()
    expect(await changed(2, 20)).toBeGreaterThan(30)
    expect(v.errors).toEqual([])
  })

  test('Wrap text writes no height: the row follows a wider column, another text and Undo (#726)', async () => {
    const long = 'alpha beta gamma delta epsilon zeta eta theta iota kappa'
    // (the second row is as LibreOffice writes one: a height nobody set by hand)
    const { v, height, changed, saved } = await open(row(2, long) + row(3, long, ' ht="15" customHeight="false"') + row(4, 'x'))
    // (each row has grown before the next is clicked, here too)
    const wrap = async (r: number) => {
      await v.clickCell(`A${r}`)
      await v.btn('Wrap text').click()
      return changed(r, 20)
    }
    const [two, three] = [await wrap(2), await wrap(3)]
    expect(two).toBeGreaterThan(100)
    expect(three).toBe(two)
    expect((await saved()).xml).not.toContain(' ht=')

    // a wider column: one line again
    const edge = (await v.page.locator('.de-grip-c[data-grip-col="0"]').boundingBox())!
    await v.page.mouse.move(edge.x + edge.width / 2, edge.y + edge.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(edge.x + 500, edge.y + edge.height / 2)
    await v.page.mouse.up()
    expect(await changed(2, two)).toBe(20)
    expect(await height(3)).toBe(20)
    await v.page.locator('.de-grid').focus()
    await v.page.keyboard.press('ControlOrMeta+z')
    expect(await changed(2, 20)).toBe(two)

    // another text
    await v.typeCell('A2', 'a')
    expect(await changed(2, two)).toBe(20)
    await v.typeCell('A2', long + ' ' + long)
    expect(await changed(2, 20)).toBeGreaterThan(two)
    expect((await saved()).xml).not.toContain(' ht=')
    expect(v.errors).toEqual([])
  })
})
