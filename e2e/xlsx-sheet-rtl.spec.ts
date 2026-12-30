/** A sheet whose columns run from the right: column A at the right, the pointer and the keys go as it is seen (#195) */
import { describe, expect, test } from 'bun:test'
import { notesBook } from '../test/notes-builder'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (frozen = false, rtl = true) => {
  const pane = frozen ? '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>' : ''
  const head = `<sheetViews><sheetView workbookViewId="0"${rtl ? ' rightToLeft="1"' : ''}>${pane}</sheetView></sheetViews>`
  const grid = Array.from({ length: 6 }, (_, r) => Array.from({ length: 30 }, (_, c) => (r === 3 && c > 1 ? null : `r${r + 1}c${c + 1}`)))
  grid[3][1] = null as unknown as string
  grid[3][0] = 'a text far too long for the column it is in'
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', head, rows: rows(grid) }] })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'rtl.xlsx', editable: true, onSave: true })
}
const ref = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
const box = async (v: Viewer, selector: string, text?: string) => {
  const all = v.page.locator(selector)
  return (await (text === undefined ? all : all.filter({ hasText: new RegExp(`^${text}$`) })).first().boundingBox())!
}
const column = (v: Viewer, name: string) => box(v, '.de-head-c', name)
const cell = (v: Viewer, text: string) => box(v, '.de-cell', text)
const click = async (v: Viewer, text: string) => {
  const b = await cell(v, text)
  await v.page.mouse.click(b.x + b.width / 2, b.y + b.height / 2)
}
const press = async (v: Viewer, key: string) => {
  await v.page.keyboard.press(key)
  return ref(v)
}

describe('a sheet from the right (#195)', () => {
  test('column A at the right, the row headings at its right, the cells over their headings', async () => {
    const v = await open()
    const [grid, a, b, one] = [await box(v, '.de-grid'), await column(v, 'A'), await column(v, 'B'), await box(v, '.de-head-r', '1')]
    expect(b.x + b.width).toBeCloseTo(a.x, 0)
    expect(one.x).toBeCloseTo(a.x + a.width, 0)
    expect(one.x + one.width).toBeCloseTo(grid.x + grid.width, 0)
    const c = await cell(v, 'r1c2')
    expect([c.x, c.width]).toEqual([b.x, b.width])
    // the selection is on the cell clicked
    await click(v, 'r2c2')
    expect(await ref(v)).toBe('B2')
    const [sel, at] = [await box(v, '.de-sel'), await cell(v, 'r2c2')]
    expect(Math.abs(sel.x + sel.width / 2 - (at.x + at.width / 2))).toBeLessThanOrEqual(1.5)
    // the fill handle is at the lower left corner of it
    const handle = await box(v, '.de-fill-handle')
    expect(Math.abs(handle.x + handle.width / 2 - at.x)).toBeLessThanOrEqual(3)
    expect(v.errors).toEqual([])
  })

  test('the arrows go where they point, Tab to the next column, Ctrl+arrow and Home by columns', async () => {
    const v = await open()
    await click(v, 'r2c2')
    expect(await press(v, 'ArrowLeft')).toBe('C2')
    expect(await press(v, 'ArrowRight')).toBe('B2')
    expect(await press(v, 'ArrowRight')).toBe('A2')
    expect(await press(v, 'Tab')).toBe('B2')
    expect(await press(v, 'Shift+Tab')).toBe('A2')
    expect(await press(v, 'ControlOrMeta+ArrowLeft')).toBe('AD2')
    expect(await press(v, 'Home')).toBe('A2')
    await press(v, 'Shift+ArrowLeft')
    const [range, a, b] = [await box(v, '.de-range'), await cell(v, 'r2c1'), await cell(v, 'r2c2')]
    expect([Math.round(range.x), Math.round(range.x + range.width)]).toEqual([Math.round(b.x), Math.round(a.x + a.width)])
    // typed, and entered with an arrow: the next column is to the left
    await press(v, 'ArrowRight')
    await v.page.keyboard.type('x')
    expect(await press(v, 'ArrowLeft')).toBe('B2')
    expect(v.errors).toEqual([])
  })

  test('the scroll begins at the right and goes left, frozen panes stay, a drag past the left edge goes on', async () => {
    const v = await open(true)
    const [a, grid] = [await column(v, 'A'), await box(v, '.de-grid')]
    await click(v, 'r2c2')
    await v.page.mouse.move(grid.x + grid.width / 2, grid.y + 100)
    await v.page.mouse.wheel(-600, 0)
    await v.page.waitForTimeout(200)
    expect(await column(v, 'A')).toEqual(a)
    expect((await column(v, 'M')).x).toBeGreaterThan(grid.x)
    expect(await v.page.locator('.de-head-c').filter({ hasText: /^B$/ }).count()).toBe(0)
    // back to the selected cell
    await v.page.locator('.de-cell-sink').focus()
    await press(v, 'ControlOrMeta+Backspace')
    await press(v, 'Home')
    await v.page.waitForTimeout(200)
    const from = await cell(v, 'r2c2')
    await v.page.mouse.move(from.x + 5, from.y + 5)
    await v.page.mouse.down()
    await v.page.mouse.move(grid.x - 40, from.y + 5, { steps: 4 })
    await v.page.waitForTimeout(600)
    await v.page.mouse.up()
    expect(await v.page.locator('.de-fx-ref').innerText()).toMatch(/^B2:[K-Z]|^B2:A[A-Z]/)
    expect(v.errors).toEqual([])
  })

  test('a column is widened by its left edge; the editor is at the cell', async () => {
    const v = await open()
    const a = await column(v, 'A')
    await v.page.mouse.move(a.x, a.y + a.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(a.x - 40, a.y + a.height / 2, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(300)
    const wide = await column(v, 'A')
    expect(wide.width - a.width).toBeCloseTo(40, 0)
    expect(wide.x + wide.width).toBeCloseTo(a.x + a.width, 0)
    await click(v, 'r2c3')
    await v.page.keyboard.press('F2')
    const [edit, at] = [await box(v, 'textarea.de-cell-edit'), await cell(v, 'r2c3')]
    expect(Math.abs(edit.x + edit.width - (at.x + at.width))).toBeLessThanOrEqual(2)
    expect(v.errors).toEqual([])
  })

  test('a text runs over the empty cells on the side it is seen to run to, not past the start of the sheet', async () => {
    const v = await open()
    const long = 'a text far too long for the column it is in'
    /** how far the text of the cell starts from its left, and how far what shows of it may go past its right edge */
    const shown = (text: string) =>
      v.page.locator('.de-cell').filter({ hasText: text }).first().evaluate((el) => {
        const range = document.createRange()
        range.selectNodeContents(el)
        const [t, b] = [range.getBoundingClientRect(), el.getBoundingClientRect()]
        const [, right = 0] = (/inset\(([^)]*)\)/.exec((el as HTMLElement).style.clipPath)?.[1] ?? '').split(' ').map((x) => parseFloat(x) || 0)
        return { from: Math.round(t.left - b.left), width: b.width, right: -right || 0 }
      })
    // in column A, at the right: to the right there is no column, so it is cut at its cell
    const a = await shown(long)
    expect([a.from, a.right]).toEqual([3, 0])
    // in column C: to the right it runs over the empty B, and no further than A, which holds a text
    await click(v, 'r3c3')
    expect(await press(v, 'ArrowDown')).toBe('C4')
    await v.page.keyboard.type('typed in C and running on to the right')
    await press(v, 'Enter')
    await v.page.waitForTimeout(300)
    const c = await shown('typed in C')
    expect(c.from).toBe(3)
    expect(c.right).toBeCloseTo(c.width, 0)
    expect(v.errors).toEqual([])
  })
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** a text box over B2:D4 */
const BOX =
  '<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>boxed</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>'

/** a sheet of `styles` whose second row holds a text in each of 40 columns */
async function wide(rtl: boolean, style = 0) {
  const row = Array.from({ length: 40 }, (_, c) => `<c r="${c < 26 ? '' : 'A'}${String.fromCharCode(65 + (c % 26))}6" s="${style}" t="inlineStr"><is><t>t${c}</t></is></c>`).join('')
  const file = await book({
    styles: '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf applyAlignment="1"><alignment textRotation="45"/></xf></cellXfs></styleSheet>',
    sheets: [{ name: 'S', head: `<sheetViews><sheetView workbookViewId="0"${rtl ? ' rightToLeft="1"' : ''}/></sheetViews>`, rows: `<row r="6" ht="60" customHeight="1">${row}</row>`, tail: `<drawing xmlns:r="${R}" r:id="rId1"/>` }],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
      'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${BOX}</xdr:wsDr>`,
    },
  })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'wide.xlsx', editable: true, onSave: true })
  await v.page.locator('.de-xl-shapes').waitFor()
  return v
}

describe('what lies over the cells of a sheet from the right (#195)', () => {
  /** how far the text box is from the column it begins at, at their right edges */
  const off = async (v: Viewer, col = 'B') => {
    const [shape, head] = [await box(v, '.de-xl-shapes'), await column(v, col)]
    return [Math.round(shape.x + shape.width - (head.x + head.width)), Math.round(shape.width)]
  }

  test('a text box goes with its columns as they scroll, are resized and are put in before it', async () => {
    const v = await wide(true)
    expect(await off(v)).toEqual([0, 192])
    const at = (await box(v, '.de-xl-shapes')).x
    const grid = await box(v, '.de-grid')
    await v.page.mouse.move(grid.x + grid.width / 2, grid.y + 200)
    await v.page.mouse.wheel(-40, 0)
    await v.page.waitForTimeout(200)
    expect((await box(v, '.de-xl-shapes')).x).toBeCloseTo(at + 40, 0)
    expect(await off(v)).toEqual([0, 192])
    const a = await column(v, 'A')
    await v.page.mouse.move(a.x, a.y + a.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(a.x - 30, a.y + a.height / 2, { steps: 3 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(600)
    expect(await off(v)).toEqual([0, 192])
    const b = await column(v, 'B')
    await v.page.mouse.click(b.x + b.width / 2, b.y + b.height / 2, { button: 'right' })
    await v.page.getByRole('menuitem', { name: 'Insert 1 column right' }).or(v.page.getByRole('menuitem', { name: 'Insert 1 column left' })).first().click()
    await v.page.waitForTimeout(900)
    expect(await off(v, 'C')).toEqual([0, 192])
    expect(v.errors).toEqual([])
  })

  test('tilted text of a column just past the left edge is drawn: it reaches into view', async () => {
    const v = await wide(true, 1)
    const last = (await v.page.locator('.de-head-c').count()) - 1
    for (const c of [last + 1, last + 8]) expect([c, await v.page.locator('.de-cell').filter({ hasText: new RegExp(`^t${c}$`) }).count()]).toEqual([c, 1])
    expect(v.errors).toEqual([])
  })

  test('from the left, a scroll past the start (as an elastic one) still moves the cells back', async () => {
    const v = await wide(false)
    const a = await column(v, 'A')
    await v.page.locator('.de-grid').evaluate((el) => {
      Object.defineProperty(el, 'scrollLeft', { configurable: true, get: () => -30 })
      el.dispatchEvent(new Event('scroll'))
    })
    await v.page.waitForTimeout(200)
    expect((await column(v, 'A')).x).toBeCloseTo(a.x + 30, 0)
  })
})

test('the web page of a sheet from the right opens at column A, also when it is wider than the window', async () => {
  const b = await book({ sheets: [{ name: 'S', head: '<sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews>', rows: rows([Array.from({ length: 30 }, (_, i) => `col${i + 1}`)]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await b.arrayBuffer()).toString('base64')}`, name: 'w.xlsx' })
  const { text } = await v.downloadAs('Web page (current sheet)')
  const page = await v.ctx.newPage()
  await page.setViewportSize({ width: 600, height: 300 })
  await page.setContent(text)
  const [a, last] = await page.evaluate(() => [0, 29].map((i) => document.querySelectorAll('td')[i].getBoundingClientRect().right))
  expect(a).toBeLessThanOrEqual(600)
  expect(a).toBeGreaterThan(400)
  expect(last).toBeLessThan(0)
})

describe('the web page of a sheet from the right has things where the screen has them (#195, #284)', () => {
  const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  const show = async (file: Blob) => viewer({ src: `data:${XLSX};base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'w.xlsx' })
  const webPage = async (v: Viewer) => {
    const { text } = await v.downloadAs('Web page (current sheet)')
    const page = await v.ctx.newPage()
    await page.setViewportSize({ width: 1600, height: 900 })
    await page.setContent(text)
    return page
  }
  /** a box of its own text over the cells `c0`,`r0` to `c1`,`r1`, 7 px in from the first */
  const shape = (id: number, text: string, c0: number, r0: number, c1: number, r1: number) => {
    const corner = (tag: string, c: number, r: number) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>${7 * 9525}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`
    return `<xdr:twoCellAnchor>${corner('from', c0, r0)}${corner('to', c1, r1)}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="s${id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`
  }

  test('drawings: hanging from a cell, over a merged cell, past the used cells, beside frozen and folded columns', async () => {
    const names = ['plain', 'merged', 'far']
    const file = await book({
      sheets: [
        {
          name: 'S',
          head: '<sheetViews><sheetView workbookViewId="0" rightToLeft="1"><pane xSplit="1" topLeftCell="B1" state="frozen"/></sheetView></sheetViews><cols><col min="3" max="3" width="9" hidden="1" outlineLevel="1"/><col min="4" max="4" width="20" customWidth="1"/></cols>',
          rows: rows([['first', 'b', 'c', 'd', 'e']]),
          tail: `<mergeCells count="1"><mergeCell ref="B6:D8"/></mergeCells><drawing xmlns:r="${R}" r:id="rId1"/>`,
        },
      ],
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
        'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${shape(2, 'plain', 1, 1, 4, 4)}${shape(3, 'merged', 3, 6, 4, 9)}${shape(4, 'far', 8, 12, 10, 15)}</xdr:wsDr>`,
      },
    })
    const v = await show(file)
    await v.page.locator('.de-xl-shapes').first().waitFor()
    /** from the right edge of column A and the top of the first drawing to each drawing, and its width */
    const places = async (page: Viewer['page'], drawing: string) => {
      const a = (await page.getByText('first', { exact: true }).last().evaluate((el) => (el.closest('td, .de-cell') as HTMLElement).getBoundingClientRect().toJSON())) as DOMRect
      const boxes = await Promise.all(names.map(async (name) => (await page.locator(drawing).filter({ hasText: name }).first().boundingBox())!))
      // (not from the top of row 1: the web page sets a row with text a little taller, whichever way the sheet runs)
      return boxes.map((b) => [b.x + b.width - a.right, b.y - boxes[0].y, b.width])
    }
    const screen = await places(v.page, '.de-xl-shapes')
    const page = await webPage(v)
    const web = await places(page, '.de-print-drawing')
    web.forEach((at, i) => at.forEach((x, k) => expect([names[i], k, Math.abs(x - screen[i][k]) <= 2]).toEqual([names[i], k, true])))
    // what a drawing shows is not mirrored
    expect(await page.locator('.de-print-drawing > div').evaluateAll((els) => els.map((el) => getComputedStyle(el).direction))).toEqual(['ltr', 'ltr', 'ltr'])
    expect(v.errors).toEqual([])
  })

  test('the mark of a comment is in the corner it has on screen, with its sides', async () => {
    const v = await show(await notesBook([{ ref: 'B2', text: 'a note', author: 'Ann' }], { head: '<sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews>', rows: [['a', 'b'], ['c', 'marked']] }))
    const at = async (page: Viewer['page'], mark: string) => {
      const [m, cell] = [(await page.locator(mark).boundingBox())!, await page.getByText('marked', { exact: true }).evaluate((el) => (el.closest('td, .de-cell') as HTMLElement).getBoundingClientRect().toJSON() as DOMRect)]
      return [m.x - cell.x, m.y - cell.y]
    }
    await v.page.locator('.de-cm-mark').waitFor()
    const screen = await at(v.page, '.de-cm-mark')
    const page = await webPage(v)
    const web = await at(page, '.de-print-mark')
    expect(Math.abs(web[0] - screen[0])).toBeLessThanOrEqual(2)
    expect(Math.abs(web[1] - screen[1])).toBeLessThanOrEqual(2)
    // the colored half is the one towards the corner: the clear one is at its right
    expect(await page.locator('.de-print-mark').evaluate((el) => [getComputedStyle(el).borderRightWidth, getComputedStyle(el).borderLeftWidth])).toEqual(['8px', '0px'])
    expect(v.errors).toEqual([])
  })

  test('turned and stacked text is set in its cell as on screen, not mirrored', async () => {
    const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="4"><xf/><xf applyAlignment="1"><alignment textRotation="45"/></xf><xf applyAlignment="1"><alignment textRotation="255"/></xf><xf applyAlignment="1"><alignment textRotation="90" horizontal="right"/></xf></cellXfs></styleSheet>'
    const cell = (ref: string, text: string, s: number) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${text}</t></is></c>`
    const v = await show(await book({ styles, sheets: [{ name: 'S', head: '<sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews><cols><col min="1" max="3" width="14" customWidth="1"/></cols>', rows: `<row r="1" ht="90" customHeight="1">${cell('A1', 'tilted', 1)}${cell('B1', 'stack', 2)}${cell('C1', 'upward', 3)}</row>` }] }))
    const at = (page: Viewer['page'], grid: string) =>
      Promise.all(
        ['tilted', 'stack', 'upward'].map((word) =>
          page.locator(grid).getByText(word, { exact: true }).evaluate((el) => {
            const cell = (el.closest('td, .de-cell') as HTMLElement).getBoundingClientRect()
            const b = el.getBoundingClientRect()
            return [b.x + b.width / 2 - cell.x, b.bottom - cell.bottom, b.height]
          }),
        ),
      )
    const screen = await at(v.page, '.de-grid')
    const web = await at(await webPage(v), '.de-print-sheet')
    web.forEach((t, i) => t.forEach((x, k) => expect([i, k, Math.abs(x - screen[i][k]) <= 3]).toEqual([i, k, true])))
    expect(v.errors).toEqual([])
  })
})
