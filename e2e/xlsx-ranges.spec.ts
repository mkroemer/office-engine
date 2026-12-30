/** #411: several ranges selected with Ctrl/⌘ or Shift+F8, and what the commands then do */
import { describe, expect, test } from 'bun:test'
import { book, rows, type SheetSpec } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const serve = async (sheets: SheetSpec[] = [sheet([[1, 2, 3, 4, 5], [6, 7, 8, 9, 10], [11, 12, 13, 14, 15], [16, 17, 18, 19, 20], [21, 22, 23, 24, 25]])]) => {
  const b64 = Buffer.from(await (await book({ sheets })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'ranges.xlsx', editable: true, onSave: true })
}
const sheet = (grid: Parameters<typeof rows>[0], tail = ''): SheetSpec => ({ name: 'Sheet1', rows: rows(grid), tail })
const ref = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
const active = async (v: Viewer, cell: string) => {
  await v.page.waitForFunction((r) => document.querySelector<HTMLElement>('.de-fx')?.dataset.shown === r, cell, { timeout: 10_000 }).catch(() => {})
  expect(await v.page.locator('.de-fx').getAttribute('data-shown')).toBe(cell)
}
const keys = async (v: Viewer, ...list: string[]) => {
  for (const k of list) await v.page.keyboard.press(k)
}
const holding = async (v: Viewer, key: string, fn: () => Promise<unknown>) => {
  await v.page.keyboard.down(key)
  await fn()
  await v.page.keyboard.up(key)
}
const add = (v: Viewer, a: string, b?: string) => holding(v, 'ControlOrMeta', () => (b ? drag(v, a, b) : v.clickCell(a)))
const drag = async (v: Viewer, a: string, b: string) => {
  const [p, q] = [await v.cellPoint(a), await v.cellPoint(b)]
  await v.page.mouse.move(p.x, p.y)
  await v.page.mouse.down()
  await v.page.mouse.move(q.x, q.y, { steps: 4 })
  await v.page.mouse.up()
}
const header = (v: Viewer, kind: 'c' | 'r', name: string) => v.page.locator(`.de-head-${kind}`).filter({ hasText: new RegExp(`^${name}$`) })
/** the cells a screen reader is told are selected, of A1:E5 */
const selected = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-cell[aria-selected="true"]')]
      .map((x) => x.id.split('-').slice(-2).map(Number))
      .filter(([r, c]) => r < 5 && c < 5)
      .map(([r, c]) => 'ABCDE'[c] + (r + 1))
      .sort()
      .join(' '),
  )
const toast = (v: Viewer) => v.page.locator('.de-toast').innerText()
const values = async (v: Viewer, cells: string[]) => {
  const s = await xlsxSheet((await v.save()).bytes)
  return cells.map((c) => s.cell(c)).join('|')
}
const figures = async (v: Viewer, text: string) => {
  await v.page.waitForFunction((t) => document.querySelector('.de-tab-bar')?.textContent?.includes(t), text, { timeout: 10_000 }).catch(() => {})
  expect(await v.page.locator('.de-tab-bar').innerText()).toContain(text)
}

describe('several ranges (#411)', () => {
  test('Ctrl+click and Ctrl+drag add ranges; a click or an arrow ends them; Ctrl+click on a selected cell takes it out', async () => {
    const v = await serve()
    await drag(v, 'A1', 'B2')
    await add(v, 'D1')
    await add(v, 'C4', 'D5')
    await active(v, 'C4')
    expect(await ref(v)).toBe('C4')
    expect(await selected(v)).toBe('A1 A2 B1 B2 C4 C5 D1 D4 D5')
    // 1 2 6 7, 4, 18 19 23 24
    await figures(v, '104')
    expect(await header(v, 'c', 'D').getAttribute('class')).toContain('de-head-on')
    expect(await header(v, 'r', '3').getAttribute('class')).not.toContain('de-head-on')
    // one tint layer, the active cell left out of it, and no fill handle
    expect(await v.page.locator('.de-ranges').count()).toBeGreaterThan(0)
    expect(await v.page.locator('.de-range, .de-fill-handle').count()).toBe(0)
    expect(await v.page.locator('textarea.de-cell-sink').getAttribute('aria-label')).toBe('3 ranges selected: A1:B2, D1, C4:D5; active cell C4')
    await add(v, 'B2')
    expect(await selected(v)).toBe('A1 A2 B1 C4 C5 D1 D4 D5')
    await add(v, 'C4', 'D4')
    expect(await selected(v)).toBe('A1 A2 B1 C5 D1 D5')
    await keys(v, 'ArrowDown')
    expect(await v.page.locator('.de-ranges').count()).toBe(0)
    await add(v, 'A1')
    await v.clickCell('B3')
    expect(await selected(v)).toBe('B3')
    expect(v.errors).toEqual([])
  })

  test('Shift+click and Shift+arrows change the range with the active cell', async () => {
    const v = await serve()
    await v.clickCell('A1')
    await add(v, 'C3')
    await keys(v, 'Shift+ArrowRight', 'Shift+ArrowDown')
    expect(await selected(v)).toBe('A1 C3 C4 D3 D4')
    await holding(v, 'Shift', () => v.clickCell('E3'))
    expect(await selected(v)).toBe('A1 C3 D3 E3')
    expect(v.errors).toEqual([])
  })

  test('Enter and Tab go through every range', async () => {
    const v = await serve()
    await drag(v, 'A1', 'A2')
    await add(v, 'C1')
    await add(v, 'E4', 'E5')
    for (const c of ['E5', 'A1', 'A2', 'C1', 'E4']) {
      await keys(v, 'Enter')
      await active(v, c)
    }
    for (const c of ['C1', 'A2', 'A1', 'E5']) {
      await keys(v, 'Shift+Tab')
      await active(v, c)
    }
    await keys(v, '7', 'Enter')
    await active(v, 'A1')
    // a range of a hidden row is passed over
    await header(v, 'r', '3').click()
    await keys(v, 'Control+9')
    await v.clickCell('A1')
    await v.page.locator('.de-fx-ref').click()
    await v.page.keyboard.type('B1,B3,C1')
    await keys(v, 'Enter')
    await v.page.locator('.de-ranges').first().waitFor()
    await keys(v, 'Enter')
    await active(v, 'C1')
    expect(await values(v, ['E5', 'A1'])).toBe('7|1')
    expect(v.errors).toEqual([])
  })

  test('formats, Delete and Ctrl+Enter go to all of them, each as one step of Undo that keeps the selection', async () => {
    const v = await serve()
    await drag(v, 'A1', 'B1')
    await add(v, 'D3')
    await keys(v, 'ControlOrMeta+b', 'Delete')
    await figures(v, '')
    expect(await values(v, ['A1', 'B1', 'C1', 'D3'])).toBe('||3|')
    await v.page.locator('textarea.de-cell-sink').focus()
    await keys(v, 'ControlOrMeta+z')
    expect(await values(v, ['A1', 'B1', 'D3'])).toBe('1|2|14')
    await v.page.locator('textarea.de-cell-sink').focus()
    expect(await selected(v)).toBe('A1 B1 D3')
    await v.page.keyboard.type('=D5')
    await keys(v, 'ControlOrMeta+Enter')
    // the formula keeps its relative references, from the active cell (D3): D5, A3 and B3
    expect(await values(v, ['D3', 'A1', 'B1', 'C1'])).toBe('24|11|12|3')
    expect(await selected(v)).toBe('A1 B1 D3')
    expect(v.errors).toEqual([])
  })

  test('a number format that widens columns, on two ranges, is still one step of Undo', async () => {
    const v = await serve([sheet([[123456.5, null, null], [null, null, null], [null, null, 123456.5]])])
    const width = async (name: string) => (await header(v, 'c', name).boundingBox())!.width
    const before = [await width('A'), await width('C')]
    await v.clickCell('A1')
    await add(v, 'C3')
    await keys(v, 'Control+Shift+Digit4')
    await v.page.waitForFunction((w) => [...document.querySelectorAll('.de-head-c')].filter((x) => /^[AC]$/.test(x.textContent!)).every((x, i) => x.getBoundingClientRect().width > w[i]), before)
    await keys(v, 'ControlOrMeta+z')
    await v.page.waitForFunction((w) => [...document.querySelectorAll('.de-head-c')].filter((x) => /^[AC]$/.test(x.textContent!)).every((x, i) => Math.abs(x.getBoundingClientRect().width - w[i]) < 1), before)
    expect(await v.page.locator('.de-cell', { hasText: '$' }).count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('copy, fill and sort say that they take one range, and do nothing', async () => {
    const v = await serve()
    const said = 'This takes one range: select a single range'
    await v.clickCell('B1')
    await keys(v, 'ControlOrMeta+c')
    await v.clickCell('A1')
    await add(v, 'C3')
    await keys(v, 'ControlOrMeta+v')
    expect(await toast(v)).toBe(said)
    for (const k of ['ControlOrMeta+c', 'ControlOrMeta+x', 'ControlOrMeta+d']) {
      await keys(v, k)
      expect(await toast(v)).toBe(said)
    }
    expect(await values(v, ['A1', 'C3'])).toBe('1|13')
    expect(v.errors).toEqual([])
  })

  test('headings: Ctrl adds columns and rows, hide and delete take them all', async () => {
    const v = await serve()
    await header(v, 'r', '2').click()
    await holding(v, 'ControlOrMeta', () => header(v, 'r', '4').click())
    expect(await selected(v)).toBe('A2 A4 B2 B4 C2 C4 D2 D4 E2 E4')
    // 6 to 10 and 16 to 20
    await figures(v, '130')
    await keys(v, 'Control+Minus')
    expect(await values(v, ['A1', 'A2', 'A3', 'A4'])).toBe('1|11|21|')
    await header(v, 'c', 'A').click()
    await holding(v, 'ControlOrMeta', () => header(v, 'c', 'C').click())
    await keys(v, 'Control+0')
    await v.page.waitForFunction(() => ![...document.querySelectorAll('.de-head-c')].some((x) => /^[AC]$/.test(x.textContent!)))
    expect(await header(v, 'c', 'B').count()).toBeGreaterThan(0)
    expect(v.errors).toEqual([])
  })

  test('Shift+F8 adds a range with the keys, and Escape ends the mode', async () => {
    const v = await serve()
    await v.clickCell('A1')
    await keys(v, 'Shift+F8')
    expect(await v.page.locator('.de-addmode').count()).toBe(1)
    await keys(v, 'ArrowRight', 'ArrowRight', 'ArrowDown')
    expect(await selected(v)).toBe('A1 C2')
    await keys(v, 'Shift+ArrowDown', 'Shift+F8', 'ArrowRight', 'ArrowRight')
    expect(await selected(v)).toBe('A1 C2 C3 E2')
    await keys(v, 'Escape')
    expect(await v.page.locator('.de-addmode').count()).toBe(0)
    expect(await selected(v)).toBe('A1 C2 C3 E2')
    await keys(v, 'ArrowDown')
    expect(await selected(v)).toBe('E3')
    expect(v.errors).toEqual([])
  })

  test('the Name box takes a list of ranges, and a formula takes Ctrl+click as the next reference', async () => {
    const v = await serve()
    const box = v.page.locator('.de-fx-ref')
    await box.click()
    await v.page.keyboard.type('A1:B2,D4')
    await keys(v, 'Enter')
    // (A1 is the active cell before too: the ranges are waited for)
    await v.page.locator('.de-ranges').first().waitFor()
    expect(await selected(v)).toBe('A1 A2 B1 B2 D4')
    await v.clickCell('E5')
    await v.page.keyboard.type('=SUM(')
    await v.clickCell('A1')
    await add(v, 'C1', 'C2')
    await add(v, 'D3')
    expect(await v.page.locator('textarea.de-cell-edit').inputValue()).toBe('=SUM(A1,C1:C2,D3')
    await keys(v, 'Enter')
    // 1 + 3 + 8 + 14
    await v.clickCell('E5')
    await active(v, 'E5')
    expect(await v.page.locator('textarea.de-fx-val').inputValue()).toBe('=SUM(A1,C1:C2,D3)')
    expect(v.errors).toEqual([])
  })

  test('merge does each range by itself', async () => {
    const v = await serve()
    await drag(v, 'A1', 'B1')
    await add(v, 'D3', 'E3')
    await v.cellPoint('D3').then((p) => v.page.mouse.click(p.x, p.y, { button: 'right' }))
    expect(await selected(v)).toBe('A1 B1 D3 E3')
    await v.page.getByRole('menuitem', { name: /^Merge/ }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-toast')?.textContent?.includes('Undo') || document.querySelector('.de-toast'))
    const saved = await xlsxSheet((await v.save()).bytes)
    expect(saved.merges).toEqual([{ r0: 0, c0: 0, r1: 0, c1: 1 }, { r0: 2, c0: 3, r1: 2, c1: 4 }])
    expect(v.errors).toEqual([])
  })

  test('an edge dragged sizes every column selected, and the menu takes the rows of all ranges', async () => {
    const v = await serve()
    await header(v, 'c', 'A').click()
    await holding(v, 'ControlOrMeta', () => header(v, 'c', 'C').click())
    const width = async (name: string) => (await header(v, 'c', name).boundingBox())!.width
    const before = await width('A')
    const grip = (await v.page.locator('[data-grip-col="2"]').first().boundingBox())!
    await v.page.mouse.move(grip.x + grip.width / 2, grip.y + grip.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(grip.x + 40, grip.y + grip.height / 2, { steps: 3 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(300)
    expect(await width('A')).toBeGreaterThan(before + 20)
    expect(await width('C')).toBe(await width('A'))
    expect(await width('B')).toBe(before)
    await v.clickCell('A2')
    await add(v, 'B4')
    const p = await v.cellPoint('B4')
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.getByRole('menuitem', { name: 'Delete the selected rows' }).click()
    await v.page.waitForTimeout(300)
    expect(await values(v, ['A1', 'A2', 'A3'])).toBe('1|11|21')
    expect(v.errors).toEqual([])
  })

  test('right to left, with frozen panes and zoomed out, each range is tinted over its own cells', async () => {
    const head = '<sheetViews><sheetView workbookViewId="0" rightToLeft="1" zoomScale="80"><pane xSplit="1" ySplit="1" topLeftCell="B2" state="frozen"/></sheetView></sheetViews>'
    const v = await serve([{ name: 'S', head, rows: rows([[1, 2, 3, 4], [5, 6, 7, 8], [9, 10, 11, 12]]) }])
    await v.clickCell('A1')
    await add(v, 'C3')
    await add(v, 'D2')
    // (the active cell, D2, is left clear: a tint over A1 and one over C3)
    const boxes = await v.page.locator('.de-ranges > div').evaluateAll((all) => all.map((x) => x.getBoundingClientRect()).map((b) => [Math.round(b.x + b.width / 2), Math.round(b.y + b.height / 2)]))
    const want = await Promise.all(['A1', 'C3'].map((c) => v.cellPoint(c)))
    expect(boxes.length).toBe(2)
    for (const p of want) expect(boxes.some(([x, y]) => Math.abs(x - p.x) <= 2 && Math.abs(y - p.y) <= 2)).toBe(true)
    expect(v.errors).toEqual([])
  })

  const FIVE = ['A1', 'B1', 'D1', 'E1', 'A2', 'D2', 'A3', 'C3', 'E5']
  const FULL = '1|2|4|5|6|9|11|13|25'
  const menu = async (v: Viewer, cell: string) => {
    const p = await v.cellPoint(cell)
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.getByRole('menuitem', { name: 'Copy' }).waitFor()
    const items = await v.page.getByRole('menuitem').allInnerTexts()
    await v.page.keyboard.press('Escape')
    return items.map((x) => x.split('\n')[0])
  }
  const offered = async (v: Viewer, cell: string) => {
    const items = await menu(v, cell)
    return [items.some((x) => /^Delete the selected rows|^Insert \d+ rows? above|^Hide the selected rows/.test(x)), items.some((x) => /^Delete the selected columns|^Insert \d+ columns?|^Hide the selected columns/.test(x))]
  }
  /** which items of the toolbar's Rows menu can be picked */
  const toolbarRows = async (v: Viewer) => {
    await v.page.getByTitle('Insert, delete or hide rows & columns').click()
    const items = await v.page.getByRole('option').or(v.page.getByRole('menuitem')).evaluateAll((all) => all.filter((x) => !(x as HTMLButtonElement).disabled && x.getAttribute('aria-disabled') !== 'true').map((x) => x.textContent!.trim()))
    await v.page.keyboard.press('Escape')
    return items.join()
  }

  test('a whole column among several ranges: no command of rows is offered or done, and the other way round', async () => {
    const v = await serve()
    await v.clickCell('A2')
    await holding(v, 'ControlOrMeta', () => header(v, 'c', 'D').click())
    expect(await offered(v, 'A2')).toEqual([false, true])
    expect(await toolbarRows(v)).toMatch(/column/i)
    // (but to unhide, which takes nothing from anybody)
    expect((await toolbarRows(v)).replace(/Unhide rows/, '')).not.toMatch(/\brow/i)
    expect(await toolbarRows(v)).toContain('Unhide rows')
    await keys(v, 'Control+9')
    expect(await toast(v)).toBe('The selection has whole columns: it names no rows')
    expect(await values(v, FIVE)).toBe(FULL)
    await v.clickCell('B5')
    await v.clickCell('A1')
    await holding(v, 'ControlOrMeta', () => header(v, 'r', '4').click())
    expect(await offered(v, 'A1')).toEqual([true, false])
    expect((await toolbarRows(v)).replace(/Unhide columns/, '')).not.toMatch(/column(?!.*row)/i)
    expect(await toolbarRows(v)).toContain('Unhide columns')
    await keys(v, 'Control+0')
    expect(await toast(v)).toBe('The selection has whole rows: it names no columns')
    // both at once: neither
    await holding(v, 'ControlOrMeta', () => header(v, 'c', 'B').click())
    expect(await offered(v, 'B2')).toEqual([false, false])
    expect(await values(v, FIVE)).toBe(FULL)
    expect(v.errors).toEqual([])
  })

  test('with a whole column selected, alone or among others, Unhide rows still gives every row back; with a whole row, the columns', async () => {
    const v = await serve()
    const shown = async (kind: 'r' | 'c', name: string) => header(v, kind, name).count()
    const unhide = async () => (await v.page.getByTitle('Insert, delete or hide rows & columns').click(), v.option('Unhide rows').click(), v.page.waitForTimeout(400))
    for (const several of [false, true]) {
      await v.clickCell('A2')
      await keys(v, 'Control+9')
      await v.page.waitForTimeout(300)
      expect(await shown('r', '2')).toBe(0)
      await header(v, 'c', 'B').click()
      if (several) await holding(v, 'ControlOrMeta', () => header(v, 'c', 'D').click())
      await unhide()
      expect(await shown('r', '2')).toBe(1)
      await v.clickCell('B1')
      await keys(v, 'Control+0')
      await v.page.waitForTimeout(300)
      expect(await shown('c', 'B')).toBe(0)
      await header(v, 'r', '3').click()
      if (several) await holding(v, 'ControlOrMeta', () => header(v, 'r', '5').click())
      await keys(v, 'Control+Shift+Digit0')
      await v.page.waitForTimeout(400)
      expect(await shown('c', 'B')).toBe(1)
    }
    expect(await values(v, FIVE)).toBe(FULL)
    expect(v.errors).toEqual([])
  })

  test('with a whole row among the ranges, a column edge dragged sizes that column alone', async () => {
    const v = await serve()
    await header(v, 'c', 'A').click()
    await holding(v, 'ControlOrMeta', () => header(v, 'c', 'C').click())
    await holding(v, 'ControlOrMeta', () => header(v, 'r', '4').click())
    const width = async (name: string) => (await header(v, 'c', name).boundingBox())!.width
    const before = await width('A')
    const grip = (await v.page.locator('[data-grip-col="2"]').first().boundingBox())!
    await v.page.mouse.move(grip.x + grip.width / 2, grip.y + grip.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(grip.x + 40, grip.y + grip.height / 2, { steps: 3 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(300)
    expect(await width('C')).toBeGreaterThan(before + 20)
    expect(await width('A')).toBe(before)
    expect(v.errors).toEqual([])
  })

  test('a cell taken out stays out beside a merged cell', async () => {
    const v = await serve([sheet([[1, 2, 3], [4, 5, 6], [null, 8, 9]], '<mergeCells count="1"><mergeCell ref="A2:A3"/></mergeCells>')])
    await drag(v, 'A1', 'C3')
    await add(v, 'C3')
    await keys(v, 'Delete')
    await v.page.waitForTimeout(300)
    expect(await values(v, ['A1', 'A2', 'B2', 'C2', 'B3', 'C3'])).toBe('|||||9')
    expect(v.errors).toEqual([])
  })

  test('a cell of a whole column is not taken out: the click does nothing', async () => {
    const v = await serve()
    await header(v, 'c', 'B').click()
    await add(v, 'B3')
    expect(await selected(v)).toBe('B1 B2 B3 B4 B5')
    expect(await v.page.locator('.de-ranges').count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('a range whose rows an Undo takes away leaves the others', async () => {
    const v = await serve()
    const p = await v.cellPoint('A2')
    await v.clickCell('A2')
    await v.page.mouse.click(p.x, p.y, { button: 'right' })
    await v.page.getByRole('menuitem', { name: 'Insert 1 row above' }).click()
    // (else the click on A2 makes a double click with the right one)
    await v.page.waitForTimeout(700)
    await v.clickCell('A2')
    await add(v, 'C4')
    // two ranges: the empty cell of the new row, and C4
    expect(await v.page.locator('.de-ranges > div').count()).toBe(1)
    await keys(v, 'ControlOrMeta+z')
    await v.page.waitForTimeout(500)
    expect(await v.page.locator('.de-ranges').count()).toBe(0)
    expect(await ref(v)).toBe('C4')
    expect(v.errors).toEqual([])
  })

  test('the brush paints every range a Ctrl+click leaves', async () => {
    const v = await serve()
    await v.clickCell('A1')
    await keys(v, 'ControlOrMeta+b')
    await v.page.getByTitle(/^Paint format/).click()
    await add(v, 'C3')
    await v.page.waitForTimeout(500)
    const weight = (r: number, c: number) => v.page.locator(`.de-cell[id$="-${r}-${c}"]`).evaluate((x) => getComputedStyle(x).fontWeight)
    expect([await weight(0, 0), await weight(2, 2), await weight(1, 1)]).toEqual(['700', '700', '400'])
    // the brush is gone with the gesture
    await v.clickCell('E5')
    await v.page.waitForTimeout(300)
    expect(await weight(4, 4)).toBe('400')
    expect(v.errors).toEqual([])
  })

  test('Ctrl+drag past the grid’s edge goes on with the new range', async () => {
    const v = await serve([sheet(Array.from({ length: 300 }, (_, i) => [i + 1, i + 1]))])
    await v.clickCell('A1')
    const from = await v.cellPoint('B3')
    const grid = (await v.page.locator('.de-grid').boundingBox())!
    await v.page.keyboard.down('ControlOrMeta')
    await v.page.mouse.move(from.x, from.y)
    await v.page.mouse.down()
    await v.page.mouse.move(from.x, grid.y + grid.height + 30, { steps: 5 })
    await v.page.waitForTimeout(1200)
    await v.page.mouse.up()
    await v.page.keyboard.up('ControlOrMeta')
    const said = await v.page.locator('.de-tab-bar').innerText()
    expect(await ref(v)).toBe('B3')
    // A1 and a block of column B far longer than the view
    await keys(v, 'Delete')
    await v.page.waitForTimeout(500)
    expect(await values(v, ['A1', 'A2', 'B2', 'B3', 'B40'])).toBe('|2|2||')
    expect(said).not.toBe('')
    expect(v.errors).toEqual([])
  })

  test('F4 goes on a reference added to a formula with Ctrl+click', async () => {
    const v = await serve()
    await v.clickCell('E5')
    await v.page.keyboard.type('=SUM(')
    await v.clickCell('A1')
    await add(v, 'C1', 'C2')
    await keys(v, 'F4')
    expect(await v.page.locator('textarea.de-cell-edit').inputValue()).toBe('=SUM(A1,$C$1:$C$2')
    await keys(v, 'Escape')
    expect(v.errors).toEqual([])
  })

  test('ranges far apart in a long sheet, not all of it drawn, are all written', async () => {
    const at = [1, 2, 3, 2497, 2498, 2499, 2500]
    const v = await serve([{ name: 'Sheet1', rows: at.map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${r}</v></c></row>`).join('') }])
    const box = v.page.locator('.de-fx-ref')
    await box.click()
    await v.page.keyboard.type('A2,A2498:B2499,B2500')
    await keys(v, 'Enter')
    await v.page.locator('.de-ranges').first().waitFor()
    await keys(v, 'Delete')
    await v.page.waitForTimeout(800)
    const saved = await xlsxSheet((await v.save()).bytes)
    const far: any = await saved.engine.call('xlsx.block', [0, 2400, 2500])
    const value = (r: number, c: number) => far.rows.find((x: any) => x.r === r - 1)?.cells.find((x: any) => x[0] === c)?.[1] ?? ''
    expect([saved.cell('A1'), saved.cell('A2'), value(2497, 0), value(2498, 0), value(2499, 1), value(2500, 1), value(2500, 0)].join('|')).toBe('1||2497||||2500')
    expect(v.errors).toEqual([])
  })

  test.if(process.platform === 'darwin')('on a Mac, Control+click on one of several ranges opens the menu and keeps them', async () => {
    const v = await serve()
    await v.clickCell('A1')
    await add(v, 'C3')
    await holding(v, 'Control', () => v.clickCell('A1'))
    expect(await selected(v)).toBe('A1 C3')
    expect(v.errors).toEqual([])
  })

  test('1,000 ranges: a key press stays quick', async () => {
    const v = await serve()
    const list = Array.from({ length: 1000 }, (_, i) => `A${i * 2 + 1}`).join(',')
    const box = v.page.locator('.de-fx-ref')
    await box.click()
    await box.fill(list).catch(() => v.page.keyboard.insertText(list))
    await keys(v, 'Enter')
    await v.page.locator('.de-ranges').first().waitFor()
    const t = Date.now()
    for (let i = 0; i < 5; i++) await keys(v, 'Shift+ArrowRight')
    await v.page.evaluate(() => new Promise((r) => requestAnimationFrame(() => r(0))))
    const each = (Date.now() - t) / 5
    console.log('ms for each key with 1,000 ranges:', each)
    expect(each).toBeLessThan(250)
    await keys(v, 'ControlOrMeta+b')
    expect(await toast(v)).toBe('Too many ranges for one command: 100 at most')
    expect(v.errors).toEqual([])
  })
})

describe('several ranges with the last keys (#411, #444)', () => {
  const bold = async (v: Viewer, cell: string) => (await v.clickCell(cell), await v.page.waitForTimeout(300), v.page.locator('.de-ebar button[aria-label^="Bold"]').getAttribute('aria-pressed'))

  test('F4 does the command again to all ranges selected then, one step of Undo', async () => {
    const v = await serve()
    await v.clickCell('A1')
    await keys(v, 'ControlOrMeta+b')
    await v.clickCell('B2')
    await add(v, 'D4')
    await keys(v, 'F4')
    expect([await bold(v, 'B2'), await bold(v, 'D4'), await bold(v, 'C3')]).toEqual(['true', 'true', 'false'])
    await keys(v, 'ControlOrMeta+z')
    await v.page.waitForTimeout(600)
    expect([await bold(v, 'B2'), await bold(v, 'D4'), await bold(v, 'A1')]).toEqual(['false', 'false', 'true'])
    expect(v.errors).toEqual([])
  })

  test('Format cells gives its format to every range, one step of Undo; what they differ in is mixed', async () => {
    const v = await serve()
    await v.clickCell('A1')
    await keys(v, 'ControlOrMeta+b')
    await v.clickCell('A1')
    await add(v, 'C3')
    await keys(v, 'Control+1')
    const dialog = v.page.getByRole('dialog', { name: 'Format cells' })
    await dialog.getByRole('tab', { name: 'Font' }).click()
    expect(await dialog.getByLabel('Bold').evaluate((e) => (e as HTMLInputElement).indeterminate)).toBe(true)
    await dialog.getByLabel('Italic').check()
    await dialog.getByRole('button', { name: 'OK' }).click()
    const italic = async (cell: string) => (await v.clickCell(cell), v.page.locator('.de-ebar button[aria-label^="Italic"]').getAttribute('aria-pressed'))
    await v.page.waitForTimeout(500)
    expect([await italic('A1'), await italic('C3'), await italic('B2'), await bold(v, 'A1'), await bold(v, 'C3')]).toEqual(['true', 'true', 'false', 'true', 'false'])
    await keys(v, 'ControlOrMeta+z')
    await v.page.waitForTimeout(600)
    expect([await italic('A1'), await italic('C3')]).toEqual(['false', 'false'])
    expect(v.errors).toEqual([])
  })

  test('with formulas shown, several ranges are still not copied, and their figures are of the values', async () => {
    const v = await serve([sheet([[1, { f: 'A1*40', v: 40 }], [2, 3]])])
    await keys(v, 'Control+Backquote')
    await v.clickCell('A1')
    await add(v, 'B1')
    await figures(v, 'Sum: 41')
    await keys(v, 'ControlOrMeta+c')
    expect(await toast(v)).toContain('one')
    expect(await v.page.locator('.de-taken').count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('F4 of a command of rows does nothing where one of the ranges is a whole column', async () => {
    const v = await serve()
    await v.clickCell('A5')
    await keys(v, 'Shift+Space', 'Control+-')
    await header(v, 'c', 'B').click()
    await add(v, 'D1')
    await keys(v, 'F4')
    await v.clickCell('A1')
    expect(await v.formula('A1')).toBe('1')
    expect(await v.formula('A4')).toBe('16')
    expect(v.errors).toEqual([])
  })

  test('Format cells of ranges of different shape and look opens on every tab', async () => {
    const box = '<mergeCells count="1"><mergeCell ref="C4:D5"/></mergeCells>'
    const v = await serve([sheet([[1, 2, 3, 4, 5], [6, 7, 8, 9, 10], [11, 12, 13, 14, 15], [16, 17, 18, 19, 20], [21, 22, 23, 24, 25]], box)])
    await v.clickCell('A1')
    await keys(v, 'ControlOrMeta+b', 'Control+1')
    const dialog = v.page.getByRole('dialog', { name: 'Format cells' })
    await dialog.getByRole('button', { name: 'Cancel' }).click()
    const shapes: [string, () => Promise<unknown>][] = [
      ['one row and two rows', async () => (await v.clickCell('A1'), await keys(v, 'Shift+ArrowRight'), await add(v, 'B2', 'C3'))],
      ['a cell and part of a column', async () => (await v.clickCell('A1'), await add(v, 'E1', 'E5'))],
      ['whole columns', async () => (await header(v, 'c', 'A').click(), await holding(v, 'ControlOrMeta', () => header(v, 'c', 'C').click()))],
      ['a whole column and a whole row', async () => (await header(v, 'c', 'A').click(), await holding(v, 'ControlOrMeta', () => header(v, 'r', '2').click()))],
      ['a merged cell and a cell', async () => (await v.clickCell('C4'), await add(v, 'A1'))],
    ]
    for (const [name, pick] of shapes) {
      await pick()
      await keys(v, 'Control+1')
      for (const tab of ['Number', 'Alignment', 'Font', 'Border', 'Fill', 'Protection']) {
        await dialog.getByRole('tab', { name: tab }).click()
        expect([name, tab, await dialog.getByRole('tabpanel').count(), v.errors]).toEqual([name, tab, 1, []])
      }
      await dialog.getByRole('tab', { name: 'Border' }).click()
      await dialog.getByRole('button', { name: 'Outline' }).click()
      await dialog.getByRole('button', { name: 'OK' }).click()
      await v.page.waitForTimeout(300)
      await keys(v, 'ControlOrMeta+z')
      await v.page.waitForTimeout(300)
    }
    expect(v.errors).toEqual([])
  })
})
