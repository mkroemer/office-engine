/** How a sheet is selected, and its tabs, shown and folded: headings (#201), the tab menu and keys (#364) */
import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { book, rows, type SheetSpec } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const serve = async (sheets: SheetSpec[], editable = true) => {
  const b64 = Buffer.from(await (await book({ sheets })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'view.xlsx', editable, onSave: true })
}
const sheet = (grid: Parameters<typeof rows>[0], head = '', tail = '', name = 'Sheet1'): SheetSpec => ({ name, rows: rows(grid), head, tail })
const ref = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
const head = async (v: Viewer, text: string) => {
  const b = (await v.page.locator(/\d/.test(text) ? '.de-head-r' : '.de-head-c').filter({ hasText: new RegExp(`^${text}$`) }).first().boundingBox())!
  return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
}
const drag = async (v: Viewer, a: { x: number; y: number }, b: { x: number; y: number }) => {
  await v.page.mouse.move(a.x, a.y)
  await v.page.mouse.down()
  await v.page.mouse.move(b.x, b.y, { steps: 6 })
  await v.page.mouse.up()
}
/** the headings marked as selected */
const on = (v: Viewer) => v.page.locator('.de-head-on').allInnerTexts()
const grid = (n = 8) => Array.from({ length: n }, (_, r) => [r + 1, `b${r}`, `c${r}`, `d${r}`])

describe('rows and columns picked by their headings (#201)', () => {
  test.each([true, false])('a drag over them, and Shift+click (editable: %p)', async (editable) => {
    const v = await serve([sheet(grid())], editable)
    await drag(v, await head(v, '1'), await head(v, '3'))
    expect((await on(v)).filter((t) => /\d/.test(t)).join('')).toBe('123')
    await drag(v, await head(v, 'C'), await head(v, 'B'))
    expect((await on(v)).filter((t) => /[A-Z]/.test(t)).join('')).toBe('BC')
    await v.page.mouse.click(...(Object.values(await head(v, '2')) as [number, number]))
    await v.page.keyboard.down('Shift')
    await v.page.mouse.click(...(Object.values(await head(v, '5')) as [number, number]))
    await v.page.keyboard.up('Shift')
    expect((await on(v)).filter((t) => /\d/.test(t)).join('')).toBe('2345')
    await v.page.mouse.click(...(Object.values(await head(v, 'D')) as [number, number]))
    await v.page.keyboard.down('Shift')
    await v.page.mouse.click(...(Object.values(await head(v, 'B')) as [number, number]))
    await v.page.keyboard.up('Shift')
    expect((await on(v)).filter((t) => /[A-Z]/.test(t)).join('')).toBe('BCD')
    expect(v.errors).toEqual([])
  })

  test('over frozen panes and hidden rows; the menu acts on all, and resizing one resizes all', async () => {
    const v = await serve([
      {
        name: 'Sheet1',
        head: '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>',
        rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="3" hidden="1"><c r="A3"><v>3</v></c></row><row r="6"><c r="C6"><v>6</v></c></row>',
      },
    ])
    await drag(v, await head(v, '1'), await head(v, '5'))
    expect((await on(v)).filter((t) => /\d/.test(t)).join('')).toBe('1245')
    await drag(v, await head(v, 'A'), await head(v, 'C'))
    expect((await on(v)).filter((t) => /[A-Z]/.test(t)).join('')).toBe('ABC')
    // right click inside: the menu is for all of them
    const b = await head(v, 'B')
    await v.page.mouse.click(b.x, b.y, { button: 'right' })
    expect((await on(v)).filter((t) => /[A-Z]/.test(t)).join('')).toBe('ABC')
    await v.page.keyboard.press('Escape')
    const box = (t: string) => v.page.locator('.de-head-c').filter({ hasText: new RegExp(`^${t}$`) }).first().boundingBox()
    const c = (await box('B'))!
    await drag(v, { x: c.x + c.width, y: c.y + 5 }, { x: c.x + c.width + 40, y: c.y + 5 })
    await v.page.waitForTimeout(300)
    const widths = await Promise.all(['A', 'B', 'C', 'D'].map(async (t) => Math.round((await box(t))!.width)))
    expect(widths[0]).toBe(widths[1])
    expect(widths[2]).toBe(widths[1])
    expect(widths[1]).toBeGreaterThan(widths[3])
    expect(v.errors).toEqual([])
  })
})

const tab = (v: Viewer, name: string) => v.page.locator('.de-tab[role=tab]').filter({ hasText: new RegExp(`^${name}$`) })
const tabs = (v: Viewer) => v.page.locator('.de-tab[role=tab]').allInnerTexts()
const menu = async (v: Viewer, name: string, ...path: string[]) => {
  await tab(v, name).click({ button: 'right' })
  for (const label of path) await v.page.getByRole('menuitem', { name: label, exact: true }).click()
}
const workbookXml = async (bytes: Uint8Array) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(new Blob([bytes as BlobPart])))).bytes('xl/workbook.xml'))

describe('sheets and keys as in Excel (#364)', () => {
  const three = (): SheetSpec[] => [sheet([[1]], '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>', '', 'One'), sheet([[2]], '', '', 'Two'), { ...sheet([[3]], '', '', 'Three'), state: 'hidden' }, { ...sheet([[4]], '', '', 'Deep'), state: 'veryHidden' }]

  test('a sheet is hidden and shown again from the tab menu; the last one shown stays', async () => {
    const v = await serve(three())
    await menu(v, 'One', 'Hide')
    await tab(v, 'One').waitFor({ state: 'detached' })
    expect(await tabs(v)).toEqual(['Two'])
    const saved = (await v.save()).bytes
    const xml = await workbookXml(saved)
    expect(xml).toMatch(/name="One"[^>]*state="hidden"/)
    expect(xml).toMatch(/activeTab="1"/)
    const first = new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(new Blob([saved as BlobPart])))).bytes('xl/worksheets/sheet1.xml'))
    expect(first).not.toContain('tabSelected')
    await tab(v, 'Two').click({ button: 'right' })
    expect(await v.page.getByRole('menuitem', { name: 'Hide', exact: true }).isDisabled()).toBe(true)
    await v.page.getByRole('menuitem', { name: 'Unhide', exact: true }).click()
    // a very hidden sheet is not offered
    expect(await v.page.locator('.de-ctx-sub [role=menuitem]').allInnerTexts()).toEqual(['One', 'Three'])
    await v.page.locator('.de-ctx-sub').getByRole('menuitem', { name: 'Three' }).click()
    await tab(v, 'Three').waitFor()
    expect(await tabs(v)).toEqual(['Two', 'Three'])
    expect(await tab(v, 'Three').getAttribute('aria-selected')).toBe('true')
    const back = await workbookXml((await v.save()).bytes)
    expect(back).not.toMatch(/name="Three"[^>]*state=/)
    expect(back).toMatch(/name="Deep"[^>]*state="veryHidden"/)
    expect(v.errors).toEqual([])
  })

  test('a name a sheet cannot have is refused with a message', async () => {
    const v = await serve([sheet([[1]], '', '', 'One'), sheet([[2]], '', '', 'Two')])
    const tries: [string, RegExp][] = [['a:b', /cannot contain/], ['n[1]', /cannot contain/], ['x'.repeat(40), /at most 31/], ['History', /reserved/], ["'q", /apostrophe/], ['TWO', /already exists/]]
    for (const [name, said] of tries) {
      await tab(v, 'One').dblclick()
      await v.page.locator('.de-tab-input').fill(name)
      await v.page.locator('.de-tab-input').press('Enter')
      await v.page.locator('.de-toast').filter({ hasText: said }).waitFor()
      expect(await tabs(v)).toEqual(['One', 'Two'])
    }
    await tab(v, 'One').dblclick()
    await v.page.locator('.de-tab-input').fill('one')
    await v.page.locator('.de-tab-input').press('Enter')
    await tab(v, 'one').waitFor()
    expect(v.errors).toEqual([])
  })

  test('Ctrl+Home goes to the first cell that scrolls; Ctrl+A takes the block first', async () => {
    const v = await serve([
      { name: 'Sheet1', head: '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>', rows: rows([['a', 'b'], ['c', 'd'], ['e', 'f'], [], [null, null, null, 9]]) },
    ], false)
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A1:B3')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => /^A1:[A-Z]+\d+$/.test(document.querySelector('.de-fx-ref')!.textContent!) && document.querySelector('.de-fx-ref')!.textContent !== 'A1:B3')
    expect(await ref(v)).toBe('A1:D5')
    // no block about an empty cell: the whole sheet at once
    await v.clickCell('F8')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent !== 'F8')
    expect(await ref(v)).toMatch(/^A1:/)
    await v.clickCell('D5')
    await v.page.keyboard.press('Control+Home')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'B3')
    expect(v.errors).toEqual([])
  })
})

describe('the view a sheet was saved with (#195)', () => {
  const saved = (view: string, extra = ''): SheetSpec[] => [
    { name: 'Sheet1', head: `<sheetViews><sheetView ${view} workbookViewId="0"/></sheetViews>`, rows: rows([[0, { f: '1-1', v: 0 }, 5, 'x']]) + extra },
    sheet([[0, 1]], '', '', 'Other'),
  ]
  const width = (v: Viewer, at = 'A') => v.page.locator('.de-head-c').filter({ hasText: new RegExp(`^${at}$`) }).first().boundingBox().then((b) => Math.round(b!.width))

  test('opens at its zoom; the pointer and a drag of an edge find their places; a zoom in the view is per sheet and changes no file', async () => {
    const v = await serve(saved('zoomScale="200"'))
    expect(await width(v)).toBe(128)
    await v.clickCell('C1')
    expect(await ref(v)).toBe('C1')
    await v.selectRange('B2', 'D6')
    const box = (await v.page.locator('.de-head-c').filter({ hasText: /^A$/ }).first().boundingBox())!
    await drag(v, { x: box.x + box.width, y: box.y + 10 }, { x: box.x + box.width + 40, y: box.y + 10 })
    await v.page.waitForFunction(() => Math.round(document.querySelector('.de-head-c')!.getBoundingClientRect().width) === 168)
    // the menu opens at the pointer
    const c = await v.cellPoint('B3')
    await v.page.mouse.click(c.x, c.y, { button: 'right' })
    const m = (await v.page.locator('.de-ctx').first().boundingBox())!
    expect(Math.abs(m.x - c.x)).toBeLessThan(2)
    await v.page.keyboard.press('Escape')
    await v.page.getByRole('button', { name: 'Zoom out' }).click()
    expect(await width(v)).toBe(147)
    await tab(v, 'Other').click()
    await v.page.waitForFunction(() => Math.round(document.querySelector('.de-head-c')!.getBoundingClientRect().width) === 64)
    await tab(v, 'Sheet1').click()
    await v.page.waitForFunction(() => Math.round(document.querySelector('.de-head-c')!.getBoundingClientRect().width) === 147)
    expect(v.errors).toEqual([])
  })

  test('a zoom alone leaves the workbook unchanged', async () => {
    const v = await serve(saved('zoomScale="50"'), false)
    expect(await width(v)).toBe(32)
    await v.page.getByRole('button', { name: 'Zoom in' }).click()
    expect(await width(v)).toBe(43)
    expect((await v.events('dirty')).filter((e) => e.dirty)).toEqual([])
    expect(v.errors).toEqual([])
  })

  test('hidden zeros are not drawn, yet are there for the formula bar and copies; hidden headings take no room', async () => {
    const v = await serve(saved('showZeros="0" showRowColHeaders="0"'))
    await v.page.locator('.de-cell').filter({ hasText: '5' }).waitFor()
    const corner = (await v.page.locator('.de-grid').boundingBox())!
    expect(await v.page.locator('.de-corner').count()).toBe(0)
    // (no heading is drawn: a cell is where they would be)
    expect(await v.page.evaluate(({ x, y }) => !!document.elementFromPoint(x, y)?.closest('.de-head-c, .de-head-r'), { x: corner.x + 8, y: corner.y + 8 })).toBe(false)
    const visible = await v.page.locator('.de-grid-view .de-cell > span:not(.de-cf-said)').allInnerTexts()
    expect(visible.filter((t) => t.trim())).toEqual(['5', 'x'])
    const g = (await v.page.locator('.de-grid').boundingBox())!
    // A1 is at the very corner of the grid
    await v.page.mouse.click(g.x + 10, g.y + 8)
    expect(await ref(v)).toBe('A1')
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value === '0')
    await v.page.mouse.click(g.x + 80, g.y + 8)
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value === '=1-1')
    expect(v.errors).toEqual([])
  })
})
