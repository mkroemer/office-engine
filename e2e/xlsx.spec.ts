import { describe, expect, test } from 'bun:test'
import { book, rows, unzip } from '../test/xlsx-builder'
import { fromB64, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const saved = async (v: Viewer, sheet = 0) => xlsxSheet((await v.save()).bytes, sheet)

/** the rendered cell element under a reference: box + inline style */
async function cellBox(v: Viewer, ref: string) {
  const p = await v.cellPoint(ref)
  return v.page.evaluate(({ x, y }) => {
    const cell = document.elementsFromPoint(x, y).map((e) => e.closest<HTMLElement>('.de-cell')).find(Boolean)
    if (!cell) return null
    const r = cell.getBoundingClientRect()
    return { x: r.x, y: r.y, w: r.width, h: r.height, text: cell.innerText, style: cell.getAttribute('style') ?? '', weight: getComputedStyle(cell).fontWeight }
  }, p)
}

/** topmost element at the boundary between two cells (a gridline unless something covers it) */
async function topAt(v: Viewer, a: string, b: string) {
  const p = await v.cellPoint(a)
  const q = await v.cellPoint(b)
  const x = p.x === q.x ? p.x : (p.x + q.x) / 2
  const y = p.y === q.y ? p.y : (p.y + q.y) / 2
  return v.page.evaluate(
    ({ x, y }) => {
      // the gridline sits 1px before the boundary: probe a 3px band
      const hits = [-1, 0, 1].flatMap((d) => document.elementsFromPoint(x + d * 0, y + d)[0]?.className ?? '')
      const hitsX = [-1, 0, 1].flatMap((d) => document.elementsFromPoint(x + d, y)[0]?.className ?? '')
      return [...hits, ...hitsX].join(' ')
    },
    { x, y },
  )
}

describe('xlsx editing', () => {
  test('the focused field describes the selection as the arrow keys move it', async () => {
    const blob = await book({ sheets: [{ name: 'Totals', rows: rows([['Item', 'Total'], ['Alpha', { f: '40+2', v: 42 }]]) }] })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'totals.xlsx', editable: true })
    const field = v.page.locator('.de-cell-sink:focus')
    await v.formula('A2')
    expect(await field.getAttribute('aria-label')).toBe('A2, Alpha')
    await v.page.keyboard.press('ArrowRight')
    await v.page.locator('.de-fx[data-shown="B2"]').waitFor()
    expect(await field.getAttribute('aria-label')).toBe('B2, 42, has formula')
    const grid = v.page.getByRole('grid', { name: 'Totals' })
    expect(await field.getAttribute('aria-controls')).toBe(await grid.getAttribute('id'))
    const cell = v.page.getByRole('gridcell', { name: '42' })
    // The first row and column hold the headers.
    expect(await cell.getAttribute('aria-rowindex')).toBe('3')
    expect(await cell.getAttribute('aria-colindex')).toBe('3')
    expect(await cell.getAttribute('aria-selected')).toBe('true')
    await v.page.keyboard.press('Shift+ArrowUp')
    expect(await field.getAttribute('aria-label')).toBe('B1 to B2')
    await v.page.keyboard.press('ArrowRight')
    await v.page.locator('.de-fx[data-shown="C2"]').waitFor()
    expect(await field.getAttribute('aria-label')).toBe('C2, blank')
    expect(v.errors).toEqual([])
  })

  test('a read-only sheet keeps frozen and scrolling cells in one accessible row', async () => {
    const head = '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" topLeftCell="B1" state="frozen"/></sheetView></sheetViews>'
    const blob = await book({ sheets: [{ name: 'Plan', head, rows: rows([['Alpha', 0]]) }] })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'plan.xlsx', texts: 'de' })
    await v.clickCell('A1')
    await v.page.keyboard.press('ArrowRight')
    await v.page.locator('.de-fx[data-shown="B1"]').waitFor()
    expect(await v.page.locator('.de-grid:focus').getAttribute('aria-label')).toBe('Plan, B1, 0')
    const grid = v.page.getByRole('grid', { name: 'Plan' })
    expect(await grid.getAttribute('aria-readonly')).toBe('true')
    expect(await grid.getByRole('columnheader', { name: 'A', exact: true }).count()).toBe(1)
    const row = grid.getByRole('rowheader', { name: '1', exact: true }).locator('..')
    const ids = await row.getAttribute('aria-owns')
    expect(await v.page.evaluate((s) => s?.split(' ').map((id) => document.getElementById(id)?.textContent), ids)).toEqual(['Alpha', '0'])
    await v.page.keyboard.press('ArrowRight')
    await v.page.locator('.de-fx[data-shown="C1"]').waitFor()
    expect(await v.page.locator('.de-grid:focus').getAttribute('aria-label')).toBe('Plan, C1, leer')
    expect(v.errors).toEqual([])
  })

  test('values, formulas and recalculation', async () => {
    const v = await open()
    await v.typeCell('J10', '5')
    await v.typeCell('J11', '7')
    await v.typeCell('J12', '=SUM(J10:J11)')
    expect(await v.shown('J12')).toBe('12')
    expect(await v.formula('J12')).toBe('=SUM(J10:J11)')
    await v.typeCell('J10', '10')
    expect(await v.shown('J12')).toBe('17')
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
    const s = await saved(v)
    expect(s.cell('J12')).toBe('17')
    expect(v.errors).toEqual([])
  })

  type Held = { hold: boolean; held: (() => void)[] }
  /** the sample, with the worker's answers about a cell held back on demand (`hold`, until `release`) */
  async function openHeld() {
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    await v.page.waitForFunction(() => !!window.__setProps)
    await v.page.evaluate(() =>
      window.__setProps({
        src: 'samples/sample.xlsx',
        onLoad: (client) => {
          const w = window as unknown as { __cell: Held }
          w.__cell = { hold: false, held: [] }
          const call = client.call.bind(client)
          client.call = async (method, ...args) => {
            const result = await call(method, ...args)
            if (method === 'xlsx.cell' && w.__cell.hold) await new Promise<void>((ok) => w.__cell.held.push(ok))
            return result
          }
        },
      }),
    )
    await v.page.locator('.de-ebar').waitFor()
    const hold = () => v.page.evaluate(() => { (window as unknown as { __cell: Held }).__cell.hold = true })
    const release = () =>
      v.page.evaluate(() => {
        const c = (window as unknown as { __cell: Held }).__cell
        c.hold = false
        for (const ok of c.held.splice(0)) ok()
      })
    return { v, hold, release }
  }

  test('F2, then keys typed before the worker has said what the cell holds: they go after its value, not in its place', async () => {
    const { v, hold, release } = await openHeld()
    await v.typeCell('J10', 'keep')
    // what the cell holds is asked of the worker as it is selected, and again by F2: both answers are held
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type('abc')
    const editor = v.page.locator('textarea.de-cell-edit')
    expect(await editor.count()).toBe(0)
    expect(await v.shown('J10')).toBe('keep')
    await release()
    await v.page.waitForFunction(() => (document.querySelector('textarea.de-cell-edit') as HTMLTextAreaElement | null)?.value === 'keepabc', null, { timeout: 10_000 })
    await v.page.keyboard.type('d')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J10', 'keepabcd')
    expect(v.errors).toEqual([])
  })

  test('F2, then another cell, Escape or F2 again before the worker has answered: the keys go where the reader is, the edit asked for is let go', async () => {
    const { v, hold, release } = await openHeld()
    const editorIs = (text: string) =>
      v.page.waitForFunction((t) => (document.querySelector('textarea.de-cell-edit') as HTMLTextAreaElement | null)?.value === t, text, { timeout: 10_000 })
    await v.typeCell('J10', 'keep')
    // F2, then down a cell and a key: the key starts an edit there, at once
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.type('x')
    await editorIs('x')
    // the answer about the cell left behind opens nothing there and leaves this edit alone
    await release()
    await v.page.waitForTimeout(300)
    await editorIs('x')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J11', 'x')
    expect(await v.shown('J10')).toBe('keep')
    // F2, then Escape: no editor once the answer is there (the formula bar on another cell first: F2 has to ask)
    await v.formula('J11')
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.press('Escape')
    await release()
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
    // F2 twice with a key between: the key is kept for the edit the second one opens
    await v.formula('J11')
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type('b')
    await release()
    await editorIs('keepab')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J10', 'keepab')
    // F2, then another sheet: the answer opens no edit for the sheet left behind, and a key there starts one of its own
    await v.formula('J11')
    await hold()
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.locator('.de-tab[role=tab]', { hasText: 'Data' }).click()
    await v.page.locator('.de-tab[role=tab][aria-selected=true]', { hasText: 'Data' }).waitFor()
    await release()
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
    await v.page.keyboard.type('q')
    await editorIs('q')
    await v.page.keyboard.press('Escape')
    expect(v.errors).toEqual([])
  })

  test('Escape discards the edit: a new value, a changed value, and a formula', async () => {
    const v = await open()
    await v.typeCell('J10', 'keep')
    // typing into an empty cell, then Escape: stays empty
    await v.clickCell('J11')
    await v.page.keyboard.type('dropped')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(150)
    expect(await v.shown('J11')).toBe('')
    // editing an existing value (F2), then Escape: the old value stays
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type(' changed')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(150)
    expect(await v.shown('J10')).toBe('keep')
    // a formula with autocomplete open: the first Escape closes the list, the second discards
    await v.clickCell('J12')
    await v.page.keyboard.type('=SU')
    await v.page.locator('.de-fassist-at').waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(150)
    expect(await v.shown('J12')).toBe('')
    // the keyboard is in the grid: in its hidden input field
    expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-grid'))).toBe(true)
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
    const s = await saved(v)
    expect(s.cell('J10')).toBe('keep')
    expect(s.cell('J11')).toBe('')
    expect(s.cell('J12')).toBe('')
    expect(v.errors).toEqual([])
  })

  test('"=" offers the functions used most: the keys stay the cell\'s until Alt+Down, Escape closes the list, a click enters a function, the ones entered last come first', async () => {
    const v = await open()
    const editor = v.page.locator('textarea.de-cell-edit')
    // (in the formula bar; the list under the cell once Alt+Down opened it, or for a name typed)
    const list = v.page.locator('.de-foffer, .de-fassist')
    const names = () => list.locator('.de-fsug-name').allInnerTexts()
    const on = () => v.page.locator('.de-fsug[aria-selected=true] .de-fsug-name').allInnerTexts()
    const fxRef = () => v.page.locator('.de-fx-ref').innerText()
    await v.typeCell('J10', '5')
    await v.typeCell('J11', '7')
    // "=": the common functions, none of them under the keys
    await v.clickCell('J12')
    await v.page.keyboard.type('=')
    await list.waitFor()
    expect(await names()).toEqual(['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'SUMIF'])
    expect(await on()).toEqual([])
    // the arrows point at cells as they do without the list, which goes once something is there
    await v.page.keyboard.press('ArrowUp')
    expect(await editor.inputValue()).toBe('=J11')
    expect(await list.count()).toBe(0)
    // back to "=": the list again. Escape closes it, for the rest of the edit (a name typed is completed as ever); the next one discards
    for (let i = 0; i < 3; i++) await v.page.keyboard.press('Backspace')
    expect(await editor.inputValue()).toBe('=')
    expect(await names()).toHaveLength(8)
    await v.page.keyboard.press('Escape')
    expect(await editor.inputValue()).toBe('=')
    expect(await list.count()).toBe(0)
    await v.page.keyboard.type('mi')
    expect((await names())[0]).toBe('MID')
    for (let i = 0; i < 2; i++) await v.page.keyboard.press('Backspace')
    expect(await list.count()).toBe(0)
    await v.page.keyboard.press('Escape')
    expect(await editor.count()).toBe(0)
    expect(await v.shown('J12')).toBe('')
    // Enter enters what is typed, not a function, and goes down
    await v.page.keyboard.type('=')
    await list.waitFor()
    await v.page.keyboard.press('Enter')
    await v.waitShown('J12', '=')
    expect(await fxRef()).toBe('J13')
    // Alt+Down goes into the list: the arrows move in it, Enter enters the function
    await v.clickCell('J12')
    await v.page.keyboard.type('=')
    await v.page.keyboard.press('Alt+ArrowDown')
    expect(await on()).toEqual(['SUM'])
    await v.page.keyboard.press('ArrowUp')
    expect(await on()).toEqual(['SUMIF'])
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.press('ArrowDown')
    expect(await on()).toEqual(['AVERAGE'])
    await v.page.keyboard.press('Enter')
    expect(await editor.inputValue()).toBe('=AVERAGE(')
    await v.page.keyboard.type('J10:J11')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J12', '6')
    // the function entered last is offered first; a click on one enters it
    await v.page.keyboard.type('=')
    await list.waitFor()
    expect(await names()).toEqual(['AVERAGE', 'SUM', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'SUMIF'])
    await v.page.locator('.de-fsug', { has: v.page.locator('.de-fsug-name', { hasText: /^MAX$/ }) }).click()
    expect(await editor.inputValue()).toBe('=MAX(')
    await v.page.keyboard.type('J10:J11')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J13', '7')
    // a click on a function of a name being typed, too
    await v.page.keyboard.type('=cou')
    await v.page.locator('.de-fsug', { has: v.page.locator('.de-fsug-name', { hasText: /^COUNTA$/ }) }).click()
    expect(await editor.inputValue()).toBe('=COUNTA(')
    await v.page.keyboard.type('J10:J13')
    await v.page.keyboard.press('Enter')
    await v.waitShown('J14', '4')
    // in the formula bar as in the cell; the list is kept for the next session
    await v.clickCell('J15')
    const bar = v.page.locator('.de-fx-input')
    await bar.click()
    await v.page.keyboard.type('=')
    await list.waitFor()
    expect(await names()).toEqual(['COUNTA', 'MAX', 'AVERAGE', 'SUM', 'COUNT', 'MIN', 'IF', 'VLOOKUP'])
    await v.page.locator('.de-fsug', { has: v.page.locator('.de-fsug-name', { hasText: /^MIN$/ }) }).click()
    expect(await bar.inputValue()).toBe('=MIN(')
    await v.page.keyboard.press('Escape')
    expect(await v.page.evaluate(() => localStorage.getItem('office-engine:recent-functions'))).toBe('["COUNTA","MAX","AVERAGE"]')
    const s = await saved(v)
    expect(s.cell('J12')).toBe('6')
    expect(s.cell('J13')).toBe('7')
    expect(s.cell('J14')).toBe('4')
    expect(v.errors).toEqual([])
  })

  test('Shift+Enter and Alt+Enter break the line, in the cell and in the formula bar: the cell wraps and its row grows', async () => {
    const v = await open()
    const rowH = async (n: number) => (await v.page.locator('.de-head-r').filter({ hasText: new RegExp(`^${n}$`) }).first().boundingBox())!.height
    const h0 = await rowH(10)
    const fxRef = () => v.page.locator('.de-fx-ref').innerText()
    // in the cell
    await v.clickCell('J10')
    await v.page.keyboard.type('one')
    await v.page.keyboard.press('Shift+Enter')
    await v.page.keyboard.type('two')
    await v.page.keyboard.press('Alt+Enter')
    await v.page.keyboard.type('three')
    expect(await v.page.locator('textarea.de-cell-edit').inputValue()).toBe('one\ntwo\nthree')
    // Enter alone still commits and moves down
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
    expect(await fxRef()).toBe('J11')
    expect(await v.shown('J10')).toBe('one\ntwo\nthree')
    expect((await cellBox(v, 'J10'))!.style).toContain('pre-wrap')
    // no height is written: the row follows the three lines as they are measured (#726)
    expect(await rowH(10)).toBeGreaterThan(h0 * 2.5)
    // in the formula bar: one line shows at a time, the caret's
    await v.clickCell('J12')
    const bar = v.page.locator('.de-fx-input')
    await bar.click()
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('Shift+Enter')
    await v.page.keyboard.type('b')
    await v.page.keyboard.press('Alt+Enter')
    await v.page.keyboard.type('c')
    expect(await bar.inputValue()).toBe('a\nb\nc')
    // the bar snaps to a whole line in its scroll handler, a frame after the browser scrolled the caret into view
    const lines = (el: HTMLElement) => el.scrollTop / parseFloat(getComputedStyle(el).lineHeight)
    await v.page.waitForFunction((el) => el.scrollTop / parseFloat(getComputedStyle(el).lineHeight) === 2, await bar.elementHandle(), { timeout: 2000 }).catch(() => {})
    expect(await bar.evaluate(lines)).toBe(2)
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
    expect(await v.shown('J12')).toBe('a\nb\nc')
    expect(await rowH(12)).toBeGreaterThan(h0 * 2.5)
    // the bar of a cell with several lines keeps them, from the first
    expect(await v.formula('J10')).toBe('one\ntwo\nthree')
    expect(await bar.evaluate((el) => el.scrollTop)).toBe(0)
    // on the grid Shift+Enter still moves up
    await v.clickCell('L5')
    await v.page.keyboard.press('Shift+Enter')
    expect(await fxRef()).toBe('L4')
    const s = await saved(v)
    expect(s.cell('J10')).toBe('one\ntwo\nthree')
    expect(s.cell('J12')).toBe('a\nb\nc')
    // one undo per cell: the text and the wrap
    await v.clickCell('N20')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('')
    expect(await rowH(10)).toBe(h0)
    expect(await rowH(12)).toBe(h0)
    expect(v.errors).toEqual([])
  })

  test('merge all: one cell, no inner gridlines, other values cleared', async () => {
    const v = await open()
    await v.typeCell('J10', 'merged')
    await v.typeCell('K11', 'lost')
    const a = (await cellBox(v, 'J10'))!
    await v.selectRange('J10', 'K12')
    await v.pick('Merge cells', 'Merge all')
    await v.page.waitForTimeout(300)
    await v.clickCell('N20')

    // the merged cell spans 2 columns × 3 rows and covers the gridlines inside
    const m = (await cellBox(v, 'K11'))!
    expect(m.text).toBe('merged')
    expect(Math.round(m.x)).toBe(Math.round(a.x))
    expect(m.w).toBeGreaterThan(a.w * 1.8)
    expect(m.h).toBeGreaterThan(a.h * 2.5)
    expect(m.style).toContain('linear-gradient')
    expect(await topAt(v, 'J11', 'K11')).not.toContain('de-gl-v')
    expect(await topAt(v, 'K10', 'K11')).not.toContain('de-gl-h')
    // outside the merge gridlines stay
    expect(await topAt(v, 'L11', 'M11')).toContain('de-gl-v')

    const s = await saved(v)
    expect(s.merges).toContainEqual({ r0: 9, c0: 9, r1: 11, c1: 10 })
    expect(s.cell('J10')).toBe('merged')
    expect(s.cell('K11')).toBe('')

    // clicking the merged cell selects it whole: Unmerge is offered
    await v.clickCell('J10')
    await v.pick('Merge cells', 'Unmerge')
    await v.page.waitForTimeout(300)
    expect((await cellBox(v, 'J10'))!.w).toBeLessThan(a.w * 1.2)
    expect((await saved(v)).merges).not.toContainEqual({ r0: 9, c0: 9, r1: 11, c1: 10 })
  })

  test('merge horizontally and vertically', async () => {
    const v = await open()
    await v.selectRange('J10', 'K11')
    await v.pick('Merge cells', 'Merge horizontally')
    await v.selectRange('M10', 'N11')
    await v.pick('Merge cells', 'Merge vertically')
    await v.page.waitForTimeout(300)
    const s = await saved(v)
    expect(s.merges).toEqual(
      expect.arrayContaining([
        { r0: 9, c0: 9, r1: 9, c1: 10 },
        { r0: 10, c0: 9, r1: 10, c1: 10 },
        { r0: 9, c0: 12, r1: 10, c1: 12 },
        { r0: 9, c0: 13, r1: 10, c1: 13 },
      ]),
    )
  })

  test('bold, fill, currency format, borders', async () => {
    const v = await open()
    await v.typeCell('J10', '12.5')
    await v.clickCell('J10')
    await v.page.keyboard.press('ControlOrMeta+b')
    await v.btn('Format as currency').click()
    await v.btn('Fill color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[data-color="#ffff00"]').click()
    await v.page.waitForTimeout(300)
    await v.clickCell('N20')
    const c = (await cellBox(v, 'J10'))!
    expect(c.text).toBe('$12.50')
    expect(Number(c.weight)).toBeGreaterThanOrEqual(700)
    expect(c.style).toMatch(/background: (rgb\(255, 255, 0\)|#ffff00)/)

    await v.selectRange('J12', 'K13')
    await v.btn('Borders').click()
    const lines = await v.page.locator('.de-bd').count()
    await v.page.locator('button[aria-label="All borders"]').click()
    // (the lines are drawn over the cells, one an edge: not by the cells' boxes)
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-bd').length > n, lines)
    expect((await saved(v)).cell('J10')).toBe('$12.50')
  })

  test('insert / delete rows and columns, hide / unhide', async () => {
    const v = await open()
    await v.typeCell('J10', 'here')
    await v.clickCell('J10')
    await v.pick('Insert, delete or hide rows & columns', 'Insert row above')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J11')).toBe('here')
    await v.clickCell('J11')
    await v.pick('Insert, delete or hide rows & columns', 'Insert column left')
    await v.page.waitForTimeout(300)
    expect(await v.shown('K11')).toBe('here')
    await v.clickCell('K11')
    await v.pick('Insert, delete or hide rows & columns', 'Delete column(s)')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J11')).toBe('')

    await v.clickCell('C5')
    await v.pick('Insert, delete or hide rows & columns', 'Hide column(s)')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-head-c').filter({ hasText: /^C$/ }).count()).toBe(0)
    await v.selectRange('B5', 'D5')
    await v.pick('Insert, delete or hide rows & columns', 'Unhide columns')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-head-c').filter({ hasText: /^C$/ }).count()).toBe(1)
  })

  test('sheets: add, rename, switch', async () => {
    const v = await open()
    await v.page.locator('.de-tab-add').click()
    await v.page.waitForTimeout(400)
    const tab = v.page.locator('.de-tab[role=tab][aria-selected=true]')
    expect(await tab.innerText()).toMatch(/^Sheet\d+$/)
    await tab.dblclick()
    await v.page.locator('.de-tab-input').fill('Budget')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-tab[role=tab]').allInnerTexts()).toEqual(['Sales', 'Budget', 'Notes', 'Data'])
    await v.typeCell('A1', 'new sheet')
    const s = await saved(v, 1)
    expect(s.names).toEqual(['Sales', 'Budget', 'Notes', 'Data'])
    expect(s.cell('A1')).toBe('new sheet')
  })

  test('freeze panes and gridlines', async () => {
    const v = await open()
    await v.pick('View: freeze, gridlines', 'Unfreeze')
    await v.pick('View: freeze, gridlines', 'Hide gridlines')
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-gl-h').count()).toBe(0)
    let s = await saved(v)
    expect(s.frozen ?? { rows: 0, cols: 0 }).toEqual({ rows: 0, cols: 0 })
    expect(s.gridLines).toBe(false)
    await v.clickCell('C4')
    await v.pick('View: freeze, gridlines', 'Freeze up to current cell')
    await v.page.waitForTimeout(300)
    s = await saved(v)
    expect(s.frozen).toEqual({ rows: 3, cols: 2 })
  })

  test('sort a range', async () => {
    const v = await open()
    await v.typeCell('J10', '3')
    await v.typeCell('J11', '1')
    await v.typeCell('J12', '2')
    await v.selectRange('J10', 'J12')
    await v.pick('Sort range', 'Sort range A → Z')
    await v.page.waitForTimeout(300)
    expect([await v.shown('J10'), await v.shown('J11'), await v.shown('J12')]).toEqual(['1', '2', '3'])
  })

  test('functions menu (AutoSum)', async () => {
    const v = await open()
    await v.typeCell('J10', '4')
    await v.typeCell('J11', '6')
    await v.clickCell('J12')
    await v.pick('Functions', 'SUM')
    await v.page.waitForTimeout(300)
    expect(await v.formula('J12')).toBe('=SUM(J10:J11)')
    expect(await v.shown('J12')).toBe('10')
  })

  test('find & replace', async () => {
    const v = await open()
    await v.clickCell('A3')
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.locator('.de-find input[aria-label="Find"]').fill('North')
    await v.page.waitForTimeout(400)
    expect(await v.page.locator('.de-find-count').innerText()).toMatch(/^1 \/ \d+$/)
    await v.btn('Replace').click()
    await v.page.locator('.de-find input[aria-label="Replace with"]').fill('Nord')
    await v.page.locator('.de-find button', { hasText: 'All' }).click()
    await v.page.waitForTimeout(400)
    expect(await v.shown('A3')).toBe('Nord')
  })

  test('undo / redo', async () => {
    const v = await open()
    await v.typeCell('J10', 'first')
    await v.typeCell('J10', 'second')
    await v.btn('Undo').click()
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('first')
    await v.btn('Redo').click()
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('second')
    // keyboard
    await v.typeCell('J10', 'third')
    await v.clickCell('N20')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('second')
    await v.page.keyboard.press('ControlOrMeta+y')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('third')
  })
})

describe('xlsx arrays over several cells', () => {
  const opened = async (sheet: { rows: string; tail?: string }, params: Record<string, string> = {}, parts?: Record<string, string>) => {
    const blob = await book({ sheets: [{ name: 'S', ...sheet }], parts })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'array.xlsx', editable: true, ...params })
    await v.page.locator('.de-ebar').waitFor()
    return v
  }

  test('rows deleted under a filter: where one run of them cuts an array, none goes', async () => {
    // (row 5 is filtered out; the array of C4:C5 reaches into it, so the run of rows 2 to 4 cuts it, and row 6 alone would not)
    const rows = [1, 2, 3, 4, 5, 6].map((r) => `<row r="${r}"${r === 5 ? ' hidden="1"' : ''}><c r="A${r}" t="inlineStr"><is><t>row${r}</t></is></c>${r === 4 ? '<c r="C4"><f t="array" ref="C4:C5">1</f><v>1</v></c>' : r === 5 ? '<c r="C5"><v>1</v></c>' : ''}<c r="E${r}" t="inlineStr"><is><t>${r === 1 ? 'h' : r === 5 ? 'y' : 'x'}</t></is></c></row>`).join('')
    const v = await opened({ rows, tail: '<autoFilter ref="E1:E6"><filterColumn colId="0"><filters><filter val="x"/></filters></filterColumn></autoFilter>' })
    await v.waitShown('A6', 'row6')
    await v.selectRange('A2', 'A6')
    await v.pick('Insert, delete or hide rows & columns', /Delete row/)
    await v.page.locator('.de-toast').filter({ hasText: 'part of an array formula' }).waitFor()
    for (const r of [2, 3, 4, 6]) await v.waitShown(`A${r}`, `row${r}`)
  })

  test('a date stamped on a cell of a pivot table is refused, and gives the cell no date format', async () => {
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const rel = (type: string, target: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/></Relationships>`
    const v = await opened(
      { rows: rows([['Row', 'Sum'], ['x', 10]]) },
      {},
      {
        'xl/worksheets/_rels/sheet1.xml.rels': rel('pivotTable', '../pivotTables/pivotTable1.xml'),
        'xl/pivotTables/pivotTable1.xml': `<pivotTableDefinition xmlns="${NS}" name="P" cacheId="1"><location ref="A1:B2" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`,
        'xl/pivotTables/_rels/pivotTable1.xml.rels': rel('pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml'),
        'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition xmlns="${NS}"><cacheSource type="worksheet"><worksheetSource ref="D1:E2" sheet="S"/></cacheSource><cacheFields count="0"/></pivotCacheDefinition>`,
      },
    )
    await v.waitShown('B2', '10')
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+;')
    await v.page.locator('.de-toast').filter({ hasText: 'PivotTable' }).waitFor()
    // (what is typed after it is applied after whatever the stamp sent)
    await v.typeCell('D4', 'after')
    await v.waitShown('D4', 'after')
    await v.waitShown('B2', '10')
  })

  test('cells that cannot be cut are copied: pasted right away, and the next copy pastes as ever', async () => {
    const rows = '<row r="1"><c r="A1"><v>5</v></c></row><row r="3"><c r="C3"><f t="array" ref="C3:C4">3+4</f><v>7</v></c></row><row r="4"><c r="C4"><v>7</v></c></row>'
    const v = await opened({ rows })
    await v.clickCell('C4')
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.locator('.de-toast').filter({ hasText: 'part of an array formula' }).waitFor()
    await v.clickCell('A6')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('A6', '7')
    await v.waitShown('C4', '7')
    await v.clickCell('A1')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.clickCell('A8')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('A8', '5')
  })

  test('a single Replace goes on past a result of an array formula', async () => {
    const rows = '<row r="1"><c r="A1"><v>7</v></c></row><row r="3"><c r="C3"><f t="array" ref="C3:C4">3+4</f><v>7</v></c></row><row r="4"><c r="C4"><v>7</v></c></row><row r="5"><c r="E5"><v>7</v></c></row>'
    const v = await opened({ rows })
    await v.clickCell('A2')
    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.locator('.de-find input[aria-label="Find"]').fill('7')
    const says = (text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text)
    await says('1 / 4')
    await v.btn('Replace').click()
    await v.page.locator('.de-find input[aria-label="Replace with"]').fill('8')
    const replace = v.page.locator('.de-find button.de-btn', { hasText: /^Replace$/ })
    await replace.click() // A1 is written: three are left, the first of them the array's formula
    await says('1 / 3')
    await replace.click()
    await says('2 / 3')
    await replace.click()
    await says('3 / 3')
    await replace.click()
    await v.waitShown('E5', '8')
    await v.waitShown('C4', '7')
    await says('1 / 2') // (behind the last one the search begins again)
  })

  test('a cut that is pasted where it cannot go is still a cut: pasted elsewhere, the references follow', async () => {
    const rows = '<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>A1*2</f><v>10</v></c></row><row r="3"><c r="C3"><f t="array" ref="C3:C4">1</f><v>1</v></c></row><row r="4"><c r="C4"><v>1</v></c></row>'
    const v = await opened({ rows })
    await v.clickCell('A1')
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.locator('.de-taken').waitFor()
    await v.clickCell('C4')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.locator('.de-toast').filter({ hasText: 'part of an array formula' }).waitFor()
    await v.clickCell('A6')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('A6', '5')
    expect(await v.formula('B1')).toBe('=A6*2')
  })

  test('an edit of a part is refused with the reason, in the reader\'s language; a refused merge says nothing was dropped', async () => {
    const array = '<row r="1"><c r="C1"><f t="array" ref="C1:C3">A1:A3*2</f><v>2</v></c></row><row r="2"><c r="C2"><v>4</v></c></row><row r="3"><c r="C3"><v>6</v></c></row>'
    const blob = await book({ sheets: [{ name: 'S', rows: array }] })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'array.xlsx', editable: true, texts: 'de' })
    await v.page.locator('.de-ebar').waitFor()
    const toast = v.page.locator('.de-toast')
    await v.typeCell('C2', '99')
    await toast.filter({ hasText: 'Teil einer Matrixformel' }).waitFor()
    await v.waitShown('C2', '4')
    await v.selectRange('C2', 'D2')
    await v.pick('Zellen verbinden', 'Alle verbinden')
    await toast.filter({ hasText: 'können nicht verbunden werden' }).waitFor()
  })

  test('#244: cells a defined name holds, cut and pasted: a total over the name still adds them up', async () => {
    const blob = await book({ sheets: [{ name: 'S', rows: rows([[1, null, { f: 'SUM(Vals)', v: 3 }], [2]]) }], names: '<definedName name="Vals">S!$A$1:$A$2</definedName>' })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'cut.xlsx', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.clickCell('A1')
    await v.page.keyboard.press('Shift+ArrowDown')
    // (the Name box says which name they have, #420)
    await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-fx-ref')?.innerText === 'Vals')
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.locator('.de-taken').waitFor()
    await v.clickCell('E1')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('E2', '2')
    await v.waitShown('C1', '3')
    // the name is over the cells where they are now: what is typed into one of them is added up
    await v.typeCell('E1', '10')
    await v.waitShown('C1', '12')
    expect(v.errors).toEqual([])
  })

  test('#244: a row inserted above cells cut and not yet pasted: the paste takes their link, not that of the cell above', async () => {
    const tail = '<hyperlinks><hyperlink ref="A2" location="S!B1"/><hyperlink ref="A3" location="S!B2"/></hyperlinks>'
    const blob = await book({ sheets: [{ name: 'S', rows: rows([['top'], ['keep'], ['cut me']]), tail }] })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'cut.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.clickCell('A3')
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.locator('.de-taken').waitFor()
    await v.clickCell('A1')
    await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
    await v.waitShown('A2', 'top')
    await v.clickCell('E1')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('E1', 'cut me')
    const bytes = (await v.save()).bytes
    expect(await (await unzip(new Blob([bytes]))).text('xl/worksheets/sheet1.xml')).toContain('<hyperlink ref="A3" location="S!B2"/><hyperlink ref="E1" location="S!B3"/>')
    expect(v.errors).toEqual([])
  })

  // B1:B2 cut (B2 reads B1, among the cells cut, and A1 and C3:C4, outside; A3 reads B2), something done, then pasted on F1
  const copied = { F2: '$B$1+E1+SUM(G3:G4)', A3: 'B2*2', link: 'B1' }
  for (const [what, meanwhile, expected] of [
    ['nothing: a move', async () => {}, { F2: '$F$1+A1+SUM(C3:C4)', A3: 'F2*2', link: 'F1' }],
    ['a row inserted above: the move goes on, the formulas moved with the row', async (v: Viewer) => {
      await v.clickCell('A1')
      await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
      await v.waitShown('A2', '1')
    }, { F2: '$F$1+A2+SUM(C4:C5)', A4: 'F2*2', link: 'F1' }],
    ['a row deleted and the delete undone: still a move, with the formulas as they were', async (v: Viewer) => {
      await v.clickCell('A4')
      await v.pick('Insert, delete or hide rows & columns', /Delete row/)
      await v.waitShown('A4', '')
      await v.page.keyboard.press('ControlOrMeta+z')
      await v.waitShown('A4', '4')
    }, { F2: '$F$1+A1+SUM(C3:C4)', A3: 'F2*2', link: 'F1' }],
    ['Escape: a copy, and the link stays', async (v: Viewer) => {
      await v.page.keyboard.press('Escape')
      await v.page.locator('.de-taken').waitFor({ state: 'detached' })
    }, copied],
    ['a value typed into them: a copy of what they were, and it stays there', async (v: Viewer) => {
      await v.typeCell('B1', '7')
      await v.waitShown('B1', '7')
    }, copied],
    ['a value typed elsewhere: a copy', async (v: Viewer) => {
      await v.typeCell('D9', '7')
      await v.waitShown('D9', '7')
    }, copied],
  ] as const)
    test(`#244: cells cut and not yet pasted, ${what}`, async () => {
      const blob = await book({ sheets: [{ name: 'S', rows: rows([[1, 10], [2, { f: '$B$1+A1+SUM(C3:C4)', v: 11 }], [{ f: 'B2*2', v: 22 }], [4]]), tail: '<hyperlinks><hyperlink ref="B1" location="S!A1"/></hyperlinks>' }] })
      const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
      const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'cut.xlsx', editable: true, onSave: true })
      await v.page.locator('.de-ebar').waitFor()
      await v.selectRange('B1', 'B2')
      await v.page.keyboard.press('ControlOrMeta+x')
      await v.page.locator('.de-taken').waitFor()
      await meanwhile(v)
      await v.clickCell('F1')
      await v.page.keyboard.press('ControlOrMeta+v')
      await v.waitShown('F1', '10')
      await v.waitShown('F3', '')
      const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
      const { link, ...formulas } = expected
      for (const [ref, f] of Object.entries(formulas)) expect(new RegExp(`<c r="${ref}"[^>]*><f>([^<]*)</f>`).exec(xml)?.[1]).toBe(f)
      expect(xml).toContain(`<hyperlink ref="${link}"`)
      expect(v.errors).toEqual([])
    })
})

describe('xlsx select all', () => {
  test('selects the whole sheet', async () => {
    const v = await open()
    await v.clickCell('B2')
    // the block of filled cells first, then the sheet
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A1:H62')
    expect(await v.page.locator('.de-head-on').count()).toBeGreaterThan(8)
    expect(await v.page.evaluate(() => getSelection()!.toString())).not.toContain('sample.xlsx')
    expect(v.errors).toEqual([])
  })
})

describe('xlsx keyboard focus', () => {
  test('the grid has the focus on load; Ctrl/⌘+A from the toolbar selects the sheet, in a cell being edited its text', async () => {
    const v = await open()
    // the keyboard is in the grid: in its hidden input field
    expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-grid'))).toBe(true)
    await v.barButton('View').focus()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A1:H62')
    await v.clickCell('B2')
    await v.page.keyboard.type('abc')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('x')
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(150)
    expect(await v.shown('B2')).toBe('x')
    expect(v.errors).toEqual([])
  })

  test('Ctrl/⌘+A from outside the viewer selects the sheet without taking the focus', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true, hostControls: true })
    await v.page.locator('.de-ebar').waitFor()
    // a host button has the focus: Ctrl/⌘+A selects the sheet (captureSelectAll), the focus stays on the button
    await v.page.getByRole('button', { name: 'Host undo', exact: true }).focus()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A1:H62')
    expect(await v.page.evaluate(() => document.activeElement?.textContent)).toBe('Host undo')
    expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-grid'))).toBe(false)
    expect(v.errors).toEqual([])
  })
})

describe('xlsx circular references', () => {
  test('a circle typed shows 0 and is said once, with its cells', async () => {
    const v = await open()
    await v.typeCell('J20', '=K20+1')
    await v.typeCell('K20', '=J20')
    const toast = v.page.getByText('Circular reference (J20, K20)')
    await toast.waitFor()
    expect((await cellBox(v, 'J20'))?.text).toBe('0')
    // computed again: nothing new to say
    await toast.waitFor({ state: 'detached' })
    await v.typeCell('L20', '5')
    expect(await v.page.getByText('Circular reference').count()).toBe(0)
    expect(v.errors).toEqual([])
  })
})

describe('xlsx whole selections and the clipboard (QA 18/11/2026)', () => {
  const rowText = async (s: Awaited<ReturnType<typeof saved>>, sheet: number, r: number) => ((await s.engine.call('xlsx.block', [sheet, r, r + 1])) as any).rows[0]?.cells.map((c: any) => c[1]).join('|') ?? ''

  test('C10: Delete with the whole sheet selected clears every row, the ones not shown too', async () => {
    const v = await open()
    await v.page.locator('.de-tab[role=tab]', { hasText: 'Data' }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-tab[role=tab][aria-selected=true]')?.textContent === 'Data')
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.press('Delete')
    await v.page.waitForTimeout(400)
    const s = await saved(v, 2)
    expect(await rowText(s, 2, 1)).toBe('')
    expect(await rowText(s, 2, 2500)).toBe('')
    expect(await rowText(s, 2, 5000)).toBe('')
    // one step back, all of it
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(400)
    const u = await saved(v, 2)
    expect(await rowText(u, 2, 5000)).not.toBe('')
    expect(v.errors).toEqual([])
  })

  test('N1-004 / N1-005: copied cells are pasted as they are (formula, exact value); cut ones are moved, references with them', async () => {
    const v = await open()
    await v.typeCell('J10', '3.14159')
    await v.typeCell('J11', '=J10*2')
    await v.typeCell('M20', '=J10+1')
    await v.selectRange('J10', 'J11')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    await v.clickCell('L10')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(300)
    expect(await v.formula('L11')).toBe('=L10*2')
    expect(await v.shown('L11')).toBe('6.28318')
    // cut J10:J11 to J14: M20 reads the cell where it is now
    await v.selectRange('J10', 'J11')
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).not.toBe('')
    await v.clickCell('J14')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('')
    expect(await v.formula('J15')).toBe('=J14*2')
    expect(await v.formula('M20')).toBe('=J14+1')
    expect(await v.shown('M20')).toBe('4.14159')
    expect(v.errors).toEqual([])
  })
})

// ---------------------------------------------------------------- QA 19/11/2026: input, keys, clipboard, sheets, layout

const fxRef = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
const atRef = (v: Viewer, ref: string) => v.page.waitForFunction((r) => document.querySelector('.de-fx-ref')?.textContent === r, ref, { timeout: 5000 })
/** the shown text of a cell, once it is `text` (the worker answers after the key) */
async function shownIs(v: Viewer, ref: string, text: string | RegExp) {
  let got = ''
  for (let i = 0; i < 50; i++) {
    got = await v.shown(ref)
    if (typeof text === 'string' ? got === text : text.test(got)) return
    await v.page.waitForTimeout(100)
  }
  expect(got).toEqual(typeof text === 'string' ? text : expect.stringMatching(text))
}
/** a paste event with only the given clipboard formats */
const pasteEvent = (v: Viewer, data: Record<string, string>) =>
  v.page.evaluate((d) => {
    const dt = new DataTransfer()
    for (const [k, x] of Object.entries(d)) dt.setData(k, x)
    ;(document.activeElement ?? document.body).dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
  }, data)
const headSize = async (v: Viewer, kind: 'c' | 'r', label: string) => {
  const b = (await v.page.locator(`.de-head-${kind}`).filter({ hasText: new RegExp(`^${label}$`) }).first().boundingBox())!
  return kind === 'c' ? b.width : b.height
}

describe('xlsx input and keys (QA 19/11/2026)', () => {
  test('N1-010: Ctrl/Cmd+S in a cell being edited commits it, saves, and keeps the browser dialog closed', async () => {
    const v = await open()
    await v.page.evaluate(() => {
      const w = window as unknown as { __s: boolean[] }
      w.__s = []
      window.addEventListener('keydown', (e) => (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's' && w.__s.push(e.defaultPrevented))
    })
    await v.clickCell('J10')
    await v.page.keyboard.type('typed then saved')
    const n = (await v.events('save')).length
    await v.page.keyboard.press('ControlOrMeta+s')
    const e = await v.waitEvent('save', n + 1)
    expect((await xlsxSheet(fromB64(e.b64 as string))).cell('J10')).toBe('typed then saved')
    // from the formula bar too
    await v.clickCell('J11')
    await v.page.locator('.de-fx-input').click()
    await v.page.keyboard.type('from the bar')
    await v.page.keyboard.press('ControlOrMeta+s')
    const f = await v.waitEvent('save', n + 2)
    expect((await xlsxSheet(fromB64(f.b64 as string))).cell('J11')).toBe('from the bar')
    expect(await v.page.evaluate(() => (window as unknown as { __s: boolean[] }).__s)).toEqual([true, true])
    expect(v.errors).toEqual([])
  })

  test('N1-011: text that does not come from a key (insertText, an emoji, an IME composition) starts the edit of the selected cell', async () => {
    const v = await open()
    const ed = () => v.page.locator('textarea.de-cell-edit')
    await v.clickCell('J10')
    await v.page.keyboard.insertText('Đúng')
    expect(await ed().inputValue()).toBe('Đúng')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'J10', 'Đúng')
    await v.clickCell('J11')
    await v.page.keyboard.insertText('👍 ok')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'J11', '👍 ok')
    // Telex: the first d is composed with the second one into đ, in the editor that the composition opened
    const cdp = await v.ctx.newCDPSession(v.page)
    await v.clickCell('J12')
    await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === 'd')
    await cdp.send('Input.imeSetComposition', { text: 'đ', selectionStart: 1, selectionEnd: 1 })
    await cdp.send('Input.insertText', { text: 'đ' })
    await v.page.keyboard.type('ung')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'J12', 'đung')
    // a letter key still types its letter, and the cell keeps no stray text when nothing is typed
    await v.clickCell('J13')
    await v.page.keyboard.type('abc')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'J13', 'abc')
    expect(v.errors).toEqual([])
  })

  test('N1-014: Tab, Tab, Enter returns to the column the row was started in; an arrow key forgets it', async () => {
    const v = await open()
    await v.clickCell('K14')
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('b')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('c')
    await v.page.keyboard.press('Enter')
    await atRef(v, 'K15')
    await shownIs(v, 'M14', 'c')
    // the same on the grid, without typing
    await v.clickCell('L20')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.press('Enter')
    await atRef(v, 'L21')
    // an arrow in between: Enter goes down from where it is
    await v.clickCell('K30')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('Enter')
    await atRef(v, 'M31')
    // Shift+Tab then Enter: back to where the Shift+Tab began
    await v.clickCell('M40')
    await v.page.keyboard.press('Shift+Tab')
    await v.page.keyboard.press('Enter')
    await atRef(v, 'M41')
  })

  test('N1-014: Home, End, Ctrl+Home and Ctrl+End', async () => {
    const v = await open()
    await v.clickCell('K20')
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('b')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('c')
    await v.page.keyboard.press('Enter')
    await v.clickCell('L25')
    await v.page.keyboard.press('Home')
    await atRef(v, 'A25')
    await v.clickCell('K20')
    await v.page.keyboard.press('End')
    await atRef(v, 'M20')
    // (panes frozen at B3: Ctrl+Home goes to the first cell that scrolls)
    await v.page.keyboard.press('ControlOrMeta+Home')
    await atRef(v, 'B3')
    // the last cell of the used range: the last row of the data, the last column
    await v.page.keyboard.press('ControlOrMeta+End')
    await atRef(v, 'M62')
    // Shift extends
    await v.page.keyboard.press('ControlOrMeta+Home')
    await v.page.keyboard.press('Shift+ControlOrMeta+End')
    await atRef(v, 'B3:M62')
    expect(v.errors).toEqual([])
  })

  test('N1-014: Ctrl+Arrow stops at the edge of the block of filled cells, like Excel', async () => {
    const v = await open()
    for (const r of [3, 4, 5]) await v.typeCell(`K${r}`, 'x')
    for (const r of [7, 8]) await v.typeCell(`K${r}`, 'y')
    await v.typeCell('M3', 'z')
    await v.clickCell('K3')
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'K5')
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'K7')
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'K8')
    // past the last one: the end of the data
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'K62')
    await v.page.keyboard.press('ControlOrMeta+ArrowUp')
    await atRef(v, 'K8')
    await v.page.keyboard.press('ControlOrMeta+ArrowUp')
    await atRef(v, 'K7')
    // along a row: from K3 over the empty L3 to the next filled cell
    await v.page.keyboard.press('ControlOrMeta+Home')
    await v.clickCell('K3')
    await v.page.keyboard.press('ControlOrMeta+ArrowRight')
    await atRef(v, 'M3')
    await v.page.keyboard.press('ControlOrMeta+ArrowLeft')
    await atRef(v, 'K3')
    // a run of three: the end of the run, then the start of it
    await v.page.keyboard.press('ControlOrMeta+Home')
    await v.clickCell('K20')
    await v.page.keyboard.type('a')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('b')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('c')
    await v.page.keyboard.press('Enter')
    // (the jump goes by the rows the grid has: those of before the last edit's answer would stop it short)
    await shownIs(v, 'M20', 'c')
    await v.clickCell('K20')
    await v.page.keyboard.press('ControlOrMeta+ArrowRight')
    await atRef(v, 'M20')
    await v.page.keyboard.press('ControlOrMeta+ArrowLeft')
    await atRef(v, 'K20')
    // Shift extends from the block edge
    await v.clickCell('K3')
    await v.page.keyboard.press('Shift+ControlOrMeta+ArrowDown')
    await atRef(v, 'K3:K5')
    expect(v.errors).toEqual([])
  })

  test('N1-025: Shift+Space, Ctrl+Space, Alt+=, Ctrl+; and Ctrl+Enter', async () => {
    const v = await open()
    await v.clickCell('K10')
    await v.page.keyboard.press('Shift+Space')
    await v.page.waitForFunction(() => /^A10:[A-Z]+10$/.test(document.querySelector('.de-fx-ref')!.textContent!))
    await v.clickCell('K10')
    await v.page.keyboard.press('Control+Space')
    await v.page.waitForFunction(() => /^K1:K\d+$/.test(document.querySelector('.de-fx-ref')!.textContent!))
    // AutoSum over the numbers above
    for (const [r, n] of [[24, '1'], [25, '2'], [26, '3']] as const) await v.typeCell(`K${r}`, n)
    await v.clickCell('K27')
    await v.page.keyboard.press('Alt+Equal')
    await shownIs(v, 'K27', '6')
    expect(await v.formula('K27')).toBe('=SUM(K24:K26)')
    // today, as a date
    await v.clickCell('L28')
    await v.page.keyboard.press('ControlOrMeta+;')
    const today = await v.page.evaluate(() => {
      const d = new Date()
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
    })
    await shownIs(v, 'L28', today)
    // Ctrl+Enter: the entry goes into every cell of the selection
    await v.selectRange('K10', 'K12')
    await v.page.keyboard.type('7')
    await v.page.keyboard.press('ControlOrMeta+Enter')
    await shownIs(v, 'K12', '7')
    await shownIs(v, 'K11', '7')
    await shownIs(v, 'K10', '7')
    expect(await fxRef(v)).toBe('K10:K12')
    // a formula keeps its relative references
    await v.selectRange('M10', 'M12')
    await v.page.keyboard.type('=A1')
    await v.page.keyboard.press('ControlOrMeta+Enter')
    await v.page.waitForTimeout(300)
    expect(await v.formula('M12')).toBe('=A3')
    expect(v.errors).toEqual([])
  })
})

describe('xlsx paste (QA 19/11/2026, N1-016)', () => {
  test('one copied value fills the selection; formulas keep their relative references', async () => {
    const v = await open()
    await v.typeCell('K10', '5')
    await v.typeCell('L10', '=A1')
    await v.clickCell('K10')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    await v.selectRange('K12', 'K15')
    await v.page.keyboard.press('ControlOrMeta+v')
    for (const r of [12, 13, 14, 15]) await shownIs(v, `K${r}`, '5')
    await v.clickCell('L10')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    await v.selectRange('L12', 'L14')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(300)
    expect(await v.formula('L12')).toBe('=A3')
    expect(await v.formula('L14')).toBe('=A5')
    // plain text from another program
    await v.selectRange('M20', 'N21')
    await pasteEvent(v, { 'text/plain': 'hi' })
    for (const ref of ['M20', 'N20', 'M21', 'N21']) await shownIs(v, ref, 'hi')
    // one undo step
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'N21', '')
    expect(v.errors).toEqual([])
  })

  test('a paste that would drop data over merged cells is refused with a message', async () => {
    const v = await open()
    await v.selectRange('K30', 'L31')
    await v.pick('Merge cells', 'Merge all')
    await v.page.waitForTimeout(300)
    await v.clickCell('K30')
    await pasteEvent(v, { 'text/plain': 'p\tq\nr\ts' })
    expect(await v.toast()).toMatch(/merged/i)
    expect(await v.shown('K30')).toBe('')
    // one value into the merged cell is fine
    await pasteEvent(v, { 'text/plain': 'one' })
    await shownIs(v, 'K30', 'one')
    expect(v.errors).toEqual([])
  })

  test('a clipboard with only text/html pastes its table', async () => {
    const v = await open()
    await v.clickCell('K22')
    await pasteEvent(v, { 'text/html': '<meta charset="utf-8"><table><tbody><tr><td>a</td><td><b>b</b></td></tr><tr><td>c</td><td>d&amp;e</td></tr></tbody></table>' })
    await shownIs(v, 'K22', 'a')
    await shownIs(v, 'L22', 'b')
    await shownIs(v, 'K23', 'c')
    await shownIs(v, 'L23', 'd&e')
    expect(v.errors).toEqual([])
  })

  test('a pasted table with cells over several rows and columns: every value in its column, the cells merged', async () => {
    const v = await open()
    await v.clickCell('K26')
    await pasteEvent(v, { 'text/html': '<table><tr><td rowspan="2">a</td><td>b</td><td>c</td></tr><tr><td colspan="2">d</td></tr><tr><td>e</td><td>f</td><td>g</td></tr></table>' })
    // (d stood under a, and nothing under b. K27 and M27 are part of the merged cells: going there is going to these)
    for (const [ref, text] of [['K26', 'a'], ['L26', 'b'], ['M26', 'c'], ['K27', 'a'], ['L27', 'd'], ['M27', 'd'], ['K28', 'e'], ['L28', 'f'], ['M28', 'g']]) await shownIs(v, ref, text)
    expect(v.errors).toEqual([])
  })

  test('today in a workbook that counts its days from 1904 is today', async () => {
    const blob = await book({ sheets: [{ name: 'S', rows: rows([['a']]) }], pr: 'date1904="1"' })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'mac.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+;')
    const today = await v.page.evaluate(() => {
      const d = new Date()
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
    })
    // (it was the day four years and a day on)
    await v.waitShown('B2', today)
    expect(v.errors).toEqual([])
  })
})

describe('xlsx sheets and merging (QA 19/11/2026, N1-018, N1-019)', () => {
  const rename = async (v: Viewer, tab: string, to: string) => {
    await v.page.locator('.de-tab[role=tab]', { hasText: new RegExp(`^${tab.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`) }).dblclick()
    await v.page.locator('.de-tab-input').fill(to)
    await v.page.keyboard.press('Enter')
  }
  const tabs = (v: Viewer) => v.page.locator('.de-tab[role=tab]').allInnerTexts()
  /** the name of tab `i`, once it is `want` (the message about a name comes before the worker has renamed the sheet) */

  test('N1-018: a refused sheet name says why, and the sheet keeps its name', async () => {
    const v = await open()
    for (const [name, said] of [['sales', /already/i], ['   ', /empty/i], ['x'.repeat(40), /31 characters/], ['a/b?c', /cannot contain/i]] as const) {
      await rename(v, 'Notes', name)
      await v.page.locator('.de-toast').filter({ hasText: said }).waitFor()
      expect(await tabs(v)).toEqual(['Sales', 'Notes', 'Data'])
    }
    await rename(v, 'Notes', 'Budget')
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-tab[role=tab]')].some((t) => t.textContent === 'Budget'))
    expect(v.errors).toEqual([])
  })

  test('sheet rename validation uses the German strings table', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, texts: 'de' })
    for (const [name, said] of [['sales', '„sales“ ist bereits vorhanden'], ['   ', 'darf nicht leer sein'], ['x'.repeat(40), 'höchstens 31 Zeichen'], ['a/b?c', 'nicht enthalten']] as const) {
      await rename(v, 'Notes', name)
      await v.page.locator('.de-toast').filter({ hasText: said }).waitFor()
      expect(await tabs(v)).toEqual(['Sales', 'Notes', 'Data'])
    }
    expect(v.errors).toEqual([])
  })

  test('N1-018: merging cells that hold data says what was dropped, and Undo brings it back', async () => {
    const v = await open()
    await v.typeCell('K24', 'a')
    await v.typeCell('L24', 'b')
    await v.selectRange('K24', 'L24')
    await v.pick('Merge cells', 'Merge all')
    expect(await v.toast()).toMatch(/only the upper-left/i)
    await shownIs(v, 'K24', 'a')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(400)
    expect((await saved(v)).cell('L24')).toBe('b')
    // nothing dropped, nothing said
    await v.selectRange('K28', 'L28')
    const n = await v.page.locator('.de-toast').count()
    await v.pick('Merge cells', 'Merge all')
    await v.page.waitForTimeout(400)
    expect(await v.page.locator('.de-toast').count()).toBeLessThanOrEqual(n)
    expect(v.errors).toEqual([])
  })

  test('N1-019: "Duplicate sheet" copies the sheet: cells, formats, widths, merges', async () => {
    const v = await open()
    await v.typeCell('K10', 'dup me')
    await v.typeCell('K11', '=K10&"!"')
    await v.selectRange('M10', 'N11')
    await v.pick('Merge cells', 'Merge all')
    await v.page.waitForTimeout(300)
    await v.page.locator('.de-tab[role=tab]', { hasText: /^Sales$/ }).click({ button: 'right' })
    await v.page.locator('.de-menu-item, [role=menuitem]', { hasText: 'Duplicate sheet' }).first().click()
    await v.page.waitForFunction(() => document.querySelector('.de-tab[role=tab][aria-selected=true]')?.textContent === 'Sales (2)')
    expect(await tabs(v)).toEqual(['Sales', 'Sales (2)', 'Notes', 'Data'])
    await shownIs(v, 'K10', 'dup me')
    await shownIs(v, 'K11', 'dup me!')
    const s = await saved(v, 1)
    expect(s.cell('K10')).toBe('dup me')
    expect(s.merges).toContainEqual({ r0: 9, c0: 12, r1: 10, c1: 13 })
    // the original is as it was
    const o = await saved(v, 0)
    expect(o.cell('K10')).toBe('dup me')
    expect(v.errors).toEqual([])
  })
})

describe('commands that choose the cells they write to (#606, #607, #622, #623)', () => {
  const sheetWith = async (data: Parameters<typeof rows>[0]) => {
    const bytes = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows(data) }] })).arrayBuffer())
    const v = await viewer({ src: 'writes.xlsx', name: 'writes.xlsx', editable: true }, { setup: (x) => x.page.route('**/writes.xlsx', (route) => route.fulfill({ body: bytes })) })
    await v.page.locator('.de-ebar').waitFor()
    return v
  }
  const SALES = [['Item', 'Q1', 'Q2'], ['Pen', 10, 100], ['Ink', 20, 200], ['Pad', 30, 300]]

  test('SUM of several columns: a total under each, below what stands there, in one undo step', async () => {
    const v = await sheetWith([...SALES, [null, 'keep']])
    await v.selectRange('B2', 'C4')
    await v.pick('Functions', 'SUM')
    await shownIs(v, 'B6', '60')
    await shownIs(v, 'C6', '600')
    expect([await v.formula('B6'), await v.formula('C6')]).toEqual(['=SUM(B2:B4)', '=SUM(C2:C4)'])
    expect([await v.shown('B5'), await v.shown('C5')]).toEqual(['keep', ''])
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'B6', '')
    await shownIs(v, 'C6', '')
    expect(v.errors).toEqual([])
  })

  test('Alt+= at the end of a column whose rows were not all shown adds up the whole column', async () => {
    const v = await sheetWith([['Qty'], ...Array.from({ length: 5000 }, () => [1])])
    await v.clickCell('A2')
    await v.page.keyboard.press('ControlOrMeta+ArrowDown')
    await atRef(v, 'A5001')
    await v.page.keyboard.press('ArrowDown')
    await atRef(v, 'A5002')
    await v.page.keyboard.press('Alt+Equal')
    await shownIs(v, 'A5002', '5000')
    expect(await v.formula('A5002')).toBe('=SUM(A2:A5001)')
    expect(v.errors).toEqual([])
  })

  test('Alt+= in a merged cell; what is typed before the worker has answered is not lost', async () => {
    const v = await sheetWith(SALES)
    await v.selectRange('B5', 'C5')
    await v.pick('Merge cells', 'Merge all')
    await v.page.keyboard.press('Alt+Equal')
    await shownIs(v, 'B5', '60')
    expect(await v.formula('B5')).toBe('=SUM(B2:B4)')
    // (both in one task: no answer comes between)
    const quick = () =>
      v.page.evaluate(() => {
        const field = document.activeElement as HTMLTextAreaElement
        field.dispatchEvent(new KeyboardEvent('keydown', { key: '=', code: 'Equal', altKey: true, bubbles: true, cancelable: true }))
        Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!.call(field, '5')
        field.dispatchEvent(new InputEvent('input', { data: '5', inputType: 'insertText', bubbles: true }))
      })
    // nothing to add up: the function, and what was typed in it
    await v.clickCell('F9')
    await quick()
    await v.page.locator('textarea.de-cell-edit').waitFor()
    await v.page.keyboard.type('+1)')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'F9', '6')
    expect(await v.formula('F9')).toBe('=SUM(5+1)')
    // a total written: what was typed after it takes its place, as it would a moment later
    await v.clickCell('D2')
    await quick()
    await v.page.locator('textarea.de-cell-edit').waitFor()
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'D2', '5')
    expect(v.errors).toEqual([])
  })

  test('a picture on the clipboard leaves the selected cells as they are; an empty cell of another program clears them', async () => {
    const v = await sheetWith(SALES)
    await v.selectRange('B2', 'C4')
    // (from a picture editor, and as a browser's "Copy image" has it)
    for (const html of ['', '<meta charset="utf-8"><img src="https://example.com/a.png" alt="A chart">']) {
      await v.page.evaluate((html) => {
        const dt = new DataTransfer()
        dt.items.add(new File([new Uint8Array([137, 80, 78, 71])], 'image.png', { type: 'image/png' }))
        if (html) dt.setData('text/html', html)
        document.activeElement!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
      }, html)
    }
    // (what comes after it in the queue is done: the picture wrote nothing before it)
    await v.typeCell('E1', 'x')
    await shownIs(v, 'E1', 'x')
    expect([await v.shown('B2'), await v.shown('C4')]).toEqual(['10', '300'])
    await v.selectRange('B2', 'C4')
    await pasteEvent(v, { 'text/plain': '\n' })
    await shownIs(v, 'B2', '')
    await shownIs(v, 'C4', '')
    expect(v.errors).toEqual([])
  })

  test('a double click on the fill handle stops above what the column holds further down', async () => {
    const v = await sheetWith(Array.from({ length: 12 }, (_, i) => [`Item ${i + 1}`, i === 0 ? 1 : i === 6 ? 'keep' : null]))
    await v.clickCell('B1')
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    await v.page.mouse.dblclick(h.x + h.width / 2, h.y + h.height / 2)
    await shownIs(v, 'B6', '1')
    expect([await v.shown('B7'), await v.shown('B8'), await v.shown('B12')]).toEqual(['keep', '', ''])
    expect(v.errors).toEqual([])
  })
})

describe('xlsx fill handle and F4 (QA 19/11/2026, N1-019)', () => {
  test('dragging the corner of the selection fills down and right', async () => {
    const v = await open()
    await v.typeCell('K10', '5')
    await v.typeCell('L10', '=A1')
    await v.selectRange('K10', 'L10')
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const to = await v.cellPoint('K13')
    await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps: 6 })
    await v.page.mouse.up()
    for (const r of [11, 12, 13]) await shownIs(v, `K${r}`, '5')
    // the selection grows with the fill
    expect(await fxRef(v)).toBe('K10:L13')
    expect(await v.formula('L13')).toBe('=A4')
    // right, from one cell
    await v.typeCell('K20', 'r')
    await v.clickCell('K20')
    const g = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const right = await v.cellPoint('M20')
    await v.page.mouse.move(g.x + g.width / 2, g.y + g.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(right.x, right.y, { steps: 6 })
    await v.page.mouse.up()
    await shownIs(v, 'M20', 'r')
    // one undo step for a drag
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'M20', '')
    expect(v.errors).toEqual([])
  })

  test('drag below the grid scrolls it and extends the selection', async () => {
    // (200 rows: more than one screen, so there is something to scroll to)
    const blob = await book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: 200 }, (_, i) => [i + 1])) }] })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'long.xlsx', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.clickCell('A5')
    const g = (await v.page.locator('.de-grid').boundingBox())!
    const from = await v.cellPoint('A5')
    await v.page.mouse.move(from.x, from.y)
    await v.page.mouse.down()
    // below the lower edge of the grid, held there
    await v.page.mouse.move(from.x, g.y + g.height + 10, { steps: 6 })
    await v.page.waitForTimeout(1500)
    await v.page.mouse.up()
    expect(await v.page.locator('.de-grid').evaluate((e) => e.scrollTop)).toBeGreaterThan(0)
    // the selection ends below the last row that was on screen before (A5:A31)
    const end = Number((await fxRef(v)).split(':')[1].replace(/\D/g, ''))
    expect(end).toBeGreaterThan(31)
    expect(v.errors).toEqual([])
  })

  test('the fill options tag goes with Undo, and its menu opens under it also from the keyboard', async () => {
    const v = await open()
    const tag = v.page.locator('.de-fill-tag')
    const drag = async (from: string, to: string) => {
      await v.clickCell(from)
      const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
      const end = await v.cellPoint(to)
      await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
      await v.page.mouse.down()
      await v.page.mouse.move(end.x, end.y, { steps: 6 })
      await v.page.mouse.up()
    }
    await v.typeCell('K10', '5')
    await drag('K10', 'K13')
    await shownIs(v, 'K13', '5')
    await tag.waitFor()
    // Undo takes the fill back and the tag with it: it could only write the fill over the cells again
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'K13', '')
    await tag.waitFor({ state: 'detached' })
    // the tag's menu from the keyboard: under the tag, not at the corner of the page
    await drag('K10', 'K13')
    await tag.waitFor()
    await tag.focus()
    await v.page.keyboard.press('Enter')
    const menu = v.page.locator('.de-ctx[role="menu"]')
    await menu.waitFor()
    const t = (await tag.boundingBox())!
    const m = (await menu.boundingBox())!
    expect(Math.abs(m.x - t.x)).toBeLessThan(40)
    expect(m.y).toBeGreaterThanOrEqual(t.y)
    expect(m.y).toBeLessThan(t.y + t.height + 40)
    // its own refill keeps the tag
    await menu.getByText('Fill series').click()
    await shownIs(v, 'K13', '8')
    await tag.waitFor()
    expect(v.errors).toEqual([])
  })

  /** drags the handle of the selection to `to`, then opens the fill options tag's menu */
  const dragFill = async (v: Viewer, to: string) => {
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const end = await v.cellPoint(to)
    await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(end.x, end.y, { steps: 6 })
    await v.page.mouse.up()
  }
  const openTag = async (v: Viewer) => {
    const tag = v.page.locator('.de-fill-tag')
    await tag.waitFor()
    await tag.focus()
    await v.page.keyboard.press('Enter')
    const menu = v.page.locator('.de-ctx[role="menu"]')
    await menu.waitFor()
    return menu
  }
  /** the menu items that show a check mark */
  const checked = (menu: ReturnType<Viewer['page']['locator']>) => menu.getByRole('menuitem').filter({ has: menu.page().locator('.de-ctx-icon svg') }).allInnerTexts()

  test('a drag of 1, 2 continues the series, and the tag shows Fill series as chosen', async () => {
    const v = await open()
    await v.typeCell('K10', '1')
    await v.typeCell('K11', '2')
    await v.selectRange('K10', 'K11')
    await dragFill(v, 'K14')
    for (const [r, x] of [[12, '3'], [13, '4'], [14, '5']] as const) await shownIs(v, `K${r}`, x)
    const menu = await openTag(v)
    expect(await checked(menu)).toEqual(['Fill series'])
    expect(v.errors).toEqual([])
  })

  test('a drag of one number copies it, and the tag shows Copy cells as chosen', async () => {
    const v = await open()
    await v.typeCell('K10', '7')
    await v.clickCell('K10')
    await dragFill(v, 'K13')
    for (const r of [11, 12, 13]) await shownIs(v, `K${r}`, '7')
    const menu = await openTag(v)
    expect(await checked(menu)).toEqual(['Copy cells'])
    expect(v.errors).toEqual([])
  })

  test('the other mode picked from the tag is one undo step: one Ctrl+Z gives back the cells before the drag', async () => {
    const v = await open()
    await v.typeCell('M10', '1')
    await v.typeCell('M11', '2')
    await v.selectRange('M10', 'M11')
    await dragFill(v, 'M13')
    await shownIs(v, 'M13', '4')
    const menu = await openTag(v)
    await menu.getByText('Copy cells').click()
    // the block 1, 2 is repeated
    await shownIs(v, 'M12', '1')
    await shownIs(v, 'M13', '2')
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'M12', '')
    await shownIs(v, 'M13', '')
    expect(await v.shown('M10')).toBe('1')
    expect(await v.shown('M11')).toBe('2')
    await v.page.locator('.de-fill-tag').waitFor({ state: 'detached' })
    expect(v.errors).toEqual([])
  })

  test('F4 cycles $ on the reference at the caret of a formula', async () => {
    const v = await open()
    await v.clickCell('K10')
    await v.page.keyboard.type('=SUM(A1:B2)+C3')
    const ed = v.page.locator('textarea.de-cell-edit')
    // at the end: C3
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM(A1:B2)+$C$3')
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM(A1:B2)+C$3')
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM(A1:B2)+$C3')
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM(A1:B2)+C3')
    // inside a range: both ends
    await v.page.keyboard.press('F2')
    await v.page.keyboard.press('Home')
    for (let i = 0; i < 8; i++) await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('F4')
    expect(await ed.inputValue()).toBe('=SUM($A$1:$B$2)+C3')
    await v.page.keyboard.press('Escape')
    expect(v.errors).toEqual([])
  })
})

describe('xlsx layout (QA 19/11/2026, N1-021, N1-023)', () => {
  test('N1-023: Wrap text grows the row to show the text', async () => {
    const v = await open()
    await v.typeCell('K7', 'a long text that does not fit in one line of a narrow column at all, really it does not')
    const h0 = await headSize(v, 'r', '7')
    await v.clickCell('K7')
    await v.btn('Wrap text').click()
    await v.page.waitForFunction(([h]) => [...document.querySelectorAll('.de-head-r')].find((e) => e.textContent === '7')!.getBoundingClientRect().height > (h as number) * 3, [h0])
    // the text is all there: the cell is as tall as the row
    const box = (await cellBox(v, 'K7'))!
    expect(box.h).toBeGreaterThan(h0 * 3)
    expect(v.errors).toEqual([])
  })

  const WRAP =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf><alignment wrapText="1"/></xf></cellXfs></styleSheet>'
  /** a workbook with column A 20 characters wide and rows that say no height */
  async function wrapped(data: string) {
    const blob = await book({ sheets: [{ name: 'W', rows: data, head: '<cols><col min="1" max="1" width="20" customWidth="1"/></cols>' }], styles: WRAP })
    // (not in the address: a workbook of many rows is longer than the server takes there)
    const body = Buffer.from(await blob.arrayBuffer())
    const v = await viewer({ src: 'gen/wrapped.xlsx', name: 'wrapped.xlsx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
    await v.page.locator('.de-cell').first().waitFor()
    return v
  }
  const text = (r: number, v: string, s = 1, attrs = '') => `<row r="${r}"${attrs}><c r="A${r}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c></row>`

  test('a row without a height is as high as its wrapped text when the file opens (#178)', async () => {
    const long = 'Taxi from the airport to the customer office, then to the station and back to the airport'
    const v = await wrapped(text(2, long) + text(3, 'Line one\nLine two\nLine three') + text(4, 'No wrap\nhere', 0) + text(5, long, 1, ' ht="15"') + text(6, 'x'.repeat(60)))
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 20)
    const look = (start: string) =>
      v.page.evaluate((t) => {
        const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent!.startsWith(t))!
        const c = cell.getBoundingClientRect()
        const s = cell.querySelector('span')!.getBoundingClientRect()
        return { h: c.height, textH: s.height, above: c.top - s.top, below: s.bottom - c.bottom, wider: s.width - c.width, text: cell.textContent }
      }, start)
    for (const t of ['Taxi', 'Line one', 'No wrap', 'xxx']) {
      const x = await look(t)
      if (t === 'Taxi' && x.h === 20) continue // (the second such cell has a height of its own)
      expect(x.above).toBeLessThanOrEqual(0.5)
      expect(x.below).toBeLessThanOrEqual(0.5)
      expect(x.wider).toBeLessThanOrEqual(0.5)
    }
    const height = async (r: number) => (await v.page.locator(`[data-row="${r - 1}"]`).boundingBox())!.height
    expect(await height(2)).toBeGreaterThanOrEqual(70)
    expect(await height(3)).toBeGreaterThanOrEqual(53)
    expect(await height(4)).toBe(20)
    expect((await look('No wrap')).text).toBe('No wraphere')
    expect((await look('No wrap')).textH).toBeLessThan(20)
    // a height the file says stays
    expect(await height(5)).toBe(20)
    // a word with no space breaks in its cell, as on paper
    expect(await height(6)).toBeGreaterThanOrEqual(53)
    // nothing is written: the file still leaves the heights to who opens it
    await v.typeCell('C1', '1')
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<row r="2"(?![^>]* ht=)[^>]*>/)
    // a text taken out: the row is low again
    await v.clickCell('A3')
    await v.page.keyboard.press('Delete')
    await v.page.waitForFunction(() => document.querySelector('[data-row="2"]')!.getBoundingClientRect().height === 20)
    expect(v.errors).toEqual([])
  })

  test('Wrap text grows every row of a long column (#721)', async () => {
    const long = 'Taxi from the airport to the customer office and back again'
    // 1,501 rows, each with a height the file gives and nobody set by hand (as LibreOffice writes them)
    const v = await wrapped(Array.from({ length: 1501 }, (_, i) => text(i + 1, `${i + 1} ${long}`, 0, ' ht="15" customHeight="false"')).join(''))
    await v.page.locator('.de-head-c[data-col="0"]').click()
    await v.btn('Wrap text').click()
    const height = async (r: number) => (await v.page.locator(`.de-head-r[data-row="${r - 1}"]`).boundingBox())!.height
    await v.page.waitForFunction(() => document.querySelector('.de-head-r[data-row="1"]')!.getBoundingClientRect().height > 20)
    for (const ref of ['A1001', 'A1501']) {
      await v.page.locator('.de-fx-ref input').fill(ref)
      await v.page.keyboard.press('Enter')
      const r = Number(ref.slice(1))
      await v.page.waitForFunction((i) => (document.querySelector(`.de-head-r[data-row="${i}"]`)?.getBoundingClientRect().height ?? 0) > 20, r - 1)
      expect(await height(r)).toBeGreaterThan(40)
    }
    // no height is saved: the rows follow their text, here and in Excel
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    expect(xml).toContain('<row r="1501"')
    expect(xml).not.toContain(' ht=')
    expect(v.errors).toEqual([])
  })

  test('rows fitted above the view do not move it, and a cell gone to far away stays in view (#178)', async () => {
    const long = 'Taxi from the airport to the customer office and back again'
    const v = await wrapped(Array.from({ length: 300 }, (_, i) => text(i + 1, `${i + 1} ${long}`)).join(''))
    const grid = v.page.locator('.de-grid')
    const settle = () => v.page.waitForTimeout(300)
    await v.page.waitForFunction(() => document.querySelector('[data-row="0"]')!.getBoundingClientRect().height > 20)
    await grid.evaluate((e) => (e.scrollTop = 8_000))
    await settle()
    /** where the row headers are, by row */
    const places = () => v.page.evaluate(() => Object.fromEntries([...document.querySelectorAll<HTMLElement>('.de-head-r')].map((e) => [e.dataset.row!, e.getBoundingClientRect().top])))
    const b = (await grid.boundingBox())!
    await v.page.mouse.move(b.x + 200, b.y + 200)
    for (let i = 0; i < 12; i++) {
      const before = await places()
      await v.page.mouse.wheel(0, -300)
      await settle()
      const after = await places()
      const both = Object.keys(before).filter((r) => r in after)
      // the rows still in view have moved down by what was scrolled, no more
      expect(both.length).toBeGreaterThan(3)
      for (const r of both) expect(Math.abs(after[r] - before[r] - 300)).toBeLessThan(2)
    }
    // Ctrl+End: the last cell is in view once its neighbours are read and fitted
    await v.page.mouse.click(b.x + 200, b.y + 200)
    await v.page.keyboard.press('ControlOrMeta+End')
    await settle()
    await settle()
    const seen = await v.page.evaluate(() => {
      const g = document.querySelector('.de-grid')!.getBoundingClientRect()
      const s = document.querySelector('.de-sel')?.getBoundingClientRect()
      return s && { top: s.top - g.top, bottom: g.bottom - s.bottom }
    })
    expect(seen).toBeDefined()
    expect(seen!.top).toBeGreaterThanOrEqual(0)
    expect(seen!.bottom).toBeGreaterThanOrEqual(-1)
    expect(v.errors).toEqual([])
  })

  const ALL =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="24"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="4"><xf/><xf><alignment wrapText="1"/></xf><xf fontId="1"/><xf><alignment textRotation="90"/></xf></cellXfs></styleSheet>'
  /** a workbook of these rows, given to an editable viewer as bytes (a large one does not fit in an address) */
  async function sheetOf(data: string, extra: { head?: string; tail?: string } = {}) {
    const blob = await book({ sheets: [{ name: 'W', rows: data, ...extra }], styles: ALL })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    await v.page.waitForFunction(() => !!window.__setProps)
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'w.xlsx' }), b64)
    await v.page.locator('.de-cell').first().waitFor()
    return v
  }
  const at = (ref: string, v: string, s = 0) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c>`
  const line = (r: number, cells: string, attrs = '') => `<row r="${r}"${attrs}>${cells}</row>`
  const rowHeight = async (v: Viewer, r: number) => (await v.page.locator(`[data-row="${r - 1}"]`).boundingBox())!.height
  const savedRow = async (v: Viewer, r: number) => (await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')).match(new RegExp(`<row r="${r}"[^>]*>`))![0]

  test('a row is measured once: a key press that brings no new row measures nothing (#178)', async () => {
    const col = (c: number) => (c < 26 ? '' : String.fromCharCode(64 + Math.floor(c / 26))) + String.fromCharCode(65 + (c % 26))
    const v = await sheetOf(Array.from({ length: 80 }, (_, r) => line(r + 1, Array.from({ length: 400 }, (_, c) => at(`${col(c)}${r + 1}`, `item ${r}-${c} ok`, 1)).join(''))).join(''))
    await v.page.waitForFunction(() => document.querySelector('[data-row="0"]')!.getBoundingClientRect().height > 20)
    await v.clickCell('A1')
    await v.page.waitForTimeout(1000)
    // every element the view puts in the page to measure text, and those inside it
    await v.page.evaluate(() => {
      const w = window as unknown as { __measured: number }
      w.__measured = 0
      const append = document.body.appendChild.bind(document.body)
      document.body.appendChild = <T extends Node>(n: T) => {
        const el = n as unknown as HTMLElement
        if (el.style?.visibility === 'hidden') w.__measured += Math.max(1, el.childElementCount)
        return append(n) as T
      }
    })
    for (const key of ['ArrowDown', 'ArrowDown', 'ArrowRight', 'ArrowDown', 'ArrowLeft', 'ArrowUp']) {
      await v.page.keyboard.press(key)
      await v.page.waitForTimeout(150)
    }
    expect(await v.page.evaluate(() => (window as unknown as { __measured: number }).__measured)).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('Wrap text and a double click on the edge of a row count a merged cell by the width of all its columns (#178, #721)', async () => {
    const long = 'a long text in a merged cell that does not fit in one line of its two columns, so it wraps'
    const v = await sheetOf(line(2, at('A2', long)) + line(3, at('A3', 'A title', 2)), { tail: '<mergeCells count="2"><mergeCell ref="A2:B2"/><mergeCell ref="A3:C3"/></mergeCells>' })
    const title = await rowHeight(v, 3)
    expect(title).toBeGreaterThan(40)
    await v.clickCell('A2')
    await v.btn('Wrap text').click()
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 60)
    const grip = (await v.page.locator('.de-grip-r[data-grip-row="2"]').boundingBox())!
    await v.page.mouse.dblclick(grip.x + 5, grip.y + grip.height / 2)
    await v.page.waitForTimeout(500)
    // the title's row has no height of its own to take away: it stays as high as its font, and none is written
    expect(await rowHeight(v, 3)).toBe(title)
    // (at the width of its first column alone it was written 146.25 pt)
    const ht = Number(/ ht="([\d.]+)" customHeight="1"/.exec(await savedRow(v, 2))?.[1])
    expect(ht).toBeGreaterThan(45)
    expect(ht).toBeLessThan(100)
    expect(await savedRow(v, 3)).not.toContain(' ht=')
    expect(v.errors).toEqual([])
  })

  test('PageDown and PageUp go a view of rows as high as they are, and pass none over (#178)', async () => {
    const v = await sheetOf(Array.from({ length: 300 }, (_, i) => line(i + 1, at(`A${i + 1}`, Array.from({ length: 1 + ((i * 7) % 6) }, (_, k) => `line ${k}`).join('\n'), 1))).join(''))
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 20)
    await v.clickCell('A1')
    /** the rows that show whole */
    const whole = () =>
      v.page.evaluate(() => {
        const g = document.querySelector('.de-grid')!.getBoundingClientRect()
        return [...document.querySelectorAll<HTMLElement>('.de-head-r')].filter((e) => e.getBoundingClientRect().top >= g.top + 21 && e.getBoundingClientRect().bottom <= g.bottom).map((e) => Number(e.dataset.row)).sort((a, b) => a - b)
      })
    for (const key of ['PageDown', 'PageDown', 'PageDown', 'PageDown', 'PageUp', 'PageUp', 'PageUp']) {
      const before = await whole()
      await v.page.keyboard.press(key)
      await v.page.waitForTimeout(300)
      const after = await whole()
      // the next row not yet seen whole is at most the first of those in view now
      if (key === 'PageDown') expect(after[0]).toBeLessThanOrEqual(before[before.length - 1] + 1)
      else expect(after[after.length - 1]).toBeGreaterThanOrEqual(before[0] - 1)
    }
    expect(v.errors).toEqual([])
  })

  test('a turned heading merged across columns grows its row (#178)', async () => {
    const v = await sheetOf(line(1, at('A1', 'x')) + line(6, at('A6', 'A heading turned up', 3)) + line(7, at('A7', 'x')), { tail: '<mergeCells count="1"><mergeCell ref="A6:B6"/></mergeCells>' })
    await v.page.waitForFunction(() => document.querySelector('[data-row="5"]')!.getBoundingClientRect().height > 100)
    expect(v.errors).toEqual([])
  })

  test('a sheet whose default row height was set by hand is not fitted to wrapped text (#178)', async () => {
    const data = line(1, at('A1', 'one\ntwo\nthree', 1)) + line(2, at('A2', 'turned up', 3))
    const v = await sheetOf(data, { head: '<sheetFormatPr defaultRowHeight="15" customHeight="1"/>' })
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 40)
    expect(await rowHeight(v, 1)).toBe(20)
    expect(v.errors).toEqual([])
  })

  test('the underline of an address in an unwrapped cell ends where the address does, at its line break (#178)', async () => {
    const v = await sheetOf(line(1, at('A1', 'http://x.com/a\nmore')))
    const cell = v.page.locator('.de-cell').first()
    expect(await cell.textContent()).toBe('http://x.com/amore')
    expect(await cell.locator('span span').allTextContents()).toEqual(['http://x.com/a'])
  })

  test('rows deleted so that the row the view holds is past the end: the sheet scrolls to its ends again (#178)', async () => {
    const v = await sheetOf(Array.from({ length: 1200 }, (_, i) => line(i + 1, at(`A${i + 1}`, `${i + 1} one\ntwo\nthree\nfour`, 1))).join(''))
    await v.page.waitForFunction(() => document.querySelector('[data-row="1"]')!.getBoundingClientRect().height > 20)
    /** the first row (from 1) that starts in view */
    const first = () =>
      v.page.evaluate(() => {
        const top = document.querySelector('.de-grid')!.getBoundingClientRect().top + 21
        return Math.min(...[...document.querySelectorAll<HTMLElement>('.de-head-r')].filter((e) => e.getBoundingClientRect().top >= top).map((e) => Number(e.dataset.row) + 1))
      })
    // the rows from 2 to one far down are selected
    await v.clickCell('A2')
    await v.page.locator('.de-grid').evaluate((e) => (e.scrollTop = e.scrollHeight * 0.66))
    await v.page.waitForTimeout(800)
    await v.page.keyboard.down('Shift')
    const far = (await v.page.locator('.de-grid').boundingBox())!
    await v.page.mouse.click(far.x + 80, far.y + 300)
    await v.page.keyboard.up('Shift')
    const g = (await v.page.locator('.de-grid').boundingBox())!
    await v.page.mouse.move(g.x + 300, g.y + 300)
    const wheel = async (dy: number) => {
      await v.page.mouse.wheel(0, dy)
      await v.page.waitForTimeout(250)
    }
    for (let i = 0; i < 4; i++) await wheel(40_000)
    expect(await first()).toBeGreaterThan(1180)
    await v.pick('Insert, delete or hide rows & columns', /Delete row/)
    await v.page.waitForTimeout(800)
    await v.page.mouse.move(g.x + 300, g.y + 300)
    for (let i = 0; i < 40 && (await first()) > 1; i++) await wheel(-1500)
    expect(await first()).toBe(1)
    await v.page.keyboard.press('ControlOrMeta+Home')
    await v.page.waitForTimeout(300)
    let was = 1
    for (let i = 0; i < 14; i++) {
      await wheel(600)
      const now = await first()
      expect(now).toBeGreaterThan(was)
      was = now
    }
    expect(was).toBeGreaterThan(100)
    expect(v.errors).toEqual([])
  })

  test('a press on the edge of a row or a column that does not move writes nothing (#178)', async () => {
    const v = await sheetOf(line(1, at('A1', 'one\ntwo\nthree', 1)) + line(2, at('A2', 'x')))
    await v.page.waitForFunction(() => document.querySelector('[data-row="0"]')!.getBoundingClientRect().height > 20)
    for (const grip of ['.de-grip-r[data-grip-row="0"]', '.de-grip-r[data-grip-row="1"]', '.de-grip-c[data-grip-col="0"]']) {
      const b = (await v.page.locator(grip).boundingBox())!
      await v.page.mouse.click(b.x + b.width / 2, b.y + b.height / 2)
      await v.page.waitForTimeout(300)
    }
    // something to save
    await v.typeCell('B2', '1')
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    expect(xml).not.toMatch(/<row [^>]*ht=/)
    expect(xml).not.toContain('<col ')
    expect(v.errors).toEqual([])
  })

  test('a double click on the edge of a row fits a word wider than its cell as the grid breaks it (#178)', async () => {
    const v = await sheetOf(line(1, at('A1', `ABC-${'1234567890'.repeat(6)}`, 1), ' ht="60" customHeight="1"') + line(2, at('A2', 'x')))
    const b = (await v.page.locator('.de-grip-r[data-grip-row="0"]').boundingBox())!
    await v.page.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2)
    await v.page.waitForFunction(() => document.querySelector('[data-row="0"]')!.getBoundingClientRect().height !== 60)
    await v.page.waitForTimeout(500)
    const cut = await v.page.evaluate(() => {
      const cell = document.querySelector<HTMLElement>('.de-cell')!
      return cell.getBoundingClientRect().top - cell.querySelector('span')!.getBoundingClientRect().top
    })
    expect(cut).toBeLessThanOrEqual(0.5)
    expect(v.errors).toEqual([])
  })

  test('N1-023: double click on the edge of a column fits it to its text', async () => {
    const v = await open()
    await v.typeCell('K5', 'fit this column to the text in it')
    const w0 = await headSize(v, 'c', 'K')
    const b = (await v.page.locator('.de-grip-c[data-grip-col="10"]').boundingBox())!
    await v.page.mouse.dblclick(b.x + b.width / 2, b.y + b.height / 2)
    await v.page.waitForFunction(([w]) => [...document.querySelectorAll('.de-head-c')].find((e) => e.textContent === 'K')!.getBoundingClientRect().width > (w as number) * 2, [w0])
    const w1 = await headSize(v, 'c', 'K')
    // the text fits (a little air at the edge), and the width was written
    const s = (await cellBox(v, 'K5'))!
    expect(s.w).toBe(w1)
    expect(await v.page.evaluate(() => { const c = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((e) => e.textContent === 'fit this column to the text in it')!; return c.scrollWidth <= c.clientWidth + 1 })).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('N1-023: a column widens when a currency typed into it would show ####', async () => {
    const v = await open()
    await v.typeCell('K20', '1234567.891')
    const w0 = await headSize(v, 'c', 'K')
    await v.clickCell('K20')
    await v.btn('Format as currency').click()
    await shownIs(v, 'K20', '$1,234,567.89')
    const w1 = await headSize(v, 'c', 'K')
    expect(w1).toBeGreaterThan(w0)
    // a longer amount typed later into the column: it grows again (the width is still the one given here, not the user's)
    await v.typeCell('K21', '$123,456,789,012.25')
    await shownIs(v, 'K21', '$123,456,789,012.25')
    const w2 = await headSize(v, 'c', 'K')
    expect(w2).toBeGreaterThan(w1)
    // a width the user set is kept: what does not fit shows ####, as in Excel
    const head = (await v.page.locator('.de-head-c').filter({ hasText: /^L$/ }).first().boundingBox())!
    await v.page.mouse.move(head.x - 1, head.y + head.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(head.x - 61, head.y + head.height / 2, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(200)
    const set = await headSize(v, 'c', 'K')
    expect(set).toBeLessThan(w2 - 30)
    await v.typeCell('K22', '$999,123,456,789,012.25')
    await v.page.waitForTimeout(300)
    expect(await headSize(v, 'c', 'K')).toBe(set)
    expect(v.errors).toEqual([])
  })

  test('#361: columns widen for pasted dates and amounts, as they do for typed ones', async () => {
    const v = await open()
    const paste = (text: string) =>
      v.page.evaluate((t) => {
        const d = new DataTransfer()
        d.setData('text/plain', t)
        document.activeElement!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true }))
      }, text)
    await v.clickCell('K20')
    await paste('12/31/2025\t$1,000.50\n01/15/2026\t$123,456,789.25')
    await shownIs(v, 'K20', '12/31/2025')
    await shownIs(v, 'L21', '$123,456,789.25')
    await shownIs(v, 'L20', '$1,000.50')
    // one Undo takes back the paste with the widths, one Redo brings back both
    const wide = [await headSize(v, 'c', 'K'), await headSize(v, 'c', 'L')]
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'K20', '')
    expect(await headSize(v, 'c', 'K')).toBeLessThan(wide[0])
    expect(await headSize(v, 'c', 'L')).toBeLessThan(wide[1])
    await v.page.keyboard.press('ControlOrMeta+Shift+z')
    await shownIs(v, 'L21', '$123,456,789.25')
    expect([await headSize(v, 'c', 'K'), await headSize(v, 'c', 'L')]).toEqual(wide)
    // one value over the cells selected
    await v.clickCell('N20')
    await v.page.keyboard.press('Shift+ArrowDown')
    await paste('$987,654,321.25')
    await shownIs(v, 'N21', '$987,654,321.25')
    // cells copied in the workbook, into a column too narrow for them
    await v.clickCell('N21')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.clickCell('P20')
    const narrow = await headSize(v, 'c', 'P')
    await v.page.keyboard.press('ControlOrMeta+v')
    await shownIs(v, 'P20', '$987,654,321.25')
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'P20', '')
    expect(await headSize(v, 'c', 'P')).toBe(narrow)
    expect(v.errors).toEqual([])
  })

  test('#361: what is typed into the pasted cells while their columns are widened is a step of its own', async () => {
    const v = await open()
    await v.clickCell('K20')
    await v.page.evaluate(() => {
      const d = new DataTransfer()
      d.setData('text/plain', Array.from({ length: 400 }, () => Array(8).fill('$123,456,789.25').join('\t')).join('\n'))
      document.activeElement!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true }))
    })
    // (at once: the paste is still under way)
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.type('later')
    await v.page.keyboard.press('Enter')
    await shownIs(v, 'L20', 'later')
    for (const ref of ['K20', 'M20', 'L21']) await shownIs(v, ref, '$123,456,789.25')
    await v.page.keyboard.press('ControlOrMeta+z')
    for (const ref of ['K20', 'L20', 'M20']) await shownIs(v, ref, '$123,456,789.25')
    await v.page.keyboard.press('ControlOrMeta+z')
    for (const ref of ['K20', 'L20', 'M20']) await shownIs(v, ref, '')
    expect(v.errors).toEqual([])
  })

  test('N1-012: a number in a column of the default width is shown in what fits, in the font the browser has: never wider than its cell', async () => {
    const v = await open()
    const typed = ['1234567', '0.123456789', '123456789012', '-1234567.891', '0.000012345678']
    for (const [i, t] of typed.entries()) await v.typeCell(`K${20 + i}`, t)
    await v.clickCell('J10')
    for (const [i, t] of typed.entries()) {
      const p = await v.cellPoint(`K${20 + i}`)
      const box = await v.page.evaluate(({ x, y }) => {
        const cell = document.elementsFromPoint(x, y).map((e) => e.closest<HTMLElement>('.de-cell')).find(Boolean)!
        const span = cell.querySelector('span')!
        return { text: span.textContent ?? '', left: span.getBoundingClientRect().left, cellLeft: cell.getBoundingClientRect().left }
      }, p)
      // (a number is drawn from the right edge: one too wide loses its first digits)
      expect(box.left).toBeGreaterThanOrEqual(box.cellLeft)
      expect(box.text).not.toMatch(/^#/)
      // (how many digits fit is the font's business: the first one at least)
      expect(Number(box.text)).toBeCloseTo(Number(t), -Math.floor(Math.log10(Math.abs(Number(t)))))
    }
    expect(v.errors).toEqual([])
  })

  test('N1-023: a number format typed by hand ("Custom format…")', async () => {
    const v = await open()
    await v.typeCell('J10', '1234567')
    await v.typeCell('J11', '2024-01-15')
    const custom = async (ref: string, code: string) => {
      await v.clickCell(ref)
      await v.pick('Number format', 'Custom format…')
      const input = v.page.locator('.de-tb-pop .de-prompt input')
      await input.fill(code)
      await input.press('Enter')
      await v.page.waitForTimeout(300)
    }
    await custom('J10', '#,##0 "đ"')
    expect(await v.shown('J10')).toBe('1,234,567 đ')
    await custom('J11', 'ddd dd/mm')
    expect(await v.shown('J11')).toBe('Mon 15/01')
    // the grid has the keys again, and the format of the cell is offered as "Custom"
    await v.clickCell('J10')
    expect(await v.page.locator('button[aria-label^="Number format"]').first().getAttribute('aria-label')).toBe('Number format: Custom')
    const s = await saved(v)
    expect(s.cell('J10')).toBe('1,234,567 đ')
    expect(s.cell('J11')).toBe('Mon 15/01')
    expect(v.errors).toEqual([])
  })

  test('P2-037: text tilted from the bar is shown whole: its row grows, and it goes out over the cells to the right', async () => {
    const v = await open()
    await v.typeCell('J10', 'Rotate this text 45')
    await v.clickCell('J10')
    const before = (await cellBox(v, 'J10'))!.h
    await v.pick('Text rotation', 'Tilt up')
    await v.page.waitForTimeout(500)
    await v.clickCell('L12')
    const p = await v.cellPoint('J10')
    const box = await v.page.evaluate(({ x, y }) => {
      const cell = document.elementsFromPoint(x, y).map((e) => e.closest<HTMLElement>('.de-cell')).find(Boolean)!
      const c = cell.getBoundingClientRect()
      const t = cell.querySelector('span')!.getBoundingClientRect()
      return { top: c.top, bottom: c.bottom, left: c.left, h: c.height, tTop: t.top, tBottom: t.bottom, tLeft: t.left }
    }, p)
    expect(box.h).toBeGreaterThan(before + 30)
    // the turned text is inside the rows of its cell, and starts in it
    expect(box.tTop).toBeGreaterThanOrEqual(box.top - 1)
    expect(box.tBottom).toBeLessThanOrEqual(box.bottom + 1)
    expect(box.tLeft).toBeGreaterThanOrEqual(box.left - 1)
    expect(v.errors).toEqual([])
  })

  test('N1-021: at 390 px wide every button of the top bar can be reached', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', onSave: true }, { viewport: { width: 390, height: 844 } })
    const r = await v.page.evaluate(() => {
      const bar = document.querySelector<HTMLElement>('.de-bar')!
      const edge = Math.max(...[...bar.querySelectorAll<HTMLElement>('button')].map((b) => b.getBoundingClientRect().right))
      const scrolls = ['auto', 'scroll'].includes(getComputedStyle(bar).overflowX)
      return { edge, over: bar.scrollWidth > bar.clientWidth + 1, scrolls, comments: !!bar.querySelector('.de-cm-toggle') }
    })
    expect(r.comments).toBe(true)
    // every button is on the screen, or the bar scrolls to it
    expect(r.edge <= 391 || (r.over && r.scrolls)).toBe(true)
    expect(await v.page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(390)
  })
})

describe('xlsx rendering (QA 19/11/2026, P2-037)', () => {
  // a shared string with parts in fonts of their own
  const RICH = {
    parts: {
      'xl/sharedStrings.xml':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">' +
        '<si><r><rPr><b/><color rgb="FFFF0000"/></rPr><t>Bold</t></r><r><t xml:space="preserve"> then plain</t></r></si></sst>',
    },
    rels: '<Relationship Id="rIdSst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>',
    types: '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
  }

  test('pattern fills are mixed colors, diagonal borders are drawn, shrink to fit scales the text', async () => {
    const styles =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFFFFFF"/></patternFill></fill></fills>' +
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border diagonalUp="1" diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="thin"><color rgb="FFFF0000"/></diagonal></border></borders>' +
      '<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="1" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"><alignment shrinkToFit="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><alignment textRotation="45"/></xf></cellXfs></styleSheet>'
    const blob = await book({ sheets: [{ name: 'Look', rows: rows([[{ s: 1, v: 'pat' }, { s: 2, v: 'dia' }, { s: 3, v: 'shrink this long text into its cell' }, 'plain long text that is not shrunk at all'], [{ s: 4, v: 'Rotate 45 degrees' }]]) + '<row r="3"><c r="A3" t="s"><v>0</v></c></row>' }], styles, ...RICH })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'look.xlsx' })
    const look = (text: string) =>
      v.page.evaluate((t) => {
        const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent === t)!
        const span = cell.querySelector('span') as HTMLElement
        const cs = getComputedStyle(cell)
        return { bg: cs.backgroundColor, image: cs.backgroundImage, transform: span.style.transform, textW: span.getBoundingClientRect().width, cellW: cell.getBoundingClientRect().width }
      }, text)
    expect((await look('pat')).bg).toBe('rgb(255, 223, 223)')
    const d = await look('dia')
    expect(d.image).toContain('linear-gradient')
    expect(d.image).toContain('rgb(255, 0, 0)')
    const sh = await look('shrink this long text into its cell')
    expect(sh.transform).toContain('scale(')
    expect(sh.textW).toBeLessThanOrEqual(sh.cellW)
    expect((await look('plain long text that is not shrunk at all')).transform).toBe('')
    // tilted text in a row that says no height: the row is as tall as the text needs, in the view
    const tilt = await v.page.evaluate(() => {
      const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent === 'Rotate 45 degrees')!
      const c = cell.getBoundingClientRect()
      const t = cell.querySelector('span')!.getBoundingClientRect()
      return { h: c.height, top: c.top, bottom: c.bottom, tTop: t.top, tBottom: t.bottom }
    })
    expect(tilt.h).toBeGreaterThan(60)
    expect(tilt.tTop).toBeGreaterThanOrEqual(tilt.top - 1)
    expect(tilt.tBottom).toBeLessThanOrEqual(tilt.bottom + 1)
    // rich text: each part in its font
    const rich = await v.page.evaluate(() => {
      const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent === 'Bold then plain')!
      return [...cell.querySelectorAll<HTMLElement>('span > span')].map((x) => ({ t: x.textContent, w: getComputedStyle(x).fontWeight, color: getComputedStyle(x).color }))
    })
    expect(rich.map((x) => x.t)).toEqual(['Bold', ' then plain'])
    expect(Number(rich[0].w)).toBeGreaterThanOrEqual(700)
    expect(rich[0].color).toBe('rgb(255, 0, 0)')
    expect(Number(rich[1].w)).toBeLessThan(700)
    expect(v.errors).toEqual([])
  })
})

describe('xlsx whole columns and rows (QA 19/11/2026, P2-042)', () => {
  const yellow = /background: (rgb\(255, 255, 0\)|#ffff00)/
  const fill = async (v: Viewer) => {
    await v.btn('Fill color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[data-color="#ffff00"]').click()
    await v.page.waitForTimeout(400)
  }

  test('a fill given to a column or a row selected by its header is the format of the column / row: shown in its empty cells, kept by what is typed there, saved without a cell per place', async () => {
    const v = await open()
    await v.page.locator('.de-head-c[data-col="12"]').click()
    await fill(v)
    await v.clickCell('J10')
    expect((await cellBox(v, 'M20'))?.style ?? '').toMatch(yellow)
    expect((await cellBox(v, 'L20'))?.style ?? '').not.toMatch(yellow)
    await v.typeCell('M15', 'typed')
    expect((await cellBox(v, 'M15'))?.style ?? '').toMatch(yellow)

    await v.page.locator('.de-head-r[data-row="21"]').click()
    await fill(v)
    await v.clickCell('J10')
    expect((await cellBox(v, 'K22'))?.style ?? '').toMatch(yellow)
    expect((await cellBox(v, 'K23'))?.style ?? '').not.toMatch(yellow)

    const z = await unzip(new Blob([(await v.save()).bytes]))
    const xml = await z.text(z.paths.find((p) => /worksheets\/sheet1\.xml$/.test(p))!)
    expect(xml).toMatch(/<col [^>]*min="13"[^>]*style="\d+"/)
    expect(xml).toMatch(/<row r="22"[^>]* s="\d+"[^>]*customFormat="1"|<row r="22"[^>]*customFormat="1"[^>]* s="\d+"/)
    // the column holds what was typed and where the row crosses it, not a cell per row
    expect((xml.match(/<c r="M\d+"/g) ?? []).length).toBeLessThan(10)

    // Undo takes the formats back, one at a time (Save left the focus in the grid)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect((await cellBox(v, 'K22'))?.style ?? '').not.toMatch(yellow)
    expect((await cellBox(v, 'M20'))?.style ?? '').toMatch(yellow)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect((await cellBox(v, 'M20'))?.style ?? '').not.toMatch(yellow)
    expect(v.errors).toEqual([])
  })
})

describe('xlsx dynamic arrays', () => {
  test('a formula that gives several values fills the cells under it; a cell in the way makes it #SPILL!; saved', async () => {
    const v = await open()
    await v.typeCell('J10', '=SEQUENCE(3)')
    await shownIs(v, 'J10', '1')
    await shownIs(v, 'J11', '2')
    await shownIs(v, 'J12', '3')
    await v.typeCell('K10', '=SUM(J10#)')
    await shownIs(v, 'K10', '6')
    expect(await v.formula('K10')).toBe('=SUM(J10#)')
    // typed over a value it filled: nothing is filled until Undo gives the cell back
    await v.typeCell('J11', 'x')
    await shownIs(v, 'J10', '#SPILL!')
    await shownIs(v, 'J12', '')
    await v.clickCell('N20')
    await v.page.keyboard.press('ControlOrMeta+z')
    await shownIs(v, 'J10', '1')
    await shownIs(v, 'J11', '2')
    await shownIs(v, 'K10', '6')
    // a formula of single values with names of its own
    await v.typeCell('L10', '=LET(x,J10,y,J11,x+y)')
    await shownIs(v, 'L10', '3')
    const s = await saved(v)
    expect(s.cell('J12')).toBe('3')
    expect(s.cell('K10')).toBe('6')
    expect(v.errors).toEqual([])
  })

  test('#35: pasted into several cells, or filled as a block, every copy fills the cells under it; saved', async () => {
    const v = await open()
    await v.typeCell('J10', '=SEQUENCE(3)')
    await shownIs(v, 'J12', '3')
    // one copied cell into two: the second copy is a dynamic array formula too
    await v.clickCell('J10')
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.waitForTimeout(200)
    await v.selectRange('L10', 'M10')
    await v.page.keyboard.press('ControlOrMeta+v')
    for (const col of ['L', 'M']) for (const [r, x] of [[10, '1'], [11, '2'], [12, '3']] as const) await shownIs(v, `${col}${r}`, x)
    expect(await v.formula('M10')).toBe('=SEQUENCE(3)')
    // the fill handle repeats a block of two cells the same way
    await v.typeCell('P10', '=SEQUENCE(2)')
    await v.typeCell('Q10', '=SEQUENCE(2)*10')
    await v.selectRange('P10', 'Q10')
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const to = await v.cellPoint('T10')
    await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps: 6 })
    await v.page.mouse.up()
    for (const [ref, x] of [['R10', '1'], ['R11', '2'], ['S10', '10'], ['S11', '20'], ['T10', '1'], ['T11', '2']] as const) await shownIs(v, ref, x)
    const { bytes } = await v.save()
    const s = await xlsxSheet(bytes)
    for (const [ref, x] of [['M11', '2'], ['M12', '3'], ['T11', '2']] as const) expect(s.cell(ref)).toBe(x)
    const z = await unzip(new Blob([bytes]))
    const xml = await z.text(z.paths.find((p) => /worksheets\/sheet1\.xml$/.test(p))!)
    for (const ref of ['L10', 'M10', 'R10', 'S10', 'T10']) expect(xml).toMatch(new RegExp(`<c r="${ref}"[^>]* cm="\\d+"`))
    expect(v.errors).toEqual([])
  })
})

describe('xlsx numbers typed in a locale (#17)', () => {
  const openIn = async (locale?: string, browser?: string) => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true, ...(locale ? { locale } : {}) }, { locale: browser })
    await v.page.locator('.de-ebar').waitFor()
    return v
  }
  /** type and value of saved cells (column A to Z) */
  const kinds = async (v: Viewer, refs: string[]) => {
    const s = await saved(v)
    const out: [string, string, string][] = []
    for (const ref of refs) {
      const [, col, row] = /^([A-Z])(\d+)$/.exec(ref)!
      const d: any = await s.engine.call('xlsx.cell', [0, Number(row) - 1, col.charCodeAt(0) - 65])
      out.push([ref, d?.type, d?.value])
    }
    return out
  }
  const sizeBox = (v: Viewer) => v.page.locator('input[aria-label="Font size"]').first()
  const typeSize = async (v: Viewer, text: string) => {
    await sizeBox(v).click()
    await sizeBox(v).fill(text)
    await sizeBox(v).press('Enter')
    await v.page.waitForTimeout(300)
  }
  const stylesXml = async (v: Viewer) => (await unzip(new Blob([(await v.save()).bytes]))).text('xl/styles.xml')
  /** the box shows a size typed once the worker has set it: until then the size the cell had (a fixed wait read that) */
  const sizeShows = async (v: Viewer, text: string) => {
    await v.page
      .waitForFunction((t) => (document.querySelector('input[aria-label="Font size"]') as HTMLInputElement | null)?.value === t, text, { timeout: 10_000 })
      // (not in time: the comparison below says what is there)
      .catch(() => {})
    expect(await sizeBox(v).inputValue()).toBe(text)
  }

  test('de-DE: 1,5 and 1.234,5 are numbers, 1.5 is text; the formula bar shows 1,5 and an edit of it stays 1.5', async () => {
    const v = await openIn('de-DE')
    await v.typeCell('J10', '1,5')
    await v.typeCell('J11', '1.234,5')
    await v.typeCell('J12', '1.5')
    await v.typeCell('J13', '=J10*2')
    expect(await v.shown('J13')).toBe('3')
    expect(await v.formula('J10')).toBe('1,5')
    expect(await v.formula('J13')).toBe('=J10*2')
    // edited again: what is shown is what is read
    await v.clickCell('J10')
    await v.page.keyboard.press('F2')
    await v.page.keyboard.type('0')
    // (the edit opens once the worker has said what the cell holds: an Enter before that goes to the grid)
    await v.page.waitForFunction(() => (document.querySelector('textarea.de-cell-edit') as HTMLTextAreaElement | null)?.value === '1,50', null, { timeout: 10_000 })
    await v.page.keyboard.press('Enter')
    await v.page.waitForTimeout(200)
    expect(await v.formula('J10')).toBe('1,5')
    expect(await v.shown('J13')).toBe('3')
    expect(await kinds(v, ['J10', 'J11', 'J12', 'J13'])).toEqual([
      ['J10', 'number', '1.5'],
      ['J11', 'number', '1234.5'],
      ['J12', 'string', '1.5'],
      ['J13', 'number', '3'],
    ])
    expect(v.errors).toEqual([])
  })

  test('vi-VN (#733, #709): cells show 0,5 as typed, the decimal button counts from it, Ctrl+; writes the day, also in a percent cell', async () => {
    const v = await openIn('vi-VN')
    await v.typeCell('J10', '12,5')
    await v.typeCell('J11', '0,5')
    expect([await v.shown('J10'), await v.shown('J11')]).toEqual(['12,5', '0,5'])
    await v.clickCell('J11')
    await v.btn('Increase decimal places').click()
    await v.page.waitForFunction(() => document.querySelector('.de-grid')?.textContent?.includes('0,50'), null, { timeout: 10_000 })
    await v.typeCell('J12', '5%')
    await v.clickCell('J12')
    await v.page.keyboard.press('Control+Semicolon')
    const today = await v.page.evaluate(() => {
      const d = new Date()
      return `${d.getDate()}/${d.getMonth() + 1}/${d.getFullYear()}`
    })
    await v.page.waitForFunction((t) => document.querySelector('.de-grid')?.textContent?.includes(t), today, { timeout: 10_000 })
    expect(await v.shown('J12')).toBe(today)
    expect(await v.formula('J12')).toBe(today)
    expect(v.errors).toEqual([])
  })

  test('without a locale (in a German browser): 1,5 stays text, 1.5 is a number, as before', async () => {
    const v = await openIn(undefined, 'de-DE')
    await v.typeCell('J10', '1,5')
    await v.typeCell('J11', '1.5')
    await v.typeCell('J12', '1,234')
    expect(await v.formula('J11')).toBe('1.5')
    expect(await kinds(v, ['J10', 'J11', 'J12'])).toEqual([
      ['J10', 'string', '1,5'],
      ['J11', 'number', '1.5'],
      ['J12', 'number', '1234'],
    ])
    expect(v.errors).toEqual([])
  })

  // (#199, #200) typed, pasted and edited again: the locale's order of day and month, times, an apostrophe
  for (const [locale, date, text] of [['de-DE', '2.1.2025', '02.01.2025'], ['en-US', '1/2/2025', '1/2/2025']]) {
    test(`${locale}: a date, a time and a text after an apostrophe, typed; a date pasted`, async () => {
      const v = await openIn(locale)
      await v.typeCell('J10', date)
      await v.typeCell('J11', '13:45')
      await v.typeCell('J12', "'0123")
      await v.clickCell('J13')
      await pasteEvent(v, { 'text/plain': date })
      // (each cell once the worker has written it)
      await shownIs(v, 'J13', text)
      await shownIs(v, 'J10', text)
      await shownIs(v, 'J11', '13:45')
      await shownIs(v, 'J12', '0123')
      expect(await v.formula('J10')).toBe(text)
      expect(await v.formula('J12')).toBe("'0123")
      expect(await kinds(v, ['J10', 'J11', 'J12', 'J13'])).toEqual([
        ['J10', 'number', '45659'],
        ['J11', 'number', String((13 * 60 + 45) / 1440)],
        ['J12', 'string', '0123'],
        ['J13', 'number', '45659'],
      ])
      expect(v.errors).toEqual([])
    })
  }

  // pasted text is read as typed text is, in the viewer's locale (in de-DE "1.5" is no number)
  for (const [locale, pasted, want] of [
    ['de-DE', ['1,5', '1.234', '1.5', '01.02.2025'], [['number', '1.5'], ['number', '1234'], ['string', '1.5'], ['number', '45689']]],
    ['en-US', ['1/2/2025', '12:30', '(100)', "'0123"], [['number', '45659'], ['number', String(12.5 / 24)], ['number', '-100'], ['string', '0123']]],
  ] as const) {
    test(`${locale}: a block of text pasted is read as typed text is`, async () => {
      const v = await openIn(locale)
      await v.clickCell('J10')
      await pasteEvent(v, { 'text/plain': pasted.join('\n') })
      await v.clickCell('A1')
      // (the last of them once the worker has written it)
      await shownIs(v, 'J13', /./)
      expect(await kinds(v, ['J10', 'J11', 'J12', 'J13'])).toEqual(want.map((w, i) => [`J${10 + i}`, ...w]) as never)
      expect(v.errors).toEqual([])
    })
  }

  test('the font size box: 12,5 in de-DE; 12,5 and 12.5 without a locale; what is not a size keeps the size it had', async () => {
    const de = await openIn('de-DE')
    await de.clickCell('J10')
    const was = await sizeBox(de).inputValue()
    await typeSize(de, '12.5')
    expect(await sizeBox(de).inputValue()).toBe(was)
    await typeSize(de, '12,5')
    await sizeShows(de, '12,5')
    expect(await stylesXml(de)).toContain('<sz val="12.5"/>')
    expect(de.errors).toEqual([])

    const none = await openIn()
    await none.clickCell('J10')
    expect(await sizeBox(none).inputValue()).toBe(was)
    for (const bad of ['12pt', '1.2.5', '1,2,5', '1,234', '']) {
      await typeSize(none, bad)
      expect([bad, await sizeBox(none).inputValue()]).toEqual([bad, was])
    }
    expect(await stylesXml(none)).not.toContain('<sz val="12.5"/>')
    // without a locale the size box alone reads a decimal comma (#17): a size has no grouping
    await typeSize(none, '12,5')
    await sizeShows(none, '12.5')
    expect(await stylesXml(none)).toContain('<sz val="12.5"/>')
    await typeSize(none, '14.5')
    await sizeShows(none, '14.5')
    expect(await stylesXml(none)).toContain('<sz val="14.5"/>')
    expect(none.errors).toEqual([])
  })
})

describe('xlsx text over the cells beside it, and borders', () => {
  const sides = (which: string, style = 'thin') => `<border>${['left', 'right', 'top', 'bottom'].map((n) => (which.includes(n[0]) ? `<${n} style="${style}"/>` : `<${n}/>`)).join('')}</border>`
  // 1 a fill, 2 centred, 3 right, 4 centred across, 5 every side, 6…11 the sides of a box of 3 × 2 cells
  const BORDERS = ['<border/>', sides('lrtb'), ...['lt', 't', 'tr', 'lb', 'b', 'rb'].map((x) => sides(x, 'medium'))]
  const align = (h: string) => `<xf><alignment horizontal="${h}"/></xf>`
  const LOOK =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode=";;;"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/></patternFill></fill></fills>' +
    `<borders count="${BORDERS.length}">${BORDERS.join('')}</borders><cellXfs count="13"><xf/><xf fillId="2"/>${align('center')}${align('right')}${align('centerContinuous')}` +
    BORDERS.slice(1).map((_, i) => `<xf borderId="${i + 1}"/>`).join('') + '<xf numFmtId="164"/></cellXfs></styleSheet>'
  const t = (ref: string, v: string, s = 0) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t>${v}</t></is></c>`
  const e = (ref: string, s: number) => `<c r="${ref}" s="${s}"/>`
  const r = (n: number, ...cells: string[]) => `<row r="${n}">${cells.join('')}</row>`

  async function look(data: string, merges: string[] = [], views = '', editable = false) {
    const tail = merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : ''
    const blob = await book({ sheets: [{ name: 'L', rows: data, head: `${views}<cols><col min="1" max="4" width="14" customWidth="1"/></cols>`, tail }], styles: LOOK })
    const bytes = Buffer.from(await blob.arrayBuffer())
    const v = await viewer({ src: 'look.xlsx', name: 'look.xlsx', editable }, { wait: false, setup: (x) => x.page.route('**/look.xlsx', (route) => route.fulfill({ body: bytes })) })
    await v.page.locator('.de-cell').first().waitFor()
    return v
  }
  /** what is on top along the middle of row `row` at `x` px of column `col`: a cell's text, a gridline, or neither */
  const top = (v: Viewer, col: string, row: number, x: number) =>
    v.page.evaluate(
      ({ col, row, x }) => {
        const head = (s: string) => [...document.querySelectorAll('.de-head-c, .de-head-r')].find((h) => h.textContent === s)!.getBoundingClientRect()
        const c = head(col)
        const r = head(String(row))
        const hit = document.elementsFromPoint(x < 0 ? c.right + x : c.left + x, r.top + r.height / 2)[0]!
        return hit.classList.contains('de-gl-v') ? 'gridline' : (hit.closest('.de-cell')?.textContent ?? '')
      },
      { col, row, x },
    )
  /** the texts of the row's cells that reach past their cell, with how far they are seen */
  const seen = (v: Viewer, text: string) =>
    v.page.evaluate((text) => {
      const cell = [...document.querySelectorAll<HTMLElement>('.de-cell')].find((c) => c.textContent === text)!
      const span = cell.querySelector('span')!.getBoundingClientRect()
      const box = cell.getBoundingClientRect()
      const [, right = 0, , left = right] = (/inset\(([^)]*)\)/.exec(cell.style.clipPath)?.[1] ?? '0 0 0 0').split(' ').map(parseFloat)
      const cut = !cell.style.clipPath
      return { left: span.left, right: span.right, from: cut ? box.left : box.left + left, to: cut ? box.right : box.right - right, box: { left: box.left, width: box.width } }
    }, text)

  test('text runs over a filled empty cell, to both sides and centred across, stops at a formula, and takes the gridlines with it (#175, #176, #177, #180)', async () => {
    const url = 'a long address that runs over the cell with a fill'
    const v = await look(
      r(1, t('A1', url), e('B1', 1)) +
        r(2, t('A2', 'Text before formula blank result'), '<c r="B2" t="str"><f>""</f><v></v></c>') +
        r(3, t('B3', 'Centered report title long text', 2)) +
        r(4, t('C4', 'Right aligned long note text', 3)) +
        r(5, t('A5', 'Center across selection title', 4), e('B5', 4), e('C5', 4), e('D5', 4)) +
        r(6, t('A6', 'Text before a hidden number'), '<c r="B6" s="12"><v>7</v></c>') +
        r(7, t('A7', 'x'), t('B7', 'Right aligned between two filled cells', 3), t('C7', 'y')),
    )
    // over the fill of B1, which is under it
    expect(await top(v, 'B', 1, 4)).toBe(url)
    const a = await seen(v, url)
    expect(a.to).toBeGreaterThanOrEqual(a.right - 0.5)
    // no gridline through it; the one of the row below, where nothing runs, is there
    expect(await top(v, 'A', 1, -1)).toBe(url)
    expect(await top(v, 'C', 2, -1)).toBe('gridline')
    // the formula's empty text ends the run at the edge of A2
    const f = await seen(v, 'Text before formula blank result')
    expect(f.to - f.from).toBeCloseTo(f.box.width, 0)
    for (const text of ['Centered report title long text', 'Right aligned long note text', 'Center across selection title']) {
      const x = await seen(v, text)
      expect(x.from).toBeLessThanOrEqual(x.left + 0.5)
      expect(x.to).toBeGreaterThanOrEqual(x.right - 0.5)
      expect(x.right - x.left).toBeGreaterThan(x.box.width)
    }
    const c = await seen(v, 'Centered report title long text')
    expect((c.left + c.right) / 2).toBeCloseTo(c.box.left + c.box.width / 2, 0)
    const rt = await seen(v, 'Right aligned long note text')
    expect(rt.right).toBeLessThanOrEqual(rt.box.left + rt.box.width)
    const n = await seen(v, 'Text before a hidden number')
    expect(n.to - n.from).toBeCloseTo(n.box.width, 0)
    // with no room on either side it keeps to its right edge and is cut at the left, as on paper
    const between = await seen(v, 'Right aligned between two filled cells')
    expect(between.right).toBeLessThanOrEqual(between.box.left + between.box.width)
    expect(between.right).toBeGreaterThan(between.box.left + between.box.width - 8)
    expect(between.left).toBeLessThan(between.box.left)
    // centred over A5:D5, not over its cell
    const x = await seen(v, 'Center across selection title')
    expect((x.left + x.right) / 2).toBeCloseTo(x.box.left + x.box.width * 2, 0)
    expect(v.errors).toEqual([])
  })

  test('across a freeze line a text and a border go only while the other pane is not scrolled', async () => {
    const [right, left, centred] = ['Right aligned text from the scrolling columns', 'Left aligned text from a frozen column runs on', 'Centred text that lies across the freeze line']
    // column A is frozen: texts from it run right, texts beside it run into it
    const v = await look(
      r(3, t('C3', right, 3)) + r(4, t('A4', left)) + r(5, t('B5', centred, 2)) + r(60, t('P60', 'far')),
      [],
      '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" state="frozen"/></sheetView></sheetViews>',
    )
    /** the panes a text is drawn in: the frozen column's and the scrolling one */
    const panes = (text: string) =>
      v.page.evaluate((text) => {
        const x = [...document.querySelectorAll('.de-head-c')].find((h) => h.textContent === 'A')!.getBoundingClientRect().left
        const of = [...document.querySelectorAll('.de-region')].filter((g) => [...g.querySelectorAll('.de-cell')].some((c) => c.textContent === text))
        return of.map((g) => (Math.abs(g.getBoundingClientRect().left - x) < 1 ? 'frozen' : 'scrolling')).sort()
      }, text)
    const at = (col: string) => v.page.evaluate((col) => [...document.querySelectorAll('.de-head-c')].find((h) => h.textContent === col)?.getBoundingClientRect().left ?? -1, col)
    const scroll = async (x: number, y: number) => {
      const was = await at('F')
      await v.page.locator('.de-grid').evaluate((el, [x, y]) => Object.assign(el, { scrollLeft: x, scrollTop: y }), [x, y])
      await v.page.waitForFunction(([was, x]) => Math.abs([...document.querySelectorAll('.de-head-c')].find((h) => h.textContent === 'F')!.getBoundingClientRect().left - (was - x)) < 2, [was, x])
    }
    expect(await panes(right)).toEqual(['frozen', 'scrolling'])
    expect(await panes(left)).toEqual(['frozen', 'scrolling'])
    expect(await panes(centred)).toEqual(['frozen', 'scrolling'])
    await scroll(30, 0)
    expect(await panes(right)).toEqual(['scrolling'])
    expect(await panes(left)).toEqual(['frozen'])
    expect(await panes(centred)).toEqual(['scrolling'])
    // and back
    await v.page.locator('.de-grid').evaluate((el) => (el.scrollLeft = 0))
    await v.page.waitForFunction((right) => [...document.querySelectorAll('.de-cell')].filter((c) => c.textContent === right).length === 2, right)
    expect(v.errors).toEqual([])
  })

  test('the border of the first scrolling row and column goes with it, and is not cut at the top of the view', async () => {
    // B3: a border on its left and top
    const frozen = await look(r(3, e('B3', 6)) + r(60, t('P60', 'far')), [], '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" state="frozen"/></sheetView></sheetViews>')
    /** the lines of the frozen panes: those down in the frozen column's, those across in the frozen rows' */
    const lines = () =>
      frozen.page.evaluate(() => {
        const head = (s: string) => [...document.querySelectorAll('.de-head-c, .de-head-r')].find((h) => h.textContent === s)!.getBoundingClientRect()
        const of = [...document.querySelectorAll('.de-bd')].map((b) => ({ line: b.getBoundingClientRect(), pane: b.closest('.de-region')!.getBoundingClientRect() }))
        return {
          down: of.filter((x) => x.line.height > x.line.width && Math.abs(x.pane.left - head('A').left) < 1).length,
          across: of.filter((x) => x.line.width > x.line.height && Math.abs(x.pane.top - head('1').top) < 1).length,
        }
      })
    await frozen.page.locator('.de-bd').first().waitFor()
    expect(await lines()).toEqual({ down: 1, across: 1 })
    await frozen.page.locator('.de-grid').evaluate((el) => Object.assign(el, { scrollLeft: 30, scrollTop: 30 }))
    // (row 3 is above the view now: it has no header once that is drawn)
    await frozen.page.waitForFunction(() => !document.querySelector('[data-row="2"]'))
    expect(await lines()).toEqual({ down: 0, across: 0 })

    // no frozen rows: scrolled so that a row starts at the top of the view, its top border is inside it
    const v = await look(r(3, e('A3', 6)) + r(60, t('P60', 'far')))
    await v.page.locator('.de-bd').first().waitFor()
    await v.page.locator('.de-grid').evaluate((el) => (el.scrollTop = 40))
    await v.page.waitForFunction(() => document.querySelector('[data-row]')!.getAttribute('data-row') === '2')
    const top = await v.page.evaluate(() => Math.min(...[...document.querySelectorAll('.de-bd')].map((b) => b.getBoundingClientRect().top - b.closest('.de-region')!.getBoundingClientRect().top)))
    expect(top).toBe(0)
    expect(v.errors).toEqual([])
  })

  /**
   * What the grid says of its cells: those said to be selected, and what is wrong: an id twice, a cell with one that no
   * row or two rows own, an owned id that no element has or that is another row's, rows with cells out of column order.
   */
  const said = (v: Viewer) =>
    v.page.evaluate(() => {
      const wrong: string[] = []
      const cells = [...document.querySelectorAll<HTMLElement>('[role="gridcell"][id]')]
      const byId = new Map(cells.map((c) => [c.id, c]))
      if (byId.size !== cells.length) wrong.push('an id twice')
      const owned = new Map<string, number>()
      for (const row of document.querySelectorAll('[role="row"][aria-owns]')) {
        let last = 0
        for (const id of row.getAttribute('aria-owns')!.split(' ')) {
          const c = byId.get(id)
          owned.set(id, (owned.get(id) ?? 0) + 1)
          if (!c) wrong.push(`no element ${id}`)
          else if (c.getAttribute('aria-rowindex') !== row.getAttribute('aria-rowindex') || Number(c.getAttribute('aria-colindex')) <= last) wrong.push(`out of place ${id}`)
          else last = Number(c.getAttribute('aria-colindex'))
        }
      }
      for (const c of cells) if (owned.get(c.id) !== 1) wrong.push(`owned ${owned.get(c.id) ?? 0} times: ${c.id}`)
      const ref = (c: HTMLElement) => String.fromCharCode(63 + Number(c.getAttribute('aria-colindex'))) + (Number(c.getAttribute('aria-rowindex')) - 1)
      for (const c of cells) if (!c.hasAttribute('aria-selected')) wrong.push(`no aria-selected ${ref(c)}`)
      return { wrong, selected: cells.filter((c) => c.getAttribute('aria-selected') === 'true').map(ref).sort() }
    })

  test('rows own their painted cells and aria-selected follows the selection, with no cell drawn again for it, across frozen panes, a scroll and an edit (#373)', async () => {
    const grid = [3, 4, 5].map((n) => r(n, t(`A${n}`, `a${n}`), t(`B${n}`, `b${n}`), t(`C${n}`, `c${n}`))).join('')
    const v = await look(
      r(1, t('A1', 'title that runs from the frozen column over the others')) + grid + r(60, t('A60', 'a60'), t('P60', 'far')),
      ['B7:C8'],
      '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" state="frozen"/></sheetView></sheetViews>',
      true,
    )
    await v.clickCell('A3')
    await v.page.waitForFunction(() => document.querySelectorAll('[aria-selected="true"][role="gridcell"]').length === 1)
    expect(await said(v)).toEqual({ wrong: [], selected: ['A3'] })
    // what a move of the selection changes on the cells
    await v.page.evaluate(() => {
      const w = window as unknown as { __changed: string[] }
      w.__changed = []
      new MutationObserver((all) => {
        for (const m of all) {
          const cell = (m.target instanceof Element ? m.target : m.target.parentElement)!.closest('.de-cell')
          if (cell) w.__changed.push(m.type === 'attributes' ? m.attributeName! : m.type)
          else for (const n of [...m.addedNodes, ...m.removedNodes]) if (n instanceof Element && n.classList.contains('de-cell')) w.__changed.push('cell replaced')
        }
      }).observe(document.querySelector('.de-grid')!, { subtree: true, childList: true, attributes: true, characterData: true })
    })
    const changed = () => v.page.evaluate(() => (window as unknown as { __changed: string[] }).__changed.splice(0))
    await v.page.keyboard.press('ArrowRight')
    await v.page.locator('.de-fx[data-shown="B3"]').waitFor()
    expect(await said(v)).toEqual({ wrong: [], selected: ['B3'] })
    // the cell left and the cell entered
    expect(await changed()).toEqual(['aria-selected', 'aria-selected'])
    await v.page.keyboard.press('Shift+ArrowDown')
    await v.page.keyboard.press('Shift+ArrowRight')
    await v.page.waitForFunction(() => document.querySelectorAll('[aria-selected="true"][role="gridcell"]').length === 4)
    expect(await said(v)).toEqual({ wrong: [], selected: ['B3', 'B4', 'C3', 'C4'] })
    expect(await changed()).toEqual(['aria-selected', 'aria-selected', 'aria-selected'])

    // scrolled under the standing selection, and back: the cells painted then are said as those before
    await v.page.locator('.de-grid').evaluate((el) => (el.scrollTop = 70))
    await v.page.waitForFunction(() => !document.querySelector('[data-row="3"]'))
    expect(await said(v)).toEqual({ wrong: [], selected: [] })
    await v.page.locator('.de-grid').evaluate((el) => (el.scrollTop = 0))
    await v.page.waitForFunction(() => !!document.querySelector('[data-row="3"]'))
    expect(await said(v)).toEqual({ wrong: [], selected: ['B3', 'B4', 'C3', 'C4'] })

    // an edit draws the panes anew
    await v.typeCell('B5', 'edited')
    await v.page.waitForFunction(() => [...document.querySelectorAll('.de-cell')].some((c) => c.textContent === 'edited'))
    await v.page.locator('.de-fx[data-shown="B6"]').waitFor()
    expect(await said(v)).toEqual({ wrong: [], selected: [] })
    await v.page.keyboard.press('ArrowUp')
    await v.page.locator('.de-fx[data-shown="B5"]').waitFor()
    expect(await said(v)).toEqual({ wrong: [], selected: ['B5'] })
    expect(v.errors).toEqual([])
  })

  test('a selected cell that scrolls out and is painted only for its running text is not said to be selected (#373)', async () => {
    const v = await look([2, 3, 4].map((n) => r(n, t(`A${n}`, 'a text long enough to run over the cells beside it'))).join('') + r(10, t('P10', 'far')), undefined, undefined, true)
    await v.clickCell('A2')
    await v.page.keyboard.press('Shift+ArrowDown')
    await v.page.keyboard.press('Shift+ArrowDown')
    await v.page.waitForFunction(() => document.querySelectorAll('[aria-selected="true"][role="gridcell"]').length === 3)
    // column A leaves the view; its texts still run into it, painted by copies that are no cells of the grid
    await v.page.locator('.de-grid').evaluate((el) => (el.scrollLeft = 200))
    await v.page.waitForFunction(() => !document.querySelector('[role="gridcell"][id][aria-colindex="2"]'))
    await v.page.locator('.de-cell:not([id])').first().waitFor()
    expect(await v.page.evaluate(() => document.querySelectorAll('.de-cell:not([id])[aria-selected]').length)).toBe(0)
    expect((await said(v)).wrong).toEqual([])
    expect(v.errors).toEqual([])
  })

  test('a cell whose text runs over others is named by its own text, and those it runs over are not named by it (#373)', async () => {
    const long = 'A long title that runs over the cells beside it'
    const v = await look(r(1, t('A1', long), e('B1', 1), e('C1', 1)) + r(2, t('C2', 'Right aligned text that runs to the left', 3)))
    await v.clickCell('A3')
    const row = (n: number) => v.page.getByRole('grid').getByRole('rowheader', { name: String(n), exact: true }).locator('..')
    const names = async (n: number) => (await row(n).getAttribute('aria-owns'))!.split(' ').map((id) => v.page.evaluate((id) => document.getElementById(id)!.textContent, id))
    expect(await Promise.all(await names(1))).toEqual([long, '', ''])
    expect(await Promise.all(await names(2))).toEqual(['Right aligned text that runs to the left'])
    // as the browser computes it
    expect(await v.page.getByRole('gridcell', { name: long, exact: true }).count()).toBe(1)
    expect(await v.page.getByRole('gridcell', { name: /runs/ }).count()).toBe(2)
    expect(v.errors).toEqual([])
  })

  test('text from far left of the view is still there (#179)', async () => {
    const banner = 'This is a very long banner line '.repeat(8).trim()
    const v = await look(r(1, t('A1', banner)) + r(3, t('BH3', 'far')))
    await v.page.locator('.de-grid').evaluate((el) => (el.scrollLeft = 1100))
    // (column A is some 1100 px left of the view: A to J are gone, and more than 8 columns with them)
    await v.page.waitForFunction(() => Number(document.querySelector<HTMLElement>('.de-head-c')?.dataset.col) > 9)
    const shown = await v.page.evaluate(() => {
      const span = [...document.querySelectorAll('.de-cell > span')].find((x) => x.textContent!.startsWith('This is'))
      return span && span.getBoundingClientRect().right - document.querySelector('.de-grid')!.getBoundingClientRect().left
    })
    expect(shown).toBeGreaterThan(100)
    expect(v.errors).toEqual([])
  })

  test('one line for the edge two cells share; a merged cell has its right and bottom edges (#181, #193)', async () => {
    const all = (n: number) => r(n, e(`A${n}`, 5), e(`B${n}`, 5), e(`C${n}`, 5))
    const v = await look(all(1) + all(2) + r(4, t('A4', 'm', 6), e('B4', 7), e('C4', 8)) + r(5, e('A5', 9), e('B5', 10), e('C5', 11)), ['A4:C5'])
    await v.page.locator('.de-bd').first().waitFor()
    const lines = await v.page.evaluate(() => {
      const head = (s: string) => [...document.querySelectorAll('.de-head-c, .de-head-r')].find((h) => h.textContent === s)!.getBoundingClientRect()
      const o = { x: head('A').left, y: head('1').top }
      const boxes = [...document.querySelectorAll('.de-bd')].map((b) => b.getBoundingClientRect())
      const of = (b: DOMRect) => ({ x: Math.round(b.left - o.x), y: Math.round(b.top - o.y), w: Math.round(b.width), h: Math.round(b.height) })
      const cells = [...document.querySelectorAll<HTMLElement>('.de-cell')].flatMap((c) => ['Top', 'Right', 'Bottom', 'Left'].filter((s) => getComputedStyle(c)[`border${s}Width` as 'borderTopWidth'] !== '0px'))
      return { boxes: boxes.map(of), cells: cells.length, col: head('A').width, row: head('1').height }
    })
    // the cells draw none of their own
    expect(lines.cells).toBe(0)
    const w = lines.col
    const h = lines.row
    const down = lines.boxes.filter((b) => b.h > b.w && b.y < 2 * h)
    // four lines down the range of 3 × 2, each one px wide: none beside another
    expect(down.map((b) => [b.x, b.w])).toEqual([[0, 1], [w - 1, 1], [2 * w - 1, 1], [3 * w - 1, 1]])
    // the box about the merged cell: all four edges, 2 px
    const box = lines.boxes.filter((b) => b.y > 2 * h)
    expect(box.map((b) => (b.w > b.h ? `across ${b.y} ${b.h}` : `down ${b.x} ${b.w}`)).sort()).toEqual([`across ${3 * h - 1} 2`, `across ${5 * h - 1} 2`, 'down 0 2', `down ${3 * w - 1} 2`].sort())
    expect(v.errors).toEqual([])
  })
})

describe('xlsx commands on a filtered list (#355)', () => {
  // rows 3, 5 and 6 are filtered out
  const GRID = [['Fruit', 'Color', 'Qty'], ['Apple', 'Red', 3], ['Banana', 'Yellow', 12], ['Cherry', 'Red', 40], ['Lemon', 'Yellow', 5], ['Lime', 'Green', 7], ['Plum', 'Red', 2]]
  const RED = '<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="Red"/></filters></filterColumn></autoFilter>'
  const filtered = async (grid: (string | number | null)[][] = GRID, tail = RED, params: Parameters<typeof viewer>[0] = {}) => {
    const xml = rows(grid).replace(/<row r="([356])"/g, '<row r="$1" hidden="1"')
    const blob = await book({ sheets: [{ name: 'S', rows: xml, tail }] })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'list.xlsx', editable: true, onSave: true, ...params })
    await v.page.locator('.de-ebar').waitFor()
    await v.waitShown('A7', 'Plum')
    return v
  }
  /** the saved cells of a column in the rows 2 to 7 */
  const column = async (v: Viewer, c: string) => {
    const s = await saved(v)
    return [2, 3, 4, 5, 6, 7].map((r) => s.cell(`${c}${r}`) ?? '')
  }
  const settle = (v: Viewer) => v.page.waitForTimeout(400)

  test('Ctrl+Enter, one value pasted and a block pasted go to the rows shown', async () => {
    const v = await filtered()
    await v.selectRange('D2', 'D7')
    await v.page.keyboard.type('9')
    await v.page.keyboard.press('ControlOrMeta+Enter')
    await settle(v)
    expect(await column(v, 'D')).toEqual(['9', '', '9', '', '', '9'])
    await v.selectRange('E2', 'E7')
    await pasteEvent(v, { 'text/plain': 'Z' })
    await settle(v)
    expect(await column(v, 'E')).toEqual(['Z', '', 'Z', '', '', 'Z'])
    await v.clickCell('C2')
    await pasteEvent(v, { 'text/plain': '1\n2\n3' })
    await settle(v)
    expect(await column(v, 'C')).toEqual(['1', '12', '2', '5', '7', '3'])
    expect(v.errors).toEqual([])
  })

  test('a text pasted across a hidden row is written at once: a save, an undo or a Delete in the same task comes after it', async () => {
    /** the paste, and the key before anything answers */
    const pasteThen = (v: Viewer, key: string, mod = true) =>
      v.page.evaluate(
        ([k, m]) => {
          const dt = new DataTransfer()
          dt.setData('text/plain', '7\n8')
          const at = document.activeElement ?? document.body
          at.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
          at.dispatchEvent(new KeyboardEvent('keydown', { key: k as string, ctrlKey: m as boolean, metaKey: m as boolean, bubbles: true, cancelable: true }))
        },
        [key, mod] as const,
      )
    const v = await filtered()
    await v.clickCell('C2')
    const n = (await v.events('save')).length
    await pasteThen(v, 's')
    const e = await v.waitEvent('save', n + 1)
    const file = await xlsxSheet(fromB64(e.b64 as string))
    expect([file.cell('C2'), file.cell('C3'), file.cell('C4')]).toEqual(['7', '12', '8'])
    await v.page.keyboard.press('ControlOrMeta+z')
    await settle(v)
    await v.clickCell('C2')
    await pasteThen(v, 'z')
    await settle(v)
    expect(await column(v, 'C')).toEqual(['3', '12', '40', '5', '7', '2'])
    await v.clickCell('C2')
    await pasteThen(v, 'Delete', false)
    await settle(v)
    expect(await column(v, 'C')).toEqual(['', '12', '8', '5', '7', '2'])
    expect(v.errors).toEqual([])
  })

  test('copy takes the rows shown, a paste of it goes to the rows shown, and Undo takes it back', async () => {
    const v = await filtered()
    await v.selectRange('A2', 'A4')
    await v.page.keyboard.press('ControlOrMeta+c')
    await settle(v)
    await v.clickCell('D4')
    await v.page.keyboard.press('ControlOrMeta+v')
    await settle(v)
    expect(await column(v, 'D')).toEqual(['', '', 'Apple', '', '', 'Cherry'])
    // one copied block fills a selection that holds a whole number of them, counted in the rows shown
    await v.clickCell('A2')
    await v.page.keyboard.press('ControlOrMeta+c')
    await settle(v)
    await v.selectRange('E2', 'E7')
    await v.page.keyboard.press('ControlOrMeta+v')
    await settle(v)
    expect(await column(v, 'E')).toEqual(['Apple', '', 'Apple', '', '', 'Apple'])
    await v.page.keyboard.press('ControlOrMeta+z')
    await settle(v)
    expect(await column(v, 'E')).toEqual(['', '', '', '', '', ''])
    expect(v.errors).toEqual([])
  })

  test('the fill handle over several rows repeats them over the rows shown', async () => {
    const v = await filtered()
    await v.selectRange('A2', 'A4')
    const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
    const to = await v.cellPoint('A7')
    await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps: 5 })
    await v.page.mouse.up()
    await settle(v)
    expect(await column(v, 'A')).toEqual(['Apple', 'Banana', 'Cherry', 'Lemon', 'Lime', 'Apple'])
    expect(v.errors).toEqual([])
  })

  test('AutoSum across a row of the list, or beside it, stays a SUM', async () => {
    const v = await filtered([...GRID.slice(0, 3).map((r, i) => (i ? [...r, null, 1] : r)), ...GRID.slice(3)])
    // (B2 is text: E2 alone is summed, to the left of F2)
    await v.clickCell('F2')
    await v.page.keyboard.press('Alt+Equal')
    await settle(v)
    expect(await v.formula('F2')).toBe('=SUM(E2:E2)')
    await v.clickCell('D2')
    await v.page.keyboard.press('Alt+Equal')
    await settle(v)
    expect(await v.formula('D2')).toBe('=SUM(C2:C2)')
    expect(v.errors).toEqual([])
  })

  test('a filter with no criterion over rows hidden by hand: AutoSum leaves them out, as fill does', async () => {
    const v = await filtered(GRID, '<autoFilter ref="A1:C7"/>')
    await v.clickCell('C8')
    await v.page.keyboard.press('Alt+Equal')
    await settle(v)
    expect(await v.formula('C8')).toBe('=SUBTOTAL(9,C2:C7)')
    expect(await v.shown('C8')).toBe('45')
  })

  test('what cannot go around the hidden rows is refused in the language of the viewer', async () => {
    const v = await filtered([...GRID, ['total', null, 999]], RED, { texts: 'de', onSave: false })
    // a text of four lines would go on to the total
    await v.clickCell('C2')
    await pasteEvent(v, { 'text/plain': '1\n2\n3\n4' })
    await v.page.locator('.de-toast').filter({ hasText: 'Zellen unter der Liste' }).waitFor()
    await settle(v)
    expect([await v.shown('C2'), await v.shown('C8')]).toEqual(['3', '999'])
    await v.selectRange('A2', 'A4')
    const at = await v.cellPoint('A2')
    await v.page.mouse.click(at.x, at.y, { button: 'right' })
    await v.page.getByRole('menuitem', { name: 'Zellen verbinden' }).click()
    await v.page.locator('.de-toast').filter({ hasText: 'beim Verbinden verloren' }).waitFor()
  })

  test('AutoSum under a filtered list is a SUBTOTAL of the rows shown', async () => {
    const v = await filtered()
    await v.clickCell('C8')
    await v.page.keyboard.press('Alt+Equal')
    await settle(v)
    expect(await v.formula('C8')).toBe('=SUBTOTAL(9,C2:C7)')
    expect(await v.shown('C8')).toBe('45')
    expect(v.errors).toEqual([])
  })

  test('a filtered table: values go to the rows shown, AutoSum is a SUBTOTAL, Delete rows leaves the hidden ones', async () => {
    const xml = rows(GRID).replace(/<row r="([356])"/g, '<row r="$1" hidden="1"')
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const blob = await book({
      sheets: [{ name: 'S', rows: xml, tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
      types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
        'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="List" displayName="List" ref="A1:C7"><autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="Red"/></filters></filterColumn></autoFilter><tableColumns count="3"><tableColumn id="1" name="Fruit"/><tableColumn id="2" name="Color"/><tableColumn id="3" name="Qty"/></tableColumns></table>`,
      },
    })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'table.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.waitShown('A7', 'Plum')
    await v.clickCell('C8')
    await v.page.keyboard.press('Alt+Equal')
    await settle(v)
    expect(await v.formula('C8')).toBe('=SUBTOTAL(9,C2:C7)')
    expect(await v.shown('C8')).toBe('45')
    await v.selectRange('D2', 'D7')
    await pasteEvent(v, { 'text/plain': 'Z' })
    await settle(v)
    expect(await column(v, 'D')).toEqual(['Z', '', 'Z', '', '', 'Z'])
    await v.selectRange('A2', 'A4')
    await v.pick('Insert, delete or hide rows & columns', /Delete row/)
    await settle(v)
    // (rows 2 and 4 went; row 3, filtered out, stayed)
    const s = await saved(v)
    expect([2, 3, 4, 5].map((r) => s.cell(`A${r}`))).toEqual(['Banana', 'Lemon', 'Lime', 'Plum'])
    expect(v.errors).toEqual([])
  })
})

describe('xlsx pointer positions', () => {
  test('pointer positions inside a scaled and transformed container', async () => {
    const v = await open()
    const setRoot = (style: Record<string, string>) =>
      v.page.evaluate((style) => Object.assign(document.querySelector<HTMLElement>('.de-root')!.style, style), style)

    // scaled to .8 from its top-left corner: the pointer is on screen, the grid's pixels are not
    await setRoot({ transformOrigin: '0 0', transform: 'scale(0.8)' })
    for (const ref of ['A2', 'B10', 'B25']) {
      await v.clickCell(ref)
      expect(await v.page.locator('.de-fx-ref').innerText()).toBe(ref)
    }
    const b8 = await v.shown('B8')
    await v.typeCell('B10', 'scaled')
    expect(await v.shown('B10')).toBe('scaled')
    expect(await v.shown('B8')).toBe(b8)

    // a centred dialog (translate(-50%, -50%)): a menu opened at the pointer stays at the pointer, inside the window
    // (a window tall enough for the menu below a cell: it would open upwards otherwise)
    await v.page.setViewportSize({ width: 1280, height: 1900 })
    await setRoot({ position: 'fixed', left: '50%', top: '50%', width: '900px', height: '600px', transform: 'translate(-50%, -50%)', transformOrigin: '' })
    await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-root')!.getBoundingClientRect().width === 900)
    const box = (await v.page.locator('.de-root').boundingBox())!
    const at = { x: box.x + 200, y: box.y + 300 }
    await v.page.mouse.click(at.x, at.y, { button: 'right' })
    const menu = v.page.locator('.de-ctx').first()
    await menu.waitFor()
    const m = (await menu.boundingBox())!
    expect(Math.abs(m.x - at.x)).toBeLessThan(1.5)
    expect(Math.abs(m.y - at.y)).toBeLessThan(1.5)
    const view = v.page.viewportSize()!
    expect(m.x + m.width).toBeLessThanOrEqual(view.width)
    expect(m.y + m.height).toBeLessThanOrEqual(view.height)
    expect(v.errors).toEqual([])
  })
})
