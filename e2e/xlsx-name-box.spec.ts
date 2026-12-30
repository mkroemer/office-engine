/** #420: the Name box is typed into, the input message of a cell, a spilled cell shows its formula and the cells it fills */
import { expect, test } from 'bun:test'
import { notesBook } from '../test/notes-builder'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Params, type Viewer } from './harness'

useBrowser()

const file = async () =>
  book({
    sheets: [
      {
        name: 'Data',
        rows: rows([[3, 2], [1, 4], [2, 6]]),
        tail:
          '<mergeCells count="1"><mergeCell ref="F2:G3"/></mergeCells>' +
          '<dataValidations count="2"><dataValidation type="whole" showInputMessage="1" promptTitle="Qty" prompt="Enter 1-10" sqref="E5"><formula1>1</formula1><formula2>10</formula2></dataValidation>' +
          '<dataValidation type="list" showInputMessage="1" showErrorMessage="1" prompt="One of two" sqref="E6"><formula1>"a,b"</formula1></dataValidation></dataValidations>',
      },
      { name: 'Second', rows: rows([[1]]) },
      { name: 'Kept', rows: rows([[1]]), state: 'hidden' },
    ],
    names: '<definedName name="Rate">Data!$B$1</definedName><definedName name="Title">Data!$F$2</definedName><definedName name="Far">Second!$C$300:$D$310</definedName><definedName name="Away">Kept!$A$1</definedName>',
  })
const open = async (params: Params = {}, viewport = { width: 1100, height: 600 }) =>
  viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await (await file()).arrayBuffer()).toString('base64')}`, type: 'xlsx', editable: true, ...params }, { viewport })
const box = (v: Viewer) => v.page.locator('.de-fx-ref input')
const says = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-fx-ref')?.textContent === t, text, { timeout: 5000 })
const go = async (v: Viewer, text: string) => {
  await box(v).click()
  await v.page.keyboard.type(text)
  await v.page.keyboard.press('Enter')
}
const tab = (v: Viewer) => v.page.locator('.de-tab[role=tab][aria-selected=true]').innerText()
const card = (v: Viewer) => v.page.locator('.de-prompt-card')
/** the cell shows what was typed: it is entered in the worker, a moment after the key */
const shows = async (v: Viewer, ref: string, text: string) => {
  for (let i = 0; i < 50 && (await v.shown(ref)) !== text; i++) await v.page.waitForTimeout(50)
  expect([ref, await v.shown(ref)]).toEqual([ref, text])
}
/** where it is once it stands still: the card of the cell before goes, and that of this one is placed, a moment after the key */
const still = async (l: ReturnType<typeof card>) => {
  let was = ''
  for (let i = 0; i < 50; i++) {
    const b = await l.boundingBox()
    if (b && JSON.stringify(b) === was) return b
    was = JSON.stringify(b)
    await l.page().waitForTimeout(50)
  }
  throw new Error(`not still: ${was}`)
}

test('an address, a range and a name typed in the Name box are gone to; the keys are the grid’s again', async () => {
  const v = await open()
  await go(v, 'd120')
  await says(v, 'D120')
  await v.page.keyboard.type('here')
  await v.page.keyboard.press('Enter')
  await says(v, 'D121')
  await shows(v, 'D120', 'here')
  await go(v, 'b3:a1')
  await says(v, 'A1:B3')
  await go(v, 'rate')
  await says(v, 'Rate')
  // on another sheet, a block
  await go(v, 'Far')
  await says(v, 'Far')
  expect(await tab(v)).toBe('Second')
  await v.page.keyboard.press('ArrowDown')
  await says(v, 'C301')
  await go(v, 'Data!C:C')
  await says(v, 'C1:C120')
  expect(await tab(v)).toBe('Data')
  // past the end of the sheet as it is drawn: in view all the same
  await go(v, 'AB5000')
  await says(v, 'AB5000')
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-head-r')].some((h) => h.textContent === '5000'))
  await go(v, 'C1:C120')
  await says(v, 'C1:C120')
  expect(await v.page.locator('.de-fx-ref input').inputValue()).toBe('C1:C120')
  expect(v.errors).toEqual([])
})

test('a name shows for its cells, a merged cell too; one that is none is said and stays to be put right; Escape lets it go', async () => {
  const v = await open()
  await v.clickCell('B1')
  await says(v, 'Rate')
  await v.clickCell('F2')
  await says(v, 'Title')
  await v.clickCell('A2')
  await says(v, 'A2')
  await go(v, 'Nope')
  expect(await v.toast()).toBe('No cells are called “Nope”.')
  expect(await box(v).inputValue()).toBe('Nope')
  // (a hidden sheet is not gone to)
  await v.page.keyboard.type('Away')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => document.querySelector('.de-toast')?.textContent?.includes('Away'))
  await v.page.keyboard.press('Escape')
  expect(await box(v).inputValue()).toBe('A2')
  await v.page.keyboard.press('ArrowRight')
  await says(v, 'B2')
  // left without Enter: nothing is gone to
  await box(v).click()
  await v.page.keyboard.type('C9')
  await v.clickCell('A3')
  await says(v, 'A3')
  expect(v.errors).toEqual([])
})

/** what has the keyboard */
const focused = (v: Viewer) =>
  v.page.evaluate(() => {
    const a = document.activeElement!
    return a.matches('.de-fx-ref input') ? 'name box' : a.matches('.de-fx-input') ? 'bar' : a.matches('.de-cell-sink') ? 'grid' : a.matches('.de-cell-edit') ? 'cell' : a.getAttribute('aria-label') || a.id || a.tagName
  })

test('the Name box is clicked while a cell is typed in: that is entered, and what is typed next is the Name box’s', async () => {
  const v = await open()
  await v.clickCell('A8')
  await v.page.keyboard.type('kept')
  await go(v, 'B9')
  await says(v, 'B9')
  await shows(v, 'A8', 'kept')
  // in the formula bar
  await v.page.locator('.de-fx-input').click()
  await v.page.keyboard.type('bar')
  await go(v, 'B10')
  await says(v, 'B10')
  await shows(v, 'B9', 'bar')
  // a formula half typed, with its bracket open
  await v.page.keyboard.type('=SUM(A1:A3')
  await go(v, 'A9')
  await says(v, 'A9')
  await v.waitShown('B10', '6')
  // a formula that points at another sheet: that one is left again, the Name box is typed into on the way
  await v.page.keyboard.type('=')
  await v.page.locator('.de-tab[role=tab]', { hasText: 'Second' }).click()
  await v.clickCell('A1')
  await v.page.waitForFunction(() => (document.querySelector('.de-fx-input') as HTMLTextAreaElement).value === '=Second!A1')
  await box(v).click()
  await v.page.waitForFunction(() => document.activeElement?.matches('.de-fx-ref input'))
  expect(await tab(v)).toBe('Data')
  await v.page.keyboard.type('Far')
  await v.page.keyboard.press('Enter')
  await says(v, 'Far')
  expect(await tab(v)).toBe('Second')
  await go(v, 'Data!A9')
  await says(v, 'A9')
  expect(await v.shown('A9')).toBe('1')
  // Tab goes back to the cells
  await box(v).click()
  await v.page.keyboard.press('Tab')
  expect(await focused(v)).toBe('grid')
  expect(v.errors).toEqual([])
})

test('a cell typed in is left for another field: the keyboard stays there', async () => {
  const v = await open()
  await v.page.evaluate(() => {
    const el = document.createElement('input')
    el.id = 'outside'
    el.style.cssText = 'position:fixed;right:0;bottom:0;z-index:99'
    document.body.append(el)
  })
  const outside = v.page.locator('#outside')
  await v.clickCell('A8')
  await v.page.keyboard.type('one')
  await outside.click()
  await v.page.keyboard.type('page')
  expect(await outside.inputValue()).toBe('page')
  await shows(v, 'A8', 'one')
  await v.clickCell('A9')
  await v.page.keyboard.type('two')
  const size = v.page.locator('input[aria-label="Font size"]')
  await size.click()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.type('20')
  await v.page.keyboard.press('Enter')
  await shows(v, 'A9', 'two')
  // while a cell of another sheet is pointed at, the font size goes with that sheet: the keys are the grid's
  await v.clickCell('A10')
  await v.page.keyboard.type('=')
  await v.page.locator('.de-tab[role=tab]').nth(1).click()
  await v.clickCell('A1')
  await v.page.waitForFunction(() => /!A1$/.test(document.querySelector<HTMLTextAreaElement>('.de-fx-input')!.value ?? ''))
  await size.click()
  await v.page.waitForFunction(() => document.querySelector('.de-tab[role=tab]')!.getAttribute('aria-selected') === 'true')
  await v.page.waitForTimeout(200)
  expect(await v.page.evaluate(() => !!document.activeElement?.matches('.de-cell-sink'))).toBe(true)
  // a field of the page stays, and has the keyboard
  await v.clickCell('A11')
  await v.page.keyboard.type('=')
  await v.page.locator('.de-tab[role=tab]').nth(1).click()
  await v.clickCell('A1')
  await v.page.waitForFunction(() => /!A1$/.test(document.querySelector<HTMLTextAreaElement>('.de-fx-input')!.value ?? ''))
  await outside.click()
  await v.page.waitForFunction(() => document.querySelector('.de-tab[role=tab]')!.getAttribute('aria-selected') === 'true')
  await v.page.waitForTimeout(200)
  await v.page.keyboard.type('!')
  expect(await outside.inputValue()).toBe('page!')
  expect(v.errors).toEqual([])
})

test('a value the cell does not take: it is open again, with the keyboard, or without it when a field of the page has that', async () => {
  const v = await open({ onSave: true, controller: true })
  await v.page.evaluate(() => {
    const el = document.createElement('input')
    el.id = 'outside'
    el.style.cssText = 'position:fixed;right:0;bottom:0;z-index:99'
    document.body.append(el)
  })
  const editor = v.page.locator('textarea.de-cell-edit')
  await v.clickCell('E6')
  await v.page.keyboard.type('zz')
  await box(v).click()
  await editor.waitFor()
  await v.page.waitForFunction(() => document.activeElement?.matches('.de-cell-edit'))
  expect(await editor.inputValue()).toBe('zz')
  // the button held, and the mouse moved a little: the caret is behind what was typed all the same
  const at = (await box(v).boundingBox())!
  await v.page.mouse.move(at.x + 20, at.y + at.height / 2)
  await v.page.keyboard.type('z')
  await v.page.mouse.down()
  await v.page.waitForFunction(() => document.activeElement?.matches('.de-cell-edit'))
  await v.page.waitForTimeout(300)
  await v.page.mouse.move(at.x + 21, at.y + at.height / 2)
  await v.page.mouse.up()
  await v.page.waitForTimeout(100)
  await v.page.keyboard.type('!')
  expect(await editor.inputValue()).toBe('zzz!')
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.type('yy')
  await v.page.locator('#outside').click()
  await editor.waitFor()
  await v.page.waitForTimeout(100)
  expect(await focused(v)).toBe('outside')
  await v.page.keyboard.type('page')
  expect(await v.page.locator('#outside').inputValue()).toBe('page')
  // the cell is clicked again, and put right
  await editor.click()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.type('a')
  await v.page.keyboard.press('Enter')
  await v.waitShown('E6', 'a')
  // the host saves while such a cell is open and the page's field is typed in: the keyboard stays there
  await v.clickCell('E6')
  await v.page.keyboard.type('xx')
  await v.page.locator('#outside').click()
  await editor.waitFor()
  await v.page.waitForTimeout(100)
  expect(await focused(v)).toBe('outside')
  await v.page.evaluate(() => (window as unknown as { __ctl: { save(): Promise<unknown> } }).__ctl.save())
  await editor.waitFor({ state: 'detached' })
  await v.page.waitForTimeout(100)
  expect(await focused(v)).toBe('outside')
})

test('in a sheet that is only read the Name box goes places too', async () => {
  const v = await open({ editable: false })
  await go(v, 'Rate')
  await says(v, 'Rate')
  await v.page.keyboard.press('ArrowDown')
  await says(v, 'B2')
})

test('the input message of a cell shows while it is selected and typed in, not over its list, and goes with Escape', async () => {
  const v = await open()
  await v.clickCell('E5')
  await card(v).waitFor()
  expect(await card(v).innerText()).toBe('Qty\nEnter 1-10')
  const sink = v.page.locator('.de-cell-sink')
  expect(await sink.evaluate((el) => el.getRootNode() instanceof Document && document.getElementById(el.getAttribute('aria-describedby')!)?.textContent)).toBe('QtyEnter 1-10')
  // typed in: the message is under the editor
  await v.page.keyboard.type('5')
  await card(v).waitFor()
  const [e, c] = [await v.page.locator('.de-cell-edit').first().boundingBox(), await card(v).boundingBox()]
  expect(c!.y).toBeGreaterThanOrEqual(e!.y + e!.height)
  await v.page.keyboard.press('Enter')
  // the next cell has a list, and its own message
  await v.page.waitForFunction(() => document.querySelector('.de-prompt-card')?.textContent === 'One of two')
  await v.page.keyboard.press('Alt+ArrowDown')
  await v.page.locator('.de-listcard-item').first().waitFor()
  expect(await card(v).count()).toBe(0)
  await v.page.keyboard.press('Escape')
  await v.clickCell('E5')
  await card(v).waitFor()
  await v.page.keyboard.press('Escape')
  await card(v).waitFor({ state: 'detached' })
  await v.clickCell('A1')
  await v.page.waitForTimeout(200)
  expect(await card(v).count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a cell a formula spills into shows that formula, greyed, and a frame round all it fills', async () => {
  const v = await open()
  await v.typeCell('C1', '=SORT(A1:A3)')
  await v.waitShown('C3', '3')
  const bar = v.page.locator('.de-fx-input')
  expect(await v.formula('C2')).toBe('=SORT(A1:A3)')
  expect(await bar.getAttribute('class')).toContain('de-fx-ghost')
  const [f, a, b] = [await v.page.locator('.de-filled').boundingBox(), await v.cellPoint('C1'), await v.cellPoint('C3')]
  expect(f!.y < a.y && f!.y + f!.height > b.y && f!.x < a.x && f!.x + f!.width > a.x).toBe(true)
  // the formula's own cell: the frame, and the bar as ever
  expect(await v.formula('C1')).toBe('=SORT(A1:A3)')
  expect(await bar.getAttribute('class')).not.toContain('de-fx-ghost')
  expect(await v.page.locator('.de-filled').count()).toBe(1)
  // F2 in a filled cell edits what it holds; left as it was, nothing is written
  await v.clickCell('C2')
  await v.page.keyboard.press('F2')
  await v.page.waitForFunction(() => (document.activeElement as HTMLTextAreaElement | null)?.value === '2')
  await v.page.keyboard.press('Enter')
  expect(await v.shown('C2')).toBe('2')
  expect(await v.formula('A2')).toBe('1')
  expect(await v.page.locator('.de-filled').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a cell with a note and an input message: one stands under the other, also at the edges; Escape takes the note, then the message', async () => {
  const refs = ['B2', 'B12', 'G2', 'G12', 'A1']
  const rule = (ref: string, text: string) => `<dataValidation type="whole" showInputMessage="1" promptTitle="Qty" prompt="${text}" sqref="${ref}"><formula1>1</formula1><formula2>10</formula2></dataValidation>`
  const src = await notesBook(
    refs.map((ref) => ({ ref, author: 'Ann', text: `Ann:\nThe note of ${ref}, which goes on for more than one line of the card` })),
    { rows: Array.from({ length: 40 }, (_, i) => [i + 1]), tail: `<dataValidations count="${refs.length}">${refs.map((ref) => rule(ref, `Enter 1-10 in ${ref}`)).join('')}</dataValidations>` },
  )
  const url = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await src.arrayBuffer()).toString('base64')}`
  for (const [width, height, cells] of [[640, 420, refs], [340, 480, ['B2', 'A1']]] as const) {
    const v = await viewer({ src: url, type: 'xlsx', editable: true }, { viewport: { width, height } })
    const note = v.page.locator('.de-note-card')
    for (const ref of cells) {
      await go(v, ref)
      await v.page.waitForFunction((t) => document.querySelector('.de-note-card')?.textContent?.includes(t), `note of ${ref},`)
      const [n, c, g] = [await still(note), await still(card(v)), (await v.page.locator('.de-grid').boundingBox())!]
      const apart = n.y + n.height <= c.y || c.y + c.height <= n.y || n.x + n.width <= c.x || c.x + c.width <= n.x
      const seen = [n, c].every((b) => b.x >= g.x - 1 && b.y >= g.y - 1 && b.x + b.width <= g.x + g.width + 1 && b.y + b.height <= g.y + g.height + 1 && b.height > 30)
      expect({ width, ref, apart, seen }).toEqual({ width, ref, apart: true, seen: true })
      const said = await v.page.locator('.de-cell-sink').evaluate((el) => el.getAttribute('aria-describedby')!.split(' ').map((id) => document.getElementById(id)!.textContent).join(' | '))
      expect(said).toContain(`The note of ${ref}`)
      expect(said).toContain(`Enter 1-10 in ${ref}`)
      await v.page.keyboard.press('Escape')
      await note.waitFor({ state: 'detached' })
      expect(await card(v).innerText()).toBe(`Qty\nEnter 1-10 in ${ref}`)
      await v.page.keyboard.press('Escape')
      await card(v).waitFor({ state: 'detached' })
    }
    expect(v.errors).toEqual([])
  }
})

test('the note and the message stand beside their cell in a sheet from the right, and are as large as ever in a zoomed one', async () => {
  for (const view of ['rightToLeft="1"', 'rightToLeft="1" zoomScale="200"', 'zoomScale="200"', 'zoomScale="60"']) {
    const src = await notesBook([{ ref: 'B2', author: 'Ann', text: 'Ann:\nThe note' }], {
      rows: Array.from({ length: 40 }, (_, i) => [i + 1]),
      head: `<sheetViews><sheetView workbookViewId="0" ${view}/></sheetViews>`,
      tail: `<dataValidations count="2">${['B2', 'B4'].map((ref) => `<dataValidation type="whole" showInputMessage="1" prompt="Enter 1-10" sqref="${ref}"><formula1>1</formula1><formula2>10</formula2></dataValidation>`).join('')}</dataValidations>`,
    })
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await src.arrayBuffer()).toString('base64')}`, type: 'xlsx', editable: true }, { viewport: { width: 900, height: 600 } })
    const at = async (selector: string) => {
      const l = v.page.locator(selector)
      const b = await still(l)
      return { ...b, scale: b.width / (await l.evaluate((el) => (el as HTMLElement).offsetWidth)) }
    }
    const g = (await v.page.locator('.de-grid').boundingBox())!
    const seen = (b: { x: number; y: number; width: number; height: number }) => b.x >= g.x - 1 && b.y >= g.y - 1 && b.x + b.width <= g.x + g.width + 1 && b.y + b.height <= g.y + g.height + 1
    await go(v, 'B2')
    const [note, cell] = [await at('.de-card-stack'), await at('.de-sel')]
    // (past the cell, the way the columns run)
    const gap = view.startsWith('right') ? cell.x - note.x - note.width : note.x - cell.x - cell.width
    expect([view, seen(note), gap > 0 && gap < 20]).toEqual([view, true, true])
    // (`offsetWidth` is a whole number)
    expect(Math.abs(note.scale - 1)).toBeLessThan(0.02)
    await go(v, 'B4')
    await v.page.locator('.de-card-stack').waitFor({ state: 'detached' })
    const [message, under] = [await at('.de-prompt-card'), await at('.de-sel')]
    const over = Math.min(message.x + message.width, under.x + under.width) - Math.max(message.x, under.x)
    expect([view, seen(message), over > 20]).toEqual([view, true, true])
    expect(Math.abs(message.scale - 1)).toBeLessThan(0.02)
    expect(v.errors).toEqual([])
  }
})

test('a note that is always shown on the sheet is not covered by the message of its cell', async () => {
  const src = await notesBook(
    ['B3', 'B14'].map((ref, i) => ({ ref, author: 'Ann', text: `Shown ${ref}`, visible: '<x:Visible/>', anchor: i ? '2, 15, 12, 2, 4, 15, 16, 4' : '2, 15, 1, 2, 4, 15, 5, 4' })),
    { rows: Array.from({ length: 40 }, (_, i) => [i + 1]), tail: '<dataValidations count="1"><dataValidation type="whole" showInputMessage="1" prompt="A number of the boxes that are in the store, from 1 to 10" sqref="B3 B14"><formula1>1</formula1><formula2>10</formula2></dataValidation></dataValidations>' },
  )
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await src.arrayBuffer()).toString('base64')}`, type: 'xlsx', editable: true }, { viewport: { width: 700, height: 470 } })
  for (const ref of ['B3', 'B14']) {
    await go(v, ref)
    await says(v, ref)
    const n = await still(v.page.locator('.de-note', { hasText: `Shown ${ref}` }))
    const c = await still(card(v))
    expect({ ref, apart: n.y + n.height <= c.y || c.y + c.height <= n.y || n.x + n.width <= c.x || c.x + c.width <= n.x }).toEqual({ ref, apart: true })
    const g = (await v.page.locator('.de-grid').boundingBox())!
    expect(c.y >= g.y && c.y + c.height <= g.y + g.height + 1).toBe(true)
  }
  expect(v.errors).toEqual([])
})
