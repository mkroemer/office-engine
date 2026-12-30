/** Enter, Tab, Backspace, Ctrl/⌘+D and Ctrl/⌘+R on a selection */
import { describe, expect, test } from 'bun:test'
import { book, rows, type SheetSpec } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const serve = async (sheets: SheetSpec[], editable = true) => {
  const b64 = Buffer.from(await (await book({ sheets })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'keys.xlsx', editable, onSave: true })
}
const sheet = (grid: Parameters<typeof rows>[0], tail = '', name = 'Sheet1'): SheetSpec => ({ name, rows: rows(grid), tail })
const ref = (v: Viewer) => v.page.locator('.de-fx-ref').innerText()
/** the active cell, once the formula bar shows what it holds */
const active = async (v: Viewer, cell: string) => {
  await v.page.waitForFunction((r) => document.querySelector<HTMLElement>('.de-fx')?.dataset.shown === r, cell, { timeout: 10_000 }).catch(() => {})
  expect(await v.page.locator('.de-fx').getAttribute('data-shown')).toBe(cell)
}
const keys = async (v: Viewer, ...list: string[]) => {
  for (const k of list) await v.page.keyboard.press(k)
}
const grid = async (v: Viewer, cells: string[]) => {
  const s = await xlsxSheet((await v.save()).bytes)
  return cells.map((c) => s.cell(c)).join('|')
}

describe('Enter and Tab in a selected block (#203)', () => {
  test('values typed go down its columns or along its rows, and it stays selected', async () => {
    const v = await serve([sheet([[1, null, null, null, null], [2], [3, null, null, 'kept']])])
    await v.selectRange('D1', 'E2')
    for (const x of ['1', '2', '3', '4']) await keys(v, x, 'Enter')
    expect(await ref(v)).toBe('D1:E2')
    await active(v, 'D1')
    expect(await grid(v, ['D1', 'D2', 'E1', 'E2', 'D3'])).toBe('1|2|3|4|kept')
    for (const x of ['5', '6', '7', '8']) await keys(v, x, 'Tab')
    await active(v, 'D1')
    expect(await grid(v, ['D1', 'E1', 'D2', 'E2', 'D3', 'F1'])).toBe('5|6|7|8|kept|')
    // back, without typing
    await keys(v, 'Shift+Enter')
    await active(v, 'E2')
    await keys(v, 'Shift+Tab')
    await active(v, 'D2')
    // an edit begun with F2, and one left by Escape, go on in the block too
    await keys(v, 'F2', '9', 'Enter')
    await active(v, 'E1')
    await keys(v, 'x', 'Escape', 'Enter')
    await active(v, 'E2')
    expect(await ref(v)).toBe('D1:E2')
    expect(await grid(v, ['D2', 'E1', 'E2'])).toBe('79|6|8')
    // Shift and an arrow select from the active cell on, as a click does; an arrow leaves the block
    await keys(v, 'Shift+ArrowDown')
    expect(await ref(v)).toBe('E2:E3')
    await keys(v, 'ArrowDown')
    expect(await ref(v)).toBe('E3')
    expect(v.errors).toEqual([])
  })

  test('hidden rows are passed over, a merged cell counts once, a whole column goes on below what is filled', async () => {
    const v = await serve([
      { name: 'Sheet1', rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row><row r="4"><c r="A4"><v>4</v></c></row>', tail: '<mergeCells count="1"><mergeCell ref="B3:B4"/></mergeCells>' },
    ])
    await v.selectRange('A1', 'B4')
    for (const c of ['A3', 'A4', 'B1', 'B3', 'A1']) {
      await keys(v, 'Enter')
      await active(v, c)
    }
    // the header of A: 4 rows filled, the fifth value goes under them, not over the first
    const p = await v.cellPoint('A1')
    await v.page.mouse.click(p.x, p.y - 22)
    for (const x of ['11', '13', '14', '15', '16']) await v.page.keyboard.type(x).then(() => keys(v, 'Enter'))
    await active(v, 'A7')
    expect(await grid(v, ['A1', 'A2', 'A3', 'A4', 'A5', 'A6'])).toBe('11|2|13|14|15|16')
    expect(v.errors).toEqual([])
  })

  test('a value the list of a cell refuses comes back in its cell, the block still selected', async () => {
    const v = await serve([sheet([['a', 'b'], ['c', 'd']], '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="B2"><formula1>"d,e"</formula1></dataValidation></dataValidations>')])
    await v.selectRange('A1', 'B2')
    await keys(v, 'Shift+Enter', 'x', 'Enter')
    await v.page.locator('.de-toast').waitFor()
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === 'x')
    expect(await ref(v)).toBe('A1:B2')
    await keys(v, 'Backspace', 'e', 'Enter')
    await active(v, 'A1')
    expect(await grid(v, ['A1', 'B2'])).toBe('a|e')
    expect(v.errors.filter((e) => !e.includes('takes a value of its list only'))).toEqual([])
  })

  test('a formula finished on another sheet: back in the block, at its next cell', async () => {
    const v = await serve([sheet([[1, 2], [3, 4]]), sheet([[70]], '', 'Other')])
    await v.selectRange('A1', 'B2')
    await v.page.keyboard.type('=')
    await v.page.locator('.de-tab', { hasText: 'Other' }).click()
    await v.clickCell('A1')
    await keys(v, 'Enter')
    await active(v, 'A2')
    expect(await ref(v)).toBe('A1:B2')
    await v.waitShown('A1', '70')
    expect(v.errors).toEqual([])
  })

  test('a view that cannot edit goes round the block as well; from one cell Tab leaves the grid', async () => {
    const v = await serve([sheet([[1, 2, 3], [4, 5, 6]])], false)
    await v.selectRange('A1', 'B2')
    await keys(v, 'Tab', 'Tab')
    await active(v, 'A2')
    expect(await ref(v)).toBe('A1:B2')
    await v.clickCell('A1')
    await keys(v, 'Enter')
    expect(await ref(v)).toBe('A2')
    // (#370: nothing else gets the keyboard out of a read-only sheet)
    await keys(v, 'Tab')
    expect(await ref(v)).toBe('A2')
    expect(await v.page.evaluate(() => !!document.activeElement?.closest('.de-grid'))).toBe(false)
  })
})

test('Backspace empties the active cell alone and opens it; Delete empties the selection (#203)', async () => {
  const v = await serve([sheet([['x'], [null, 'a', 'b', 'c']])])
  await v.selectRange('B2', 'D2')
  await keys(v, 'Backspace')
  const editor = v.page.locator('textarea.de-cell-edit')
  await editor.waitFor()
  expect(await editor.inputValue()).toBe('')
  // Escape: nothing is gone
  await keys(v, 'Escape')
  expect(await grid(v, ['B2', 'C2', 'D2'])).toBe('a|b|c')
  await keys(v, 'Backspace', 'Tab')
  await active(v, 'C2')
  expect(await grid(v, ['B2', 'C2', 'D2'])).toBe('|b|c')
  await keys(v, 'Backspace', 'n', 'Enter')
  await active(v, 'D2')
  expect(await ref(v)).toBe('B2:D2')
  expect(await grid(v, ['B2', 'C2', 'D2'])).toBe('|n|c')
  // text composed after it (an input method) goes into the same edit
  await keys(v, 'Backspace')
  const cdp = await v.ctx.newCDPSession(v.page)
  await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
  await cdp.send('Input.imeSetComposition', { text: 'đ', selectionStart: 1, selectionEnd: 1 })
  await cdp.send('Input.insertText', { text: 'đ' })
  await keys(v, 'Enter')
  expect(await grid(v, ['B2', 'C2', 'D2'])).toBe('|n|đ')
  // one Undo for each
  await keys(v, 'ControlOrMeta+z', 'ControlOrMeta+z', 'ControlOrMeta+z')
  await v.waitShown('B2', 'a')
  await v.selectRange('B2', 'D2')
  await keys(v, 'Delete')
  await v.waitShown('B2', '')
  expect(await grid(v, ['A1', 'B2', 'C2', 'D2'])).toBe('x|||')
  expect(v.errors).toEqual([])
})

test('Backspace on an empty cell left empty is no step: Redo stays; with a modifier it does nothing (#203)', async () => {
  const v = await serve([sheet([['x'], [null, 'a']])])
  await v.clickCell('A2')
  await keys(v, 'q', 'Enter', 'ControlOrMeta+z')
  await v.waitShown('A2', '')
  await v.clickCell('C5')
  await keys(v, 'Backspace', 'Enter')
  await active(v, 'C6')
  await keys(v, 'ControlOrMeta+y')
  await v.waitShown('A2', 'q')
  // one filled a moment ago is emptied, however fast the keys come
  await v.clickCell('C5')
  await keys(v, 'n', 'Enter', 'Shift+Enter', 'Backspace', 'Enter')
  expect(await grid(v, ['A2', 'C5'])).toBe('q|')
  await keys(v, 'ControlOrMeta+z')
  await v.waitShown('C5', 'n')
  // (and Undo right after it takes that back, not what was typed before it)
  const column = ['D1', 'D2', 'D3', 'D4', 'D5', 'D6']
  for (const cell of column) {
    await v.clickCell(cell)
    await keys(v, 'k', 'Enter', 'Shift+Enter', 'Backspace', 'Enter', 'ControlOrMeta+z')
    await active(v, cell)
  }
  expect(await grid(v, column)).toBe('k|k|k|k|k|k')
  await v.clickCell('B2')
  await keys(v, 'ControlOrMeta+Backspace', 'Shift+Backspace')
  expect(await v.page.locator('textarea.de-cell-edit').count()).toBe(0)
  await keys(v, 'Enter')
  expect(await grid(v, ['B2'])).toBe('a')
  expect(v.errors).toEqual([])
})

describe('Ctrl/⌘+D and Ctrl/⌘+R on one row or column (#203)', () => {
  test('nothing is filled from the covered part of a merged cell', async () => {
    const v = await serve([sheet([['t', null, 'c'], ['k', 'l', 'm'], ['n', 'o', 'p'], [null, 'r', 's']], '<mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="A3:A4"/></mergeCells>')])
    for (const cell of ['A2', 'B2']) {
      await v.clickCell(cell)
      await keys(v, 'ControlOrMeta+d')
    }
    await v.selectRange('B2', 'C2')
    await keys(v, 'ControlOrMeta+d')
    await v.clickCell('B4')
    await keys(v, 'ControlOrMeta+r')
    expect(await grid(v, ['A1', 'A2', 'B2', 'C2', 'B4'])).toBe('t|k|l|m|r')
    // as wide as the selection: what the merged cell shows
    await v.selectRange('A2', 'B2')
    await keys(v, 'ControlOrMeta+d')
    await v.waitShown('A2', 't')
    expect(v.errors).toEqual([])
  })

  test('the row above, the column to the left; one Undo, back to the cells filled', async () => {
    const v = await serve([sheet([[1, 10], [2, { f: 'A2*2', v: 4 }], [3, 30]])])
    await v.clickCell('A4')
    await keys(v, 'ControlOrMeta+d')
    await v.waitShown('A4', '3')
    await keys(v, 'ControlOrMeta+z')
    await v.waitShown('A4', '')
    expect(await ref(v)).toBe('A4')
    // two cells of one row, a formula of one column
    await v.selectRange('A4', 'B4')
    await keys(v, 'ControlOrMeta+d')
    await v.waitShown('B4', '30')
    await v.clickCell('C2')
    await keys(v, 'ControlOrMeta+r')
    await v.waitShown('C2', '8')
    // nothing above the first row, nothing left of the first column: nothing happens
    await v.clickCell('A1')
    await keys(v, 'ControlOrMeta+d', 'ControlOrMeta+r')
    await v.page.mouse.click((await v.cellPoint('A1')).x, (await v.cellPoint('A1')).y, { button: 'right' })
    const item = (label: string) => v.page.locator('.de-ctx [role=menuitem]', { hasText: label })
    expect(await item('Fill down').isDisabled()).toBe(true)
    await keys(v, 'Escape')
    // the menu does the same
    await v.clickCell('A5')
    await v.page.mouse.click((await v.cellPoint('A5')).x, (await v.cellPoint('A5')).y, { button: 'right' })
    await item('Fill down').click()
    await v.waitShown('A5', '3')
    // several rows: from the first of them, as before
    await v.selectRange('A2', 'A5')
    await keys(v, 'ControlOrMeta+d')
    await v.waitShown('A5', '2')
    expect(await grid(v, ['A1', 'A2', 'A3', 'A4', 'A5', 'B4', 'C2'])).toBe('1|2|2|2|2|30|8')
    expect(v.errors).toEqual([])
  })

  test('in a filtered list from the row shown above; from and into merged cells', async () => {
    const v = await serve([
      {
        name: 'Sheet1',
        rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3" hidden="1"><c r="A3"><v>3</v></c></row><row r="4"><c r="A4"><v>4</v></c></row><row r="5"><c r="C5"><v>55</v></c></row>',
        tail: '<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><filter val="2"/><filter val="4"/></filters></filterColumn></autoFilter><mergeCells count="2"><mergeCell ref="C5:D6"/><mergeCell ref="C7:D8"/></mergeCells>',
      },
    ])
    await v.clickCell('A4')
    await keys(v, 'ControlOrMeta+d')
    await v.waitShown('A4', '2')
    await v.clickCell('C7')
    await keys(v, 'ControlOrMeta+d')
    await v.waitShown('C7', '55')
    // (the hidden row keeps what it holds, nothing is left under the merged cells)
    expect(await grid(v, ['A3', 'A4', 'C7', 'C8', 'D7', 'C6'])).toBe('3|2|55|||')
    await keys(v, 'ControlOrMeta+z', 'ControlOrMeta+z')
    await v.waitShown('A4', '4')
    expect(await ref(v)).toBe('A4')
    expect(v.errors).toEqual([])
  })
})

test('from a hidden cell, as a sheet with its first row and column hidden opens on, every arrow goes to one that shows', async () => {
  const hidden: SheetSpec = { ...sheet([['a', 'b', 'c'], ['d', 'e', 'f'], ['g', 'h', 'i']]), head: '<cols><col min="1" max="1" width="9" hidden="1"/></cols>' }
  hidden.rows = hidden.rows!.replace('<row r="1"', '<row r="1" hidden="1"')
  for (const key of ['ArrowUp', 'ArrowLeft', 'ArrowDown', 'ArrowRight']) {
    const v = await serve([hidden])
    await v.waitShown('B2', 'e')
    await v.page.locator('.de-grid').focus()
    await keys(v, key)
    await active(v, 'B2')
    expect(v.errors).toEqual([])
  }
})
