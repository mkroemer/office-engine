/** A protected sheet is filled in with Tab, a locked cell refuses the first key, a hidden formula is not shown (#419) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, type Params, type Viewer } from './harness'

useBrowser()

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="4"><xf/><xf applyProtection="1"><protection locked="0"/></xf><xf applyProtection="1"><protection hidden="1"/></xf><xf applyProtection="1"><protection locked="0" hidden="1"/></xf></cellXfs></styleSheet>'
const FORM = rows([
  ['Item', 'Price', 'Total', 'Note'],
  ['Pen', { s: 1, v: 3 }, { f: 'B2*1234', v: 3702, s: 2 }, { s: 1 }],
  ['Ink', { s: 1, v: 5 }, { f: 'B3*2', v: 10, s: 3 }, 'locked'],
])
const open = async (tail = '<sheetProtection sheet="1"/>', params: Params = {}) => {
  const b64 = Buffer.from(await (await book({ styles: STYLES, sheets: [{ name: 'Form', rows: FORM, tail }, { name: 'Open', rows: rows([['a']]) }] })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'form.xlsx', editable: true, onSave: true, ...params })
}
const active = async (v: Viewer, cell: string) => {
  await v.page.waitForFunction((r) => document.querySelector<HTMLElement>('.de-fx')?.dataset.shown === r, cell, { timeout: 10_000 }).catch(() => {})
  expect(await v.page.locator('.de-fx').getAttribute('data-shown')).toBe(cell)
}
const bar = (v: Viewer) => v.page.locator('textarea.de-fx-val').inputValue()
const keys = async (v: Viewer, ...list: string[]) => {
  for (const k of list) await v.page.keyboard.press(k)
}
const tab = (v: Viewer, name: string) => v.page.locator('.de-tab[role=tab]', { hasText: name }).click()
const cells = async (v: Viewer, ...list: string[]) => {
  const s = await xlsxSheet((await v.save()).bytes)
  return list.map((c) => s.cell(c)).join('|')
}

test('Tab goes to the next unlocked cell, with what is typed, and round', async () => {
  const v = await open()
  await v.clickCell('B2')
  await keys(v, '7', 'Tab')
  await active(v, 'D2')
  await keys(v, 'x', 'Tab')
  await active(v, 'B3')
  await keys(v, '8', 'Tab')
  await active(v, 'C3')
  await keys(v, 'Tab')
  await active(v, 'B2')
  await keys(v, 'Shift+Tab')
  await active(v, 'C3')
  // the arrows still go to every cell, and Tab on from a locked one
  await keys(v, 'ArrowUp')
  await active(v, 'C2')
  await keys(v, 'Tab')
  await active(v, 'D2')
  expect(await cells(v, 'B2', 'D2', 'B3')).toBe('7|x|8')
  // Enter after Tabs goes to the row below, to the column they began in
  await v.clickCell('B2')
  await keys(v, 'Tab', 'Enter')
  await active(v, 'B3')
  expect(v.errors).toEqual([])
})

test('a locked cell refuses the first key, F2, Backspace and a double click', async () => {
  const v = await open()
  const editor = v.page.locator('.de-cell-ruler')
  await v.clickCell('A2')
  await keys(v, '9')
  expect(await v.toast()).toContain('locked')
  await keys(v, '9', 'F2', 'Backspace')
  await v.page.waitForTimeout(150)
  // nothing is being typed: the arrow moves, and nothing was entered
  await keys(v, 'ArrowRight')
  await active(v, 'B2')
  await v.clickCell('A3')
  const at = await v.cellPoint('A3')
  await v.page.mouse.dblclick(at.x, at.y)
  await v.page.waitForTimeout(150)
  await keys(v, 'z')
  await v.clickCell('B2')
  await keys(v, '1', 'Enter')
  expect(await editor.count()).toBe(0)
  expect(await cells(v, 'A2', 'A3', 'B2')).toBe('Pen|Ink|1')
  expect(v.errors).toEqual([])
})

test('a hidden formula is not in the formula bar, nor in the editor of its cell', async () => {
  const v = await open()
  await v.clickCell('C2')
  await active(v, 'C2')
  expect(await bar(v)).toBe('')
  // (unlocked: it can be typed over, and is kept when nothing is typed)
  await v.clickCell('C3')
  await active(v, 'C3')
  expect(await bar(v)).toBe('')
  await keys(v, 'F2', 'Enter')
  await v.clickCell('B3')
  await keys(v, '6', 'Enter')
  await v.waitShown('C3', '12')
  await v.clickCell('C3')
  await keys(v, 'Backspace', 'Enter')
  await v.waitShown('C3', '')
  expect(v.errors).toEqual([])
  const plain = await open('')
  await plain.clickCell('C2')
  await active(plain, 'C2')
  expect(await bar(plain)).toBe('=B2*1234')
})

test('a selected block: Tab and Enter stop at its unlocked cells', async () => {
  const v = await open()
  await v.selectRange('A1', 'D3')
  await keys(v, 'Tab')
  await active(v, 'B2')
  await keys(v, 'Tab')
  await active(v, 'D2')
  await keys(v, 'Enter')
  await active(v, 'B2')
  await keys(v, 'Enter')
  await active(v, 'B3')
  expect(await v.page.locator('.de-fx-ref').innerText()).toBe('A1:D3')
  expect(v.errors).toEqual([])
})

test('a hidden formula that is cut is pasted as its value on another sheet, and is not in the file there', async () => {
  const v = await open()
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  const cut = async (cell: string) => {
    await v.clickCell(cell)
    await keys(v, 'ControlOrMeta+x')
    await v.page.locator('.de-taken').first().waitFor()
  }
  const pasted = async (cell: string, text: string) => {
    await tab(v, 'Open')
    await v.clickCell(cell)
    await keys(v, 'ControlOrMeta+v')
    await v.waitShown(cell, text)
    expect(await v.formula(cell)).toBe(text)
  }
  // locked: it stays where it is, and what is pasted is a copy
  await cut('C2')
  expect(await v.toast()).toContain('protected')
  await pasted('B2', '3702')
  // unlocked: cut, let go with Escape, and pasted
  await tab(v, 'Form')
  await cut('C3')
  await keys(v, 'Escape')
  await pasted('B3', '10')
  // unlocked: moved within the sheet it is the formula still, then on to the other sheet its value, and copied again
  await tab(v, 'Form')
  await cut('C3')
  await v.clickCell('D2')
  await keys(v, 'ControlOrMeta+v')
  await v.waitShown('D2', '10')
  await active(v, 'D2')
  expect(await bar(v)).toBe('')
  await v.clickCell('B3')
  await keys(v, '6', 'Enter')
  await v.waitShown('D2', '12')
  await cut('D2')
  await pasted('B4', '12')
  await pasted('B5', '12')
  await tab(v, 'Form')
  await v.waitShown('D2', '')
  await v.waitShown('C2', '3702')
  const saved = (await v.save()).bytes
  const { engine } = await xlsxSheet(saved, 1)
  for (const r of [1, 2, 3, 4]) expect(((await engine.call('xlsx.cell', [1, r, 1])) as any).formula).toBeUndefined()
  expect(v.errors.filter((e) => !/This sheet is protected/.test(e))).toEqual([])
})

test('F2 on a hidden formula and nothing typed: Ctrl+Enter, Tab and a click elsewhere leave it, also from the formula bar', async () => {
  const v = await open()
  const field = v.page.locator('textarea.de-fx-val')
  const left = async () => {
    await v.clickCell('B3')
    await active(v, 'B3')
    await v.waitShown('C3', '10')
  }
  for (const end of ['ControlOrMeta+Enter', 'Enter', 'Tab', '']) {
    await v.clickCell('C3')
    await active(v, 'C3')
    await keys(v, 'F2')
    if (end) await keys(v, end)
    await left()
    await v.clickCell('C3')
    await active(v, 'C3')
    await field.click()
    // (typed and taken away again: nothing is typed either)
    await keys(v, 'x', 'Backspace')
    if (end) await keys(v, end)
    await left()
  }
  // a block of cells: none of them is emptied
  await v.clickCell('C3')
  await active(v, 'C3')
  await keys(v, 'Shift+ArrowLeft', 'F2', 'ControlOrMeta+Enter')
  await left()
  expect(await cells(v, 'B3', 'C3')).toBe('5|10')
  // what is typed is written
  await v.clickCell('C3')
  await active(v, 'C3')
  await keys(v, 'F2', '7', 'ControlOrMeta+Enter')
  await v.waitShown('C3', '7')
  expect(v.errors).toEqual([])
})

test('the formula bar of a locked cell says so at the first key, not when it is clicked', async () => {
  const v = await open()
  await v.clickCell('A2')
  await active(v, 'A2')
  await v.page.locator('textarea.de-fx-val').click()
  await v.page.waitForTimeout(150)
  expect(await v.page.locator('.de-toast').count()).toBe(0)
  await keys(v, 'z')
  expect(await v.toast()).toContain('locked')
  expect(await bar(v)).toBe('Pen')
  expect(v.errors).toEqual([])
})
