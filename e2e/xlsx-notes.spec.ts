/** A note is read where it is: beside its cell when the pointer rests there, and all the time when it is set so (#354) */
import { expect, test } from 'bun:test'
import { notesBook, type NoteSpec } from '../test/notes-builder'
import { useBrowser, viewer, type Params, type Viewer } from './harness'

useBrowser()

const NOTES = [
  { ref: 'B2', text: 'Ann:\nper box of 12', author: 'Ann' },
  { ref: 'B4', text: 'Fill in the yellow cells', author: 'Bo', visible: '<x:Visible/>', anchor: '4, 10, 5, 0, 6, 40, 8, 10', fill: '#ccffcc' },
]
const open = async (params: Params = {}, notes: NoteSpec[] = NOTES, o: Parameters<typeof notesBook>[1] = {}) => {
  const b64 = Buffer.from(await (await notesBook(notes, o)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'notes.xlsx', ...params })
}

test('the pointer on a cell shows its note beside it; away from it, it is gone', async () => {
  const v = await open()
  const card = v.page.locator('.de-note-card')
  const at = await v.cellPoint('B2')
  await v.page.mouse.move(at.x, at.y)
  await card.waitFor({ timeout: 8000 })
  expect(await card.innerText()).toBe('Ann\nper box of 12')
  const box = (await card.boundingBox())!
  expect(box.x).toBeGreaterThan(at.x)
  const off = await v.cellPoint('C6')
  await v.page.mouse.move(off.x, off.y)
  await card.waitFor({ state: 'detached', timeout: 8000 })
  // a click shows the thread in the panel, and no card over the sheet
  await v.page.mouse.click(at.x, at.y)
  await v.page.waitForTimeout(500)
  expect(await card.count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('the keyboard shows it too, and Escape puts it away', async () => {
  const v = await open({ editable: true, onSave: true })
  const card = v.page.locator('.de-note-card')
  await v.clickCell('B1')
  await v.page.keyboard.press('ArrowDown')
  await card.waitFor({ timeout: 8000 })
  await v.page.keyboard.press('Escape')
  await card.waitFor({ state: 'detached', timeout: 8000 })
  await v.page.keyboard.press('ArrowUp')
  await v.page.keyboard.press('ArrowDown')
  await card.waitFor({ timeout: 8000 })
  // typing in the cell: no card over it
  await v.page.keyboard.press('5')
  await card.waitFor({ state: 'detached', timeout: 8000 })
  expect(v.errors).toEqual([])
})

test('a note that stays visible is drawn at its place, and goes with its cell', async () => {
  const v = await open({ editable: true, onSave: true })
  const note = v.page.locator('.de-note')
  await note.waitFor({ timeout: 8000 })
  expect(await note.innerText()).toBe('Fill in the yellow cells')
  expect(await note.evaluate((e) => getComputedStyle(e).backgroundColor)).toBe('rgb(204, 255, 204)')
  const top = async () => (await note.boundingBox())!.y
  const was = await top()
  const row6 = await v.cellPoint('E6')
  expect(Math.abs(was - row6.y)).toBeLessThan(14)
  // a click on it is a click on the cell under it
  await v.page.mouse.click(row6.x + 20, row6.y + 5)
  expect(await v.page.locator('.de-fx-ref').innerText()).toBe('E6')
  await v.page.mouse.move(...(await v.cellPoint('B4').then((p) => [p.x, p.y] as [number, number])))
  await v.page.waitForTimeout(600)
  expect(await v.page.locator('.de-note-card').count()).toBe(0)
  expect(v.errors).toEqual([])
})

const rest = async (v: Viewer, ref: string) => {
  const p = await v.cellPoint(ref)
  await v.page.mouse.move(p.x + 3, p.y)
  await v.page.mouse.move(p.x, p.y)
}

test('a visible note whose box is not there to be read is shown beside its cell', async () => {
  const STAYS = { ref: 'B2', text: 'Only here', author: 'Bo', visible: '<x:Visible/>', anchor: '3,5,1,0,5,5,4,0' }
  // the columns of the box are hidden
  const hidden = await open({}, [STAYS], { head: '<cols><col min="4" max="8" width="9" hidden="1" customWidth="1"/></cols>' })
  const card = hidden.page.locator('.de-note-card')
  await rest(hidden, 'B2')
  await card.waitFor({ timeout: 8000 })
  expect(await card.innerText()).toBe('Bo\nOnly here')
  // some of them: what is left of the box is too narrow for the text
  const part = await open({}, [{ ...STAYS, text: 'A text of some words that needs the room its box has' }], { head: '<cols><col min="4" max="5" width="9" hidden="1" customWidth="1"/></cols>' })
  await rest(part, 'B2')
  await part.page.locator('.de-note-card').waitFor({ timeout: 8000 })
  // scrolled away, and back
  const far = await open({}, [{ ...STAYS, ref: 'B30', anchor: '3,5,1,0,5,5,4,0' }])
  await far.page.locator('.de-note').waitFor({ timeout: 8000 })
  await rest(far, 'A10')
  await far.page.mouse.wheel(0, 400)
  await far.page.waitForTimeout(300)
  await rest(far, 'B30')
  await far.page.locator('.de-note-card').waitFor({ timeout: 8000 })
  expect([...hidden.errors, ...part.errors, ...far.errors]).toEqual([])
})

test('a long note says that there is more; the note describes the selected cell; Escape after typing brings no card back', async () => {
  const v = await open({ editable: true, onSave: true }, [{ ref: 'B2', text: 'Ann:\n' + 'one more line\n'.repeat(40), author: 'Ann' }, { ref: 'B5', text: '\u05e9\u05dc\u05d5\u05dd', author: 'Bo' }])
  const card = v.page.locator('.de-note-card')
  const said = () => v.page.evaluate(() => document.getElementById(document.activeElement?.getAttribute('aria-describedby') ?? '')?.textContent ?? null)
  await v.clickCell('B1')
  expect(await said()).toBe(null)
  await v.page.keyboard.press('ArrowDown')
  await v.page.waitForFunction(() => document.activeElement?.getAttribute('aria-describedby'))
  expect(await said()).toStartWith('Ann: one more line')
  await card.waitFor({ timeout: 8000 })
  expect(await card.evaluate((e) => getComputedStyle(e, '::after').content)).toBe('"…"')
  await v.page.keyboard.type('7')
  await card.waitFor({ state: 'detached', timeout: 8000 })
  expect(await said()).toBe(null)
  await v.page.keyboard.press('Escape')
  await v.page.waitForTimeout(700)
  expect(await card.count()).toBe(0)
  // a short one, from right to left
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('ArrowDown')
  await card.waitFor({ timeout: 8000 })
  expect(await card.evaluate((e) => [getComputedStyle(e, '::after').content, getComputedStyle(e.querySelector(':scope > div > div')!).direction])).toEqual(['none', 'rtl'])
  expect(v.errors).toEqual([])
  const read = await open({}, [{ ref: 'B2', text: 'per box', author: 'Ann' }])
  await read.clickCell('B2')
  await read.page.locator('.de-grid').focus()
  await read.page.waitForFunction(() => document.activeElement?.getAttribute('aria-describedby'))
  expect(await read.page.evaluate(() => document.getElementById(document.activeElement!.getAttribute('aria-describedby')!)!.textContent)).toBe('Ann: per box')
})
