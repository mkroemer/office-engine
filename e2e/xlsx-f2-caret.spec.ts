/** F2 puts the caret after the content, also when a command gave the grid the keyboard just before (#1274) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const file = await book({ sheets: [{ name: 'Orders', rows: rows([[21, 30, { f: 'A1*B1', v: 630 }], [5, 2, { f: 'A2*B2', v: 10 }], [null, null, { f: 'SUM(C1:C2)', v: 640 }]]) }, { name: 'Second', rows: rows([[1]]) }] })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, type: 'xlsx', editable: true }, { viewport: { width: 1200, height: 700 } })
}
/** the content of the cell is read, and the grid has the keyboard: what F2 opens it opens at once */
const ready = (v: Viewer, ref: string) =>
  v.page.waitForFunction((r) => (document.querySelector('.de-fx') as HTMLElement).dataset.shown === r && document.activeElement?.classList.contains('de-cell-sink'), ref, { timeout: 10_000 })
const goTo = async (v: Viewer, ref: string) => {
  await v.page.locator('.de-fx-ref input').click()
  await v.page.keyboard.type(ref)
  await v.page.keyboard.press('Enter')
  await ready(v, ref)
}
const editor = (v: Viewer) => v.page.locator('textarea.de-cell-edit')
const caret = (v: Viewer) => editor(v).evaluate((el: HTMLTextAreaElement) => [el.value, el.selectionStart, el.selectionEnd])

const ways: Record<string, (v: Viewer) => Promise<unknown>> = {
  'the Name box': (v) => goTo(v, 'C1'),
  'a click on a sheet tab': async (v) => {
    await v.clickCell('C1')
    await ready(v, 'C1')
    await v.page.locator('.de-tab[role=tab]').last().click()
    await ready(v, 'A1')
    await v.page.locator('.de-tab[role=tab]').first().click()
  },
  'Format cells and OK': async (v) => {
    await v.clickCell('C1')
    await ready(v, 'C1')
    await v.page.keyboard.press('Control+1')
    await v.page.locator('[role=dialog] button', { hasText: 'OK' }).click()
    await v.page.locator('[role=dialog]').waitFor({ state: 'detached' })
  },
}
for (const [name, way] of Object.entries(ways))
  test(`after ${name}, F2 and +10 is =A1*B1+10`, async () => {
    const v = await open()
    await way(v)
    await ready(v, 'C1')
    await v.page.keyboard.press('F2')
    await editor(v).waitFor()
    expect(await caret(v)).toEqual(['=A1*B1', 6, 6])
    await v.page.keyboard.type('+10')
    await v.page.keyboard.press('Enter')
    await v.waitShown('C1', '640')
    await v.waitShown('C3', '650')
    expect(v.errors).toEqual([])
  })

test('the caret moved after that F2 is followed: a cell clicked goes in where it stands', async () => {
  const v = await open()
  await goTo(v, 'C1')
  await v.page.keyboard.press('F2')
  await editor(v).waitFor()
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('ArrowLeft')
  await v.page.keyboard.type('+')
  await v.clickCell('B2')
  expect(await caret(v)).toEqual(['=A1+B2*B1', 6, 6])
  await v.page.keyboard.press('Enter')
  await v.waitShown('C1', '81')
  // a number, by F2 as the first key and again: the caret is at the end each time
  await goTo(v, 'A1')
  await v.page.keyboard.press('F2')
  await editor(v).waitFor()
  expect(await caret(v)).toEqual(['21', 2, 2])
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('F2')
  await v.page.keyboard.type('5')
  await v.page.keyboard.press('Enter')
  await v.waitShown('A1', '215')
  expect(v.errors).toEqual([])
})
