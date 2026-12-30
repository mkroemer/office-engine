/** Replace goes on behind the text it put in, Replace All is one step of Undo (#219), and what is typed or pasted over a selection keeps its look (#218) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const open = async (body: string) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true }, { viewport: { width: 1400, height: 800 } })
}
const count = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text)
const press = (v: Viewer, text: string) => v.page.locator('.de-find').getByText(text, { exact: true }).click()
const paras = (v: Viewer) => v.page.locator('.de-page-inner [data-pa]').allInnerTexts()
const find = async (v: Viewer, q: string, by: string) => {
  await v.page.locator('.de-page [data-pa]').first().click()
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.getByLabel('Find', { exact: true }).fill(q)
  await v.btn('Replace').click()
  await v.page.getByLabel('Replace with').fill(by)
}
/** waits for the selection of the page to be `text`, in the paragraph `pa` */
const selected = (v: Viewer, text: string, pa: string) =>
  v.page.waitForFunction(([t, at]) => getSelection()?.toString() === t && getSelection()?.anchorNode?.parentElement?.closest<HTMLElement>('[data-pa]')?.dataset.pa === at, [text, pa])

test('Replace goes on to the next match, also where the new text holds the word sought (#219)', async () => {
  const v = await open(p(run('cat, cat')) + p(run('cat')))
  await find(v, 'cat', 'cats')
  await count(v, '1 / 3')
  await press(v, 'Replace')
  await count(v, '2 / 3')
  await selected(v, 'cat', '0')
  await press(v, 'Replace')
  await count(v, '3 / 3')
  await selected(v, 'cat', '1')
  await press(v, 'Replace')
  // (round to the first one)
  await count(v, '1 / 3')
  expect(await paras(v)).toEqual(['cats, cats', 'cats'])
  expect(v.errors).toEqual([])
})

test('Replace All is one step of Undo, from the Find bar (#219)', async () => {
  const v = await open(p(run('cat a')) + p(run('cat b')) + p(run('cat c')))
  await find(v, 'cat', 'dog')
  await press(v, 'All')
  await count(v, '0 / 0')
  expect(await paras(v)).toEqual(['dog a', 'dog b', 'dog c'])
  await v.page.getByLabel('Find', { exact: true }).press('ControlOrMeta+z')
  await count(v, '1 / 3')
  expect(await paras(v)).toEqual(['cat a', 'cat b', 'cat c'])
  expect(v.errors).toEqual([])
})

test('typed over a word chosen with a double click, and pasted as plain text: the look stays (#218)', async () => {
  const v = await open(p(run('see '), run('World', '<w:b/>'), run(' here')))
  const bold = () =>
    v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page-inner [data-o]')].filter((x) => Number(getComputedStyle(x).fontWeight) >= 600).map((x) => x.textContent))
  await v.page.locator('.de-page-inner [data-o]', { hasText: 'World' }).dblclick()
  await v.page.keyboard.type('Mars')
  await v.page.waitForFunction(() => document.querySelector('.de-page-inner [data-pa]')?.textContent === 'see Mars here')
  expect(await bold()).toEqual(['Mars'])
  await v.page.locator('.de-page-inner [data-o]', { hasText: 'Mars' }).dblclick()
  await v.page.evaluate(() => {
    const data = new DataTransfer()
    data.setData('text/plain', 'Venus')
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true }))
  })
  await v.page.waitForFunction(() => document.querySelector('.de-page-inner [data-pa]')?.textContent?.startsWith('see Venus'))
  expect(await bold()).toEqual(['Venus'])
  expect(v.errors).toEqual([])
})

test('in a sheet Replace goes on to the next cell, also where the new text holds the word sought (#219)', async () => {
  const file = await book({ sheets: [{ name: 'S', rows: rows([['cat', 'cat'], ['dog'], ['cat']]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'find.xlsx', editable: true })
  await v.clickCell('C1')
  await v.page.keyboard.press('ControlOrMeta+h')
  await v.page.locator('.de-find input[aria-label="Find"]').fill('cat')
  await count(v, '1 / 3')
  await v.page.locator('.de-find input[aria-label="Replace with"]').fill('cats')
  await press(v, 'Replace')
  await v.waitShown('A1', 'cats')
  await count(v, '2 / 3')
  await press(v, 'Replace')
  await v.waitShown('B1', 'cats')
  await count(v, '3 / 3')
  await press(v, 'Replace')
  await v.waitShown('A3', 'cats')
  await count(v, '1 / 3')
  expect([await v.shown('A1'), await v.shown('B1'), await v.shown('A3')]).toEqual(['cats', 'cats', 'cats'])
  expect(v.errors).toEqual([])
})

test('Enter on the Replace button goes on replacing, and the text takes no line breaks', async () => {
  const v = await open(p(run('cat, cat')) + p(run('cat')))
  await find(v, 'cat', 'dog')
  await count(v, '1 / 3')
  const button = v.page.locator('.de-find').getByText('Replace', { exact: true })
  await button.focus()
  await v.page.keyboard.press('Enter')
  await count(v, '1 / 2')
  await selected(v, 'cat', '0')
  await v.page.waitForTimeout(500)
  await v.page.keyboard.press('Enter')
  await count(v, '1 / 1')
  await selected(v, 'cat', '1')
  await v.page.waitForTimeout(500)
  await v.page.keyboard.press('Enter')
  await count(v, '0 / 0')
  expect(await paras(v)).toEqual(['dog, dog', 'dog'])
  expect(v.errors).toEqual([])
})
