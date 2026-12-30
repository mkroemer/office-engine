/** Find with wildcards and Replace in dates, from the bar (#356) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="200" formatCode="yyyy-mm-dd"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="200" applyNumberFormat="1"/></cellXfs></styleSheet>'

test('a date stays a date, a star finds more than itself', async () => {
  const file = await book({ styles: STYLES, sheets: [{ name: 'S', head: '<cols><col min="1" max="1" width="16" customWidth="1"/></cols>', rows: rows([[{ v: 46000, s: 1 }], ['a*b'], ['axxb'], ['c']]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'find.xlsx', editable: true, onSave: true })
  await v.clickCell('C1')
  await v.page.keyboard.press('ControlOrMeta+h')
  const find = v.page.locator('.de-find input[aria-label="Find"]')
  const count = (text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text, { timeout: 10_000 })
  await find.fill('a*b')
  await count('1 / 2')
  await find.fill('a~*b')
  await count('1 / 1')
  const all = async (q: string, by: string) => {
    await find.fill(q)
    await count('1 / 1')
    await v.page.locator('.de-find input[aria-label="Replace with"]').fill(by)
    await v.page.locator('.de-find button', { hasText: 'All' }).click()
  }
  await all('2025', '2030')
  await v.waitShown('A1', '2030-12-09')
  await all('-12-', '-')
  // (the message of the one before may still be there)
  await v.page.locator('.de-toast', { hasText: 'a date or time that would be none' }).waitFor()
  expect(await v.shown('A1')).toBe('2030-12-09')
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('A1', '2025-12-09')
  expect(v.errors).toEqual([])
})

test('Replace after Shift+Enter goes on upward (#1154)', async () => {
  const file = await book({ sheets: [{ name: 'S', rows: rows([['cat 1'], ['cat 2'], ['cat 3'], ['cat 4']]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'up.xlsx', editable: true })
  await v.clickCell('C1')
  await v.page.keyboard.press('ControlOrMeta+h')
  const find = v.page.locator('.de-find input[aria-label="Find"]')
  const at = (count: string, cell: string) => v.page.waitForFunction(([t, a]) => document.querySelector('.de-find-count')?.textContent === t && document.querySelector<HTMLInputElement>('.de-fx-ref input')?.value === a, [count, cell] as const, { timeout: 10_000 })
  await find.fill('cat')
  await v.page.waitForFunction(() => document.querySelector('.de-find-count')?.textContent === '1 / 4')
  const by = v.page.locator('.de-find input[aria-label="Replace with"]')
  await by.fill('dog')
  const replace = v.page.locator('.de-find button', { hasText: /^Replace$/ })
  await find.press('Enter')
  await at('1 / 4', 'A1')
  await find.press('Shift+Enter')
  await at('4 / 4', 'A4')
  await find.press('Shift+Enter')
  await at('3 / 4', 'A3')
  await replace.click()
  await at('2 / 3', 'A2')
  await replace.click()
  await at('1 / 2', 'A1')
  // from the first match it goes around to the last
  await replace.click()
  await at('1 / 1', 'A4')
  await v.waitShown('A1', 'dog 1')
  expect(v.errors).toEqual([])
})

test('Replace upward with no other match left goes around as downward does, and never gets stuck (#1154)', async () => {
  const open = async (cells: string[][]) => {
    const file = await book({ sheets: [{ name: 'S', rows: rows(cells) }] })
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'up.xlsx', editable: true })
    await v.clickCell('C1')
    await v.page.keyboard.press('ControlOrMeta+h')
    const find = v.page.locator('.de-find input[aria-label="Find"]')
    const at = (count: string, cell: string) => v.page.waitForFunction(([t, a]) => document.querySelector('.de-find-count')?.textContent === t && document.querySelector<HTMLInputElement>('.de-fx-ref input')?.value === a, [count, cell] as const, { timeout: 5_000 })
    const count = (text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text, { timeout: 5_000 })
    return { v, find, at, count, by: v.page.locator('.de-find input[aria-label="Replace with"]'), replace: v.page.locator('.de-find button', { hasText: /^Replace$/ }) }
  }

  // the one match still matches what it is replaced by
  const one = await open([['a'], ['x']])
  await one.find.fill('x')
  await one.count('1 / 1')
  await one.by.fill('xx')
  await one.find.press('Enter')
  await one.at('1 / 1', 'A2')
  await one.find.press('Shift+Enter')
  await one.at('1 / 1', 'A2')
  await one.replace.click()
  await one.v.waitShown('A2', 'xx')
  await one.at('1 / 1', 'A2')
  await one.replace.click()
  await one.v.waitShown('A2', 'xxxx')
  await one.at('1 / 1', 'A2')
  expect(one.v.errors).toEqual([])

  // none is left, and Undo brings one back
  const two = await open([['cat'], ['cat']])
  await two.find.fill('cat')
  await two.count('1 / 2')
  await two.by.fill('dog')
  await two.find.press('Enter')
  await two.at('1 / 2', 'A1')
  await two.find.press('Shift+Enter')
  await two.at('2 / 2', 'A2')
  await two.replace.click()
  await two.at('1 / 1', 'A1')
  await two.replace.click()
  await two.v.waitShown('A1', 'dog')
  await two.count('0 / 0')
  await two.v.page.locator('.de-find button[aria-label="Undo"], .de-find input[aria-label="Find"]').first().press('ControlOrMeta+z')
  await two.v.waitShown('A1', 'cat')
  await two.count('1 / 1')
  // (the up arrow from there)
  await two.find.press('Shift+Enter')
  await two.at('1 / 1', 'A1')
  await two.replace.click()
  await two.v.waitShown('A1', 'dog')
  expect(two.v.errors).toEqual([])
})
