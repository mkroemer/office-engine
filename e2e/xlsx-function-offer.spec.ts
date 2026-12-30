/** the functions offered after "=" cover no cell: the cell clicked next is pointed at (#625) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (viewport = { width: 1280, height: 800 }) => {
  const blob = await book({
    sheets: [
      { name: 'Data', rows: rows([[5], [6], [], [], [], [], [], [8]]) },
      { name: 'Rates', rows: rows([[], [], [null, 2]]) },
    ],
  })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true }, { viewport })
}
const value = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector<HTMLTextAreaElement>('.de-fx-input')?.value === t, text)
const press = async (v: Viewer, ref: string) => {
  const p = await v.cellPoint(ref)
  await v.page.mouse.click(p.x, p.y)
}
const offer = (v: Viewer) => v.page.locator('.de-foffer .de-fsug')

test('a cell under or beside the one edited is pointed at with the first click', async () => {
  const v = await open()
  for (const to of ['A6', 'A8', 'B10', 'B5', 'A4']) {
    await v.clickCell('A5')
    await v.page.keyboard.type('=')
    await offer(v).first().waitFor()
    await press(v, to)
    await value(v, `=${to}`)
    expect(await offer(v).count()).toBe(0)
    await v.page.keyboard.press('Escape')
    await value(v, '')
  }
  expect(v.errors).toEqual([])
})

test('on another sheet too, and the formula goes on as it is typed', async () => {
  const v = await open()
  await v.clickCell('E1')
  await v.page.keyboard.type('=')
  await offer(v).first().waitFor()
  // (the list opened with the keys is over cells: it does not come along)
  await v.page.keyboard.press('Alt+ArrowDown')
  await v.page.locator('.de-fassist').waitFor()
  await v.page.locator('.de-tab[role=tab]').filter({ hasText: 'Rates' }).click()
  await v.page.locator('.de-fassist').waitFor({ state: 'detached' })
  await v.waitShown('B3', '2')
  await press(v, 'B3')
  await value(v, '=Rates!B3')
  await v.page.keyboard.type('*2')
  await v.page.keyboard.press('Enter')
  await v.waitShown('E1', '4')
  expect(v.errors).toEqual([])
})

test('a click enters one, in a narrow window those that fit in the line are whole', async () => {
  const v = await open({ width: 420, height: 600 })
  await v.clickCell('A5')
  await v.page.keyboard.type('=')
  await offer(v).first().waitFor()
  const seen = await v.page.evaluate(() => {
    const bar = document.querySelector('.de-foffer')!.getBoundingClientRect()
    return [...document.querySelectorAll('.de-foffer .de-fsug')].map((x) => x.getBoundingClientRect()).filter((b) => b.top < bar.bottom - 2).map((b) => b.right <= bar.right + 1)
  })
  expect(seen.length).toBeGreaterThan(1)
  expect(seen.length).toBeLessThan(8)
  expect(seen).not.toContain(false)
  await offer(v).filter({ hasText: /^SUM$/ }).click()
  await value(v, '=SUM(')
  await press(v, 'A1')
  await value(v, '=SUM(A1')
  expect(v.errors).toEqual([])
})
