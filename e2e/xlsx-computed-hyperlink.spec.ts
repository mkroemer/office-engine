/** the card of a HYPERLINK whose address is computed (#708) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const blob = await book({
    sheets: [
      {
        name: 'Orders',
        rows: rows([
          ['P-7', { f: 'HYPERLINK("https://site.test/item/"&A1,"Item")', v: 'Item' }],
          ['javascript:alert(1)', { f: 'HYPERLINK(A2,"Script")', v: 'Script' }],
          ['x', { f: 'HYPERLINK(Rates!A1,"Rates")', v: 'Rates' }],
          [3, { f: 'IF(A4>1,HYPERLINK("#Rates!B"&A4,"There"),"")', v: 'There' }],
        ] as never),
      },
      { name: 'Rates', rows: rows([['https://rates.test/']]) },
    ],
  })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true })
}
const card = (v: Viewer) => v.page.locator('.de-linkcard')

test('it opens the address of now, a script is no link, a sheet not read yet is read for it', async () => {
  const v = await open()
  await v.clickCell('B1')
  await v.page.locator('.de-linkcard a[href="https://site.test/item/P-7"]').waitFor()
  // the value it is made of changes
  await v.page.keyboard.press('Escape')
  await v.typeCell('A1', 'Q-8')
  await v.clickCell('B1')
  await v.page.locator('.de-linkcard a[href="https://site.test/item/Q-8"]').waitFor()
  await v.page.keyboard.press('Escape')
  await v.clickCell('B2')
  await card(v).getByText('javascript:alert(1)').waitFor()
  expect(await card(v).locator('a, .de-linkcard-goto').count()).toBe(0)
  await v.page.keyboard.press('Escape')
  await v.clickCell('B3')
  await v.page.locator('.de-linkcard a[href="https://rates.test/"]').waitFor()
  await v.page.keyboard.press('Escape')
  await v.clickCell('B4')
  await v.page.locator('.de-linkcard-goto').click()
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'B3')
  expect(await v.page.locator('[role=tab][aria-selected=true]').textContent()).toBe('Rates')
  expect(v.errors).toEqual([])
})
