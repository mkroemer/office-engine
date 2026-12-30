/** a link whose relationship names a place in the workbook (`Target="#Other!A1"`, as openpyxl writes it, #646) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

test('its card has a button that goes there, also once the sheet has another name', async () => {
  const blob = await book({
    sheets: [
      { name: 'Index', rows: rows([['go'], ['plain']]), tail: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>' },
      { name: 'Other', rows: rows([[1]]) },
    ],
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="#Other!C5" TargetMode="External"/></Relationships>`,
    },
  })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'links.xlsx', editable: true })
  const { page } = v
  const tab = (name: string) => page.locator('.de-tab[role=tab]').filter({ hasText: name })
  await tab('Other').dblclick()
  await page.locator('.de-tab-input').fill('My data')
  await page.keyboard.press('Enter')
  await tab('My data').waitFor()
  await tab('Index').click()
  await v.waitShown('A1', 'go')
  await v.clickCell('A1')
  const to = page.locator('.de-linkcard-goto')
  await to.waitFor()
  expect(await to.textContent()).toBe("'My data'!C5")
  await to.click()
  await page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'C5')
  expect(await page.locator('[role=tab][aria-selected=true]').textContent()).toBe('My data')
  expect(v.errors).toEqual([])
})
