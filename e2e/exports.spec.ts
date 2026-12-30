/** A named page is shown with its slide (#445); an entry longer than a cell holds is refused with a message (#406). */
import { expect, test } from 'bun:test'
import { shape, VisioBuilder } from '../test/visio-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('a Visio drawing: the page’s name after the slide number and on its thumbnail', async () => {
  const b = new VisioBuilder()
  b.page('Network diagram', shape({ id: 1, box: [1, 1, 1, 1], text: 'a' }))
  b.page('Page-2', shape({ id: 1, box: [1, 1, 1, 1], text: 'b' }))
  const bytes = Buffer.from(await b.zip())
  const v = await viewer({ src: 'gen/net.vsdx', name: 'net.vsdx' }, { setup: (x) => x.page.route('**/gen/net.vsdx', (r) => r.fulfill({ body: bytes, contentType: 'application/octet-stream' })) })
  await v.page.waitForFunction(() => document.querySelector('.de-bar .de-status')?.textContent === 'Slide 1 of 2 · Network diagram')
  expect(await v.page.locator('.de-thumb').evaluateAll((els) => els.map((e) => e.getAttribute('title')))).toEqual(['Network diagram', null])
  expect(v.errors).toEqual([])
})

test('a cell: more than it holds is not entered, the message says so and the entry is back in the cell', async () => {
  const v = await viewer({ src: 'samples/sample.csv', editable: true })
  await v.page.locator('.de-tab[role=tab]').first().waitFor()
  const was = await v.shown('A2')
  await v.page.locator('.de-grid, .de-scroll').first().waitFor()
  await v.clickCell('A2')
  await v.page.keyboard.press('F2')
  await v.page.locator('textarea.de-cell-edit').fill('x'.repeat(40_000))
  await v.page.keyboard.press('Enter')
  await v.page.getByText('A2: A cell holds at most 32,767 characters: nothing was entered.').waitFor()
  await v.page.locator('textarea.de-cell-edit').waitFor()
  expect((await v.page.locator('textarea.de-cell-edit').inputValue()).length).toBe(40_000)
  await v.page.keyboard.press('Escape')
  expect(await v.shown('A2')).toBe(was)
})
