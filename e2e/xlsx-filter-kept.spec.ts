/** The rows a comparison of the file hides stay hidden while another column is filtered (#615) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const LIST = [['Qty', 'City', null, { f: 'SUBTOTAL(9,A2:A6)', v: 90 }], [5, 'Rome'], [20, 'Rome'], [7, 'Oslo'], [30, 'Oslo'], [40, 'Rome']]
const KEPT = '<filterColumn colId="0"><customFilters><customFilter operator="greaterThanOrEqual" val="10"/></customFilters></filterColumn>'

const shown = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll('.de-head-r')].map((x) => Number(x.textContent)).filter((n) => n <= 7).sort((a, b) => a - b).join())
const waitRows = async (v: Viewer, list: string) => {
  await v.page.waitForFunction((l) => [...document.querySelectorAll('.de-head-r')].map((x) => Number(x.textContent)).filter((n) => n <= 7).sort((a, b) => a - b).join() === l, list, { timeout: 8000 }).catch(() => {})
  expect(await shown(v)).toBe(list)
}
/** only `city` (all of them without one) in the list of the column City */
const choose = async (v: Viewer, city?: string) => {
  const card = v.page.locator('.de-filtercard')
  await v.page.locator('.de-filter-btn[data-filter-col="1"]').click()
  const all = card.locator('.de-filtercard-item', { hasText: '(Select all)' }).locator('input')
  await all.waitFor()
  if (!(await all.isChecked())) await all.click()
  if (city) {
    await all.click()
    await card.locator('.de-filtercard-item', { hasText: city }).locator('input').click()
  }
  await card.locator('.de-btn-primary').click()
  await card.waitFor({ state: 'detached' })
}

test('Qty >= 10 from the file, then Rome, Oslo and all cities', async () => {
  const xml = rows(LIST).replace('<row r="2">', '<row r="2" hidden="1">').replace('<row r="4">', '<row r="4" hidden="1">')
  const body = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: xml, tail: `<autoFilter ref="A1:B6">${KEPT}</autoFilter>` }] })).arrayBuffer())
  const v = await viewer({ src: 'gen/kept.xlsx', name: 'kept.xlsx', editable: true }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.locator('.de-filter-btn').first().waitFor()
  await waitRows(v, '1,3,5,6,7')
  await choose(v, 'Rome')
  await waitRows(v, '1,3,6,7')
  await v.waitShown('D1', '60')
  await choose(v, 'Oslo')
  await waitRows(v, '1,5,7')
  await v.waitShown('D1', '30')
  await choose(v)
  await waitRows(v, '1,3,5,6,7')
  await v.waitShown('D1', '90')
  expect(v.errors).toEqual([])
})
