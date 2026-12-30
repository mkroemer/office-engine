/** The sheet of a CSV file is named after the file, opened and imported (#855). */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

const csv = (name: string) => ({ name, mimeType: 'text/csv', buffer: Buffer.from('city,pop\nHue,0.65\n') })

test('two files whose names end with a year are imported by their whole names', async () => {
  const v = await viewer({ src: 'samples/sample.csv', editable: true })
  const tabs = v.page.locator('.de-tab[role=tab]')
  for (const [i, year] of ['2025', '2026'].entries()) {
    await v.chooseFile(() => v.menu('Import CSV into new sheet…'), csv(`Sales 25.12.${year}.csv`))
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-tab[role=tab]').length === n, i + 2)
  }
  expect((await tabs.allInnerTexts()).sort()).toEqual(['Sales 25.12.2025', 'Sales 25.12.2026', 'sample'])
  expect(v.errors).toEqual([])
})

test('an apostrophe at the ends of a file name is not in the name of its sheet', async () => {
  const v = await viewer({ src: 'samples/sample.csv' })
  await v.chooseFile(() => v.menu('Open…'), csv("'Price list'.csv"))
  await v.page.locator('.de-tab[role=tab]', { hasText: 'Price list' }).waitFor()
  expect(await v.page.locator('.de-tab[role=tab]').allInnerTexts()).toEqual(['_Price list_'])
  expect(v.errors).toEqual([])
})
