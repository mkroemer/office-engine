/** *Duplicate sheet* on the tab of a CSV file's sheet (#739) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = (text: string, props = {}) => viewer({ src: 'gen/a.csv', name: 'a.csv', editable: true, ...props }, { setup: (v) => v.page.route('**/gen/a.csv', (r) => r.fulfill({ body: text, contentType: 'text/csv' })) })
const tab = (v: Viewer, n: number) => v.page.locator('.de-tab[role=tab]').nth(n)
const duplicate = async (v: Viewer, label = 'Duplicate sheet') => {
  await tab(v, 0).click({ button: 'right' })
  await v.page.getByRole('menuitem', { name: label }).click()
}

test('makes a sheet with the same cells, which is shown and edited on its own', async () => {
  const v = await open('a,b\n1,2\n')
  await v.waitShown('B2', '2')
  await duplicate(v)
  await tab(v, 1).waitFor()
  await v.page.waitForFunction(() => document.querySelector('.de-tab[aria-selected=true]')?.textContent === 'a (2)')
  await v.waitShown('B2', '2')
  await v.typeCell('A3', '=A2+B2')
  await v.waitShown('A3', '3')
  await tab(v, 0).click()
  await v.waitShown('B2', '2')
  await v.waitShown('A3', '')
  expect(v.errors).toEqual([])
})

test('says in the language of the viewer why a sheet cannot be duplicated', async () => {
  for (const [texts, label, why] of [['en', 'Duplicate sheet', 'more rows than an Excel sheet'], ['de', 'Blatt duplizieren', 'mehr Zeilen, als ein Excel-Blatt']]) {
    const v = await open('1\n'.repeat(1_048_577), { texts })
    await v.waitShown('A2', '1')
    await duplicate(v, label)
    await v.page.getByText(why).waitFor()
    expect(await v.page.locator('.de-tab[role=tab]').count()).toBe(1)
    await v.ctx.close()
  }
})
