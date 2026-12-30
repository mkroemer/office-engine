/** Find and Replace over the whole text of a link: it stays a link (#1262) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const link = (text: string) => `<w:hyperlink r:id="rL">${run(text, '<w:color w:val="0563C1"/><w:u w:val="single"/>')}</w:hyperlink>`
const p = (...inner: string[]) => `<w:p>${inner.join('')}</w:p>`
const RELS = '<Relationship Id="rL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>'
/** the pieces of text drawn as links (while editing they are no <a>) */
const links = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page-inner [data-o]')].filter((x) => getComputedStyle(x).color === 'rgb(5, 99, 193)').map((x) => x.textContent))

const open = async () => {
  const b64 = Buffer.from(await (await bareDocx(p(run('From '), link('North Mill'), run('.')) + p(link('the page of North Mill')) + p(run('Contact: '), link('North Mill')), { rels: RELS })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'links.docx', editable: true }, { viewport: { width: 1400, height: 800 } })
}

test('a spelling chosen in the menu of the browser for all of the text of a link: still a link', async () => {
  const v = await open()
  await v.page.locator('.de-page-inner [data-pa="2"]').click()
  await v.page.keyboard.press('End')
  for (let i = 0; i < 10; i++) await v.page.keyboard.press('Shift+ArrowLeft')
  await v.page.waitForFunction(() => getSelection()?.toString() === 'North Mill')
  await v.page.evaluate(() => document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertReplacementText', data: 'Northern Mill', bubbles: true, cancelable: true })))
  await v.page.waitForFunction(() => document.querySelector('.de-page-inner [data-pa="2"]')?.textContent === 'Contact: Northern Mill')
  expect(await links(v)).toEqual(['North Mill', 'the page of North Mill', 'Northern Mill'])
  expect(v.errors).toEqual([])
})

test('Replace, then All: the links have the new text; what is typed after the last one is no link', async () => {
  const v = await open()
  await v.page.locator('.de-page [data-pa]').first().click()
  expect(await links(v)).toEqual(['North Mill', 'the page of North Mill', 'North Mill'])
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.getByLabel('Find', { exact: true }).fill('North Mill')
  await v.btn('Replace').click()
  await v.page.getByLabel('Replace with').fill('South Mill')
  const press = (text: string) => v.page.locator('.de-find').getByText(text, { exact: true }).click()
  const count = (text: string) => v.page.waitForFunction((t) => document.querySelector('.de-find-count')?.textContent === t, text)
  await count('1 / 3')
  await press('Replace')
  await count('1 / 2')
  expect(await links(v)).toEqual(['South Mill', 'the page of North Mill', 'North Mill'])
  await press('All')
  await count('0 / 0')
  expect(await links(v)).toEqual(['South Mill', 'the page of South Mill', 'South Mill'])
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-page-inner [data-pa="2"]').click()
  await v.page.keyboard.press('End')
  await v.page.keyboard.type(' now')
  await v.page.waitForFunction(() => document.querySelector('.de-page-inner [data-pa="2"]')?.textContent === 'Contact: South Mill now')
  expect(await links(v)).toEqual(['South Mill', 'the page of South Mill', 'South Mill'])
  expect(v.errors).toEqual([])
})
