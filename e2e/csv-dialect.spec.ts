/** *Download as* CSV of a CSV that was opened, in the form of that file (#404) */
import { expect, test } from 'bun:test'
import { encoderOf } from '../src/core/textfile'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Params } from './harness'

useBrowser()

const open = (body: Uint8Array, name: string, params: Params = {}) =>
  viewer({ src: `gen/${name}`, name, editable: true, ...params }, { setup: (v) => v.page.route(`**/gen/${name}`, (r) => r.fulfill({ body: Buffer.from(body), contentType: 'application/octet-stream' })) })
const utf8 = (s: string) => new TextEncoder().encode(s)

test('semicolons and decimal commas stay, also in what is typed', async () => {
  const v = await open(utf8('name;price\nAlpha;12,5\n'), 'prices.csv')
  await v.waitShown('B2', '12.5')
  const same = await v.downloadAs('CSV (current sheet)')
  expect([same.name, same.bytes.toString()]).toEqual(['prices.csv', 'name;price\nAlpha;12,5\n'])
  await v.clickCell('A3')
  await v.page.keyboard.type('Beta')
  await v.page.keyboard.press('Tab')
  await v.page.keyboard.type('7.25')
  await v.page.keyboard.press('Enter')
  await v.waitShown('B3', '7.25')
  expect((await v.downloadAs('CSV (current sheet)')).bytes.toString()).toBe('name;price\nAlpha;12,5\nBeta;7,25\n')
  expect(v.errors).toEqual([])
})

test('a file in Windows-1252 is written in it', async () => {
  const bytes = encoderOf('windows-1252')!('Stück;Preis\r\nMüller;12,5\r\n')!
  const v = await open(bytes, 'de.csv')
  await v.waitShown('A2', 'Müller')
  expect([...(await v.downloadAs('CSV (current sheet)')).bytes]).toEqual([...bytes])
  expect(v.errors).toEqual([])
})

test('a workbook shown with decimal commas is written with semicolons and them', async () => {
  const file = new Uint8Array(await (await book({ sheets: [{ name: 'S', rows: rows([['name', 'price'], ['Alpha', 12.5]]) }] })).arrayBuffer())
  const v = await open(file, 'a.xlsx', { locale: 'de-DE' })
  await v.waitShown('B2', '12,5')
  await v.page.locator('.de-bar .de-file').click()
  const got = await v.download(() => v.option(/^CSV/).click())
  expect(got.bytes.toString()).toBe('\uFEFFname;price\r\nAlpha;12,5\r\n')
  expect(v.errors).toEqual([])
})
