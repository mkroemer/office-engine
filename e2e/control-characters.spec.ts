/** Text files with a control character in them, and those that begin with "PK", open (#741). */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = (name: string, text: string) =>
  viewer({ src: `gen/${name}`, name, editable: true, onSave: true }, { setup: (v) => v.page.route(`**/gen/${name}`, (r) => r.fulfill({ body: Buffer.from(text), contentType: 'application/octet-stream' })) })

test('CSV files: a barcode with its separator, a DOS file, a first column PK_ID', async () => {
  let v = await open('scan.csv', 'code,qty\n0108\x1d21A,5\n')
  await v.waitShown('B2', '5')
  expect(await v.shown('A2')).toContain('0108')
  v = await open('dos.csv', 'code,qty\nA1,5\n\x1a')
  await v.waitShown('A2', 'A1')
  expect(await v.shown('A3')).toBe('')
  v = await open('pk.csv', 'PK_ID,Name,Qty\n1,Item,5\n')
  await v.waitShown('A1', 'PK_ID')
  expect(v.errors).toEqual([])
})

test('a Markdown file: a control character is shown, and is in the file after an edit elsewhere', async () => {
  const v = await open('notes.md', 'PKG 0108\x1d21A\n\nlast\n\x1a')
  expect(await v.pagesText()).toContain('PKG 0108␝21A')
  await v.selectText('last', 'end')
  await v.page.keyboard.type(' one')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('last one'))
  expect((await v.save()).bytes.toString('latin1')).toBe('PKG 0108\x1d21A\n\nlast one\n\x1a')
  expect(v.errors).toEqual([])
})
