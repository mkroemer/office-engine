/** Links and pictures copied from one Markdown file into another keep their titles (#541) */
import { expect, test } from 'bun:test'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = async (name: string, md: string) => {
  const v = await viewer({ src: `gen/${name}`, name, editable: true, onSave: true }, { setup: (v) => v.page.route(`**/gen/${name}`, (r) => r.fulfill({ body: md, contentType: 'text/markdown' })) })
  await v.page.locator('.de-page-inner [data-pa]').first().waitFor()
  return v
}

type V = Awaited<ReturnType<typeof open>>
/** the line of `text` copied */
async function copy(a: V, text: string) {
  await a.selectText(text, 'start')
  await a.page.keyboard.press('Shift+End')
  await a.page.waitForTimeout(150)
  return a.page.evaluate(() => {
    const data = new DataTransfer()
    ;(document.activeElement ?? document.body).dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true, composed: true }))
    return data.getData('text/html')
  })
}
const paste = (b: V, html: string) =>
  b.page.evaluate((h) => {
    const data = new DataTransfer()
    data.setData('text/html', h)
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: data, bubbles: true, cancelable: true, composed: true }))
  }, html)

test('copied in one file, pasted and saved in the other', async () => {
  const a = await open('a.md', '[site](http://e.example "Title") and ![logo](i/l.png "Picture title") here\n')
  const html = await copy(a, 'site')
  expect(html).toContain('title="Title"')
  const b = await open('b.md', 'to\n\nend\n')
  await b.selectText('end', 'end')
  await paste(b, html)
  await b.page.getByText('site').waitFor()
  await b.page.waitForTimeout(200)
  expect((await b.save()).bytes.toString()).toBe('to\n\nend[site](http://e.example "Title") and ![logo](i/l.png "Picture title") here\n')
  expect([...a.errors, ...b.errors]).toEqual([])
})

test('a link that is its own address, between two words', async () => {
  const a = await open('a.md', '[http://a.test](http://a.test "w2")\n')
  const html = await copy(a, 'http://a.test')
  const b = await open('b.md', 'Read  today.\n')
  await b.selectText('Read ', 'end')
  await paste(b, html)
  await b.page.getByText('http://a.test').waitFor()
  await b.page.waitForTimeout(200)
  expect((await b.save()).bytes.toString()).toBe('Read [http://a.test](http://a.test "w2") today.\n')
  expect([...a.errors, ...b.errors]).toEqual([])
})
