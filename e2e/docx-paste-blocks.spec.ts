/** A web page pasted into a document: its nested blocks, a caption, pictures that are only an address (#746) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const b64 = Buffer.from(await (await bareDocx(para('one') + para('two'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 800 } })
  await v.selectText('one', 'end')
  return v
}
const paste = (v: Viewer, html: string) =>
  v.page.evaluate((h) => {
    const dt = new DataTransfer()
    dt.setData('text/html', h)
    dt.setData('text/plain', 'plain')
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
  }, html)
const text = (blocks: any[]): string[] => blocks.map((b) => (b.t === 'p' ? b.runs.map((r: any) => (r.href ? `[${r.text}](${r.href})` : (r.text ?? ''))).join('') : b.rows.map((r: any) => r.cells.map((c: any) => text(c.blocks).join('/')).join('|')).join(';')))

test('a page pasted: no empty paragraphs, the caption, a link for the picture, a message for the one without a text', async () => {
  const v = await open()
  await paste(v, '<div>\n <h3>Head</h3>\n <div><div><p>One</p></div><p>Two</p></div>\n <div><table><caption>Table 1: Sales</caption><tr><td>a</td><td>b</td></tr></table></div>\n <p><img src="https://img.invalid/a.png" alt="Chart"></p><p><img src="https://img.invalid/b.png"></p></div>')
  await v.page.getByText('A picture was left out').waitFor()
  await v.page.waitForTimeout(300)
  expect(text(await docxBlocks((await v.save()).bytes))).toEqual(['oneHead', 'One', 'Two', 'Table 1: Sales', 'a|b', '[Chart](https://img.invalid/a.png)', 'two'])
  expect(v.errors).toEqual([])
})
