/** A table pasted over a heading chosen with a triple click (#661) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxBlocks, paraText, useBrowser, viewer } from './harness'

useBrowser()

test('the table takes the place of the heading, the text below stays body text', async () => {
  const styles = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>'
  const b64 = Buffer.from(await (await bareDocx(para('First') + para('Title', '<w:pStyle w:val="Heading1"/>') + para('Body text'), { styles })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1200, height: 800 } })
  await v.page.locator('.de-page-inner [data-pa]', { hasText: 'Title' }).first().click({ clickCount: 3, position: { x: 12, y: 8 } })
  await v.page.waitForFunction(() => getSelection()!.toString().trim() === 'Title')
  await v.page.waitForTimeout(100)
  await v.page.evaluate(() => {
    const dt = new DataTransfer()
    dt.setData('text/html', '<table><tr><td>one</td><td>two</td></tr></table>')
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
  })
  await v.page.getByText('two', { exact: true }).waitFor()
  // (the caret is behind the table: what is typed goes there)
  await v.page.keyboard.type('New ')
  const blocks = await docxBlocks((await v.save()).bytes)
  expect(blocks.map((b) => (b.t === 'p' ? `${b.sid === 'Heading1' ? 'H:' : ''}${paraText(b)}` : b.t))).toEqual(['First', 'tbl', 'New Body text'])
  expect(v.errors).toEqual([])
})
