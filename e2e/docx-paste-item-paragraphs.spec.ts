/** A pasted list item of two paragraphs: the second stands under the text of the first (#339) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer } from './harness'

useBrowser()

test('two paragraphs in an item, a list in it, text after the list', async () => {
  const b64 = Buffer.from(await (await bareDocx(para('Above') + para('') + para('Below'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  await v.page.locator('.de-page-inner [data-pa="1"]').click()
  await v.page.waitForTimeout(150)
  await v.page.evaluate(() => {
    const dt = new DataTransfer()
    dt.setData('text/html', '<ol><li><p>one</p><p>more</p><ul><li><p>in</p></li></ul></li><li><p>two</p></li></ol><p>after</p>')
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
  })
  await v.page.waitForTimeout(400)
  // where the text of each paragraph begins (not its marker)
  const left = (text: string) =>
    v.page.evaluate((t) => {
      const walk = document.createTreeWalker(document.querySelector('.de-page-inner')!, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode())
        if (n.textContent === t) {
          const r = document.createRange()
          r.selectNodeContents(n)
          return Math.round(r.getBoundingClientRect().left)
        }
      return -1
    }, text)
  const [one, more, inner, after, above] = [await left('one'), await left('more'), await left('in'), await left('after'), await left('Above')]
  expect(one).toBeGreaterThan(above)
  expect([more, after]).toEqual([one, above])
  expect(inner).toBeGreaterThan(one)
  expect((await docxParas((await v.save()).bytes)).map((p) => `${p.marker?.text ?? '-'} ${paraText(p)}`)).toEqual(['- Above', '1. one', '- more', '◦ in', '2. two', '- after', '- Below'])
  expect(v.errors).toEqual([])
})
