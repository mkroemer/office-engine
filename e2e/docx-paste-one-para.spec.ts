/** One heading or list item pasted alone into an empty paragraph (#865) */
import { expect, test } from 'bun:test'
import { bareDocx, item, listParts, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const styles = [1, 2].map((n) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:pPr><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>`).join('')
const PARTS = { styles, ...listParts('<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>') }
const serve = async (body: string) => {
  const b64 = Buffer.from(await (await bareDocx(body, PARTS)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
}
const saved = async (v: Viewer) => (await docxParas((await v.save()).bytes)).map((p) => `${p.marker?.text ?? ''}${p.sid === 'Normal' ? '' : (p.sid ?? '')} ${paraText(p)}`)
/** the caret in the empty paragraph `pa`, `html` pasted there */
const paste = async (v: Viewer, pa: number, html: string) => {
  await v.page.locator(`.de-page-inner [data-pa="${pa}"]`).click()
  await v.page.waitForTimeout(120)
  await v.page.evaluate((x) => {
    const dt = new DataTransfer()
    dt.setData('text/html', x)
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
  }, html)
  await v.page.waitForTimeout(300)
}

test('a heading, an item, an item from Word; a word out of a heading, there and here', async () => {
  const v = await serve(para('Above') + para('').repeat(5) + para('Below'))
  await paste(v, 1, '<h2>Head</h2>')
  // (large and bold at once, as the style says)
  expect(await v.page.locator('.de-page-inner [data-pa="1"] [data-o]').first().evaluate((e) => [getComputedStyle(e).fontWeight, Math.round(parseFloat(getComputedStyle(e).fontSize) / parseFloat(getComputedStyle(document.querySelector('.de-page-inner [data-pa="0"] [data-o]')!).fontSize) * 100)])).toEqual(['700', 145])
  await paste(v, 2, '<ul><li>Item</li></ul>')
  await paste(v, 3, "<html><body lang=EN-US><!--StartFragment--><p class=MsoListParagraph style='mso-list:l0 level1 lfo1'><![if !supportLists]><span style='mso-list:Ignore'>·<span>  </span></span><![endif]>Word item<o:p></o:p></p><!--EndFragment--></body></html>")
  await paste(v, 4, '<html><body lang=EN-US><h2><!--StartFragment-->word<!--EndFragment--><o:p></o:p></h2></body></html>')
  expect(await saved(v)).toEqual([' Above', 'Heading2 Head', '• Item', '• Word item', ' word', ' ', ' Below'])
  expect(v.errors).toEqual([])
})

test('copied and pasted with the keys: all of a heading, one word of it, an item', async () => {
  const v = await serve(para('Head line', '<w:pStyle w:val="Heading2"/>') + item('Item') + para('').repeat(3))
  const copyTo = async (text: string, pa: number) => {
    await v.selectText(text)
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.locator(`.de-page-inner [data-pa="${pa}"]`).click()
    await v.page.waitForTimeout(120)
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(300)
  }
  await copyTo('Head line', 2)
  await copyTo('line', 3)
  await copyTo('Item', 4)
  expect(await saved(v)).toEqual(['Heading2 Head line', '• Item', 'Heading2 Head line', ' line', '• Item'])
  expect(v.errors).toEqual([])
})
