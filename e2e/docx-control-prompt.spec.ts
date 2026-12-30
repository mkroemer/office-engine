/** What is typed over the prompt of a content control is no prompt: it is shown and saved in the look of the text (#297) */
import { expect, test } from 'bun:test'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { docxParas, runsOf, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const styles = wordPart('styles', '<w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="808080"/></w:rPr></w:style>')
const prompt = '<w:sdt><w:sdtPr><w:id w:val="77"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent><w:p><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>Click to enter a name</w:t></w:r></w:p></w:sdtContent></w:sdt>'
const url = async (b: Blob) => `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await b.arrayBuffer()).toString('base64')}`
/** waits until the second paragraph reads `text` in the color `color` */
const shows = (v: Viewer, text: string, color: string) =>
  v.page.waitForFunction(
    ([text, color]) => {
      const p = document.querySelectorAll<HTMLElement>('.de-page .de-p')[1]
      const span = p && [...p.querySelectorAll('span')].find((x) => x.textContent === text && !x.children.length)
      return !!span && p.textContent?.trim() === text && getComputedStyle(span).color === color
    },
    [text, color] as const,
  )

test('a name typed over the prompt is in the color of the text, on screen and in the saved file, and Undo brings the prompt back', async () => {
  const file = await bareDocx(para('Name') + prompt + para('end'), { files: { 'word/styles.xml': styles } })
  const v = await viewer({ src: await url(file), name: 'form.docx', editable: true, onSave: true })
  await shows(v, 'Click to enter a name', 'rgb(128, 128, 128)')
  await v.selectText('Click to enter a name')
  await v.page.keyboard.type('Ann Lee')
  await shows(v, 'Ann Lee', 'rgb(0, 0, 0)')
  const name = runsOf((await docxParas((await v.save()).bytes))[1])
  expect(name.map((r) => [r.text, r.s.color])).toEqual([['Ann Lee', undefined]])
  await v.page.keyboard.press('ControlOrMeta+z')
  await shows(v, 'Click to enter a name', 'rgb(128, 128, 128)')
  expect(v.errors).toEqual([])
})
