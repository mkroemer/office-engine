/** Plain text with a vertical tab, PowerPoint's line break within a paragraph, pasted into a slide and a document (#882) */
import { expect, test } from 'bun:test'
import { strFromU8, unzipSync } from 'fflate'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** the paste the browser makes of plain text (the clipboard itself is one for all that runs) */
const paste = (v: Viewer, text: string) =>
  v.page.evaluate((text) => {
    const dataTransfer = new DataTransfer()
    dataTransfer.setData('text/plain', text)
    document.activeElement!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer, bubbles: true, cancelable: true }))
  }, text)

test('in a slide: a line break, on the slide and in the file; one undo takes the paste back', async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  const title = v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').first()
  await title.click()
  await v.page.locator('.de-txt-edit').waitFor()
  const text = () => v.page.locator('.de-txt-edit').innerText()
  const was = await text()
  await v.page.keyboard.press('ControlOrMeta+a')
  await paste(v, 'North\vSouth\nEast')
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent?.includes('East'))
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForFunction(() => !document.querySelector('.de-txt-edit')?.textContent?.includes('East'))
  expect(await text()).toBe(was)
  await v.page.keyboard.press('ControlOrMeta+a')
  await paste(v, 'North\vSouth\nEast')
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent?.includes('East'))
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  // (the slide is drawn with the new text a moment after the box has gone)
  await v.page.waitForFunction(() => document.querySelector('.de-slide-frame[data-slide="1"] [data-sid]')?.textContent?.includes('East'))
  expect((await title.innerText()).split('\n').filter(Boolean)).toEqual(['North', 'South', 'East'])
  const xml = strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
  expect(xml).toMatch(/<a:t>North<\/a:t><\/a:r><a:br(?:\/>|>.*?<\/a:br>)<a:r>(?:<a:rPr.*?)?<a:t>South<\/a:t><\/a:r>(?:(?!<\/a:p>).)*<\/a:p>/s)
  expect(v.errors).toEqual([])
})

test('in a document the same: Word writes its line breaks this way too', async () => {
  const b64 = Buffer.from(await (await bareDocx(para('Styled'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'a.docx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.selectText('Styled', 'end')
  await paste(v, ' North\vSouth')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('South'))
  const xml = strFromU8(unzipSync((await v.save()).bytes)['word/document.xml'])
  expect(xml.replace(/<w:rPr>.*?<\/w:rPr>/g, '')).toMatch(/North<\/w:t><w:br\/><w:t[^>]*>South/)
  expect(v.errors).toEqual([])
})
