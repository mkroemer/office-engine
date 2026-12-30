/** The check boxes and drop-down lists of a form in the page: shown, edited around and saved (#210) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { useBrowser, viewer } from './harness'

useBrowser()

const begin = (data: string) => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData>${data}</w:ffData></w:fldChar></w:r>`
const rest = (code: string) => `<w:r><w:instrText> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`
const TICKED = begin('<w:checkBox><w:default w:val="1"/></w:checkBox>') + rest('FORMCHECKBOX')
const GREEN = begin('<w:ddList><w:result w:val="1"/><w:listEntry w:val="Red"/><w:listEntry w:val="Green"/></w:ddList>') + rest('FORMDROPDOWN')
const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`

test('a ticked box and the chosen entry are shown; the text beside them is edited, the fields are saved as they were (#210)', async () => {
  const b64 = Buffer.from(await (await bareDocx(`<w:p>${TICKED}${text(' I agree to the terms')}</w:p><w:p>${text('Color: ')}${GREEN}${text(' please')}</w:p>`)).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const lines = v.page.locator('.de-page .de-p')
  expect(await lines.allInnerTexts()).toEqual(['☒ I agree to the terms', 'Color: Green please'])
  await v.selectText(' I agree', 'start')
  await v.page.keyboard.type(' yes,')
  await v.page.waitForFunction(() => document.querySelector('.de-page .de-p')?.textContent?.includes('☒ yes, I agree'))
  const xml = await (await ZipArchive.open(new BlobSource(new Blob([new Uint8Array((await v.save()).bytes)])))).text('word/document.xml')
  expect(xml).toContain(TICKED)
  expect(xml).toContain(GREEN)
  // one step of Backspace takes the list, and one of Undo brings it back
  await v.selectText(' please', 'start')
  await v.page.keyboard.press('Backspace')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-p')[1]?.textContent === 'Color:  please')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-p')[1]?.textContent === 'Color: Green please')
  expect(v.errors).toEqual([])
})
