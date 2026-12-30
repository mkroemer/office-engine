/** The numbers on the page of two lists of one definition, the second restarting at 1 (#750) */
import { expect, test } from 'bun:test'
import { bareDocx, wordPart } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const item = (num: number, text: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${num}"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
const marks = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-p')].map((p) => p.querySelector('.de-marker')?.textContent?.trim() + ' ' + p.querySelector('[data-r], span:not(.de-marker):not(.de-marker *)')!.textContent))

test('the first list goes on from the number the other one reached; so after Enter in it (#750)', async () => {
  const doc = await bareDocx(item(1, 'A') + item(1, 'B') + item(2, 'C') + item(1, 'D') + item(2, 'E'), {
    rels: '<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
    types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
    files: { 'word/numbering.xml': wordPart('numbering', '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>') },
  })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await doc.arrayBuffer()).toString('base64')}`, name: 'lists.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 800 } })
  await v.page.waitForTimeout(300)
  expect(await marks(v)).toEqual(['1. A', '2. B', '1. C', '2. D', '3. E'])
  await v.selectText('C', 'end')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('new')
  await v.page.waitForTimeout(400)
  expect(await marks(v)).toEqual(['1. A', '2. B', '1. C', '2. new', '3. D', '4. E'])
  expect(v.errors).toEqual([])
})
