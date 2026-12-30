/** The marks of footnotes are counted again when one is taken out (#755) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const point = (n: number) => `<w:p><w:r><w:t>Point ${n}</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${n}"/></w:r></w:p>`
const marks = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-page .de-p')].map((p) => p.textContent!.replace(/[\u200b\ufeff]/g, '')))

test('a paragraph with a footnote deleted: the marks after it count one less, at once; Undo brings them back', async () => {
  const doc = await bareDocx([1, 2, 3].map(point).join(''))
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await doc.arrayBuffer()).toString('base64')}`, name: 'notes.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 800 } })
  await v.page.waitForTimeout(300)
  expect(await marks(v)).toEqual(['Point 11', 'Point 22', 'Point 33'])
  await v.selectText('Point 1', 'start')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.page.keyboard.press('Delete')
  await v.page.waitForTimeout(300)
  expect(await marks(v)).toEqual(['Point 21', 'Point 32'])
  // (the caret is where it was: at the start of what is left)
  await v.page.keyboard.type('My ')
  await v.page.waitForTimeout(300)
  expect(await marks(v)).toEqual(['My Point 21', 'Point 32'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(400)
  expect(await marks(v)).toEqual(['Point 11', 'Point 22', 'Point 33'])
  expect(v.errors).toEqual([])
})
