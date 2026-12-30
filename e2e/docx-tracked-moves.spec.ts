/** In the viewer, accepting one half of a tracked move accepts the move (#601) */
import { expect, test } from 'bun:test'
import { bareDocx } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer } from './harness'

useBrowser()

const AT = 'w:author="Alice" w:date="2026-12-24T09:00:00Z"'
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const para = (text: string) => `<w:p>${run(text)}</w:p>`
const half = (dir: 'From' | 'To', n: number) =>
  `<w:p><w:pPr><w:rPr><w:move${dir} w:id="${n}" ${AT}/></w:rPr></w:pPr><w:move${dir}RangeStart w:id="${n + 1}" ${AT} w:name="move1"/><w:move${dir} w:id="${n + 2}" ${AT}>${run('Clause two')}</w:move${dir}></w:p><w:move${dir}RangeEnd w:id="${n + 1}"/>`

test('the change at the caret accepted in the old place: the new one is settled with it', async () => {
  const src = await bareDocx(para('One') + half('From', 10) + para('Three') + half('To', 20) + para('Last'))
  const b64 = Buffer.from(await src.arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.page.waitForFunction(() => window.__events.some((e) => e.type === 'load'))
  await v.page.waitForTimeout(300)
  await v.selectText('Clause two', 'end')
  await v.pick('Review changes', 'Accept change')
  await v.page.waitForFunction(() => !document.querySelector('.de-pages [data-tc]'))
  expect((await docxParas((await v.save()).bytes)).map(paraText)).toEqual(['One', 'Three', 'Clause two', 'Last'])
  expect(v.errors).toEqual([])
})
