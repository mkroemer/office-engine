/** A list moved to the third level, downloaded as Markdown, is a list when that file is opened (#858) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const lvl = [0, 1, 2, 3].map((l) => `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:left="${720 * (l + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join('')
const PARTS = {
  files: { 'word/numbering.xml': `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0">${lvl}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>` },
  rels: '<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
  types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
}
const item = (text: string, level: number) => para(text, `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr>`)
const url = (type: string, bytes: Uint8Array) => `data:${type};base64,${Buffer.from(bytes).toString('base64')}`

test('downloaded, and opened again: a list with its inner item', async () => {
  const bytes = await (await bareDocx(para('Notes') + item('first point', 2) + item('inner', 3) + item('second point', 2) + para('Next paragraph.'), PARTS)).arrayBuffer()
  const v = await viewer({ src: url('application/vnd.openxmlformats-officedocument.wordprocessingml.document', new Uint8Array(bytes)), name: 'list.docx', editable: true })
  const { text, bytes: md } = await v.downloadAs('Markdown')
  expect(text).toBe('Notes\n\n- first point\n   - inner\n- second point\n\nNext paragraph.\n')
  const w = await viewer({ src: url('text/markdown', md), name: 'list.md', editable: true })
  await w.page.locator('.de-page-inner', { hasText: 'Next paragraph.' }).first().waitFor()
  const left = (words: string) => w.page.locator('.de-page-inner .de-p', { hasText: words }).last().evaluate((p) => parseFloat(getComputedStyle(p).marginLeft) || parseFloat(getComputedStyle(p).paddingLeft))
  const [first, inner, second, next] = [await left('first point'), await left('inner'), await left('second point'), await left('Next paragraph.')]
  expect(first).toBeGreaterThan(next)
  expect(inner).toBeGreaterThan(first)
  expect(second).toBe(first)
  expect([...v.errors, ...w.errors]).toEqual([])
})
