/** Text pasted from Word, Excel and web pages, as the browser reads it: heading style, names of colors, alignment, a style sheet in the head (#344) */
import { expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { bareDocx, para } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer } from './harness'

useBrowser()

test('a heading, colors by name, no-break spaces, alignment; cells with the look of the style sheet', async () => {
  const b64 = Buffer.from(await (await bareDocx(para('one') + para(''))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1200, height: 800 } })
  const paste = (html: string) =>
    v.page.evaluate((h) => {
      const dt = new DataTransfer()
      dt.setData('text/html', h)
      document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
    }, html)
  await v.selectText('one', 'end')
  await v.page.keyboard.press('ArrowDown')
  await paste("<h2>Head</h2><p><span style='color:red'>red</span> <span style='background:yellow'>yellow</span></p><p>A&nbsp;&nbsp;&nbsp;&nbsp;B</p><p align=center style='text-align:center'>mid</p>")
  await v.page.getByText('mid', { exact: true }).waitFor()
  await paste('<html><head><style><!--td {font-weight:400;} .xl65 {font-weight:700; background:yellow;}--></style></head><body><table><tr><td class=xl65 align=right>7</td><td>plain cell</td></tr></table></body></html>')
  await v.page.getByText('plain cell', { exact: true }).waitFor()
  const blocks = await docxBlocks((await v.save()).bytes)
  const text = (p: Paragraph) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')
  const paras = blocks.filter((b): b is Paragraph => b.t === 'p')
  const at = (s: string) => paras.find((p) => text(p) === s)!
  expect(at('Head').ps.outline).toBe(1)
  const colors = at('red yellow').runs.flatMap((r) => (r.t === 'text' && r.text.trim() ? [r.s.color, r.s.hl] : []))
  expect(colors).toEqual(['#ff0000', undefined, undefined, '#ffff00'])
  expect(at('A\u00a0\u00a0\u00a0\u00a0B')).toBeTruthy()
  expect(at('mid').ps.align).toBe('center')
  const cells = blocks.find((b): b is Table => b.t === 'tbl')!.rows[0].cells.map((c) => c.blocks[0] as Paragraph)
  expect(cells.map((p) => [p.ps.align, p.runs[0].t === 'text' && !!p.runs[0].s.b])).toEqual([['right', true], [undefined, false]])
  expect(v.errors).toEqual([])
})
