/** A table pasted into a document as the browser reads it: lists, colors, widths (#747) */
import { expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { bareDocx, para } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer } from './harness'

useBrowser()

test('the table of the issue: numbers and a bullet, colored cells, a wide and a narrow column', async () => {
  const b64 = Buffer.from(await (await bareDocx(para('one'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 800 } })
  await v.selectText('one', 'end')
  await v.page.evaluate(() => {
    const dt = new DataTransfer()
    // (the short form of the background, as pages write it)
    dt.setData('text/html', '<table><colgroup><col style="width:300px"><col style="width:80px"></colgroup><tr><td style="background:#ffff00"><ol><li>Check</li><li>Sign</li></ol></td><td style="background-color:#00ff00"><ul><li>Done</li></ul></td></tr></table>')
    document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertFromPaste', dataTransfer: dt, bubbles: true, cancelable: true, composed: true }))
  })
  await v.page.getByText('Done', { exact: true }).waitFor()
  await v.page.waitForTimeout(300)
  const [a, b] = await v.page.locator('.de-page table').first().locator('td').evaluateAll((tds) => tds.map((td) => ({ w: td.getBoundingClientRect().width, bg: getComputedStyle(td).backgroundColor })))
  expect([a.bg, b.bg]).toEqual(['rgb(255, 255, 0)', 'rgb(0, 255, 0)'])
  expect(a.w / b.w).toBeGreaterThan(3)
  const t = (await docxBlocks((await v.save()).bytes)).find((x): x is Table => x.t === 'tbl')!
  expect(t.rows[0].cells.map((c) => [c.shd, ...c.blocks.map((x) => (x as Paragraph).marker?.text)])).toEqual([['#ffff00', '1.', '2.'], ['#00ff00', '•']])
  expect(v.errors).toEqual([])
})
