/** Delete, and typing, over a table with a page break inside the paragraph the selection ends in (#167) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer } from './harness'

useBrowser()

const cut = '<w:p><w:r><w:t>First</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>Second</w:t></w:r></w:p>'
const small = '<w:pgSz w:w="8000" w:h="4000"/><w:pgMar w:top="1000" w:bottom="1000" w:left="1000" w:right="1000"/>'

for (const [key, middle] of [['Delete', 'Interst'], ['Backspace', 'Interst'], ['X', 'InterXst']] as const)
  test(`${key} over the table: the text and the table go, the text after the page break stays`, async () => {
    const b64 = Buffer.from(await (await bareDocx(para('Intercom') + table([['one', 'two']]) + cut + para('Last'), { sectPr: small })).arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 900 } })
    const lines = (want: string[], tables: number) =>
      v.page.waitForFunction(([w, n]) => JSON.stringify([...document.querySelectorAll<HTMLElement>('.de-page-inner > [data-pa], .de-page-inner > * > [data-pa]:not(td *)')].map((e) => e.textContent)) === JSON.stringify(w) && document.querySelectorAll('.de-page-inner table').length === n, [want, tables] as const)
    await v.selectText('Inter', 'end')
    await v.page.evaluate(() => {
      const el = [...document.querySelectorAll('.de-page-inner [data-pa]')].find((e) => e.textContent === 'First')!
      getSelection()!.extend(document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!, 3)
    })
    await v.page.waitForTimeout(120)
    await v.page.keyboard.press(key)
    await lines([middle, 'Second', 'Last'], 0)
    expect((await docxParas((await v.save()).bytes)).map(paraText)).toEqual([middle, 'Second', 'Last'])
    // (what was typed over it is a step of its own, as over a table without a page break beside it)
    if (key === 'X') await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => document.querySelectorAll('.de-page-inner table').length === 1)
    expect(v.errors).toEqual([])
  })
