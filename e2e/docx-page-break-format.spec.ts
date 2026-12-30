/** A paragraph command with the caret after a page break inside a paragraph (#168) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer } from './harness'

useBrowser()

test('Center and a list set after the page break change both sides of it, and are saved', async () => {
  const cut = '<w:p><w:r><w:t>First</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>Second</w:t></w:r></w:p>'
  const small = '<w:pgSz w:w="8000" w:h="4000"/><w:pgMar w:top="1000" w:bottom="1000" w:left="1000" w:right="1000"/>'
  const b64 = Buffer.from(await (await bareDocx(cut + para('Last'), { sectPr: small })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 900 } })
  const aligned = (want: string[]) => v.page.waitForFunction((w) => JSON.stringify([...document.querySelectorAll('.de-page-inner [data-pa]')].map((e) => getComputedStyle(e).textAlign.replace(/^(start|left)$/, 'start'))) === JSON.stringify(w), want)
  await v.selectText('Second', 'end')
  await v.btn('Center').click()
  await aligned(['center', 'center', 'start'])
  await v.btn('Bulleted list').click()
  await v.page.locator('.de-page-inner .de-marker').first().waitFor()
  const paras = await docxParas((await v.save()).bytes)
  // (the first part alone has the bullet)
  expect(paras.map((p) => [paraText(p), p.ps.align ?? 'left', p.lst])).toEqual([['First', 'center', 'bullet'], ['Second', 'center', undefined], ['Last', 'left', undefined]])
  await v.page.waitForFunction(() => document.querySelector('button[aria-label^="Bulleted list"]')?.classList.contains('de-tb-on'))
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await aligned(['start', 'start', 'start'])
  expect(v.errors).toEqual([])
})
