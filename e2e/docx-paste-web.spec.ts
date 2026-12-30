/** A paragraph copied from a web page comes as one paragraph, in a font (#772) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer } from './harness'

useBrowser()

test('three clicks on a web page, copied and pasted with the keys', async () => {
  const b64 = Buffer.from(await (await bareDocx(para('Alpha') + para('') + para('Beta'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  const web = await v.page.context().newPage()
  await web.setContent('<body style="font-family: -apple-system, BlinkMacSystemFont, \'Segoe UI\', Helvetica, Arial, sans-serif"><p>A plain sentence.</p><p>Another one.</p></body>')
  await web.bringToFront()
  await web.locator('p').first().click({ clickCount: 3 })
  await web.keyboard.press('ControlOrMeta+c')
  await v.page.bringToFront()
  await v.page.locator('.de-page-inner [data-pa="1"]').click()
  await v.page.waitForTimeout(150)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForTimeout(400)
  await web.close()
  const paras = await docxParas((await v.save()).bytes)
  expect(paras.map(paraText)).toEqual(['Alpha', 'A plain sentence.', 'Beta'])
  expect((paras[1].runs[0] as { s: { font?: string } }).s.font).toStartWith('"Segoe UI"')
  expect(v.errors).toEqual([])
})
