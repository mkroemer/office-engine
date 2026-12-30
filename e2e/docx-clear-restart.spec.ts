/** Clear formatting, and "Restart at 1" of the context menu (#346) */
import { expect, test } from 'bun:test'
import { bareDocx, listParts, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer } from './harness'

useBrowser()

const STYLES = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="22"/></w:rPr></w:style>'
const LOUD = '<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:b/><w:color w:val="FF0000"/><w:sz w:val="40"/><w:highlight w:val="yellow"/></w:rPr>'
const open = async (body: string) => {
  const b64 = Buffer.from(await (await bareDocx(body, { styles: STYLES, ...listParts('<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>') })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 900 } })
}

test('Clear formatting: the font and the size are those of the style again', async () => {
  const v = await open(`<w:p><w:r>${LOUD}<w:t>loud</w:t></w:r></w:p>${para('quiet')}`)
  await v.selectText('loud')
  await v.page.keyboard.press('ControlOrMeta+\\')
  await v.page.waitForFunction(() => {
    const [a, b] = ['loud', 'quiet'].map((t) => {
      const p = [...document.querySelectorAll('.de-page-inner [data-pa]')].find((e) => e.textContent === t)!
      const css = getComputedStyle(document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode()!.parentElement!)
      return [css.fontFamily, css.fontSize, css.fontWeight, css.color, css.backgroundColor].join()
    })
    return a === b
  })
  const { runs } = (await docxParas((await v.save()).bytes))[0]
  expect(runs.length).toBe(1)
  expect((runs[0] as { s: { font?: string; sz?: number } }).s).toMatchObject({ sz: 11, font: expect.stringContaining('Georgia') })
  expect(v.errors).toEqual([])
})

test('Restart at 1 in the context menu: the item is 1, the next one 2; an item that is 1 does not have it', async () => {
  const item = (t: string) => para(t, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
  const v = await open(item('one') + item('two') + para('text') + item('three') + item('four'))
  const marks = (want: string[]) => v.page.waitForFunction((w) => JSON.stringify([...document.querySelectorAll('.de-page-inner .de-marker')].map((e) => e.textContent!.trim())) === w, JSON.stringify(want))
  const menu = async (text: string) => {
    await v.page.getByText(text, { exact: true }).click({ button: 'right' })
    await v.page.getByText('Clear formatting', { exact: true }).waitFor()
  }
  await marks(['1.', '2.', '3.', '4.'])
  await menu('one')
  expect(await v.page.getByText('Restart at 1', { exact: true }).count()).toBe(0)
  await v.page.keyboard.press('Escape')
  await menu('three')
  await v.page.getByText('Restart at 1', { exact: true }).click()
  await marks(['1.', '2.', '1.', '2.'])
  expect((await docxParas((await v.save()).bytes)).map((p) => `${p.marker?.text ?? ''}${paraText(p)}`)).toEqual(['1.one', '2.two', 'text', '1.three', '2.four'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await marks(['1.', '2.', '3.', '4.'])
  expect(v.errors).toEqual([])
})
