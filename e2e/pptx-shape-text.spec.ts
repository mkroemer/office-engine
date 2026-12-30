/** A selected shape takes typing, F2, and the formats of all its text; a click on its frame selects it (#382) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const xfrm = (x: number, y: number, w: number, h: number, a = 'a:xfrm') => `<${a}><a:off x="${e(x)}" y="${e(y)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/></${a}>`
const para = (t: string, sz = 1800) => `<a:p><a:r><a:rPr lang="en-US" sz="${sz}"/><a:t>${t}</a:t></a:r></a:p>`
const body = (paras: string) => `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paras}</p:txBody>`
const sp = (id: number, x: number, y: number, paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, y, 300, 90)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDDDDD"/></a:solidFill></p:spPr>${body(paras)}</p:sp>`
const cell = (t: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para(t)}</a:txBody><a:tcPr/></a:tc>`
const table = (id: number, y: number) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(100, y, 400, 80, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${e(200)}"/><a:gridCol w="${e(200)}"/></a:tblGrid><a:tr h="${e(40)}">${cell('one')}${cell('two')}</a:tr><a:tr h="${e(40)}">${cell('three')}${cell('four')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

async function open(tree = sp(2, 100, 100, para('Alpha', 1800) + para('Beta', 4000)) + sp(3, 500, 100, para('Gamma')) + table(4, 300)) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/text.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/text.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').first().waitFor({ state: 'attached' })
  return v
}
const shape = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)
/** a click on the frame of the shape: 2 px in from its left side */
async function frame(v: Viewer, id: number, key?: 'Shift') {
  const b = (await shape(v, id).boundingBox())!
  if (key) await v.page.keyboard.down(key)
  await v.page.mouse.click(b.x + 2, b.y + b.height / 2)
  if (key) await v.page.keyboard.up(key)
}
const editing = (v: Viewer) => v.page.locator('.de-txt-edit').count()
/** slide 1 of the file saved now */
async function saved(v: Viewer) {
  await v.page.waitForTimeout(600)
  const n = (await v.events('save')).length
  await v.page.keyboard.press('ControlOrMeta+s')
  const { engine } = await openFile(Buffer.from((await v.waitEvent('save', n + 1)).b64 as string, 'base64'))
  const model = (await engine.call('pptx.slide', [0])) as any
  return {
    /** the runs of each shape or table, as [text, size, bold] */
    runs: (id: number) =>
      model.els
        .filter((x: any) => x.top === id)
        .flatMap((x: any) => (x.t === 'table' ? x.rows.flatMap((r: any) => r.cells.map((c: any) => c.text)) : [x.text]))
        .flatMap((t: any) => t.paras.flatMap((p: any) => p.runs.map((r: any) => [r.text, r.sz, !!r.b]))),
    paras: (id: number) => model.els.find((x: any) => x.top === id).text.paras,
  }
}

test('a click on the frame selects; typing appends, F2 and Enter edit with all selected', async () => {
  const v = await open()
  await frame(v, 2)
  await v.page.locator('.de-shape-sel').waitFor()
  await v.page.waitForTimeout(150)
  expect(await editing(v)).toBe(0)
  await v.page.keyboard.type('s and more')
  await shape(v, 2).locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('Escape')
  expect((await saved(v)).runs(2).map((r: any) => r[0])).toEqual(['Alpha', 'Betas and more'])

  // (the shape is still selected)
  await v.page.keyboard.press('F2')
  await shape(v, 2).locator('.de-txt-edit').waitFor()
  await v.page.waitForTimeout(150)
  await v.page.keyboard.type('New')
  await v.page.keyboard.press('Escape')
  expect((await saved(v)).runs(2).map((r: any) => r[0])).toEqual(['New'])
  await v.page.keyboard.press('Enter')
  await shape(v, 2).locator('.de-txt-edit').waitFor()
  expect(v.errors).toEqual([])
})

test('what an input method composes on a selected shape is all there', async () => {
  const v = await open()
  await frame(v, 3)
  await v.page.locator('.de-shape-type').waitFor({ state: 'attached' })
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-shape-type'))
  const cdp = await v.ctx.newCDPSession(v.page)
  for (const text of ['ｎ', 'に', 'にほ']) await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
  await cdp.send('Input.insertText', { text: '日本' })
  await shape(v, 3).locator('.de-txt-edit').waitFor()
  await v.page.waitForTimeout(150)
  await v.page.keyboard.type('!')
  await v.page.keyboard.press('Escape')
  expect((await saved(v)).runs(3).map((r: any) => r[0]).join('')).toBe('Gamma日本!')
  expect(v.errors).toEqual([])
})

test('bold, size and alignment go to all the text of the selected shapes, a table’s cells too, in one step', async () => {
  const v = await open()
  await frame(v, 2)
  await frame(v, 3, 'Shift')
  await frame(v, 4, 'Shift')
  await v.page.waitForTimeout(150)
  await v.page.keyboard.press('ControlOrMeta+b')
  let d = await saved(v)
  expect([...d.runs(2), ...d.runs(3), ...d.runs(4)].map((r: any) => r[2])).toEqual(Array(7).fill(true))
  // one size larger, each run from its own
  await v.btn('Increase font size').click()
  d = await saved(v)
  const pt = (x: any) => Math.round((x[1] * 100) / 100) / 1
  expect(d.runs(2).map(pt)).toEqual([20, 44])
  expect(d.runs(3).map(pt)).toEqual([20])
  await v.btn('Center').click()
  d = await saved(v)
  expect(d.paras(2).map((p: any) => p.algn)).toEqual(['center', 'center'])
  await v.btn('Undo').click()
  await v.btn('Undo').click()
  await v.btn('Undo').click()
  d = await saved(v)
  expect([...d.runs(2), ...d.runs(3), ...d.runs(4)].map((r: any) => r[2])).toEqual(Array(7).fill(false))
  expect(d.runs(2).map(pt)).toEqual([18, 40])
  expect(v.errors).toEqual([])
})

test('a text formatted as a whole and then edited keeps the format', async () => {
  const v = await open()
  await frame(v, 3)
  await v.page.waitForTimeout(150)
  await v.page.keyboard.press('x')
  await v.page.keyboard.press('Escape')
  await v.page.waitForTimeout(500)
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.waitForTimeout(300)
  await v.page.keyboard.press('y')
  await v.page.keyboard.press('Escape')
  const d = await saved(v)
  expect(d.runs(3).map((r: any) => r[0]).join('')).toBe('Gammaxy')
  expect(d.runs(3).every((r: any) => r[2])).toBe(true)
  expect(v.errors).toEqual([])
})
