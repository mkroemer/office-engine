/** A finger on shapes, the web component's typing, keys of other keyboards, and a cut that cannot take all (#226, #382) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const box = (id: number, x: number, y: number, t = '', link = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}">${link}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${e(x)}" y="${e(y)}"/><a:ext cx="${e(200)}" cy="${e(120)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="8899AA"/></a:solidFill></p:spPr>` +
  `${t ? `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p></p:txBody>` : ''}</p:sp>`

/** the sample with `tree` for the shapes of its first slide */
function deck(tree: string) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}

async function open(tree: string, opts: { touch?: boolean } = {}) {
  const file = deck(tree)
  const v = await viewer({ src: 'gen/rework.pptx', editable: true, onSave: true }, { ...opts, setup: (v) => v.page.route('**/gen/rework.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('[data-slide="1"] [data-top]').first().waitFor({ state: 'attached' })
  return v
}
const shape = (v: Viewer, id: number) => v.page.locator(`[data-slide="1"] [data-top="${id}"]`).first()
const frames = (v: Viewer) => v.page.locator('[data-slide="1"] .de-shape-sel')

test('a finger: a tap on a text edits it, a tap on an empty place afterwards moves nothing, nor does a mouse with no button down', async () => {
  const v = await open(box(2, 100, 100, 'tap me') + box(3, 500, 100), { touch: true })
  const was = (await shape(v, 2).boundingBox())!
  await v.page.locator('[data-slide="1"] [data-top="2"] .de-txt span').first().tap()
  await v.page.locator('[data-slide="1"] [contenteditable="true"]').waitFor()
  const slide = (await v.page.locator('[data-slide="1"] .de-slide-inner').boundingBox())!
  await v.page.touchscreen.tap(slide.x + slide.width - 30, slide.y + slide.height - 30)
  await v.page.locator('[data-slide="1"] [contenteditable="true"]').waitFor({ state: 'detached' })
  // a tap on a shape selects it, and neither the next tap nor the mouse takes it along
  await shape(v, 3).tap({ position: { x: 2, y: 2 } })
  await frames(v).first().waitFor()
  const three = (await shape(v, 3).boundingBox())!
  await v.page.mouse.move(slide.x + 50, slide.y + 400, { steps: 5 })
  await v.page.touchscreen.tap(slide.x + slide.width - 30, slide.y + slide.height - 30)
  await v.page.mouse.move(slide.x + 300, slide.y + 300, { steps: 5 })
  await v.page.waitForTimeout(500)
  expect(await shape(v, 3).boundingBox()).toEqual(three)
  expect(await shape(v, 2).boundingBox()).toEqual(was)
  expect(await v.page.locator('.de-band').count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('in <office-viewer> typing on a selected shape goes into its text', async () => {
  const file = deck(box(2, 100, 100, 'web'))
  const v = await viewer({}, { page: 'embed.html', setup: (v) => v.page.route('**/gen/rework.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.evaluate(() => {
    const wc = document.getElementById('wc')!
    wc.style.height = '700px'
    wc.setAttribute('editable', '')
    wc.setAttribute('src', 'gen/rework.pptx')
  })
  const wc = v.page.locator('#wc')
  const two = wc.locator('[data-slide="1"] [data-top="2"]').first()
  await two.waitFor()
  await two.click({ position: { x: 2, y: 2 } })
  await wc.locator('.de-shape-type').waitFor({ state: 'attached' })
  // (a letter at a time: the editor in a shadow root loses its caret between keys typed at once, clicked into or not)
  for (const c of ' typed') {
    await v.page.keyboard.type(c)
    await v.page.waitForTimeout(200)
  }
  await v.page.waitForFunction(() => document.getElementById('wc')!.shadowRoot!.querySelector('[data-slide="1"] [data-top="2"]')!.textContent!.includes('web typed'))
  expect(v.errors).toEqual([])
})

test('Tab past the last shape leaves the slides, and Shift+Tab before the first', async () => {
  const v = await open(box(2, 100, 100, 'one') + box(3, 500, 100))
  const inside = () => v.page.evaluate(() => !!document.activeElement?.closest('.de-scroll'))
  for (const [key, steps] of [['Tab', 2], ['Shift+Tab', 2]] as const) {
    await v.page.locator('.de-scroll').focus()
    for (let i = 0; i < steps; i++) {
      await v.page.keyboard.press(key)
      await frames(v).first().waitFor()
      expect(await inside()).toBe(true)
    }
    await v.page.keyboard.press(key)
    await frames(v).first().waitFor({ state: 'detached' })
    // (Shift+Tab goes to what stands before; Tab forward may pass links of the slides first)
    if (key === 'Shift+Tab') expect(await inside()).toBe(false)
  }
  expect(v.errors).toEqual([])
})

test('a key that types + where a US keyboard has ] does not change the order', async () => {
  const v = await open(box(2, 100, 100) + box(3, 150, 150))
  const order = () => v.page.locator('[data-slide="1"] [data-top]').evaluateAll((els) => [...new Set(els.map((x) => x.getAttribute('data-top')))])
  await shape(v, 2).click({ position: { x: 2, y: 2 } })
  await frames(v).first().waitFor()
  const cdp = await v.ctx.newCDPSession(v.page)
  // (Ctrl/⌘ and + on a German keyboard)
  for (const modifiers of [2, 4]) await cdp.send('Input.dispatchKeyEvent', { type: 'rawKeyDown', modifiers, key: '+', code: 'BracketRight', windowsVirtualKeyCode: 187 })
  await v.page.waitForTimeout(500)
  expect(await order()).toEqual(['2', '3'])
  await v.page.keyboard.press('ControlOrMeta+]')
  await v.page.waitForFunction(() => document.querySelector('[data-slide="1"] [data-top]')?.getAttribute('data-top') === '3')
  expect(v.errors).toEqual([])
})

test('a cut pressed before the shapes are read takes nothing; what a paste could not bring whole stays, and both are said', async () => {
  const macro = '<a:hlinkClick r:id="" action="ppaction://macro?name=x"/>'
  const v = await open(box(2, 100, 100) + box(3, 500, 100, '', macro))
  await shape(v, 2).click({ position: { x: 2, y: 2 } })
  await frames(v).first().waitFor()
  await v.page.waitForTimeout(600)
  // both selected and cut at once: nothing is taken off the slide
  // (in one turn of the page: nothing is read between the two keys)
  await v.page.evaluate(() => {
    const at = document.querySelector('.de-scroll')!
    const mac = navigator.platform.startsWith('Mac')
    at.dispatchEvent(new KeyboardEvent('keydown', { key: 'a', code: 'KeyA', ctrlKey: !mac, metaKey: mac, bubbles: true }))
    at.dispatchEvent(new ClipboardEvent('cut', { bubbles: true, cancelable: true, clipboardData: new DataTransfer() }))
  })
  await v.page.getByText('Press Cut again').waitFor()
  expect(await shape(v, 2).count()).toBe(1)
  // read by now: the plain shape goes, the one with a macro stays
  await v.page.waitForTimeout(600)
  await v.page.keyboard.press('ControlOrMeta+x')
  await shape(v, 2).waitFor({ state: 'detached' })
  await v.page.getByText('stayed on the slide').waitFor()
  expect(await shape(v, 3).count()).toBe(1)
  await v.page.keyboard.press('ControlOrMeta+v')
  await shape(v, 2).waitFor({ state: 'attached' }).catch(() => undefined)
  await v.page.waitForFunction(() => new Set([...document.querySelectorAll('[data-slide="1"] [data-top]')].map((x) => x.getAttribute('data-top'))).size === 2)
  expect(v.errors).toEqual([])
})
