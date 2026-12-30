/** a text box set to grow with its text (`spAutoFit`) has the height of its text once a line is typed (#381) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const sp = (id: number, [x, y, w, h]: number[], body: string, text: string, fit = '<a:spAutoFit/>', rot = '', algn = 'l', geom = 'rect') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${rot}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill></p:spPr>` +
  `<p:txBody><a:bodyPr${body}>${fit}</a:bodyPr><a:lstStyle/><a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`

const open = (shapes: string) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.replace(/(<p:grpSpPr[^>]*\/>|<\/p:grpSpPr>)[\s\S]*<\/p:spTree>/, (_, pr) => `${pr}${shapes}</p:spTree>`))
  const file = Buffer.from(zipSync(z))
  return viewer({ src: 'gen/fit.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/fit.pptx', (r) => r.fulfill({ body: file })) })
}

/** the size of shape `id` as it is on the slide, px of the slide, and that of its text with the insets (3.6pt above and below) */
const sizes = (v: Viewer, id: number) =>
  v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    const paras = [...el.querySelectorAll<HTMLElement>('.de-txt > div')]
    return { x: el.offsetLeft, y: el.offsetTop, w: el.offsetWidth, h: el.offsetHeight, text: paras.reduce((n, p) => n + p.offsetHeight, 0) + 10 }
  }, id)
const edit = async (v: Viewer, id: number) => {
  await v.page.locator(`.de-slide-frame [data-top="${id}"] .de-txt > div`).first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
}
const lines = async (v: Viewer, n: number) => {
  for (let i = 0; i < n; i++) {
    if (i) await v.page.keyboard.press('Enter')
    await v.page.keyboard.type(`line ${i + 1}`)
  }
}
const grown = async (v: Viewer, id: number, h: number) => {
  await v.page.waitForFunction(([id, h]) => Math.abs(document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!.offsetHeight - h) < 3, [id, h] as const)
  return sizes(v, id)
}
const LINE = 18 * (96 / 72) * 1.2

test('a new text box: six lines, saved; Undo on the slide takes the lines and the height back in one step', async () => {
  const v = await open('')
  await v.pick('Insert', 'Text box')
  await v.page.locator('.de-txt-edit').waitFor()
  const id = await v.page.evaluate(() => Number(document.querySelector('.de-txt-edit')!.closest('[data-top]')!.getAttribute('data-top')))
  const was = await sizes(v, id)
  await lines(v, 6)
  const now = await grown(v, id, LINE * 6 + 10)
  expect(Math.abs(now.h - now.text)).toBeLessThan(4)
  expect([now.x, now.y, now.w]).toEqual([was.x, was.y, was.w])
  await v.page.keyboard.press('Escape')
  const { engine } = await openFile((await v.save()).bytes)
  const slide = (await engine.call('pptx.slide', [0])) as { els: { top?: number; box: { h: number } }[] }
  expect(Math.abs(slide.els.find((e) => e.top === id)!.box.h - now.h)).toBeLessThan(1)
  await v.page.keyboard.press('ControlOrMeta+z')
  expect((await grown(v, id, was.h)).y).toBe(was.y)
  expect(v.errors).toEqual([])
})

test('from the middle or the bottom, turned, and without wrapping; one that does not grow is left', async () => {
  const v = await open(
    sp(901, [60, 200, 200, 40], ' anchor="ctr"', 'middle') + sp(902, [300, 300, 200, 40], ' anchor="b"', 'bottom') + sp(903, [700, 60, 60, 40], ' wrap="none"', 'none', undefined, '', 'ctr') + sp(904, [560, 200, 200, 40], '', 'fixed', '<a:noAutofit/>') + sp(905, [60, 420, 200, 40], '', 'turned', undefined, ' rot="1800000"'),
  )
  const h = LINE * 3 + 10
  for (const [id, y] of [[901, 220 - h / 2], [902, 340 - h]] as const) {
    await edit(v, id)
    await lines(v, 3)
    expect(Math.abs((await grown(v, id, h)).y - y)).toBeLessThan(3)
  }
  await edit(v, 903)
  await v.page.keyboard.type('a line that is wider than its box')
  await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-slide-frame [data-top="903"]')!.offsetWidth > 200)
  const wide = await sizes(v, 903)
  expect(Math.abs(wide.x + wide.w / 2 - 730)).toBeLessThan(2)
  await edit(v, 905)
  await lines(v, 3)
  await grown(v, 905, h)
  await edit(v, 904)
  await lines(v, 3)
  await v.page.waitForTimeout(700)
  expect((await sizes(v, 904)).h).toBe(40)
  expect(v.errors).toEqual([])
})

test('Undo inside the text gives the box the size it had; the caret and an input method are not disturbed', async () => {
  const v = await open(sp(901, [60, 60, 200, 120], '', 'tall box'))
  await edit(v, 901)
  const cdp = await v.ctx.newCDPSession(v.page)
  await cdp.send('Input.imeSetComposition', { text: 'に', selectionStart: 1, selectionEnd: 1 })
  // (longer than the pause after which an edit is written)
  await v.page.waitForTimeout(600)
  await cdp.send('Input.imeSetComposition', { text: '日本', selectionStart: 2, selectionEnd: 2 })
  await cdp.send('Input.insertText', { text: '日本' })
  const one = await v.page.waitForFunction(() => {
    const h = document.querySelector<HTMLElement>('.de-slide-frame [data-top="901"]')!.offsetHeight
    return h < 60 && h
  })
  expect(Number(await one.jsonValue())).toBeGreaterThan(30)
  await v.page.keyboard.type(' ok')
  expect(await v.page.locator('.de-txt-edit').innerText()).toBe('日本 ok')
  expect(await v.page.locator('.de-slide-frame .de-txt-edit').count()).toBe(1)
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('ControlOrMeta+z')
  await grown(v, 901, 120)
  expect(await v.page.locator('.de-txt-edit').innerText()).toBe('tall box')
  expect(v.errors).toEqual([])
})

// (the height of the text rectangle of a box `w` × `h`: of an ellipse 1 / √2 of it; rounded corners take 0.29289 of a
// corner's radius, 1/6 of the shorter side, above and below)
for (const [geom, size, room] of [
  ['ellipse', [220, 60], (_w: number, h: number) => h * Math.SQRT1_2],
  ['roundRect', [300, 50], (w: number, h: number) => h - 2 * 0.29289 * 0.16667 * Math.min(w, h)],
] as const) {
  test(`typed into a ${geom} over several commits: the text ends inside, the height is that of the lines and stays`, async () => {
    const v = await open(sp(901, [200, 40, ...size], ' anchor="ctr"', 'x', undefined, '', 'ctr', geom))
    await edit(v, 901)
    for (let i = 0; i < 8; i++) {
      if (i) await v.page.keyboard.press('Enter')
      await v.page.keyboard.type(`line ${i + 1}`)
      // (longer than the pause after which an edit is written)
      await v.page.waitForTimeout(700)
      const now = await sizes(v, 901)
      // no more room than the lines take, and no less
      expect(Math.abs(now.text - room(now.w, now.h))).toBeLessThan(4)
    }
    const full = await sizes(v, 901)
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(700)
    expect((await sizes(v, 901)).h).toBe(full.h)
    await v.page.keyboard.press('Escape')
    const { engine } = await openFile((await v.save()).bytes)
    const slide = (await engine.call('pptx.slide', [0])) as { els: { top?: number; box: { h: number } }[] }
    expect(Math.abs(slide.els.find((e) => e.top === 901)!.box.h - full.h)).toBeLessThan(1)
    expect(v.errors).toEqual([])
  })
}
