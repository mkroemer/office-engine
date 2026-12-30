/** text dragged on a slide is moved, never lost */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const para = (text: string) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p>`
const box = (id: number, y: number, paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="T${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="${y * 9525}"/><a:ext cx="6000000" cy="1600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>`

/** the sample's first slide with these boxes in place of its own shapes, the first one's text entered */
async function open(...boxes: string[]) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + boxes.join('') + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/drag-text.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/drag-text.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-ebar').waitFor()
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="10"]').click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-txt-edit'))
  return v
}
const texts = async (v: Viewer) => [...strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml']).matchAll(/<a:p>([^]*?)<\/a:p>/g)].map((m) => [...m[1].matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((t) => t[1]).join(''))
/** where the character `o` of the text node holding `t` is */
const point = (v: Viewer, t: string, o: number) =>
  v.page.evaluate(([t, o]) => {
    const w = document.createTreeWalker(document.querySelector('.de-txt-edit')!, NodeFilter.SHOW_TEXT)
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const at = n.textContent!.indexOf(t as string)
      if (at < 0) continue
      const r = document.createRange()
      r.setStart(n, at + (o as number))
      r.setEnd(n, at + (o as number) + 1)
      const b = r.getBoundingClientRect()
      return { x: b.x + 1, y: b.y + b.height / 2 }
    }
    throw new Error(`no text ${t}`)
  }, [t, o] as const)
const select = async (v: Viewer, a: string, ao: number, b = a, bo = ao) => {
  await v.page.evaluate(([a, ao, b, bo]) => {
    const find = (t: string) => {
      const w = document.createTreeWalker(document.querySelector('.de-txt-edit')!, NodeFilter.SHOW_TEXT)
      for (let n = w.nextNode(); n; n = w.nextNode()) if (n.textContent!.includes(t)) return [n, n.textContent!.indexOf(t)] as const
      throw new Error(`no text ${t}`)
    }
    const x = find(a as string)
    const y = find(b as string)
    getSelection()!.setBaseAndExtent(x[0], x[1] + (ao as number), y[0], y[1] + (bo as number))
  }, [a, ao, b, bo] as const)
  await v.page.waitForTimeout(200)
}
async function drag(v: Viewer, from: { x: number; y: number }, to: { x: number; y: number }) {
  await v.page.mouse.move(from.x, from.y)
  await v.page.mouse.down()
  // (Chromium on a Mac takes a move at once for a new selection, not a drag)
  await v.page.waitForTimeout(300)
  await v.page.mouse.move(from.x + 8, from.y, { steps: 3 })
  await v.page.mouse.move(to.x, to.y, { steps: 8 })
  await v.page.mouse.up()
  await v.page.waitForTimeout(900)
}
const undo = async (v: Viewer) => {
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(900)
}

test('a word dragged within its line on a slide is moved, in one step; into itself, nothing', async () => {
  const v = await open(box(10, 100, para('one two three four') + para('next')))
  await select(v, 'one', 4, 'one', 8)
  await drag(v, await point(v, 'one', 5), await point(v, 'one', 17))
  const moved = await texts(v)
  expect(moved).toEqual(['one three foutwo r', 'next'])
  await undo(v)
  expect(await texts(v)).toEqual(['one two three four', 'next'])
  await select(v, 'one', 4, 'one', 8)
  await drag(v, await point(v, 'one', 5), await point(v, 'one', 7))
  expect(await texts(v)).toEqual(['one two three four', 'next'])
  expect(v.errors).toEqual([])
})

test('lines dragged below another on a slide are still there, and one Undo puts them back', async () => {
  const v = await open(box(10, 100, para('Apple') + para('Pear') + para('Target line')))
  const before = await texts(v)
  await select(v, 'Apple', 0, 'Pear', 4)
  await drag(v, await point(v, 'Pear', 2), await point(v, 'Target', 6))
  expect((await texts(v)).join('|')).toBe('|TargetApple|Pear line')
  await undo(v)
  expect(await texts(v)).toEqual(before)
  expect(v.errors).toEqual([])
})

test('text dragged from one box of a slide to another stays where it was', async () => {
  const v = await open(box(10, 100, para('first box words')), box(11, 350, para('second box')))
  const before = await texts(v)
  await select(v, 'first', 0, 'first', 5)
  const to = (await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="11"]').boundingBox())!
  await drag(v, await point(v, 'first', 2), { x: to.x + 40, y: to.y + 20 })
  expect(await texts(v)).toEqual(before)
  expect(v.errors).toEqual([])
})
