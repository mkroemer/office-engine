/** Commands and clicks on the shapes of a slide, as a user makes them (#816, #817, #819, #815, #879) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const xfrm = (x: number, y: number, w: number, h: number, a = 'a:xfrm', flip = '') => `<${a}${flip}><a:off x="${e(x)}" y="${e(y)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/></${a}>`
const body = (t: string) => `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p>${t ? `<a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>'}</a:p></p:txBody>`
const nv = (id: number) => `<p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
/** a text box */
const text = (id: number, x: number, y: number, t: string) => `<p:sp>${nv(id)}<p:spPr>${xfrm(x, y, 300, 50)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>${body(t)}</p:sp>`
const LINE = '<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>'

/** the sample with `tree` for the shapes of its first slide */
function deck(tree: string) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}

const open = async (file: Buffer, editable = true) => {
  const v = await viewer({ src: 'gen/commands.pptx', editable, onSave: true }, { setup: (v) => v.page.route('**/gen/commands.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').first().waitFor({ state: 'attached' })
  return v
}
const shape = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)
const saved = async (v: Viewer) => {
  const { engine } = await openFile((await v.save()).bytes)
  return (await engine.call('pptx.slide', [0])) as { els: { t: string; top?: number; rows?: { h: number }[]; cols?: number[]; box: { x: number; y: number; w: number; h: number } }[] }
}

const cell = (t: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${t ? `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${t}</a:t></a:r>` : '<a:endParaRPr lang="en-US" sz="1800"/>'}</a:p></a:txBody><a:tcPr/></a:tc>`
const TABLE = (() => {
  const row = (a: string, b: string) => `<a:tr h="${e(110)}">${cell(a)}${cell(b)}</a:tr>`
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(96, 96, 400, 220, 'p:xfrm')}` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${e(200)}"/><a:gridCol w="${e(200)}"/></a:tblGrid>` +
    `${row('One two three four five six seven', 'B')}${row('', '')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  )
})()

test('a table resized takes its columns and rows with it, none lower than its text', async () => {
  const v = await open(deck(TABLE))
  await shape(v, 2).locator('td').nth(1).click()
  await v.page.keyboard.press('Escape')
  const drag = async (dx: number, dy: number) => {
    const at = (await v.page.locator('.de-h-se').boundingBox())!
    const [x, y] = [at.x + at.width / 2, at.y + at.height / 2]
    const was = (await v.page.locator('.de-shape-sel').boundingBox())!.width
    await v.page.mouse.move(x, y)
    await v.page.mouse.down()
    await v.page.mouse.move(x + dx, y + dy, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForFunction((w) => Math.abs(document.querySelector('.de-shape-sel')!.getBoundingClientRect().width - w) > 20, was)
  }
  /** the table on screen is the frame around it */
  const fits = async () => {
    const [frame, table] = [(await v.page.locator('.de-shape-sel').boundingBox())!, (await shape(v, 2).locator('table').boundingBox())!]
    expect(Math.abs(frame.width - table.width)).toBeLessThan(3)
    expect(Math.abs(frame.height - table.height)).toBeLessThan(4)
    return frame
  }
  const was = await fits()
  await drag(120, 180)
  const big = await fits()
  expect(big.height).toBeGreaterThan(was.height + 150)
  // (much smaller: the first row keeps its text, the empty one a line)
  await drag(-(big.width - 120), -(big.height - 10))
  await fits()
  const t = (await saved(v)).els.find((x) => x.top === 2)!
  expect(t.rows![0].h).toBeGreaterThan(80)
  expect(t.rows![1].h).toBeGreaterThan(25)
  expect(t.rows![1].h).toBeLessThan(80)
  expect(Math.abs(t.rows![0].h + t.rows![1].h - t.box.h)).toBeLessThan(0.01)
  expect(Math.abs(t.cols![0] + t.cols![1] - t.box.w)).toBeLessThan(0.01)
  expect(v.errors).toEqual([])
})

test('inside a frame without fill, and beside a line, a click is for the text under it (#819)', async () => {
  const frame = `<p:sp>${nv(5)}<p:spPr>${xfrm(80, 80, 500, 200)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>${LINE}</p:spPr>${body('')}</p:sp>`
  const line = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="6" name="C"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(80, 300, 500, 300, 'a:xfrm', ' flipV="1"')}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${LINE}</p:spPr></p:cxnSp>`
  const v = await open(deck(text(2, 120, 120, 'Under the frame') + text(3, 100, 300, 'Beside the line') + frame + line))
  const caretIn = async (id: number) => {
    const at = (await shape(v, id).locator('[data-pa], .de-txt > div').first().boundingBox())!
    await v.page.mouse.click(at.x + 40, at.y + at.height / 2)
    await shape(v, id).locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-shape-sel').waitFor({ state: 'detached' })
  }
  await caretIn(2)
  await caretIn(3)
  // on the frame's own outline and on the line they are selected (the line a few pixels off its stroke too)
  const f = (await shape(v, 5).boundingBox())!
  await v.page.mouse.click(f.x + f.width / 2, f.y + 1)
  await v.page.locator('.de-shape-sel').waitFor()
  expect(Math.abs((await v.page.locator('.de-shape-sel').boundingBox())!.height - f.height)).toBeLessThan(4)
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('Escape')
  const l = (await shape(v, 6).boundingBox())!
  await v.page.mouse.click(l.x + l.width / 2 + 2, l.y + l.height / 2 + 2)
  await v.page.locator('.de-shape-sel').waitFor()
  expect(Math.abs((await v.page.locator('.de-shape-sel').boundingBox())!.width - l.width)).toBeLessThan(4)
  expect(v.errors).toEqual([])
})

/** where the point (`x`, `y`) of slide 1, in the px of the slide, is on the screen */
const onScreen = (v: Viewer, x: number, y: number) =>
  v.page.locator('.de-slide-frame[data-slide="1"] .de-slide-inner').evaluate(
    (el, [x, y]) => {
      const r = el.getBoundingClientRect()
      const k = r.width / (el as HTMLElement).offsetWidth
      return [r.left + x * k, r.top + y * k, k]
    },
    [x, y],
  )
/** the element a click at (`x`, `y`) of the slide selects, `off` screen px below it (0: none) */
const picks = async (v: Viewer, x: number, y: number, off = 0) => {
  // (a click on the empty corner of the slide lets go of what was selected)
  const [ex, ey] = await onScreen(v, 20, 20)
  await v.page.mouse.click(ex, ey)
  await v.page.locator('.de-shape-sel').waitFor({ state: 'detached' })
  const [sx, sy] = await onScreen(v, x, y)
  await v.page.mouse.click(sx, sy + off)
  await v.page.evaluate(() => new Promise((ok) => requestAnimationFrame(() => requestAnimationFrame(ok))))
  return v.page.evaluate(() => {
    const sel = document.querySelector('.de-shape-sel')?.getBoundingClientRect()
    if (!sel) return 0
    const mid = (r: DOMRect) => [r.left + r.width / 2, r.top + r.height / 2]
    const [x, y] = mid(sel)
    for (const el of document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]')) {
      // (a group's elements share its number: their box together is the group's)
      const all = [...document.querySelectorAll(`.de-slide-frame[data-slide="1"] [data-top="${el.getAttribute('data-top')}"]`)].map((e) => e.getBoundingClientRect())
      const box = new DOMRect(Math.min(...all.map((r) => r.left)), Math.min(...all.map((r) => r.top)))
      box.width = Math.max(...all.map((r) => r.right)) - box.x
      box.height = Math.max(...all.map((r) => r.bottom)) - box.y
      const [bx, by] = mid(box)
      if (Math.abs(bx - x) < 3 && Math.abs(by - y) < 3) return Number(el.getAttribute('data-top'))
    }
    return -1
  })
}
const cxn = (id: number, x: number, y: number, w: number, h: number, attrs = '') =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="C${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(x, y, w, h, 'a:xfrm', attrs)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${LINE}</p:spPr></p:cxnSp>`

test('a rotated, a flipped and a grouped line are selected where they are drawn (#819)', async () => {
  // turned a quarter: drawn upright through (200, 200). Flipped: from bottom left to top right. In a group twice its
  // own space: from (600, 100) to (800, 300).
  const rotated = cxn(2, 50, 200, 300, 0, ' rot="5400000"')
  const flipped = cxn(3, 300, 100, 200, 200, ' flipV="1"')
  const grouped =
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${e(600)}" y="${e(100)}"/><a:ext cx="${e(200)}" cy="${e(200)}"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="${e(100)}" cy="${e(100)}"/></a:xfrm></p:grpSpPr>${cxn(5, 0, 0, 100, 100)}</p:grpSp>`
  const v = await open(deck(rotated + flipped + grouped))
  expect(await picks(v, 200, 300)).toBe(2)
  expect(await picks(v, 300, 200)).toBe(0) // (where it would lie unturned)
  expect(await picks(v, 350, 250)).toBe(3)
  expect(await picks(v, 350, 150)).toBe(0) // (where it would lie unflipped)
  expect(await picks(v, 650, 150)).toBe(4)
  expect(await picks(v, 750, 150)).toBe(0)
  expect(v.errors).toEqual([])
})

test('a thin line is as easy to hit on a slide zoomed out, and a shape whose paths draw no outline keeps its box (#819)', async () => {
  const unlined =
    `<p:sp>${nv(3)}<p:spPr>${xfrm(500, 300, 200, 100)}<a:custGeom><a:pathLst><a:path w="10" h="10" stroke="0"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="0"/></a:lnTo><a:lnTo><a:pt x="10" y="10"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom><a:noFill/>${LINE}</p:spPr></p:sp>`
  const v = await open(deck(cxn(2, 100, 200, 400, 0) + unlined))
  expect(await picks(v, 600, 350)).toBe(3)
  for (let i = 0; i < 12 && (await onScreen(v, 0, 0))[2] > 0.35; i++) await v.btn('Zoom out').click()
  expect((await onScreen(v, 0, 0))[2]).toBeLessThan(0.4)
  expect(await picks(v, 300, 200, 5)).toBe(2)
  expect(await picks(v, 300, 200, 9)).toBe(0)
  expect(await picks(v, 600, 350)).toBe(3)
  expect(v.errors).toEqual([])
})

test('a link to a slide is followed by a click in the viewer, and with Ctrl/Cmd in the editor (#815)', async () => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const run = (t: string, action: string, rId = '') => `<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="${rId}" action="ppaction://${action}"/></a:rPr><a:t>${t}</a:t></a:r></a:p>`
  const box = `<p:sp>${nv(90)}<p:spPr>${xfrm(20, 20, 400, 120)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${run('Back to one', 'hlinksldjump', 'rId90')}${run('On one', 'hlinkshowjump?jump=nextslide')}</p:txBody></p:sp>`
  z['ppt/slides/slide3.xml'] = strToU8(strFromU8(z['ppt/slides/slide3.xml']).replace('</p:spTree>', box + '</p:spTree>'))
  const rels = 'ppt/slides/_rels/slide3.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide1.xml"/></Relationships>'))
  const file = Buffer.from(zipSync(z))
  for (const editable of [false, true]) {
    const v = await open(file, editable)
    const status = (n: number) => v.page.waitForFunction((n) => document.querySelector('.de-status')?.textContent?.startsWith(`Slide ${n} `), n)
    const toThird = async () => {
      await v.page.locator('.de-thumb').nth(2).click()
      await status(3)
    }
    const link = (t: string) => v.page.locator('.de-slide-frame[data-slide="3"] span[data-act]', { hasText: t })
    await toThird()
    await link('Back to one').hover()
    expect(await link('Back to one').getAttribute('title')).toBe('Slide 1')
    if (editable) {
      // a plain click edits the text
      await link('Back to one').click()
      await v.page.locator('.de-slide-frame[data-slide="3"] .de-txt-edit').waitFor()
      await toThird()
    } else expect(await link('Back to one').evaluate((e) => getComputedStyle(e).cursor)).toBe('pointer')
    const mod = editable ? { modifiers: [process.platform === 'darwin' ? 'Meta' : 'Control'] as ('Meta' | 'Control')[] } : {}
    await link('Back to one').click(mod)
    await status(1)
    await toThird()
    await link('On one').click(mod)
    await status(4)
    expect(v.errors).toEqual([])
    await v.page.context().close()
  }
})

test('undo and redo of a shape edit leave the shape selected, so the arrow keys go on moving it (#879)', async () => {
  const v = await open(deck(text(2, 120, 120, 'A box') + text(3, 120, 300, 'Another')))
  const at = () => shape(v, 2).evaluate((e) => (e as HTMLElement).style.left)
  const left = (x: number) => v.page.waitForFunction((x) => (document.querySelector('[data-slide="1"] [data-top="2"]') as HTMLElement).style.left === x, `${x}px`)
  await shape(v, 2).locator('.de-txt > div').click()
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('ArrowRight')
  await left(121)
  const mod = process.platform === 'darwin' ? 'Meta' : 'Control'
  await v.page.keyboard.press(`${mod}+z`)
  await left(120)
  await v.page.locator('.de-shape-sel').waitFor()
  await v.page.keyboard.press(`${mod}+Shift+Z`)
  await left(121)
  await v.page.keyboard.press('ArrowRight')
  await left(122)
  expect(await at()).toBe('122px')
  expect(await v.page.locator('.de-status').first().textContent()).toStartWith('Slide 1 ')
  // taken back to before the shape was there, nothing is selected
  await v.page.keyboard.press(`${mod}+d`)
  await v.page.waitForFunction(() => document.querySelectorAll('[data-slide="1"] [data-top]').length === 3)
  await v.page.keyboard.press(`${mod}+z`)
  await v.page.locator('.de-shape-sel').waitFor({ state: 'detached' })
  expect(v.errors).toEqual([])
})
