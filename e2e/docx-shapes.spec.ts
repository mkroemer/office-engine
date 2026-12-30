/** Shapes and pictures of a document on screen (#780 #781 #782 #783) */
import { describe, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { documentXml, EMU_CM as CM, geom, group, ln, pic, picture, redBlue, shape, solid, txbx, wsp } from '../test/shapes-fixtures'
import { useBrowser, viewer } from './harness'

useBrowser()

const rect = geom('rect') + solid('FFFFCC') + ln('000000')
const p = (t: string, run: string) => para(t) + `<w:p>${run}</w:p>`
const vml = (shape: string) => `<w:r><w:pict>${shape}</w:pict></w:r>`

const BODY =
  p('turned', shape(2 * CM, 4 * CM, rect, txbx('turned'), '<wps:bodyPr vert="vert270"/>')) +
  p('fixed', shape(4 * CM, 1.5 * CM, rect, txbx(...[1, 2, 3, 4, 5, 6, 7].map((i) => `line ${i}`)), '<wps:bodyPr><a:noAutofit/></wps:bodyPr>')) +
  p('grows', shape(4 * CM, 1 * CM, geom('ellipse') + ln('000000'), txbx('one', 'two', 'three', 'four'), '<wps:bodyPr><a:spAutoFit/></wps:bodyPr>')) +
  p('arrow', shape(8 * CM, 0, geom('straightConnector1') + ln('FF0000', '<a:prstDash val="dash"/><a:tailEnd type="triangle"/>'))) +
  p('ellipse picture', picture(geom('ellipse') + ln('00B050', '', 57150))) +
  p('cropped picture', picture(undefined, '', '<a:srcRect r="50000"/>')) +
  p('vml oval', vml('<v:oval style="width:100pt;height:40pt" fillcolor="#00b050"/>')) +
  p('rule', vml('<v:rect style="width:0;height:1.5pt" o:hr="t" stroked="f"/>')) +
  `<w:p><w:r><w:t>under a line</w:t></w:r>${vml('<v:line from="0,0" to="200pt,0" strokecolor="red" style="position:absolute"/>')}</w:p>` +
  para('end')

async function open() {
  const blob = await bareDocx(BODY, await redBlue())
  const v = await viewer({ editable: true, onSave: true }, { wait: false })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 's.docx' }), b64)
  await v.ready('docx')
  return { v, blob }
}

describe('DOCX shapes on screen', () => {
  test('text boxes keep or take their size, lines and pictures are drawn as the file says', async () => {
    const { v } = await open()
    await v.page.locator('.de-page-inner .de-pic img').first().waitFor()
    const got = await v.page.evaluate(() => {
      const page = document.querySelector('.de-page-inner')!
      const boxes = [...page.querySelectorAll<HTMLElement>('.de-tbox')]
      const frames = boxes.map((b) => b.querySelector<HTMLElement>('.de-tframe')!)
      const marker = page.querySelector('.de-ddgm path[marker-end]')
      const [ellipse, cropped] = [...page.querySelectorAll<HTMLElement>('.de-pic')]
      const float = page.querySelector<HTMLElement>('.de-float')!
      const para = float.closest<HTMLElement>('.de-p')!
      const rule = page.querySelector<HTMLElement>('.de-rule')!
      return {
        writing: getComputedStyle(frames[0]).writingMode,
        fixed: boxes[1].offsetHeight,
        cut: frames[1].scrollHeight > frames[1].clientHeight,
        grown: boxes[2].offsetHeight,
        outline: boxes[2].querySelector<HTMLElement>('.de-draw')!.offsetHeight,
        dash: marker?.getAttribute('stroke-dasharray'),
        clip: ellipse.querySelector<HTMLElement>('div[style*="clip-path"]')?.style.clipPath.slice(0, 5),
        cut2: cropped.querySelector('img')!.offsetWidth / cropped.offsetWidth,
        floatTakes: para.offsetHeight,
        floatAt: float.getBoundingClientRect().top - para.getBoundingClientRect().top,
        rule: rule.offsetWidth / rule.closest<HTMLElement>('.de-p')!.clientWidth,
      }
    })
    expect(got.writing).toBe('sideways-lr')
    // 1.5 cm, whatever its text takes
    expect(got.fixed).toBe(57)
    expect(got.cut).toBe(true)
    // 1 cm in the file: the box and its ellipse are as high as the four lines
    expect(got.grown).toBeGreaterThan(80)
    expect(Math.abs(got.outline - got.grown)).toBeLessThanOrEqual(1)
    expect(got.dash).toBeTruthy()
    expect(got.clip).toBe('path(')
    expect(got.cut2).toBeCloseTo(2, 1)
    // the floating line takes no room: its paragraph is one line high
    expect(got.floatTakes).toBeLessThan(25)
    expect(Math.abs(got.floatAt)).toBeLessThanOrEqual(1)
    expect(got.rule).toBeCloseTo(1, 1)
    expect(v.errors).toEqual([])
  })

  test('a picture cut to a shape is selected by a click, and its drawings are saved as they were', async () => {
    const { v, blob } = await open()
    const frame = v.page.locator('.de-page-inner .de-pic').nth(1)
    await frame.scrollIntoViewIfNeeded()
    await frame.click()
    const handles = v.page.locator('.de-img-sel')
    await handles.waitFor()
    // the handles are round the frame, not round the whole bitmap the crop is taken from
    expect(Math.round((await handles.boundingBox())!.width)).toBe(Math.round((await frame.boundingBox())!.width))
    // text typed beside a drawing writes its paragraph anew
    await v.selectText('under a line', 'end')
    await v.page.keyboard.type(' typed', { delay: 20 })
    await v.page.waitForTimeout(300)
    const saved = await documentXml(new Blob([new Uint8Array((await v.save()).bytes)]))
    const drawings = (xml: string) => xml.match(/<w:(drawing|pict)>.*?<\/w:\1>/g)
    const was = drawings(await documentXml(blob))!
    expect(was).toHaveLength(9)
    expect(drawings(saved)).toEqual(was)
    expect(saved).toContain('typed')
    expect(v.errors).toEqual([])
  })

  test('a picture cut to a shape is copied and pasted as itself', async () => {
    const { v } = await open()
    const pictures = v.page.locator('.de-page-inner .de-pic')
    await pictures.first().scrollIntoViewIfNeeded()
    await pictures.first().click()
    await v.page.locator('.de-img-sel').waitFor()
    await v.page.keyboard.press('ControlOrMeta+c')
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForFunction(() => document.querySelectorAll('.de-page-inner .de-pic').length === 3)
    const xml = await documentXml(new Blob([new Uint8Array((await v.save()).bytes)]))
    expect(xml.match(/prst="ellipse"/g)!.length).toBeGreaterThan(1)
    expect(xml.match(/<pic:pic>/g)).toHaveLength(3)
    expect(v.errors).toEqual([])
  })

  test('floating shapes stand where the page has them, behind or over the text; pictures in groups are shown', async () => {
    const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
    const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'
    const pos = (tag: string, from: string, at: number | string) => `<wp:${tag} relativeFrom="${from}">${typeof at === 'string' ? `<wp:align>${at}</wp:align>` : `<wp:posOffset>${at}</wp:posOffset>`}</wp:${tag}>`
    const anchor = (cx: number, cy: number, uri: string, graphic: string, h: string, v: string, behind = 0) =>
      `<w:r><w:drawing><wp:anchor behindDoc="${behind}" simplePos="0"><wp:simplePos x="0" y="0"/>${h}${v}<wp:extent cx="${cx}" cy="${cy}"/><wp:wrapNone/><wp:docPr id="7" name="A"/><a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
    const one = `<wpg:wgp xmlns:wpg="${WPG}"><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${3 * CM}" cy="${2 * CM}"/><a:chOff x="0" y="0"/><a:chExt cx="${3 * CM}" cy="${2 * CM}"/></a:xfrm></wpg:grpSpPr>${pic(3 * CM, 2 * CM)}</wpg:wgp>`
    const blue = wsp(geom('rect') + solid('0000FF'))
    const body =
      p('page anchored group of a picture', anchor(3 * CM, 2 * CM, WPG, one, pos('positionH', 'page', 10 * CM), pos('positionV', 'page', 6 * CM))) +
      p('behind', anchor(3 * CM, CM, WPS, blue, pos('positionH', 'column', 6 * CM), pos('positionV', 'paragraph', 0), 1)) +
      p('right aligned', anchor(3 * CM, CM / 10, WPS, wsp(geom('line') + ln('FF0000')), pos('positionH', 'margin', 'right'), pos('positionV', 'paragraph', 0))) +
      p('from the page', anchor(3 * CM, CM, WPS, wsp(geom('rect') + solid('FF8800')), pos('positionH', 'page', 16 * CM), pos('positionV', 'margin', 'bottom'))) +
      `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs></w:pPr><w:r><w:t>left</w:t></w:r><w:r><w:tab/></w:r>${picture(undefined, '', '<a:srcRect r="50000"/>')}</w:p>` +
      para('two') + `<w:p>${group(6 * CM, 2 * CM, pic(3 * CM, 2 * CM) + wsp(`<a:xfrm><a:off x="${3 * CM}" y="0"/><a:ext cx="${3 * CM}" cy="${2 * CM}"/></a:xfrm>` + rect))}</w:p>`
    const v = await viewer({ editable: true, onSave: true }, { wait: false, viewport: { width: 1100, height: 1400 } })
    const b64 = Buffer.from(await (await bareDocx(body, await redBlue())).arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 's.docx' }), b64)
    await v.ready('docx')
    await v.page.locator('.de-page-inner .de-pic img').first().waitFor()
    await v.page.waitForTimeout(500)
    const got = await v.page.evaluate(() => {
      const page = document.querySelector('.de-page-inner')!
      const from = page.getBoundingClientRect()
      const z = from.width / (page as HTMLElement).offsetWidth || 1
      const rel = (e: Element) => {
        const r = e.getBoundingClientRect()
        return { x: (r.left - from.left) / z, y: (r.top - from.top) / z, right: (r.right - from.left) / z, bottom: (r.bottom - from.top) / z, w: r.width / z }
      }
      const [behind, line, orange] = [...page.querySelectorAll('.de-float')].map(rel)
      const tabbed = [...page.querySelectorAll('.de-p')].find((p) => p.textContent!.includes('left'))!
      return { behind, line, orange, first: rel(page.querySelector('img')!), tabbed: rel(tabbed.querySelector('.de-pic')!), width: (page as HTMLElement).offsetWidth, height: (page as HTMLElement).offsetHeight }
    })
    const cm = 96 / 2.54
    // (a group of one picture is that picture, in the line as before)
    expect(got.first.w).toBeCloseTo(3 * cm, 0)
    expect(got.behind.x).toBeCloseTo(96 + 6 * cm, 0)
    expect(got.line.right).toBeCloseTo(got.width - 96, 0)
    expect(got.orange.x).toBeCloseTo(16 * cm, 0)
    expect(got.orange.bottom).toBeCloseTo(got.height - 96, 0)
    // the cropped picture ends at the right tab's stop
    expect(got.tabbed.right).toBeCloseTo(96 + 600, 0)
    // behind the text, and over the paper
    const shot = await v.page.locator('.de-page-inner .de-float').first().screenshot()
    const blueSeen = await v.page.evaluate(async (b) => {
      const img = await createImageBitmap(new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]))
      const c = new OffscreenCanvas(img.width, img.height).getContext('2d')!
      c.drawImage(img, 0, 0)
      return [...c.getImageData(img.width >> 1, img.height >> 1, 1, 1).data]
    }, shot.toString('base64'))
    expect(blueSeen.slice(0, 3)).toEqual([0, 0, 255])
    // the group of a picture and a shape is one picture to select, drawn whole
    const whole = v.page.locator('.de-page-inner .de-pic', { has: v.page.locator('.de-dgm') }).last()
    await whole.scrollIntoViewIfNeeded()
    await whole.click({ position: { x: 20, y: 20 } })
    await v.page.locator('.de-img-sel').waitFor()
    expect(Math.round((await v.page.locator('.de-img-sel').boundingBox())!.width)).toBe(Math.round((await whole.boundingBox())!.width))
    await v.page.locator('.de-page').first().screenshot({ path: process.env.SHOT ?? '/dev/null', type: 'png' }).catch(() => {})
    expect(v.errors).toEqual([])
  })

  async function load(body: string) {
    const v = await viewer({ editable: true, onSave: true }, { wait: false, viewport: { width: 1100, height: 1400 } })
    const b64 = Buffer.from(await (await bareDocx(body, await redBlue())).arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 's.docx' }), b64)
    await v.ready('docx')
    await v.page.locator('.de-page-inner .de-pic img').first().waitFor()
    return v
  }

  test('a picture in a frame goes back to its original size, a group has none', async () => {
    const two = group(6 * CM, 2 * CM, pic(3 * CM, 2 * CM) + pic(3 * CM, 2 * CM))
    const v = await load(p('cropped', picture(undefined, '', '<a:srcRect r="50000"/>')) + p('two', two) + para('end'))
    const wide = await v.page.locator('.de-page-inner .de-pic').nth(1).evaluate((e) => (e as HTMLElement).offsetWidth)
    for (const [n, width] of [[0, 60], [1, wide]] as const) {
      const frame = v.page.locator('.de-page-inner .de-pic').nth(n)
      await frame.click({ position: { x: 10, y: 10 } })
      await v.page.locator('.de-img-sel').waitFor()
      await frame.click({ button: 'right', position: { x: 10, y: 10 } })
      await v.page.getByRole('menuitem', { name: 'Original size' }).click()
      await v.page.waitForFunction(([k, w]) => Math.abs(document.querySelectorAll<HTMLElement>('.de-page-inner .de-pic')[k].offsetWidth - w) <= 2, [n, width] as const, { timeout: 3000 })
    }
    await v.page.getByText('A group of pictures has no original size').waitFor()
    expect(v.errors).toEqual([])
  })

  test('a floating shape with text around it takes its room as a picture does: the text is not over it', async () => {
    const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
    const side = (wrap: string) =>
      `<w:r><w:drawing><wp:anchor behindDoc="0" simplePos="0"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${2 * CM}" cy="${3 * CM}"/>${wrap}<wp:docPr id="7" name="A"/><a:graphic><a:graphicData uri="${WPS}">${wsp(geom('rect') + solid('000080'))}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
    const wraps = ['<wp:wrapSquare wrapText="bothSides"/>', '<wp:wrapTight wrapText="right"/>', '<wp:wrapThrough wrapText="right"/>', '<wp:wrapTopAndBottom/>']
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    const b64 = Buffer.from(await (await bareDocx(wraps.map((w, i) => `<w:p>${side(w)}<w:r><w:t>words ${i}</w:t></w:r></w:p>`).join(''))).arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 's.docx' }), b64)
    await v.ready('docx')
    await v.page.locator('.de-page-inner .de-ddgm').first().waitFor()
    await v.page.waitForTimeout(500)
    const got = await v.page.evaluate(() => {
      const page = document.querySelector('.de-page-inner')!
      const shapes = [...page.querySelectorAll('.de-ddgm')].map((e) => e.getBoundingClientRect())
      const words = [...page.querySelectorAll('.de-p')].flatMap((p) => {
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        const out: DOMRect[] = []
        for (let n = walk.nextNode(); n; n = walk.nextNode()) {
          if (!n.textContent!.includes('words')) continue
          const r = document.createRange()
          r.selectNodeContents(n)
          out.push(...r.getClientRects())
        }
        return out
      })
      const over = words.filter((w) => shapes.some((s) => w.left < s.right - 1 && w.right > s.left + 1 && w.top + w.height / 2 > s.top && w.top + w.height / 2 < s.bottom))
      return { shapes: shapes.length, floats: page.querySelectorAll('.de-float').length, words: words.length, over: over.length }
    })
    expect(got).toEqual({ shapes: 4, floats: 0, words: 4, over: 0 })
    expect(v.errors).toEqual([])
  })

  test('what cannot be written of a group or a VML group is not changed on screen, and the reason is said', async () => {
    const vmlGroup = vml('<v:group style="width:200pt;height:100pt" coordsize="4000,2000"><v:shape style="width:2000;height:2000"><v:imagedata r:id="rImg"/></v:shape><v:oval style="left:2000;width:2000;height:2000"/></v:group>')
    const v = await load(p('group', group(6 * CM, 2 * CM, pic(3 * CM, 2 * CM) + pic(3 * CM, 2 * CM))) + p('old', vmlGroup) + para('end'))
    const menu = async (n: number, name: string) => {
      const frame = v.page.locator('.de-page-inner .de-pic').nth(n)
      await frame.click({ position: { x: 10, y: 10 } })
      await v.page.locator('.de-img-sel').waitFor()
      await frame.click({ button: 'right', position: { x: 10, y: 10 } })
      await v.page.getByRole('menuitem', { name }).click()
    }
    let asked = false
    v.page.on('filechooser', () => (asked = true))
    await menu(0, 'Replace image…')
    await v.page.getByText('cannot be given another picture').waitFor()
    const old = v.page.locator('.de-page-inner .de-pic').nth(1)
    const before = (await old.boundingBox())!.width
    await menu(1, 'Original size')
    await v.page.getByText('old-style drawing').waitFor()
    expect((await old.boundingBox())!.width).toBeCloseTo(before, 0)
    expect(asked).toBe(false)
    expect(v.errors).toEqual([])
  })

  test('in a table cell a shape is cut at the edge: the text of the next cell is not under it', async () => {
    const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
    const navy = wsp(geom('rect') + solid('000080'))
    const anchored = `<w:r><w:drawing><wp:anchor behindDoc="0" simplePos="0"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${12 * CM}" cy="${CM}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="7" name="A"/><a:graphic><a:graphicData uri="${WPS}">${navy}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
    const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
    const row = (run: string) => `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(`<w:p>${run}</w:p>`)}${cell(para('next'))}</w:tr></w:tbl>` + para('')
    const v = await viewer({ editable: true, onSave: true }, { wait: false })
    const b64 = Buffer.from(await (await bareDocx(row(shape(12 * CM, CM, geom('rect') + solid('000080'))) + row(anchored))).arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 's.docx' }), b64)
    await v.ready('docx')
    await v.page.locator('.de-page-inner .de-tbl .de-ddgm').first().waitFor()
    await v.page.waitForTimeout(300)
    // what is painted where the next cell stands, beyond the padding of the first
    const tables = v.page.locator('.de-page-inner .de-tbl')
    for (const n of [0, 1]) {
      const next = (await tables.nth(n).locator('td').nth(1).boundingBox())!
      const shot = await v.page.screenshot({ clip: { x: next.x + 40, y: next.y + 2, width: next.width - 42, height: next.height - 4 } })
      const navyPixels = await v.page.evaluate(async (b) => {
        const img = await createImageBitmap(new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]))
        const c = new OffscreenCanvas(img.width, img.height).getContext('2d')!
        c.drawImage(img, 0, 0)
        const d = c.getImageData(0, 0, img.width, img.height).data
        let k = 0
        for (let i = 0; i < d.length; i += 4) if (d[i] < 30 && d[i + 1] < 30 && d[i + 2] > 90 && d[i + 2] < 160) k++
        return k
      }, shot.toString('base64'))
      expect(navyPixels).toBe(0)
    }
    expect(v.errors).toEqual([])
  })

  test('a refused size is no step of the history: Undo takes back what was typed before it', async () => {
    const vmlGroup = vml('<v:group style="width:200pt;height:100pt" coordsize="4000,2000"><v:shape style="width:2000;height:2000"><v:imagedata r:id="rImg"/></v:shape><v:oval style="left:2000;width:2000;height:2000"/></v:group>')
    const v = await load(p('words here', vmlGroup))
    await v.selectText('words here', 'end')
    await v.page.keyboard.type(' typed', { delay: 20 })
    await v.page.getByText('words here typed').waitFor()
    const frame = v.page.locator('.de-page-inner .de-pic').first()
    await frame.click({ position: { x: 10, y: 10 } })
    await v.page.locator('.de-img-sel').waitFor()
    await v.page.getByRole('button', { name: 'Larger' }).click()
    await v.page.getByText('old-style drawing').waitFor()
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => !document.querySelector('.de-page-inner')!.textContent!.includes('typed'), undefined, { timeout: 3000 })
    expect(v.errors).toEqual([])
  })
})
