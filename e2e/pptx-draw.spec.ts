/** What a slide has is drawn on screen as the file says it (#826, #828 to #832, #836, #885 to #887, #889). */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { png } from '../src/core/pptx/shadow'
import { openFile, SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const xfrm = (x: number, y: number, w: number, h: number, attrs = '') => `<a:xfrm${attrs}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`
const rgb = (hex: string, kids = '') => `<a:srgbClr val="${hex}">${kids}</a:srgbClr>`
const solid = (hex: string) => `<a:solidFill>${rgb(hex)}</a:solidFill>`
const prst = (name: string) => `<a:prstGeom prst="${name}"><a:avLst/></a:prstGeom>`
const run = (t: string, attrs = 'sz="1800"', kids = '') => `<a:r><a:rPr lang="en-US" ${attrs}>${kids}</a:rPr><a:t>${t}</a:t></a:r>`
const para = (runs: string, pPr = '') => `<a:p>${pPr}${runs}</a:p>`
let ids = 1
const sp = (at: string, { fill = '', paras = '', body = '<a:bodyPr/>', geom = prst('rect'), line = '', fx = '' } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${++ids}" name="s${ids}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${at}${geom}${fill}${line}${fx}</p:spPr>` +
  (paras && `<p:txBody>${body}<a:lstStyle/>${paras}</p:txBody>`) + `</p:sp>`

const pic = (at: string, blip = '', fx = '', rid = 'rIdP') =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${++ids}" name="p${ids}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}">${blip}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${at}${prst('rect')}${fx}</p:spPr></p:pic>`

/** a picture of `w` × `h` px: `inside` in an ellipse in the middle, `outside` around it */
async function picture(inside: number[], outside: number[], w = 60, h = 40) {
  const rows = new Uint8Array(h * (1 + w * 4))
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++) rows.set([...(((x - w / 2) / (w * 0.4)) ** 2 + ((y - h / 2) / (h * 0.4)) ** 2 <= 1 ? inside : outside), 255], y * (1 + w * 4) + 1 + x * 4)
  return (await png(w, h, rows)) as Uint8Array<ArrayBuffer>
}

/**
 * The sample deck, its first slide holding only `shapes` over `bg`; `rIdP` is a red ellipse on white, `rIdG` plain
 * green. `at`: the color of the slide at a point, from a picture of it.
 */
async function open(shapes: string, bg = '', setup?: (page: import('playwright-core').Page) => Promise<unknown>) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const s = 'ppt/slides/slide1.xml'
  let xml = strFromU8(z[s]).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${shapes}</p:spTree>`)
  if (bg) xml = xml.replace(/<p:bg>.*<\/p:bg>/s, '').replace(/<p:cSld[^>]*>/, (m) => `${m}<p:bg><p:bgPr>${bg}<a:effectLst/></p:bgPr></p:bg>`)
  z[s] = strToU8(xml)
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  const image = (id: string, to: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${to}"/>`
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', image('rIdP', 'p.png') + image('rIdG', 'g.png') + '</Relationships>'))
  z['ppt/media/p.png'] = await picture([220, 40, 40], [255, 255, 255])
  z['ppt/media/g.png'] = await picture([0, 120, 0], [0, 120, 0])
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/draw.pptx', editable: true, onSave: true }, { setup: async (v) => (await setup?.(v.page), v.page.route('**/gen/draw.pptx', (r) => r.fulfill({ body: file }))) })
  const frame = v.page.locator('.de-slide-frame').first()
  const inner = frame.locator('.de-slide-inner')
  const at = async () => {
    const shot = await decodePng(new Uint8Array(await inner.screenshot()))
    const k = shot.w / (await inner.evaluate((e) => (e as HTMLElement).offsetWidth))
    return (x: number, y: number) => {
      const i = (Math.round(y * k) * shot.w + Math.round(x * k)) * shot.channels
      return [shot.color[i], shot.color[i + 1], shot.color[i + 2]]
    }
  }
  return { v, frame, at }
}

const near = (got: number[], want: number[], by = 12) => expect({ got, near: got.every((c, i) => Math.abs(c - want[i]) <= by) }).toEqual({ got, near: true })
const YELLOW = [255, 255, 0]
const DARK = [192, 0, 0]

describe('gradients (#826)', () => {
  const grad = (path: string, to: string) => `<a:gradFill><a:gsLst><a:gs pos="0">${rgb('FFFF00')}</a:gs><a:gs pos="100000">${rgb('C00000')}</a:gs></a:gsLst><a:path path="${path}"><a:fillToRect ${to}/></a:path></a:gradFill>`
  test('the first color sits in the corner the file names, and a rectangular one runs along the sides', async () => {
    const d = await open(
      sp(xfrm(20, 20, 200, 100), { fill: grad('circle', 'l="0" t="0" r="100000" b="100000"') }) +
        sp(xfrm(240, 20, 200, 100), { fill: grad('circle', 'l="100000" t="100000" r="0" b="0"') }) +
        sp(xfrm(460, 20, 200, 100), { fill: grad('rect', 'l="50000" t="50000" r="50000" b="50000"') }),
    )
    const at = await d.at()
    near(at(23, 23), YELLOW, 25)
    near(at(217, 117), DARK, 25)
    near(at(243, 23), DARK, 25)
    near(at(437, 117), YELLOW, 25)
    // along the sides: a quarter in from the left has the color a quarter down from the top, and each side the last
    near(at(560, 70), YELLOW)
    near(at(510, 70), at(560, 45))
    near(at(510, 70), [224, 128, 0], 20)
    for (const [x, y] of [[461, 70], [658, 70], [560, 21], [560, 118], [462, 23]]) near(at(x, y), DARK, 20)
    expect(d.v.errors).toEqual([])
  })
})

describe('text that is not wrapped (#828)', () => {
  const LABEL = 'A label much longer than its box'
  /** how far the text goes past its box, px of the slide: to the left and to the right */
  const past = (frame: import('playwright-core').Locator) =>
    frame.evaluate((f) =>
      [...f.querySelectorAll<HTMLElement>('.de-el')].map((el) => {
        const range = document.createRange()
        range.selectNodeContents(el.querySelector('.de-txt')!)
        const k = el.getBoundingClientRect().width / el.offsetWidth
        const lines = [...range.getClientRects()].filter((r) => r.width > 0)
        const box = el.getBoundingClientRect()
        return [Math.round((box.left - Math.min(...lines.map((r) => r.left))) / k), Math.round((Math.max(...lines.map((r) => r.right)) - box.right) / k)]
      }),
    )

  test('a longer label runs over on the sides its alignment gives, also as it is typed', async () => {
    const shape = (y: number, algn: string, body = '') => sp(xfrm(400, y, 190, 60), { body: `<a:bodyPr wrap="none"${body}/>`, paras: para(run(LABEL, 'sz="2000"'), `<a:pPr algn="${algn}"/>`) })
    const d = await open(shape(20, 'l') + shape(120, 'ctr') + shape(220, 'r') + shape(320, 'ctr', ' anchorCtr="1"'))
    const [left, centre, right, block] = await past(d.frame)
    expect(left[0]).toBeLessThanOrEqual(0)
    expect(left[1]).toBeGreaterThan(100)
    expect(Math.abs(centre[0] - centre[1])).toBeLessThanOrEqual(2)
    expect(centre[0]).toBeGreaterThan(50)
    expect(right[0]).toBeGreaterThan(100)
    expect(right[1]).toBeLessThanOrEqual(0)
    expect(Math.abs(block[0] - block[1])).toBeLessThanOrEqual(2)
    expect(d.v.errors).toEqual([])
  })
})

describe('typed letters of the Symbol font (#829)', () => {
  test('show as its letters, also while they are edited, and stay the file\'s', async () => {
    const d = await open(sp(xfrm(20, 20, 400, 80), { paras: para(run('a b £ S p', 'sz="2800"', '<a:latin typeface="Symbol" charset="2"/>')) }))
    await expect(d.frame.locator('.de-txt').first().innerText()).resolves.toBe('α β ≤ Σ π')
    await d.v.edit()
    await d.frame.getByText('α β ≤ Σ π').click()
    await d.v.page.locator('.de-txt-edit').waitFor()
    for (let i = 0; i < 12; i++) await d.v.page.keyboard.press('ArrowRight')
    await d.v.page.keyboard.type(' p')
    expect(await d.v.page.locator('.de-txt-edit').innerText()).toBe('α β ≤ Σ π π')
    await d.v.page.keyboard.press('Escape')
    const { engine } = await openFile((await d.v.save()).bytes)
    const slide = (await engine.call('pptx.slide', [0])) as { els: { text?: { paras: { runs: { text: string }[] }[] } }[] }
    expect(slide.els[0].text!.paras[0].runs.map((r) => r.text)).toEqual(['a b £ S p p'])
    expect(d.v.errors).toEqual([])
  })
})

const BLUE = [0, 112, 192]

describe('a color of a picture set transparent (#830)', () => {
  const change = '<a:clrChange><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom><a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>'
  test('shows what is behind it', async () => {
    const d = await open(pic(xfrm(40, 40, 300, 200), change), solid('0070C0'))
    await d.v.page.locator('.de-slide-frame img').first().waitFor()
    await d.v.page.waitForTimeout(300)
    const at = await d.at()
    near(at(50, 50), BLUE)
    near(at(190, 140), [220, 40, 40], 20)
    expect(d.v.errors).toEqual([])
  })

  test('is on the printed page: printing waits for a picture still being painted', async () => {
    // painting that takes its time, so that it is not done when printing starts
    const slow = () => {
      const made = HTMLCanvasElement.prototype.toBlob
      HTMLCanvasElement.prototype.toBlob = function (done, ...rest) {
        setTimeout(() => made.call(this, done, ...rest), 2500)
      }
    }
    const d = await open(pic(xfrm(40, 40, 300, 200), change), solid('0070C0'), (page) => page.addInitScript(slow))
    // headless print is a no-op: what the print frame holds when it is asked to print
    await d.v.page.evaluate(() => {
      new MutationObserver((ms) => {
        for (const n of ms.flatMap((m) => [...m.addedNodes])) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const w = (n as HTMLIFrameElement).contentWindow!
          w.document.execCommand = () => false
          w.print = () => {
            const img = w.document.querySelector('img')
            const c = document.createElement('canvas')
            const g = c.getContext('2d')!
            if (img) g.drawImage(img, 0, 0)
            ;(window as any).__printed = { painting: w.document.querySelectorAll('[data-de-painting]').length, corner: img ? g.getImageData(0, 0, 1, 1).data[3] : -1 }
          }
        }
      }).observe(document.body, { childList: true })
    })
    expect(await d.v.page.locator('.de-slide-frame [data-de-painting]').count()).toBe(1)
    await d.v.menu('Print')
    await d.v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
    // (the white around the ellipse is see-through there too)
    expect(await d.v.page.evaluate(() => (window as any).__printed)).toEqual({ painting: 0, corner: 0 })
    expect(d.v.errors).toEqual([])
  })
})

describe('a see-through picture as a fill or a background (#831)', () => {
  const fill = '<a:blipFill><a:blip r:embed="rIdG"><a:alphaModFix amt="15000"/></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill>'
  const PALE = [217, 235, 217]
  test('is pale behind the text, which is not', async () => {
    const d = await open(
      sp(xfrm(40, 40, 200, 140), { fill, paras: para(run('over', 'sz="4800" b="1"')) }) + sp(xfrm(300, 40, 200, 140), { fill: fill.replace('<a:alphaModFix amt="15000"/>', '<a:grayscl/>') }),
      fill,
    )
    await d.v.page.waitForFunction(() => !document.querySelector('[data-de-painting]'))
    await d.v.page.waitForTimeout(300)
    const at = await d.at()
    near(at(700, 400), PALE)
    // the shape's own picture, as pale, over the background's
    near(at(200, 150), [184, 218, 184])
    near(at(400, 110), [86, 86, 86])
    const text = await d.frame.getByText('over').first().evaluate((e) => getComputedStyle(e).color)
    expect(text).toBe('rgb(0, 0, 0)')
    expect(d.v.errors).toEqual([])
  })
})

describe('text that does not fit in its columns (#836)', () => {
  const items = Array.from({ length: 10 }, (_, i) => para(run(`Item ${i + 1}`))).join('')
  /** for each line of the box, the column it starts in, and how far the lowest goes below the box (px of the slide) */
  const columns = (frame: import('playwright-core').Locator) =>
    frame.evaluate((f) => {
      const el = f.querySelector<HTMLElement>('.de-el')!
      const k = el.getBoundingClientRect().width / el.offsetWidth
      const box = el.getBoundingClientRect()
      const lines = [...el.querySelectorAll('[data-cols] > div')].map((p) => p.getBoundingClientRect())
      return { at: lines.map((r) => Math.floor((r.left - box.left) / k / (el.offsetWidth / 2))), below: (Math.max(...lines.map((r) => r.bottom)) - box.bottom) / k }
    })

  test('there are never more columns than asked for: the text goes on below the box, also as it is typed', async () => {
    const d = await open(sp(xfrm(76, 76, 454, 130), { body: '<a:bodyPr wrap="square" numCol="2" spcCol="360000"/>', paras: items }))
    const first = await columns(d.frame)
    expect(first.at).toEqual([0, 0, 0, 0, 0, 1, 1, 1, 1, 1])
    expect(first.below).toBeGreaterThan(0)
    expect(first.below).toBeLessThan(30)
    await d.v.edit()
    await d.frame.getByText('Item 10').click()
    await d.v.page.locator('.de-txt-edit').waitFor()
    for (let i = 0; i < 8; i++) await d.v.page.keyboard.press('ArrowRight')
    await d.v.page.keyboard.press('Enter')
    await d.v.page.keyboard.type('Item 11')
    await d.v.page.keyboard.press('Enter')
    await d.v.page.keyboard.type('Item 12')
    expect((await columns(d.frame)).at).toEqual([0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 1, 1])
    expect(d.v.errors).toEqual([])
  })
})

describe('the text of a flipped shape (#885)', () => {
  test('is upside down when the shape is flipped vertically, upright when it is turned half round as well', async () => {
    const at = ['', ' flipV="1"', ' rot="10800000"', ' flipV="1" rot="10800000"', ' flipH="1"']
    const d = await open(at.map((a, i) => sp(xfrm(20 + i * 180, 40, 160, 100, a), { fill: solid('DDEEFF'), paras: para(run('top')) })).join(''))
    // where the line stands in its shape as seen: near the top (upright) or near the bottom (upside down), and its turn
    const got = await d.frame.evaluate((f) =>
      [...f.querySelectorAll<HTMLElement>('.de-el')].map((el) => {
        const box = el.getBoundingClientRect()
        const line = el.querySelector('.de-txt span')!.getBoundingClientRect()
        let turn = 0
        for (const e of [el, el.querySelector<HTMLElement>('.de-txt')!]) turn += Number(/rotate\((\d+)deg\)/.exec(e.style.transform)?.[1] ?? 0)
        return [line.top - box.top < box.height / 2 ? 'top' : 'bottom', turn % 360]
      }),
    )
    expect(got).toEqual([['top', 0], ['bottom', 180], ['bottom', 180], ['top', 0], ['top', 0]])
    expect(d.v.errors).toEqual([])
  })
})

describe('outlines, gradient text and underline colors (#886)', () => {
  test('show as the file says them', async () => {
    const red = solid('C00000')
    const grad = `<a:gradFill><a:gsLst><a:gs pos="0">${rgb('FF0000')}</a:gs><a:gs pos="100000">${rgb('0000FF')}</a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>`
    const d = await open(sp(xfrm(20, 20, 800, 300), { paras: para(run('Outline', 'sz="4800"', `<a:ln w="19050">${red}</a:ln><a:noFill/>`)) + para(run('Gradient', 'sz="4800"', grad)) + para(run('Under', 'sz="4800" u="sng"', `<a:uFill>${red}</a:uFill>`)) }))
    const styles = await d.frame.evaluate((f) =>
      [...f.querySelector('.de-txt')!.querySelectorAll('span')].map((e) => {
        const s = getComputedStyle(e)
        return [s.webkitTextFillColor, s.webkitTextStrokeWidth, s.backgroundClip, s.textDecorationColor]
      }),
    )
    const clear = 'rgba(0, 0, 0, 0)'
    expect(styles[0].slice(0, 2)).toEqual([clear, '2px'])
    expect(styles[1].slice(0, 3)).toEqual([clear, '0px', 'text'])
    expect(styles[2].slice(3)).toEqual(['rgb(192, 0, 0)'])
    expect(d.v.errors).toEqual([])
  })
})

describe('picture bullets (#887)', () => {
  test('show in the place of the bullet, the text in line with that after a text bullet', async () => {
    const hung = 'marL="457200" indent="-457200"'
    const d = await open(sp(xfrm(20, 20, 500, 200), { paras: para(run('Picture bullet', 'sz="2800"'), `<a:pPr ${hung}><a:buBlip><a:blip r:embed="rIdG"/></a:buBlip></a:pPr>`) + para(run('Text bullet', 'sz="2800"'), `<a:pPr ${hung}><a:buChar char="•"/></a:pPr>`) }))
    const got = await d.frame.evaluate(async (f) => {
      const img = f.querySelector<HTMLImageElement>('.de-bul img')!
      await img.decode()
      const k = f.querySelector('.de-slide-inner')!.getBoundingClientRect().width / f.querySelector<HTMLElement>('.de-slide-inner')!.offsetWidth
      const texts = [...f.querySelectorAll('.de-txt .de-bul + span')].map((e) => Math.round(e.getBoundingClientRect().left / k))
      const r = img.getBoundingClientRect()
      return { texts, h: r.height / k, w: r.width / k }
    })
    expect(got.texts[0]).toBe(got.texts[1])
    // the picture is 3 : 2, and 0.7 of 28 pt high
    expect(got.h).toBeCloseTo((0.7 * 28 * 4) / 3, 0)
    expect(got.w / got.h).toBeCloseTo(1.5, 1)
    expect(d.v.errors).toEqual([])
  })
})

describe('the text rectangle of a shape (#827)', () => {
  test('keeps the text inside a triangle, a diamond and an ellipse', async () => {
    const d = await open(['triangle', 'diamond', 'ellipse'].map((g, i) => sp(xfrm(20 + i * 250, 40, 225, 190), { geom: prst(g), fill: solid('1F3864'), paras: para(run('Team of the month', 'sz="1200"', solid('FFFFFF')), '<a:pPr algn="ctr"/>'), body: '<a:bodyPr wrap="square" anchor="ctr"/>' })).join(''))
    const outside = await d.frame.evaluate((f) =>
      [...f.querySelectorAll<HTMLElement>('.de-el')].map((el, i) => {
        const box = el.getBoundingClientRect()
        const range = document.createRange()
        range.selectNodeContents(el.querySelector('.de-txt span')!)
        // each corner of each line, as parts of the box: under the triangle's sides, in the diamond, in the ellipse
        return [...range.getClientRects()].flatMap((r) => [[r.left, r.top], [r.right, r.top], [r.left, r.bottom], [r.right, r.bottom]]).filter(([px, py]) => {
          const x = (px - box.left) / box.width - 0.5
          const y = (py - box.top) / box.height - 0.5
          return i === 0 ? Math.abs(x) > (y + 0.5) / 2 + 0.02 : i === 1 ? Math.abs(x) + Math.abs(y) > 0.52 : x * x + y * y > 0.27
        }).length
      }),
    )
    expect(outside).toEqual([0, 0, 0])
    expect(d.v.errors).toEqual([])
  })
})

describe('glow, soft edges and inner shadow (#889)', () => {
  test('are drawn around and inside the outline of a shape and of a picture', async () => {
    const fx = (e: string) => `<a:effectLst>${e}</a:effectLst>`
    const blue = { fill: solid('4472C4') }
    const d = await open(
      sp(xfrm(40, 40, 160, 110), { ...blue, fx: fx(`<a:glow rad="228600">${rgb('FF0000')}</a:glow>`) }) +
        sp(xfrm(280, 40, 160, 110), { ...blue, fx: fx('<a:softEdge rad="190500"/>') }) +
        sp(xfrm(520, 40, 160, 110), { ...blue, fx: fx('<a:innerShdw blurRad="114300" dist="101600" dir="2700000"><a:prstClr val="black"/></a:innerShdw>') }) +
        pic(xfrm(40, 240, 180, 120), '', fx('<a:softEdge rad="190500"/>'), 'rIdG'),
    )
    const at = await d.at()
    const [blueAt, white] = [[68, 114, 196], [255, 255, 255]]
    // the halo: red just outside, gone farther out; the shape itself as it was
    const halo = at(30, 95)
    expect(halo[0] - halo[2]).toBeGreaterThan(60)
    near(at(2, 95), white)
    near(at(120, 95), blueAt)
    // faded at the edge, whole in the middle
    near(at(281, 95), white, 40)
    near(at(360, 95), blueAt)
    // shaded from the top left, where the shadow is cast from
    expect(at(524, 95)[2]).toBeLessThan(110)
    near(at(674, 95), blueAt, 25)
    near(at(41, 300), white, 40)
    near(at(130, 300), [0, 120, 0])
    expect(d.v.errors).toEqual([])
  })
})
