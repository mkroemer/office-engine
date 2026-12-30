/** a picture copied from a page that is shown, not edited, arrives where it is pasted, or the paste says it did not (#1166) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para } from '../test/docx-builder'
import { geom, picture, redBlue } from '../test/shapes-fixtures'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** a PNG of this size, drawn in the page */
const png = (v: Viewer, w: number, h: number) =>
  v.page.evaluate(
    ([w, h]) => {
      const c = document.createElement('canvas')
      c.width = w!
      c.height = h!
      c.getContext('2d')!.fillRect(10, 10, 60, 40)
      return c.toDataURL('image/png').split(',')[1]!
    },
    [w, h],
  )

/** a message with a picture in its text, shown (not edited) */
async function mail(params: Record<string, string | boolean> = {}, size: [number, number] = [160, 90]) {
  const v = await viewer({ src: 'samples/sample.docx', ...params })
  const data = await png(v, ...size)
  const html = `<p>Before the picture</p><p><img src="data:image/png;base64,${data}" width="160" height="90"></p><p>After it</p>`
  await v.page.evaluate((t) => window.__setProps({ src: new Blob([t]), name: 'note.eml' }), `From: a@example.org\r\nSubject: Note\r\nContent-Type: text/html\r\n\r\n${html}`)
  await v.page.locator('.de-page-inner', { hasText: 'After it' }).locator('img[src^="blob:"]').waitFor()
  await v.page.waitForFunction(() => (document.querySelector('.de-page-inner img') as HTMLImageElement).complete)
  return v
}

/** a document being edited, the caret in it */
async function target() {
  const v = await viewer({ src: 'samples/sample.docx', editable: true })
  await v.ready('docx')
  await v.edit()
  await v.page.locator('.de-page-inner [data-pa="0"]').first().click()
  await v.page.keyboard.press('End')
  return v
}
const pictures = (v: Viewer) => v.page.locator('.de-page-inner img[data-oe-own]').count()
/** what a copy of the selection leaves on the system's clipboard */
async function copy(v: Viewer) {
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.page.keyboard.press('ControlOrMeta+c')
  return v.page.evaluate(async () => {
    for (const item of await navigator.clipboard.read()) if (item.types.includes('text/html')) return (await item.getType('text/html')).text()
    return ''
  })
}
async function pasted(v: Viewer, words: string) {
  await v.page.keyboard.press('ControlOrMeta+v')
  if (words) await v.page.locator('.de-page-inner', { hasText: words }).waitFor()
}
const select = (v: Viewer, what: string) => v.page.evaluate((s) => getSelection()!.selectAllChildren(document.querySelector(s)!.parentElement!), what)

/** each picture in clipboard HTML: its pixels, what is at the four corners (inset), and the size it takes, in px */
const shownOnClipboard = (v: Viewer, html: string) =>
  v.page.evaluate(async (html) => {
    const all = [...new DOMParser().parseFromString(html, 'text/html').querySelectorAll('img')]
    return Promise.all(
      all.map(async (el) => {
        const img = new Image()
        img.src = el.getAttribute('src')!
        await img.decode()
        const [w, h] = [img.naturalWidth, img.naturalHeight]
        const c = new OffscreenCanvas(w, h).getContext('2d')!
        c.drawImage(img, 0, 0)
        const data = c.getImageData(0, 0, w, h).data
        const name = (x: number, y: number) => {
          const [r, , b, a] = data.subarray((y * w + x) * 4)
          return !a ? 'none' : r! > 200 && b! < 60 ? 'red' : b! > 200 && r! < 60 ? 'blue' : 'other'
        }
        const side = (n: 'width' | 'height') => Math.round(parseFloat(el.getAttribute(n) ?? el.style[n]))
        let blue = false
        for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) blue ||= name(x, y) === 'blue'
        return { pixels: [w, h], corners: [name(2, 2), name(w - 3, 2), name(2, h - 3), name(w - 3, h - 3)], blue, size: { w: side('width'), h: side('height') } }
      }),
    )
  }, html)

/** a slide with two paragraphs that have a picture as their bullet and, with `cut`, a picture shown by its left half */
async function slides(params: Record<string, boolean>, cut = true) {
  const emu = (px: number) => px * 9525
  const at = (x: number, y: number, w: number, h: number) => `<a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
  const point = (t: string) => `<a:p><a:pPr marL="457200" indent="-457200"><a:buBlip><a:blip r:embed="rIdR"/></a:buBlip></a:pPr><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p>`
  const text = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${at(20, 20, 500, 200)}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${point('First point')}${point('Second point')}</p:txBody></p:sp>`
  const half = `<p:pic><p:nvPicPr><p:cNvPr id="3" name="p"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdR"/><a:srcRect r="50000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${at(20, 260, 100, 80)}</p:spPr></p:pic>`
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const s = 'ppt/slides/slide1.xml'
  z[s] = strToU8(strFromU8(z[s]!).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${text}${cut ? half : ''}</p:spTree>`))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]!).replace('</Relationships>', '<Relationship Id="rIdR" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/rb.png"/></Relationships>'))
  z['ppt/media/rb.png'] = (await redBlue()).files!['word/media/rb.png'] as (typeof z)[string]
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/copy.pptx', ...params }, { setup: (v) => v.page.route('**/gen/copy.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.waitForFunction((n) => {
    const all = [...document.querySelectorAll<HTMLImageElement>('.de-scroll .de-slide-inner img')].slice(0, n)
    return all.length === n && all.every((i) => i.complete && i.naturalWidth)
  }, cut ? 3 : 2)
  return v
}

describe('a copy of a page that is shown', () => {
  test('a mail: all of it, with its picture, into another document', async () => {
    const v = await mail()
    const to = await target()
    const had = await pictures(to)
    await v.page.locator('.de-page-inner').click()
    await v.page.keyboard.press('ControlOrMeta+a')
    const html = await copy(v)
    expect(html).toContain('src="data:image/png;base64,')
    expect(html).not.toContain('blob:')
    // the page is as it was
    expect(await v.page.locator('.de-page-inner img').getAttribute('src')).toStartWith('blob:')
    await to.page.bringToFront()
    await pasted(to, 'After it')
    await to.page.waitForFunction((n) => document.querySelectorAll('.de-page-inner img[data-oe-own]').length > n, had)
    expect(await pictures(to)).toBe(had + 1)
    expect(await to.page.locator('.de-toast').count()).toBe(0)
    expect([v.errors, to.errors]).toEqual([[], []])
  })

  test('a picture selected alone', async () => {
    const v = await mail()
    await select(v, '.de-page-inner img')
    const html = await copy(v)
    expect(html).toContain('src="data:image/png;base64,')
    const to = await target()
    const had = await pictures(to)
    await pasted(to, '')
    await to.page.waitForFunction((n) => document.querySelectorAll('.de-page-inner img[data-oe-own]').length === n + 1, had)
  })

  for (const [what, params, size] of [
    ['a host that lets nothing be downloaded', { allowDownload: false }, [160, 90]],
    ['a picture too large to take along', {}, [5000, 4000]],
  ] as const) {
    test(`${what}: the text arrives, and the paste says that the picture did not`, async () => {
      const v = await mail(params, [...size])
      await v.page.locator('.de-page-inner').click()
      await v.page.keyboard.press('ControlOrMeta+a')
      expect(await copy(v)).not.toContain('data:image')
      const to = await target()
      const had = await pictures(to)
      await pasted(to, 'After it')
      expect(await to.toast()).toContain('A picture was left out')
      expect(await pictures(to)).toBe(had)
    })
  }

  test('pictures of a document arrive as they are shown: cut, turned, mirrored, in the size of their frames', async () => {
    const cm = (w: number, h: number) => ({ w: Math.round((w * 96) / 2.54), h: Math.round((h * 96) / 2.54) })
    const framed = (attrs: string, crop = '', spPr?: string) => `<w:p>${picture(spPr, '', crop).replace('<a:xfrm>', `<a:xfrm${attrs}>`)}</w:p>`
    const body = para('Before them') + framed('', '<a:srcRect r="50000"/>') + framed(' rot="5400000"') + framed(' flipH="1"') + framed('', '', geom('ellipse')) + para('After them')
    const file = Buffer.from(await (await bareDocx(body, await redBlue())).arrayBuffer()).toString('base64')
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 's.docx' }), file)
    await v.page.locator('.de-page-inner', { hasText: 'After them' }).waitFor()
    await v.page.waitForFunction(() => {
      const all = [...document.querySelectorAll<HTMLImageElement>('.de-page-inner img')]
      return all.length === 4 && all.every((i) => i.complete && i.naturalWidth)
    })
    const drawn = () => v.page.locator('.de-page-inner img').evaluateAll((all) => all.map((i) => [i.getAttribute('src'), i.style.cssText, i.getAttribute('data-oe-frame')]))
    const before = await drawn()
    await v.page.locator('.de-page-inner').first().click()
    await v.page.keyboard.press('ControlOrMeta+a')
    const got = await shownOnClipboard(v, await copy(v))
    const [cut, turned, mirrored, oval] = got
    expect(got.length).toBe(4)
    // the left half alone, stretched over the frame: red everywhere, and as many pixels as it has
    expect(cut).toMatchObject({ pixels: [42, 28], blue: false, size: cm(3, 2) })
    // a quarter turn: as high as it was wide, red above
    expect(turned).toMatchObject({ pixels: [40, 60], size: cm(2, 3), corners: ['red', 'red', 'blue', 'blue'] })
    expect(mirrored).toMatchObject({ corners: ['blue', 'red', 'blue', 'red'] })
    expect(oval!.corners).toEqual(['none', 'none', 'none', 'none'])
    // the page is as it was
    expect(await drawn()).toEqual(before)
    expect(v.errors).toEqual([])
  })

  test('slides: a cut picture arrives cut, and picture bullets are no pictures of it', async () => {
    for (const allowDownload of [true, false]) {
      const v = await slides({ allowDownload })
      await v.page.locator('.de-scroll .de-slide-inner').first().evaluate((el) => getSelection()!.selectAllChildren(el))
      const html = await copy(v)
      expect(html.match(/<img/g)?.length).toBe(1)
      if (allowDownload) expect(await shownOnClipboard(v, html)).toEqual([expect.objectContaining({ blue: false, size: { w: 100, h: 80 } })])
      else expect(html).not.toContain('data:image')
      const to = await target()
      const had = await pictures(to)
      await pasted(to, 'First point')
      if (allowDownload) await to.page.waitForFunction((n) => document.querySelectorAll('.de-page-inner img[data-oe-own]').length === n + 1, had)
      // (the one picture left out, and only that)
      else expect(await to.toast()).toContain('A picture was left out')
    }
    const v = await slides({ allowDownload: false }, false)
    await v.page.locator('.de-scroll .de-slide-inner').first().evaluate((el) => getSelection()!.selectAllChildren(el))
    await copy(v)
    const to = await target()
    await pasted(to, 'First point')
    await to.page.waitForTimeout(500)
    expect(await to.page.locator('.de-toast').count()).toBe(0)
  })

  test('slides: text selected with a picture takes it along', async () => {
    const v = await viewer({ src: 'samples/sample.pptx' })
    const slide = v.page.locator('.de-scroll .de-slide-inner', { has: v.page.locator('img[src^="blob:"]') }).first()
    await slide.scrollIntoViewIfNeeded()
    await v.page.waitForFunction(() => [...document.querySelectorAll<HTMLImageElement>('.de-scroll .de-slide-inner img')].every((i) => i.complete && i.naturalWidth))
    await slide.evaluate((el) => getSelection()!.selectAllChildren(el))
    const html = await copy(v)
    expect(html).toMatch(/<img data-oe-own="[^"]*" src="data:image\/\w+;base64,/)
    expect(html).not.toContain('blob:')
    const to = await target()
    // (the picture of the document itself may go to a page out of view, which shows none)
    const there = () => to.page.locator('.de-page-inner img[data-oe-own]').evaluateAll((all) => all.map((i) => i.getAttribute('data-oe-own')))
    const had = await there()
    await pasted(to, '')
    await to.page.waitForFunction((had) => [...document.querySelectorAll('.de-page-inner img[data-oe-own]')].some((i) => !had.includes(i.getAttribute('data-oe-own'))), had)
  })
})

describe('a copy of a picture out of an editor, for other programs (#1195)', () => {
  test('a document: a cut picture goes without what was cut away, a stretched one with no more pixels than it has', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    const cut = `<w:p>${picture(undefined, '', '<a:srcRect r="50000"/>')}</w:p>`
    const banner = `<w:p>${picture().replace('<a:xfrm>', '<a:xfrm rot="5400000">').replace(/cx="\d+" cy="\d+"/g, `cx="${12 * 360000}" cy="${1.5 * 360000}"`).replace(/r:embed="\w+"/, 'r:embed="rIdBig"')}</w:p>`
    const { files, rels, ...rest } = await redBlue()
    const big = Buffer.from(await png(v, 200, 150), 'base64')
    const extra = '<Relationship Id="rIdBig" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/big.png"/>'
    const file = await bareDocx(para('Before them') + cut + banner + para('After them'), { ...rest, files: { ...files, 'word/media/big.png': big }, rels: `${rels ?? ''}${extra}` })
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 's.docx' }), Buffer.from(await file.arrayBuffer()).toString('base64'))
    await v.page.locator('.de-page-inner', { hasText: 'After them' }).waitFor()
    await v.page.waitForFunction(() => {
      const all = [...document.querySelectorAll<HTMLImageElement>('.de-page-inner img')]
      return all.length === 2 && all.every((i) => i.complete && i.naturalWidth)
    })
    await v.edit()
    await v.page.locator('.de-page-inner').getByText('Before them').click()
    await v.page.keyboard.press('ControlOrMeta+a')
    const [half, turned] = await shownOnClipboard(v, await copy(v))
    expect(half).toMatchObject({ blue: false, size: { w: 113, h: 76 } })
    const [w, h] = turned!.pixels as [number, number]
    expect(h / w).toBeCloseTo(8, 1)
    expect((w * h) / (200 * 150)).toBeCloseTo(1, 1)
    // pasted back it is the whole picture, cut as it was
    await v.page.keyboard.press('ArrowRight')
    await v.page.waitForTimeout(300)
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.page.waitForTimeout(500)
    const xml = await (await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))).text('word/document.xml')
    expect(xml.match(/<pic:pic\b/g)?.length).toBe(4)
    expect(xml.match(/<a:srcRect [^>]*>/g)).toEqual(['<a:srcRect r="50000"/>', '<a:srcRect r="50000"/>'])
    expect(v.errors).toEqual([])
  })

  test('a slide: a cut picture selected as a shape', async () => {
    const v = await slides({ editable: true })
    await v.edit()
    const img = v.page.locator('.de-scroll .de-slide-inner').first().locator('.de-el img[data-oe-frame]')
    await img.click({ position: { x: 20, y: 20 } })
    await v.page.locator('.de-shape-sel').first().waitFor()
    await v.page.waitForTimeout(300)
    expect(await shownOnClipboard(v, await copy(v))).toEqual([expect.objectContaining({ blue: false, size: { w: 100, h: 80 } })])
    expect(v.errors).toEqual([])
  })
})
