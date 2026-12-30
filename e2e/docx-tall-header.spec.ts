/** Headers and footers taller than their margin (#205): the text of the page starts below the one and ends above the other. */
import { describe, expect, test } from 'bun:test'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const lines = (n: number, t: string) => Array.from({ length: n }, (_, i) => para(`${t} ${i + 1}`)).join('')
const spaced = (before: number, after: number, t = 'Space') => `<w:p><w:pPr><w:spacing w:before="${before}" w:after="${after}"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`
const ref = (id: string, type = 'default') => `<w:${id[0] === 'h' ? 'header' : 'footer'}Reference w:type="${type}" r:id="${id}"/>`
const paper = (margin = 1440) => `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="${margin}" w:right="1440" w:bottom="${margin}" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`

/** a document with these header (`h…`) and footer (`f…`) parts */
const build = (body: string, hf: Record<string, string>, sectPr: string, settings?: string) =>
  bareDocx(body, {
    sectPr,
    ...(settings ? { settings } : {}),
    files: Object.fromEntries(Object.entries(hf).map(([id, inner]) => [`word/${id}.xml`, wordPart(id[0] === 'h' ? 'hdr' : 'ftr', inner)])),
    rels: Object.keys(hf).map((id) => `<Relationship Id="${id}" Type="${REL}/${id[0] === 'h' ? 'header' : 'footer'}" Target="${id}.xml"/>`).join(''),
  })

async function open(blob: Blob, params: Record<string, unknown> = {}, css = '') {
  const body = Buffer.from(await blob.arrayBuffer())
  const v = await viewer({ src: 'gen/tall.docx', controller: true, ...params }, {
    viewport: { width: 1100, height: 760 },
    setup: async (v) => {
      await v.page.route('**/gen/tall.docx', (r) => r.fulfill({ body }))
      if (css) await v.page.addInitScript((css) => addEventListener('DOMContentLoaded', () => document.head.insertAdjacentHTML('beforeend', `<style id="host">${css}</style>`)), css)
    },
    wait: !css,
  })
  await v.page.waitForFunction(() => window.__events?.some((e) => e.type === 'load'))
  return v
}
type V = Awaited<ReturnType<typeof viewer>>

/** page `n`: its height, where its header ends, its text starts and ends, its footer starts (px at zoom 1), its first line */
async function look(v: V, n: number) {
  await v.page.evaluate((n) => window.__ctl.gotoPage(n), n)
  await v.page.locator(`.de-page[data-page="${n}"] .de-page-body`).waitFor()
  return v.page.locator(`.de-page[data-page="${n}"]`).evaluate((pg) => {
    const top = pg.getBoundingClientRect().top
    const scale = pg.getBoundingClientRect().width / 816
    const at = (y: number) => (y - top) / scale
    const parts = [...pg.querySelectorAll('.de-hf')].map((e) => e.getBoundingClientRect())
    const body = pg.querySelector('.de-page-body')!
    const r = body.getBoundingClientRect()
    return {
      height: Math.round(at(pg.getBoundingClientRect().bottom)),
      head: Math.max(0, ...parts.filter((p) => at(p.top) < 400).map((p) => at(p.bottom))),
      top: at(r.top), bottom: at(r.bottom),
      foot: Math.min(1056, ...parts.filter((p) => at(p.top) >= 400).map((p) => at(p.top))),
      first: body.textContent!.trim().slice(0, 7),
    }
  })
}
const pageCount = (v: V) => v.page.evaluate(() => window.__ctl.snapshot().page!.count)
const TALL = { h1: lines(6, 'Head'), f1: lines(6, 'Foot') }

describe('docx headers and footers taller than their margin', () => {
  test('the text of every page starts below the header and ends above the footer', async () => {
    const v = await open(await build(lines(120, 'Body'), TALL, ref('h1') + ref('f1') + paper()))
    const n = await pageCount(v)
    expect(n).toBeGreaterThan(1)
    for (let i = 1; i <= n; i++) {
      const p = await look(v, i)
      expect(p.head).toBeGreaterThan(97)
      expect(Math.abs(p.top - p.head)).toBeLessThan(1)
      expect(p.bottom).toBeLessThan(p.foot + 1)
      expect(p.height).toBe(1056)
    }
    expect(v.errors).toEqual([])
  })

  test('each page by its own header: first page, even pages, the next section', async () => {
    const hf = { h1: lines(7, 'Head'), h2: lines(14, 'First'), h3: lines(1, 'Even'), h4: lines(10, 'Next') }
    const first = `<w:p><w:pPr><w:sectPr>${ref('h1')}${ref('h2', 'first')}${ref('h3', 'even')}${paper()}<w:titlePg/></w:sectPr></w:pPr></w:p>`
    const v = await open(await build(lines(110, 'Body') + first + lines(5, 'Last'), hf, ref('h4') + ref('h4', 'even') + paper(), '<w:evenAndOddHeaders/>'))
    const [one, two, three] = [await look(v, 1), await look(v, 2), await look(v, 3)]
    const last = await look(v, await pageCount(v))
    for (const p of [one, three, last]) expect(Math.abs(p.top - p.head)).toBeLessThan(1)
    expect(two.top).toBeCloseTo(96, 0)
    expect(last.first).toBe('Last 1L')
    expect(one.top).toBeGreaterThan(last.top)
    expect(last.top).toBeGreaterThan(three.top)
    expect(three.top).toBeGreaterThan(100)
    expect(v.errors).toEqual([])
  })

  // where the header ends: from 48 px, the lines and the space between, above and below them
  const three = spaced(400, 400).repeat(3)
  const SPACE: [what: string, header: string, footer: string, end: number][] = [
    ['three paragraphs of a header', three, lines(1, 'Foot'), 206],
    ['the last paragraph of a header', lines(5, 'Head') + spaced(0, 600), lines(1, 'Foot'), 191],
    ['three paragraphs of a footer', lines(1, 'Head'), three, 0],
    ['the first paragraph of a footer', lines(1, 'Head'), spaced(600, 0) + lines(5, 'Foot'), 0],
  ]
  for (const [what, h1, f1, end] of SPACE)
    test(`the space above and below counts: ${what}`, async () => {
      const v = await open(await build(lines(120, 'Body'), { h1, f1 }, ref('h1') + ref('f1') + paper()))
      for (const n of [1, 2]) {
        const p = await look(v, n)
        if (end) expect(Math.abs(p.head - end)).toBeLessThan(2)
        else expect(p.foot).toBeLessThan(870)
        expect(Math.abs(p.top - Math.max(96, p.head))).toBeLessThan(1)
        expect(p.bottom).toBeLessThan(p.foot + 1)
        // (and no more room is left than needed: another line would not fit)
        expect(p.bottom).toBeGreaterThan(Math.min(960, p.foot) - 19)
      }
      expect(v.errors).toEqual([])
    })

  test('the space above and below counts: a first page and the even pages by their own', async () => {
    const hf = { h1: lines(1, 'Head'), h2: three, h3: spaced(0, 1200) + spaced(0, 0), f1: lines(1, 'Foot'), f2: spaced(1200, 0), f3: three }
    const refs = ref('h1') + ref('f1') + ref('h2', 'first') + ref('f2', 'first') + ref('h3', 'even') + ref('f3', 'even')
    const v = await open(await build(lines(120, 'Body'), hf, `${refs}${paper()}<w:titlePg/>`, '<w:evenAndOddHeaders/>'))
    const [first, even, usual] = [await look(v, 1), await look(v, 2), await look(v, 3)]
    expect(usual.top).toBeCloseTo(96, 0)
    for (const p of [first, even]) {
      expect(p.head).toBeGreaterThan(140)
      expect(Math.abs(p.top - p.head)).toBeLessThan(1)
      expect(p.bottom).toBeLessThan(p.foot + 1)
    }
    expect(v.errors).toEqual([])
  })

  test('an exact margin keeps its place; a header as tall as the page leaves a line of text on it', async () => {
    const v = await open(await build(lines(120, 'Body'), TALL, ref('h1') + ref('f1') + paper(-1440)))
    const p = await look(v, 1)
    expect(p.top).toBeCloseTo(96, 0)
    expect(p.bottom).toBeGreaterThan(p.foot)
    const w = await open(await build(lines(4, 'Body'), { h1: lines(90, 'Head') }, ref('h1') + paper()))
    expect(await pageCount(w)).toBe(4)
    const q = await look(w, 2)
    expect(q.height).toBe(1056)
    expect(q.bottom).toBeLessThan(961)
  })

  test('a picture that floats behind the page (a letterhead) moves nothing', async () => {
    const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
    const at = (axis: 'H' | 'V') => `<wp:position${axis} relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:position${axis}>`
    const size = 'cx="7772400" cy="10058400"'
    const pic = `<w:p><w:r><w:drawing><wp:anchor behindDoc="1" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${at('H')}${at('V')}<wp:extent ${size}/><wp:wrapNone/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`
    const ns = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
    const v = await open(
      await bareDocx(lines(60, 'Body'), {
        sectPr: ref('h1') + paper(),
        files: {
          'word/h1.xml': wordPart('hdr', pic).replace('<w:hdr ', `<w:hdr ${ns} `),
          'word/_rels/h1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rP" Type="${REL}/image" Target="p.png"/></Relationships>`,
          'word/p.png': png,
        },
        rels: `<Relationship Id="h1" Type="${REL}/header" Target="h1.xml"/>`,
        types: '<Default Extension="png" ContentType="image/png"/>',
      }),
    )
    expect(await v.page.locator('.de-page .de-hf img').count()).toBeGreaterThan(0)
    expect((await look(v, 1)).top).toBeCloseTo(96, 0)
    expect(await pageCount(v)).toBe(2)
    expect(v.errors).toEqual([])
  })

  test('lines added to the header move the text, and undo puts it back', async () => {
    const v = await open(await build(lines(120, 'Body'), { h1: para('Head') }, ref('h1') + paper()), { editable: true })
    expect((await look(v, 1)).top).toBeCloseTo(96, 0)
    const before = (await look(v, 2)).first
    await v.btn('Header & footer').click()
    const dlg = v.page.locator('form[aria-label="Header and footer"]')
    await dlg.locator('textarea').fill(Array.from({ length: 9 }, (_, i) => `Line ${i + 1}`).join('\n'))
    await dlg.getByRole('button', { name: 'Apply' }).click()
    await v.page.waitForFunction(() => /Line 9/.test(document.querySelector('.de-page .de-hf')?.textContent ?? ''))
    const p = await look(v, 1)
    expect(p.top).toBeGreaterThan(150)
    expect(Math.abs(p.top - p.head)).toBeLessThan(1)
    expect((await look(v, 2)).first).not.toBe(before)
    await v.btn('Undo').click()
    await v.page.waitForFunction(() => !/Line 9/.test(document.querySelector('.de-page .de-hf')?.textContent ?? 'Line 9'))
    expect((await look(v, 1)).top).toBeCloseTo(96, 0)
    expect((await look(v, 2)).first).toBe(before)
    expect(v.errors).toEqual([])
  })

  test('loaded while hidden: right once it is shown', async () => {
    const v = await open(await build(lines(120, 'Body'), TALL, ref('h1') + ref('f1') + paper()), {}, '.de-root{display:none !important}')
    await v.page.evaluate(() => void (document.getElementById('host')!.textContent = ''))
    await v.page.waitForFunction(() => {
      const [h, b] = ['.de-hf', '.de-page-body'].map((s) => document.querySelector(`.de-page ${s}`)?.getBoundingClientRect())
      return !!h && !!b && h.height > 0 && Math.abs(b.top - h.bottom) < 1
    })
    expect(v.errors).toEqual([])
  })
})
