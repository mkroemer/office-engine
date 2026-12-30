/** Text watermarks and WordArt on screen (#322) */
import { describe, expect, test } from 'bun:test'
import { bareDocx, para, wordPart } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const TYPE = '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136"><v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
const FLOAT = 'position:absolute;margin-left:0;margin-top:0;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin;'
const art = (text: string, style: string, rest = 'fillcolor="silver"', fill = '<v:fill opacity=".5"/>') =>
  `<w:r><w:pict>${TYPE}<v:shape id="W" o:spid="_x0000_s2049" type="#_x0000_t136" style="${style}" ${rest} stroked="f">${fill}<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="${text}"/></v:shape></w:pict></w:r>`
/** as Word puts it into a header: in a content control of its own */
const mark = (text: string, style = `width:400pt;height:100pt;rotation:315;${FLOAT}`) => `<w:p><w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${art(text, style)}</w:sdtContent></w:sdt><w:r><w:t>Head</w:t></w:r></w:p>`
const lines = (n: number) => Array.from({ length: n }, (_, i) => para(`Body ${i + 1}`)).join('')
const PAPER = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

async function open(body: string, heads: string[] = [], sectPr = PAPER, params: Record<string, unknown> = {}) {
  const blob = await bareDocx(body, {
    sectPr,
    files: Object.fromEntries(heads.map((x, i) => [`word/h${i + 1}.xml`, wordPart('hdr', x)])),
    rels: heads.map((_, i) => `<Relationship Id="h${i + 1}" Type="${REL}/header" Target="h${i + 1}.xml"/>`).join(''),
  })
  const bytes = Buffer.from(await blob.arrayBuffer())
  return viewer({ src: 'gen/art.docx', controller: true, ...params }, { viewport: { width: 1200, height: 900 }, setup: async (v) => void (await v.page.route('**/gen/art.docx', (r) => r.fulfill({ body: bytes }))) })
}
const ref = (n: number) => `<w:headerReference w:type="default" r:id="h${n}"/>`

describe('docx watermarks and WordArt', () => {
  test('a watermark is behind the text in the middle of every page, turned, faded, as wide as its shape', async () => {
    const v = await open(lines(120), [mark('DRAFT')], ref(1) + PAPER)
    for (const n of [1, 2]) {
      await v.page.evaluate((n) => window.__ctl.gotoPage(n), n)
      const at = v.page.locator(`.de-page[data-page="${n}"]`)
      await at.locator('.de-hf .de-art > span').waitFor()
      await v.page.waitForFunction((n) => {
        const pg = document.querySelector(`.de-page[data-page="${n}"]`)!
        const [p, t] = [pg.getBoundingClientRect(), pg.querySelector('.de-hf .de-art > span')!.getBoundingClientRect()]
        const k = p.width / 816
        return Math.abs((t.left + t.right) / 2 - (p.left + p.right) / 2) < 25 * k && Math.abs((t.top + t.bottom) / 2 - (p.top + p.bottom) / 2) < 25 * k
      }, n)
      const got = await at.evaluate((pg) => {
        const line = pg.querySelector<HTMLElement>('.de-hf .de-art > span')!
        const art = line.parentElement!
        const look = getComputedStyle(art)
        const turn = new DOMMatrix(look.transform)
        return {
          text: line.dataset.art, wide: new DOMMatrix(line.style.transform).a * line.offsetWidth, turned: Math.round((Math.atan2(turn.b, turn.a) * 180) / Math.PI),
          fill: look.color, opacity: look.opacity, layer: getComputedStyle(art.closest('.de-float')!).zIndex,
        }
      })
      expect(got.text).toBe('DRAFT')
      expect(Math.abs(got.wide - 533.3)).toBeLessThan(1)
      expect([got.turned, got.fill, got.opacity, got.layer]).toEqual([-45, 'rgb(192, 192, 192)', '0.5', '-1'])
    }
    expect(v.errors).toEqual([])
  })

  test('each section has its own; it takes no room, and a click on it is one on the text', async () => {
    const plain = await open(lines(80), ['<w:p><w:r><w:t>Head</w:t></w:r></w:p>'], ref(1) + PAPER)
    const count = (v: typeof plain) => v.page.evaluate(() => window.__ctl.snapshot().page!.count)
    const v = await open(`${lines(80)}<w:p><w:pPr><w:sectPr>${ref(1)}${PAPER}</w:sectPr></w:pPr></w:p>${para('Last')}`, [mark('DRAFT'), mark('SECRET')], ref(2) + PAPER, { editable: true })
    await v.page.waitForFunction(() => window.__ctl.snapshot().page!.count > 1)
    expect(await count(v)).toBe((await count(plain)) + 1)
    expect(await v.page.locator('.de-page[data-page="1"] .de-hf .de-art > span').getAttribute('data-art')).toBe('DRAFT')
    const hit = await v.page.locator('.de-page[data-page="1"] .de-hf .de-art > span').evaluate((t) => {
      const r = t.getBoundingClientRect()
      return !!document.elementFromPoint((r.left + r.right) / 2, Math.min(innerHeight - 60, (r.top + r.bottom) / 2))?.closest('.de-float')
    })
    expect(hit).toBe(false)
    await v.page.evaluate(() => window.__ctl.gotoPage(window.__ctl.snapshot().page!.count))
    await v.page.locator('.de-hf [data-art="SECRET"]').waitFor()
    expect(v.errors).toEqual([])
  })

  test('WordArt of the text stands in the line at its size, and is there in what is saved', async () => {
    const v = await open(`<w:p>${art('Sale&#10;today', 'width:150pt;height:60pt', 'fillcolor="red"', '')}</w:p>${para('after')}`, [], PAPER, { editable: true, onSave: true })
    const got = await v.page.locator('.de-page-body .de-art').first().evaluate((art) => {
      const z = document.querySelector('.de-page')!.getBoundingClientRect().width / 816
      const line = art.closest('.de-p')!.getBoundingClientRect().height / z
      return { line, texts: [...art.querySelectorAll<HTMLElement>(':scope > span')].map((t) => t.dataset.art), fill: getComputedStyle(art).color }
    })
    expect(got.texts).toEqual(['Sale', 'today'])
    expect(got.fill).toBe('rgb(255, 0, 0)')
    expect(got.line).toBeGreaterThanOrEqual(80)
    expect(got.line).toBeLessThan(105)
    await v.selectText('after', 'end')
    await v.page.keyboard.type(' all')
    const { bytes } = await v.save()
    expect(bytes.length).toBeGreaterThan(0)
    const again = await viewer({ src: 'gen/again.docx' }, { setup: async (w) => void (await w.page.route('**/gen/again.docx', (r) => r.fulfill({ body: Buffer.from(bytes) }))) })
    expect(await again.page.locator('.de-page-body .de-art > span').evaluateAll((all) => all.map((x) => (x as HTMLElement).dataset.art))).toEqual(['Sale', 'today'])
    expect(await again.page.locator('.de-page-body').first().innerText()).toContain('after all')
    expect(v.errors).toEqual([])
  })

  test('WordArt of a group stands in the group, as large as the group makes it; one whose path is off is not drawn', async () => {
    const shape = (text: string, on: string, place: string) => `<v:shape type="#_x0000_t136" style="position:absolute;${place}" fillcolor="red"><v:textpath on="${on}" string="${text}"/></v:shape>`
    const group = `<v:group style="position:absolute;margin-left:10pt;margin-top:10pt;width:200pt;height:100pt" coordsize="4000,2000">${TYPE}<v:rect style="position:absolute;left:0;top:0;width:4000;height:2000" fillcolor="yellow"/>${shape('HELLO', 't', 'left:500;top:500;width:3000;height:1000')}${shape('NO', 'f', 'left:0;top:0;width:1000;height:500')}</v:group>`
    const v = await open(`<w:p><w:r><w:pict>${group}</w:pict></w:r><w:r><w:t>Body</w:t></w:r></w:p>`)
    await v.page.locator('.de-page-body .de-art > span').waitFor()
    // px of the page, from where its text begins (an inch in)
    const got = await v.page.evaluate(() => {
      const page = document.querySelector('.de-page')!.getBoundingClientRect()
      const k = page.width / 816
      const at = (el: Element) => {
        const r = el.getBoundingClientRect()
        return [(r.left - page.left) / k - 96, (r.top - page.top) / k - 96, r.width / k, r.height / k]
      }
      const art = document.querySelector('.de-page-body .de-art')!
      return { texts: [...document.querySelectorAll<HTMLElement>('.de-art > span')].map((t) => t.dataset.art), art: at(art), line: at(art.firstElementChild!)[2], ground: at(document.querySelector('.de-page-body .de-dgm')!) }
    })
    expect(got.texts).toEqual(['HELLO'])
    const near = (a: number[], b: number[]) => a.forEach((x, i) => expect(Math.abs(x - b[i])).toBeLessThan(1.5))
    near(got.ground, [13.3, 13.3, 266.7, 133.3])
    near(got.art, [46.7, 46.7, 200, 66.7])
    near([got.line], [200])
    expect(v.errors).toEqual([])
  })

  test('a copy has neither the words of WordArt nor a line break in its place; pasted back it is the text alone', async () => {
    const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
    const body = `<w:p>${run('one ')}${art('WORDART', 'width:100pt;height:20pt', 'fillcolor="red"', '')}${run(' two')}</w:p>${para('last')}`
    for (const editable of [true, false]) {
      const v = await open(body, [mark('DRAFT')], ref(1) + PAPER, editable ? { editable: true } : {})
      await v.page.context().grantPermissions(['clipboard-read', 'clipboard-write'])
      await v.page.locator('.de-page-body .de-art > span').waitFor()
      const clip = (type: string) => v.page.evaluate(async (type) => (await (await navigator.clipboard.read())[0].getType(type)).text(), type)
      // a drag over the paragraph
      await v.page.evaluate(() => {
        const texts: Text[] = []
        const w = document.createTreeWalker(document.querySelector('.de-page-body [data-pa]')!, NodeFilter.SHOW_TEXT)
        while (w.nextNode()) texts.push(w.currentNode as Text)
        document.querySelector<HTMLElement>('.de-pages')!.focus()
        getSelection()!.setBaseAndExtent(texts[0], 0, texts.at(-1)!, 4)
      })
      await v.page.keyboard.press('ControlOrMeta+c')
      expect(await clip('text/plain')).toBe('one  two')
      if (editable) {
        await v.selectText('last', 'end')
        await v.page.keyboard.press('Enter')
        await v.page.keyboard.press('ControlOrMeta+v')
        await v.page.waitForFunction(() => [...document.querySelectorAll('.de-page-body [data-pa]')].map((p) => p.textContent).join('|') === 'one  two|last|one  two')
      }
      await v.page.keyboard.press('ControlOrMeta+a')
      await v.page.keyboard.press('ControlOrMeta+c')
      await v.page.waitForFunction(async () => (await navigator.clipboard.readText()).includes('last'))
      const all = await clip('text/plain')
      expect(all).toContain('one  two\nlast')
      expect(all + (await clip('text/html'))).not.toMatch(/WORDART|DRAFT/)
      expect(v.errors).toEqual([])
    }
  })

  test('it is printed', async () => {
    const v = await open(para('Body'), [mark('DRAFT')], ref(1) + PAPER)
    await v.page.evaluate(() => void window.__ctl.print())
    await v.page.waitForFunction(() => {
      const line = [...document.querySelectorAll('iframe')].map((f) => f.contentDocument?.querySelector<HTMLElement>('.de-print-page .de-art > span')).find(Boolean)
      return !!line && Math.abs(new DOMMatrix(line.style.transform).a * line.offsetWidth - 533.3) < 1
    })
    expect(v.errors).toEqual([])
  })
})
