/** Right-to-left paragraphs and tables of a slide as the page draws them (#648, #211) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const RTL = '<a:pPr rtl="1" algn="r"/>'
const para = (text: string, pPr = RTL) => `<a:p>${pPr}<a:r><a:rPr lang="he-IL" sz="1800"/><a:t>${text}</a:t></a:r></a:p>`
const shape = (paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(600)}" cy="${emu(200)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>`
const cell = (t: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para(t)}</a:txBody><a:tcPr/></a:tc>`
const table =
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="t"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="${emu(300)}"/><a:ext cx="${emu(400)}" cy="${emu(40)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
  `<a:tbl><a:tblPr rtl="1"/><a:tblGrid><a:gridCol w="${emu(200)}"/><a:gridCol w="${emu(200)}"/></a:tblGrid><a:tr h="${emu(40)}">${cell('ראשון')}${cell('שני')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

/** the sample's first slide with these shapes in place of its own */
function deck(shapes: string): Buffer {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const at = xml.indexOf('</p:grpSpPr>') >= 0 ? xml.indexOf('</p:grpSpPr>') + '</p:grpSpPr>'.length : xml.indexOf('<p:grpSpPr/>') + '<p:grpSpPr/>'.length
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, at) + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}

test('a right-to-left paragraph and table of a slide are drawn from the right', async () => {
  const file = deck(shape(para('שלום abc 12.') + para('אחד\tשתיים') + para('שלוש', '<a:pPr rtl="1" algn="r" marL="457200" indent="-457200"><a:buChar char="•"/></a:pPr>')) + table)
  const v = await viewer({ src: 'gen/rtl.pptx' }, { setup: (v) => v.page.route('**/gen/rtl.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.getByText('שלוש').first().waitFor()
  const got = await v.page.evaluate(() => {
    const find = (part: string, within: Node = document.body) => {
      // the smallest text node holding it, on the slide (not its thumbnail)
      const all: Text[] = []
      const walk = document.createTreeWalker(within, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode()) if (n.textContent!.includes(part)) all.push(n as Text)
      const rects = all.map((n) => {
        const range = document.createRange()
        const at = n.textContent!.indexOf(part)
        range.setStart(n, at)
        range.setEnd(n, at + part.length)
        return { rect: range.getBoundingClientRect(), node: n }
      })
      return rects.sort((a, b) => b.rect.height - a.rect.height)[0]
    }
    const x = (s: string) => find(s).rect.left
    const p = find('שלוש').node.parentElement!.closest('[style*="rtl"]') as HTMLElement
    const bullet = find('•', p).rect
    return {
      // left to right on screen: "abc 12." with the full stop at the far left, then the Hebrew word
      order: [x('.'), x('abc'), x('12'), x('שלום')],
      tab: [x('שתיים'), x('אחד')],
      bullet: bullet.left - find('שלוש').rect.right,
      edge: p.getBoundingClientRect().right - bullet.right,
      cells: [x('שני'), x('ראשון')],
    }
  })
  expect(got.order).toEqual([...got.order].sort((a, b) => a - b))
  expect(got.tab[0]).toBeLessThan(got.tab[1])
  expect(got.bullet).toBeGreaterThanOrEqual(0)
  expect(got.edge).toBeLessThan(3)
  expect(got.cells[0]).toBeLessThan(got.cells[1])
  expect(v.errors).toEqual([])
})
