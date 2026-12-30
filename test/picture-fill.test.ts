/** Picture fills of slides: a theme's own picture, the insets of a stretched picture, the size of a tile (#439). */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { multiply } from '../src/core/draw/path'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import { stretched } from '../src/core/pptx/picfill'
import type { SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { png } from './picture-bytes'

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="${R}/image" Target="${target}"/>`
const blip = '<a:blip r:embed="rIdFill"/>'
const bg = (fill: string) => `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`
const pic = `<p:pic><p:nvPicPr><p:cNvPr id="2" name="p"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>${blip}<a:srcRect l="25000" r="25000"/><a:stretch><a:fillRect t="-50000" b="-50000"/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr></p:pic>`

/** the sample deck with `before` in its first slide's `p:cSld`, `els` as its shapes, and the parts `more` changes */
async function slide(before: string, els = '', more?: (z: Record<string, Uint8Array>) => void) {
  const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
  const edit = (path: string, from: string | RegExp, to: string) => (z[path] = strToU8(strFromU8(z[path]).replace(from, to)))
  z['ppt/media/p.png'] = png(200, 200, 192)
  edit('ppt/slides/_rels/slide1.xml.rels', '</Relationships>', `${rel('rIdFill', '../media/p.png')}</Relationships>`)
  edit('ppt/slides/slide1.xml', /<p:bg>[\s\S]*?<\/p:bg>/, '')
  edit('ppt/slides/slide1.xml', /<p:spTree>[\s\S]*<\/p:spTree>/, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${els}</p:spTree>`)
  edit('ppt/slides/slide1.xml', /<p:cSld[^>]*>/, `$&${before}`)
  more?.(z)
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  /** the boxes, on the page, of the pictures the PDF draws */
  const drawn = async () => {
    const page = await slidePage(model, { fonts: new FontBook([]), part: async (n) => z[n] ?? null })
    const out: number[][] = []
    const walk = (items: DrawItem[], m: Matrix) => {
      for (const it of items) {
        if (it.t === 'group') walk(it.items, it.transform ? multiply(it.transform, m) : m)
        else if (it.t === 'image') out.push([m[4] + it.x, m[5] + it.y, it.w, it.h].map(Math.round))
      }
    }
    walk(page.items, [1, 0, 0, 1, 0, 0])
    return out
  }
  return { model, drawn }
}

test('a picture of the theme is looked up in the relationships of the theme part, in the color asked for', async () => {
  const d = await slide('<p:bg><p:bgRef idx="1001"><a:srgbClr val="FF0000"/></p:bgRef></p:bg>', '', (z) => {
    const theme = Object.keys(z).find((n) => /^ppt\/theme\/theme1\.xml$/.test(n))!
    const fill = `<a:blipFill>${blip.replace('/>', '><a:duotone><a:schemeClr val="phClr"/><a:srgbClr val="FFFFFF"/></a:duotone></a:blip>')}<a:stretch><a:fillRect/></a:stretch></a:blipFill>`
    z[theme] = strToU8(strFromU8(z[theme]).replace(/<a:bgFillStyleLst>[\s\S]*<\/a:bgFillStyleLst>/, `<a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst>`))
    z['ppt/theme/_rels/theme1.xml.rels'] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rIdFill', '../media/theme.png')}</Relationships>`)
    z['ppt/media/theme.png'] = png(10, 10)
  })
  expect(d.model.bg).toMatchObject({ t: 'img', target: 'ppt/media/theme.png', fx: { duotone: ['#ff0000', '#ffffff'] } })
})

test('a stretched background lies where its insets and source rectangle say', async () => {
  const d = await slide(bg(`<a:blipFill>${blip}<a:stretch><a:fillRect t="-38000" b="-38000"/></a:stretch></a:blipFill>`))
  const at = d.model.bg?.t === 'img' ? d.model.bg.at! : []
  expect(at.map((v) => +v.toFixed(4))).toEqual([0, -0.38, 1, 1.76])
  const [w, h] = [Math.round(d.model.w), d.model.h]
  expect(await d.drawn()).toEqual([[0, Math.round(-0.38 * h), w, Math.round(1.76 * h)]])
  // the half of the picture `srcRect` names, over the middle half of the box
  expect(stretched({ l: '50000' }, { l: '25000', r: '25000' })).toEqual([-0.25, 0, 1, 1])
  expect(stretched(undefined, {})).toBeUndefined()
})

test('a picture with insets is drawn where they put it', async () => {
  const d = await slide('', pic)
  expect(d.model.els[0]).toMatchObject({ t: 'pic', crop: [0.25, 0.25, 0.25, 0.25] })
  expect(await d.drawn()).toEqual([[-100, -50, 400, 200]])
})

test('a tile has the size of the picture at its resolution, times the scale', async () => {
  const d = await slide(bg(`<a:blipFill>${blip}<a:tile tx="0" ty="0" sx="25000" sy="25000" algn="tl"/></a:blipFill>`))
  const tiles = await d.drawn()
  expect(tiles[0]).toEqual([0, 0, 25, 25])
})
