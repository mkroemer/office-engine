/** Shapes copied to the clipboard and pasted, within a deck and into another (#226) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { wellFormed } from '../src/core/pptx/clip'
import type { ShapeClip, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { buildDeck, sp } from './pptx-delete-deck'
import { deck as smartart, DRAWING } from './smartart-builder'
import { ZipArchive } from '../src/core/zip'

const SAMPLES = `${import.meta.dir}/../playground/public/samples`

async function open(file: Uint8Array | Blob) {
  const engine = new Engine(() => {})
  await engine.open(file instanceof Blob ? file : new Blob([file as BlobPart]), { name: 'a.pptx' })
  return {
    engine,
    model: async (i = 0) => (await engine.call('pptx.slide', [i])) as SlideModel,
    copy: async (i: number, tops: number[]) => decode<ShapeClip>(encode(await engine.call('pptx.copy', [i, tops]))),
    paste: async (i: number, clip: ShapeClip, dx = 0, dy = 0) => (await engine.call('pptx.shapes', [i, [{ op: 'paste', clip, dx, dy }]])) as SlideModel,
    saved: async () => {
      const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
      return { zip, names: zip.list().map((e) => e.name) }
    },
  }
}
const sample = () => new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`))

describe('copy and paste of shapes (#226)', () => {
  test('every shape of every slide of the sample pastes into a new copy of it, drawn as it was', async () => {
    const from = await open(sample())
    const to = await open(sample())
    const count = ((await from.engine.call('pptx.titles', [])) as unknown[]).length
    for (let i = 0; i < count; i++) {
      const model = await from.model(i)
      const tops = [...new Set(model.els.flatMap((e) => e.top ?? []))]
      if (!tops.length) continue
      const before = (await to.model(i)).els.length
      const after = await to.paste(i, await from.copy(i, tops))
      const drawn = (m: typeof model.els) => m.map((e) => `${e.t} ${Math.round(e.box.x)} ${Math.round(e.box.y)} ${Math.round(e.box.w)} ${Math.round(e.box.h)}`)
      const own = model.els.filter((e) => e.top !== undefined)
      expect({ i, els: drawn(after.els.slice(before)) }).toEqual({ i, els: drawn(own) })
    }
    const { zip, names } = await to.saved()
    for (const n of names.filter((n) => /\.(xml|rels)$/.test(n))) expect({ n, ok: wellFormed(await zip.text(n)) }).toEqual({ n, ok: true })
  })

  test('what is no shape, no part of a shape or no link of a document is not taken', async () => {
    const d = await open(sample())
    const before = (await d.model()).els.length
    const pic = (rid: string) => `<p:pic><p:nvPicPr><p:cNvPr id="5" name="x"><a:hlinkClick r:id="rL"/></p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="95250" cy="95250"/></a:xfrm></p:spPr></p:pic>`
    const ns = { a: 'http://schemas.openxmlformats.org/drawingml/2006/main', p: 'http://schemas.openxmlformats.org/presentationml/2006/main', r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships' }
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
    const part = (type: string, name = 'ppt/slides/slide1.xml') => ({ type, name, data: new TextEncoder().encode('<x/>'), rels: [] as [] })
    const clip: ShapeClip = {
      v: 1,
      ns,
      shapes: ['<p:sp><p:spPr></p:sp>', '<!DOCTYPE x><p:sp/>', '<p:timing/>', pic('rBad'), pic('rOk'), '<p:sp><p:nvSpPr><p:cNvPr id="9" name="t"><a:hlinkClick r:id="" action="ppaction://macro?name=x"/></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>'],
      rels: { rL: { type: `${R}hyperlink`, url: 'javascript:alert(1)' }, rBad: { type: `${R}image`, part: 0 }, rOk: { type: `${R}image`, part: 1 } },
      parts: [part('application/vnd.openxmlformats-officedocument.presentationml.slide+xml'), part('image/png', '../../evil.png')],
    }
    const after = await d.paste(0, clip)
    expect(after.els.length).toBeGreaterThan(before)
    const { zip, names } = await d.saved()
    const xml = await zip.text('ppt/slides/slide1.xml')
    expect(xml).not.toContain('DOCTYPE')
    expect(xml).not.toContain('<p:timing/>')
    expect(xml).not.toContain('hlinkClick')
    expect(xml.match(/name="x"/g)).toHaveLength(1)
    expect(xml).toContain('name="t"')
    expect(names.filter((n) => n.includes('evil'))).toEqual([])
    // a film named by an address stays behind with the element that names it: what is left is a picture
    const film = pic('rOk').replace('<p:nvPr/>', '<p:nvPr><a:videoFile r:link="rV"/></p:nvPr>').replace('name="x"', 'name="film"')
    await d.paste(0, { ...clip, shapes: [film], rels: { rOk: clip.rels.rOk, rV: { type: `${R}video`, url: 'file:///c:/x.mp4' } } })
    const after2 = await (await d.saved()).zip.text('ppt/slides/slide1.xml')
    expect(after2).toContain('name="film"')
    expect(after2).not.toContain('videoFile')
    // (a clip over its bounds, or none, does nothing)
    await d.paste(0, { ...clip, v: 2 } as never)
    await d.paste(0, { ...clip, rels: { rL: { type: 'x', part: 9 } } })
    // parts that lead back to one another are not waited for
    const R2 = `${R}chart`
    const loop = { type: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', name: 'c', data: new TextEncoder().encode('<x/>') }
    const frame = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="c"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm/><a:graphic><a:graphicData uri="c"><c r:id="rC"/></a:graphicData></a:graphic></p:graphicFrame>'
    await d.paste(0, { v: 1, ns, shapes: [frame], rels: { rC: { type: R2, part: 0 } }, parts: [{ ...loop, rels: [['rId1', { type: R2, part: 1 }]] }, { ...loop, rels: [['rId1', { type: R2, part: 0 }]] }] })
  })

  test('what counts as well formed', () => {
    for (const ok of ['<a/>', '<?xml version="1.0"?>\r\n<a b="1" c=\'&lt;\'><!--x--><![CDATA[<]]></a>']) expect(wellFormed(ok)).toBe(true)
    for (const bad of ['', '<a>', '<a></b>', '<a/><b/>', '<a b="<"/>', '<a b="1" b="2"/>', '<a>&x;</a>', '<!DOCTYPE a><a/>', '<a b=1/>', 'x<a/>', '<a>\u0001</a>']) expect({ bad, ok: wellFormed(bad) }).toEqual({ bad, ok: false })
  })
})

describe('what a shape brings with it goes into another deck (#226)', () => {
  const tops = (m: SlideModel) => [...new Set(m.els.flatMap((e) => e.top ?? []))]
  const partsOf = async (d: Awaited<ReturnType<typeof open>>) => {
    const { zip, names } = await d.saved()
    return { zip, names, types: await zip.text('[Content_Types].xml') }
  }

  test('a chart with its workbook and a picture: parts of their own, typed, and gone with the shape', async () => {
    const from = await open(sample())
    const count = ((await from.engine.call('pptx.titles', [])) as unknown[]).length
    const into = await open(await buildDeck({ els: [[2, sp(2)]], rels: [], parts: {}, types: {} }))
    let charts = 0
    for (let i = 1; i < count; i++) {
      const m = await from.model(i)
      const brings = tops(m).filter((t) => m.els.some((e) => e.top === t && (e.t === 'pic' || e.t === 'chart')))
      if (!brings.length) continue
      charts += brings.length
      await into.paste(0, await from.copy(i, brings))
    }
    expect(charts).toBeGreaterThan(1)
    const shown = await into.model()
    expect(shown.els.map((e) => e.t)).toContain('chart')
    expect(shown.els.find((e) => e.t === 'pic')).toHaveProperty('target')
    const { zip, names, types } = await partsOf(into)
    const chart = names.find((n) => /^ppt\/charts\/chart-[0-9a-f]+\.xml$/.test(n))!
    expect(types).toContain(`PartName="/${chart}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"`)
    expect(names.filter((n) => /^ppt\/embeddings\/package-[0-9a-f]+\.xlsx$/.test(n))).toHaveLength(1)
    expect(await zip.text(chart.replace(/([^/]+)$/, '_rels/$1.rels'))).toContain('../embeddings/package-')

    // pasted and deleted again: the file holds none of it
    const gone = await open(await buildDeck({ els: [[2, sp(2)]], rels: [], parts: {}, types: {} }))
    const slide = [...Array(count).keys()]
    for (const i of slide.slice(1)) {
      const m = await from.model(i)
      const t = tops(m).find((t) => m.els.some((e) => e.top === t && e.t === 'chart'))
      if (t === undefined) continue
      const after = await gone.paste(0, await from.copy(i, [t]))
      await gone.engine.call('pptx.shapes', [0, [{ op: 'delete', top: tops(after).at(-1)! }]])
    }
    expect((await partsOf(gone)).names.filter((n) => /charts\/|embeddings\//.test(n))).toEqual((await partsOf(await open(await buildDeck({ els: [[2, sp(2)]], rels: [], parts: {}, types: {} })))).names.filter((n) => /charts\/|embeddings\//.test(n)))
  })

  test('SmartArt: its data and the drawing it names, which are drawn there', async () => {
    const from = await open(await buildDeck(smartart([{}])))
    const into = await open(sample())
    const after = await into.paste(0, await from.copy(0, [3]))
    expect(JSON.stringify(after.els)).toContain('"n1"')
    const { zip, names } = await partsOf(into)
    const data = names.find((n) => n.startsWith('ppt/diagrams/diagramData-'))!
    const id = /relId="([^"]+)"/.exec(await zip.text(data))![1]
    expect(await zip.text('ppt/slides/_rels/slide1.xml.rels')).toContain(`Id="${id}" Type="${DRAWING}"`)
    expect(names.some((n) => n.startsWith('ppt/diagrams/diagramDrawing-'))).toBe(true)
  })
})

describe('paste in a room (#226)', () => {
  test('both copies write the same parts, Undo takes the shapes away, and a slide copy goes where it is said', async () => {
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(new Blob([sample() as BlobPart]), { worker: false, name: 'a.pptx' })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name } }) }
    }
    const a = await join('Ann')
    const b = await join('Bob')
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all([a, b].map((c) => c.collab.session.idle()))
        if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    const saved = async () => {
      const [x, y] = await Promise.all(
        [a, b].map(async (c) => {
          const zip = await ZipArchive.open(new BlobSource(await c.client.call('save')))
          return Promise.all(zip.list().map((e) => e.name).sort().map(async (n) => `${n} ${/\.(xml|rels)$/.test(n) ? await zip.text(n) : (await zip.bytes(n)).length}`))
        }),
      )
      expect(y).toEqual(x)
      return x.join('\n')
    }
    await settle()
    const count = ((await a.client.call('pptx.titles')) as unknown[]).length
    let chartSlide = -1
    let top = -1
    for (let i = 0; i < count && chartSlide < 0; i++) {
      const hit = ((await a.client.call('pptx.slide', i)) as SlideModel).els.find((e) => e.t === 'chart')
      if (hit) [chartSlide, top] = [i, hit.top!]
    }
    const clip = (await a.client.call('pptx.copy', chartSlide, [top]))!
    await Promise.all([
      a.client.call('pptx.shapes', 0, [{ op: 'paste', clip }]),
      b.client.call('pptx.shapes', 0, [{ op: 'paste', clip }]),
    ])
    await settle()
    let all = await saved()
    expect(all.match(/ppt\/charts\/chart-[0-9a-f]+\.xml /g)).toHaveLength(2)
    await a.client.call('pptx.undo', false)
    await settle()
    all = await saved()
    expect(all.match(/ppt\/charts\/chart-[0-9a-f]+\.xml /g)).toHaveLength(1)

    const titles = async () => ((await b.client.call('pptx.titles')) as string[]).slice()
    const was = await titles()
    await a.client.call('pptx.slides', { op: 'duplicate', index: 0, after: 2 })
    await settle()
    expect(await titles()).toEqual([was[0], was[1], was[2], was[0], ...was.slice(3)])
    await saved()
  })
})
