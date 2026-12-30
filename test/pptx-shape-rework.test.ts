/** What a paste brings, what a cut leaves, and what two people pasting keep (#226) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub, type HubOptions } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { wellFormed } from '../src/core/pptx/clip'
import type { ShapeClip, ShapeOp, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { buildDeck, chart, fullDeck, pic, slideXml, sp, type Deck } from './pptx-delete-deck'

async function open(file: Blob) {
  const engine = new Engine(() => {})
  await engine.open(file, { name: 'a.pptx' })
  return {
    engine,
    model: async (i = 0) => (await engine.call('pptx.slide', [i])) as SlideModel,
    copy: async (tops: number[], i = 0) => decode<ShapeClip>(encode(await engine.call('pptx.copy', [i, tops]))),
    run: async (op: ShapeOp, i = 0) => (await engine.call('pptx.shapes', [i, [op]])) as SlideModel,
    saved: async () => ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob)),
  }
}
const sample = () => new Blob([Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob])
const topsOf = (m: SlideModel) => [...new Set(m.els.flatMap((e) => e.top ?? []))]

/** what in the slides, charts and diagrams of a package names a relationship it has not */
async function dangling(zip: ZipArchive): Promise<string[]> {
  const names = zip.list().map((e) => e.name)
  const out: string[] = []
  for (const n of names.filter((n) => /^ppt\/(slides|charts|diagrams)\/[^/]+\.xml$/.test(n))) {
    const xml = await zip.text(n)
    const rels = n.replace(/([^/]+)$/, '_rels/$1.rels')
    const held = names.includes(rels) ? await zip.text(rels) : ''
    for (const m of xml.matchAll(/\br:(id|embed|link|dm|lo|qs|cs|pict)="([^"]+)"/g)) if (!held.includes(`Id="${m[2]}"`)) out.push(`${n} ${m[0]}`)
    for (const m of xml.matchAll(/<p:(contentPart|tags|oleObj)\b(?![^>]*r:id)[^>]*>/g)) out.push(`${n} ${m[0]}`)
  }
  return out
}

describe('what a paste brings', () => {
  const books: [string, (d: Deck) => void][] = [
    ['as it is', () => {}],
    ['with a chart linked to a workbook elsewhere', (d) => ((d.parts['ppt/charts/chart11.xml'] as [string, unknown[]])[1][0] = ['rId1', 'oleObject', 'file:///C:/book.xlsx', true])],
    [
      'with a chart of a binary workbook',
      (d) => {
        ;(d.parts['ppt/charts/chart11.xml'] as [string, unknown[]])[1][0] = ['rId1', 'package', '../embeddings/book.xlsb']
        d.parts['ppt/embeddings/book.xlsb'] = 'x'
        d.types['ppt/embeddings/book.xlsb'] = 'application/vnd.ms-excel.sheet.binary.macroEnabled.12'
      },
    ],
  ]
  for (const [what, change] of books) {
    test(`every element of the full deck ${what}: nothing names a relationship that is not there`, async () => {
      const made = fullDeck()
      change(made)
      const file = await buildDeck(made)
      for (const id of made.els.map((e) => e[0])) {
        const from = await open(file)
        const clip = await from.copy([id])
        const other = await open(sample())
        await other.run({ op: 'paste', clip })
        expect({ id, to: 'another deck', gone: await dangling(await other.saved()) }).toEqual({ id, to: 'another deck', gone: [] })
        await from.run({ op: 'delete', top: id })
        const back = await from.run({ op: 'paste', clip })
        expect({ id, gone: await dangling(await from.saved()) }).toEqual({ id, gone: [] })
        // within the deck all of it comes back
        expect({ id, stays: clip.stays ?? [], left: back.pasteLeft ?? false }).toEqual({ id, stays: [], left: false })
      }
    })
  }

  test('an embedded document, ink and a chart workbook come back in their deck; another deck is told what it did not get', async () => {
    const d = await open(await buildDeck(fullDeck()))
    const clip = await d.copy([8, 11])
    await d.run({ op: 'delete', top: 8 })
    await d.run({ op: 'delete', top: 11 })
    expect((await d.run({ op: 'paste', clip })).pasteLeft).toBeUndefined()
    const zip = await d.saved()
    const xml = await zip.text('ppt/slides/slide1.xml')
    expect(xml).toContain('<p:oleObj')
    expect(xml).toContain('<p:contentPart')
    const other = await open(sample())
    expect((await other.run({ op: 'paste', clip })).pasteLeft).toBe(true)
    const there = await (await other.saved()).text('ppt/slides/slide1.xml')
    expect(there).not.toContain('oleObj')
    expect(there).toContain('<p:contentPart')
  })

  for (const type of ['image/x-png', 'image/jpg', 'image/emf', 'image/wmf']) {
    test(`a picture typed ${type} is cut and pasted back`, async () => {
      const made = fullDeck()
      made.types['ppt/media/own.png'] = type
      const d = await open(await buildDeck(made))
      const clip = await d.copy([4])
      expect(clip.stays).toBeUndefined()
      const cut = await d.run({ op: 'delete', top: 4 })
      const back = await d.run({ op: 'paste', clip })
      expect(topsOf(back).length).toBe(topsOf(cut).length + 1)
      const other = await open(sample())
      expect((await other.run({ op: 'paste', clip })).pasteLeft).toBeUndefined()
    })
  }

  test('a link to another slide comes back in its deck only; a shape that cannot come back whole is named by the copy', async () => {
    const made = fullDeck()
    made.els = [
      [2, sp(2, 'to the next', '<a:hlinkClick r:id="rIdNext" action="ppaction://hlinksldjump"/>')],
      [3, sp(3, 'controlled', '<a:hlinkClick r:id="rIdOdd"/>')],
      [4, sp(4, 'runs', '<a:hlinkClick r:id="" action="ppaction://macro?name=x"/>')],
      [5, chart(5, 'rIdChart1')],
    ]
    made.rels.push(['rIdNext', 'slide', 'slide2.xml'], ['rIdOdd', 'control', '../activeX/activeX1.xml'])
    made.parts['ppt/activeX/activeX1.xml'] = '<ocx/>'
    made.timing = ''
    const d = await open(await buildDeck(made))
    const clip = await d.copy([2, 3, 4, 5])
    expect(clip.stays?.map((s) => s[1])).toEqual([3, 4])
    await d.run({ op: 'delete', top: 2 })
    expect((await d.run({ op: 'paste', clip: { ...clip, shapes: [clip.shapes[0]] } })).pasteLeft).toBeUndefined()
    expect(await (await d.saved()).text('ppt/slides/slide1.xml')).toContain('hlinksldjump')
    // (the sample with another second slide: the same slide would be rightly taken for it)
    const other = await open(await buildDeck({ els: [], rels: [], parts: { 'ppt/slides/slide2.xml': slideXml(sp(9, 'another')) }, types: {} } as unknown as Deck))
    expect((await other.run({ op: 'paste', clip: { ...clip, shapes: [clip.shapes[0]] } })).pasteLeft).toBe(true)
    const zip = await other.saved()
    expect(await zip.text('ppt/slides/slide1.xml')).not.toContain('hlinkClick')
    for (const e of zip.list()) if (/\.(xml|rels)$/.test(e.name)) expect(wellFormed(await zip.text(e.name))).toBe(true)
  })
})

// ---------------------------------------------------------------- in a room

const deck = () =>
  buildDeck({
    els: [[2, sp(2)], [3, sp(3)], [4, sp(4)], [5, pic(5, 'rIdP')], [6, sp(6)]],
    rels: [['rIdP', 'image', '../media/a.png'], ['rIdL', 'hyperlink', 'https://x.example/', true]],
    parts: { 'ppt/media/a.png': 'PNG A' },
    types: {},
  } as unknown as Deck)

async function room(opts: HubOptions = {}) {
  const hub = new CollabHub(opts)
  const file = await deck()
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false, name: 'a.pptx' })
    const collab = startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name } })
    return { client, collab }
  }
  const all = [await join('A'), await join('B')]
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 5))
      await Promise.all(all.map((c) => c.collab.session.idle()))
      if (all.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(all.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('the room does not settle')
  }
  await settle()
  const xml = async (c: (typeof all)[number]) => {
    const zip = await ZipArchive.open(new BlobSource(await c.client.call('save')))
    return { zip, slide: await zip.text('ppt/slides/slide1.xml'), rels: await zip.text('ppt/slides/_rels/slide1.xml.rels') }
  }
  return { hub, a: all[0], b: all[1], all, join, settle, xml, close: () => all.forEach((c) => (c.collab.close(), c.client.destroy())) }
}

describe('in a room', () => {
  test('a paste taken back to be applied after another’s change does not take the slide’s own picture with it', async () => {
    const { a, b, settle, xml, close } = await room()
    const clip = await b.client.call('pptx.copy', 0, [5])
    await Promise.all([a.client.call('pptx.shapes', 0, [{ op: 'xfrm', top: 2, box: { x: 1, y: 1, w: 50, h: 50 } }]), b.client.call('pptx.shapes', 0, [{ op: 'paste', clip: clip!, dx: 5, dy: 0 }])])
    await settle()
    for (const c of [a, b]) {
      const { zip, rels } = await xml(c)
      expect(rels).toContain('Id="rIdP"')
      expect(await dangling(zip)).toEqual([])
    }
    close()
  })

  test('two who group, move, paste and undo at once end alike, with nothing named that is not there', async () => {
    // (seeded: the same run every time)
    let seed = 7
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let round = 0; round < 8; round++) {
      const { a, b, all, join, settle, xml, close } = await room()
      const act = async (c: typeof a) => {
        const m = await c.client.call('pptx.slide', 0)
        const tops = topsOf(m)
        if (!tops.length) return
        const pick = () => tops[rnd(tops.length)]
        const k = rnd(8)
        if (k === 6) return void (await c.client.call('pptx.undo', false))
        const ops: ShapeOp[] =
          k === 0 ? [{ op: 'group', tops: [pick(), pick(), pick()] }]
          : k === 1 ? Object.keys(m.groups ?? {}).map((g) => ({ op: 'ungroup', top: Number(g) }))
          : k === 2 ? [{ op: 'xfrm', top: pick(), box: { x: rnd(400), y: rnd(300), w: 50 + rnd(100), h: 50 } }]
          : k === 3 ? [{ op: 'delete', top: pick() }]
          : k === 4 ? [{ op: 'format', top: pick(), set: { b: !!rnd(2), sz: 10 + rnd(20) } }]
          : k === 5 ? [{ op: 'paste', clip: (await c.client.call('pptx.copy', 0, [pick(), pick()]))!, dx: rnd(20), dy: 0 }]
          : [{ op: 'order', top: pick(), to: (['front', 'back', 'forward', 'backward'] as const)[rnd(4)] }]
        if (ops.length) await c.client.call('pptx.shapes', 0, ops)
      }
      for (let step = 0; step < 6; step++) {
        await Promise.all([act(a), act(b)])
        if (rnd(2)) await settle()
      }
      await settle()
      all.push(await join('C'))
      await settle()
      const got = await Promise.all(all.map(xml))
      expect({ round, b: got[1].slide === got[0].slide, c: got[2].slide === got[0].slide }).toEqual({ round, b: true, c: true })
      for (const g of got) {
        expect({ round, gone: await dangling(g.zip) }).toEqual({ round, gone: [] })
        const ids = [...g.slide.matchAll(/cNvPr id="(\d+)"/g)].map((m) => m[1])
        expect({ round, ids: ids.length }).toEqual({ round, ids: new Set(ids).size })
      }
      close()
    }
  }, 60_000)

  test('the placeholders a new layout adds have ids of their own: a shape another adds meanwhile does not get one', async () => {
    const { a, b, settle, close } = await room()
    const { layouts, current } = await a.client.call('pptx.layouts', 0)
    const layout = layouts.find((l) => l.type === 'twoObj' && l.path !== current)!
    const before = topsOf(await a.client.call('pptx.slide', 0))
    const [mine] = await Promise.all([
      a.client.call('pptx.shapes', 0, [{ op: 'layout', layout: layout.path }]),
      b.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: 0, y: 0, w: 10, h: 10 } }]),
    ])
    await settle()
    const added = topsOf(mine).filter((t) => !before.includes(t))
    expect(added.length).toBeGreaterThan(0)
    // (the ids are not the next ones after the largest: those the other's shape would have had)
    expect(Math.min(...added)).toBeGreaterThan(1000)
    for (const c of [a, b]) expect(topsOf(await c.client.call('pptx.slide', 0))).toEqual(expect.arrayContaining(added))
    close()
  })

  for (const parts of [true, false]) {
    test(`a paste too large for one message ${parts ? 'goes in parts, and is taken back' : 'is refused before it is sent, where the server takes no parts'}`, async () => {
      const { hub, a, b, settle, close } = await room({ parts })
      const were = topsOf(await a.client.call('pptx.slide', 0))
      const clip = (await a.client.call('pptx.copy', 0, [5]))!
      clip.parts[0].data = new Uint8Array(12 * 1024 * 1024)
      const pasted = a.client.call('pptx.shapes', 0, [{ op: 'paste', clip }])
      if (!parts) await expect(pasted).rejects.toThrow('cannot be shared')
      else {
        await pasted
        await settle()
        expect(topsOf(await b.client.call('pptx.slide', 0)).length).toBe(were.length + 1)
        await a.client.call('pptx.undo')
      }
      await settle()
      for (const c of [a, b]) expect([c.collab.status, topsOf(await c.client.call('pptx.slide', 0))]).toEqual(['live', were])
      expect(hub.rooms.get('r')!.log.length).toBe(parts ? 2 : 0)
      close()
    })
  }
})

test('a group the file keeps in two versions is named as one that is not taken apart', async () => {
  const two = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="7" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/><a:chOff x="0" y="0"/><a:chExt cx="900000" cy="900000"/></a:xfrm></p:grpSpPr>${sp(3)}${sp(4)}</p:grpSp>`
  const wrapped = `<mc:AlternateContent><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">${two}</mc:Choice><mc:Fallback>${two}</mc:Fallback></mc:AlternateContent>`
  const d = await open(await buildDeck({ els: [[7, wrapped]], rels: [], parts: {}, types: {} } as unknown as Deck))
  expect((await d.model()).wrapped).toEqual([7])
})
