/** The layout of a new slide, and another one for a slide there is (#386) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { LayoutInfo, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'

const sample = () => new Blob([readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as BlobPart])

async function open() {
  const engine = new Engine(() => {})
  await engine.open(sample(), { name: 'a.pptx' })
  const layouts = async (i: number) => (await engine.call('pptx.layouts', [i])) as { layouts: LayoutInfo[]; current?: string }
  return {
    engine,
    layouts,
    typeOf: async (i: number) => {
      const l = await layouts(i)
      return l.layouts.find((x) => x.path === l.current)!.type
    },
    add: (after: number, layout?: string) => engine.call('pptx.slides', [{ op: 'add', after, layout }]),
    model: async (i: number) => (await engine.call('pptx.slide', [i])) as SlideModel,
    layout: async (i: number, type: string) => (await engine.call('pptx.shapes', [i, [{ op: 'layout', layout: (await layouts(i)).layouts.find((l) => l.type === type)!.path }]])) as SlideModel,
    xml: async (i: number) => {
      const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
      const pres = await zip.text('ppt/presentation.xml')
      const rels = await zip.text('ppt/_rels/presentation.xml.rels')
      const rid = [...pres.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)][i][1]
      const name = new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${rid}"`).exec(rels)!
      return zip.text(`ppt/${name[1] ?? name[2]}`)
    },
    undo: (redo = false) => engine.call('pptx.undo', [redo]),
  }
}

const holders = (xml: string) => [...xml.matchAll(/<p:ph\b([^>]*?)\/?>/g)].map((m) => m[1].trim())
const texts = (xml: string) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1])

describe('the layout of a new slide (#386)', () => {
  test('that of the slide before; after a title slide, title and content; or the one asked for', async () => {
    const d = await open()
    expect(await d.typeOf(0)).toBe('title')
    await d.add(0)
    expect(await d.typeOf(1)).toBe('obj')
    const two = (await d.layouts(0)).layouts.find((l) => l.type === 'twoObj') ?? (await d.layouts(0)).layouts.at(-1)!
    await d.add(1, two.path)
    expect(await d.typeOf(2)).toBe(two.type)
    await d.add(2)
    expect(await d.typeOf(3)).toBe(two.type)
    // a kind still says one, and what is no layout of the deck is none
    await d.add(3, 'title')
    expect(await d.typeOf(4)).toBe('title')
    await d.add(4, 'ppt/slides/slide1.xml')
    expect(await d.typeOf(5)).toBe('obj')
  })
})

describe('another layout for a slide (#386)', () => {
  test('the texts move to the placeholders that match, the empty ones without one go, the others are added; one Undo', async () => {
    const d = await open()
    const was = await d.xml(0)
    const before = texts(was)
    expect(holders(was)).toEqual(['type="ctrTitle"', 'type="subTitle" idx="1"'])
    await d.layout(0, 'obj')
    const now = await d.xml(0)
    expect(holders(now)).toEqual(['type="title"', 'idx="1"'])
    expect(texts(now)).toEqual(before)
    expect(await d.typeOf(0)).toBe('obj')

    // to one without a place for the second: its text stays, where it was
    await d.layout(0, 'titleOnly')
    const only = await d.xml(0)
    expect(texts(only)).toEqual(before)
    expect(only.match(/<a:xfrm>/g)?.length).toBeGreaterThan(0)

    await d.undo()
    await d.undo()
    expect(await d.xml(0)).toBe(was)
    expect(await d.typeOf(0)).toBe('title')
    await d.undo(true)
    expect(await d.typeOf(0)).toBe('obj')

    // blank: what is empty goes, what says something stays
    await d.add(0)
    expect(holders(await d.xml(1))).toHaveLength(2)
    await d.layout(1, 'blank')
    expect(holders(await d.xml(1))).toEqual([])
    await d.layout(1, 'obj')
    expect(holders(await d.xml(1))).toEqual(['type="title"', 'idx="1"'])
  })

  test('in a room both copies write the same, and Undo takes it back, unless a shape was changed since', async () => {
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(sample(), { worker: false, name: 'a.pptx' })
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
          return `${await zip.text('ppt/slides/slide1.xml')}\n${await zip.text('ppt/slides/_rels/slide1.xml.rels')}`
        }),
      )
      expect(y).toBe(x)
      return x
    }
    await settle()
    const { layouts, current } = await a.client.call('pptx.layouts', 0)
    const obj = layouts.find((l) => l.type === 'obj')!.path
    const name = (p: string) => p.split('/').pop()!
    await a.client.call('pptx.shapes', 0, [{ op: 'layout', layout: obj }])
    await settle()
    expect(await saved()).toContain(name(obj))
    await a.client.call('pptx.undo', false)
    await settle()
    let xml = await saved()
    expect(xml).toContain(name(current!))
    expect(xml).toContain('type="ctrTitle"')
    await a.client.call('pptx.undo', true)
    await settle()
    expect(await saved()).toContain(name(obj))

    const top = ((await b.client.call('pptx.slide', 0)) as SlideModel).els.find((e) => e.top !== undefined)!.top!
    await b.client.call('pptx.shapes', 0, [{ op: 'fill', top, color: '#123456' }])
    await settle()
    await a.client.call('pptx.undo', false)
    await settle()
    xml = await saved()
    expect(xml).toContain(name(obj))
    expect(xml).toContain('123456')
  })
})
