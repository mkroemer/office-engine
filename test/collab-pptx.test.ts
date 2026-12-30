import { describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import type { PParaSpec, SlideModel } from '../src/core/pptx/types'
import { CollabHub } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
/** a seeded random stream in [0, 1) */
const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

async function open(hub: CollabHub, name: string, latency: () => number) {
  const client = await DocumentClient.open(Bun.file(S('sample.pptx')) as unknown as Blob, { worker: false })
  const collab = startCollab(client, { transport: new MemoryTransport(hub, latency), room: 'p', user: { name } })
  return { client, collab }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** every slide part of the saved file */
async function dump(client: DocumentClient) {
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  const meta = client.info.pptx!
  const out: string[] = [JSON.stringify(meta.slides.map((s) => [s.path, s.hidden]))]
  for (const s of meta.slides) out.push(new TextDecoder().decode(await zip.bytes(s.path)))
  return out
}

const textShapes = (m: SlideModel) => m.els.filter((e) => e.t === 'shape' && e.sid !== undefined && e.text) as (SlideModel['els'][number] & { t: 'shape' })[]

describe('collab pptx', () => {
  for (const start of [5, 17, 29, 61]) {
    test(`concurrent text, shape and slide edits converge (seed ${start})`, async () => {
      // the edits come from their own stream, so a seed always gives the same script; the latencies, drawn whenever a
      // message happens to be sent, have theirs
      const rand = lcg(start)
      const delay = lcg(start + 1000)
      const hub = new CollabHub()
      const a = await open(hub, 'Ann', () => Math.floor(delay() * 6))
      const b = await open(hub, 'Bob', () => Math.floor(delay() * 6))
      await settle([a.collab, b.collab])
      const before = await dump(a.client)
      const ops: Promise<unknown>[] = []
      const run = (p: Promise<unknown>) => ops.push(p.catch((e) => console.error(e)))
      for (let i = 0; i < 50; i++) {
        const who = rand() < 0.5 ? a : b
        const meta = who.client.info.pptx!
        const si = Math.floor(rand() * Math.min(meta.slides.length, 3))
        // a collaborator may be deleting that slide right now
        const m = await who.client.call('pptx.slide', si).catch(() => null)
        if (!m) continue
        const x = rand()
        const shapes = m.els.filter((e) => e.top !== undefined)
        const el = shapes[Math.floor(rand() * shapes.length)]
        if (x < 0.35) {
          const ts = textShapes(m)
          const t = ts[Math.floor(rand() * ts.length)]
          if (t?.text) {
            const paras: PParaSpec[] = t.text.paras.map((p, k) => ({ k: p.k ?? k, runs: p.runs.map((r) => ({ text: r.text ?? '', src: r.src })) }))
            const mark = (who === a ? ' a' : ' b') + i
            if (paras[0]) paras[0].runs.push({ text: mark })
            run(who.client.call('pptx.setText', si, t.sid!, paras))
          }
        } else if (x < 0.55 && el) run(who.client.call('pptx.shapes', si, [{ op: 'xfrm', top: el.top!, box: { ...el.box, x: el.box.x + 5 * i } }]))
        else if (x < 0.65 && el) run(who.client.call('pptx.shapes', si, [{ op: 'fill', top: el.top!, color: who === a ? '#ff0000' : '#00ff00' }]))
        else if (x < 0.72) run(who.client.call('pptx.shapes', si, [{ op: 'insert', kind: 'rect', box: { x: 10 * i, y: 10, w: 50, h: 50 } }]))
        else if (x < 0.76 && el) run(who.client.call('pptx.shapes', si, [{ op: 'delete', top: el.top! }]))
        else if (x < 0.8) run(who.client.call('pptx.slides', { op: 'add', after: si }))
        else if (x < 0.83) run(who.client.call('pptx.slides', { op: 'move', from: si, to: 0 }))
        else if (x < 0.85 && meta.slides.length > 2) run(who.client.call('pptx.slides', { op: 'delete', index: si }))
        else if (x < 0.95) run(who.client.call('pptx.undo', false))
        else run(who.client.call('pptx.undo', true))
        if (rand() < 0.5) await sleep(Math.floor(rand() * 4))
      }
      await Promise.all(ops)
      await settle([a.collab, b.collab])
      const da = await dump(a.client)
      const db = await dump(b.client)
      // the edits took effect (which of them survive depends on how the concurrent deletes and undos interleave: a
      // count of the text edits that did was 0 on a slow runner)
      expect(da).not.toEqual(before)
      expect(da).toEqual(db)
      const c = await open(hub, 'Cid', () => 0)
      await settle([a.collab, b.collab, c.collab])
      expect(await dump(c.client)).toEqual(da)
      for (const x of [a, b, c]) {
        x.collab.close()
        x.client.destroy()
      }
    }, 30_000)
  }

  test('undo in a table cell reverts that cell after someone else wrote in another cell (#1178)', async () => {
    const { readFileSync } = await import('node:fs')
    const { strFromU8, strToU8, unzipSync, zipSync } = await import('fflate')
    const z = { ...unzipSync(new Uint8Array(readFileSync(S('sample.pptx')))) }
    const tc = (t: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`
    const tbl = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="901" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="1500000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="3000000"/><a:gridCol w="3000000"/></a:tblGrid><a:tr h="750000">${tc('first')}${tc('second')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
    z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', tbl + '</p:spTree>'))
    const src = new Blob([zipSync(z) as BlobPart])

    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(src, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'tbl', user: { name } })
      return { client, collab }
    }
    const cells = async (client: DocumentClient) => {
      const m = (await client.call('pptx.slide', 0)) as SlideModel
      const el = m.els.find((e) => e.t === 'table' && e.sid === 901)
      if (el?.t !== 'table') throw new Error('table missing')
      return el.rows[0].cells.map((c) => c.text?.paras.map((p) => p.runs.map((r) => r.text ?? '').join('')).join('\n') ?? '')
    }
    const a = await join('Ann')
    const b = await join('Bob')
    try {
      await settle([a.collab, b.collab])
      expect(await cells(a.client)).toEqual(['first', 'second'])

      // Ann writes in cell (0,0), Bob writes in cell (0,1)
      const stamp = (await a.client.call('pptx.stamp')) as number
      await a.client.call('pptx.setText', 0, 901, [{ k: 0, runs: [{ text: 'Ann' }] }], [0, 0], true)
      await settle([a.collab, b.collab])
      await b.client.call('pptx.setText', 0, 901, [{ k: 0, runs: [{ text: 'Bob' }] }], [0, 1], true)
      await settle([a.collab, b.collab])
      expect(await cells(a.client)).toEqual(['Ann', 'Bob'])
      expect(await cells(b.client)).toEqual(['Ann', 'Bob'])

      // Bob writing in cell (0,1) should not make Ann think her cell (0,0) was overwritten
      await a.client.call('pptx.setText', 0, 901, [{ k: 0, runs: [{ text: 'Ann2' }] }], [0, 0], true)
      await settle([a.collab, b.collab])
      expect((await a.client.call('pptx.entered', stamp)) as number).toBeGreaterThan(0)

      // Ann undoes twice -> cell (0,0) returns to 'Ann', then 'first'; Bob's cell (0,1) stays 'Bob'
      await a.client.call('pptx.undo', false)
      await settle([a.collab, b.collab])
      expect(await cells(a.client)).toEqual(['Ann', 'Bob'])
      expect(await cells(b.client)).toEqual(['Ann', 'Bob'])

      await a.client.call('pptx.undo', false)
      await settle([a.collab, b.collab])
      expect(await cells(a.client)).toEqual(['first', 'Bob'])
      expect(await cells(b.client)).toEqual(['first', 'Bob'])
      expect(await dump(a.client)).toEqual(await dump(b.client))

      // Ann redoes -> cell (0,0) returns to 'Ann'; Bob's cell (0,1) stays 'Bob'
      await a.client.call('pptx.undo', true)
      await settle([a.collab, b.collab])
      expect(await cells(a.client)).toEqual(['Ann', 'Bob'])
      expect(await cells(b.client)).toEqual(['Ann', 'Bob'])

      // Same-cell overwrite by Bob is not clobbered by Ann's undo
      await b.client.call('pptx.setText', 0, 901, [{ k: 0, runs: [{ text: 'BobOver' }] }], [0, 0], true)
      await settle([a.collab, b.collab])
      await a.client.call('pptx.undo', false)
      await settle([a.collab, b.collab])
      expect(await cells(a.client)).toEqual(['BobOver', 'Bob'])
      expect(await cells(b.client)).toEqual(['BobOver', 'Bob'])
    } finally {
      a.collab.close()
      b.collab.close()
      a.client.destroy()
      b.client.destroy()
    }
  })
})

