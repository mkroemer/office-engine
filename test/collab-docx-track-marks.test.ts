/** Tracked paragraph marks in a room (#770): a change made at the same moment keeps them, and every copy ends alike. */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { Wire } from './collab-fuzz-lib'
import { bareDocx, para } from './docx-builder'

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { client, st, ed }
}

async function join(hub: CollabHub, name: string, src: Blob, base = 0, by?: Wire) {
  const x = await load(src)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const collab = startCollab(x.client, { transport: by ?? new MemoryTransport(hub, () => 1), room: 'd', user: { name }, base })
  return { ...x, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await Bun.sleep(3)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** each paragraph, changes as [+ins] / [-del], `¶+` / `¶-` after one whose mark is a change */
const said = (c: { st: DocState }) =>
  (c.st.blocks as Paragraph[])
    .filter((b) => b.t === 'p')
    .map((p) => p.runs.map((r) => (r.t !== 'text' ? '' : r.tc ? `[${r.tc.k === 'ins' ? '+' : '-'}${r.text}]` : r.text)).join('') + (p.end ? `¶${p.end.k === 'ins' ? '+' : '-'}` : ''))

const at = (pa: string, o: number): Sel => ({ a: { pa, o }, f: { pa, o } })

type Act = (c: Copy) => void
const centred: Act = (b) => ((b.ed.input.lastSel = at('0', 1)), b.ed.setPara({ align: 'center' }, { align: 'center' }))
const CASES: [string, Act, Act, string[]][] = [
  ['Enter, and typing', (a) => opEnter(a.ed, at('0', 2)), (b) => opInsert(b.ed, at('0', 5), '!'), ['Al¶+', 'pha[+!]', 'Beta']],
  ['Enter, and bold', (a) => opEnter(a.ed, at('0', 2)), (b) => ((b.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 5 } }), b.ed.toggle('b')), ['Al¶+', 'pha', 'Beta']],
  ['a join, and typing', (a) => opBackspace(a.ed, at('1', 0)), (b) => opInsert(b.ed, at('0', 5), '!'), ['Alpha[+!]¶-', 'Beta']],
  ['a join, and bold', (a) => opBackspace(a.ed, at('1', 0)), (b) => ((b.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 5 } }), b.ed.toggle('b')), ['Alpha¶-', 'Beta']],
  ['Enter, and centring', (a) => opEnter(a.ed, at('0', 2)), centred, ['Al¶+', 'pha', 'Beta']],
  ['a join, and centring', (a) => opBackspace(a.ed, at('1', 0)), centred, ['Alpha¶-', 'Beta']],
]

describe('tracked paragraph marks in a room', () => {
  test('a page break pasted, and the paragraphs behind it joined: the files of the copies are the same (#667)', async () => {
    const src = await bareDocx('<w:p><w:r><w:t>one</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>two</w:t></w:r></w:p>' + para('mid') + para('end'))
    const hub = new CollabHub()
    const cs = [await join(hub, 'A', src), await join(hub, 'B', src)]
    await settle(cs)
    const [a] = cs
    a.ed.setTracking(true)
    const kept: Record<string, string> = {}
    const clip = { files: [], setData: (k: string, v: string) => (kept[k] = v), getData: (k: string) => kept[k] ?? '' } as unknown as DataTransfer
    a.ed.copy((a.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '2', o: 1 } }), clip, false)
    a.ed.pasteRich((a.ed.input.lastSel = at('3', 3)), clip)
    await settle(cs)
    opBackspace(a.ed, (a.ed.input.lastSel = at('5', 0)))
    await settle(cs)
    const files: string[] = []
    for (const c of cs) {
      expect(said(c)).toEqual(['one', 'two', 'mid', 'end[+one]', '[+twom]'])
      const file = await c.client.call('save')
      const again = await load(file)
      expect(said(again)).toEqual(said(c))
      expect(again.st.blocks.filter((b) => b.t === 'p' && b.br).length).toBe(2)
      again.client.destroy()
      files.push(await (await ZipArchive.open(new BlobSource(file))).text('word/document.xml'))
    }
    expect(files[1]).toBe(files[0])
    for (const c of cs) c.client.destroy()
  })

  for (const [name, mine, theirs, want] of CASES)
    for (const first of [0, 1]) {
      test(`${name}, ${first ? 'the other' : 'the mark'} first`, async () => {
        const src = await bareDocx(para('Alpha') + para('Beta'))
        const hub = new CollabHub()
        const cs = [await join(hub, 'A', src), await join(hub, 'B', src)]
        await settle(cs)
        for (const c of cs) c.ed.setTracking(true)
        const acts = [() => mine(cs[0]), () => theirs(cs[1])]
        acts[first]()
        acts[1 - first]()
        await settle(cs)
        expect(cs.map(said)).toEqual([want, want])
        // and one that joins from a snapshot
        const taken = await DocumentClient.open(src, { worker: false })
        hub.snapshot('d', decode<Snapshot>(encode(await compact(taken, { batches: hub.rooms.get('d')!.log }))))
        taken.destroy()
        const late = await join(hub, 'Late', src, cs[0].collab.session.rev)
        await settle([...cs, late])
        expect(said(late)).toEqual(want)
      })
    }

  test('two delete the same paragraph mark, and one undoes it before the other is known there: it stays deleted, in the file too', async () => {
    const src = await bareDocx(para('Alpha') + para('Beta'))
    const hub = new CollabHub()
    const wires = [new Wire(hub), new Wire(hub)]
    const cs = [await join(hub, 'A', src, 0, wires[0]), await join(hub, 'B', src, 0, wires[1])]
    const idle = async () => {
      for (let i = 0; i < 4; i++) {
        await Bun.sleep(1)
        await Promise.all(cs.map((c) => c.collab.session.idle()))
      }
    }
    const all = async () => {
      for (let i = 0; i < 6; i++) {
        for (const w of wires) while (w.deliverUp());
        await idle()
        for (const w of wires) while (w.deliverDown());
        await idle()
      }
      expect(cs.map((c) => [c.collab.pending, c.collab.status])).toEqual([[0, 'live'], [0, 'live']])
    }
    await all()
    for (const c of cs) {
      c.ed.setTracking(true)
      opBackspace(c.ed, at('1', 0))
    }
    await idle()
    for (const w of wires) w.deliverUp()
    // (A hears that its own is in, not yet of B's)
    wires[0].deliverDown()
    await idle()
    cs[0].ed.undo()
    await all()
    expect(cs.map(said)).toEqual([['Alpha¶-', 'Beta'], ['Alpha¶-', 'Beta']])
    for (const c of cs) {
      const back = await load(await c.client.call('save'))
      expect(said(back)).toEqual(['Alpha¶-', 'Beta'])
      back.client.destroy()
      c.client.destroy()
    }
  })

  test('Enter and a join, undone and redone, in every copy', async () => {
    const src = await bareDocx(para('Alpha') + para('Beta'))
    const hub = new CollabHub()
    const cs = [await join(hub, 'A', src), await join(hub, 'B', src)]
    await settle(cs)
    cs[0].ed.setTracking(true)
    const step = async (act: () => void, want: string[]) => {
      act()
      await settle(cs)
      expect(cs.map(said)).toEqual([want, want])
    }
    await step(() => opBackspace(cs[0].ed, at('1', 0)), ['Alpha¶-', 'Beta'])
    await step(() => cs[0].ed.undo(), ['Alpha', 'Beta'])
    await step(() => cs[0].ed.redo(), ['Alpha¶-', 'Beta'])
    await step(() => opEnter(cs[0].ed, at('1', 2)), ['Alpha¶-', 'Be¶+', 'ta'])
    await step(() => cs[0].ed.undo(), ['Alpha¶-', 'Beta'])
    await step(() => void cs[1].ed.review(false, true), ['Alpha', 'Beta'])
  })
})

describe('random tracked edits in a room, with a page break and empty paragraphs: both copies save the same', () => {
  let seed = 1
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const view = (c: Copy) => (c.st.blocks as Paragraph[]).map((p) => (p.br ? '(br)' : '') + p.runs.map((r) => (r.t !== 'text' ? '^' : r.tc ? `[${r.tc.k}:${r.text}]` : r.text)).join('') + (p.end ? `¶${p.end.k}` : ''))
  const xml = async (c: Copy) => (await (await ZipArchive.open(new BlobSource(await c.client.call('save')))).text('word/document.xml')).replace(/ w(?:14|16du)?:(?:id|date|dateUtc)="[^"]*"/g, '')

  for (let run = 0; run < 25; run++) {
    test(`run ${run}`, async () => {
      seed = run * 911 + 7
      const src = await bareDocx(para('Alpha one') + '<w:p><w:r><w:t>Beta</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>tail</w:t></w:r></w:p>' + para('Gamma') + para('') + para('Delta'))
      const hub = new CollabHub()
      const cs = [await join(hub, 'A', src), await join(hub, 'B', src)]
      await settle(cs)
      for (const c of cs) c.ed.setTracking(true)
      const log: string[] = []
      for (let step = 0; step < 4; step++) {
        const n = 1 + rnd(2)
        let who = rnd(2)
        for (let k = 0; k < n; k++, who = 1 - who) {
          const c = cs[who]
          const i = rnd(c.st.blocks.length)
          const len = (c.st.blocks[i] as Paragraph).runs.reduce((n, r) => n + (r.t === 'text' ? r.text.length : 1), 0)
          const o = rnd(3) === 0 ? (rnd(2) ? 0 : len) : rnd(len + 1)
          const s = at(String(i), o)
          c.ed.input.lastSel = s
          const op = ['type', 'enter', 'back', 'del', 'accAll', 'rejAll', 'accOne', 'rejOne', 'undo', 'sel'][rnd(10)]
          log.push(`${'AB'[who]} ${op} ${i},${o}`)
          if (op === 'type') opInsert(c.ed, s, 'q')
          else if (op === 'enter') opEnter(c.ed, s)
          else if (op === 'back') opBackspace(c.ed, s)
          else if (op === 'del') opDeleteForward(c.ed, s)
          else if (op === 'accAll' || op === 'rejAll') c.ed.review(op === 'accAll', true)
          else if (op === 'accOne' || op === 'rejOne') c.ed.review(op === 'accOne')
          else if (op === 'undo') c.ed.undo()
          else if (i + 1 < c.st.blocks.length) opDelete(c.ed, (c.ed.input.lastSel = { a: { pa: String(i), o }, f: { pa: String(i + 1), o: 0 } }))
        }
        await settle(cs)
        expect([log, view(cs[1])]).toEqual([log, view(cs[0])])
      }
      expect([log, await xml(cs[1])]).toEqual([log, await xml(cs[0])])
      for (const c of cs) c.client.destroy()
    })
  }
})
