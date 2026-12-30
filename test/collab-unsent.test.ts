import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab, type CollabOptions } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { registerHost } from '../src/collab/hosts'
import { MemoryTransport } from '../src/collab/transport'
import { encode } from '../src/collab/codec'
import { CollabSession } from '../src/collab/session'
import { OPS_REV, TOO_LARGE, type Batch, type Snapshot, type UserInfo } from '../src/collab/protocol'
import { DocumentClient } from '../src/core/worker/client'
import type { Block, Paragraph } from '../src/core/docx/types'
import type { PParaSpec, SlideModel } from '../src/core/pptx/types'
import { openSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun } from '../src/react/edit/rich'
import { Disk, type Page } from './unsent-disk'
import { PictureError, refusedFormat } from '../src/react/edit/picture'
import { idsTwice } from './collab-fuzz-docx'
import { arrived, moveUp, refusal, UNSENT_TRIES, type UnsentHead, type UnsentReason } from '../src/collab/unsent'

// (a picture's size is read by the browser's Image, which the tests do not have)
if (!('Image' in globalThis)) {
  ;(globalThis as Record<string, unknown>).Image = class {
    naturalWidth = 1
    naturalHeight = 1
    onload?: () => void
    set src(_: string) {
      queueMicrotask(() => this.onload?.())
    }
  }
}
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

type Kind = 'docx' | 'xlsx' | 'pptx'
const KINDS: Kind[] = ['docx', 'xlsx', 'pptx']
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const sample = (kind: Kind) => Bun.file(`${import.meta.dir}/../playground/public/samples/sample.${kind}`) as unknown as Blob

interface Copy {
  kind: Kind
  client: DocumentClient
  collab: Collab
  transport: MemoryTransport
  page?: Page
  base?: number
  st?: DocState
  editor?: DocxEditor
}

interface Opts {
  disk?: Disk
  page?: Page
  user?: UserInfo
  room?: string
  file?: Blob
  base?: number
  offline?: boolean
  /** called before anything arrives */
  joins?: (c: Copy) => void
  keepUnsent?: CollabOptions['keepUnsent']
  latency?: number
}

async function open(kind: Kind, hub: CollabHub, name: string, o: Opts = {}): Promise<Copy> {
  const client = await DocumentClient.open(o.file ?? sample(kind), { worker: false })
  let st: DocState | undefined
  let editor: DocxEditor | undefined
  if (kind === 'docx') {
    const state: DocState = (st = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 })
    client.on('docx:blocks', (b) => state.blocks.push(...b))
    const done = new Promise<void>((r) => client.on('docx:done', () => r()))
    void client.call('docx.start')
    await done
    editor = new DocxEditor(client, state, () => {})
    registerHost(client, 'docx', { editor, st: state })
  } else if (kind === 'xlsx') await client.call('xlsx.load', 0)
  const page = o.page ?? o.disk?.page()
  const transport = new MemoryTransport(hub, o.latency ?? 0)
  const collab = startCollab(client, { transport, room: o.room ?? 'r', user: o.user ?? { name }, base: o.base, keepUnsent: o.keepUnsent ?? page ?? false })
  const c: Copy = { kind, client, collab, transport, page, base: o.base, st, editor }
  if (o.offline) transport.drop()
  o.joins?.(c)
  return c
}

async function until(check: () => boolean, what = 'condition') {
  for (let i = 0; i < 500; i++) {
    if (check()) return
    await sleep(4)
  }
  throw new Error(`timed out: ${what}`)
}
const live = (c: Copy) => until(() => c.collab.status === 'live', `live (${c.collab.status}: ${c.collab.session.error})`)

async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(8)
    // (the queue as it is at the call: what arrives while it is waited for is not in it, so asked again below)
    const queues = cs.map((c) => c.collab.session.idle())
    await Promise.all(queues)
    if (cs.every((c, k) => c.collab.session.idle() === queues[k]) && cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) {
      while (cs.some((c) => c.editor?.busy)) await sleep(4)
      return
    }
  }
  throw new Error(`did not settle: ${cs.map((c) => `${c.collab.status}/${c.collab.pending}/${c.collab.session.rev} ${c.collab.session.error ?? ''}`)}`)
}

/** what is typed is on the device, and the page goes without a word */
async function die(c: Copy) {
  await until(() => c.collab.kept, 'kept')
  c.page!.die()
  c.collab.close()
}

const digest = async (c: Copy) => {
  while (c.editor?.busy) await sleep(4)
  return c.client.direct('collab.digest')
}

/** all the copies and one that joins now hold one document */
async function same(hub: CollabHub, copies: Copy[], o: Opts = {}) {
  const late = await open(copies[0].kind, hub, 'late', o)
  await settle([...copies, late])
  const d = await Promise.all([...copies, late].map(digest))
  expect(new Set(d).size).toBe(1)
  late.collab.close()
}

const flat = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => flat(c.blocks))) : []))
const caret = (_c: Copy, p: number, o = 0) => ({ a: { pa: String(p), o }, f: { pa: String(p), o } })
const textOf = (p: Paragraph) => runsText(p.runs as RRun[])
/** the index of the nth top-level paragraph with some text */
const para = (c: Copy, n: number) => c.st!.blocks.map((b, i) => (b.t === 'p' && textOf(b).length > 8 ? i : -1)).filter((i) => i >= 0)[n]

async function xml(c: Copy, part: RegExp): Promise<string> {
  while (c.editor?.busy) await sleep(4)
  const zip = await ZipArchive.open(await openSource(await c.client.call('save')))
  let out = ''
  for (const { name } of zip.list()) if (part.test(name)) out += new TextDecoder().decode(await zip.bytes(name))
  return out
}
const count = (s: string, what: string) => s.split(what).length - 1

/** every cell of the first sheet, "row,col=value" */
async function cells(c: Copy, sheet = 0): Promise<string[]> {
  await c.client.call('xlsx.load', sheet)
  const b = await c.client.call('xlsx.block', sheet, 0, 80)
  return b.rows.flatMap((r) => r.cells.map((x) => `${r.r},${x[0]}=${String(x[1])}`))
}
const at = async (c: Copy, value: string) => (await cells(c)).filter((x) => x.endsWith(`=${value}`)).map((x) => x.split('=')[0])

const slideText = async (c: Copy, slide: number) => (await c.client.call('pptx.slide', slide)) as SlideModel
async function typeSlide(c: Copy, mark: string, slide = 0) {
  const m = await slideText(c, slide)
  const el = m.els.find((e) => e.t === 'shape' && e.sid !== undefined && e.text) as SlideModel['els'][number] & { t: 'shape' }
  const paras: PParaSpec[] = el.text!.paras.map((p, k) => ({ k: p.k ?? k, runs: p.runs.map((r) => ({ text: r.text ?? '', src: r.src })) }))
  paras[0].runs.push({ text: mark })
  await c.client.call('pptx.setText', slide, el.sid!, paras)
}

/** types `mark` somewhere of its own (`n`: which place) */
async function type(c: Copy, mark: string, n = 0) {
  if (c.kind === 'docx') opInsert(c.editor!, caret(c, para(c, n)), mark)
  else if (c.kind === 'xlsx') await c.client.call('xlsx.set', 0, [{ r: 30 + n, c: 1, input: mark }])
  else await typeSlide(c, mark, n)
}
/** how often `mark` is in the document */
async function times(c: Copy, mark: string): Promise<number> {
  if (c.kind === 'docx') return count(await xml(c, /word\/document\.xml$/), mark)
  if (c.kind === 'xlsx') return (await at(c, mark)).length
  return count(await xml(c, /ppt\/slides\/slide\d+\.xml$/), mark)
}

const comment = (id: string, text: string, kind: Kind) => ({
  id,
  author: { name: 'Ann' },
  time: '2026-01-02T03:04:05Z',
  text,
  ...(kind === 'xlsx' ? { at: { sheet: 'xl/worksheets/sheet1.xml', r: 2, c: 2 } } : kind === 'pptx' ? { at: { slide: 'ppt/slides/slide1.xml', x: 10, y: 10 } } : {}),
})

/** a picture, a comment, and what waits for the hub: a row, a slide */
async function others(c: Copy): Promise<Promise<unknown>[]> {
  const bytes = () => PNG.slice().buffer as ArrayBuffer
  const waits: Promise<unknown>[] = []
  if (c.kind === 'docx') {
    await c.editor!.insertImages([new Blob([bytes()], { type: 'image/png' })], caret(c, para(c, 1)))
  } else if (c.kind === 'xlsx') {
    await c.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: 3, c1: 3, px: 222 })
    waits.push(c.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }))
  } else {
    const rid = await c.client.call('pptx.image', 0, bytes(), 'png')
    await c.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', rid, box: { x: 10, y: 10, w: 50, h: 50 } }] as never)
    waits.push(c.client.call('pptx.slides', { op: 'add', after: 0 }))
  }
  await c.client.call('comments.set', 'c-kept', comment('c-kept', 'kept comment', c.kind) as never)
  // (they end with the page)
  return waits.map((w) => w.catch(() => undefined))
}

async function othersThere(c: Copy, pictures: number) {
  const comments = await c.client.call('comments.list')
  expect(comments.filter((x) => x.text === 'kept comment').length).toBe(1)
  if (c.kind === 'docx') expect(count(await xml(c, /word\/document\.xml$/), '<pic:pic')).toBe(pictures + 1)
}

describe('unsent changes survive a reload', () => {
  for (const kind of KINDS) {
    test(`${kind}: typed offline, the page reloaded, online again: there once, for both`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      const bo = await open(kind, hub, 'Bo')
      const a = await open(kind, hub, 'Ann', { disk })
      await Promise.all([live(a), live(bo)])
      const pictures = kind === 'docx' ? count(await xml(a, /word\/document\.xml$/), '<pic:pic') : 0
      const before = kind === 'pptx' ? a.client.info.pptx!.slides.length : kind === 'xlsx' ? await at(a, 'Widget') : []
      a.transport.drop()
      await type(a, 'KEPTMARK')
      await others(a)
      await until(() => a.collab.kept, 'kept')
      await die(a)
      expect(disk.list().length).toBe(1)
      expect(await times(bo, 'KEPTMARK')).toBe(0)

      const again = await open(kind, hub, 'Ann', { disk })
      await live(again)
      await settle([again, bo])
      for (const c of [again, bo]) {
        // (a row inserted above after it was typed moved it down, once)
        expect(await times(c, 'KEPTMARK')).toBe(1)
        await othersThere(c, pictures)
      }
      if (kind === 'xlsx') {
        expect(await at(bo, 'KEPTMARK')).toEqual(['31,1'])
        const row = (x: string) => Number(x.split(',')[0])
        expect((await at(bo, 'Widget')).map(row)).toEqual((before as string[]).map((x) => row(x) + 1))
      }
      if (kind === 'pptx') expect(bo.client.info.pptx!.slides.length).toBe((before as number) + 1)
      await same(hub, [again, bo])
      await sleep(20)
      expect(disk.list()).toEqual([])
      again.collab.close()
      bo.collab.close()
    })

    for (const snapshot of [false, true]) {
      test(`${kind}: sent and sequenced, never acknowledged${snapshot ? ', opened again from a snapshot taken since' : ''}: there once`, async () => {
        const batches: Batch[] = []
        const hub = new CollabHub({ onBatch: (_, b) => void batches.push(b) })
        const disk = new Disk()
        const a = await open(kind, hub, 'Ann', { disk })
        await live(a)
        const pictures = kind === 'docx' ? count(await xml(a, /word\/document\.xml$/), '<pic:pic') : 0
        // (nothing more reaches this page)
        a.transport.onMessage = () => {}
        await type(a, 'ONCEMARK')
        // a row, and what is typed under it while it waits
        const waits = await others(a)
        await until(() => batches.length > 0, 'sequenced')
        await until(() => a.collab.kept)
        await die(a)
        void waits
        const bo = await open(kind, hub, 'Bo')
        await live(bo)
        await type(bo, 'BOMARK', 1)
        await settle([bo])
        let from: Opts = {}
        if (snapshot) {
          const client = await DocumentClient.open(sample(kind), { worker: false })
          if (kind === 'xlsx') await client.call('xlsx.load', 0)
          const snap: Snapshot = await compact(client, { batches })
          expect(hub.snapshot('r', snap)).toBe(true)
          from = { base: snap.seq, ...(kind === 'docx' ? {} : { file: await client.call('save') }) }
        }
        const again = await open(kind, hub, 'Ann', { disk, ...from })
        await live(again)
        await settle([again, bo])
        for (const c of [again, bo]) {
          expect(await times(c, 'ONCEMARK')).toBe(1)
          await othersThere(c, pictures)
        }
        await same(hub, [again, bo], from)
        await sleep(20)
        expect(disk.list()).toEqual([])
        again.collab.close()
        bo.collab.close()
      })
    }

    test(`${kind}: others edited meanwhile, snapshot and all: the copies end equal`, async () => {
      for (const snapshot of [false, true]) {
        const batches: Batch[] = []
        const hub = new CollabHub({ onBatch: (_, b) => void batches.push(b) })
        const disk = new Disk()
        const bo = await open(kind, hub, 'Bo')
        const a = await open(kind, hub, 'Ann', { disk })
        await Promise.all([live(a), live(bo)])
        await type(bo, 'first', 1)
        await settle([a, bo])
        a.transport.drop()
        await type(a, 'MINE')
        await type(a, 'ALSO', 1)
        await die(a)
        // the same place, rows above it, the place gone
        await type(bo, 'THEIRS')
        if (kind === 'docx') {
          opEnter(bo.editor!, caret(bo, para(bo, 0), 3))
          const gone = para(bo, 1)
          bo.editor!.replace([String(gone)], [], bo.editor!.input.lastSel ?? caret(bo, 0), { history: true, label: 'delete' })
        } else if (kind === 'xlsx') {
          await bo.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 3 })
          await bo.client.call('xlsx.set', 0, [{ r: 33, c: 1, input: 'over' }])
        } else {
          await bo.client.call('pptx.slides', { op: 'delete', index: 1 })
          await bo.client.call('pptx.slides', { op: 'add', after: -1 })
        }
        await settle([bo])
        let from: Opts = {}
        if (snapshot) {
          const client = await DocumentClient.open(sample(kind), { worker: false })
          if (kind === 'xlsx') await client.call('xlsx.load', 0)
          const snap = await compact(client, { batches })
          expect(hub.snapshot('r', snap)).toBe(true)
          from = { base: snap.seq, ...(kind === 'docx' ? {} : { file: await client.call('save') }) }
        }
        const again = await open(kind, hub, 'Ann', { disk, ...from })
        await live(again)
        await settle([again, bo])
        expect(await again.collab.unsent()).toEqual([])
        await same(hub, [again, bo], from)
        await sleep(20)
        expect(disk.list()).toEqual([])
        again.collab.close()
        bo.collab.close()
      }
    })

    test(`${kind}: typing at once after the reload`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      const bo = await open(kind, hub, 'Bo')
      const a = await open(kind, hub, 'Ann', { disk, latency: 5 })
      await Promise.all([live(a), live(bo)])
      a.transport.drop()
      await type(a, 'BEFORE')
      await die(a)
      const again = await open(kind, hub, 'Ann', { disk, latency: 15 })
      await live(again)
      expect(again.collab.pending).toBeGreaterThan(0)
      await type(again, 'AFTER', 1)
      await settle([again, bo])
      expect([await times(bo, 'BEFORE'), await times(bo, 'AFTER')]).toEqual([1, 1])
      await same(hub, [again, bo])
      again.collab.close()
      bo.collab.close()
    })
  }
})

describe('two tabs of one person', () => {
  for (const kind of KINDS) {
    test(`${kind}: both offline and reloaded, one after the other and together`, async () => {
      for (const together of [false, true]) {
        const hub = new CollabHub()
        const disk = new Disk()
        const bo = await open(kind, hub, 'Bo')
        const one = await open(kind, hub, 'Ann', { disk })
        const two = await open(kind, hub, 'Ann', { disk })
        await Promise.all([live(one), live(two), live(bo)])
        one.transport.drop()
        two.transport.drop()
        await type(one, 'TABONE')
        await type(two, 'TABTWO', 1)
        await die(one)
        await die(two)
        expect(disk.list().length).toBe(2)
        const pages = together ? await Promise.all([open(kind, hub, 'Ann', { disk }), open(kind, hub, 'Ann', { disk })]) : [await open(kind, hub, 'Ann', { disk })]
        await Promise.all(pages.map(live))
        await settle([...pages, bo])
        await until(() => disk.list().length === 0, 'both taken up')
        await settle([...pages, bo])
        expect([await times(bo, 'TABONE'), await times(bo, 'TABTWO')]).toEqual([1, 1])
        await same(hub, [...pages, bo])
        for (const c of [...pages, bo]) c.collab.close()
      }
    })
  }

  test('one closed and one going on: the living one is left alone', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const one = await open('xlsx', hub, 'Ann', { disk })
    const two = await open('xlsx', hub, 'Ann', { disk })
    await Promise.all([live(one), live(two)])
    one.transport.drop()
    two.transport.drop()
    await type(one, 'TABONE')
    await type(two, 'TABTWO', 1)
    await until(() => two.collab.kept)
    await die(one)
    const again = await open('xlsx', hub, 'Ann', { disk })
    await live(again)
    await settle([again])
    expect([await times(again, 'TABONE'), await times(again, 'TABTWO')]).toEqual([1, 0])
    expect(disk.list().length).toBe(1)
    two.transport.connect()
    await settle([again, two])
    expect([await times(again, 'TABONE'), await times(again, 'TABTWO')]).toEqual([1, 1])
    await until(() => disk.list().length === 0)
    again.collab.close()
    two.collab.close()
  })
})

describe('changes that cannot be put back', () => {
  /** a page of Ann that died offline with 'LOSTMARK' typed */
  async function left(kind: Kind, hub: CollabHub, disk: Disk, o: { after?: number } = {}) {
    const a = await open(kind, hub, 'Ann', { disk })
    await live(a)
    for (let i = 0; i < (o.after ?? 0); i++) await type(a, 'x' + i, 1)
    await settle([a])
    a.transport.drop()
    await type(a, 'LOSTMARK')
    await die(a)
  }
  /** the next page opens, is told, and the one after it is clean */
  async function refused(kind: Kind, hub: CollabHub, disk: Disk, reason: UnsentReason, o: Opts = {}) {
    const again = await open(kind, hub, 'Ann', { disk, ...o })
    await live(again)
    await settle([again])
    const told = await again.collab.unsent()
    expect(told.map((u) => [u.reason, u.changes > 0, u.time > 0])).toEqual([[reason, true, true]])
    expect(told[0].text).toContain('LOSTMARK')
    expect(await times(again, 'LOSTMARK')).toBe(0)
    again.page!.die()
    again.collab.close()
    const next = await open(kind, hub, 'Ann', { disk, ...o })
    await live(next)
    await settle([next])
    expect(next.collab.status).toBe('live')
    // still there until the person removes it
    expect((await next.collab.unsent()).length).toBe(1)
    await next.collab.discardUnsent(told[0].id)
    expect(await next.collab.unsent()).toEqual([])
    expect(disk.list()).toEqual([])
    next.collab.close()
  }

  for (const kind of KINDS) {
    test(`${kind}: made with another revision of the operations`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      await left(kind, hub, disk)
      for (const h of disk.heads.values()) h.ops = OPS_REV - 1
      await refused(kind, hub, disk, 'version')
    })

    test(`${kind}: the room was reset`, async () => {
      for (const after of [0, 2]) {
        const hub = new CollabHub()
        const disk = new Disk()
        await left(kind, hub, disk, { after })
        hub.reset('r')
        const bo = await open(kind, hub, 'Bo')
        await live(bo)
        for (let i = 0; i < 3; i++) await type(bo, 'n' + i, 1)
        await settle([bo])
        bo.collab.close()
        // (a record at batch 0 is told from the new room's by its file, which here is the same: the room is as it was)
        if (after) await refused(kind, hub, disk, 'reset')
      }
    })

    test(`${kind}: the file at batch 0 is another one`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      await left(kind, hub, disk)
      for (const h of disk.heads.values()) h.file = 'another'
      await refused(kind, new CollabHub(), disk, 'reset')
    })

    test(`${kind}: older than the history the room has`, async () => {
      const batches: Batch[] = []
      const hub = new CollabHub({ onBatch: (_, b) => void batches.push(b) })
      const disk = new Disk()
      await left(kind, hub, disk, { after: 1 })
      const bo = await open(kind, hub, 'Bo')
      await live(bo)
      for (let i = 0; i < 4; i++) {
        await type(bo, 'n' + i, 1)
        await settle([bo])
      }
      const client = await DocumentClient.open(sample(kind), { worker: false })
      if (kind === 'xlsx') await client.call('xlsx.load', 0)
      const snap = await compact(client, { batches, window: 2 })
      expect(hub.snapshot('r', snap)).toBe(true)
      bo.collab.close()
      await refused(kind, hub, disk, 'old', { base: snap.seq, ...(kind === 'docx' ? {} : { file: await client.call('save') }) })
    })

    test(`${kind}: opened as another kind of document`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      await left(kind, hub, disk)
      for (const h of disk.heads.values()) h.kind = 'other'
      await refused(kind, hub, disk, 'kind')
    })

    test(`${kind}: a connection that only reads now: kept for the next try, and said after the third`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      await left(kind, hub, disk)
      const connect = hub.connect.bind(hub)
      hub.connect = (send) => connect(send, { readOnly: true })
      for (let i = 1; i <= UNSENT_TRIES; i++) {
        const again = await open(kind, hub, 'Ann', { disk })
        await until(() => again.collab.status === 'error')
        expect(again.collab.session.error).toContain('cannot edit')
        await until(() => disk.list()[0]?.denied === i, `denied ${i}`)
        expect(disk.list()[0].refused).toBe(i < UNSENT_TRIES ? undefined : 'failed')
        again.page!.die()
        again.collab.close()
      }
      const next = await open(kind, hub, 'Ann', { disk })
      await live(next)
      await settle([next])
      expect((await next.collab.unsent()).map((u) => u.reason)).toEqual(['failed'])
      expect((await next.collab.unsent())[0].text).toContain('LOSTMARK')
      next.collab.close()
    })

    test(`${kind}: a connection that only read for a while: sent once it may`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      await left(kind, hub, disk)
      const connect = hub.connect.bind(hub)
      hub.connect = (send) => connect(send, { readOnly: true })
      const again = await open(kind, hub, 'Ann', { disk })
      await until(() => again.collab.status === 'error')
      await until(() => disk.list()[0]?.denied === 1, 'denied')
      again.page!.die()
      again.collab.close()
      hub.connect = connect
      const next = await open(kind, hub, 'Ann', { disk })
      await live(next)
      await settle([next])
      expect([await times(next, 'LOSTMARK'), await next.collab.unsent()]).toEqual([1, []])
      await sleep(10)
      expect(disk.list()).toEqual([])
      next.collab.close()
    })

    test(`${kind}: an operation that cannot be applied`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      await left(kind, hub, disk)
      const bad = { docx: { t: 'call', method: 'open', args: [] }, xlsx: null, pptx: null }[kind]
      for (const rows of disk.rows.values()) {
        const [n, item] = [...rows][0]
        // (refused where it is applied: a call that is not one a client makes, an engine that throws)
        rows.set(n, bad ? { op: { t: 'paras', before: [], next: [{ t: 'p', pid: 'no' }] } } : { op: { ...(item.op as object), boom: true } })
        void n
      }
      const again = await open(kind, hub, 'Ann', { disk })
      const direct = again.client.direct.bind(again.client) as (m: string, ...a: unknown[]) => Promise<unknown>
      again.client.direct = ((m: string, ...a: unknown[]) => ((a[0] as { boom?: boolean } | undefined)?.boom ? Promise.reject(new Error('boom')) : direct(m, ...a))) as never
      await live(again)
      await settle([again])
      expect((await again.collab.unsent()).map((u) => u.reason)).toEqual(['failed'])
      expect(again.collab.session.rev).toBe(0)
      again.collab.close()
    })
  }

  test('a record a page dies of, again and again, is set aside', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    await left('xlsx', hub, disk)
    for (const h of disk.heads.values()) h.tries = 3
    await refused('xlsx', hub, disk, 'failed')
  })

  test('a viewer that is not editable takes nothing up, and does once it is', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    await left('xlsx', hub, disk)
    const again = await open('xlsx', hub, 'Ann', { disk })
    again.collab.session.setWritable(false)
    await live(again)
    await settle([again])
    expect([await times(again, 'LOSTMARK'), disk.list().length, disk.locks.size]).toEqual([0, 1, 0])
    again.collab.session.setWritable(true)
    await until(() => disk.list().length === 0, 'taken up')
    await settle([again])
    expect(await times(again, 'LOSTMARK')).toBe(1)
    again.collab.close()
  })
})

describe('whose they are, and where nothing is kept', () => {
  async function left(hub: CollabHub, disk: Disk, o: Opts = {}) {
    const a = await open('xlsx', hub, 'Ann', { disk, ...o })
    await live(a)
    a.transport.drop()
    await type(a, 'ANNMARK')
    await die(a)
  }

  test('another user, or another room, neither takes them nor hears of them', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    await left(hub, disk)
    for (const o of [{ user: { name: 'Ben' } }, { user: { id: 'u2', name: 'Ann' } }, { room: 'other' }] as Opts[]) {
      const c = await open('xlsx', hub, 'Ann', { disk, ...o })
      await live(c)
      await settle([c])
      expect(await times(c, 'ANNMARK')).toBe(0)
      expect(await c.collab.unsent()).toEqual([])
      c.collab.close()
    }
    expect(disk.list().length).toBe(1)
  })

  test('a user with an id is the same one under another name', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    await left(hub, disk, { user: { id: 'u1', name: 'Ann' } })
    const c = await open('xlsx', hub, 'Ann', { disk, user: { id: 'u1', name: 'Ann B.' } })
    await live(c)
    await settle([c])
    expect(await times(c, 'ANNMARK')).toBe(1)
    c.collab.close()
  })

  test('the option off, and no IndexedDB: nothing is kept or read, nothing fails', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    await left(hub, disk)
    // (`true`: the browser's store, and there is none here)
    for (const keepUnsent of [false, true]) {
      const c = await open('xlsx', hub, 'Ann', { keepUnsent })
      await live(c)
      c.transport.drop()
      await type(c, 'GONE')
      expect(c.collab.kept).toBe(false)
      c.transport.connect()
      await settle([c])
      expect(await times(c, 'ANNMARK')).toBe(0)
      c.collab.close()
    }
    expect(disk.list().length).toBe(1)
  })

  test('a store that fails: the status does not claim it, what was older goes before its changes are sent', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const a = await open('xlsx', hub, 'Ann', { disk })
    await live(a)
    a.transport.drop()
    await type(a, 'ONE')
    await until(() => a.collab.kept)
    a.page!.fail = () => true
    await type(a, 'TWO', 1)
    await a.collab.session.idle()
    await sleep(10)
    expect(a.collab.kept).toBe(false)
    // (what was written stays while nothing is sent: it is a part of what was typed)
    expect(disk.list().length).toBe(1)
    a.transport.connect()
    await settle([a])
    expect(disk.list()).toEqual([])
    expect([await times(a, 'ONE'), await times(a, 'TWO')]).toEqual([1, 1])
    a.page!.die()
    a.collab.close()
    const again = await open('xlsx', hub, 'Ann', { disk })
    await live(again)
    await settle([again])
    expect([again.collab.session.rev, await times(again, 'ONE')]).toEqual([1, 1])
    again.collab.close()
  })

  test('a take that fails leaves the record where it is, and sends nothing of it', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    await left(hub, disk)
    const page = disk.page()
    const [old] = disk.list()
    page.fail = (h) => h.id !== old.id
    const again = await open('xlsx', hub, 'Ann', { page })
    await live(again)
    await settle([again])
    expect([await times(again, 'ANNMARK'), again.collab.session.rev, disk.list().length]).toEqual([0, 0, 1])
    page.die()
    again.collab.close()
    const next = await open('xlsx', hub, 'Ann', { disk })
    await live(next)
    await settle([next])
    expect(await times(next, 'ANNMARK')).toBe(1)
    next.collab.close()
  })

  // (the order a page can die in: what was typed offline is written, then sent, and the page goes before it is written
  // that it was)
  test('a batch goes at once, and one the record did not hear of is not sent twice', async () => {
    for (const waiting of [false, true]) {
      const batches: Batch[] = []
      const hub = new CollabHub({ onBatch: (_, b) => void batches.push(b) })
      const disk = new Disk()
      const a = await open('xlsx', hub, 'Ann', { disk })
      await live(a)
      a.transport.drop()
      await type(a, 'ONCE', 3)
      // (behind an op that waits for the hub, the next batch: the record names that one too)
      if (waiting) {
        void a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }).catch(() => {})
        await type(a, 'THEN', 1)
      }
      await until(() => a.collab.kept, 'kept')
      a.page!.write = () => new Promise(() => {})
      a.transport.connect()
      await until(() => batches.length === (waiting ? 2 : 1), 'sent')
      a.page!.die()
      a.collab.close()
      const again = await open('xlsx', hub, 'Ann', { disk })
      await live(again)
      await settle([again])
      expect([batches.length, await times(again, 'ONCE'), await again.collab.unsent()]).toEqual([waiting ? 2 : 1, 1, []])
      await sleep(10)
      expect(disk.list()).toEqual([])
      again.collab.close()
    }
  })

  test('a store that never answers holds nothing up', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const a = await open('xlsx', hub, 'Ann', { disk })
    await live(a)
    a.page!.write = () => new Promise(() => {})
    await type(a, 'SENT')
    await sleep(3300)
    await settle([a])
    expect(a.collab.kept).toBe(false)
    // (once given up, nothing waits for it again)
    const started = Date.now()
    await type(a, 'ALSO', 1)
    await settle([a])
    expect([a.collab.session.rev, Date.now() - started < 1000]).toEqual([2, true])
    a.collab.close()
  }, 15_000)

  test('docx: paragraphs made before the reload keep ids of their own, also where the hub gives the site again', async () => {
    const disk = new Disk()
    const enter = (c: Copy, mark: string) => {
      const p = para(c, 0)
      opEnter(c.editor!, caret(c, p, textOf(c.st!.blocks[p] as Paragraph).length))
      opInsert(c.editor!, caret(c, p + 1), mark)
    }
    const first = new CollabHub()
    const a = await open('docx', first, 'Ann', { disk })
    await live(a)
    a.transport.drop()
    enter(a, 'NEWONE')
    await die(a)
    // (restarted: it knows of no site it gave)
    const hub = new CollabHub()
    const again = await open('docx', hub, 'Ann', { disk })
    await live(again)
    await settle([again])
    expect(again.collab.session.site).toBe(a.collab.session.site)
    enter(again, 'NEWTWO')
    await settle([again])
    expect(idsTwice(again.st!.blocks)).toEqual([])
    expect([await times(again, 'NEWONE'), await times(again, 'NEWTWO')]).toEqual([1, 1])
    await same(hub, [again])
    again.collab.close()
  })

  test('a record older than the session’s window of batches is still taken up while the room has them', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const seen: string[][] = []
    const join = async (name: string, page = disk.page()) => {
      const doc: string[] = []
      seen.push(doc)
      const transport = new MemoryTransport(hub)
      const session = new CollabSession<string>(
        transport,
        { transform: (o) => o, apply: (o) => ({ undo: doc.push(o) }), revert: () => void doc.pop() },
        { room: 'w', user: { name }, logWindow: 2, unsent: { store: page, kind: 'x' } },
      )
      await until(() => session.status === 'live')
      return { session, transport, page, doc }
    }
    const a = await join('Ann')
    a.transport.drop()
    a.session.push('mine', 0)
    await until(() => a.session.kept)
    a.page.die()
    a.session.close()
    const bo = await join('Bo')
    for (let i = 0; i < 8; i++) {
      await bo.session.submit('b' + i)
      await until(() => bo.session.pending === 0)
    }
    const again = await join('Ann')
    await until(() => again.session.pending === 0 && bo.session.rev === 9)
    expect(again.doc.at(-1)).toBe('mine')
    expect(await again.session.unsent()).toEqual([])
    bo.session.close()
    again.session.close()
  })

  test('the session that takes over a document goes on with its record', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const page = disk.page()
    const a = await open('xlsx', hub, 'Ann', { page, user: { id: 'u1', name: 'Ann' } })
    await live(a)
    a.transport.drop()
    await type(a, 'HANDED')
    await until(() => a.collab.kept)
    a.collab.close()
    const transport = new MemoryTransport(hub)
    const collab = startCollab(a.client, { transport, room: 'r', user: { id: 'u1', name: 'Ann B.' }, keepUnsent: page })
    const b: Copy = { ...a, collab, transport }
    await live(b)
    await settle([b])
    expect(await times(b, 'HANDED')).toBe(1)
    await sleep(20)
    expect(disk.list()).toEqual([])
    b.collab.close()
  })
})

/** the next session on the same open document, as a host that changes the user or the address has it */
function restart(c: Copy, hub: CollabHub, user: UserInfo, o: { keepUnsent?: CollabOptions['keepUnsent']; latency?: number; writable?: boolean } = {}): Copy {
  c.collab.close()
  const transport = new MemoryTransport(hub, o.latency ?? 0)
  const collab = startCollab(c.client, { transport, room: 'r', user, base: c.base, keepUnsent: o.keepUnsent ?? c.page ?? false })
  if (o.writable === false) collab.session.setWritable(false)
  return { ...c, collab, transport }
}

describe('another user on the same open document', () => {
  for (const kind of KINDS) {
    test(`${kind}: what the one before had not taken up is not applied for the next, whose own is looked for`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      const watch = await open(kind, hub, 'Watch')
      await live(watch)
      for (const [name, mark] of [['Ben', 'BENOWN'], ['Ann', 'ANNSECRET']]) {
        const c = await open(kind, hub, name, { disk })
        await live(c)
        c.transport.drop()
        await type(c, mark, name === 'Ann' ? 0 : 1)
        await die(c)
      }
      // Ann opens again, view only; then signs out, and Ben signs in on the same open viewer
      const ann = await open(kind, hub, 'Ann', { disk })
      ann.collab.session.setWritable(false)
      await live(ann)
      await sleep(20)
      const ben = restart(ann, hub, { name: 'Ben' }, { keepUnsent: disk.page() })
      await live(ben)
      await settle([ben, watch])
      expect([await times(watch, 'ANNSECRET'), await times(watch, 'BENOWN')]).toEqual([0, 1])
      await sleep(10)
      expect(disk.list().map((h) => h.user)).toEqual(['name:Ann'])
      expect(await ben.collab.unsent()).toEqual([])
      ben.collab.close()
      watch.collab.close()
    })
  }

  test('with changes not sent: they are neither sent nor stored for the next user, and go on when the first is back', async () => {
    for (const keep of [true, false]) {
      const hub = new CollabHub()
      const disk = new Disk()
      const watch = await open('xlsx', hub, 'Watch')
      await live(watch)
      const ann = await open('xlsx', hub, 'Ann', keep ? { disk, user: { id: 'u1', name: 'Alex' } } : { user: { id: 'u1', name: 'Alex' } })
      await live(ann)
      ann.transport.drop()
      await type(ann, 'HERS')
      // (another person of the same name)
      const ben = restart(ann, hub, { id: 'u2', name: 'Alex' })
      await until(() => ben.collab.status === 'error')
      expect(ben.collab.session.error).toContain('another user')
      await sleep(20)
      expect(await times(watch, 'HERS')).toBe(0)
      expect(disk.list().map((h) => h.user)).toEqual(keep ? ['id:u1'] : [])
      const back = restart(ben, hub, { id: 'u1', name: 'Alex' })
      await live(back)
      await settle([back, watch])
      expect(await times(watch, 'HERS')).toBe(1)
      await sleep(10)
      expect(disk.list()).toEqual([])
      back.collab.close()
      watch.collab.close()
    }
  })

  test('the same person under another key (an id arrives) goes on, and the records of both are taken up', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const old = await open('xlsx', hub, 'Ann', { disk, user: { id: 'u1', name: 'Ann' } })
    await live(old)
    old.transport.drop()
    await type(old, 'BYID', 1)
    await die(old)
    const a = await open('xlsx', hub, 'Ann', { disk })
    await live(a)
    a.transport.drop()
    await type(a, 'BYNAME')
    const b = restart(a, hub, { id: 'u1', name: 'Ann' })
    await live(b)
    await settle([b])
    await until(() => disk.list().length === 0, 'both sent')
    expect([await times(b, 'BYNAME'), await times(b, 'BYID')]).toEqual([1, 1])
    b.collab.close()
  })
})

describe('a store that refuses is as no store', () => {
  /** types offline, takes the document over with a next session, types again, goes online; what the room then holds */
  async function run(keep: CollabOptions['keepUnsent']) {
    const hub = new CollabHub()
    const bo = await open('xlsx', hub, 'Bo')
    const a = await open('xlsx', hub, 'Ann', { keepUnsent: keep })
    await Promise.all([live(a), live(bo)])
    await type(a, 'ONLINE', 3)
    await settle([a, bo])
    a.transport.drop()
    await type(a, 'ONE')
    await a.collab.session.idle()
    await sleep(10)
    const b = restart(a, hub, { name: 'Ann' }, { keepUnsent: keep })
    await until(() => b.collab.status === 'live' || b.collab.status === 'error', 'taken over')
    expect([b.collab.status, b.collab.session.error]).toEqual(['live', undefined])
    await type(b, 'TWO', 1)
    b.transport.drop()
    await type(b, 'THREE', 2)
    await b.collab.session.idle()
    await sleep(10)
    b.transport.connect()
    await settle([b, bo])
    const out = [b.collab.status, b.collab.session.rev > 0, await times(bo, 'ONLINE'), await times(bo, 'ONE'), await times(bo, 'TWO'), await times(bo, 'THREE')]
    b.collab.close()
    bo.collab.close()
    return out
  }

  for (const call of ['list', 'read', 'write', 'remove', 'lock'] as const) {
    test(`${call} fails: at any one time, and from any time on`, async () => {
      const expected = await run(false)
      expect(expected).toEqual(['live', true, 1, 1, 1, 1])
      for (const from of [false, true]) {
        for (let k = 1; k <= 5; k++) {
          const page = new Disk().page()
          let n = 0
          page.refuses = (c) => c === call && (from ? ++n >= k : ++n === k)
          expect([call, from, k, ...(await run(page))]).toEqual([call, from, k, ...expected])
        }
      }
    }, 60_000)
  }
})

describe('the last change before the viewer goes', () => {
  for (const kind of KINDS) {
    test(`${kind}: close() right after an edit sends it, kept or not`, async () => {
      for (const keep of [false, true]) {
        const hub = new CollabHub()
        const disk = new Disk()
        const bo = await open(kind, hub, 'Bo')
        const a = await open(kind, hub, 'Ann', keep ? { disk } : {})
        await Promise.all([live(a), live(bo)])
        await settle([a, bo])
        await type(a, 'LASTWORD')
        await a.collab.session.idle()
        a.collab.close()
        await until(() => bo.collab.session.rev === 1, 'arrived')
        await settle([bo])
        expect(await times(bo, 'LASTWORD')).toBe(1)
        await sleep(10)
        // (never acknowledged here: the record stays, and the next page finds its batch in the room)
        const next = await open(kind, hub, 'Ann', { disk })
        await live(next)
        await settle([next, bo])
        expect([await times(bo, 'LASTWORD'), next.collab.session.rev]).toEqual([1, 1])
        await until(() => disk.list().length === 0, 'gone')
        next.collab.close()
        bo.collab.close()
      }
    })
  }
})

describe('what is said to be kept is', () => {
  test('a comment made where nothing else can be changed is taken up there, the rest once the viewer is editable', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    for (const what of ['comment', 'cell']) {
      const c = await open('xlsx', hub, 'Ann', { disk })
      await live(c)
      c.transport.drop()
      if (what === 'cell') await type(c, 'CELL')
      else await c.client.call('comments.set', 'c-kept', comment('c-kept', 'kept comment', 'xlsx') as never)
      await die(c)
    }
    const view = await open('xlsx', hub, 'Ann', { disk })
    view.collab.session.setWritable('comments')
    await live(view)
    await settle([view])
    await sleep(30)
    expect((await view.client.call('comments.list')).map((x) => x.text)).toEqual(['kept comment'])
    expect([await times(view, 'CELL'), disk.list().length]).toEqual([0, 1])
    view.collab.session.setWritable(true)
    await until(() => disk.list().length === 0, 'taken up')
    await settle([view])
    expect(await times(view, 'CELL')).toBe(1)
    view.collab.close()
  })

  test('reloads while a change is taken up and not yet acknowledged do not set it aside', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const first = await open('xlsx', hub, 'Ann', { disk })
    await live(first)
    first.transport.drop()
    await type(first, 'PATIENT')
    await die(first)
    for (let i = 0; i < UNSENT_TRIES + 2; i++) {
      const c = await open('xlsx', hub, 'Ann', { disk })
      // (nothing of it gets through)
      const send = c.transport.send.bind(c.transport)
      c.transport.send = (m) => (m.t === 'ops' ? undefined : send(m))
      await live(c)
      await until(() => disk.list().length === 1 && disk.list()[0].batches.length === 1, 'taken')
      expect(disk.list()[0].refused).toBeUndefined()
      c.page!.die()
      c.collab.close()
    }
    const last = await open('xlsx', hub, 'Ann', { disk })
    await live(last)
    await settle([last])
    expect([await times(last, 'PATIENT'), await last.collab.unsent()]).toEqual([1, []])
    last.collab.close()
  })

  test('docx: a style being made is not said to be kept, nor counted', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const a = await open('docx', hub, 'Ann', { disk })
    await live(a)
    a.transport.drop()
    await type(a, 'TYPED')
    await until(() => a.collab.kept, 'kept')
    void a.client.call('docx.style', 'h3').catch(() => {})
    await a.collab.session.idle()
    await sleep(20)
    expect([a.collab.pending, a.collab.kept]).toEqual([2, false])
    expect(disk.list().map((h) => h.count)).toEqual([1])
    a.page!.die()
    a.collab.close()
    const again = await open('docx', hub, 'Ann', { disk })
    await live(again)
    await settle([again])
    expect([await times(again, 'TYPED'), again.collab.session.rev]).toEqual([1, 1])
    again.collab.close()
  })
})

describe('a batch the record names', () => {
  test('is not grown past it where an op that waited is cancelled', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const join = async (page = disk.page()) => {
      const doc: string[] = []
      const transport = new MemoryTransport(hub)
      const session = new CollabSession<string>(
        transport,
        { transform: (o) => o, apply: (o) => ({ undo: doc.push(o) }), revert: () => void doc.pop(), pessimistic: (o) => o.startsWith('wait'), due: (o) => (o === 'wait-gone' ? null : o) },
        { room: 'w', user: { name: 'Ann' }, unsent: { store: page, kind: 'x' } },
      )
      await until(() => session.status === 'live')
      return { session, transport, page, doc }
    }
    const a = await join()
    a.transport.drop()
    void a.session.submit('wait-gone')
    await a.session.submit('after')
    await until(() => a.session.kept)
    a.page.write = () => new Promise(() => {})
    a.transport.connect()
    await until(() => a.session.pending === 0, 'sent')
    a.page.die()
    a.session.close()
    const again = await join()
    await until(() => disk.list().length === 0, 'gone')
    expect(again.doc).toEqual(['after'])
    again.session.close()
  })
})

// ---------------------------------------------------------------- sizes, late users, late batches

/** the hub takes `parts` characters of a message in parts (0: none, as one from before them) */
function takes(t: MemoryTransport, parts: number) {
  const on = t.onMessage!
  t.onMessage = (m) => on(m.t === 'welcome' ? { ...m, parts } : m)
  return () => void (t.onMessage = on)
}

/** closes, as a server that takes no parts does, on a message larger than `max`; `said`: and says that was why */
function limit(t: MemoryTransport, max: number, said: boolean) {
  takes(t, 0)
  const send = t.send.bind(t)
  const out = { closes: 0, largest: 0 }
  let tooBig = false
  const status = t.onStatus!
  t.onStatus = (s) => status(s, s === 'closed' && tooBig && said ? 'too-big' : undefined)
  t.send = (m) => {
    const size = encode(m).length
    if (size <= max) {
      out.largest = Math.max(out.largest, size)
      return send(m)
    }
    out.closes++
    tooBig = true
    t.drop()
    tooBig = false
    setTimeout(() => t.connect(), 5)
  }
  return out
}

async function pictures(c: Copy, sizes: number[]) {
  for (const mb of sizes) {
    const bytes = new Uint8Array(mb * 1024 * 1024)
    bytes.set(PNG)
    bytes[bytes.length - 1] = Math.random() * 255
    await c.editor!.insertImages([new Blob([bytes], { type: 'image/png' })], caret(c, para(c, 1)))
  }
}
const pics = async (c: Copy) => count(await xml(c, /word\/document\.xml$/), '<pic:pic')

/** what it sends of its changes is lost on the way, and the connection stays */
const hold = (a: Copy) => {
  const send = a.transport.send.bind(a.transport)
  a.transport.send = (m) => (m.t === 'ops' ? undefined : send(m))
}

describe('what is larger than a server takes', () => {
  test('many changes made offline go in several batches, kept or not', async () => {
    for (const keep of [true, false]) {
      const hub = new CollabHub()
      const disk = new Disk()
      const bo = await open('docx', hub, 'Bo')
      const a = await open('docx', hub, 'Ann', keep ? { disk } : {})
      await Promise.all([live(a), live(bo)])
      const before = await pics(a)
      a.transport.drop()
      await pictures(a, [3, 3, 3])
      if (keep) {
        await die(a)
        const again = await open('docx', hub, 'Ann', { disk })
        const seen = limit(again.transport, 12 * 1024 * 1024, true)
        await live(again)
        await settle([again, bo])
        expect([seen.closes, (await pics(bo)) - before, await again.collab.unsent()]).toEqual([0, 3, []])
        again.collab.close()
      } else {
        const seen = limit(a.transport, 12 * 1024 * 1024, true)
        a.transport.connect()
        await settle([a, bo])
        expect([seen.closes, (await pics(bo)) - before]).toEqual([0, 3])
        a.collab.close()
      }
      bo.collab.close()
    }
  }, 60_000)

  for (const said of [true, false]) {
    test(`one change too large is listed, and what follows goes on (${said ? 'the server says why it closes' : 'it does not say'})`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      const a = await open('docx', hub, 'Ann', { disk })
      await live(a)
      a.transport.drop()
      await type(a, 'BESIDE')
      await pictures(a, [5])
      await die(a)
      const again = await open('docx', hub, 'Ann', { disk })
      const seen = limit(again.transport, 6 * 1024 * 1024, said)
      await until(() => again.collab.status === 'error', 'stopped')
      expect(again.collab.session.error).toContain('too large')
      expect(seen.closes).toBe(said ? 1 : 5)
      await until(() => disk.list()[0]?.refused === 'large', 'set aside')
      again.page!.die()
      again.collab.close()
      const next = await open('docx', hub, 'Ann', { disk })
      limit(next.transport, 6 * 1024 * 1024, said)
      await live(next)
      await type(next, 'AFTER', 2)
      await settle([next])
      expect([await times(next, 'AFTER'), (await next.collab.unsent()).map((u) => u.reason)]).toEqual([1, ['large']])
      next.collab.close()
    }, 60_000)
  }

  test('with nothing kept, a batch that closes the connection again and again is not sent for ever: it stops, and says so', async () => {
    const a = await open('docx', new CollabHub(), 'Ann')
    const seen = limit(a.transport, 4 * 1024 * 1024, false)
    await live(a)
    await pictures(a, [5])
    await until(() => a.collab.status === 'error', 'stopped')
    expect(a.collab.session.error).toContain('A change is too large to reach the server')
    expect(a.collab.session.error).toContain('not in the shared copy: save this copy first')
    expect(seen.closes).toBe(5)
    a.collab.close()
  }, 60_000)

  test('what was set aside by a server that took no parts is sent to one that does, when asked', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const a = await open('docx', hub, 'Ann', { disk })
    limit(a.transport, 4 * 1024 * 1024, true)
    await live(a)
    const before = await pics(a)
    await pictures(a, [5])
    await until(() => a.collab.status === 'error' && disk.list()[0]?.refused === 'large', 'set aside')
    a.page!.die()
    a.collab.close()
    const again = await open('docx', hub, 'Ann', { disk })
    let largest = 0
    const send = again.transport.send.bind(again.transport)
    again.transport.send = (m) => ((largest = Math.max(largest, encode(m).length)), send(m))
    await live(again)
    await again.collab.retryUnsent((await again.collab.unsent())[0].id)
    await until(() => again.collab.session.rev > 0, 'sent')
    await settle([again])
    expect([(await pics(again)) - before, await again.collab.unsent()]).toEqual([1, []])
    expect(largest).toBeLessThan(1 << 20)
    await same(hub, [again])
    again.collab.close()
  }, 60_000)

  for (const kind of ['docx', 'pptx'] as const) {
    test(`${kind}: a picture larger than the hub takes is refused where it is put in, and the session goes on`, async () => {
      const hub = new CollabHub()
      const a = await open(kind, hub, 'Ann')
      takes(a.transport, 1 << 20)
      const b = await open(kind, hub, 'Bob')
      await Promise.all([live(a), live(b)])
      const said: string[] = []
      a.collab.on('error', (e) => said.push(e.message))
      const bytes = new Uint8Array(1 << 20)
      bytes.set(PNG)
      const put = (x: Uint8Array) => (kind === 'docx' ? a.editor!.insertImages([new Blob([x as BlobPart], { type: 'image/png' })], caret(a, para(a, 1))) : a.client.call('pptx.image', 0, x.slice().buffer as ArrayBuffer, 'png'))
      if (a.editor) a.editor.refusedPictures = (formats) => said.push(...formats)
      await put(bytes).catch(() => {})
      expect(said).toEqual([TOO_LARGE])
      expect([a.collab.pending, a.collab.status]).toEqual([0, 'live'])
      await put(bytes.slice(0, 700_000))
      await type(a, 'AFTER', 1)
      await settle([a, b])
      expect(await times(b, 'AFTER')).toBe(1)
      await same(hub, [a, b])
      for (const c of [a, b]) c.collab.close()
    }, 60_000)
  }

  test('a document handed over while offline knows what the room takes before it is connected again', async () => {
    const hub = new CollabHub()
    const a = await open('docx', hub, 'Ann')
    takes(a.transport, 1 << 20)
    await live(a)
    a.transport.drop()
    const next = restart(a, hub, { name: 'Ann', color: '#ff0000' })
    takes(next.transport, 1 << 20)
    // (the server is not there yet)
    const connect = next.transport.connect.bind(next.transport)
    next.transport.connect = () => next.transport.onStatus!('closed')
    await until(() => next.collab.status === 'offline', 'offline')
    const bytes = new Uint8Array(1 << 20)
    bytes.set(PNG)
    const said: string[] = []
    next.collab.on('error', (e) => said.push(e.message))
    await next.editor!.insertImages([new Blob([bytes], { type: 'image/png' })], caret(next, para(next, 1)))
    expect(said).toEqual([TOO_LARGE])
    await type(next, 'AFTER', 1)
    connect()
    await settle([next])
    expect(await times(next, 'AFTER')).toBe(1)
    await same(hub, [next])
    next.collab.close()
  }, 60_000)

  test('cells cut and pasted are one batch in the record too, and from there', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const a = await open('xlsx', hub, 'Ann', { disk })
    // (more than an eighth of what the hub takes: two edits of that size would go in two batches)
    takes(a.transport, 60_000)
    await live(a)
    await a.client.call('xlsx.set', 0, Array.from({ length: 50 }, (_, i) => ({ r: i, c: 20, input: `cut ${i} ${'x'.repeat(300)}` })))
    await settle([a])
    a.transport.drop()
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 25, input: 'before' }])
    const clip = await a.client.call('xlsx.copy', 0, { r0: 0, c0: 20, r1: 49, c1: 20 })
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 0, c0: 22, r1: 49, c1: 22 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 20 }, moved: true, clears: true })
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.redo')
    await until(() => a.collab.kept, 'kept')
    const { batches } = disk.list()[0]
    // (the undo and the redo say all the cells twice)
    expect(batches.map((b) => b.n).slice(-2)).toEqual([2, 2])
    expect(batches.reduce((n, b) => n + b.n, 0)).toBe(7)
    a.page!.die()
    a.collab.close()
    const next = await open('xlsx', hub, 'Ann', { disk })
    takes(next.transport, 60_000)
    await live(next)
    await settle([next])
    const log = hub.rooms.get('r')!.log.slice(-batches.length)
    expect(log.map((b) => [b.id, b.ops.length])).toEqual(batches.map((b) => [b.id, b.n]))
    await same(hub, [next])
    next.collab.close()
  }, 60_000)

  // (the record is of a hub that takes parts, or none; the next one is of the other kind, and the page goes when the first
  // batch is in the room and before it wrote its record again)
  for (const [name, was, is] of [['no longer takes', 1 << 26, 0], ['begins to take', 0, 1 << 26]] as const)
    test(`a server that ${name} parts, and a page that dies then: the undo of a large cut is there whole`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      const n = 170
      const file = new File([Array.from({ length: n }, (_, r) => `${r}`.padEnd(30_000, 'long text ')).join('\n')], 'w.csv')
      const a = await open('xlsx', hub, 'Ann', { disk, file })
      const over = takes(a.transport, was)
      await live(a)
      const clip = await a.client.call('xlsx.copy', 0, { r0: 0, c0: 0, r1: n - 1, c1: 0 })
      await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 0, c0: 3, r1: n - 1, c1: 3 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
      await settle([a])
      a.transport.drop()
      await a.client.call('xlsx.undo')
      await until(() => a.collab.kept, 'kept')
      const { batches } = disk.list()[0]
      expect(batches.map((b) => b.n)).toEqual(was ? [2] : [1, 1])
      a.page!.die()
      over()
      takes(a.transport, is)
      const log = () => hub.rooms.get('r')!.log
      const before = log().length
      const send = a.transport.send.bind(a.transport)
      let first: string | undefined
      a.transport.send = (m) => (m.t === 'ops' && m.id !== (first ??= m.id) ? undefined : send(m))
      a.transport.connect()
      await until(() => log().length > before, 'the first batch')
      a.collab.close()
      const next = await open('xlsx', hub, 'Ann', { disk, file })
      takes(next.transport, is)
      await live(next)
      await settle([next])
      const cells = (await next.client.call('xlsx.block', 0, 0, n)).rows.flatMap((r) => r.cells.filter((c) => c[1]).map((c) => c[0]))
      expect([cells.length, new Set(cells)]).toEqual([n, new Set([0])])
      // (named as two, they went as two, each once)
      if (!was) expect(log().slice(before).map((b) => [b.id, b.ops.length])).toEqual(batches.map((b) => [b.id, b.n]))
      await same(hub, [next], { file })
      next.collab.close()
    }, 60_000)

  test('what of a record arrived is told by the ids, also of a batch that was cut, and of one behind another', () => {
    const batches = [{ id: 'x', n: 3 }, { id: 'y', n: 1 }]
    const head = { rev: 4, batches, count: 4 } as unknown as UnsentHead
    const record = { head, items: ['a', 'b', 'c', 'd'].map((op) => ({ op })) }
    const log = (...ids: string[]) => ids.map((id, i) => ({ seq: 5 + i, site: 9, ops: [id], id }))
    // (what comes after another's operation says so)
    const up = (...ids: string[]) => {
      const m = moveUp<string>(record, log(...ids), (ops, [p]) => ops.map((o) => `${o}<${p}`), (o) => o, () => null)!
      return [m.items.map((it) => it.op), m.batches]
    }
    expect(up('x', 'y')).toEqual([[], []])
    expect(up('x/0+1')).toEqual([['b', 'c', 'd'], [{ id: 'x/1', n: 2, at: [1, 2] }, { id: 'y', n: 1 }]])
    expect(up('x/0+1', 'z', 'x/1+1')).toEqual([['c<z', 'd<z'], [{ id: 'x/2', n: 1, at: [2] }, { id: 'y', n: 1 }]])
    expect(up('x/0+2', 'x/2', 'y')).toEqual([[], []])
    expect(up('y')).toEqual([['a<y', 'b<y', 'c<y'], [{ id: 'x', n: 3 }]])
    // (those recorded in parts, and sequenced whole)
    const parts = [{ id: 'x/0+2', n: 1, at: [1] }, { id: 'x/2', n: 2 }, { id: 'y', n: 1 }]
    expect(arrived({ ...head, batches: parts }, log('x'))).toEqual({ n: 3, rest: [{ id: 'y', n: 1 }] })
    expect(arrived({ ...head, batches: parts }, log('x/0+2', 'x/2+1'))).toEqual({ n: 2, rest: [{ id: 'x/3', n: 1, at: [3] }, { id: 'y', n: 1 }] })
    // (one between them had come to nothing: which are left is told by their places)
    const gap = { ...record, head: { ...head, batches: [{ id: 'x', n: 2, at: [0, 2] }] }, items: [{ op: 'a' }, { op: 'c' }] }
    const left = (...ids: string[]) => moveUp<string>(gap, log(...ids), (ops) => ops, (o) => o, () => null)!.items.map((it) => it.op)
    expect([left('x/1+1'), left('x/2'), left('x/0+2')]).toEqual([['a', 'c'], ['a'], ['c']])
    // (what comes after one that waited for the hub is moved past it as that one arrives)
    const waited = { ...record, items: [{ op: 'a' }, { op: 'b', wait: true as const }, { op: 'c' }, { op: 'd' }] }
    expect(moveUp<string>(waited, log('x/0+2'), (ops) => ops, (o, p) => `${o}>${p}`, () => null)!.items.map((it) => it.op)).toEqual(['c>b', 'd>b'])
    // (a part of it in the room says that it is the room the record was made in)
    const at0 = { ops: 1, kind: 'x', rev: 0, last: undefined, tries: 0, file: 'one', batches } as unknown as UnsentHead
    const against = (id: string) => ({ ops: 1, kind: 'x', rev: 1, file: 'two', log: [{ seq: 1, site: 9, ops: [], id }] })
    expect([refusal(at0, against('x/0+2')), refusal(at0, against('z/0+2'))]).toEqual([undefined, 'reset'])
    // (in the document before the record says it was written)
    expect(moveUp<string>({ ...record, head: { ...head, rev: 5 } }, log('x'), (ops) => ops, (o) => o, () => null)!.batches).toEqual([{ id: 'y', n: 1 }])
  })

  /** two edits named as one batch while the hub took many characters; `next` takes them up, or goes on with them, where it takes few */
  const twoInOne = async (hub: CollabHub) => {
    const disk = new Disk()
    const a = await open('xlsx', hub, 'Ann', { disk })
    await live(a)
    a.transport.drop()
    for (const n of [0, 1]) await type(a, `${n}${'x'.repeat(1000)}`, n)
    await until(() => a.collab.kept, 'kept')
    expect(disk.list()[0].batches.map((b) => b.n)).toEqual([2])
    return { a, disk, id: disk.list()[0].batches[0].id }
  }

  test('the session that takes over a document cuts a batch the record named as the one before would', async () => {
    const hub = new CollabHub()
    const { a, disk, id } = await twoInOne(hub)
    // (the record stays as it is)
    a.page!.dead = true
    a.collab.close()
    const transport = new MemoryTransport(hub)
    const b: Copy = { ...a, transport, collab: startCollab(a.client, { transport, room: 'r', user: { name: 'Ann' }, keepUnsent: a.page }) }
    takes(transport, 8000)
    await live(b)
    await settle([b])
    expect(hub.rooms.get('r')!.log.map((x) => [x.id, x.ops.length])).toEqual([[`${id}/0+1`, 1], [`${id}/1`, 1]])
    a.page!.die()
    b.collab.close()
    // (and the next page finds both in the room)
    const next = await open('xlsx', hub, 'Ann', { disk })
    await live(next)
    await type(next, 'LATER', 2)
    await settle([next])
    expect(hub.rooms.get('r')!.log.length).toBe(3)
    await same(hub, [next])
    next.collab.close()
  })

  test('the line is lost while a part of a batch waits for the record: the transport is given nothing until it is open again', async () => {
    const hub = new CollabHub()
    const { a, disk } = await twoInOne(hub)
    takes(a.transport, 8000)
    const page = a.page!
    const write = page.write.bind(page)
    let waits = 0
    let go = () => {}
    page.write = async (...x) => {
      waits++
      await new Promise<void>((r) => (go = r))
      return write(...x)
    }
    let open = true
    const early: string[] = []
    const send = a.transport.send.bind(a.transport)
    a.transport.send = (m) => {
      if (m.t === 'hello') open = true
      else if (!open) early.push(m.t)
      send(m)
    }
    a.transport.connect()
    await until(() => waits > 0, 'waits')
    a.transport.drop()
    open = false
    page.write = write
    go()
    await until(() => disk.list()[0].batches.length === 2, 'recorded')
    await a.collab.session.idle()
    await sleep(20)
    expect(early).toEqual([])
    a.transport.connect()
    await settle([a])
    expect(hub.rooms.get('r')!.log.map((b) => b.ops.length)).toEqual([1, 1])
    await same(hub, [a])
    a.collab.close()
  })

  test('a part of a batch goes once the record names it: a page of an earlier version knows it by that', async () => {
    const hub = new CollabHub()
    const { a, disk, id } = await twoInOne(hub)
    let go = () => {}
    const write = a.page!.write.bind(a.page)
    const wait = new Promise<void>((r) => (go = r))
    a.page!.write = (...x) => wait.then(() => write(...x))
    takes(a.transport, 8000)
    a.transport.connect()
    await sleep(30)
    expect([hub.rooms.get('r')!.log.length, a.collab.pending]).toEqual([0, 2])
    const ids: string[] = []
    const send = a.transport.send.bind(a.transport)
    a.transport.send = (m) => (m.t === 'ops' && ids.push(...disk.list()[0].batches.map((b) => b.id)), send(m))
    go()
    await settle([a])
    expect(ids.slice(0, 2)).toEqual([`${id}/0+1`, `${id}/1`])
    expect(hub.rooms.get('r')!.log.length).toBe(2)
    a.collab.close()
  })

  test('a batch sent whole and sequenced only once the next page has cut it: it is there once, and what follows goes on', async () => {
    const slow = slowHub()
    const { a, disk, id } = await twoInOne(slow.hub)
    slow.hold()
    a.transport.connect()
    await until(() => slow.batches.length === 1, 'sent')
    a.page!.die()
    a.collab.close()
    // (it takes no parts now, and few characters)
    const few = (c: Copy) => {
      takes(c.transport, 0)
      ;(c.collab.session as unknown as { atMost(bytes: number): number }).atMost = () => 1000
    }
    const next = await open('xlsx', slow.hub, 'Ann', { disk, joins: few })
    await live(next)
    expect([next.collab.pending, disk.list()[0].batches]).toEqual([2, [{ id: `${id}/0+1`, n: 1 }, { id: `${id}/1`, n: 1 }]])
    slow.release()
    await settle([next])
    await type(next, 'LATER', 2)
    await settle([next])
    expect(slow.batches.map((x) => [x.id === id, x.ops.length])).toEqual([[true, 2], [false, 1]])
    await same(slow.hub, [next])
    next.collab.close()
  })

  /** two edits, made offline, that go in two parts; `sending` is told the id of each batch before it is sent */
  const inTwo = async (hub: CollabHub, sending: (id: string, a: Copy) => unknown) => {
    const { a, disk, id } = await twoInOne(hub)
    takes(a.transport, 8000)
    const send = a.transport.send.bind(a.transport)
    a.transport.send = (m) => (m.t === 'ops' && sending(m.id, a), send(m))
    return { a, disk, id }
  }
  const mine = async (c: Copy) => [await times(c, `0${'x'.repeat(1000)}`), await times(c, `1${'x'.repeat(1000)}`), await times(c, 'GUESS')]

  for (const [guess, when] of [['/1', '/1'], ['/1', '/0+1'], ['/0+1', '/0+1'], ['', '/0+1'], ['', '/1'], ['/0+2', '/0+1'], ['/0+2', '/1']]) {
    test(`another sends a batch under the id <id>${guess} as <id>${when} goes: it is theirs, and what was made here is there once`, async () => {
      const hub = new CollabHub()
      const other = await open('xlsx', hub, 'Other')
      await live(other)
      const send = other.transport.send.bind(other.transport)
      let done = false
      const { a, id } = await inTwo(hub, (sent) => {
        if (done || sent !== id + when) return
        done = true
        send({ t: 'ops', id: id + guess, base: 0, ops: guessed })
      })
      let guessed: unknown[] = []
      other.transport.send = (m) => (m.t === 'ops' ? void (guessed = m.ops as unknown[]) : send(m))
      await type(other, 'GUESS', 5)
      await until(() => guessed.length > 0, 'made')
      a.transport.connect()
      await until(() => done, 'guessed')
      await settle([a])
      other.collab.close()
      expect(await mine(a)).toEqual([1, 1, 1])
      const ops = hub.rooms.get('r')!.log.flatMap((b) => b.ops as { id: string }[])
      expect([ops.length, new Set(ops.map((o) => o.id)).size]).toEqual([3, 3])
      await same(hub, [a])
      a.collab.close()
    })
  }

  for (const second of ['of the same batch', 'a batch of its own']) {
    test(`a record is taken up, and its second change (${second}) comes under the id it has there, the first not being in the room: none is lost, none sent twice`, async () => {
      const hub = new CollabHub()
      const disk = new Disk()
      const a = await toy(hub, 'Ann', disk.page())
      const other = await toy(hub, 'Other', new Disk().page())
      a.transport.drop()
      const made = [second === 'of the same batch' ? 'one' : 'wait', 'two']
      for (const op of made) void a.session.submit(op).catch(() => {})
      await a.session.idle()
      await until(() => a.session.kept)
      const ids = disk.list()[0].batches.map((x) => x.id)
      a.page.die()
      a.session.close()
      const next = await toy(hub, 'Ann', disk.page(), undefined, (transport) => {
        const send = transport.send.bind(transport)
        transport.send = (m) => {
          if (m.t === 'ops' && m.base === 0) other.transport.send({ t: 'ops', id: ids[1] ?? `${ids[0]}/1`, base: 0, ops: ['theirs'] })
          send(m)
        }
      })
      await until(() => next.session.pending === 0 || next.session.status === 'error')
      const room = hub.rooms.get('w')!.log.flatMap((x) => x.ops as string[])
      expect([ids.length, room]).toEqual(ids[1] ? [2, ['theirs', 'wait']] : [1, ['theirs', 'one', 'two']])
      if (!ids[1]) expect([...next.doc].sort()).toEqual([...room].sort())
      for (const x of [next, other]) x.session.close()
    })
  }

  for (const how of ['the connection breaks', 'and the document is handed over', 'and the next page takes it up', 'and it breaks again before the welcome', 'and it breaks again before the welcome, with a part to send']) {
    test(`a batch of ours that comes back under a site we had, or were never told of, goes in once: ${how}`, async () => {
      const slow = slowHub()
      // (a part of a batch, whose id could be guessed)
      const { a, disk } = await inTwo(slow.hub, () => {})
      const again = async (c: Copy) => {
        // (the server was started again: it knows nobody)
        slow.hub.rooms.get('r')!.keys.clear()
        c.transport.connect()
        await sleep(5)
      }
      let b = a
      if (how.startsWith('and it breaks again before the welcome')) {
        const on = a.transport.onMessage!
        // (what the hub takes is known, and the line broke before anything went)
        if (how.endsWith('with a part to send')) a.transport.onMessage = (m) => (on(m), m.t === 'welcome' && a.transport.drop())
        a.transport.connect()
        if (how.endsWith('with a part to send')) await sleep(20)
        else await settle([a])
        a.transport.drop()
        slow.hub.rooms.get('r')!.keys.clear()
        a.transport.onMessage = () => {}
        a.transport.connect()
        await sleep(5)
        await type(a, 'ONCE', 3)
        await sleep(20)
        a.transport.drop()
        a.transport.onMessage = on
      } else {
        slow.hold()
        a.transport.connect()
        await until(() => slow.batches.length === 1, 'sent')
        await type(a, 'ONCE', 3)
        a.transport.drop()
        if (how === 'and the document is handed over') b = restart(a, slow.hub, { name: 'Ann' })
        if (how === 'and the next page takes it up') {
          await die(a)
          b = await open('xlsx', slow.hub, 'Ann', { disk })
          await until(() => b.collab.status === 'live' && b.collab.pending > 0, 'taken up')
        }
      }
      await again(b)
      b.transport.drop()
      await again(b)
      slow.release()
      await settle([b])
      const ops = slow.batches.flatMap((x) => x.ops as { id: string }[])
      expect([await mine(b), await times(b, 'ONCE'), ops.length, new Set(ops.map((o) => o.id)).size]).toEqual([[1, 1, 0], 1, 3, 3])
      await same(slow.hub, [b])
      b.collab.close()
    })
  }

  /** (a store is waited for some seconds) */
  const patiently = async (c: Copy) => {
    for (let i = 0; i < 1000 && c.collab.status !== 'live' && !c.collab.session.error; i++) await sleep(10)
  }

  for (const [store, says] of [['answers no more', (page: Page) => void Object.assign(page, Object.fromEntries(['write', 'read', 'lock'].map((call) => [call, () => new Promise(() => {})])))], ['refuses', (page: Page) => void (page.refuses = () => true)]] as const) {
    test(`a session goes on with a document whose store ${store}, and what another page took up meanwhile is there once`, async () => {
      const hub = new CollabHub()
      const { a, disk } = await twoInOne(hub)
      a.collab.close()
      await a.collab.session.idle()
      await sleep(5)
      const next = await open('xlsx', hub, 'Ann', { disk })
      await live(next)
      await settle([next])
      says(a.page!)
      const b = restart(a, hub, { name: 'Ann' })
      await patiently(b)
      await type(b, 'LATER', 2)
      await settle([b, next])
      const ops = hub.rooms.get('r')!.log.flatMap((x) => x.ops as { id: string }[])
      expect([b.collab.session.error, ops.length, await times(b, 'LATER')]).toEqual([undefined, 3, 1])
      await same(hub, [b, next])
      for (const c of [b, next]) c.collab.close()
    }, 20000)
  }

  test('the store stops answering while a part waits for its record, and the document is handed over: the session goes on', async () => {
    const hub = new CollabHub()
    const { a } = await twoInOne(hub)
    a.page!.write = () => new Promise(() => {})
    takes(a.transport, 8000)
    a.transport.connect()
    await sleep(20)
    const b = restart(a, hub, { name: 'Ann' })
    await patiently(b)
    await settle([b])
    expect([b.collab.session.error, await mine(b)]).toEqual([undefined, [1, 1, 0]])
    await same(hub, [b])
    b.collab.close()
  }, 20000)

  for (const parts of [1, 2]) {
    test(`a part (${parts} of 3) of a batch taken up comes late, the record not saying that it was cut: the copies are equal`, async () => {
      const slow = slowHub()
      const disk = new Disk()
      const a = await toy(slow.hub, 'Ann', disk.page())
      a.transport.drop()
      const made = ['1', '2', '3'].map((n) => n.repeat(400))
      for (const op of made) await a.session.submit(op)
      await until(() => a.session.kept)
      const [{ id }] = disk.list()[0].batches
      a.page.dead = true
      takes(a.transport, parts === 1 ? 4000 : 8000)
      slow.hold()
      a.transport.connect()
      await until(() => slow.batches.length === 1)
      expect([slow.batches[0].id, slow.batches[0].ops.length]).toEqual([`${id}/0+${parts}`, parts])
      a.page.die()
      a.session.close()
      const next = await toy(slow.hub, 'Ann', disk.page())
      await until(() => next.session.pending === 3)
      await next.session.submit('later')
      slow.release()
      await until(() => next.session.pending === 0)
      const late = await toy(slow.hub, 'Late', new Disk().page())
      await until(() => late.session.rev === next.session.rev)
      expect(next.doc).toEqual(late.doc)
      for (const op of [...made, 'later']) expect(late.doc).toContain(op)
      for (const x of [next, late]) x.session.close()
    })
  }

  test('a picture put in the place of another, too large for the room: its format is not blamed', async () => {
    const hub = new CollabHub()
    const a = await open('docx', hub, 'Ann')
    takes(a.transport, 1 << 20)
    await live(a)
    const said: unknown[] = []
    a.collab.on('error', (e) => said.push(e.message))
    a.editor!.refusedPictures = (formats) => said.push(formats)
    const p = para(a, 1)
    await a.editor!.insertImages([new Blob([PNG], { type: 'image/png' })], caret(a, p))
    const i = (a.st!.blocks[p] as Paragraph).runs.findIndex((r) => r.t === 'img')
    const o = runsText((a.st!.blocks[p] as Paragraph).runs.slice(0, i) as RRun[]).length
    a.editor!.input.lastSel = { a: { pa: String(p), o }, f: { pa: String(p), o: o + 1 } }
    const bytes = new Uint8Array(1 << 20)
    bytes.set(PNG)
    await a.editor!.replaceImage(new Blob([bytes], { type: 'image/png' }))
    expect(said).toEqual([TOO_LARGE])
    await a.editor!.replaceImage(new Blob(['x'], { type: 'image/tiff' }))
    expect(said.slice(1)).toEqual([['TIFF']])
    a.collab.close()
  })

  test('the format of a picture is named where that is why it cannot be put in', () => {
    const file = new Blob([PNG], { type: 'image/png' })
    expect([new Error(TOO_LARGE), new PictureError('HEIC'), new Error('no canvas')].map((e) => refusedFormat(e, file))).toEqual([undefined, 'HEIC', 'PNG'])
  })

  test('connected again under another site, with changes that do not get through: what is made then is of the new one', async () => {
    const hub = new CollabHub()
    const a = await open('docx', hub, 'Ann')
    await live(a)
    const site = () => (a.collab.session as unknown as { adapter: { site: number } }).adapter.site
    const was = site()
    const send = a.transport.send.bind(a.transport)
    let shut = true
    a.transport.send = (m) => (m.t === 'ops' && shut ? queueMicrotask(() => a.transport.drop()) : send(m))
    await type(a, 'FIRST')
    for (let i = 0; i < 3; i++) {
      await until(() => a.collab.status === 'offline', 'closed')
      await a.collab.session.idle()
      if (i === 2) shut = false
      // (the server was started again, and gave the number to somebody else)
      hub.rooms.get('r')!.keys.clear()
      if (i === 2) hold(a)
      a.transport.connect()
      await sleep(20)
    }
    expect([a.collab.status, a.collab.session.site > was, site()]).toEqual(['offline', true, a.collab.session.site])
    a.collab.close()
  })

  test('pptx: an undo larger than the room takes is refused and passed by', async () => {
    const hub = new CollabHub()
    const a = await open('pptx', hub, 'Ann')
    takes(a.transport, 60_000)
    await live(a)
    const box = (x: number) => a.client.call('pptx.shapes', 0, [{ op: 'xfrm', top: (moved.els.find((e) => e.top !== undefined) as { top: number }).top, box: { x, y: 10, w: 60, h: 60 } }])
    const moved = await a.client.call('pptx.slide', 0)
    await box(10)
    await box(20)
    await settle([a])
    const { fits } = a.collab.session
    a.collab.session.fits = ([op]) => (op as { rec?: unknown }).rec === undefined
    expect(await a.client.call('pptx.undo').then(() => 'undone', (e: Error) => e.message)).toBe(TOO_LARGE)
    a.collab.session.fits = fits
    expect(await a.client.call('pptx.history')).toEqual({ undo: 1, redo: 0 })
    await a.client.call('pptx.undo')
    expect(await a.client.call('pptx.history')).toEqual({ undo: 0, redo: 1 })
    await settle([a])
    await same(hub, [a])
    a.collab.close()
  }, 60_000)

  for (const away of [false, true]) {
    test(`text larger than the hub takes, in the document already when it is shared, stops the session and says so${away ? ' (typed offline)' : ''}`, async () => {
      const a = await open('docx', new CollabHub(), 'Ann')
      takes(a.transport, 1 << 20)
      await live(a)
      if (away) a.transport.drop()
      await type(a, 'x'.repeat(1_100_000))
      if (away) a.transport.connect()
      await until(() => a.collab.status === 'error', 'stopped')
      await a.collab.session.idle()
      expect([a.collab.status, a.collab.session.error]).toEqual(['error', 'A change is too large to reach the server. One change of yours is not in the shared copy: save this copy first to keep it'])
      a.collab.close()
    }, 60_000)
  }

  test('typing on a connection that keeps breaking is not taken for that', async () => {
    const hub = new CollabHub()
    const a = await open('xlsx', hub, 'Ann', { disk: new Disk() })
    await live(a)
    const seen = limit(a.transport, 100, false)
    await type(a, 'SMALL')
    await until(() => seen.closes > 8, 'broke')
    expect(a.collab.status).not.toBe('error')
    a.collab.close()
  })
})

describe('a user who loads after the viewer', () => {
  test('signs in: what was typed goes on', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const a = await open('xlsx', hub, 'Guest', { disk })
    await live(a)
    a.transport.drop()
    await type(a, 'EARLY')
    const b = restart(a, hub, { id: 'u1', name: 'Ann' })
    await live(b)
    await settle([b])
    expect(await times(b, 'EARLY')).toBe(1)
    await sleep(10)
    expect(disk.list()).toEqual([])
    b.collab.close()
  })

  test('the message says where the changes of another are', async () => {
    for (const keep of [true, false]) {
      const a = await open('xlsx', new CollabHub(), 'Ann', keep ? { disk: new Disk() } : {})
      await live(a)
      a.transport.drop()
      await type(a, 'HERS')
      const b = restart(a, new CollabHub(), { name: 'Ben' })
      await until(() => b.collab.status === 'error')
      expect(b.collab.session.error!.includes('kept on this device')).toBe(keep)
      expect(b.collab.session.error!.includes('save this copy')).toBe(!keep)
      b.collab.close()
    }
  })
})

/** a hub that sends a batch on only when told to, as one that is slow to store it */
function slowHub() {
  const hub = new CollabHub()
  return { hub, ...slowHubOn(hub) }
}
function slowHubOn(hub: CollabHub) {
  const held: (() => void)[] = []
  let hold = false
  const batches: Batch[] = []
  ;(hub as unknown as { opts: { onBatch?: (room: string, b: Batch) => unknown } }).opts.onBatch = (_, b) => {
    batches.push(b)
    return hold ? new Promise<void>((r) => held.push(r)) : undefined
  }
  return { batches, hold: () => void (hold = true), one: () => held.shift()?.(), release: () => ((hold = false), held.splice(0).forEach((r) => r())) }
}

describe('a batch the hub has and has not sent on when the next page joins', () => {
  for (const kind of KINDS) {
    for (const away of [false, true]) {
      test(`${kind}: with more in it than the record heard of${away ? ', sent on while the page was away' : ''}: the copies are equal`, async () => {
        const slow = slowHub()
        const disk = new Disk()
        const a = await open(kind, slow.hub, 'Ann', { disk })
        await live(a)
        a.transport.drop()
        await type(a, 'QQSEEN')
        await until(() => a.collab.kept, 'kept')
        a.page!.write = () => new Promise(() => {})
        await type(a, 'QQLATE', 1)
        await a.collab.session.idle()
        slow.hold()
        a.transport.connect()
        await until(() => slow.batches.length === 1, 'sent')
        a.page!.die()
        a.collab.close()
        const again = await open(kind, slow.hub, 'Ann', { disk })
        await until(() => again.collab.status === 'live' && again.collab.pending > 0, 'taken up')
        if (away) again.transport.drop()
        slow.release()
        if (away) again.transport.connect()
        await settle([again])
        expect([await times(again, 'QQSEEN'), await times(again, 'QQLATE'), slow.batches.length]).toEqual([1, 1, 1])
        await same(slow.hub, [again])
        again.collab.close()
      })
    }
  }
})

describe('a late batch, and a change in the record that has come to nothing', () => {
  test("docx: what was typed next, which the record never heard of, is not dropped: the copies are equal", async () => {
    const slow = slowHub()
    const disk = new Disk()
    const a = await open('docx', slow.hub, 'Ann', { disk })
    await live(a)
    const b = await open('docx', slow.hub, 'Bob')
    await live(b)
    await settle([a, b])
    a.transport.drop()
    // (words are taken out here, and by another the whole paragraph with what is around it: what is here comes to nothing)
    const cut = (c: Copy) => {
      const p = String(c.st!.blocks.findIndex((x) => x.t === 'p' && x.pid === 4))
      opDelete(c.editor!, { a: { pa: p, o: 0 }, f: { pa: p, o: 8 } })
    }
    cut(a)
    await until(() => a.collab.kept, 'kept')
    a.page!.write = () => new Promise(() => {})
    await type(a, 'QQLATE')
    await a.collab.session.idle()
    // (sent by a page that has not heard of the other's change yet: on the wire it is still what was done here)
    const send = a.transport.send.bind(a.transport)
    let kept: Parameters<typeof send>[0] | undefined
    a.transport.send = (m) => (m.t === 'ops' ? void (kept = m) : send(m))
    a.transport.connect()
    await until(() => kept !== undefined, 'sending')
    const p = b.st!.blocks.findIndex((x) => x.t === 'p' && x.pid === 4)
    opDelete(b.editor!, { a: { pa: String(p - 1), o: 2 }, f: { pa: String(p + 1), o: 2 } })
    await settle([b])
    slow.hold()
    send(kept!)
    await until(() => slow.batches.length === 2, 'sent')
    a.page!.die()
    a.collab.close()
    const again = await open('docx', slow.hub, 'Ann', { disk })
    await until(() => again.collab.status === 'live' && again.collab.pending > 0, 'taken up')
    slow.release()
    await settle([again, b])
    expect([await times(again, 'QQLATE'), await times(b, 'QQLATE')]).toEqual([1, 1])
    await same(slow.hub, [again, b])
    again.collab.close()
    b.collab.close()
  })
})

describe('a record behind a batch that arrived, refused', () => {
  for (const why of ['version', 'old'] as const) {
    test(`${why}: what is in the room is not listed; what is not is`, async () => {
      for (const more of [false, true]) {
        const batches: Batch[] = []
        const hub = new CollabHub({ onBatch: (_, b) => void batches.push(b) })
        const disk = new Disk()
        const a = await open('xlsx', hub, 'Ann', { disk })
        await live(a)
        a.transport.drop()
        await type(a, 'ARRIVED')
        // (behind an op that waits for the hub: a second batch, which is not sent)
        if (more) {
          void a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }).catch(() => {})
          await type(a, 'NOTSENT', 1)
        }
        await until(() => a.collab.kept, 'kept')
        a.page!.write = () => new Promise(() => {})
        const send = a.transport.send.bind(a.transport)
        let ops = 0
        a.transport.send = (m) => (m.t === 'ops' && ++ops > 1 ? undefined : send(m))
        a.transport.connect()
        await until(() => batches.length === 1, 'sent')
        a.page!.die()
        a.collab.close()
        if (why === 'version') for (const h of disk.heads.values()) h.ops = OPS_REV - 1
        else for (const h of disk.heads.values()) h.tries = UNSENT_TRIES
        const again = await open('xlsx', hub, 'Ann', { disk })
        await live(again)
        await settle([again])
        const told = await again.collab.unsent()
        expect(told.map((u) => [u.text, !!u.maybe])).toEqual(more ? [['NOTSENT', false]] : [])
        expect(disk.list().length).toBe(more ? 1 : 0)
        again.collab.close()
      }
    })
  }

  test('where the history no longer says, the list does', async () => {
    const batches: Batch[] = []
    const hub = new CollabHub({ onBatch: (_, b) => void batches.push(b) })
    const disk = new Disk()
    const a = await open('xlsx', hub, 'Ann', { disk })
    await live(a)
    a.transport.drop()
    await type(a, 'WHOKNOWS')
    await die(a)
    const bo = await open('xlsx', hub, 'Bo')
    await live(bo)
    for (let i = 0; i < 4; i++) {
      await type(bo, 'n' + i, 1)
      await settle([bo])
    }
    const client = await DocumentClient.open(sample('xlsx'), { worker: false })
    await client.call('xlsx.load', 0)
    const snap = await compact(client, { batches, window: 2 })
    expect(hub.snapshot('r', snap)).toBe(true)
    bo.collab.close()
    const again = await open('xlsx', hub, 'Ann', { disk, base: snap.seq, file: await client.call('save') })
    await live(again)
    await settle([again])
    expect((await again.collab.unsent()).map((u) => [u.reason, u.maybe])).toEqual([['old', true]])
    again.collab.close()
  })
})

test('a batch the others’ changes left nothing at the head of is still sent under its own id', async () => {
  const batches: Batch[] = []
  const hub = new CollabHub({ onBatch: (_, b) => void batches.push(b) })
  const disk = new Disk()
  const join = async (name: string, page = disk.page()) => {
    const doc: string[] = []
    const transport = new MemoryTransport(hub)
    const session = new CollabSession<string>(
      transport,
      { transform: (o, p) => (p === 'del' && o === 'gone' ? null : o), apply: (o) => ({ undo: doc.push(o) }), revert: () => void doc.pop(), pessimistic: (o) => o === 'wait' },
      { room: 'w', user: { name }, unsent: { store: page, kind: 'x' } },
    )
    await until(() => session.status === 'live')
    return { session, transport, page, doc }
  }
  const a = await join('Ann')
  a.transport.drop()
  void a.session.submit('wait').catch(() => {})
  await a.session.submit('gone')
  await a.session.submit('stays')
  await until(() => a.session.kept)
  const ids = disk.list()[0].batches.map((b) => b.id)
  a.page.die()
  a.session.close()
  const bo = await join('Bo')
  await bo.session.submit('del')
  await until(() => bo.session.pending === 0)
  const again = await join('Ann')
  await until(() => disk.list().length === 0, 'sent')
  expect(batches.slice(1).map((b) => [b.id, b.ops])).toEqual([
    [ids[0], ['wait']],
    [ids[1], ['stays']],
  ])
  again.session.close()
  bo.session.close()
})

// ---------------------------------------------------------------- outages, poor links, half-open connections

/** the client's side of the connection goes, the hub does not hear of it */
function halfOpen(t: MemoryTransport) {
  ;(t as unknown as { conn?: unknown }).conn = undefined
  t.onStatus!('closed')
}

describe('a connection that closes on a large batch', () => {
  /** Ann with a change of 1.5 MB that the hub (one from before parts) takes and does not send on */
  async function sending(keep: boolean) {
    const slow = slowHub()
    const disk = new Disk()
    const a = await open('docx', slow.hub, 'Ann', keep ? { disk } : {})
    takes(a.transport, 0)
    await live(a)
    slow.hold()
    a.transport.drop()
    await pictures(a, [1.5])
    if (keep) await until(() => a.collab.kept, 'kept')
    a.transport.connect()
    await until(() => a.collab.status === 'live' && slow.batches.length === 1, 'sent')
    return { slow, disk, a }
  }
  const settled = async (slow: ReturnType<typeof slowHub>, a: Copy) => {
    slow.release()
    await settle([a])
    expect([a.collab.status, a.collab.pending, slow.batches.length]).toEqual(['live', 0, 1])
    a.collab.close()
  }

  test('the tries to reach a server that is down are not counted', async () => {
    for (const keep of [true, false]) {
      const { slow, disk, a } = await sending(keep)
      a.transport.drop()
      for (let i = 0; i < 30; i++) a.transport.onStatus!('closed')
      await a.collab.session.idle()
      await sleep(10)
      expect([a.collab.status, disk.list()[0]?.refused]).toEqual(['offline', undefined])
      a.transport.connect()
      await settled(slow, a)
    }
  })

  test('with nothing kept there is no count: it is sent as long as it takes', async () => {
    const { slow, a } = await sending(false)
    for (let i = 0; i < 9; i++) {
      a.transport.drop()
      a.transport.connect()
      await until(() => a.collab.status === 'live', 'live again')
    }
    await settled(slow, a)
  })

  test('set aside by the count, it can be tried again', async () => {
    const { slow, disk, a } = await sending(true)
    for (let i = 0; i < 5; i++) {
      a.transport.drop()
      await a.collab.session.idle()
      if (a.collab.session.status === 'error') break
      a.transport.connect()
      await until(() => a.collab.status === 'live', 'live again')
    }
    await until(() => disk.list()[0]?.refused === 'large', 'set aside')
    a.page!.die()
    a.collab.close()
    // (this time the hub does not have it: the link broke before it arrived)
    const hub = new CollabHub()
    const next = await open('docx', hub, 'Ann', { disk })
    await live(next)
    await settle([next])
    const before = await pics(next)
    const [told] = await next.collab.unsent()
    expect(told.reason).toBe('large')
    await next.collab.retryUnsent(told.id)
    await until(() => disk.list().length === 0, 'sent')
    await settle([next])
    expect([(await pics(next)) - before, await next.collab.unsent()]).toEqual([1, []])
    next.collab.close()
    slow.release()
  })
})

describe('asked to be tried again', () => {
  /** a change typed into a fresh room and set aside; the document has moved on since */
  async function aside() {
    const hub = new CollabHub()
    const disk = new Disk()
    const a = await open('docx', hub, 'Ann', { disk })
    await live(a)
    await settle([a])
    a.transport.drop()
    await type(a, 'aside ')
    await die(a)
    const [head] = disk.list()
    const id = head.id
    expect(head.rev).toBe(0)
    disk.heads.set(id, { ...head, refused: 'large' })
    const b = await open('docx', hub, 'Bob')
    await live(b)
    await type(b, 'moved on ', 1)
    await settle([b])
    return { hub, disk, id }
  }

  test('typed at revision 0, pressed after the document moved on: it is sent', async () => {
    const { hub, disk } = await aside()
    const next = await open('docx', hub, 'Ann', { disk })
    await live(next)
    await settle([next])
    const [told] = await next.collab.unsent()
    await next.collab.retryUnsent(told.id)
    await until(() => disk.list().length === 0, 'sent')
    await settle([next])
    expect(await next.collab.unsent()).toEqual([])
    expect(await xml(next, /word\/document\.xml$/)).toContain('aside ')
  })

  test('where it cannot be sent from here it stays listed, and the next session sends it', async () => {
    const { hub, disk, id } = await aside()
    const lost = await open('docx', hub, 'Ann', { disk })
    await live(lost)
    await settle([lost])
    lost.collab.session.status = 'error'
    await lost.collab.retryUnsent(id)
    expect((await lost.collab.unsent()).map((u) => u.id)).toEqual([id])
    lost.collab.close()
    const next = await open('docx', hub, 'Ann', { disk })
    await live(next)
    await until(() => disk.list().length === 0, 'sent')
    await settle([next])
    expect(await next.collab.unsent()).toEqual([])
  })

  test("another user's or room's record is not touched", async () => {
    const { hub, disk, id } = await aside()
    const before = JSON.stringify(disk.heads.get(id))
    const bob = await open('docx', hub, 'Bob', { disk })
    await live(bob)
    await bob.collab.retryUnsent(id)
    await bob.collab.discardUnsent(id)
    await settle([bob])
    expect(JSON.stringify(disk.heads.get(id))).toBe(before)
    const elsewhere = await open('docx', new CollabHub(), 'Ann', { disk, room: 'other' })
    await live(elsewhere)
    await elsewhere.collab.retryUnsent(id)
    await elsewhere.collab.discardUnsent(id)
    expect(JSON.stringify(disk.heads.get(id))).toBe(before)
  })
})

/** a toy document: strings in a list; 'del' leaves nothing of a 'gone', 'wait…' waits for the hub */
async function toy(hub: CollabHub, name: string, page: Page, user?: UserInfo, joins?: (t: MemoryTransport) => void) {
  const doc: string[] = []
  const transport = new MemoryTransport(hub)
  joins?.(transport)
  const session = new CollabSession<string>(
    transport,
    { transform: (o, p) => (p === 'del' && o === 'gone' ? null : o), apply: (o) => ({ undo: doc.push(o) }), revert: () => void doc.pop(), pessimistic: (o) => o.startsWith('wait') },
    { room: 'w', user: user ?? { name }, unsent: { store: page, kind: 'x' } },
  )
  await until(() => session.status === 'live' || session.status === 'error')
  return { session, transport, page, doc }
}

describe('a late batch, and what was typed behind one taken up', () => {
  test('the record says which of a batch it still holds, where one of them came to nothing', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const bo = await toy(hub, 'Bo', disk.page())
    const a = await toy(hub, 'Ann', disk.page())
    a.transport.drop()
    for (const op of ['gone', 'two', 'three']) await a.session.submit(op)
    await until(() => a.session.kept)
    const [{ id, n }] = disk.list()[0].batches
    await bo.session.submit('del')
    const send = a.transport.send.bind(a.transport)
    a.transport.send = (m) => (m.t === 'ops' ? undefined : send(m))
    a.transport.connect()
    await until(() => a.session.rev === 1 && a.session.kept)
    expect([n, disk.list()[0].batches]).toEqual([3, [{ id, n: 2, at: [1, 2] }]])
    for (const x of [a, bo]) x.session.close()
  })

  for (const pages of [1, 2]) {
    for (const when of ['before it was sent', 'never'] as const) {
      test(`${pages} page${pages > 1 ? 's' : ''} died before it was sent on; an operation in it came to nothing ${when}`, async () => {
        const slow = slowHub()
        const disk = new Disk()
        const bo = await toy(slow.hub, 'Bo', disk.page())
        const a = await toy(slow.hub, 'Ann', disk.page())
        a.transport.drop()
        await a.session.submit('gone')
        await a.session.submit('early')
        await until(() => a.session.kept)
        a.page.write = () => new Promise(() => {})
        await a.session.submit('late')
        if (when !== 'never') {
          await bo.session.submit('del')
          await until(() => bo.session.pending === 0)
        }
        slow.hold()
        a.transport.connect()
        await until(() => slow.batches.some((b) => (b.ops as string[]).includes('late')), 'sent')
        a.page.die()
        a.session.close()
        let again = await toy(slow.hub, 'Ann', disk.page())
        await until(() => again.session.pending > 0, 'taken up')
        if (pages > 1) {
          await until(() => again.session.kept)
          again.page.die()
          again.session.close()
          again = await toy(slow.hub, 'Ann', disk.page())
          await until(() => again.session.pending > 0, 'taken up again')
        }
        slow.release()
        await until(() => again.session.pending === 0, 'acknowledged')
        await again.session.idle()
        const sent = when === 'never' ? ['gone', 'early', 'late'] : ['early', 'late']
        expect(again.doc.filter((x) => x !== 'del')).toEqual(sent)
        again.session.close()
        bo.session.close()
      })
    }
  }

  test('nothing new goes into a batch taken up: it comes back under another site, and goes in once', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const bo = await open('xlsx', hub, 'Bo')
    const a = await open('xlsx', hub, 'Ann', { disk })
    await Promise.all([live(a), live(bo)])
    a.transport.drop()
    await type(a, 'ONE', 1)
    void a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }).catch(() => {})
    await type(a, 'TWO', 3)
    await until(() => a.collab.kept, 'kept')
    await die(a)
    const slow = slowHubOn(hub)
    const again = await open('xlsx', hub, 'Ann', { disk })
    slow.hold()
    await until(() => again.collab.status === 'live' && again.collab.pending > 0, 'taken up')
    void again.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }).catch(() => {})
    await again.collab.session.idle()
    // the first batch of the record is sent on; the second goes, and the connection breaks on our side alone
    slow.one()
    await until(() => slow.batches.length === 2, 'the second sent')
    halfOpen(again.transport)
    again.transport.connect()
    await again.collab.session.idle()
    await sleep(20)
    slow.release()
    await settle([again, bo])
    expect([await at(again, 'ONE'), await at(again, 'TWO')]).toEqual([await at(bo, 'ONE'), await at(bo, 'TWO')])
    expect([(await at(bo, 'ONE')).length, (await at(bo, 'TWO')).length]).toEqual([1, 1])
    await same(hub, [again, bo])
    again.collab.close()
    bo.collab.close()
  })

  test('a name alone, and then another name with an id, is another person', async () => {
    const hub = new CollabHub()
    const disk = new Disk()
    const a = await open('xlsx', hub, 'Ann', { disk })
    await live(a)
    a.transport.drop()
    await type(a, 'HERS')
    const b = restart(a, hub, { id: 'u2', name: 'Ben' })
    await until(() => b.collab.status === 'error')
    expect(b.collab.session.error).toContain('another user')
    b.collab.close()
  })
})

// ---------------------------------------------------------------- random

/** mulberry32 */
function rng(seed: number) {
  return () => {
    let t = (seed = (seed + 0x6d2b79f5) >>> 0)
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

/** gives the record time to be written: with a style waiting, `kept` stays false however long */
async function written(c: Copy) {
  for (let i = 0; i < 40 && !c.collab.kept; i++) await sleep(4)
}

/** one change that holds `mark`, which nothing takes away again; now and then one that waits for the hub, too */
async function change(c: Copy, mark: string, rand: () => number) {
  const waits: Promise<unknown>[] = []
  let picture = false
  if (c.kind === 'docx') {
    const places = c.st!.blocks.map((b, i) => (b.t === 'p' && textOf(b).length ? i : -1)).filter((i) => i >= 0)
    const p = places[Math.floor(rand() * Math.min(places.length, 6))]
    if (rand() < 0.2) opEnter(c.editor!, caret(c, p, textOf(c.st!.blocks[p] as Paragraph).length))
    else if (rand() < 0.1) waits.push(c.client.call('docx.style', 'h3'))
    else if (rand() < 0.08) {
      await c.editor!.insertImages([new Blob([PNG.slice()], { type: 'image/png' })], caret(c, p))
      picture = true
    }
    // (in the middle of the text too, though not of another mark)
    const text = textOf(c.st!.blocks[p] as Paragraph)
    const inside = [...text.matchAll(/Q\d+z/g)].map((m) => [m.index, m.index + m[0].length])
    let o = rand() < 0.5 ? Math.floor(rand() * (text.length + 1)) : 0
    if (inside.some(([a, b]) => o > a && o < b)) o = 0
    opInsert(c.editor!, caret(c, p, o), mark)
  } else if (c.kind === 'xlsx') {
    if (rand() < 0.15) waits.push(c.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: Math.floor(rand() * 30), n: 1 }))
    await c.client.call('xlsx.set', 0, [{ r: 20 + Math.floor(rand() * 40), c: 8 + Number(mark.slice(1, -1)) % 40, input: mark }])
  } else {
    if (rand() < 0.15) waits.push(c.client.call('pptx.slides', { op: 'add', after: 0 }))
    await c.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'textbox', box: { x: 10, y: 10, w: 90, h: 30 }, text: mark }] as never)
  }
  for (const w of waits) void w.catch(() => undefined)
  return picture
}

describe('random: pages that die at any point and come back', () => {
  for (const kind of KINDS) {
    for (const seed of process.env.SEEDS ? Array.from({ length: Number(process.env.SEEDS) }, (_, i) => i + 1) : [1, 2, 3, 4, 5, 6]) {
      test(`${kind}, seed ${seed}`, async () => {
        const rand = rng(seed * 31 + kind.length + kind.charCodeAt(0))
        /** what the hub has stored */
        const batches: Batch[] = []
        let snap: Snapshot | undefined
        /** the hub as it runs now: started again, it has what was stored and nothing else */
        let running: CollabHub
        /** those with all before them stored: what a log holds, and what of it was sent on */
        const whole = () => {
          batches.sort((a, b) => a.seq - b.seq)
          const gap = batches.findIndex((b, i) => b.seq !== i + 1)
          return gap < 0 ? batches : batches.slice(0, gap)
        }
        const start = () => {
          batches.length = whole().length
          const mine: CollabHub = (running = new CollabHub({
            // (now and then slow to store: sequenced, and sent to no one yet)
            onBatch: (_, b) => {
              // (one that was stopped stores nothing more, and so sends nothing more)
              const stopped = new Promise<void>(() => {})
              if (mine && mine !== running) return stopped
              if (rand() >= 0.3) return void batches.push(b)
              return new Promise<void>((r) => setTimeout(() => mine === running && (batches.push(b), r()), rand() * 30))
            },
            loadLog: () => ({ log: [...whole()], snapshot: snap }),
          }))
        }
        start()
        const hub = { connect: (send: Parameters<CollabHub['connect']>[0]) => running.connect(send), snapshot: (r: string, s: Snapshot) => running.snapshot(r, s) } as CollabHub
        const disk = new Disk()
        let file: Blob | undefined
        const from = (): Opts => (snap ? { base: snap.seq, file } : {})
        const names = ['Ann', 'Bo', 'Cy'].slice(0, 2 + (seed % 2))
        /** a page whose store refuses some calls, now and then */
        const page = () => {
          const p = disk.page()
          if (rand() < 0.25) p.refuses = () => rand() < 0.15
          return p
        }
        const join = async (name: string, writable = true) => {
          const c = await open(kind, hub, name, { page: page(), latency: Math.floor(rand() * 6), ...from() })
          if (!writable) c.collab.session.setWritable(false)
          return c
        }
        const usable = (c: Copy) => c.collab.status === 'live' || c.collab.status === 'offline'
        /** pictures put in by pages that had written them, and by those that may not have */
        const pictures = names.map(() => 0)
        const made = { kept: 0, all: 0 }
        const copies: (Copy | undefined)[] = await Promise.all(names.map((n) => join(n)))
        await Promise.all(copies.map((c) => live(c!)))
        const original = kind === 'docx' ? count(await xml(copies[0]!, /word\/document\.xml$/), '<pic:pic') : 0
        const kept: string[] = []
        /** typed on a page that died before it was written */
        const maybe: string[] = []
        /** per copy: what it typed that may still be only its own */
        const mine = names.map(() => [] as string[])
        let n = 0
        let deaths = 0
        for (let step = 0; step < 45; step++) {
          const i = Math.floor(rand() * names.length)
          let c = copies[i]
          if (!c) {
            c = copies[i] = await join(names[i], rand() < 0.8)
            if (rand() < 0.7) await live(c)
            // (typed at once, behind what was just taken up)
            if (c.collab.status === 'live' && rand() < 0.5) {
              const mark = `Q${n++}z`
              mine[i].push(mark)
              if (await change(c, mark, rand)) {
                pictures[i]++
                made.all++
              }
            }
            continue
          }
          if (c.collab.status !== 'live' && c.collab.status !== 'offline') continue
          const x = rand()
          if (x < 0.5) {
            const mark = `Q${n++}z`
            mine[i].push(mark)
            if (await change(c, mark, rand)) {
              pictures[i]++
              made.all++
            }
            // (the viewer goes at once, and another takes the document over)
            if (rand() < 0.08) copies[i] = restart(c, hub, { name: names[i] }, { latency: Math.floor(rand() * 6) })
          } else if (x < 0.507) c.collab.session.setWritable(true)
          else if (x < 0.51) {
            // (someone else signs in on the open viewer, and the first is back)
            const other = restart(c, hub, { name: 'Zed' }, { latency: Math.floor(rand() * 4) })
            await until(() => usable(other) || other.collab.status === 'error', 'switched')
            const back = restart(other, hub, { name: names[i] }, { latency: Math.floor(rand() * 4) })
            await until(() => usable(back) || back.collab.status === 'error', 'back')
            // (refused to Zed: nothing changed hands; taken over by them: the first is looked for again)
            copies[i] = back
            if (back.collab.status === 'error') {
              back.page!.die()
              back.collab.close()
              copies[i] = undefined
              maybe.push(...mine[i].splice(0))
              pictures[i] = 0
            }
          } else if (x < 0.52) {
            // the hub is started again
            const open = copies.flatMap((c) => (c ? [c] : []))
            for (const c of open) c.transport.drop()
            start()
            for (const c of open) if (rand() < 0.8) c.transport.connect()
          } else if (x < 0.535) {
            // half open: the hub still has the old connection
            halfOpen(c.transport)
            if (rand() < 0.8) c.transport.connect()
          } else if (x < 0.55) {
            // a server that stays down past many tries to reach it
            c.transport.drop()
            for (let i = 0; i < 12; i++) c.transport.onStatus!('closed')
          } else if (x < 0.6) c.transport.drop()
          else if (x < 0.7) c.transport.connect()
          else if (x < 0.75) c.transport.onMessage = () => {} // nothing more arrives: sent, never acknowledged
          else if (x < 0.9) {
            if (rand() < 0.5) await written(c)
            const safe = c.collab.kept
            c.page!.die()
            c.collab.close()
            copies[i] = undefined
            deaths++
            if (safe) made.kept += pictures[i]
            pictures[i] = 0
            ;(safe ? kept : maybe).push(...mine[i].splice(0))
          } else if (x < 0.95 && whole().length > (snap?.seq ?? 0)) {
            const client = await DocumentClient.open(kind === 'docx' || !file ? sample(kind) : file, { worker: false })
            if (kind === 'xlsx') await client.call('xlsx.load', 0)
            const next = await compact(client, { from: snap, batches: [...whole()] })
            if (hub.snapshot('r', next)) {
              snap = next
              if (kind !== 'docx') file = await client.call('save')
            }
          }
          if (rand() < 0.5) await sleep(Math.floor(rand() * 8))
        }
        // everyone comes back, and what is left on the disk is taken up
        for (const [i, c] of copies.entries()) {
          // (one that hears nothing is a page that goes)
          // (a server that was down, or a hub started again, is reached in the end)
          c?.transport.connect()
          // (one that just took over has not done so yet)
          if (c) await until(() => usable(c) || c.collab.status === 'error', 'taken over')
          if (c && c.collab.status !== 'error') {
            // (its store works from here on)
            c.page!.refuses = undefined
            c.collab.session.setWritable(true)
            await written(c)
            const safe = c.collab.kept
            c.page!.die()
            c.collab.close()
            ;(safe ? kept : maybe).push(...mine[i])
            if (safe) made.kept += pictures[i]
          }
        }
        const back: Copy[] = []
        for (const name of names) {
          const c = await open(kind, hub, name, { disk, ...from() })
          await live(c)
          back.push(c)
        }
        await settle(back)
        for (let k = 0; k < 100 && disk.list().some((h) => !h.refused); k++) await settle(back)
        const told = (await Promise.all(back.map((c) => c.collab.unsent()))).flat()
        const where = `seed ${seed}: ${deaths} deaths, ${n} changes, snapshot at ${snap?.seq ?? '-'}`
        await same(hub, back, from())
        const lost: string[] = []
        for (const m of [...kept, ...maybe]) {
          const found = kind === 'xlsx' ? (await at(back[0], m)).length : await times(back[0], m)
          if (found > 1 || (!found && kept.includes(m) && !told.some((u) => u.text.includes(m)))) lost.push(`${m} ${found}`)
        }
        if (kind === 'docx') {
          const there = count(await xml(back[0], /word\/document\.xml$/), '<pic:pic') - original
          // (never twice; and one that a page had written is there, or in what was set aside)
          if (there > made.all || (there < made.kept && !told.length)) lost.push(`pictures ${there} of ${made.kept}..${made.all}`)
        }
        // (set aside only where the pages died of it, as far as can be told, three times over)
        const aside = disk.list()
        expect([where, lost, aside.filter((h) => h.refused !== 'failed' || h.tries < UNSENT_TRIES)]).toEqual([where, [], []])
        for (const c of back) c.collab.close()
      })
    }
  }
})

describe('random: a batch cut after the record named it, and pages that die between its parts', () => {
  // (what a hub takes: no parts, few characters in them, or many. Where a batch is cut without parts is made small here)
  const HUBS = [0, 12_000, 1 << 26]
  const cell = async (c: Copy, r: number, col: number) => (await c.client.call('xlsx.block', 0, r, r + 1)).rows.find((x) => x.r === r)?.cells.find((x) => x[0] === col)?.[1] || ''
  /** where a cell is that rows are inserted above */
  const end = async (c: Copy) => (await c.client.call('xlsx.block', 0, 100, 200)).rows.find((x) => x.cells.some((y) => y[1] === 'END'))?.r
  const long = (mark: string, n: number) => mark.padEnd(n, '.')

  for (let seed = +(process.env.FROM ?? 1), last = seed + +(process.env.CUTS ?? 24); seed < last; seed++)
    test(`seed ${seed}`, async () => {
      const rand = rng(seed * 7919)
      const n = (k: number) => Math.floor(rand() * k)
      const hub = new CollabHub()
      const disk = new Disk()
      let parts = HUBS[n(3)]
      const page = async () => {
        const c = await open('xlsx', hub, 'Ann', {
          disk, latency: n(3),
          joins: ({ collab, transport }) => {
            const s = collab.session as unknown as { most: number; atMost(bytes: number): number }
            s.atMost = (bytes) => (s.most ? Math.min(bytes, s.most / 8) : bytes / 2048)
            const on = transport.onMessage!
            transport.onMessage = (m) => on(m.t === 'welcome' ? { ...m, parts } : m)
          },
        })
        await live(c)
        return c
      }
      let a = await page()
      const bob = await open('xlsx', hub, 'Bob')
      await live(bob)
      /** what each cell is to hold in the end, and those Bob may type over once he sees them so */
      const want = new Map<string, string>()
      const seen = new Map<string, string>()
      const cutFrom = { r0: 40, c0: 5, r1: 43, c1: 5 }
      const cut = async () => {
        const clip = await a.client.call('xlsx.copy', 0, cutFrom)
        await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { ...cutFrom, c0: 8, c1: 8 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 40, c0: 5 }, moved: true, clears: true })
      }
      await a.client.call('xlsx.set', 0, [{ r: 150, c: 1, input: 'END' }, ...[0, 1, 2, 3].map((i) => ({ r: 40 + i, c: 5, input: long(`cut${i}`, 400) }))])
      // (undone or made while offline: the undo says the cells in each half)
      const undo = rand() < 0.5
      if (undo) await cut()
      await settle([a, bob])

      a.transport.drop()
      let inserted = 0
      let k = 0
      const act = async (c: Copy) => {
        const x = rand()
        if (x < 0.15) {
          // (it waits for the hub: its batch ends with it)
          void c.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 120, n: 1 }).catch(() => {})
          inserted++
        } else {
          const mark = long(`m${k}`, 5 + n(3) * 400)
          await c.client.call('xlsx.set', 0, [{ r: 60 + k, c: 1, input: mark }])
          want.set(`${60 + k},1`, mark)
          seen.set(`${60 + k++},1`, mark)
        }
      }
      // (an undo is of the last step)
      const moved = undo ? 0 : n(4)
      for (let i = 0, acts = 1 + n(6); i < acts || i <= moved; i++) {
        if (i === moved) {
          await (undo ? a.client.call('xlsx.undo') : cut())
          for (let j = 0; j < 4; j++)
            for (const [c, there] of [[5, undo], [8, !undo]] as const) {
              want.set(`${40 + j},${c}`, there ? long(`cut${j}`, 400) : '')
              seen.set(`${40 + j},${c}`, there ? long(`cut${j}`, 400) : '')
            }
        } else await act(a)
      }
      let typed = 0
      const types = async () => {
        for (const [key, was] of seen) {
          const [r, c] = key.split(',').map(Number)
          if (rand() < 0.6 || (await cell(bob, r, c)) !== was) continue
          const mark = `bob${typed++}`
          await bob.client.call('xlsx.set', 0, [{ r, c, input: mark }])
          want.set(key, mark)
          seen.delete(key)
          break
        }
      }

      for (let deaths = 0, last = 1 + n(2); deaths < last; deaths++) {
        await a.collab.session.idle()
        await until(() => a.collab.kept, 'kept')
        // (the record is not written again, or only now and then)
        if (rand() < 0.7) a.page!.dead = true
        if (rand() < 0.6) parts = HUBS[n(3)]
        // so many batches still leave the page
        const ids = new Set<string>()
        const some = n(6)
        const send = a.transport.send.bind(a.transport)
        a.transport.send = (m) => (m.t === 'ops' && ids.add(m.id).size > some ? undefined : send(m))
        if (!deaths) a.transport.connect()
        for (let i = 0; i < 4; i++) {
          await sleep(n(8))
          await types()
        }
        a.page!.die()
        a.collab.close()
        await sleep(4)
        await types()
        if (rand() < 0.4) parts = HUBS[n(3)]
        a = await page()
        if (rand() < 0.5) await act(a)
      }
      await settle([a, bob])
      await a.client.call('xlsx.set', 0, [{ r: 100, c: 1, input: 'LATER' }])
      want.set('100,1', 'LATER')
      await settle([a, bob])
      const got = await Promise.all([...want.keys()].map(async (key) => [key, await cell(bob, ...(key.split(',').map(Number) as [number, number]))] as const))
      expect(got.filter(([key, v]) => v !== want.get(key)).map(([key, v]) => `${key}: ${v.slice(0, 8)} for ${want.get(key)!.slice(0, 8)}`)).toEqual([])
      expect(await end(bob)).toBe(150 + inserted)
      expect(await a.collab.unsent()).toEqual([])
      await same(hub, [a, bob])
      for (const c of [a, bob]) c.collab.close()
    }, 30_000)
})
