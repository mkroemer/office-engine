/** The reference server end to end: directory storage, snapshots, restart, version history. */
import { afterAll, describe, expect, test } from 'bun:test'
import { existsSync, mkdtempSync, readdirSync, rmSync } from 'node:fs'
import { connect, createServer, type AddressInfo, type Socket } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { startCollab, type Collab, type UnsentStore } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub, type HubConnection } from '../src/collab/hub'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import type { Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { opInsert } from '../src/react/edit/input'
import { Disk } from './unsent-disk'
import { unzipBlob } from './package-closed'
import { buildDeck, fullDeck } from './pptx-delete-deck'
import { plen, runsText, type RRun } from '../src/react/edit/rich'

const SAMPLE = `${import.meta.dir}/../playground/public/samples/sample.xlsx`
const DOCX = `${import.meta.dir}/../playground/public/samples/sample.docx`
const ROOT = mkdtempSync(join(tmpdir(), 'oe-collab-'))
const DATA = join(ROOT, 'data')
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
let server: ReturnType<typeof Bun.spawn> | null = null

afterAll(async () => {
  server?.kill()
  // (gone before its data is: a snapshot it is taking would not find its files)
  await server?.exited
  rmSync(ROOT, { recursive: true, force: true })
})

async function start(port: number) {
  server?.kill()
  await server?.exited
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], {
    cwd: `${import.meta.dir}/..`,
    env: { ...process.env, PORT: String(port), DATA, SNAPSHOT_EVERY: '3' },
    stdout: 'ignore',
    stderr: 'inherit',
  })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(`http://localhost:${port}`)).ok) return `http://localhost:${port}`
    } catch {
      // not listening yet
    }
    await sleep(50)
  }
  throw new Error('collab server did not start')
}

async function enter(http: string, name: string) {
  const { snapshot } = (await (await fetch(`${http}/rooms/r1`)).json()) as { snapshot: number }
  const client = await DocumentClient.open(`${http}/rooms/r1/file?base=${snapshot}`, { worker: false })
  await client.call('xlsx.load', 0)
  await sleep(30)
  const collab = startCollab(client, { transport: http.replace('http', 'ws') + '/collab', room: 'r1', user: { name }, base: snapshot })
  for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(10)
  expect(collab.status).toBe('live')
  return { client, collab, snapshot }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    if (cs.every((c) => c.pending === 0) && new Set(cs.map((c) => c.session.rev)).size === 1) return
    await sleep(10)
  }
  throw new Error('did not settle')
}

/** column J of rows 0..n-1 */
async function colJ(client: DocumentClient, n: number) {
  const b = await client.call('xlsx.block', 0, 0, n)
  return Array.from({ length: n }, (_, r) => b.rows.find((x) => x.r === r)?.cells.find((c) => c[0] === 9)?.[1])
}

describe('reference collab server', () => {
  test('a Markdown room stays a Markdown file: joined when new, and again after its first snapshots', async () => {
    const http = await start(18_000 + Math.floor(Math.random() * 1000))
    const md = '# Title\n\n- a\n  - b\n\nText end\n'
    await fetch(`${http}/rooms/md/file`, { method: 'PUT', body: md, headers: { 'X-File-Name': 'a.md' } })
    const join_ = async (name: string) => {
      const { snapshot } = (await (await fetch(`${http}/rooms/md`)).json()) as { snapshot: number }
      const bytes = await (await fetch(`${http}/rooms/md/file?base=${snapshot}`)).arrayBuffer()
      const client = await DocumentClient.open(new File([bytes], 'a.md'), { worker: false })
      const host = await docxHost(client)
      const collab = startCollab(client, { transport: http.replace('http', 'ws') + '/collab', room: 'md', user: { name }, base: snapshot || undefined })
      for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(10)
      expect([collab.status, collab.session.error]).toEqual(['live', undefined])
      return { client, host, collab, snapshot }
    }
    const a = await join_('a')
    for (let n = 0; n < 4; n++) {
      opInsert(a.host.editor, { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }, 'x')
      await docxWritten(a.host)
      await settle([a.collab])
    }
    // (SNAPSHOT_EVERY is 3: one is taken)
    let taken = 0
    for (let i = 0; i < 300 && !taken; i++) {
      taken = ((await (await fetch(`${http}/rooms/md`)).json()) as { snapshot: number }).snapshot
      await sleep(10)
    }
    expect(taken).toBeGreaterThan(0)
    const b = await join_('b')
    expect(b.snapshot).toBeGreaterThan(0)
    await settle([a.collab, b.collab])
    expect((b.host.st.blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.text : '')).join('')).toBe('xxxxTitle')
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  test('a deck asked for by seq holds nothing of what was deleted; the file to join from keeps it', async () => {
    let http = await start(17_000 + Math.floor(Math.random() * 1000))
    await fetch(`${http}/rooms/deck/file`, { method: 'PUT', body: await buildDeck(fullDeck()), headers: { 'X-File-Name': 'deck.pptx' } })
    const client = await DocumentClient.open(`${http}/rooms/deck/file?base=0`, { worker: false })
    const collab = startCollab(client, { transport: http.replace('http', 'ws') + '/collab', room: 'deck', user: { name: 'Ann' } })
    for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(10)
    // (seq 1: the chart with a workbook and a linked text go; then enough batches for a snapshot past it)
    await client.call('pptx.shapes', 0, [{ op: 'delete', top: 5 }, { op: 'delete', top: 2 }])
    await settle([collab])
    for (let i = 0; i < 4; i++) {
      await client.call('pptx.shapes', 0, [{ op: 'xfrm', top: 13, box: { x: i, y: i, w: 50, h: 50 } }])
      await settle([collab])
    }
    collab.close()
    client.destroy()
    let meta: { seq: number; snapshot: number } = { seq: -1, snapshot: -2 }
    for (let i = 0; i < 200 && meta.snapshot !== meta.seq; i++) {
      meta = await (await fetch(`${http}/rooms/deck`)).json()
      await sleep(50)
    }
    expect(meta).toMatchObject({ seq: 5, snapshot: 5 })

    const get = async (query: string) => {
      const res = await fetch(`${http}/rooms/deck/file?${query}`)
      expect(res.status).toBe(200)
      return Object.fromEntries(Object.entries(await unzipBlob(await res.blob())).map(([k, v]) => [k, new TextDecoder().decode(v)]))
    }
    const CHART = ['ppt/charts/chart11.xml', 'ppt/charts/style11.xml', 'ppt/embeddings/book11.xlsx']
    // the stored snapshot, and a version built from one on demand
    for (const seq of [5, 2]) {
      const file = await get(`seq=${seq}`)
      expect(Object.keys(file)).not.toContain('office-engine/deleted.xml')
      expect(Object.keys(file).filter((p) => CHART.includes(p) || p === 'docProps/thumbnail.jpeg')).toEqual([])
      expect(file['ppt/slides/_rels/slide1.xml.rels']).not.toMatch(/rIdChart1"|example\.com/)
      expect(file['[Content_Types].xml']).not.toContain('chart11.xml')
      expect(Object.values(file).join()).not.toMatch(/workbook 11 secret|example\.com/)
    }
    // the same bytes under the same tag, whenever the copy is made: stored or built on demand, and after a restart
    const raw = async (url: string, query: string, headers?: Record<string, string>) => {
      const res = await fetch(`${url}/rooms/deck/file?${query}`, { headers })
      return { status: res.status, tag: res.headers.get('etag')!, bytes: new Uint8Array(await res.arrayBuffer()) }
    }
    const first = [await raw(http, 'seq=5'), await raw(http, 'seq=2')]
    const again = await start(16_000 + Math.floor(Math.random() * 1000))
    for (const [i, seq] of [5, 2].entries()) {
      const next = await raw(again, `seq=${seq}`)
      expect(next.tag).toBe(first[i].tag)
      expect(next.bytes).toEqual(first[i].bytes)
      // (every entry is dated 1980-01-01: two builds seconds apart would not differ by it)
      const zip = await ZipArchive.open(new BlobSource(new Blob([next.bytes])))
      expect(new Set(zip.list().map((e) => `${e.date} ${e.time}`))).toEqual(new Set(['33 0']))
    }
    const rest = await raw(again, 'seq=5', { Range: 'bytes=100-', 'If-Range': first[0].tag })
    expect([rest.status, rest.bytes]).toEqual([206, first[0].bytes.slice(100)])
    // a range of another build of the file is not answered with a part of this one
    const other = await raw(again, 'seq=5', { Range: 'bytes=100-', 'If-Range': '"another"' })
    expect([other.status, other.bytes.length]).toEqual([200, first[0].bytes.length])

    http = again
    const join = await get('base=5')
    expect(Object.keys(join).filter((p) => CHART.includes(p)).sort()).toEqual(CHART)
    expect(join['office-engine/deleted.xml']).toContain('rIdChart1')
  }, 30_000)

  test('edits are stored as an op log, snapshotted, survive a restart and form a version history', async () => {
    const port = 19_000 + Math.floor(Math.random() * 1000)
    let http = await start(port)
    const put = await fetch(`${http}/rooms/r1/file`, { method: 'PUT', body: Bun.file(SAMPLE), headers: { 'X-File-Name': 'sample.xlsx' } })
    expect(await put.json()).toMatchObject({ room: 'r1', seq: 0 })

    const a = await enter(http, 'Ann')
    const b = await enter(http, 'Bob')
    for (let i = 0; i < 8; i++) {
      await (i % 2 ? b : a).client.call('xlsx.set', 0, [{ r: i, c: 9, input: `v${i}` }])
      await settle([a.collab, b.collab])
    }
    const want = await colJ(a.client, 9)
    expect(want).toEqual(['v0', 'v1', 'v2', 'v3', 'v4', 'v5', 'v6', 'v7', undefined])
    expect(await colJ(b.client, 9)).toEqual(want)
    for (const p of [a, b]) {
      p.collab.close()
      p.client.destroy()
    }
    // the last editor left: an idle snapshot catches up with every edit
    let meta: { seq: number; snapshot: number } = { seq: -1, snapshot: -2 }
    for (let i = 0; i < 200 && meta.snapshot !== meta.seq; i++) {
      meta = await (await fetch(`${http}/rooms/r1`)).json()
      await sleep(50)
    }
    expect(meta).toMatchObject({ seq: 8, snapshot: 8 })

    // restart: rooms come back from the directory; a newcomer opens snapshot 8 and replays nothing
    http = await start(port + 1)
    const c = await enter(http, 'Cid')
    expect(c.snapshot).toBe(8)
    expect(c.collab.session.rev).toBe(8)
    expect(await colJ(c.client, 9)).toEqual(want)
    await c.client.call('xlsx.set', 0, [{ r: 8, c: 9, input: 'after restart' }])
    for (let i = 0; i < 100 && c.collab.pending; i++) await sleep(10)
    expect(c.collab.session.rev).toBe(9)

    const history = (await (await fetch(`${http}/rooms/r1/history`)).json()) as { seq: number; snapshots: { seq: number }[]; edits: { seq: number; user: string; time: number }[] }
    expect(history.seq).toBe(9)
    expect(history.snapshots.map((s) => s.seq)).toContain(0)
    expect(history.snapshots.map((s) => s.seq)).toContain(8)
    expect(history.edits.map((e) => e.seq)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9])
    expect(new Set(history.edits.map((e) => e.user))).toEqual(new Set(['Ann', 'Bob', 'Cid']))
    expect(history.edits.every((e) => e.time > 0)).toBe(true)

    // any version: a snapshot, or one built on demand between snapshots
    for (const seq of [0, 5, 8]) {
      const res = await fetch(`${http}/rooms/r1/file?seq=${seq}`, { method: 'HEAD' })
      expect(res.headers.get('X-Collab-Seq')).toBe(String(seq))
      const old = await DocumentClient.open(`${http}/rooms/r1/file?seq=${seq}`, { worker: false })
      await old.call('xlsx.load', 0)
      await sleep(30)
      expect(await colJ(old, 9)).toEqual(want.map((v, i) => (i < seq ? v : undefined)))
      old.destroy()
    }
    expect((await fetch(`${http}/rooms/r1/file?seq=99`)).status).toBe(404)
    expect((await fetch(`${http}/rooms/missing`)).status).toBe(404)

    // room ids stay inside the data directory
    await fetch(`${http}/rooms/..%2F..%2Fescape/file`, { method: 'PUT', body: 'x' })
    expect(existsSync(join(ROOT, 'escape'))).toBe(false)
    expect(readdirSync(ROOT)).toEqual(['data'])
    c.collab.close()
    c.client.destroy()
  }, 60_000)

  test('a frame that is not of the protocol gets an error back; the server and its rooms go on', async () => {
    const http = await start(19_000 + Math.floor(Math.random() * 1000))
    const ws = new WebSocket(http.replace('http', 'ws') + '/collab')
    const got: { t: string; message?: string }[] = []
    ws.onmessage = (e) => got.push(JSON.parse(String(e.data)))
    await new Promise((r) => (ws.onopen = r))
    const frames = ['not json', 'null', '42', '{"t":"hello"}', '{"t":"hello","room":"r1","user":null}', '{"t":"ops","id":"x","base":0,"ops":"not-a-list"}']
    for (const f of frames) ws.send(f)
    for (let i = 0; i < 100 && got.length < frames.length; i++) await sleep(20)
    expect(got).toEqual(frames.map(() => ({ t: 'error', message: 'Malformed message' })))
    ws.close()
    // still there, and the room of the test before still opens and syncs
    expect(server!.exitCode).toBeNull()
    expect((await fetch(http)).ok).toBe(true)
    const a = await enter(http, 'Ann')
    const b = await enter(http, 'Bob')
    await a.client.call('xlsx.set', 0, [{ r: 20, c: 9, input: 'after' }])
    for (let i = 0; i < 200 && (await colJ(b.client, 21))[20] !== 'after'; i++) await sleep(20)
    expect((await colJ(b.client, 21))[20]).toBe('after')
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('a DOCX room is snapshotted too: a newcomer opens the upload (`file?base=`) and the welcome brings it there', async () => {
    const http = await start(19_000 + Math.floor(Math.random() * 1000))
    await fetch(`${http}/rooms/w1/file`, { method: 'PUT', body: Bun.file(DOCX), headers: { 'X-File-Name': 'sample.docx' } })
    const ws = http.replace('http', 'ws') + '/collab'
    const enterDocx = async (name: string, src: string, base: number) => {
      const client = await DocumentClient.open(src, { worker: false })
      const host = await docxHost(client)
      const collab = startCollab(client, { transport: ws, room: 'w1', user: { name }, base })
      for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(10)
      return { client, host, collab }
    }
    const texts = (x: { host: { st: { blocks: unknown[] } } }) => (x.host.st.blocks as Paragraph[]).filter((b) => b.t === 'p').map((p) => runsText(p.runs as RRun[]))
    const a = await enterDocx('Ann', `${http}/rooms/w1/file?base=0`, 0)
    expect(a.collab.status).toBe('live')
    // edits one batch at a time: a snapshot every 3
    const first = a.host.st.blocks.findIndex((b) => b.t === 'p' && b.pid !== undefined && !b.ro)
    for (const word of [' one', ' two', ' three', ' four']) {
      const end = plen((a.host.st.blocks[first] as Paragraph).runs as RRun[])
      opInsert(a.host.editor, { a: { pa: String(first), o: end }, f: { pa: String(first), o: end } }, word)
      for (let i = 0; i < 300 && a.collab.pending; i++) await sleep(10)
    }
    let snapshot = 0
    for (let i = 0; i < 200 && snapshot < 3; i++) {
      snapshot = ((await (await fetch(`${http}/rooms/w1`)).json()) as { snapshot: number }).snapshot
      await sleep(50)
    }
    expect(snapshot).toBeGreaterThanOrEqual(3)
    // the file to open to join from it is the upload; the document at it, a file of its own (a download)
    const base = await fetch(`${http}/rooms/w1/file?base=${snapshot}`)
    expect(base.headers.get('X-Collab-Base')).toBe(String(snapshot))
    expect(new Uint8Array(await base.arrayBuffer())).toEqual(new Uint8Array(await Bun.file(DOCX).arrayBuffer()))
    const b = await enterDocx('Bob', `${http}/rooms/w1/file?base=${snapshot}`, snapshot)
    expect(b.collab.status).toBe('live')
    for (let i = 0; i < 300 && b.collab.session.rev !== a.collab.session.rev; i++) await sleep(10)
    expect(texts(b)).toEqual(texts(a))
    expect(texts(b)[first]).toEndWith(' one two three four')
    await Promise.all([a, b].map((x) => x.collab.session.idle().then(() => docxWritten(x.host))))
    expect(await b.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
    const at = await DocumentClient.open(`${http}/rooms/w1/file?seq=${snapshot}`, { worker: false })
    const atHost = await docxHost(at)
    expect(runsText((atHost.st.blocks[first] as Paragraph).runs as RRun[])).toContain(' one two three')
    at.destroy()
    // a version between snapshots: built from the upload, the snapshot's `init` and the batches after it
    const end = plen((a.host.st.blocks[first] as Paragraph).runs as RRun[])
    opInsert(a.host.editor, { a: { pa: String(first), o: end }, f: { pa: String(first), o: end } }, ' five')
    for (let i = 0; i < 300 && a.collab.pending; i++) await sleep(10)
    const now = a.collab.session.rev
    expect(((await (await fetch(`${http}/rooms/w1`)).json()) as { snapshot: number }).snapshot).toBeLessThan(now)
    const later = await DocumentClient.open(`${http}/rooms/w1/file?seq=${now}`, { worker: false })
    expect(runsText(((await docxHost(later)).st.blocks[first] as Paragraph).runs as RRun[])).toEndWith(' one two three four five')
    later.destroy()
    // a host that took that file to join from the snapshot is stopped (it would have the edits twice)
    const wrong = await enterDocx('Cid', `${http}/rooms/w1/file?seq=${snapshot}`, snapshot)
    expect(wrong.collab.status).toBe('error')
    for (const x of [a, b, wrong]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('two copies that differ: the server rebuilds the room from its log and stops only the copy unlike it', async () => {
    const http = await start(19_000 + Math.floor(Math.random() * 1000))
    await fetch(`${http}/rooms/d1/file`, { method: 'PUT', body: Bun.file(SAMPLE), headers: { 'X-File-Name': 'sample.xlsx' } })
    const join = async (name: string) => {
      const client = await DocumentClient.open(`${http}/rooms/d1/file?seq=0`, { worker: false })
      await client.call('xlsx.load', 0)
      const collab = startCollab(client, { transport: http.replace('http', 'ws') + '/collab', room: 'd1', user: { name }, digestDelay: 20 })
      const told: number[] = []
      collab.on('diverged', (seq) => told.push(seq))
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(10)
      expect(collab.status).toBe('live')
      return { client, collab, told }
    }
    const a = await join('Ann')
    const b = await join('Bob')
    await a.client.call('xlsx.set', 0, [{ r: 2, c: 9, input: 'shared' }])
    await settle([a.collab, b.collab])
    await sleep(200)
    expect([a.told, b.told]).toEqual([[], []])
    // Bob's copy changed behind the room's back: one each, no majority; the log says Ann's is the room's
    await b.client.direct('xlsx.set', 0, [{ r: 7, c: 9, input: 'stray' }])
    await a.client.call('xlsx.set', 0, [{ r: 3, c: 9, input: 'next' }])
    for (let i = 0; i < 300 && b.collab.status !== 'error'; i++) await sleep(20)
    expect(b.collab.status).toBe('error')
    expect(b.told.length).toBe(1)
    await sleep(200)
    expect(a.told).toEqual([])
    expect(a.collab.status).toBe('live')
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  /** column A of `rows` rows: 30,000 characters each, what an undo of clearing them sends in one operation */
  const wide = (rows: number) => Array.from({ length: rows }, (_, r) => `${r}`.padEnd(30_000, 'long text ')).join('\n')
  const enterWide = async (http: string, ws: string, room: string, name: string, keepUnsent: UnsentStore | false = false) => {
    const client = await DocumentClient.open(new File([await (await fetch(`${http}/rooms/${room}/file?base=0`)).arrayBuffer()], 'wide.csv'), { worker: false })
    await client.call('xlsx.load', 0)
    const collab = startCollab(client, { transport: ws, room, user: { name }, keepUnsent })
    const seen: string[] = []
    collab.on('status', (s) => void seen.push(s))
    for (let i = 0; i < 500 && collab.status !== 'live'; i++) await sleep(10)
    expect(collab.status).toBe('live')
    seen.length = 0
    return { client, collab, seen, text: async (r: number, c: number) => (await client.call('xlsx.block', 0, r, r + 1)).rows.find((x) => x.r === r)?.cells.find((x) => x[0] === c)?.[1] }
  }

  // (a message of 16 MiB is the most its WebSocket takes)
  for (const rows of [555, 565]) {
    test(`an undo ${rows * 30_000 > 16 << 20 ? 'larger' : 'a little smaller'} than one message to the server arrives, and what is done after it`, async () => {
      const http = await start(15_000 + Math.floor(Math.random() * 1000))
      const room = `wide${rows}`
      await fetch(`${http}/rooms/${room}/file`, { method: 'PUT', body: wide(rows), headers: { 'X-File-Name': 'wide.csv' } })
      const ws = http.replace('http', 'ws') + '/collab'
      const a = await enterWide(http, ws, room, 'Ann')
      const b = await enterWide(http, ws, room, 'Bob')
      await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 0, r1: rows - 1, c1: 0 } })
      await settle([a.collab, b.collab])
      expect(await b.text(rows - 1, 0)).toBeUndefined()
      await a.client.call('xlsx.undo')
      await a.client.call('xlsx.set', 0, [{ r: 1, c: 4, input: 'later edit' }])
      await settle([a.collab, b.collab])
      expect(await b.text(rows - 1, 0)).toStartWith(`${rows - 1}long`)
      expect(await b.text(1, 4)).toBe('later edit')
      expect([a.seen, b.seen]).toEqual([[], []])
      expect(await b.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
      // one who comes now is sent it with the room's history
      const c = await enterWide(http, ws, room, 'Cid')
      expect(await c.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
      for (const x of [a, b, c]) {
        x.collab.close()
        x.client.destroy()
      }
    }, 60_000)
  }

  for (const kept of [true, false]) {
    test(`a line that breaks again and again, and a server started again, do not stop a large edit (changes ${kept ? 'kept' : 'not kept'} on the device)`, async () => {
      const port = 15_000 + Math.floor(Math.random() * 1000)
      const http = await start(port)
      const room = `poor${kept}`
      await fetch(`${http}/rooms/${room}/file`, { method: 'PUT', body: wide(230), headers: { 'X-File-Name': 'wide.csv' } })
      // cut in the middle of the edit, seven times
      let cuts = 0
      let armed = false
      const line = createServer((client) => {
        const to = connect(port, 'localhost')
        let up = 0
        client.on('data', (d) => {
          up += d.length
          if (!armed || cuts >= 7 || up < 2_000_000) return void to.write(d)
          cuts++
          client.destroy()
          to.destroy()
          if (cuts === 4) void start(port)
        })
        to.pipe(client)
        for (const [x, y] of [[client, to], [to, client]]) x.on('error', () => y.destroy()).on('close', () => y.destroy())
      })
      await new Promise<void>((r) => line.listen(0, 'localhost', r))
      const a = await enterWide(http, `ws://localhost:${(line.address() as AddressInfo).port}/collab`, room, 'Ann', kept ? new Disk().page() : false)
      const b = await enterWide(http, http.replace('http', 'ws') + '/collab', room, 'Bob')
      await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 0, r1: 229, c1: 0 } })
      await settle([a.collab, b.collab])
      armed = true
      await a.client.call('xlsx.undo')
      await a.client.call('xlsx.set', 0, [{ r: 1, c: 4, input: 'later edit' }])
      const said: unknown[] = []
      a.collab.on('stuck', (on) => said.push([on, cuts]))
      for (let i = 0; i < 5000 && a.collab.status !== 'error' && (a.collab.pending || b.collab.session.rev < 3); i++) await sleep(10)
      expect([a.collab.session.error, a.collab.pending, cuts]).toEqual([undefined, 0, 7])
      // (told after five, until it is through)
      expect(said).toEqual([[true, 5], [false, 7]])
      await settle([a.collab, b.collab])
      expect([await b.text(229, 0), await b.text(1, 4)].map((x) => x?.slice(0, 7))).toEqual(['229long', 'later e'])
      expect(await b.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
      for (const x of [a, b]) {
        x.collab.close()
        x.client.destroy()
      }
      line.close()
    }, 90_000)
  }

  test('a server that takes no parts closes on such an undo: the person is told, and it is not sent for ever', async () => {
    const http = await start(15_000 + Math.floor(Math.random() * 1000))
    await fetch(`${http}/rooms/old/file`, { method: 'PUT', body: wide(565), headers: { 'X-File-Name': 'wide.csv' } })
    let opened = 0
    const old = new CollabHub()
    const own = Bun.serve<{ conn?: HubConnection }>({
      port: 0,
      fetch: (req, s) => (s.upgrade(req, { data: {} }) ? undefined : new Response()),
      websocket: {
        open(ws) {
          opened++
          ws.data.conn = old.connect((m) => ws.send(encode(m.t === 'welcome' ? { ...m, parts: undefined } : m)))
        },
        message: (ws, data) => ws.data.conn?.receive(decode(String(data))),
        close: (ws) => ws.data.conn?.close(),
      },
    })
    const a = await enterWide(http, `ws://localhost:${own.port}`, 'old', 'Ann')
    await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 0, r1: 564, c1: 0 } })
    await settle([a.collab])
    await a.client.call('xlsx.undo')
    for (let i = 0; i < 1000 && a.collab.status !== 'error'; i++) await sleep(10)
    expect(a.collab.session.error).toBe('A change is too large to reach the server. One change of yours is not in the shared copy: save this copy first to keep it')
    expect(opened).toBeLessThanOrEqual(5)
    expect(await a.client.call('xlsx.set', 0, [{ r: 1, c: 4, input: 'x' }]).then(() => 'made', (e: Error) => e.message)).toContain('too large to reach the server')
    a.collab.close()
    a.client.destroy()
    void own.stop(true)
  }, 60_000)

  // what is sent at once is more than a socket holds for a line that takes nothing for a while
  test('a client on a slow line gets every batch of a large import, and stays connected', async () => {
    const http = await start(17_000 + Math.floor(Math.random() * 1000))
    await fetch(`${http}/rooms/slow/file`, { method: 'PUT', body: Bun.file(SAMPLE), headers: { 'X-File-Name': 'sample.xlsx' } })
    const server: Socket[] = []
    const line = createServer((client) => {
      const to = connect(Number(new URL(http).port), 'localhost')
      server.push(to)
      client.pipe(to).pipe(client)
      for (const [x, y] of [[client, to], [to, client]]) x.on('error', () => y.destroy()).on('close', () => y.destroy())
    })
    await new Promise<void>((r) => line.listen(0, 'localhost', r))
    const join = async (name: string, port: string | number) => {
      const client = await DocumentClient.open(`${http}/rooms/slow/file?base=0`, { worker: false })
      await client.call('xlsx.load', 0)
      const collab = startCollab(client, { transport: `ws://localhost:${port}/collab`, room: 'slow', user: { name } })
      const seen: string[] = []
      collab.on('status', (s) => void seen.push(s))
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(10)
      expect(collab.status).toBe('live')
      return { client, collab, seen }
    }
    const a = await join('Ann', new URL(http).port)
    const b = await join('Bob', (line.address() as AddressInfo).port)
    b.seen.length = 0
    for (const s of server) s.pause()
    await a.client.call('xlsx.import', 0, new Blob([Array.from({ length: 70_000 }, (_, r) => `${r},name ${r},${r * 3},2024-01-05,TRUE,a note about row ${r},x,y`).join('\n')]), { name: 'list' })
    const behind = a.collab.session.rev - b.collab.session.rev
    expect(behind).toBeGreaterThan(4)
    for (const s of server) s.resume()
    for (let i = 0; i < 1500 && b.collab.session.rev < a.collab.session.rev; i++) await sleep(10)
    expect(b.collab.session.rev).toBe(a.collab.session.rev)
    expect(b.seen).toEqual([])
    await b.collab.session.idle()
    expect(await b.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
    line.close()
  }, 60_000)
})
