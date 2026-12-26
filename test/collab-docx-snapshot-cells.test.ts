/**
 * DOCX snapshots of a room where the cells of the upload's tables were written in, the tables themselves left as they
 * are (#151): the copy that joins has the document, the file and the fingerprint of the copies that were there.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { docxHost } from '../src/collab/docx-host'
import type { DocxOp } from '../src/collab/docx'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const sel = (pa: string, o: number, to = o, pb = pa): Sel => ({ a: { pa, o }, f: { pa: pb, o: to } })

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

async function join(hub: CollabHub, src: Blob, base = 0) {
  const client = await DocumentClient.open(src, { worker: false })
  const { editor: ed, st } = await docxHost(client)
  ed.input.sel = () => ed.input.lastSel
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name: 'A' }, base })
  return { client, ed, st, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  for (let i = 0; i < 400; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    const failed = cs.find((c) => c.collab.status === 'error')
    if (failed) throw new Error(failed.collab.session.error)
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** the document as a copy shows it: what is in it, and each paragraph's look (not where a run's look comes from: who made the edit does not have it) */
const shown = (blocks: Block[]): unknown[] =>
  blocks.map((b) =>
    b.t === 'p'
      ? { pid: b.pid, sid: b.sid, ps: b.ps, marker: b.marker, lst: b.lst, runs: b.runs.map((r) => ({ ...r, src: undefined, ck: undefined, lck: undefined, d: undefined, rp: undefined })) }
      : b.t === 'tbl'
        ? b.rows.map((r) => r.cells.map((c) => shown(c.blocks)))
        : b.t,
  )

async function state(client: DocumentClient, blocks: Block[]) {
  const digest = await client.direct('collab.digest')
  const zip = await ZipArchive.open(new BlobSource((await client.call('save')) as Blob))
  // (part by part: an entry of the archive has the time it was written)
  const file: string[] = []
  for (const name of zip.list().map((e) => e.name).sort()) file.push(`${name} ${Bun.hash(await zip.bytes(name))}`)
  return { shown: shown(blocks), digest, file }
}

async function same(cs: Copy[]) {
  await settle(cs)
  const [first, ...rest] = await Promise.all(cs.map((c) => state(c.client, c.st.blocks)))
  for (const x of rest) expect(x).toEqual(first)
  return first
}

const snapshotOf = async (hub: CollabHub, src: Blob, from?: Snapshot) => {
  const open = () => DocumentClient.open(src, { worker: false })
  const server = await open()
  try {
    return decode<Snapshot>(encode(await compact(server, { ...(from ? { from } : {}), batches: hub.rooms.get('d')!.log, fresh: open })))
  } finally {
    server.destroy()
  }
}

type Step = (a: Copy, b: Copy) => void | Promise<void>

/**
 * `steps` in a room of two, each settled before the next; a snapshot and a copy that joins from it; `later` (the second
 * copy is the one that joined); a snapshot from the first and a copy that joins from that.
 */
async function room(src: Blob, steps: Step[], later: Step[] = [(a, c) => (a.ed.undo(), opInsert(c.ed, sel('0', 0), 'x'))]) {
  const hub = new CollabHub()
  const copies = [await join(hub, src), await join(hub, src)]
  const [a, b] = copies
  try {
    await settle(copies)
    for (const step of steps) {
      await step(a, b)
      await settle(copies)
    }
    const snap = await snapshotOf(hub, src)
    expect(hub.snapshot('d', snap)).toBe(true)
    const c = await join(hub, src, snap.seq)
    copies.push(c)
    await same(copies)
    for (const step of later) {
      await step(a, c)
      await settle(copies)
    }
    const next = await snapshotOf(hub, src, snap)
    expect(hub.snapshot('d', next)).toBe(true)
    copies.push(await join(hub, src, next.seq))
    await same(copies)
    // (the whole history, without a snapshot)
    copies.push(await join(hub, src))
    await same(copies)
    return { init: snap.init as DocxOp[], copies }
  } finally {
    for (const c of copies) {
      c.collab.close()
      c.client.destroy()
    }
  }
}

const cell = (inside: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inside}</w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para('beside')}</w:tc></w:tr></w:tbl>`
const plain = () => bareDocx(para('One') + table([['a', 'b'], ['c', 'd']]) + para('Two'))
const three = () => bareDocx(para('One') + cell(para('first') + para('second') + para('third')) + para('Two'))

describe('DOCX snapshots: cells of a table of the file', () => {
  test('text typed in a cell', async () => {
    const { init } = await room(await plain(), [(a) => opInsert(a.ed, sel('1.0.0.0', 1), 'typed')])
    // (the paragraph alone, not the table)
    expect(init.map((o) => o.t)).toEqual(['paras'])
  })

  test('text typed in cells and beside the table, by two', async () => {
    await room(await plain(), [
      (a, b) => {
        opInsert(a.ed, sel('1.0.0.0', 1), 'A')
        opInsert(b.ed, sel('1.0.0.0', 0), 'B')
        opInsert(b.ed, sel('1.1.1.0', 1), 'B')
      },
      (a, b) => {
        opInsert(a.ed, sel('0', 3), '!')
        opInsert(b.ed, sel('2', 0), '?')
      },
    ])
  })

  test('typed and undone, and redone', async () => {
    await room(await plain(), [(a) => opInsert(a.ed, sel('1.0.0.0', 1), 'typed'), (a) => a.ed.undo()], [(a) => a.ed.redo(), (_, c) => opInsert(c.ed, sel('1.0.0.0', 0), 'more ')])
  })

  test('Enter, a join, a range over paragraphs deleted', async () => {
    const src = await three()
    await room(src, [(a) => opEnter(a.ed, sel('1.0.0.1', 3))])
    await room(src, [(a) => opEnter(a.ed, sel('1.0.0.1', 6)), (a) => opInsert(a.ed, sel('1.0.0.2', 0), 'new')])
    await room(src, [(a) => opEnter(a.ed, sel('1.0.0.0', 0)), (_, b) => opEnter(b.ed, sel('1.0.0.3', 5))])
    await room(src, [(a) => opBackspace(a.ed, sel('1.0.0.1', 0))])
    await room(src, [(a) => opDelete(a.ed, sel('1.0.0.0', 2, 2, '1.0.0.2'))])
    await room(src, [(a) => opEnter(a.ed, sel('1.0.0.0', 2)), (_, b) => opBackspace(b.ed, sel('1.0.0.1', 0)), (a) => opBackspace(a.ed, sel('1.0.0.1', 0))])
  }, 60_000)

  test('formatting, a list, a style, a link, a picture', async () => {
    const src = await three()
    const { init } = await room(
      src,
      [
        (a) => {
          a.ed.input.lastSel = sel('1.0.0.0', 1, 3)
          a.ed.toggle('b')
        },
        (_, b) => {
          b.ed.input.lastSel = sel('1.0.0.0', 0, 5, '1.0.0.2')
          b.ed.toggleList('number')
        },
        (a) => a.ed.setLink('example.com', sel('1.0.0.1', 0, 3)),
        async (a) => void (await a.ed.insertImages([new File([PNG], 'p.png', { type: 'image/png' })], sel('1.0.0.2', 2))),
      ],
      [
        async (_, c) => {
          c.ed.input.lastSel = sel('1.0.0.1', 0)
          await c.ed.applyCanon('h1')
        },
        (a) => a.ed.undo(),
      ],
    )
    expect(init.some((o) => o.t === 'blocks')).toBe(false)
  })

  test('a style given another look: the cells nobody wrote in are not in the snapshot', async () => {
    const src = await bareDocx(para('One') + table([['a', 'b'], ['c', 'd']]) + para('Two'), { rPrDefault: '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/>' })
    const { init } = await room(src, [
      async (a) => {
        a.ed.input.lastSel = sel('0', 0, 3)
        a.ed.toggle('b')
        await settle([a])
        expect(await a.ed.updateStyle('Normal')).toBe(true)
      },
      (a) => opInsert(a.ed, sel('1.0.0.0', 1), 'typed'),
    ])
    expect(init.filter((o) => o.t === 'paras')).toHaveLength(1)
  })

  test('beside a table in the cell, and paragraphs in content controls', async () => {
    const nested = await bareDocx(para('One') + cell(para('over') + table([['in']]) + para('under')) + para('Two'))
    await room(nested, [(a) => opInsert(a.ed, sel('1.0.0.0', 4), '1'), (_, b) => opEnter(b.ed, sel('1.0.0.2', 2))])
    const sdt = (x: string) => `<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent>${x}</w:sdtContent></w:sdt>`
    const control = await bareDocx(para('One') + cell(para('first') + sdt(para('held')) + '<w:bookmarkStart w:id="1" w:name="m"/><w:bookmarkEnd w:id="1"/>' + para('last')) + para('Two'))
    await room(control, [(a) => opInsert(a.ed, sel('1.0.0.0', 5), '1'), (_, b) => opInsert(b.ed, sel('1.0.0.1', 4), '2'), (a) => opEnter(a.ed, sel('1.0.0.1', 5)), (a) => opInsert(a.ed, sel('1.0.0.3', 0), '3')])
  })

  test('a paragraph of a cell that a page break cuts', async () => {
    const src = await bareDocx(para('One') + cell('<w:p><w:r><w:t>before</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>after</w:t></w:r></w:p>' + para('last')) + para('Two'))
    const { copies } = await room(src, [(a) => opInsert(a.ed, sel('1.0.0.1', 5), '!')])
    const pids = (copies[2].st.blocks[1] as Table).rows[0].cells[0].blocks.map((p) => (p as Paragraph).pid)
    expect(pids).toHaveLength(3)
    expect(pids[0]).toBe(pids[1])
  })

  test('one table typed in, one changed as a whole, one taken away', async () => {
    const src = await bareDocx(para('One') + table([['a', 'b']]) + table([['c', 'd']]) + para('Two') + table([['e', 'f']]) + para('Three'))
    await room(src, [
      (a) => opInsert(a.ed, sel('1.0.0.0', 1), 'typed'),
      (_, b) => {
        opInsert(b.ed, sel('2.0.0.0', 1), 'typed')
        b.ed.input.lastSel = sel('2.0.0.0', 0)
        b.ed.tableOp('rowBelow')
      },
      (a) => {
        a.ed.input.lastSel = sel('4.0.0.0', 0)
        a.ed.tableOp('delTable')
      },
    ])
  })
  test('a paragraph made in a cell from one that is gone since stands in its place', async () => {
    const control = await bareDocx(para('One') + cell('<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent>' + para('held') + '</w:sdtContent></w:sdt>' + para('last')) + para('Two'))
    // (Enter in "last", its first half joined to "held": the second half is outside the control)
    await room(control, [(a) => opEnter(a.ed, sel('1.0.0.1', 2)), (_, b) => opBackspace(b.ed, sel('1.0.0.1', 0))], [(a) => opInsert(a.ed, sel('1.0.0.1', 0), 'x')])
  })

  test('a paragraph of a cell written in the place of another (joined and undone, a list over both) stands there for who joins too', async () => {
    const control = await bareDocx(para('One') + cell('<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent>' + para('held') + '</w:sdtContent></w:sdt>' + para('next') + '<w:bookmarkStart w:id="1" w:name="m"/><w:bookmarkEnd w:id="1"/>' + para('last')) + para('Two'))
    await room(control, [(a) => opBackspace(a.ed, sel('1.0.0.1', 0)), (a) => a.ed.undo()], [(a) => opInsert(a.ed, sel('1.0.0.1', 0), 'x')])
    // (Enter in one that stands in the place of the paragraph before it, the last joined to that)
    await room(control, [
      (a) => {
        a.ed.input.lastSel = sel('1.0.0.0', 0, 4, '1.0.0.1')
        a.ed.toggleList('bullet')
      },
      (_, b) => opEnter(b.ed, sel('1.0.0.2', 2)),
      (a) => opBackspace(a.ed, sel('1.0.0.2', 0)),
      (a) => a.ed.undo(),
    ], [(a) => opInsert(a.ed, sel('1.0.0.1', 0), 'x')])
  })

  test('a table an undo brought back before a paragraph it stood after', async () => {
    const src = await bareDocx(para('One') + para('Two') + para('Three') + table([['a', 'b']]) + para('Four'))
    const { copies } = await room(src, [
      (a, b) => {
        a.ed.input.lastSel = sel('3.0.0.0', 0)
        a.ed.tableOp('delTable')
        opEnter(b.ed, sel('1', 0))
      },
      (a) => a.ed.undo(),
    ], [(_, c) => opInsert(c.ed, sel('0', 0), 'x')])
    expect(copies[2].st.blocks.filter((b) => b.t === 'tbl')).toHaveLength(1)
  })
})
