/** A list that was made and is not used any more is not in the file a save writes, so copies that never had it are the same document (#161) */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, ParaDirty, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opEnter } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, item, listParts, para, table, type DocxParts } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function join(hub: CollabHub, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor: ed, st })
  const wire = { ms: 1 }
  return { client, st, ed, name, wire, collab: startCollab(client, { transport: new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name } }) }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  let quiet = 0
  for (let i = 0; i < 800; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    quiet = cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1 ? quiet + 1 : 0
    if (quiet > 1) return
  }
  throw new Error('did not settle')
}

async function room(body: string, n: number, fn: (cs: Copy[], src: Blob, hub: CollabHub) => Promise<unknown>, files: DocxParts = {}) {
  const hub = new CollabHub()
  const src = await bareDocx(body, files)
  const cs: Copy[] = []
  for (let i = 0; i < n; i++) cs.push(await join(hub, 'ABC'[i], src))
  try {
    await settle(cs)
    await fn(cs, src, hub)
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}

const sel = (p: string | number, o = 0, q = p, e = o): Sel => ({ a: { pa: String(p), o }, f: { pa: String(q), o: e } })
const put = (c: Copy, d: ParaDirty, p: string | number = 0, q = p) => {
  c.ed.input.sel = () => sel(p, 0, q)
  c.ed.setPara(d, {}, sel(p, 0, q))
}
const digest = (client: DocumentClient) => client.direct('collab.digest')
const fresh = async (src: Blob) => {
  const client = await DocumentClient.open(src, { worker: false })
  await client.call('docx.start')
  return client
}
/** the parts of a saved file, by name */
async function parts(client: DocumentClient): Promise<Record<string, string>> {
  const zip = await ZipArchive.open(new BlobSource(await client.call('save')))
  const out: Record<string, string> = {}
  for (const n of new OpcPackage(zip).paths()) if (/\.(xml|rels)$/.test(n)) out[n] = new TextDecoder().decode(await zip.bytes(n))
  return out
}
const nums = (xml = '') => [...xml.matchAll(/<w:num w:numId="(\d+)"/g)].map((m) => m[1])
const ONE = '<w:numFmt w:val="bullet"/><w:lvlText w:val="-"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>'
const DOC = para('One') + para('Two')
/** a file with a list of bullets of one level, its first paragraph an item of it */
const BULLETS = listParts(ONE)
const OWN = item('One') + para('Two')

/** `edit` leaves the document as the file had it: the same fingerprint, and the same file, as of a copy nobody edited */
function asBefore(name: string, edit: (c: Copy) => Promise<void> | void, body = DOC, files: DocxParts = {}) {
  test(name, () =>
    room(body, 1, async (cs, src, hub) => {
      await edit(cs[0])
      await settle(cs)
      const other = await fresh(src)
      expect(await parts(cs[0].client)).toEqual(await parts(other))
      expect(await digest(cs[0].client)).toBe(await digest(other))
      // a snapshot of the room can be made, and is the room (`fresh` checks it)
      const server = await DocumentClient.open(src, { worker: false })
      const { seq } = await compact(server, { batches: hub.rooms.get('d')!.log, fresh: () => DocumentClient.open(src, { worker: false }) })
      expect(seq).toBe(hub.rooms.get('d')!.seq)
      for (const c of [other, server]) c.destroy()
    }, files))
}
const step = async (c: Copy, fn: () => void) => {
  fn()
  await settle([c])
}

describe('a list nothing uses any more', () => {
  for (const kind of ['bullet', 'number'] as const) {
    asBefore(`switched on and off again: ${kind}`, async (c) => {
      await step(c, () => put(c, { list: kind }))
      await step(c, () => put(c, { list: 'none' }))
    })
    asBefore(`undone: ${kind}`, async (c) => {
      await step(c, () => put(c, { list: kind }, 0, 1))
      await step(c, () => c.ed.undo())
    })
  }
  asBefore('both kinds, one after the other', async (c) => {
    for (const list of ['number', 'bullet', 'none'] as const) await step(c, () => put(c, { list }))
  })
  asBefore('beside a list of the file', async (c) => {
    await step(c, () => put(c, { list: 'number' }, 1))
    await step(c, () => put(c, { list: 'none' }, 1))
  }, OWN, BULLETS)
  asBefore('a level the list of the file does not have, moved to and back', async (c) => {
    await step(c, () => put(c, { list: 'bullet', ilvl: 2 }, 1))
    await step(c, () => c.ed.undo())
  }, OWN, BULLETS)
})

describe('a list that is used stays', () => {
  const kept = (name: string, body: string, files: DocxParts, edit: (c: Copy) => Promise<void>, want: string[], more?: (p: Record<string, string>) => void) =>
    test(name, () =>
      room(body, 1, async (cs) => {
        await edit(cs[0])
        const p = await parts(cs[0].client)
        expect(nums(p['word/numbering.xml'])).toEqual(want)
        more?.(p)
      }, files))
  kept('of two made, the one in use', DOC, {}, async (c) => {
    await step(c, () => put(c, { list: 'number' }))
    await step(c, () => put(c, { list: 'bullet' }))
  }, ['1'], (p) => expect(p['word/numbering.xml'].match(/<w:abstractNum /g)).toHaveLength(1))
  kept('in a cell alone', DOC + table([['a', 'b']]) + para('End'), {}, async (c) => {
    await step(c, () => put(c, { list: 'number' }))
    await step(c, () => put(c, { list: 'number' }, '2.0.1.0'))
    await step(c, () => put(c, { list: 'none' }))
  }, ['2'])
  kept('the lists of the file, used or not', DOC, BULLETS, async (c) => {
    await step(c, () => put(c, { list: 'number' }))
    await step(c, () => put(c, { list: 'none' }))
  }, ['1'])
  kept('the levels added to a list of the file, while one item is on one of them', OWN, BULLETS, async (c) => {
    await step(c, () => put(c, { list: 'bullet', ilvl: 2 }, 1))
  }, ['1'], (p) => expect(p['word/numbering.xml'].match(/<w:lvl /g)).toHaveLength(9))
  test('switched on again after a save, and saved again', () =>
    room(DOC, 1, async ([c]) => {
      for (const [list, want] of [['number', ['2']], ['none', []], ['number', ['2']]] as const) {
        await step(c, () => put(c, { list }))
        expect(nums((await parts(c.client))['word/numbering.xml'])).toEqual([...want])
      }
      const again = await DocumentClient.open(await c.client.call('save'), { worker: false })
      const blocks: Block[] = []
      again.on('docx:blocks', (b) => blocks.push(...b))
      await again.call('docx.start')
      expect(blocks.map((b) => (b as Paragraph).marker?.text)).toEqual(['1.', undefined])
      again.destroy()
    }))
})

describe('in a room', () => {
  const same = async (cs: Copy[]) => {
    await settle(cs)
    const text = (c: Copy) => c.st.blocks.map((b) => (b.t === 'p' ? `${b.marker?.text ?? ''}${runsText(b.runs as RRun[])}` : b.t))
    for (const c of cs) expect(text(c)).toEqual(text(cs[0]))
    const all = await Promise.all(cs.map((c) => parts(c.client)))
    for (const p of all) expect(p).toEqual(all[0])
    expect(new Set(await Promise.all(cs.map((c) => digest(c.client)))).size).toBe(1)
  }
  test('a list given to a paragraph that another joins to the one before it, in both orders', async () => {
    for (const first of [0, 1])
      await room(DOC, 2, async (cs) => {
        cs[1 - first].wire.ms = 15
        put(cs[0], { list: 'number' }, 1)
        opBackspace(cs[1].ed, sel(1))
        await same(cs)
      })
  })
  test('a bulleted and a numbered list for one paragraph at once', async () => {
    for (const first of [0, 1])
      await room(DOC, 2, async (cs) => {
        cs[1 - first].wire.ms = 15
        put(cs[0], { list: 'number' })
        put(cs[1], { list: 'bullet' })
        await same(cs)
      })
  })
  test('lists, levels, Enter, joins and undo by three people, at random', async () => {
    for (let seed = 1; seed <= Number(process.env.LIST_SEEDS ?? 12); seed++) {
      let x = seed * 7919
      const rnd = (n: number) => ((x = (x * 1103515245 + 12345) & 0x7fffffff) >> 8) % n
      await room(OWN + para('Three') + para('Four'), 3, async (cs) => {
        for (let i = 0; i < 14; i++) {
          const c = cs[rnd(3)]
          c.wire.ms = 1 + rnd(8)
          const p = rnd(c.st.blocks.length)
          const op = rnd(7)
          if (op < 3) put(c, { list: (['bullet', 'number', 'none'] as const)[op], ...(op < 2 && rnd(3) === 0 ? { ilvl: rnd(4) } : {}) }, p)
          else if (op === 3) opEnter(c.ed, sel(p, 1))
          else if (op === 4 && p) opBackspace(c.ed, sel(p))
          else if (op === 5) c.ed.undo()
          else if (op === 6) c.ed.redo()
          if (rnd(3) === 0) await sleep(rnd(12))
        }
        try {
          await same(cs)
        } catch (e) {
          throw new Error(`seed ${seed}: ${(e as Error).message}`)
        }
      }, BULLETS)
    }
  }, 60_000)
})
