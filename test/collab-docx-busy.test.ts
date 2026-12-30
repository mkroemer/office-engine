/**
 * Typing while the changes of somebody else are being made (#512): a comment, a style or a picture among them takes the
 * worker a moment, and what is typed or deleted in that moment is at its place in every copy.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { DocComment } from '../src/core/comments'
import type { Block } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}

/** `busy.ms`: how long the worker takes to answer; `wire.ms`: how long a message to the room takes */
async function join(hub: CollabHub, name: string, src: Blob) {
  const x = await load(src)
  const busy = { ms: 0 }
  const direct = x.client.direct.bind(x.client) as (m: string, ...a: unknown[]) => Promise<unknown>
  x.client.direct = ((m: string, ...a: unknown[]) => {
    // (a worker is asked, and answers, in a task of its own: keys pressed meanwhile come first)
    return direct(m, ...a).then(
      async (r) => (await sleep(busy.ms), r),
      async (e) => (await sleep(busy.ms), Promise.reject(e)),
    )
  }) as typeof x.client.direct
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const wire = { ms: 1 }
  const transport = new MemoryTransport(hub, () => wire.ms)
  const collab = startCollab(x.client, { transport, room: 'd', user: { name } })
  return { ...x, name, busy, wire, transport, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  let quiet = 0
  for (let i = 0; i < 800; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    // (seen twice: a batch half taken in is no longer pending, and not counted yet)
    quiet = cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1 ? quiet + 1 : 0
    if (quiet > 1) return
  }
  throw new Error('did not settle')
}

const said = (blocks: Block[]): string[] => blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : `[${b.t}]`))
const at = (p: number, o: number, q = o): Sel => ({ a: { pa: String(p), o }, f: { pa: String(p), o: q } })
const partOf = async (file: Blob, name: string) => {
  const zip = await ZipArchive.open(new BlobSource(file))
  return zip.list().some((e) => e.name === name) ? new TextDecoder().decode(await zip.bytes(name)) : ''
}

/** both copies and both saved files hold `want`, and the comments `notes` */
async function same(cs: Copy[], want: string[], notes: string[]) {
  const files: string[] = []
  for (const c of cs) {
    expect(said(c.st.blocks)).toEqual(want)
    expect(((await c.client.call('comments.list')) as DocComment[]).map((x) => x.text).sort()).toEqual([...notes].sort())
    const file = await c.client.call('save')
    const again = await load(file)
    expect(said(again.st.blocks)).toEqual(want)
    again.client.destroy()
    files.push((await partOf(file, 'word/document.xml')) + (await partOf(file, 'word/comments.xml')))
  }
  expect(files[1]).toBe(files[0])
}

async function room(texts: string[], run: (a: Copy, b: Copy) => Promise<void>) {
  const hub = new CollabHub()
  const src = await bareDocx(texts.map((t) => para(t)).join(''))
  const cs = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
  await settle(cs)
  try {
    await run(cs[0], cs[1])
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}

const note = (c: Copy, id: string, text: string | null) =>
  c.client.call('comments.set', id, text === null ? null : { id, author: { name: c.name }, time: '2026-12-01T10:00:00Z', text })
/** a letter typed where the caret is */
const type = (c: Copy, ch: string) => {
  opInsert(c.ed, c.ed.input.lastSel!, ch)
  c.ed.input.lastSel = c.ed.pendingSel
}
/** what `c` does in `make`, without a connection for that time, goes out as one batch */
async function batch(c: Copy, make: () => Promise<unknown> | void) {
  c.transport.drop()
  await make()
  c.transport.connect()
}

describe('collab docx: typing while a change of somebody else is being made (#512)', () => {
  // (the times are those the worker takes to answer: the edit comes at each moment of it)
  for (const wait of [0, 2, 6, 12, 20, 30])
    test(`text deleted ${wait} ms after a batch with a comment came in`, async () => {
      await room(['abcdef'], async (a, b) => {
        a.busy.ms = 10
        await batch(b, async () => {
          await note(b, '0000000A', 'one')
          opInsert(b.ed, at(0, 0), 'Z')
        })
        await sleep(wait)
        const o = said(a.st.blocks)[0].indexOf('b')
        opDelete(a.ed, at(0, o, o + 2))
        await settle([a, b])
        await same([a, b], ['Zadef'], ['one'])
      })
    })

  test('a word typed letter by letter through batches with comments stays one word', async () => {
    await room(['abcdef', 'ghi'], async (a, b) => {
      a.busy.ms = 4
      a.ed.input.lastSel = at(0, 3)
      const word = 'ONETWOTHREE'
      const bob = async () => {
        for (let i = 0; i < 4; i++) {
          await batch(b, async () => {
            await note(b, `0000001${i}`, `n${i}`)
            opInsert(b.ed, at(0, 0), '.')
          })
          await sleep(12)
        }
      }
      const ann = async () => {
        for (const ch of word) {
          type(a, ch)
          await sleep(5)
        }
      }
      await Promise.all([bob(), ann()])
      await settle([a, b])
      await same([a, b], [`....abc${word}def`, 'ghi'], ['n0', 'n1', 'n2', 'n3'])
    })
  })

  test('typing while a comment of one’s own, not sent yet, is taken back and set again', async () => {
    await room(['abcdef'], async (a, b) => {
      a.busy.ms = 6
      a.wire.ms = 40
      a.ed.input.lastSel = at(0, 6)
      void note(a, '0000000A', 'mine')
      await sleep(10)
      type(a, '1')
      opInsert(b.ed, at(0, 0), 'Z')
      for (const ch of '2345') {
        await sleep(4)
        type(a, ch)
      }
      await settle([a, b])
      await same([a, b], ['Zabcdef12345'], ['mine'])
    })
  })

  test('two set and delete the same comment at once: the one the server has last stays, in both copies and files', async () => {
    for (const first of [0, 1])
      await room(['abcdef'], async (a, b) => {
        const cs = [a, b]
        await note(a, '0000000A', 'start')
        a.ed.markComment('0000000A', a.ed.commentRange(at(0, 1, 3))!)
        await settle(cs)
        for (const c of cs) c.busy.ms = 3
        cs[first].wire.ms = 1
        cs[1 - first].wire.ms = 15
        void note(a, '0000000A', 'by Ann')
        void note(b, '0000000A', null)
        await sleep(5)
        opInsert(cs[first].ed, at(0, 0), 'x')
        await settle(cs)
        await same(cs, ['xabcdef'], first === 0 ? [] : ['by Ann'])
      })
  })

  test('a comment that is none is left out, the rest of its batch is made in one go', async () => {
    await room(['abcdef'], async (a, b) => {
      a.busy.ms = 5
      const errors: string[] = []
      a.collab.session.on('error', (e) => errors.push(e.message))
      await batch(b, () => {
        b.collab.session.push({ t: 'comment', cid: '0000000A', c: { id: 'other', text: 5 } }, null)
        b.collab.session.push({ t: 'image', key: 'k', bytes: 'none', ext: 'png' }, null)
        opInsert(b.ed, at(0, 0), 'Z')
      })
      await sleep(3)
      type((a.ed.input.lastSel = at(0, said(a.st.blocks)[0].length), a), '!')
      await settle([a, b])
      expect(errors.length).toBe(2)
      await same([a, b], ['Zabcdef!'], [])
    })
  })

  test('random: comments, styles, pictures and text of one while the other types a word', async () => {
    const seeds = Number(process.env.BUSY_SEEDS ?? 25)
    for (let seed = 1; seed <= seeds; seed++) {
      let s = seed * 7919
      // (each of Bob's characters is another one: which of two equal ones is new, a text does not tell)
      let made = 0
      const rand = (n: number) => Math.floor(((s = (s * 1103515245 + 12345) % 2147483648) / 2147483648) * n)
      await room(['abcdefgh', 'ijklmnop'], async (a, b) => {
        for (const c of [a, b]) (c.busy.ms = rand(6)), (c.wire.ms = 1 + rand(6))
        a.ed.input.lastSel = at(1, 3)
        for (const ch of 'WORDS12345') {
          type(a, ch)
          for (let k = rand(3); k > 0; k--) {
            const x = rand(6)
            const p = rand(2)
            const len = said(b.st.blocks)[p].length
            if (x < 2) void note(b, `000000A${rand(3)}`, rand(4) ? `n${rand(9)}` : null)
            else if (x === 2) {
              b.ed.input.lastSel = at(p, 0)
              void b.ed.applyCanon((['h1', 'h2', 'normal'] as const)[rand(3)])
            } else if (x === 3) void note(a, `000000B${rand(2)}`, `a${rand(9)}`)
            else if (x === 4 && p === 0) opEnter(b.ed, at(0, rand(len + 1)))
            else opInsert(b.ed, at(p, p ? 0 : rand(len + 1)), String.fromCharCode(0x4e00 + made++))
          }
          await sleep(rand(7))
        }
        await settle([a, b])
        const text = said(b.st.blocks)
        expect(said(a.st.blocks)).toEqual(text)
        expect([seed, text.join('').replace(/[\u4e00-\u9fff]/g, '')]).toEqual([seed, 'abcdefghijkWORDS12345lmnop'])
        const lists = await Promise.all([a, b].map(async (c) => JSON.stringify(((await c.client.call('comments.list')) as DocComment[]).sort((x, y) => (x.id < y.id ? -1 : 1)))))
        expect(lists[0]).toBe(lists[1])
        expect(await a.client.direct('collab.digest')).toBe(await b.client.direct('collab.digest'))
      })
    }
  }, 60_000)
})
