/**
 * A field that a page break of somebody else cuts: two changes put together can leave its start before the break and its
 * end after it. Such a paragraph cannot be edited, but what each did in it at the same time is still made, taken back
 * and put again on every copy.
 */
import { expect, test } from 'bun:test'
import { CollabHub, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import type { Block, Inline } from '../src/core/docx/types'
import { opEnter, opInsert } from '../src/react/edit/input'
import { Wire } from './collab-fuzz-lib'
import { bareDocx, para } from './docx-builder'
import { load } from './docx-table-harness'

const run = (x: string) => `<w:r><w:t>${x}</w:t></w:r>`
const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
/** a cross-reference that shows `x`: four characters more than it (its start, its instruction, what parts the two, its end) */
const ref = (x: string) => `${char('begin')}<w:r><w:instrText xml:space="preserve"> REF x </w:instrText></w:r>${char('separate')}${run(x)}${char('end')}`

type Peer = Awaited<ReturnType<typeof load>> & { wire: Wire; collab: ReturnType<typeof startCollab> }

async function room(body: string) {
  const file = await bareDocx(body)
  const hub = new CollabHub()
  const peers: Peer[] = []
  const quiet = async () => {
    for (let i = 0; i < 400; i++) {
      await new Promise<void>((r) => setImmediate(r))
      if (i > 4 && peers.every((p) => !p.ed.busy)) return
    }
  }
  /** until all of `who` know what all of them did */
  const drain = async (who = peers) => {
    for (let idle = 0, i = 0; idle < 6; i++) {
      if (i > 2000) throw new Error('did not settle')
      let moved = false
      for (const p of who) {
        if (!p.wire.connected) (p.wire.connect(), (moved = true))
        while (p.wire.up.length) moved = p.wire.deliverUp() || moved
        while (p.wire.down.length) moved = p.wire.deliverDown() || moved
      }
      await quiet()
      idle = moved || who.some((p) => p.collab.pending || p.collab.status !== 'live') ? 0 : idle + 1
    }
  }
  for (const name of ['Ann', 'Bob']) {
    const x = await load(file)
    x.ed.author = () => name
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    const wire = new Wire(hub)
    peers.push({ ...x, wire, collab: startCollab(x.client, { transport: wire, room: 'd', user: { name } }) })
    await drain()
  }
  for (const p of peers) p.ed.setTracking(true)
  const at = (a: [string, number], f = a) => ({ a: { pa: a[0], o: a[1] }, f: { pa: f[0], o: f[1] } })
  const page = (p: Peer, pa: string, o: number) => {
    p.ed.input.lastSel = at([pa, o])
    p.ed.insertPageBreak()
  }
  const close = () => peers.forEach((p) => (p.collab.close(), p.client.destroy()))
  return { ann: peers[0], bob: peers[1], quiet, drain, at, page, close }
}
/** each paragraph: its text with who changed it, its mark, a page break before it; `*` for each part of a field that is no text */
const shown = (p: Peer) =>
  p.st.blocks.flatMap((b: Block) =>
    b.t === 'p' ? [(b.pb ? '--- ' : '') + b.runs.map((r: Inline) => (r.t === 'text' ? r.text : '*') + (r.tc ? `{${r.tc.k} ${r.tc.author}}` : '')).join('') + (b.end ? ` ¶{${b.end.k} ${b.end.author}}` : '')] : [],
  )
const cut = (p: Peer) => p.st.blocks.some((b: Block) => b.t === 'p' && b.ro)

/** Ann's Enter over three fields, undone, while Bob's page breaks go in between them; what Bob did is in the room first */
async function undone() {
  const r = await room(para('') + `<w:p>${ref('cc')}${ref('aa')}${ref('pp')}</w:p>`)
  const { ann, bob, quiet, at, page } = r
  opInsert(ann.ed, at(['1', 4]), 'x')
  await quiet()
  page(bob, '1', 12)
  await quiet()
  ann.wire.drop()
  ann.wire.connect()
  opEnter(ann.ed, at(['0', 0], ['1', 19]))
  await quiet()
  page(bob, '0', 0)
  await quiet()
  while (bob.wire.up.length) bob.wire.deliverUp()
  ann.ed.undo()
  await quiet()
  return r
}
const same = async (a: Peer, b: Peer) => {
  expect([cut(a), cut(b)]).toEqual([true, true])
  expect(shown(a)).toEqual(shown(b))
  expect(await a.client.direct('collab.digest')).toBe((await b.client.direct('collab.digest'))!)
}

test('a change taken back and put again, whose paragraph was cut so: both show the same', async () => {
  const { ann, bob, quiet, drain, at, page, close } = await room(para('') + `<w:p>${ref('cc')}${ref('aa')}${ref('pp')}</w:p>`)
  // Ann puts a paragraph mark in the last field, and another over the fields before it, which she takes back; Bob's
  // stands between the two
  opEnter(ann.ed, at(['1', 11], ['1', 13]))
  await quiet()
  ann.wire.drop()
  ann.wire.connect()
  opEnter(bob.ed, at(['1', 6], ['1', 17]))
  await quiet()
  page(bob, '0', 0)
  await quiet()
  opEnter(ann.ed, at(['0', 0], ['2', 2]))
  await quiet()
  ann.ed.undo()
  await drain()
  await same(ann, bob)
  expect(shown(ann)).toEqual(['', '---  ¶{ins Bob}', '', '***cc****aa{del Bob} ¶{ins Ann}', '*', '***pp*'])
  close()
})

test('what was typed in it without a connection comes to the one who has it cut already', async () => {
  const { ann, bob, quiet, drain, at, close } = await undone()
  await drain([bob])
  bob.wire.drop()
  opInsert(bob.ed, at(['3', 0]), 'new ')
  await quiet()
  await drain([ann])
  expect(cut(ann)).toBe(true)
  await drain()
  await same(ann, bob)
  expect(shown(ann)[3]).toBe('new {ins Bob}***cx{ins Ann}c****aa****')
  close()
})
