/**
 * Accept all / Reject all in a room while someone else sets a comment whose text it decides: a comment is set whole, its
 * text too, yet all copies and the saved files must say the same, whichever arrived first.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { compact } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { DocxCollab } from '../src/collab/docx'
import type { Snapshot } from '../src/collab/protocol'
import type { DocComment } from '../src/core/comments'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, wordPart } from './docx-builder'
import { closeAll, join, load, room, settle, type Copy } from './docx-copies'

afterEach(closeAll)

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const by = (id: number) => `w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z"`
/** a comment that reads `new`, and `old` with its changes rejected */
const file = () =>
  bareDocx(`<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Body</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`, {
    files: { 'word/comments.xml': wordPart('comments', `<w:comment w:id="0" w:author="Ann"><w:p><w:ins ${by(1)}><w:r><w:t>new</w:t></w:r></w:ins><w:del ${by(2)}><w:r><w:delText>old</w:delText></w:r></w:del></w:p></w:comment>`) },
    rels: `<Relationship Id="rC" Type="${REL}/comments" Target="comments.xml"/>`,
    types: '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
  })

const list = async (c: Copy) => (await c.client.call('comments.list')) as DocComment[]
const root = async (c: Copy) => (await list(c)).find((x) => !x.parent)
const put = (c: Copy, id: string, value: DocComment | null) => c.client.call('comments.set', id, value)
const REPLY = '1A2B3C4D'
const reply = (of: DocComment, id: string, text: string): DocComment => ({ id, parent: of.id, text, author: { name: 'Ben' }, time: '2026-01-01T00:00:00Z' })

/** what one does with the comment; answers how that is taken back, from the comment as it is by then */
const ACTS: Record<string, (c: Copy) => Promise<() => Promise<unknown>>> = {
  resolve: async (c) => {
    const x = (await root(c))!
    await put(c, x.id, { ...x, done: true })
    return async () => put(c, x.id, { ...(await root(c))!, done: false })
  },
  reply: async (c) => {
    const x = (await root(c))!
    await put(c, REPLY, reply(x, REPLY, 'yes'))
    return () => put(c, REPLY, null)
  },
  edit: async (c) => {
    const x = (await root(c))!
    await put(c, x.id, { ...x, text: 'typed' })
    return () => put(c, x.id, x)
  },
  delete: async (c) => {
    const x = (await root(c))!
    await put(c, x.id, null)
    return () => put(c, x.id, x)
  },
}

/** all copies, and one who joins now, have the same comments, in the list and in the saved file; answers the list */
async function same(copies: Copy[], late: () => Promise<Copy>) {
  await settle(...copies)
  const all = [...copies, await late()]
  await settle(...all)
  const seen = await Promise.all(
    all.map(async (c) => {
      const zip = await ZipArchive.open(new BlobSource(await c.client.call('save')))
      return {
        digest: await (c.client as unknown as { direct(m: string): Promise<string> }).direct('collab.digest'),
        xml: (await zip.text('word/comments.xml')) ?? '',
        said: (await list(c)).map((x) => `${x.parent ? '> ' : ''}${x.text}${x.done ? ' done' : ''}`).sort(),
      }
    }),
  )
  for (const x of seen.slice(1)) expect(x).toEqual(seen[0]!)
  const { said, xml } = seen[0]!
  return { said, xml }
}

/** who is cut off while both act, and who is heard first when neither is */
const ORDERS = ['the decision first', 'the comment first', 'the one who decides offline', 'the one who comments offline'] as const

describe('a decision over the file while a comment of it is set', () => {
  for (const accept of [false, true])
    for (const act of Object.keys(ACTS))
      for (const order of ORDERS)
        for (const undone of ['nothing', 'the decision', 'the comment'])
          test(`${accept ? 'Accept' : 'Reject'} all, ${act}, ${order}, then ${undone} undone`, async () => {
            const { copies, atOnce, late } = await room(await file())
            const [a, b] = copies as [Copy, Copy]
            let back!: () => Promise<unknown>
            let done!: Promise<unknown>
            let done2!: Promise<unknown>
            const decide = () => void (done = a.ed.reviewAll(accept))
            const comment = () => void (done2 = ACTS[act]!(b).then((f) => (back = f)))
            if (order === 'the decision first') await atOnce([a, decide], [b, comment])
            else if (order === 'the comment first') await atOnce([b, comment], [a, decide])
            else {
              const [off, on] = order === 'the one who decides offline' ? [a, b] : [b, a]
              off.transport.close()
              ;(off === a ? decide : comment)()
              ;(on === a ? decide : comment)()
              await Promise.all([done, done2])
              await settle(on)
              off.transport.connect()
            }
            await Promise.all([done, done2])
            await same(copies, late)
            if (undone === 'the decision') a.ed.undo()
            if (undone === 'the comment') await back()
            const { said, xml } = await same(copies, late)
            const text = accept || undone === 'the decision' ? 'new' : 'old'
            const own = undone === 'the comment'
            const want = {
              resolve: [own ? text : `${text} done`],
              reply: own ? [text] : ['> yes', text],
              // (typed back, or put back after it was deleted, it has the text that is given)
              edit: [own ? 'new' : 'typed'],
              delete: own ? ['new'] : [],
            }[act]!
            expect(said).toEqual(want.sort())
            // (a comment nobody rewrote is written as the file has it, with its changes as long as they are not decided)
            if (act === 'resolve' || act === 'reply') expect(xml.includes('<w:ins ')).toBe(undone === 'the decision')
          }, 30_000)
})

describe('the text a comment op gives', () => {
  test('an edit back to the text before Reject all is kept', async () => {
    const { copies, late } = await room(await file())
    const [a, b] = copies as [Copy, Copy]
    await a.ed.reviewAll(false)
    await settle(a, b)
    const x = (await root(b))!
    expect(x.text).toBe('old')
    await put(b, x.id, { ...x, text: 'new' })
    expect((await same(copies, late)).said).toEqual(['new'])
  })

  test('and without a room', async () => {
    const d = await load(await file())
    await d.ed.reviewAll(false)
    const x = (await d.client.call('comments.list'))[0]!
    await d.client.call('comments.set', x.id, { ...x, text: 'new' })
    expect((await d.client.call('comments.list'))[0]!.text).toBe('new')
  })

  for (const first of ['Ann', 'Bob'])
    test(`Ann edits while Bob resolves, ${first} first: the edit stays`, async () => {
      const { copies, atOnce, late } = await room(await file())
      const [a, b] = copies as [Copy, Copy]
      const edit: [Copy, () => void] = [a, () => void ACTS.edit!(a)]
      const resolve: [Copy, () => void] = [b, () => void ACTS.resolve!(b)]
      await atOnce(...(first === 'Ann' ? [edit, resolve] : [resolve, edit]))
      // (a comment op sets the whole comment: an edit that arrives last has not resolved it)
      expect((await same(copies, late)).said).toEqual([first === 'Ann' ? 'typed done' : 'typed'])
    })

  test('one who was offline resolves; a copy from a snapshot made after Reject all has the same', async () => {
    const src = await file()
    const { hub, copies, late } = await room(src)
    const [a, b] = copies as [Copy, Copy]
    b.transport.close()
    await ACTS.resolve!(b)
    await a.ed.reviewAll(false)
    await settle(a)
    const taken = await DocumentClient.open(src, { worker: false })
    hub.snapshot('d', decode<Snapshot>(encode(await compact(taken, { batches: hub.rooms.get('d')!.log }))))
    taken.destroy()
    const from = await join(hub, 'D', src)
    await settle(a, from)
    b.transport.connect()
    await settle(a, b, from)
    expect((await same([a, b, from], late)).said).toEqual(['old done'])
  })

  for (const first of ['the deletion', 'the resolving'])
    test(`one deletes while another resolves, ${first} first: it stays deleted`, async () => {
      const { copies, atOnce, late } = await room(await file())
      const [a, b] = copies as [Copy, Copy]
      const remove: [Copy, () => void] = [a, () => void ACTS.delete!(a)]
      const resolve: [Copy, () => void] = [b, () => void ACTS.resolve!(b)]
      await atOnce(...(first === 'the deletion' ? [remove, resolve] : [resolve, remove]))
      expect((await same(copies, late)).said).toEqual([])
    })

  test('an op that says it keeps the text by anything but `true` is refused', async () => {
    const d = await load(await file())
    const x = (await d.client.call('comments.list'))[0]!
    const adapter = new DocxCollab(d.client)
    await expect(Promise.resolve(adapter.apply({ t: 'comment', cid: x.id, c: x, kept: 1 as unknown as true }, 'remote'))).rejects.toThrow('Invalid comment')
    adapter.dispose()
  })
})
