/** In a room, reading the notes is a read: no operation, nothing sent, and it answers while the room connects (#402) */
import { expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import type { Block } from '../src/core/docx/types'
import { CollabHub } from '../src/collab/hub'
import { registerHost } from '../src/collab/hosts'
import { startCollab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { headerFooters, noteStories, type Notes } from '../src/react/docx/walk'
import { docxToMarkdown, docxToText } from '../src/react/file/text'
import { placesDocx } from './docx-places-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function open(hub: CollabHub, name: string) {
  const client = await DocumentClient.open(await placesDocx(), { worker: false })
  const st: DocState = { blocks: [] as Block[], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  const editor = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor, st })
  const transport = new MemoryTransport(hub, () => 5)
  const sent: unknown[] = []
  const send = transport.send.bind(transport)
  transport.send = (m) => (sent.push(m), send(m))
  const collab = startCollab(client, { transport, room: 'd', user: { name } })
  return { client, st, editor, collab, transport, sent }
}
type Peer = Awaited<ReturnType<typeof open>>

/** what a download and the comments panel read */
async function reads(p: Peer) {
  const notes = (await p.client.call('docx.notes')) as Notes
  expect([...notes.foot.keys(), ...notes.end.keys()]).toEqual(['1', '1'])
  const around = { meta: null, notes }
  expect(docxToText(p.st.blocks, around)).toContain('[1] The FOOTNOTEWORD text.')
  expect(docxToMarkdown(p.st.blocks, undefined, { around })).toContain('[^e1]: The ENDNOTEWORD text.')
  const others = [...headerFooters(p.st.blocks, null), ...noteStories(notes)]
  return p.editor.commentPlaces(others).size
}

test('the notes are read while the room connects, live and offline: nothing is sent, no revision', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  expect(a.collab.status).not.toBe('live')
  const places = await reads(a)
  const b = await open(hub, 'Bob')
  for (let i = 0; i < 200 && (a.collab.status !== 'live' || b.collab.status !== 'live'); i++) await sleep(10)
  expect([a.collab.status, b.collab.status]).toEqual(['live', 'live'])
  await sleep(50)
  const rev = () => a.collab.session.rev
  const [was, count] = [rev(), a.sent.length]
  const errors: unknown[] = []
  b.collab.on('error', (e) => errors.push(e))
  expect(await reads(a)).toBe(places)
  await sleep(50)
  a.transport.drop()
  expect(await reads(a)).toBe(places)
  expect(rev()).toBe(was)
  expect(a.collab.pending).toBe(0)
  expect(a.sent.slice(count).filter((m) => JSON.stringify(m).includes('docx.notes'))).toEqual([])
  expect(errors).toEqual([])
  a.collab.close()
  b.collab.close()
  a.client.destroy()
  b.client.destroy()
})

test('a header thread resolved in a room is resolved for the others and in their saved file', async () => {
  const hub = new CollabHub()
  const a = await open(hub, 'Ann')
  const b = await open(hub, 'Bob')
  for (let i = 0; i < 200 && (a.collab.status !== 'live' || b.collab.status !== 'live'); i++) await sleep(10)
  const errors: unknown[] = []
  for (const p of [a, b]) p.collab.on('error', (e) => errors.push(e))
  const thread = async (p: Peer) => (await p.client.call('comments.list')).find((c) => c.text === 'On the header')!
  const was = await thread(a)
  await a.client.call('comments.set', was.id, { ...was, done: true })
  for (let i = 0; i < 200 && !(await thread(b)).done; i++) await sleep(10)
  expect((await thread(b)).done).toBe(true)
  const saved = await DocumentClient.open(await b.client.call('save'), { worker: false, name: 'a.docx' })
  await saved.call('docx.start')
  expect((await saved.call('comments.list')).find((c) => c.text === 'On the header')!.done).toBe(true)
  expect(errors).toEqual([])
  saved.destroy()
  for (const p of [a, b]) {
    p.collab.close()
    p.client.destroy()
  }
})
