import { afterEach, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { opInsert } from '../src/react/edit/input'
import { bareDocx } from './docx-builder'
import { bandBody as body, bandStyle as style, caret, load, looks, tableAt, textOf } from './docx-table-harness'

const open: { collab: { close(): void }; client: DocumentClient }[] = []
afterEach(() => open.splice(0).forEach((x) => (x.collab.close(), x.client.destroy())))

test('a collaborator types in the table while the answer to a command is on its way', async () => {
  const hub = new CollabHub()
  const src = await bareDocx(body, { styles: style })
  const copies: (Awaited<ReturnType<typeof load>> & { collab: ReturnType<typeof startCollab> })[] = []
  for (const name of ['Ann', 'Bob']) {
    const x = await load(src)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
    const c = { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    open.push(c)
    copies.push(c)
  }
  const [a, b] = copies
  const turn = () => new Promise<void>((r) => setTimeout(r, 1))
  const quiet = async () => {
    for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
      await turn()
      if (i > 20 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
  }
  await quiet()
  a.ed.input.lastSel = caret('0.3.0.0')
  a.ed.tableOp('rowBelow')
  await quiet()
  // Ann's answers are held back until Bob's letter arrived
  const call = a.client.call.bind(a.client) as (...x: unknown[]) => Promise<unknown>
  let release!: () => void
  const gate = new Promise<void>((r) => (release = r))
  ;(a.client as { call: unknown }).call = (method: string, ...x: unknown[]) => {
    const answer = call(method, ...x)
    return method === 'docx.table' || method === 'docx.edit' ? gate.then(() => answer) : answer
  }
  a.ed.input.lastSel = caret('0.0.0.0')
  a.ed.tableOp('delRow')
  opInsert(b.ed, caret('0.2.0.0'), 'x')
  const typed = () => textOf(tableAt(a.blocks).rows[1].cells[0].blocks[0]).includes('x')
  for (let i = 0; i < 500 && !typed(); i++) await turn()
  expect(typed()).toBe(true)
  release()
  await quiet()
  for (const c of copies) {
    const saved = await c.reopen()
    expect(looks(tableAt(c.blocks))).toEqual(looks(tableAt(saved.blocks)))
    saved.close()
  }
  expect(looks(tableAt(a.blocks))).toEqual(looks(tableAt(b.blocks)))
})
