import { afterEach, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import type { Block } from '../src/core/docx/types'
import { bareDocx, para } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'

const open: { collab: { close(): void }; client: DocumentClient }[] = []
afterEach(() => open.splice(0).forEach((x) => (x.collab.close(), x.client.destroy())))

const tbl = (...texts: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${texts.map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid><w:tr>${texts.map((t) => `<w:tc><w:tcPr/>${para(t)}</w:tc>`).join('')}</w:tr></w:tbl>`
const shape = (blocks: Block[]) =>
  blocks.filter((b) => b.t !== 'sect').map((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.map((c) => c.blocks.map(textOf).join('/'))) : textOf(b)))

async function room(body: string) {
  const hub = new CollabHub()
  const src = await bareDocx(body)
  const copies: (Awaited<ReturnType<typeof load>> & { collab: ReturnType<typeof startCollab> })[] = []
  for (const name of ['Ann', 'Bob']) {
    const x = await load(src)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
    const c = { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    open.push(c)
    copies.push(c)
  }
  const [a, b] = copies
  /** what both copies show, after checking that each saves it */
  const shows = async () => {
    for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
      await new Promise<void>((r) => setImmediate(r))
      if (i > 20 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
    const now = shape(a.blocks)
    expect(shape(b.blocks)).toEqual(now)
    for (const c of copies) {
      const saved = await c.reopen()
      expect(shape(saved.blocks)).toEqual(now)
      saved.close()
    }
    return now
  }
  await shows()
  return { a, b, shows }
}

/** Ctrl/Cmd+A, as the page holds it */
const selectAll = (c: { ed: any }) => {
  const sel = c.ed.all()
  Object.assign(c.ed.input, { lastSel: sel, whole: sel })
  return sel
}

for (const [name, body] of [
  ['a letter', tbl('Left', 'Right') + para('one') + para('two') + tbl('Sign') + '<w:p/>'],
  ['a form', para('one') + tbl('a') + para('two') + tbl('b')],
  ['a table alone', tbl('a', 'b')],
] as const) {
  test(`all of ${name} deleted, and typed over, in a room`, async () => {
    const { a, b, shows } = await room(body)
    const start = await shows()
    a.ed.format({ b: true }, { b: true })
    selectAll(a)
    a.ed.format({ b: true }, { b: true })
    await shows()
    a.ed.undo()
    await shows()
    opDelete(a.ed, selectAll(a))
    expect(await shows()).toEqual([''])
    a.ed.undo()
    expect(await shows()).toEqual(start)
    opInsert(b.ed, selectAll(b), 'New')
    expect(await shows()).toEqual(['New'])
  })
}

test('a table into an empty paragraph, the paragraph before a table, in a room', async () => {
  const { a, b, shows } = await room(para('a') + '<w:p/>' + para('b'))
  b.ed.input.lastSel = caret('1')
  b.ed.insertTable(1, 1)
  expect(await shows()).toEqual(['a', [''], '', 'b'])
  b.ed.undo()
  expect(await shows()).toEqual(['a', '', 'b'])
  b.ed.redo()
  await shows()
  opDelete(a.ed, { a: { pa: '0', o: 0 }, f: { pa: '0', o: 1 } })
  expect(await shows()).toEqual(['', [''], '', 'b'])
  opDeleteForward(a.ed, caret('0'))
  expect(await shows()).toEqual([[''], '', 'b'])
  opEnter(b.ed, caret('0.0.0.0'))
  expect(await shows()).toEqual(['', [''], '', 'b'])
  b.ed.undo()
  expect(await shows()).toEqual([[''], '', 'b'])
})
