/** undo of a row or column someone else has typed in since (#516) */
import { afterEach, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { bareDocx, para, table } from './docx-builder'

const open: { collab: { close(): void }; client: DocumentClient }[] = []
afterEach(() => open.splice(0).forEach((x) => (x.collab.close(), x.client.destroy())))

const cellsOf = (blocks: any[]): string =>
  blocks.map((b) => (b.t === 'p' ? b.runs.map((r: any) => r.text ?? '').join('') : b.rows.map((r: any) => r.cells.map((c: any) => c.blocks.map((x: any) => cellsOf([x])).join('¶')).join(',')).join(' / '))).join(' | ')

async function two() {
  const hub = new CollabHub()
  const src = await bareDocx(para('a') + table([['t', 'u']]) + para('z'))
  const load = async (blob: Blob) => {
    const client = await DocumentClient.open(blob, { worker: false })
    const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (b) => st.blocks.push(...(b as any[])))
    await client.call('docx.start')
    return { client, st, ed: new DocxEditor(client, st, () => {}) }
  }
  const copies: (Awaited<ReturnType<typeof load>> & { collab: ReturnType<typeof startCollab> })[] = []
  for (const name of ['Ann', 'Bob']) {
    const x = await load(src)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
    const c = { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    open.push(c)
    copies.push(c)
  }
  /** the document once both have everything: the same for both, and in the file */
  const shows = async () => {
    for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
      await new Promise<void>((r) => setImmediate(r))
      if (i > 20 && copies.every((c) => !c.collab.pending && c.collab.status === 'live') && copies[0].collab.session.rev === copies[1].collab.session.rev) break
    }
    const now = cellsOf(copies[0].st.blocks)
    expect(cellsOf(copies[1].st.blocks)).toBe(now)
    for (const c of copies) {
      const saved = await load((await c.client.call('save')) as Blob)
      expect(cellsOf(saved.st.blocks)).toBe(now)
      saved.client.destroy()
    }
    return now
  }
  await shows()
  return { a: copies[0].ed, b: copies[1].ed, shows }
}
const caret = (pa: string, o = 0) => ({ a: { pa, o }, f: { pa, o } })
const type = (ed: DocxEditor, pa: string, text: string) => opInsert(ed, caret(pa), text)
const tableOp = (ed: DocxEditor, pa: string, kind: Parameters<DocxEditor['tableOp']>[0]) => {
  ed.input.lastSel = caret(pa)
  ed.tableOp(kind)
}

// name, what Ann does, what Bob does then, the table before Ann's undo and after it
const cases: [string, (ann: DocxEditor) => void, (bob: DocxEditor) => void, string, string][] = [
  ['a row someone typed in stays', (ed) => tableOp(ed, '1.0.0.0', 'rowBelow'), (ed) => type(ed, '1.1.0.0', 'Y'), 't,u / Y,', 't,u / Y,'],
  [
    'a row stays with the one someone added below it',
    (ed) => tableOp(ed, '1.0.0.0', 'rowBelow'),
    (ed) => {
      tableOp(ed, '1.1.0.0', 'rowBelow')
      type(ed, '1.2.0.0', 'Y')
    },
    't,u / , / Y,',
    't,u / , / Y,',
  ],
  ['a column someone typed in stays', (ed) => tableOp(ed, '1.0.0.0', 'colRight'), (ed) => type(ed, '1.0.1.0', 'Y'), 't,Y,u', 't,Y,u'],
  ['a row goes, what someone typed in another one stays', (ed) => tableOp(ed, '1.0.0.0', 'rowBelow'), (ed) => type(ed, '1.0.0.0', 'Y'), 'Yt,u / ,', 'Yt,u'],
  ['a column goes, what someone typed in another one stays', (ed) => tableOp(ed, '1.0.0.0', 'colRight'), (ed) => type(ed, '1.0.0.0', 'Y'), 'Yt,,u', 'Yt,u'],
  ['a row goes, a paragraph someone added in another one stays', (ed) => tableOp(ed, '1.0.0.0', 'rowBelow'), (ed) => opEnter(ed, caret('1.0.0.0', 1)), 't¶,u / ,', 't¶,u'],
  ['a row goes when someone changed the text around the table', (ed) => tableOp(ed, '1.0.0.0', 'rowBelow'), (ed) => type(ed, '2', 'Y'), 't,u / ,', 't,u'],
]
for (const [name, ann, bob, before, after] of cases)
  test(`undo of a change of a table: ${name}`, async () => {
    const { a, b, shows } = await two()
    ann(a)
    await shows()
    bob(b)
    expect((await shows()).split(' | ')[1]).toBe(before)
    a.undo()
    expect((await shows()).split(' | ')[1]).toBe(after)
  })

test('redo of a deleted row: it stays when someone typed in it since', async () => {
  const { a, b, shows } = await two()
  tableOp(a, '1.0.0.0', 'rowBelow')
  await shows()
  tableOp(a, '1.0.0.0', 'delRow')
  await shows()
  a.undo()
  expect(await shows()).toBe('a | t,u / , | z')
  type(b, '1.0.0.0', 'Y')
  await shows()
  a.redo()
  expect(await shows()).toBe('a | Yt,u / , | z')
})

test('undo of an added row someone typed in: it goes once they took that back', async () => {
  const { a, b, shows } = await two()
  tableOp(a, '1.0.0.0', 'rowBelow')
  await shows()
  type(b, '1.1.0.0', 'Y')
  await shows()
  b.undo()
  await shows()
  a.undo()
  expect(await shows()).toBe('a | t,u | z')
})

test('redo of a deleted row: it stays when someone described the picture in it since', async () => {
  const { a, b, shows } = await two()
  tableOp(a, '1.0.0.0', 'rowBelow')
  const { rid, path } = await (a as any).client.call('docx.image', new ArrayBuffer(8), 'png')
  opInsertRuns(a, caret('1.1.0.0'), [[{ t: 'img', target: path, w: 9, h: 9, rid }]] as any, { label: 'image' })
  await shows()
  tableOp(a, '1.1.0.0', 'delRow')
  await shows()
  a.undo()
  await shows()
  b.input.lastSel = { a: { pa: '1.1.0.0', o: 0 }, f: { pa: '1.1.0.0', o: 1 } }
  b.setAltText('a map')
  await shows()
  a.redo()
  await shows()
  expect(((a as any).st.blocks[1].rows[1]?.cells[0].blocks[0].runs[0] as any)?.alt).toBe('a map')
})
