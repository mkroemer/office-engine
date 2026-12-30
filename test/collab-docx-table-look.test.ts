import { afterEach, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { bareDocx, para } from './docx-builder'
import { caret, load, looks, tableAt } from './docx-table-harness'

const open: { collab: { close(): void }; client: DocumentClient }[] = []
afterEach(() => open.splice(0).forEach((x) => (x.collab.close(), x.client.destroy())))

const style = `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblPr/><w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="0000FF"/></w:tcPr></w:tblStylePr><w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/></w:tcPr></w:tblStylePr></w:style>`
const body = `<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1" w:noHBand="0" w:noVBand="1" w:firstColumn="0" w:lastRow="0" w:lastColumn="0"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/></w:tblGrid>${['Month', 'r1', 'r2'].map((t) => `<w:tr><w:tc><w:tcPr/>${para(t)}</w:tc></w:tr>`).join('')}</w:tbl>${para('z')}`

test('two copies of a room show the same looks after commands and their undo, and as the file does', async () => {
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
  const shows = async () => {
    for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
      await new Promise<void>((r) => setImmediate(r))
      if (i > 20 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
    const now = looks(tableAt(a.blocks))
    expect(looks(tableAt(b.blocks))).toEqual(now)
    for (const c of copies) {
      const saved = await c.reopen()
      expect(looks(tableAt(saved.blocks))).toEqual(now)
      saved.close()
    }
    return now
  }
  const start = await shows()
  a.ed.input.lastSel = caret('0.0.0.0')
  a.ed.tableOp('rowAbove')
  await shows()
  a.ed.undo()
  expect(await shows()).toEqual(start)
  a.ed.redo()
  await shows()
  b.ed.input.lastSel = caret('0.2.0.0')
  b.ed.tableOp('delRow')
  await shows()
  b.ed.input.lastSel = caret('0.0.0.0')
  b.ed.tableOp('delRow')
  expect(await shows()).toHaveLength(2)
  // at once: each copy on the table the other has not changed yet
  a.ed.input.lastSel = caret('0.0.0.0')
  a.ed.tableOp('rowBelow')
  b.ed.input.lastSel = caret('0.1.0.0')
  b.ed.tableOp('rowBelow')
  await shows()
  b.ed.input.lastSel = caret('1')
  b.ed.insertTable(2, 2)
  await shows()
})
