/** a link whose relationship names a place in the workbook (`Target="#Other!A1"`) is one with that `location` (#646) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
const attr = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
/** the links of the first sheet, by cell: the place each names, or an address */
type Links = Record<string, string>
const BOOK: Links = { A1: '#Other!A1', A2: "#'Third sheet'!B2:C3", A3: '#Goal', A4: '#A5', A5: 'https://example.com/#Other!A1' }
/** the workbook with its links written as relationships (`rel`), or as openpyxl does with `location` */
const file = (rel: boolean, links: Links = BOOK, more: { el?: string; names?: string } = {}) => {
  const list = Object.entries(links)
  const outside = (to: string) => rel || !to.startsWith('#')
  return book({
    sheets: [
      {
        name: 'Index',
        rows: rows(list.map(([, to], i) => [`go ${i}`, to.length])),
        tail: `<hyperlinks>${list.map(([ref, to], i) => `<hyperlink ref="${ref}"${outside(to) ? ` r:id="rId${i + 1}"` : ` location="${attr(to.slice(1))}"`} tooltip="tip ${i}"${more.el ?? ''}/>`).join('')}</hyperlinks>`,
      },
      { name: 'Other', rows: rows([['target'], [2], [3]]) },
      { name: 'Third sheet', rows: rows([[1, 2], [3, 4]]) },
    ],
    names: more.names ?? '<definedName name="Goal">Other!$A$2</definedName>',
    parts: { 'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${PKG}">${list.flatMap(([, to], i) => (outside(to) ? [`<Relationship Id="rId${i + 1}" Type="${REL}/hyperlink" Target="${attr(to)}" TargetMode="External"/>`] : [])).join('')}</Relationships>` },
  })
}
const linksOf = async (o: Opened, n = 10, sheet = 0) => {
  const out: unknown[] = []
  for (let r = 0; r < n; r++) out.push(((await o.engine.call('xlsx.cell', [sheet, r, 0])) as { links?: unknown[] } | undefined)?.links?.[0])
  return out
}
const xmlOf = async (o: Opened) => (await o.save()).text('xl/worksheets/sheet1.xml')
const relsOf = async (o: Opened) => (await o.save()).text('xl/worksheets/_rels/sheet1.xml.rels').catch(() => '')
const element = (xml: string, ref: string) => new RegExp(`<hyperlink ref="${ref}"[^>]*>`).exec(xml)?.[0]
const op = (o: Opened, sheet: number, what: object) => o.engine.call('xlsx.sheetOp', [sheet, what as never])
const bookOp = (o: Opened, what: object) => o.engine.call('xlsx.bookOp', [what as never])
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])

test('it leads to the place: a cell of another sheet, of this one, a range, a defined name', async () => {
  const o = await openBook(await file(true))
  expect(await linksOf(o, 6)).toEqual([
    { from: 'file', location: 'Other!A1', goto: { sheet: 1, r: 0, c: 0 }, tooltip: 'tip 0' },
    { from: 'file', location: "'Third sheet'!B2:C3", goto: { sheet: 2, r: 1, c: 1 }, tooltip: 'tip 1' },
    { from: 'file', location: 'Goal', goto: { sheet: 1, r: 1, c: 0 }, tooltip: 'tip 2' },
    { from: 'file', location: 'A5', goto: { sheet: 0, r: 4, c: 0 }, tooltip: 'tip 3' },
    // (an address outside the file stays one, whatever follows it)
    { from: 'file', href: 'https://example.com/#Other!A1', tooltip: 'tip 4' },
    undefined,
  ])
})

describe('it follows every change as one with `location` does', () => {
  const acts: [string, (o: Opened) => Promise<unknown>][] = [
    ['the sheet renamed', (o) => bookOp(o, { op: 'rename', index: 1, name: "Bob's data" })],
    ['the sheet renamed twice', async (o) => (await bookOp(o, { op: 'rename', index: 1, name: 'X' }), await bookOp(o, { op: 'rename', index: 1, name: 'Last one' }))],
    ['its own sheet renamed', (o) => bookOp(o, { op: 'rename', index: 0, name: 'First' })],
    ['rows inserted there', (o) => op(o, 1, { op: 'insertRows', at: 0, n: 2 })],
    ['the row it names deleted', (o) => op(o, 1, { op: 'deleteRows', at: 0, n: 1 })],
    ['columns inserted there', (o) => op(o, 2, { op: 'insertCols', at: 0, n: 1 })],
    ['rows inserted above the link', (o) => op(o, 0, { op: 'insertRows', at: 0, n: 1 })],
    ['the row of the link deleted', (o) => op(o, 0, { op: 'deleteRows', at: 0, n: 1 })],
    ['the sheet deleted', (o) => bookOp(o, { op: 'delete', index: 1 })],
    ['the sheets in another order', (o) => bookOp(o, { op: 'move', from: 1, to: 0 })],
    ['its rows sorted', (o) => op(o, 0, { op: 'sort', range: { r0: 0, c0: 0, r1: 4, c1: 1 }, col: 1 })],
    ['the cell emptied', (o) => op(o, 0, { op: 'clear', range: { r0: 0, c0: 0, r1: 0, c1: 0 } })],
    ['filled down', (o) => op(o, 0, { op: 'fill', range: { r0: 0, c0: 0, r1: 2, c1: 0 }, dir: 'down' })],
    ['a value typed beside it', (o) => o.set(0, 'C1', 'x')],
    [
      'copied',
      async (o) => {
        const clip: any = await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 1, c1: 0 }, false])
        await op(o, 0, { op: 'paste', range: { r0: 7, c0: 0, r1: 8, c1: 0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 } })
      },
    ],
    [
      'the cell it names cut and pasted',
      async (o) => {
        const clip: any = await o.engine.call('xlsx.copy', [1, { r0: 0, c0: 0, r1: 0, c1: 0 }, true])
        await op(o, 2, { op: 'paste', range: { r0: 5, c0: 3, r1: 5, c1: 3 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
      },
    ],
  ]
  for (const [name, act] of acts)
    test(name, async () => {
      const [a, b] = [await openBook(await file(true)), await openBook(await file(false))]
      for (const o of [a, b]) for (const i of [1, 2]) await o.load(i)
      await act(a)
      await act(b)
      expect(await linksOf(a)).toEqual(await linksOf(b))
      // and read again from the file saved
      const [a2, b2] = [await openBook((await a.save()).blob), await openBook((await b.save()).blob)]
      expect(await linksOf(a2)).toEqual(await linksOf(b2))
      expect(await linksOf(a2)).toEqual(await linksOf(a))
    })
})

describe('saved', () => {
  test('renamed, moved and deleted places are in the file, which keeps no old address', async () => {
    const o = await openBook(await file(true))
    await bookOp(o, { op: 'rename', index: 1, name: 'Data' })
    await op(o, 1, { op: 'insertRows', at: 0, n: 2 })
    let xml = await xmlOf(o)
    expect(element(xml, 'A1')).toBe('<hyperlink ref="A1" location="Data!A3" tooltip="tip 0"/>')
    expect(element(xml, 'A2')).toContain(`location="'Third sheet'!B2:C3"`)
    // (the address outside the file is named as before)
    expect(element(xml, 'A5')).toBe('<hyperlink ref="A5" r:id="rId5" tooltip="tip 4"/>')
    const rels = await relsOf(o)
    expect(rels).not.toContain('Target="#')
    expect(rels).toContain('Target="https://example.com/#Other!A1"')
    await bookOp(o, { op: 'delete', index: 1 })
    xml = await xmlOf(o)
    expect(element(xml, 'A1')).toBeUndefined()
    expect(element(xml, 'A2')).toBeDefined()
  })

  test('a sheet whose links did not change keeps them as the file has them, also once the change is taken back', async () => {
    const o = await openBook(await file(true))
    const was = [element(await xmlOf(o), 'A1'), await relsOf(o)]
    expect(was[0]).toBe('<hyperlink ref="A1" r:id="rId1" tooltip="tip 0"/>')
    await o.set(0, 'C1', 'x')
    expect([element(await xmlOf(o), 'A1'), await relsOf(o)]).toEqual(was)
    await op(o, 1, { op: 'insertRows', at: 0, n: 2 })
    expect(element(await xmlOf(o), 'A1')).toContain('location="Other!A3"')
    await undo(o)
    expect([element(await xmlOf(o), 'A1'), await relsOf(o)]).toEqual(was)
    expect((await linksOf(o, 1))[0]).toMatchObject({ location: 'Other!A1' })
  })

  test('a link typed over, and Undo', async () => {
    const o = await openBook(await file(true))
    await op(o, 0, { op: 'clear', range: { r0: 0, c0: 0, r1: 0, c1: 0 } })
    expect(element(await xmlOf(o), 'A1')).toBeUndefined()
    expect(await relsOf(o)).not.toContain('#Other!A1" TargetMode="External"/><Relationship Id="rId2"')
    await undo(o)
    expect((await linksOf(o, 1))[0]).toMatchObject({ location: 'Other!A1', goto: { sheet: 1, r: 0, c: 0 } })
    await o.engine.call('xlsx.redo', [])
    expect((await linksOf(o, 1))[0]).toBeUndefined()
  })
})

test('a duplicated sheet has the links, and they follow there too', async () => {
  const o = await openBook(await file(true))
  await bookOp(o, { op: 'duplicate', index: 0 })
  await o.load(1)
  expect(await linksOf(o, 5, 1)).toEqual((await linksOf(o, 5)).map((l: any) => (l.location === 'A5' ? { ...l, goto: { ...l.goto, sheet: 1 } } : l)))
  await bookOp(o, { op: 'rename', index: 2, name: 'Data' })
  expect((await linksOf(o, 1, 1))[0]).toMatchObject({ location: 'Data!A1', goto: { sheet: 2, r: 0, c: 0 } })
  const again = await openBook((await o.save()).blob)
  await again.load(1)
  expect((await linksOf(again, 1, 1))[0]).toMatchObject({ location: 'Data!A1' })
})

test('on a sheet that was not opened yet when the place changes', async () => {
  const o = await openBook(
    await book({
      sheets: [{ name: 'Other', rows: rows([[1]]) }, { name: 'Index', rows: rows([['go']]), tail: '<hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>' }],
      parts: { 'xl/worksheets/_rels/sheet2.xml.rels': `<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="#Other!A1" TargetMode="External"/></Relationships>` },
    }),
  )
  await bookOp(o, { op: 'rename', index: 0, name: 'Data' })
  await op(o, 0, { op: 'insertRows', at: 0, n: 2 })
  const again = await openBook((await o.save()).blob)
  for (const x of [o, again]) {
    await x.load(1)
    expect((await linksOf(x, 1, 1))[0]).toMatchObject({ location: 'Data!A3', goto: { sheet: 0, r: 2, c: 0 } })
  }
})

test('what a file may write as such a target', async () => {
  const o = await openBook(
    await file(true, {
      A1: "#'Third%20sheet'!A1",
      A2: '#Missing!A1',
      A3: '#section 2 & "more"',
      A4: '#',
      A5: ' #Other!A1 ',
      A6: '#100% sure',
      A7: 'other.xlsx#Other!A1',
    }),
  )
  const found = (await linksOf(o, 7)) as any[]
  expect(found.map((l) => l.location ?? `href ${l.href}`)).toEqual(["'Third sheet'!A1", 'Missing!A1', 'section 2 & "more"', 'href #', 'Other!A1', '100% sure', 'href other.xlsx#Other!A1'])
  expect(found.map((l) => l.goto?.sheet)).toEqual([2, undefined, undefined, undefined, 1, undefined, undefined])
  // (written with the others when a place changes: the file reads the same)
  await bookOp(o, { op: 'rename', index: 1, name: 'Data' })
  const again = (await linksOf(await openBook((await o.save()).blob), 7)) as any[]
  expect(again.map((l) => l.location ?? `href ${l.href}`)).toEqual(["'Third sheet'!A1", 'Missing!A1', 'section 2 & "more"', 'href #', 'Data!A1', '100% sure', 'href other.xlsx#Other!A1'])
})

test('a place said beside such a target is the one it goes to; other attributes stay', async () => {
  const o = await openBook(await file(true, { A1: '#Other!A1' }, { el: ' location="Other!A3" display="go &amp; see"' }))
  expect((await linksOf(o, 1))[0]).toMatchObject({ location: 'Other!A3', goto: { sheet: 1, r: 2, c: 0 } })
  await bookOp(o, { op: 'rename', index: 1, name: 'Data' })
  expect(element(await xmlOf(o), 'A1')).toBe('<hyperlink ref="A1" tooltip="tip 0" location="Data!A3" display="go &amp; see"/>')
})

test('in the PDF it leads to the page of the place', async () => {
  const pdf = async (rel: boolean) => {
    const o = await openBook(await file(rel))
    const out = (await o.engine.call('pdf', [{}])) as Blob
    return new TextDecoder('latin1').decode(new Uint8Array(await out.arrayBuffer())).match(/\/Subtype\/Link/g)?.length
  }
  expect(await pdf(false)).toBeGreaterThan(1)
  expect(await pdf(true)).toBe(await pdf(false))
})

test('in a room: one renames the sheet, the other one saves the link with the new name', async () => {
  const src = await file(true)
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(src, { worker: false })
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  const settled = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
  }
  await settled()
  await a.client.call('xlsx.bookOp', { op: 'rename', index: 1, name: 'Data' })
  await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
  await settled()
  const links = await Promise.all([a, b].map(async (x) => (await x.client.call('xlsx.cell', 0, 1, 0))?.links))
  expect(links[0]).toEqual([{ from: 'file', location: 'Data!A1', goto: { sheet: 1, r: 0, c: 0 }, tooltip: 'tip 0' }])
  expect(links[1]).toEqual(links[0])
  for (const x of [a, b]) {
    x.collab.close()
    x.client.destroy()
  }
})
