/** rich text stored in the cell itself (`<is><r>…`) shows as the same text among the shared strings does (#849) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { TextRun } from '../src/core/xlsx/types'
import { at, book, openBook, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** what openpyxl writes: spaces kept by `xml:space`, the font of a part after its properties */
const RICH = '<r><t xml:space="preserve">Total </t></r><r><rPr><b val="1"/><color rgb="FFFF0000"/></rPr><t>overdue</t></r><r><t xml:space="preserve"> items</t></r>'
/** the content of `<is>` / `<si>`: every form a text of a file may have */
const TEXTS = [
  RICH,
  '<t>plain</t>',
  // (one font of its own, for all of it; none for any)
  '<r><rPr><i/></rPr><t>all of it</t></r>',
  '<r><t>two </t></r><r><t>parts</t></r>',
  '<t xml:space="preserve">before </t><r><rPr><u/></rPr><t>after</t></r>',
  '<r><rPr><b/><i/><strike/><u val="double"/><sz val="18"/><rFont val="Courier New"/></rPr><t>A</t></r><r><rPr><vertAlign val="superscript"/></rPr><t>2</t></r><r><rPr><vertAlign val="baseline"/><b val="0"/></rPr><t> &lt;x&gt; &amp;</t></r>',
  '<r><rPr><color theme="4" tint="0.4"/></rPr><t>theme</t></r><r><rPr><color indexed="10"/></rPr><t xml:space="preserve"> index</t></r>',
  '<r><rPr><b/></rPr><t xml:space="preserve">line 1\n</t></r><r><t>line 2 _x0041_</t></r>',
  '<r><rPr><b/></rPr><t>漢字</t></r><rPh sb="0" eb="2"><t>かんじ</t></rPh><phoneticPr fontId="1"/>',
  '<r><rPr><b/></rPr><t/></r><r><t>rest</t></r>',
  '<r><rPr><b/></rPr></r>',
  '<t/>',
  '',
]
const cellsXml = (cell: (ref: string, i: number) => string) => TEXTS.map((_, i) => `<row r="${i + 1}">${cell(`A${i + 1}`, i)}<c r="B${i + 1}"><v>${TEXTS.length - i}</v></c></row>`).join('')
const inline = (tail = '') => book({ sheets: [{ name: 'S', rows: cellsXml((ref, i) => `<c r="${ref}" t="inlineStr"><is>${TEXTS[i]}</is></c>`), tail }] })
const shared = (tail = '') =>
  book({
    sheets: [{ name: 'S', rows: cellsXml((ref, i) => `<c r="${ref}" t="s"><v>${i}</v></c>`), tail }],
    parts: { 'xl/sharedStrings.xml': `<sst xmlns="${NS}">${TEXTS.map((t) => `<si>${t}</si>`).join('')}</sst>` },
    types: '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
    rels: `<Relationship Id="rIdSst" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`,
  })
/** the texts of the sheet as they are drawn: text and parts */
const drawn = async (o: Opened, sheet = 0): Promise<[string, TextRun[] | undefined][]> => ((await o.engine.call('xlsx.block', [sheet, 0, 60])) as any).rows.flatMap((r: any) => r.cells.filter((c: any) => c[3] === 0).map((c: any) => [`${r.r}:${c[0]} ${c[1]}`, c[5]]))
const PARTS = [{ t: 'Total ' }, { t: 'overdue', own: true, b: true, color: '#FF0000' }, { t: ' items' }]

test('the parts are given out with the cell, bold and red as the file says', async () => {
  const o = await openBook(await inline())
  const [text, runs] = (await drawn(o))[0]
  expect(text).toBe('0:0 Total overdue items')
  expect(runs!.map((r) => ({ ...r, ...(r.color ? { color: r.color.toUpperCase().replace(/^RGB.*/, '#FF0000') } : {}) }))).toEqual(PARTS as TextRun[])
})

describe('the two ways of storing a text agree', () => {
  const both = async (act: (o: Opened) => Promise<unknown>, tail = '') => {
    const seen = []
    for (const make of [inline, shared]) {
      const o = await openBook(await make(tail))
      await act(o)
      const again = await openBook((await o.save()).blob)
      seen.push([await drawn(o), await drawn(again)])
    }
    expect(seen[0]).toEqual(seen[1])
    // (and the saved file shows what the screen did)
    expect(seen[0][1]).toEqual(seen[0][0])
    return seen[0][0]
  }
  const op = (o: Opened, what: object, sheet = 0) => o.engine.call('xlsx.sheetOp', [sheet, what as never])
  const all = { r0: 0, c0: 0, r1: TEXTS.length - 1, c1: 1 }
  const copy = async (o: Opened, from: string, to: string) => {
    const [f, t] = [at(from), at(to)]
    const clip: any = await o.engine.call('xlsx.copy', [0, { r0: f.r, c0: f.c, r1: f.r, c1: f.c }, false])
    await op(o, { op: 'paste', range: { r0: t.r, c0: t.c, r1: t.r, c1: t.c }, cells: clip.cells, from: { sheet: clip.sheet, r0: f.r, c0: f.c } })
  }
  const acts: [string, (o: Opened) => Promise<unknown>][] = [
    ['as opened', async () => {}],
    ['sorted', (o) => op(o, { op: 'sort', range: all, col: 1 })],
    ['sorted and taken back', async (o) => (await op(o, { op: 'sort', range: all, col: 1 }), await o.engine.call('xlsx.undo', []))],
    ['filled to the right', (o) => op(o, { op: 'fill', range: { r0: 0, c0: 0, r1: 5, c1: 3 }, dir: 'right' })],
    ['copied', (o) => copy(o, 'A1', 'D4')],
    ['a row put in above, another taken out', async (o) => (await op(o, { op: 'insertRows', at: 0, n: 2 }), await op(o, { op: 'deleteRows', at: 5, n: 1 }))],
    ['typed over', (o) => o.set(0, 'A1', 'other')],
    ['typed over and taken back', async (o) => (await o.set(0, 'A1', 'other'), await o.engine.call('xlsx.undo', []))],
    ['typed over, taken back and made again', async (o) => (await o.set(0, 'A1', 'other'), await o.engine.call('xlsx.undo', []), await o.engine.call('xlsx.redo', []))],
    ['emptied', (o) => op(o, { op: 'clear', range: { r0: 0, c0: 0, r1: 0, c1: 0 } })],
    ['another cell typed in', (o) => o.set(0, 'C1', 'x')],
    ['a word replaced', (o) => o.engine.call('xlsx.replace', [0, 'overdue', 'late', {}])],
    ['made bold', (o) => o.engine.call('xlsx.format', [0, { r0: 0, c0: 0, r1: 3, c1: 0 }, { b: true }])],
    // (`@` shows the text as it is, another text format does not: no parts then)
    ['given a number format that adds a word', (o) => o.engine.call('xlsx.format', [0, { r0: 0, c0: 0, r1: 0, c1: 0 }, { numFmt: '"> "@' }])],
    ['made the text of a formula', (o) => o.set(0, 'A1', '="Total overdue items"')],
  ]
  for (const [name, act] of acts)
    test(name, async () => {
      const cells = await both(act)
      expect(cells.some(([, runs]) => runs)).toBe(true)
    })

  test('on a duplicated sheet', async () => {
    const seen = []
    for (const make of [inline, shared]) {
      const o = await openBook(await make())
      await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
      await o.load(1)
      seen.push(await drawn(o, 1))
    }
    expect(seen[0]).toEqual(seen[1])
    expect(seen[0][0][1]).toHaveLength(3)
  })
})

test('a result of a formula stored that way, and parts that say another text, are plain', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: `<row r="1"><c r="A1" t="inlineStr"><f>"Total overdue items"</f><is>${RICH}</is></c><c r="B1" t="inlineStr"><is>${RICH}</is></c></row>` }] }))
  expect((await drawn(o)).map(([, runs]) => runs?.length)).toEqual([undefined, 3])
  const d = (o.engine as any).xlsx.sheetsData.get(0)
  for (const is of [RICH.replace('overdue', 'paid'), '<r><rPr><b/></rPr><t>Total', '<r><rPr><b/></rPr></t></x>']) {
    d.xtra.set(1, { ...d.xtra.get(1), is })
    expect((await drawn(o))[1]).toEqual(['0:1 Total overdue items', undefined])
  }
})

test('in a room: a cell filled down shows its parts on every copy', async () => {
  const file = await inline()
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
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
  await a.client.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, dir: 'down' })
  await settled()
  const cells = await Promise.all([a, b].map(async (x) => (await x.client.call('xlsx.block', 0, 0, 5)).rows.map((r) => [r.cells[0][1], r.cells[0][5]?.length])))
  expect(cells[1]).toEqual(cells[0])
  expect(cells[0].slice(0, 2)).toEqual([['Total overdue items', 3], ['Total overdue items', 3]])
  for (const x of [a, b]) {
    x.collab.close()
    x.client.destroy()
  }
})

/** *Replace* keeps the parts of the words it did not replace, the new text in the part of what it replaces (#1154) */
describe('replaced in', () => {
  const bold = { own: true, b: true }
  const italic = { own: true, i: true }
  const SOURCE = '<r><rPr><b/></rPr><t>Total</t></r><r><t xml:space="preserve"> </t></r><r><rPr><i/></rPr><t>cost</t></r>'
  const WAS: TextRun[] = [{ t: 'Total', ...bold }, { t: ' ' }, { t: 'cost', ...italic }]
  const cell = (form: 'inline' | 'shared') =>
    book(
      form === 'inline'
        ? { sheets: [{ name: 'S', rows: `<row r="1"><c r="A1" t="inlineStr"><is>${SOURCE}</is></c></row>` }] }
        : {
            sheets: [{ name: 'S', rows: '<row r="1"><c r="A1" t="s"><v>0</v></c></row>' }],
            parts: { 'xl/sharedStrings.xml': `<sst xmlns="${NS}"><si>${SOURCE}</si></sst>` },
            types: '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
            rels: `<Relationship Id="rIdSst" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`,
          },
    )
  const shown = async (o: Opened) => (await drawn(o))[0]
  const cases: [string, string, object, [string, TextRun[] | undefined]][] = [
    ['a whole part', 'cost', {}, ['0:0 Total price', [{ t: 'Total', ...bold }, { t: ' ' }, { t: 'price', ...italic }]]],
    ['a match over two parts and a third', 'al co', {}, ['0:0 Totpricest', [{ t: 'Totprice', ...bold }, { t: 'st', ...italic }]]],
    ['each of several matches', 't', {}, ['0:0 priceopriceal cosprice', [{ t: 'priceopriceal', ...bold }, { t: ' ' }, { t: 'cosprice', ...italic }]]],
    ['the whole text', 'total cost', {}, ['0:0 price', [{ t: 'price', ...bold }]]],
    ['the whole cell', '*cost', { whole: true }, ['0:0 price', [{ t: 'price', ...bold }]]],
  ]
  for (const form of ['inline', 'shared'] as const) {
    test(`${form}: on screen, taken back and made again, and in the saved file`, async () => {
      for (const [name, query, opts, want] of cases) {
        const o = await openBook(await cell(form))
        const call = (method: any, args: unknown[] = []) => o.engine.call(method, args as never)
        await call('xlsx.replace', [0, query, 'price', opts])
        expect([name, await shown(o)]).toEqual([name, want])
        await call('xlsx.undo')
        expect([name, await shown(o)]).toEqual([name, ['0:0 Total cost', WAS]])
        await call('xlsx.redo')
        expect([name, await shown(o)]).toEqual([name, want])
        expect([name, await shown(await openBook((await o.save()).blob))]).toEqual([name, want])
      }
    })
  }

  test('one cell alone; and again in what was replaced', async () => {
    const o = await openBook(await cell('shared'))
    await o.engine.call('xlsx.replace', [0, 'cost', 'a < b & _x0041_', {}, { r: 0, c: 0 }])
    await o.engine.call('xlsx.replace', [0, 'Total', 'Sum', {}, { r: 0, c: 0 }])
    const want = ['0:0 Sum a < b & _x0041_', [{ t: 'Sum', ...bold }, { t: ' ' }, { t: 'a < b & _x0041_', ...italic }]]
    expect(await shown(o)).toEqual(want as never)
    expect(await shown(await openBook((await o.save()).blob))).toEqual(want as never)
  })

  test('a text that becomes a number, or is left to the cell, has no parts', async () => {
    const o = await openBook(await cell('inline'))
    await o.engine.call('xlsx.replace', [0, 'Total cost', '12', {}])
    expect(((await o.engine.call('xlsx.cell', [0, 0, 0])) as any).type).toBe('number')
    await o.engine.call('xlsx.undo', [])
    // only the part without a font of its own is left
    await o.engine.call('xlsx.replace', [0, 'Total', '', {}])
    await o.engine.call('xlsx.replace', [0, 'cost', '', {}])
    expect((await shown(o))[1]).toBeUndefined()
  })

  test('in a room: the same parts on every copy, also after Undo and Redo', async () => {
    const file = await cell('shared')
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'replace', user: { name } }) }
    }
    const [a, b] = [await join('Ann'), await join('Bo')]
    const settled = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
    }
    const both = () => Promise.all([a, b].map(async (x) => (await x.client.call('xlsx.block', 0, 0, 5)).rows[0].cells[0][5]))
    await settled()
    const want = cases[0][3][1]
    await a.client.call('xlsx.replace', 0, 'cost', 'price', {})
    await settled()
    expect(await both()).toEqual([want, want])
    await a.client.call('xlsx.undo')
    await settled()
    expect(await both()).toEqual([WAS, WAS])
    await a.client.call('xlsx.redo')
    await settled()
    expect(await both()).toEqual([want, want])
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })
})
