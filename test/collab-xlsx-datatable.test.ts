/** #724: the results of a what-if data table in a shared room: the same in every copy, and right, whoever changed what first */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const loan = () =>
  book({
    sheets: [
      {
        name: 'Loan',
        rows:
          '<row r="1"><c r="B1"><v>0.1</v></c></row><row r="2"><c r="B2"><v>1000</v></c></row><row r="3"><c r="B3"><f>B1*B2</f><v>100</v></c></row>' +
          '<row r="6"><c r="B6"><f>B3</f><v>100</v></c></row>' +
          '<row r="7"><c r="A7"><v>0.12</v></c><c r="B7"><f t="dataTable" ref="B7:B9" dt2D="0" dtr="0" r1="B1"/><v>120</v></c></row>' +
          '<row r="8"><c r="A8"><v>0.08</v></c><c r="B8"><v>80</v></c></row><row r="9"><c r="A9"><v>0.1</v></c><c r="B9"><v>100</v></c></row>',
      },
    ],
  })

async function open(hub: CollabHub, name: string, file = loan) {
  const client = await DocumentClient.open(await file(), { worker: false, name: 'a.xlsx' })
  const transport = new MemoryTransport(hub, () => 1)
  const collab = startCollab(client, { transport, room: 'x', user: { name } })
  return { client, transport, collab }
}
async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    const queues = cs.map((c) => c.session.idle())
    await Promise.all(queues)
    if (cs.every((c, k) => c.session.idle() === queues[k]) && cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}
const results = async (client: DocumentClient, from = 6) => {
  await client.call('xlsx.load', 0)
  const block = await client.call('xlsx.block', 0, from, from + 3)
  return block!.rows.map((row) => row.cells.find((c) => c[0] === 1)?.[1])
}
const type = (client: DocumentClient, r: number, c: number, input: string) => client.call('xlsx.set', 0, [{ r, c, input }])

for (const first of [0, 1]) {
  test(`the loan and a rate changed at once, ${first ? 'the second' : 'the first'} heard of first; one of them undone; one who joins later`, async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann')
    const b = await open(hub, 'Bo')
    await settle([a.collab, b.collab])
    const order = first ? [b, a] : [a, b]
    const edits = [() => type(a.client, 1, 1, '2000'), () => type(b.client, 7, 0, '0.5')]
    for (const x of order) x.transport.drop()
    await Promise.all(edits.map((e) => e()))
    expect(await results(a.client)).toEqual(['240', '160', '200'])
    expect(await results(b.client)).toEqual(['120', '500', '100'])
    for (const x of order) {
      x.transport.connect()
      await sleep(30)
    }
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect(await results(x.client)).toEqual(['240', '1000', '200'])
    // Ann takes back her edit, not the one that came between
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect(await results(x.client)).toEqual(['120', '500', '100'])
    const c = await open(hub, 'Cy')
    await settle([a.collab, b.collab, c.collab])
    expect(await results(c.client)).toEqual(['120', '500', '100'])
    // rows inserted by one while the other changes the loan
    b.transport.drop()
    await type(b.client, 1, 1, '3000')
    await c.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 4, n: 1 })
    b.transport.connect()
    await settle([a.collab, b.collab, c.collab])
    for (const x of [a, b, c]) expect(await results(x.client, 7)).toEqual(['360', '1500', '300'])
  }, 20_000)
}

for (const undoFirst of [false, true]) {
  test(`the table cleared by one while the other changes the loan, and brought back ${undoFirst ? 'before that is heard of' : 'after it'}`, async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann')
    const b = await open(hub, 'Bo')
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [6, 7, 8].map((r) => ({ r, c: 1, input: '' })))
    await settle([a.collab, b.collab])
    expect(await results(b.client)).toEqual([undefined, undefined, undefined])
    await Promise.all([type(b.client, 1, 1, '2000'), ...(undoFirst ? [a.client.call('xlsx.undo')] : [])])
    await settle([a.collab, b.collab])
    if (!undoFirst) await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    const c = await open(hub, 'Cy')
    await settle([a.collab, b.collab, c.collab])
    for (const x of [a, b, c]) expect(await results(x.client)).toEqual(['240', '160', '200'])
  }, 20_000)
}

test('which tables are too much work is the same for one who joins later, whatever the others have seen', async () => {
  // B7:B106 over a chain of 3000 formulas (too much), B201:B202 beside it
  const file = () => {
    const rows: string[] = []
    for (let r = 1; r <= 3000; r++) {
      const a = r >= 7 && r <= 106 ? `<c r="A${r}"><v>${(r - 7) / 100}</v></c>` : r === 201 ? '<c r="A201"><v>0.12</v></c>' : r === 202 ? '<c r="A202"><v>0.08</v></c>' : ''
      const own = { 1: '<v>0.1</v>', 2: '<v>1000</v>', 6: '<f>H3000*B2</f><v>300000</v>', 7: '<f t="dataTable" ref="B7:B106" dt2D="0" dtr="0" r1="B1"/><v>1</v>', 200: '<f>B1*B2</f><v>100</v>', 201: '<f t="dataTable" ref="B201:B202" dt2D="0" dtr="0" r1="B1"/><v>120</v>', 202: '<v>80</v>' }[r] ?? (r > 7 && r <= 106 ? '<v>1</v>' : '')
      rows.push(`<row r="${r}">${a}${own && `<c r="B${r}">${own}</c>`}<c r="H${r}"><f>${r > 1 ? `H${r - 1}+$B$1` : 'B1'}</f><v>${r / 10}</v></c></row>`)
    }
    return book({ sheets: [{ name: 'Loan', rows: rows.join('') }] })
  }
  const hub = new CollabHub()
  const a = await open(hub, 'Ann', file)
  await settle([a.collab])
  const all = [a]
  const same = async (large: string[], small: string[]) => {
    await settle(all.map((x) => x.collab))
    for (const x of all) expect([(await results(x.client, 6)).slice(0, 2), (await results(x.client, 200)).slice(0, 2)]).toEqual([large, small])
  }
  const join = async (name: string) => {
    all.push(await open(hub, name, file))
    await settle(all.map((x) => x.collab))
  }
  await type(a.client, 1, 1, '2000')
  await same(['1', '1'], ['240', '160'])
  await join('Bo')
  await same(['1', '1'], ['240', '160'])
  await type(all[1].client, 1, 1, '3000')
  await same(['1', '1'], ['360', '240'])
  // the chain cut short: the large one is computed in the copies that saw it refused, and in one that did not
  await type(a.client, 2989, 7, '=B1')
  await join('Cy')
  await same(['0', '330'], ['360', '240'])
  await type(all[2].client, 1, 1, '1000')
  await same(['0', '110'], ['120', '80'])
  // and long again
  await type(all[1].client, 2989, 7, '=H2989+$B$1')
  await join('Di')
  await type(all[3].client, 1, 1, '2000')
  await same(['0', '110'], ['240', '160'])
}, 60_000)

for (const far of [[1_048_000, 5], [30, 16_383]]) {
  test(`a far cell (row ${far[0] + 1}, column ${far[1] + 1}) typed and taken back by one alone: the table is the same in every copy, and for one who joins`, async () => {
    // (100 results, each reading a whole column and a whole row with the input cell in them)
    const file = () => {
      const rows = ['<row r="1"><c r="B1"><v>0.1</v></c></row><row r="2"><c r="B2"><v>1000</v></c></row><row r="6"><c r="B6"><f>B1*B2+0*SUM(D:D)+0*SUM(1:1)+D1</f><v>100</v></c></row>']
      for (let r = 7; r <= 106; r++) rows.push(`<row r="${r}"><c r="A${r}"><v>${r - 6}</v></c><c r="B${r}">${r === 7 ? '<f t="dataTable" ref="B7:B106" dt2D="0" dtr="0" r1="D1"/>' : ''}<v>1</v></c></row>`)
      return book({ sheets: [{ name: 'Loan', rows: rows.join('') }] })
    }
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', file)
    const b = await open(hub, 'Bo', file)
    await settle([a.collab, b.collab])
    a.transport.drop()
    await type(a.client, far[0], far[1], '1')
    await a.client.call('xlsx.undo')
    await type(b.client, 1, 1, '2000')
    a.transport.connect()
    await settle([a.collab, b.collab])
    const c = await open(hub, 'Cy', file)
    await settle([a.collab, b.collab, c.collab])
    for (const x of [a, b, c]) expect((await results(x.client)).slice(0, 3)).toEqual(['201', '202', '203'])
    await type(a.client, far[0], far[1], '1')
    await type(a.client, far[0], far[1], '')
    await settle([a.collab, b.collab, c.collab])
    await type(c.client, 1, 1, '3000')
    const d = await open(hub, 'Di', file)
    await settle([a.collab, b.collab, c.collab, d.collab])
    for (const x of [a, b, c, d]) expect((await results(x.client)).slice(0, 3)).toEqual(['301', '302', '303'])
  }, 20_000)
}
