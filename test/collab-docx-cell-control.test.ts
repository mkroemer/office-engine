/**
 * Paragraphs joined and split around a content control in a table cell: every copy of a room saves the same file, with
 * each paragraph on the side of the control that it is on in the body of a document (#165).
 *
 *   CELL_SEEDS=2000 bun test test/collab-docx-cell-control.test.ts   more random rooms
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'
import { at, bodyOf, closeAll, line, load, room, settle, shape, type Copy } from './docx-copies'

afterEach(closeAll)

let id = 0
const control = (xml: string) => `<w:sdt><w:sdtPr><w:id w:val="${++id}"/></w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`
const mark = (n: number, xml: string) => `<w:bookmarkStart w:id="${n}" w:name="b${n}"/>${xml}<w:bookmarkEnd w:id="${n}"/>`
const table = (inside: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${inside}</w:tc></w:tr></w:tbl>`
const inside = () => para('Gamma') + control(para('Delta')) + para('Eps')
/** the shape of the saved file, of the cell alone when there is one */
const saved = async (c: { client: Copy['client'] }) => shape(await bodyOf(await c.client.call('save'))).replace(/^\[ (.*?) ?\] \|$/, '$1')
const files = (cs: Copy[]) => Promise.all(cs.map((c) => c.client.call('save').then((f) => bodyOf(f as Blob))))

const back = (p: number) => (c: Copy, cell: string) => opBackspace(c.ed, at(cell + p, 0))
const enter = (p: number, o: number) => (c: Copy, cell: string) => opEnter(c.ed, at(cell + p, o))
type Act = (c: Copy, cell: string) => void

describe('two people at once', () => {
  test.each<[string, Act, Act, string]>([
    ['both of its edges joined', back(1), back(2), 'GammaDeltaEps|'],
    ['its paragraph split, and joined to the one before', enter(1, 2), back(1), 'GammaDe| { lta| } Eps|'],
    ['the one after it split, and joined to it', enter(2, 1), back(2), 'Gamma| { DeltaE| } ps|'],
  ])('%s', async (_, a, b, want) => {
    for (const [body, cell] of [[inside(), ''], [table(inside()) + para(''), '0.0.0.']])
      for (const swap of [false, true]) {
        const r = await room(await bareDocx(body))
        const acts: [Copy, () => void][] = [[r.copies[0], () => a(r.copies[0], cell)], [r.copies[1], () => b(r.copies[1], cell)]]
        await r.atOnce(...(swap ? acts.reverse() : acts))
        const all = [...r.copies, await r.late()]
        await settle(...all)
        for (const c of all) expect(await saved(c)).toBe(want)
        // (each takes back what they did, and does it again)
        for (const c of r.copies) c.ed.undo()
        await settle(...all)
        expect(new Set(await files(all)).size).toBe(1)
        for (const c of r.copies) c.ed.redo()
        await settle(...all)
        expect(new Set(await files(all)).size).toBe(1)
        closeAll()
      }
  })
})

test('a row added afterwards leaves each paragraph on its side', async () => {
  const x = await load(await bareDocx(table(inside()) + para('')))
  const idle = async () => {
    while (x.ed.busy) await Bun.sleep(1)
  }
  opBackspace(x.ed, at('0.0.0.2', 0))
  await idle()
  opEnter(x.ed, at('0.0.0.1', 5))
  await idle()
  expect(await saved(x)).toBe('Gamma| { Delta| Eps| }')
  x.ed.undo()
  x.ed.undo()
  await idle()
  expect(await saved(x)).toBe('Gamma| { Delta| } Eps|')
  opEnter(x.ed, at('0.0.0.2', 1))
  opBackspace(x.ed, at('0.0.0.2', 0))
  await idle()
  expect(await saved(x)).toBe('Gamma| { DeltaE| } ps|')
  x.ed.input.sel = () => at('0.0.0.0', 0)
  x.ed.tableOp('rowBelow')
  await idle()
  expect(await saved(x)).toBe('Gamma| { DeltaE| } ps| |')
})

test('a table inside the cell stays between the paragraphs around it', async () => {
  const x = await load(await bareDocx(table(para('One') + control(para('Two')) + table(para('n')) + para('Three') + control(para('Four'))) + para('')))
  const idle = async () => {
    while (x.ed.busy) await Bun.sleep(1)
  }
  const last = (x.ed as unknown as { allParas(): { pa: string }[] }).allParas().filter((p) => p.pa.startsWith('0.')).pop()!.pa
  opEnter(x.ed, at('0.0.0.1', 1))
  opBackspace(x.ed, at('0.0.0.1', 0))
  opBackspace(x.ed, at(last, 0))
  await idle()
  expect(await saved(x)).toBe('OneT| { wo| } [ n| ] ThreeFour|')
})

test('random edits by two people', async () => {
  const many = Number(process.env.CELL_SEEDS) || 20
  const bodies = [
    inside,
    () => control(para('Alpha') + para('Beta')) + para('Mid') + control(para('Zed')),
    () => para('a1') + mark(3, control(para('b2'))) + table(para('n')) + control(para('c3') + control(para('d4'))) + para('e5'),
  ]
  for (let seed = 1; seed <= many; seed++) {
    let s = seed * 7919 + 3
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    const r = await room(await bareDocx(table(bodies[seed % 3]()) + para('end')))
    const log: string[] = []
    const act = (c: Copy) => {
      const all = (c.ed as unknown as { allParas(): { pa: string; p: { runs: unknown[] } }[] }).allParas().filter((x) => x.pa.startsWith('0.'))
      if (!all.length) return
      const i = rnd(all.length)
      const { pa, p } = all[i]
      const o = rnd(plen(p.runs as RRun[]) + 1)
      const kind = rnd(rnd(4) ? 8 : 9)
      log.push(`${c === r.copies[0] ? 'a' : 'b'}:${kind}@${pa}.${o}`)
      if (kind < 2) opEnter(c.ed, at(pa, o))
      else if (kind < 4) opBackspace(c.ed, at(pa, 0))
      else if (kind === 4) c.ed.undo()
      else if (kind === 5) c.ed.redo()
      else if (kind === 6 && all[i + 1]) opDelete(c.ed, at(pa, o, all[i + 1].pa, rnd(3)))
      else if (kind === 8) {
        c.ed.input.sel = () => at(pa, o)
        c.ed.tableOp('rowBelow')
      } else opInsert(c.ed, at(pa, o), 'q')
    }
    for (let k = 0; k < 5; k++) {
      const [a, b] = rnd(2) ? r.copies : [...r.copies].reverse()
      await r.atOnce([a, () => act(a)], [b, () => act(b)])
      const [x, y] = await files(r.copies)
      if (x !== y) throw new Error(`seed ${seed}: ${log.join(' ')}\n${line(r.copies[0])}\n${shape(x)}\n${shape(y)}`)
    }
    const c = await r.late()
    await settle(...r.copies, c)
    const [x, y] = await files([r.copies[0], c])
    if (x !== y) throw new Error(`seed ${seed}, one who joins later: ${log.join(' ')}\n${shape(x)}\n${shape(y)}`)
    const again = await load((await c.client.call('save')) as Blob)
    if (line(again) !== line(c)) throw new Error(`seed ${seed}, opened again: ${log.join(' ')}\n${line(c)}\n${line(again)}`)
    closeAll()
  }
}, 1_800_000)
