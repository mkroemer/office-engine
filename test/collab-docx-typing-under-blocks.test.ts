/**
 * Text typed at the same moment as someone else changes the table it is in, pastes a table into its paragraph or
 * deletes across a table (#150): it stays, whichever of the two the hub has first. Only what is typed in a cell that is
 * taken away goes with it.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { DocxCollab, type DocxOp } from '../src/collab/docx'
import { toldBy } from '../src/collab/docx-blocks'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { OPS_REV, type Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { idsTwice } from './collab-fuzz-docx'
import { Wire } from './collab-fuzz-lib'
import { bareDocx, para, table } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { client, st, ed }
}

async function join(hub: CollabHub, name: string, src: Blob, base = 0, by?: Wire) {
  const x = await load(src)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const wire = { ms: 1 }
  const collab = startCollab(x.client, { transport: by ?? new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name }, base })
  return { ...x, wire, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(3)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** the document in a line: paragraphs, tables in brackets (`/` between the paragraphs of a cell, `|` cells, `;` rows) */
const said = (blocks: Block[]): string[] =>
  blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => said(c.blocks).join('/')).join('|')).join(';')}]` : '§'))
const line = (c: { st: DocState }) => said(c.st.blocks).join(' ')
const xmlOf = async (file: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(file))).bytes('word/document.xml'))

/** every copy shows `want`, saves it (twice alike) and has the same fingerprint; so does one that joins later, from the start and from a snapshot */
async function same(cs: Copy[], hub: CollabHub, src: Blob, want: string, order = true) {
  const taken = await DocumentClient.open(src, { worker: false })
  const snap = decode<Snapshot>(encode(await compact(taken, { batches: hub.rooms.get('d')!.log })))
  taken.destroy()
  const late = [await join(hub, 'Late', src)]
  hub.snapshot('d', snap)
  late.push(await join(hub, 'Later', src, snap.seq))
  const all = [...cs, ...late]
  await settle(all)
  const files = new Set<string>()
  for (const c of all) {
    expect(line(c)).toBe(want)
    expect(idsTwice(c.st.blocks)).toEqual([])
    const first = await c.client.call('save')
    const again = await load(first)
    // (`order`: where a table that came back is in the file is #132)
    if (order) expect(line(again)).toBe(want)
    else expect(said(again.st.blocks).sort()).toEqual(want.split(' ').sort())
    again.client.destroy()
    files.add(await xmlOf(first))
    files.add(await xmlOf(await c.client.call('save')))
  }
  expect(files.size).toBe(1)
  expect(new Set(await Promise.all(all.map((c) => c.client.call('collab.digest')))).size).toBe(1)
  for (const c of late) {
    c.collab.close()
    c.client.destroy()
  }
}

type Act = (c: Copy) => void
type Run = (a: Copy, b: Copy, check: (want: string, order?: boolean) => Promise<void>) => Promise<void>

/** Ann's and Bob's edits made at the same moment, the hub has `first`'s before the other's; then `run` */
async function race(body: string, first: 'Ann' | 'Bob', ann: Act, bob: Act, run: Run, before?: Act) {
  const hub = new CollabHub()
  const src = await bareDocx(body)
  const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
  try {
    await settle([a, b])
    if (before) {
      before(a)
      await settle([a, b])
    }
    ;(first === 'Ann' ? b : a).wire.ms = 25
    ann(a)
    bob(b)
    await settle([a, b])
    a.wire.ms = b.wire.ms = 1
    await run(a, b, (want, order) => same([a, b], hub, src, want, order))
  } finally {
    for (const c of [a, b]) {
      c.collab.close()
      c.client.destroy()
    }
  }
}

const at = (a: number | string, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
const BODY = para('One') + table([['a', 'b'], ['c', 'd']]) + para('Two') + para('End')

const tableOp = (pa: string, op: Parameters<DocxEditor['tableOp']>[0]): Act => (c) => {
  c.ed.input.lastSel = at(pa, 0)
  c.ed.tableOp(op)
}
const merge = (from: string, to: string): Act => (c) => {
  c.ed.input.lastSel = at(from, 0, to, 0)
  c.ed.mergeCells()
}
/** `to`: over the text up to there */
const type = (pa: number | string, o: number, text: string, to = o): Act => (c) => opInsert(c.ed, at(pa, o, pa, to), text)
/** key by key, each an op of its own */
const keys = (pa: number | string, o: number, text: string): Act => (c) => [...text].forEach((k, i) => opInsert(c.ed, at(pa, o + i), k))
const remove = (s: Sel): Act => (c) => opDelete(c.ed, s)
const enter = (pa: number | string, o: number): Act => (c) => opEnter(c.ed, at(pa, o))
const all = (...acts: Act[]): Act => (c) => acts.forEach((f) => f(c))
const bold = (s: Sel): Act => (c) => {
  c.ed.input.lastSel = s
  c.ed.toggle('b')
}
type Paster = { pasteTable(s: Sel, rows: unknown[][]): unknown }
const paste = (pa: number, o: number): Act => (c) => (c.ed as unknown as Paster).pasteTable(at(pa, o), [[{ paras: [{ runs: [{ t: 'text', text: 't', s: {} }] }], colSpan: 1, rowSpan: 1 }]])

/** cells pasted at the start of `pa`, a cell of a table (#340) */
const fill = (pa: string, ...rows: string[][]): Act => (c) => {
  const html = `<table>${rows.map((r) => `<tr>${r.map((x) => `<td>${x}</td>`).join('')}</tr>`).join('')}</table>`
  c.ed.pasteRich(at(pa, 0), { files: [], getData: (type: string) => (type === 'text/html' ? html : '') } as unknown as DataTransfer)
}

const boldText = (c: Copy) => {
  const of = (blocks: Block[]): string => blocks.map((b) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' && r.s?.b ? r.text : '')).join('') : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((x) => of(x.blocks)).join('')).join('') : '')).join('')
  return of(c.st.blocks)
}

/** [name, Ann's change of blocks, Bob's edit, the document after both, whichever came first] */
const CASES: [string, Act, Act, string][] = [
  ['a row added below the cell', tableOp('1.0.0.0', 'rowBelow'), type('1.0.0.0', 1, 'XYZ'), 'One [aXYZ|b;|;c|d] Two End'],
  ['a row added above: the row typed in moves', tableOp('1.0.0.0', 'rowAbove'), keys('1.1.1.0', 1, 'XYZ'), 'One [|;a|b;c|dXYZ] Two End'],
  ['a column added before the cell', tableOp('1.0.0.0', 'colLeft'), type('1.1.0.0', 0, 'XYZ'), 'One [|a|b;|XYZc|d] Two End'],
  ['another row deleted', tableOp('1.0.0.0', 'delRow'), type('1.1.0.0', 1, 'XYZ'), 'One [cXYZ|d] Two End'],
  ['its row deleted', tableOp('1.0.0.0', 'delRow'), type('1.0.0.0', 1, 'XYZ'), 'One [c|d] Two End'],
  ['its column deleted', tableOp('1.0.0.0', 'delCol'), type('1.0.0.0', 1, 'XYZ'), 'One [b;d] Two End'],
  ['its table deleted', tableOp('1.0.0.0', 'delTable'), type('1.0.0.0', 1, 'XYZ'), 'One Two End'],
  ['its cell merged with the one before', merge('1.0.0.0', '1.0.1.0'), type('1.0.1.0', 1, 'XYZ'), 'One [a/bXYZ;c|d] Two End'],
  ['Enter and more in the cell', tableOp('1.0.0.0', 'rowBelow'), all(enter('1.0.0.0', 1), keys('1.0.0.1', 0, 'XY')), 'One [a/XY|b;|;c|d] Two End'],
  ['Enter at the start of the cell', tableOp('1.0.0.0', 'rowBelow'), all(enter('1.0.0.0', 0), type('1.0.0.0', 0, 'X')), 'One [X/a|b;|;c|d] Two End'],
  ['Enter in a cell of the row deleted', tableOp('1.0.0.0', 'delRow'), all(enter('1.0.0.0', 1), type('1.0.0.1', 0, 'X')), 'One [c|d] Two End'],
  ['two changes of the table, two keys', all(tableOp('1.0.0.0', 'rowAbove'), tableOp('1.0.0.0', 'colLeft')), all(type('1.0.0.0', 1, 'X'), type('1.1.1.0', 1, 'Y')), 'One [||;|aX|b;|c|dY] Two End'],
  ['cells pasted over others', fill('1.0.0.0', ['x', 'y']), type('1.1.0.0', 1, 'XYZ'), 'One [x|y;cXYZ|d] Two End'],
  ['cells pasted over it', fill('1.0.0.0', ['x', 'y']), type('1.0.0.0', 1, 'XYZ'), 'One [x|y;c|d] Two End'],
  ['cells pasted, for which rows and a column are added', fill('1.1.1.0', ['x', 'y'], ['z', '']), all(type('1.0.0.0', 1, 'X'), enter('1.1.0.0', 1), type('1.1.0.1', 0, 'Y')), 'One [aX|b|;c/Y|x|y;|z|] Two End'],
  ['a table pasted, typed at the end', paste(2, 1), keys(2, 3, 'XYZ'), 'One [a|b;c|d] T [t] woXYZ End'],
  ['a table pasted, typed at the start', paste(2, 1), keys(2, 0, 'XYZ'), 'One [a|b;c|d] XYZT [t] wo End'],
  ['a table pasted, typed on both sides', paste(2, 1), all(type(2, 3, 'X'), type(2, 0, 'Y'), type(2, 5, 'Z'), type(2, 1, 'V')), 'One [a|b;c|d] YVT [t] woXZ End'],
  ['a table pasted, a letter deleted and one typed', paste(2, 1), all(remove(at(2, 2, 2, 3)), type(2, 2, 'X')), 'One [a|b;c|d] T [t] wX End'],
  ['a table pasted at the end', paste(2, 3), type(2, 0, 'X'), 'One [a|b;c|d] XTwo [t]  End'],
  ['deleted across the table, typed after the first letter', remove(at(0, 1, 2, 1)), keys(0, 1, 'XYZ'), 'OXYZwo End'],
  ['deleted across the table, typed at the end of the last', remove(at(0, 1, 2, 1)), keys(2, 3, 'XYZ'), 'OwoXYZ End'],
  ['deleted across the table, typed at both', remove(at(0, 1, 2, 1)), all(type(0, 0, 'X'), type(2, 1, 'Y'), type(2, 4, 'Z')), 'XOYwoZ End'],
  ['deleted across the table, typed in what goes of the first', remove(at(0, 1, 2, 1)), keys(0, 2, 'XYZ'), 'OXYZwo End'],
  ['deleted across the table, typed at the end of the first', remove(at(0, 1, 2, 1)), type(0, 3, 'XYZ'), 'OXYZwo End'],
  ['deleted across the table, typed in what goes of the last', remove(at(0, 1, 2, 1)), keys(2, 0, 'XYZ'), 'OXYZwo End'],
  ['deleted across the table, typed in all that goes', remove(at(0, 1, 2, 1)), all(type(0, 2, 'X'), type('1.0.0.0', 0, 'Y'), type(2, 0, 'Z')), 'OXZwo End'],
  ['deleted across the table, typed over what goes', remove(at(0, 1, 2, 1)), type(0, 1, 'XY', 3), 'OXYwo End'],
  ['deleted across the table, typed over what stays and what goes', remove(at(0, 1, 2, 1)), all(type(0, 0, 'X', 2), type(2, 0, 'Y', 2)), 'XYo End'],
  ['deleted across the table, some of it deleted by both, more typed after', remove(at(0, 1, 2, 1)), all(remove(at(0, 1, 0, 2)), type(0, 2, 'X'), type(0, 1, 'Y')), 'OYXwo End'],
]

const MORE = para('One') + para('Mid') + table([['a']]) + para('Und') + para('Two') + para('End')
/** the same for a deletion with paragraphs between its ends, in `MORE` */
const BETWEEN: [string, Act, string][] = [
  ['typed in a paragraph that goes', keys(1, 1, 'XYZ'), 'OXYZwo End'],
  ['typed at the start of it, before a letter like it', keys(1, 0, 'MN'), 'OMNwo End'],
  ['typed over all of it', type(3, 0, 'XYZ', 3), 'OXYZwo End'],
  ['typed everywhere: in the order of the document', all(keys(3, 3, 'UV'), keys(4, 0, 'TS'), keys(1, 0, 'MN'), type(0, 2, 'X'), type(1, 0, 'K'), type(0, 4, 'Q'), type(4, 5, 'Z')), 'OXQKMNUVTSwoZ End'],
  ['typed and some of that deleted', all(type(1, 1, 'XYZ'), remove(at(1, 2, 1, 5))), 'OXwo End'],
  ['bold and typing', all(bold(at(1, 0, 1, 3)), type(1, 1, 'X'), bold(at(3, 0, 3, 3))), 'OXwo End'],
]

describe('collab docx: typing under a change of blocks', () => {
  for (const [name, ann, bob, want] of CASES)
    test(name, async () => {
      for (const first of ['Ann', 'Bob'] as const) await race(BODY, first, ann, bob, (_a, _b, check) => check(want))
    }, 30_000)

  test('cells pasted while the other types in another cell, undone and redone after more of that', async () => {
    for (const first of ['Ann', 'Bob'] as const)
      await race(BODY, first, fill('1.0.0.0', ['x', 'y']), type('1.1.1.0', 1, 'X'), async (a, b, check) => {
        type('1.1.0.0', 0, 'Y')(b)
        await settle([a, b])
        a.ed.undo()
        await settle([a, b])
        await check('One [a|b;Yc|dX] Two End')
        a.ed.redo()
        await settle([a, b])
        await check('One [x|y;Yc|dX] Two End')
      })
  }, 30_000)

  for (const [name, bob, want] of BETWEEN)
    test(`deleted across a table and paragraphs, ${name}`, async () => {
      for (const first of ['Ann', 'Bob'] as const) await race(MORE, first, remove(at(0, 1, 4, 1)), bob, (_a, _b, check) => check(want))
    }, 30_000)

  test('typed in a paragraph with a page break in it, which goes', async () => {
    const body = para('One') + '<w:p><w:r><w:t>Mi</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>dd</w:t></w:r></w:p>' + table([['a']]) + para('Two') + para('End')
    for (const first of ['Ann', 'Bob'] as const)
      for (const part of [1, 2]) await race(body, first, remove(at(0, 1, 4, 1)), keys(part, 1, 'XYZ'), (_a, _b, check) => check('OXYZwo End'))
    // (#489: Enter in it, and more)
    for (const first of ['Ann', 'Bob'] as const)
      for (const part of [1, 2]) {
        await race(body, first, remove(at(0, 1, 4, 1)), all(enter(part, 1), type(part + 1, 0, 'Z')), (_a, _b, check) => check('O Zwo End'))
        await race(body, first, remove(at(0, 1, 4, 1)), all(enter(4, 2), enter(0, 1)), (_a, _b, check) => check('O w o End'))
      }
  }, 30_000)

  test('Enter in a paragraph that goes, and typing after it', async () => {
    for (const first of ['Ann', 'Bob'] as const) {
      await race(MORE, first, remove(at(0, 1, 4, 1)), all(enter(1, 1), type(2, 0, 'X')), (_a, _b, check) => check('O Xwo End'))
      await race(MORE, first, remove(at(0, 1, 4, 1)), all(type(3, 1, 'X'), enter(3, 2), type(4, 0, 'Y')), (_a, _b, check) => check('OX Ywo End'))
    }
  }, 30_000)

  // (#489)
  const lines = (p: number, o: number, ...ls: string[]): Act => (c) => opInsertRuns(c.ed, at(p, o), ls.map((t) => [{ t: 'text', text: t, s: {} }] as RRun[]))
  const back = (pa: number): Act => (c) => opBackspace(c.ed, at(pa, 0))
  const ENTER: [string, Act, Act, string][] = [
    ['before it in the first', remove(at(0, 2, 2, 1)), enter(0, 1), 'O nwo End'],
    ['in what goes of the first', remove(at(0, 1, 2, 1)), enter(0, 2), 'O wo End'],
    ['in what goes of the last', remove(at(0, 1, 2, 2)), enter(2, 1), 'O o End'],
    ['after it in the last', remove(at(0, 1, 2, 1)), enter(2, 2), 'Ow o End'],
    ['twice, typed in each paragraph', remove(at(0, 1, 2, 1)), all(enter(2, 2), type(3, 0, 'X'), enter(3, 2), type(4, 0, 'Y'), type(2, 0, 'Z')), 'OZw Xo Y End'],
    ['in both paragraphs', remove(at(0, 2, 2, 1)), all(enter(2, 2), enter(0, 1)), 'O nw o End'],
    ['and all it was in goes', remove(at(0, 0, 2, 3)), all(enter(0, 1), type(1, 0, 'X')), ' X End'],
    ['instead: lines pasted in what goes', remove(at(0, 1, 2, 1)), lines(0, 2, 'X', 'Y', 'Z'), 'OX Y Zwo End'],
    ['instead: lines pasted after it', remove(at(0, 1, 2, 1)), lines(2, 2, 'X', 'Y'), 'OwX Yo End'],
    ['taken back, at the end of the first', remove(at(0, 1, 2, 1)), all(enter(0, 3), back(1)), 'Owo End'],
    ['taken back, in the last', remove(at(0, 1, 2, 1)), all(enter(2, 2), back(3)), 'Owo End'],
    ['twice, the first taken back', remove(at(0, 1, 2, 1)), all(enter(2, 2), enter(3, 1), back(3)), 'Owo  End'],
    ['and a table pasted there, not deleted', paste(2, 1), enter(2, 2), 'One [a|b;c|d] T [t] w o End'],
  ]
  for (const [name, ann, bob, want] of ENTER)
    test(`deleted across the table, Enter ${name}`, async () => {
      for (const first of ['Ann', 'Bob'] as const) await race(BODY, first, ann, bob, (_a, _b, check) => check(want))
    }, 30_000)

  test('Enter at any place of a deletion across the table, in either order: nothing is there twice, nothing deleted is back', async () => {
    const [head, tail] = ['One', 'Two']
    const paras = [0, 2].flatMap((p) => [0, 1, 2, 3].map((o) => [p, o]))
    for (const [p, o] of paras)
      for (const [x, y] of [[0, 1], [1, 2], [2, 0], [3, 3]])
        for (const first of ['Ann', 'Bob'] as const) {
          const cut = p ? x + Math.max(0, o - y) : Math.min(o, x)
          const text = head.slice(0, x) + tail.slice(y)
          await race(BODY, first, remove(at(0, x, 2, y)), enter(p, o), async (a, b) => {
            for (const c of [a, b]) expect(said(c.st.blocks)).toEqual([text.slice(0, cut), text.slice(cut), 'End'])
          })
        }
  }, 60_000)

  // (#499)
  const BESIDE = para('One') + table([['a']]) + para('Two') + para('Three') + para('End')
  const TWO = para('Zero') + BESIDE
  const JOIN: [string, string, Act, Act, string][] = [
    ['the last with the next, deleted across the table', BESIDE, remove(at(0, 1, 2, 1)), back(3), 'OwoThree End'],
    ['and text on both sides', BESIDE, remove(at(0, 1, 2, 1)), remove(at(2, 2, 3, 2)), 'Owree End'],
    ['and two of the next', BESIDE, remove(at(0, 1, 2, 1)), remove(at(2, 2, 4, 1)), 'Ownd'],
    ['the last with the next, a table pasted', BESIDE, paste(2, 1), back(3), 'One [a] T [t] woThree End'],
    ['the first with the one before, deleted across the table', TWO, remove(at(1, 1, 3, 1)), back(1), 'ZeroOwo Three End'],
    ['and text of it that stays', TWO, remove(at(1, 1, 3, 1)), remove(at(0, 2, 1, 2)), 'Zewo Three End'],
    ['the first with the one before, a table pasted', TWO, paste(1, 1), back(1), 'ZeroO [t] ne [a] Two Three End'],
  ]
  for (const [name, body, ann, bob, want] of JOIN)
    test(`a paragraph of the change joined to one beside it: ${name}`, async () => {
      for (const first of ['Ann', 'Bob'] as const) await race(body, first, ann, bob, (_a, _b, check) => check(want))
    }, 30_000)

  test('a join with a paragraph beside a deletion across the table, from any place: nothing is there twice, nothing deleted is back', async () => {
    for (const [x, y] of [[0, 1], [1, 2], [2, 0], [3, 3]])
      for (const [p, o] of [0, 1, 2, 3].flatMap((o) => [[0, o], [3, o]]))
        for (const first of ['Ann', 'Bob'] as const) {
          // (Bob: from `o` of 'Zero' into 'One', or of 'Two' into 'Three')
          const want = p ? ['Zero', 'One'.slice(0, x) + 'Two'.slice(y, Math.max(y, o)) + 'ree', 'End'] : ['Zero'.slice(0, o) + 'One'.slice(2, Math.max(2, x)) + 'Two'.slice(y), 'Three', 'End']
          await race(TWO, first, remove(at(1, x, 3, y)), remove(at(p, o, p + 1, 2)), async (a, b) => {
            for (const c of [a, b]) expect(said(c.st.blocks)).toEqual(want)
          })
        }
  }, 60_000)

  test('a look given to text that goes puts none of it back', async () => {
    const [b, none] = [(pa: number, o: number, p: number) => bold(at(pa, o, pa, p)), '']
    for (const first of ['Ann', 'Bob'] as const)
      for (const [act, left] of [[b(0, 0, 3), 'O'], [b(0, 1, 3), none], [b(1, 0, 3), none], [b(4, 0, 3), 'wo'], [bold(at(3, 0, 4, 3)), first === 'Bob' ? 'wo' : none]] as [Act, string][])
        await race(MORE, first, remove(at(0, 1, 4, 1)), act, async (x, y, check) => {
          await check('Owo End')
          expect([boldText(x), boldText(y)]).toEqual([left, left])
        })
  }, 30_000)

  test('equal characters next to the cut: the text is where it was typed', async () => {
    const body = para('The cat') + table([['a']]) + para('The dog') + para('End')
    for (const first of ['Ann', 'Bob'] as const) {
      // (`T` + `he dog`: read from the texts, the cut was before `dog`)
      await race(body, first, remove(at(0, 1, 2, 1)), type(2, 2, 'X'), (_a, _b, check) => check('ThXe dog End'))
      await race(body, first, remove(at(0, 1, 2, 1)), remove(at(2, 1, 2, 3)), (_a, _b, check) => check('T dog End'))
      await race(body, first, remove(at(0, 1, 2, 1)), type(0, 3, 'X'), (_a, _b, check) => check('TXhe dog End'))
    }
  }, 30_000)

  test('formatting stays too', async () => {
    for (const first of ['Ann', 'Bob'] as const) {
      const is = (text: string): Run => async (a, b) => expect([boldText(a), boldText(b)]).toEqual([text, text])
      await race(BODY, first, tableOp('1.0.0.0', 'rowBelow'), bold(at('1.0.0.0', 0, '1.0.0.0', 1)), is('a'))
      await race(BODY, first, paste(2, 1), bold(at(2, 1, 2, 3)), is('wo'))
      await race(BODY, first, remove(at(0, 1, 2, 1)), bold(at(2, 0, 2, 3)), is('wo'))
      // (over the cut: an edit of text is one range of one paragraph, the longer part of it is what is left of it)
      await race(BODY, first, paste(2, 1), bold(at(2, 0, 2, 3)), is(first === 'Bob' ? 'Two' : 'wo'))
    }
  }, 30_000)

  test('typed in a merged cell that cells are pasted over: it stays, as a paragraph after them', async () => {
    const body = para('One') + table([['m1', 'k']], { tcPr: (_, c) => (c ? '' : '<w:gridSpan w:val="2"/>') }).replace(para('m1'), para('m1') + para('m2')) + para('End')
    for (const [pa, tracking, want] of [['1.0.0.0', false, 'A/B/XYZ'], ['1.0.0.1', false, 'A/B/XYZ'], ['1.0.0.1', true, 'A/Bm1/m2XYZ']] as const)
      await race(body, 'Ann', (c) => (c.ed.setTracking(tracking), fill('1.0.0.0', ['A', 'B'])(c)), keys(pa, 2, 'XYZ'), (_a, _b, check) => check(`One [${want}|k] End`))
  }, 30_000)

  test('a table of many cells marked deleted, and back: the other copy writes it once for each, not once for a cell', async () => {
    const body = para('One') + table(Array.from({ length: 12 }, (_, r) => ['a', 'b', 'c', 'd'].map((c) => c + r))) + para('End')
    const src = await bareDocx(body)
    const hub = new CollabHub()
    const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
    await settle([a, b])
    let writes = 0
    const { direct } = b.client
    b.client.direct = ((m: string, ...x: unknown[]) => ((writes += m === 'docx.table' ? 1 : 0), (direct as any).call(b.client, m, ...x))) as typeof direct
    a.ed.setTracking(true)
    tableOp('1.0.0.0', 'delTable')(a)
    await settle([a, b])
    expect(JSON.stringify(b.st.blocks)).toContain('"k":"del"')
    a.ed.undo()
    await settle([a, b])
    expect(JSON.stringify(b.st.blocks)).not.toContain('"k":"del"')
    expect(writes).toBeGreaterThan(0)
    expect(writes).toBeLessThanOrEqual(8)
    await same([a, b], hub, src, line(a))
    for (const c of [a, b]) {
      c.collab.close()
      c.client.destroy()
    }
  }, 30_000)

  test('what a copy took in and has not written yet is not put back by the answer to its write before', async () => {
    const c = await load(await bareDocx(BODY))
    tableOp('1.0.0.0', 'rowBelow')(c as unknown as Copy)
    while (c.ed.busy) await sleep(1)
    const put = (text: string) => {
      const p = c.ed.para('1.0.0.0')!
      c.ed.replace(['1.0.0.0'], [{ ...p, runs: [{ t: 'text', text, s: {} }], edited: true }], at('1.0.0.0', 0), { history: false, label: 'collab', want: true })
    }
    put('first')
    const done = c.ed.hold()
    put('second')
    await sleep(30)
    expect(c.ed.busy as boolean).toBe(true)
    expect(line(c)).toContain('[second|b')
    // (and it is converted: it may have another style)
    const asked: unknown[] = []
    const { direct } = c.client
    c.client.direct = ((m: string, ...x: { want?: unknown[] }[]) => (m === 'docx.table' && asked.push(...x[0].want!), (direct as any).call(c.client, m, ...x))) as typeof direct
    done()
    expect(asked).toContain(c.ed.para('1.0.0.0')!.pid)
    while (c.ed.busy) await sleep(1)
    expect(line(c)).toContain('[second|b')
    expect(await xmlOf(await c.client.call('save'))).toContain('second')
    c.client.destroy()
  })

  test('typed in a cell that is merged into another, whose author has another change of the table on its way by then: it stays there too', async () => {
    const hub = new CollabHub()
    const src = await bareDocx(para('One') + table([['a', ''], ['c', 'd']]) + para('End'))
    const wires = [new Wire(hub), new Wire(hub)]
    const cs = [await join(hub, 'Ann', src, 0, wires[0]), await join(hub, 'Bob', src, 0, wires[1])]
    const idle = async () => {
      for (let i = 0; i < 4; i++) {
        await sleep(1)
        await Promise.all(cs.map((c) => c.collab.session.idle()))
      }
    }
    const all = async () => {
      for (let i = 0; i < 6; i++) {
        for (const w of wires) while (w.deliverUp());
        await idle()
        for (const w of wires) while (w.deliverDown());
        await idle()
      }
      expect(cs.map((c) => [c.collab.pending, c.collab.status])).toEqual([[0, 'live'], [0, 'live']])
    }
    await all()
    merge('1.0.0.0', '1.0.1.0')(cs[0])
    type('1.0.1.0', 0, 'X')(cs[1])
    await idle()
    wires[0].deliverUp()
    wires[1].deliverUp()
    wires[0].deliverDown()
    await idle()
    tableOp('1.1.0.0', 'rowBelow')(cs[0])
    await idle()
    // Bob's typing, then more of it, in a cell the change on its way does have
    while (wires[0].deliverDown());
    await idle()
    while (wires[1].deliverDown());
    await idle()
    type('1.1.0.0', 1, 'Y')(cs[1])
    await idle()
    wires[1].deliverUp()
    while (wires[0].deliverDown());
    await all()
    expect(cs.map(line)).toEqual(Array(2).fill('One [a/X;cY|d;|] End'))
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }, 30_000)

  test('tracked cells pasted over a merged cell of several paragraphs: its text is there once, and Undo takes all of the paste back', async () => {
    const body = para('One') + table([['m1', 'k']], { tcPr: (_, c) => (c ? '' : '<w:gridSpan w:val="2"/>') }).replace(para('m1'), para('m1') + para('m2')) + para('End')
    const pasted: Act = (c) => (c.ed.setTracking(true), fill('1.0.0.0', ['A', 'B'])(c))
    for (const first of ['Ann', 'Bob'] as const) {
      await race(body, first, pasted, type('1.0.1.0', 1, 'XYZ'), async (a, b, check) => {
        await check('One [A/Bm1/m2|kXYZ] End')
        a.ed.undo()
        await settle([a, b])
        await check('One [m1/m2|kXYZ] End')
        a.ed.redo()
        await settle([a, b])
        await check('One [A/Bm1/m2|kXYZ] End')
      })
      // (typed in what the paste put in, while that is undone)
      await race(body, first, (c) => c.ed.undo(), type('1.0.0.0', 1, 'XYZ'), (_a, _b, check) => check(`One [m1/m2/${first === 'Ann' ? 'XYZ' : 'AXYZ'}|k] End`), pasted)
    }
  }, 30_000)

  test('cells pasted over a merged cell without tracking: Undo takes all of them back', async () => {
    const body = para('One') + table([['m1', 'k']], { tcPr: (_, c) => (c ? '' : '<w:gridSpan w:val="2"/>') }) + para('End')
    await race(body, 'Ann', (c) => c.ed.undo(), type('1.0.1.0', 1, 'XYZ'), (_a, _b, check) => check('One [m1|kXYZ] End'), fill('1.0.0.0', ['A', 'B']))
  }, 30_000)

  test('typed in a paragraph of a cell that tracked cells were pasted over: Undo of the paste keeps it', async () => {
    const body = para('One') + table([['m1', 'j'], ['a', 'b']]).replace(para('m1'), para('m1') + para('m2') + para('m3')) + para('End')
    await race(
      body,
      'Ann',
      () => {},
      type('1.0.0.1', 1, 'XYZ'),
      async (a, b, check) => {
        a.ed.undo()
        await settle([a, b])
        await check('One [m1/mXYZ2/m3|j;a|b] End')
      },
      (c) => (c.ed.setTracking(true), fill('1.0.0.0', ['A', 'B'], ['C', 'D'])(c)),
    )
  }, 30_000)

  test('tracked cells pasted, typed in another cell at the same moment: Undo of the paste gives the cells back', async () => {
    const body = para('One') + table([['m1', 'j'], ['a', 'b'], ['c', 'd']]).replace(para('m1'), para('m1') + para('m2') + para('m3')) + para('End')
    for (const first of ['Ann', 'Bob'] as const)
      await race(body, first, (c) => (c.ed.setTracking(true), fill('1.0.0.0', ['A', 'B'], ['C', 'D'])(c)), type('1.2.1.0', 1, 'XYZ'), async (a, b, check) => {
        a.ed.undo()
        await settle([a, b])
        for (const c of [a, b]) expect(JSON.stringify(c.st.blocks)).not.toContain('"tc":{')
        await check('One [m1/m2/m3|j;a|b;c|dXYZ] End')
      })
  }, 30_000)

  test('typed in a row whose deletion is rejected: Undo marks the row deleted again and what was typed stays', async () => {
    const reject: Act = (c) => {
      c.ed.input.lastSel = at('1.0.0.0', 0)
      expect(c.ed.review(false)).toBe(1)
    }
    const struck: Act = (c) => (c.ed.setTracking(true), tableOp('1.0.0.0', 'delRow')(c))
    for (const first of ['Ann', 'Bob'] as const)
      await race(
        BODY,
        first,
        reject,
        type('1.0.0.0', 1, 'XYZ'),
        async (a, b, check) => {
          a.ed.undo()
          await settle([a, b])
          for (const c of [a, b]) {
            const [row] = (c.st.blocks[1] as Extract<Block, { t: 'tbl' }>).rows
            expect([row.tc?.k, (row.cells[1].blocks[0] as Paragraph).runs[0].tc?.k]).toEqual(['del', 'del'])
          }
          await check('One [aXYZ|b;c|d] Two End')
        },
        struck,
      )
  }, 30_000)

  test('typed in an empty cell that is merged with others', async () => {
    const body = para('One') + table([['a', '', 'b']]) + para('End')
    for (const first of ['Ann', 'Bob'] as const) {
      await race(body, first, merge('1.0.0.0', '1.0.2.0'), keys('1.0.1.0', 0, 'XYZ'), async (a, b, check) => {
        await check('One [a/b/XYZ] End')
        // each goes back to its cell, or stays in the merged one
        a.ed.undo()
        await settle([a, b])
        await check('One [a|XYZ|b] End')
        a.ed.redo()
        await settle([a, b])
        await check('One [a/b/XYZ] End')
      })
      await race(body, first, merge('1.0.0.0', '1.0.2.0'), all(enter('1.0.1.0', 0), type('1.0.1.1', 0, 'X')), (_a, _b, check) => check('One [a/b//X] End'))
      // (nothing put in it: it is left out as before)
      await race(body, first, merge('1.0.0.0', '1.0.2.0'), type('1.0.0.0', 1, 'X'), (_a, _b, check) => check('One [aX/b] End'))
    }
  }, 30_000)

  test('Enter and typing in an empty cell that is merged with others, and is there again', async () => {
    const body = para('One') + table([['a', '']]) + para('End')
    const back: Act = all(merge('1.0.0.0', '1.0.1.0'), (c) => c.ed.undo())
    for (const first of ['Ann', 'Bob'] as const)
      for (const [bob, cell] of [
        [all(enter('1.0.1.0', 0), keys('1.0.1.1', 0, 'XYZ')), '/XYZ'],
        [enter('1.0.1.0', 0), '/'],
        [all(type('1.0.1.0', 0, 'Z'), enter('1.0.1.0', 0), type('1.0.1.0', 0, 'XY')), 'XY/Z'],
      ] as [Act, string][]) {
        await race(body, first, back, bob, (_a, _b, check) => check(`One [a|${cell}] End`))
        // (its column stays, the other is deleted)
        await race(body, first, all(back, tableOp('1.0.0.0', 'delCol')), bob, (_a, _b, check) => check(`One [${cell}] End`))
        await race(body, first, merge('1.0.0.0', '1.0.1.0'), bob, (_a, _b, check) => check(`One [a/${cell}] End`))
      }
  }, 30_000)

  test('the same text typed over a selection is typing, not a look', async () => {
    const body = '<w:p><w:r><w:t>O</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>ne</w:t></w:r></w:p>' + table([['a', 'b']]) + para('Two') + para('End')
    const again: Act = (c) => opInsertRuns(c.ed, at(0, 1, 0, 3), [[{ t: 'text', text: 'ne', s: {} } as RRun]])
    for (const first of ['Ann', 'Bob'] as const) {
      await race(body, first, remove(at(0, 1, 2, 3)), again, async (a, b, check) => {
        await check('One End')
        expect([boldText(a), boldText(b)]).toEqual(['', ''])
      })
      // (its undo and redo too; a look undone is one)
      await race(body, first, remove(at(0, 1, 2, 3)), all(again, (c) => c.ed.undo(), (c) => c.ed.redo()), (_a, _b, check) => check('One End'))
      await race(body, first, remove(at(0, 1, 2, 3)), all(bold(at(0, 1, 0, 3)), (c) => c.ed.undo()), (_a, _b, check) => check('O End'))
    }
  }, 30_000)

  test('undo and redo by either', async () => {
    const plans: [Act, Act, string, string, string][] = [
      // [Ann's, Bob's, hers undone, his undone too, hers redone after that]
      [tableOp('1.0.0.0', 'rowBelow'), type('1.0.0.0', 1, 'XYZ'), 'One [aXYZ|b;c|d] Two End', 'One [a|b;c|d] Two End', 'One [a|b;|;c|d] Two End'],
      [tableOp('1.0.0.0', 'delRow'), type('1.1.0.0', 1, 'XYZ'), 'One [a|b;cXYZ|d] Two End', 'One [a|b;c|d] Two End', 'One [c|d] Two End'],
      [merge('1.0.0.0', '1.0.1.0'), type('1.0.1.0', 1, 'XYZ'), 'One [a|bXYZ;c|d] Two End', 'One [a|b;c|d] Two End', 'One [a/b;c|d] Two End'],
      [tableOp('1.0.0.0', 'rowBelow'), enter('1.0.0.0', 1), 'One [a/|b;c|d] Two End', 'One [a|b;c|d] Two End', 'One [a|b;|;c|d] Two End'],
    ]
    for (const first of ['Ann', 'Bob'] as const)
      for (const [ann, bob, hers, both, redone] of plans)
        await race(BODY, first, ann, bob, async (a, b, check) => {
          a.ed.undo()
          await settle([a, b])
          await check(hers)
          a.ed.redo()
          await settle([a, b])
          a.ed.undo()
          await settle([a, b])
          await check(hers)
          b.ed.undo()
          await settle([a, b])
          await check(both)
          a.ed.redo()
          await settle([a, b])
          await check(redone)
        })
  }, 30_000)

  test('typed at the same moment as the undo of a paste or a deletion', async () => {
    const undo: Act = (c) => c.ed.undo()
    for (const first of ['Ann', 'Bob'] as const) {
      await race(BODY, first, undo, all(keys(4, 2, 'XYZ'), type(2, 0, 'V')), (_a, _b, check) => check('One [a|b;c|d] VTwoXYZ End'), paste(2, 1))
      await race(BODY, first, undo, all(keys(0, 3, 'XYZ'), type(0, 0, 'V')), (_a, _b, check) => check('VOne [a|b;c|d] TwoXYZ End', false), remove(at(0, 1, 2, 1)))
      // (the paragraph typed in goes again: with a half of the text in it, or empty)
      await race(BODY, first, undo, keys(4, 0, 'XYZ'), (_a, _b, check) => check('One [a|b;c|d] TXYZwo End'), paste(2, 1))
      await race(BODY, first, undo, keys(4, 0, 'XYZ'), (_a, _b, check) => check('One [a|b;c|d] TwoXYZ End'), paste(2, 3))
      await race(BODY, first, undo, keys('1.0.0.0', 1, 'XYZ'), (_a, _b, check) => check('One [aXYZ|b;c|d] Two End'), tableOp('1.0.0.0', 'rowBelow'))
    }
  }, 30_000)

  test('typed in what goes at the same moment as the redo of a deletion', async () => {
    const [twice, redo]: [Act, Act] = [(c) => (remove(at(0, 1, 4, 1))(c), c.ed.undo()), (c) => c.ed.redo()]
    for (const first of ['Ann', 'Bob'] as const) await race(MORE, first, redo, all(keys(1, 1, 'XYZ'), type(0, 3, 'V')), (_a, _b, check) => check('OVXYZwo End'), twice)
  }, 30_000)

  test('Enter in the paragraph, sequenced after the paste or the deletion: no text is there twice, none is lost', async () => {
    await race(BODY, 'Ann', paste(2, 1), all(enter(2, 2), type(3, 0, 'X')), (_a, _b, check) => check('One [a|b;c|d] T [t] w Xo End'))
    await race(BODY, 'Ann', remove(at(0, 1, 2, 1)), all(enter(0, 3), type(1, 0, 'X')), (_a, _b, check) => check('O Xwo End'))
  }, 30_000)

  test('Enter in the paragraph, sequenced before the paste or the deletion: no text is there twice, none is lost', async () => {
    await race(BODY, 'Bob', paste(2, 1), all(enter(2, 2), type(3, 1, 'X')), (_a, _b, check) => check('One [a|b;c|d] T [t] w oX End'))
    await race(BODY, 'Bob', paste(2, 1), (c) => opBackspace(c.ed, at(3, 0)), (_a, _b, check) => check('One [a|b;c|d] T [t] woEnd'))
  }, 30_000)

  test('the text typed in the new half, and in a cell, by both after the merge', async () => {
    for (const first of ['Ann', 'Bob'] as const)
      await race(BODY, first, paste(2, 1), type(2, 3, 'X'), async (a, b, check) => {
        type(4, 3, 'Y')(a)
        type('3.0.0.0', 1, 'Z')(b)
        await settle([a, b])
        await check('One [a|b;c|d] T [tZ] woXY End')
      })
  }, 30_000)

  test('a table in a cell stays as it is', async () => {
    const nested = table([['a', 'b']]).replace('</w:tc>', `${table([['in']])}${para('after')}</w:tc>`)
    for (const first of ['Ann', 'Bob'] as const) await race(para('One') + nested + para('End'), first, tableOp('1.0.1.0', 'rowBelow'), all(type('1.0.0.0', 1, 'X'), type('1.0.1.0', 1, 'Y')), (_a, _b, check) => check('One [aX/[in]/after|bY;|] End'))
  }, 30_000)

  test('an op without the new fields gives what it did, one with nonsense in them is no error', async () => {
    const t = new DocxCollab(null as unknown as DocumentClient)
    const p = (pid: number, text: string): Paragraph => ({ t: 'p', pid, ps: {}, runs: [{ t: 'text', text, s: {} }] }) as unknown as Paragraph
    const typed: DocxOp = { t: 'text', pid: 1, at: 1, del: 0, ins: [{ t: 'text', text: 'X', s: {} }] as never }
    const old: DocxOp = { t: 'blocks', before: [{ p: 1 }], prev: null, next: [p(1, 'T'), p(9, 'wo')], set: [1] }
    expect(t.transform(old, typed)).toBe(old)
    expect(t.transform(typed, old)).toBe(typed)
    // each as if it was not said, all of `moved` where a part of it is wrong
    const bad = (o: object) => ({ ...old, ...o }) as unknown as DocxOp
    for (const moved of [5, [5], [null], [[1, 0, 'x', 1, 0]], [[1, 0, 1, 1]], [[1, -1, 0, 1, 0]], [[1, 2, 1, 1, 0]], [[1, 0, 9e15, 1, 0]], [[1, 0, 0, 1, 7]], [[1, 0, 2, 1, 0]], [[1, 0, 1, 77, 0]], [[1, 0, 1, 1, 0], [1, 0, 1, 9, 0]], [[1, 0, 1, 1, 0], [1, 1, 2, 1, 0]], [[1, 0, 1, 1, 0], [2, 0, 1, 9, 0]]]) {
      const op = bad({ moved })
      expect(t.transform(op, typed)).toBe(op)
      expect(t.transform(typed, op)).toBe(typed)
    }
    expect(t.transform(typed, bad({ moved: [[1, 0, 1, 1, 0], [1, 1, 3, 9, 0]] }))).toMatchObject({ pid: 1, at: 1 })
    // a paragraph the op doesn't replace, into one that isn't there
    const other = { ...typed, pid: 2, at: 0 } as DocxOp
    expect(t.transform(other, bad({ moved: [[2, 0, 1, 999, 0]] }))).toBe(other)
  }, 30_000)

  // (#489: two undos at the same moment, one of a join, one of a deletion across a table)
  test('a paragraph both bring back is not in a change twice', () => {
    const p = (pid: number, text: string) => ({ t: 'p', pid, ps: {}, runs: [{ t: 'text', text, s: {} }] }) as unknown as Paragraph
    const t = new DocxCollab(null as unknown as DocumentClient)
    const split = { t: 'paras', before: [1], next: [p(1, 'C'), p(4, 'E')], base: ['CE'] } as unknown as DocxOp
    const back = { t: 'blocks', before: [{ p: 1 }], prev: null, next: [p(1, 'A'), p(3, 'C'), p(4, 'E')], set: [1], moved: [[1, 0, 1, 3, 0], [1, 1, 2, 4, 0]] } as unknown as DocxOp
    const later = { t: 'blocks', before: [{ p: 1 }, { p: 3 }, { p: 4 }], prev: null, next: [p(1, 'CE')], set: [1], moved: [[1, 0, 1, 1, 0], [4, 0, 1, 1, 1]] } as unknown as DocxOp
    for (const op of [back, later]) {
      const { before, next } = t.transform(op, split) as Extract<DocxOp, { t: 'blocks' }>
      for (const pids of [before.map((k) => ('p' in k ? k.p : 0)), next.map((b) => (b as Paragraph).pid!)]) expect(pids).toEqual([...new Set(pids)])
    }
  })

  test('cells said to be merged that are not: ignored, by every copy', async () => {
    const cell = (...blocks: Paragraph[]) => ({ blocks, colSpan: 1, rowSpan: 1, borders: {}, pad: [0, 0, 0, 0] })
    const p = (pid: number) => ({ t: 'p', pid, ps: {}, runs: [{ t: 'text', text: `p${pid}`, s: {} }] }) as unknown as Paragraph
    const op = (o: object) => ({ t: 'blocks', before: [{ tid: 9 }], prev: null, next: [{ t: 'tbl', tid: 9, cols: [50, 50], rows: [{ cells: [cell(p(5)), cell(p(6))] }] }], cells: true, gone: [7, 8], ...o }) as unknown as Extract<DocxOp, { t: 'blocks' }>
    const into = (x: unknown, o = {}) => [...toldBy(op({ into: x, ...o })).into.values()]
    expect(into([[7, 5], [8, 6, 'p8']])).toEqual([[7, 5], [8, 6, 'p8']])
    // not a pair of ids, itself, twice, in a circle, from or to one that isn't there, one that stays
    expect(into([null, 5, {}, [7], [7, 5, 6], ['7', 5], [7, null], [7.5, 5], [5, 5], [7, 7], [7, 8], [8, 7], [3, 5], [7, 3], [5, 6], [8, 5], [8, 6]])).toEqual([[8, 5]])
    for (const x of [null, 5, 'ab', { length: 3 }]) expect(into(x, { gone: x, set: x, moved: x })).toEqual([])
    const t = new DocxCollab(null as unknown as DocumentClient)
    for (const x of [[null], [[5, 5]], [[7]]]) for (const prior of [{ t: 'text', pid: 7, at: 0, del: 0, ins: [] }, { t: 'paras', before: [7], next: [p(7)], base: ['p7'] }] as unknown as DocxOp[]) {
      expect(t.transform(op({ into: x }), prior)).toMatchObject({ gone: [7, 8] })
      expect(t.transform(prior, op({ into: x }))).not.toHaveProperty('into')
    }

    const hub = new CollabHub()
    const src = await bareDocx(BODY)
    const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
    await settle([a, b])
    const eve = hub.connect(() => {})
    eve.receive({ t: 'hello', room: 'd', user: { name: 'Eve' }, rev: OPS_REV })
    const tbl = a.st.blocks[1] as Extract<Block, { t: 'tbl' }>
    const [one, two] = tbl.rows[0].cells.map((c) => (c.blocks[0] as Paragraph).pid!)
    const say = async (id: string, o: object) => {
      eve.receive(decode(encode({ t: 'ops', id, base: hub.rooms.get('d')!.seq, ops: [{ t: 'blocks', before: [{ tid: tbl.tid, item: tbl.item }], prev: null, next: [tbl], cells: true, ...o }] })))
      await sleep(20)
      await settle([a, b])
    }
    await say('1', { into: Array(12).fill([one, one]) })
    await say('2', { into: [null, [one, two], [two, one], [one, 1e6]], gone: [one, two], moved: [[one, 0, 1, 999, 0]] })
    await same([a, b], hub, src, 'One [a|b;c|d] Two End')
    for (const c of [a, b]) {
      c.collab.close()
      c.client.destroy()
    }
  }, 30_000)
})

describe('a change of several blocks waits, and someone puts a table between them and takes it out again', () => {
  const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
  const cases: [string, string, (ed: DocxEditor) => void, string][] = [
    ['a deletion across tables', para('X') + para('PA') + table([['t']]) + table([['v']]) + para('PC') + para('End'), (ed) => opDelete(ed, at(1, 1, 3, 1)), 'X PC End'],
    [
      'a deletion across tables, then its paragraph joined to the one before',
      para('X') + para('PA') + table([['t']]) + table([['v']]) + para('PC') + para('End'),
      (ed) => {
        opDelete(ed, at(1, 1, 3, 1))
        opBackspace(ed, at(1, 0))
      },
      'XPC End',
    ],
  ]
  for (const [name, body, change, want] of cases)
    test(name, async () => {
      const hub = new CollabHub()
      const src = await bareDocx(body)
      const [wa, wb] = [new Wire(hub), new Wire(hub)]
      const [a, b] = [await join(hub, 'Ann', src, 0, wa), await join(hub, 'Bob', src, 0, wb)]
      const all = [a, b]
      /** the messages of one way and copy, as far as there are any */
      const pass = async (w: Wire, way: 'deliverUp' | 'deliverDown') => {
        for (let i = 0; i < 5; i++) {
          while (w[way]());
          await sleep(2)
          await Promise.all(all.map((c) => c.collab.session.idle()))
        }
      }
      for (let i = 0; i < 3; i++) for (const w of [wa, wb]) (await pass(w, 'deliverUp'), await pass(w, 'deliverDown'))
      expect(all.map((c) => c.collab.status)).toEqual(['live', 'live'])

      const spare = { ...a.st.blocks[2], tid: 900, item: undefined } as Block
      // Ann takes a table out: that is on its way. What she does next waits for the answer
      a.ed.replaceBlocks(2, 1, [], null)
      await sleep(2)
      await a.collab.session.idle()
      change(a.ed)
      expect(a.collab.pending).toBeGreaterThan(1)
      expect(wa.up.length).toBe(1)
      b.ed.replaceBlocks(3, 0, [spare], null)
      await pass(wb, 'deliverUp')
      await pass(wb, 'deliverDown')
      // (he has not seen yet that the table before it is gone)
      await pass(wa, 'deliverUp')
      b.ed.replaceBlocks(3, 1, [], null)
      await pass(wb, 'deliverUp')
      await pass(wa, 'deliverDown')
      for (let i = 0; i < 3; i++) for (const w of [wa, wb]) (await pass(w, 'deliverUp'), await pass(w, 'deliverDown'))
      expect(all.map((c) => c.collab.pending)).toEqual([0, 0])
      await same(all, hub, src, want)
      for (const c of all) {
        c.collab.close()
        c.client.destroy()
      }
    }, 30_000)
})
