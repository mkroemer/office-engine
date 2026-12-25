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

async function join(hub: CollabHub, name: string, src: Blob, base = 0) {
  const x = await load(src)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const wire = { ms: 1 }
  const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name }, base })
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

  for (const [name, bob, want] of BETWEEN)
    test(`deleted across a table and paragraphs, ${name}`, async () => {
      for (const first of ['Ann', 'Bob'] as const) await race(MORE, first, remove(at(0, 1, 4, 1)), bob, (_a, _b, check) => check(want))
    }, 30_000)

  test('typed in a paragraph with a page break in it, which goes', async () => {
    const body = para('One') + '<w:p><w:r><w:t>Mi</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>dd</w:t></w:r></w:p>' + table([['a']]) + para('Two') + para('End')
    for (const first of ['Ann', 'Bob'] as const)
      for (const part of [1, 2]) await race(body, first, remove(at(0, 1, 4, 1)), keys(part, 1, 'XYZ'), (_a, _b, check) => check('OXYZwo End'))
  }, 30_000)

  test('Enter in a paragraph that goes, and typing after it', async () => {
    await race(MORE, 'Ann', remove(at(0, 1, 4, 1)), all(enter(1, 1), type(2, 0, 'X')), (_a, _b, check) => check('Owo Xid End'))
    const bob = all(type(3, 1, 'X'), enter(3, 2), type(4, 0, 'Y'))
    await race(MORE, 'Ann', remove(at(0, 1, 4, 1)), bob, (_a, _b, check) => check('OXwo Ynd End'))
    // (the deletion ends at a paragraph it did not find there, as before)
    await race(MORE, 'Bob', remove(at(0, 1, 4, 1)), bob, (_a, _b, check) => check('OXwo Ynd Two End'))
  }, 30_000)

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
    await race(BODY, 'Ann', paste(2, 1), all(enter(2, 2), type(3, 0, 'X')), (_a, _b, check) => check('One [a|b;c|d] T X [t] wo End'))
    await race(BODY, 'Ann', remove(at(0, 1, 2, 1)), all(enter(0, 3), type(1, 0, 'X')), (_a, _b, check) => check('Owo X End'))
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

  test('cells said to be merged that are not: ignored, by every copy', async () => {
    const cell = (...blocks: Paragraph[]) => ({ blocks, colSpan: 1, rowSpan: 1, borders: {}, pad: [0, 0, 0, 0] })
    const p = (pid: number) => ({ t: 'p', pid, ps: {}, runs: [{ t: 'text', text: `p${pid}`, s: {} }] }) as unknown as Paragraph
    const op = (o: object) => ({ t: 'blocks', before: [{ tid: 9 }], prev: null, next: [{ t: 'tbl', tid: 9, cols: [50, 50], rows: [{ cells: [cell(p(5)), cell(p(6))] }] }], cells: true, gone: [7, 8], ...o }) as unknown as Extract<DocxOp, { t: 'blocks' }>
    const into = (x: unknown, o = {}) => [...toldBy(op({ into: x, ...o })).into]
    expect(into([[7, 5], [8, 6]])).toEqual([[7, 5], [8, 6]])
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
