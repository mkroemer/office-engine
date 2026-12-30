/** a cell whose paragraphs someone replaced, and a change or an Undo of its table made without knowing (#1129) */
import { afterEach, expect, test } from 'bun:test'
import { CollabHub, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText } from '../src/react/edit/rich'
import { Wire } from './collab-fuzz-lib'
import { bareDocx, para, table } from './docx-builder'
import { load } from './docx-table-harness'

const sel = (a: string, o: number, f = a, q = o) => ({ a: { pa: a, o }, f: { pa: f, o: q } })
const text = (b: any): string => (b.t === 'p' ? runsText(b.runs) : b.rows.map((r: any) => r.cells.map((c: any) => c.blocks.map(text).join('¶')).join(',')).join('/'))

const open: { collab: { close(): void }; close(): void }[] = []
afterEach(() => open.splice(0).forEach((x) => (x.collab.close(), x.close())))

async function room(rows: string[][], names = ['Ann', 'Bob']) {
  const [src, hub] = [await bareDocx(para('one') + para('two') + table(rows) + para('End')), new CollabHub()]
  const join = async (name: string) => {
    const [x, wire] = [await load(src), new Wire(hub)]
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
    const c = { ...x, wire, collab: startCollab(x.client, { transport: wire, room: 'd', user: { name } }) }
    open.push(c)
    return c
  }
  const all = await Promise.all(names.map(join))
  const pass = async (...who: typeof all) => {
    for (let i = 0; i < 25; i++) for (const x of who) {
      await new Promise((r) => setImmediate(r))
      await x.collab.session.idle()
      await x.settle()
      while (x.wire.deliverUp() || x.wire.deliverDown());
    }
  }
  await pass(...all)
  /** the table, the same for everyone, for whoever joins now and in their files */
  const shows = async () => {
    await pass(...all)
    const late = await join('Late')
    await pass(...all, late)
    const seen = await Promise.all([...all, late].flatMap((x) => [x.st.blocks[2], x.reopen().then((r) => r.blocks[2])]).map(async (b) => text(await b)))
    expect(new Set(seen).size).toBe(1)
    return seen[0]
  }
  return { all, pass, shows }
}
type Copy = Awaited<ReturnType<typeof load>>

/** pastes the two paragraphs above the table over a cell and takes the break out again: no paragraph of it is one it had */
async function rewrite(x: Copy, cell: string, sync: () => Promise<void>) {
  const clip = new Map<string, string>()
  const data = { files: [], getData: (k: string) => clip.get(k) ?? '', setData: (k: string, v: string) => clip.set(k, v) } as any
  x.ed.copy((x.ed.input.lastSel = sel('0', 0, '1', 3)), data, false)
  const [ri, ci] = cell.split('.').slice(1).map(Number)
  const p = (x.st.blocks[2] as any).rows[ri].cells[ci].blocks[0]
  x.ed.pasteRich((x.ed.input.lastSel = sel(`${cell}.0`, 0, `${cell}.0`, plen(p.runs))), data)
  await sync()
  opBackspace(x.ed, sel(`${cell}.1`, 0))
  await sync()
}
const command = (x: Copy, at: string, kind: Parameters<Copy['ed']['tableOp']>[0] | 'merge', to = at) => {
  x.ed.input.lastSel = sel(at, 0, to, 0)
  if (kind === 'merge') x.ed.mergeCells()
  else x.ed.tableOp(kind)
}

const CASES = [
  // [what Ann does, where, to where, the cell Bob writes anew, its text, the table then]
  ['rowBelow', '2.1.0.0', '2.1.0.0', '2.0.0', 'Price', 'onetwo,Qty/ten,two/,'],
  ['rowAbove', '2.0.0.0', '2.0.0.0', '2.1.1', 'two', ',/Price,Qty/ten,onetwo'],
  ['colRight', '2.0.0.0', '2.0.0.0', '2.0.0', 'Price', 'onetwo,,Qty/ten,,two'],
  ['delRow', '2.1.0.0', '2.1.0.0', '2.0.0', 'Price', 'onetwo,Qty'],
  ['merge', '2.0.0.0', '2.0.1.0', '2.0.0', 'Price', 'onetwo¶Qty/ten,two'],
  ['merge', '2.0.0.0', '2.0.1.0', '2.0.1', 'Qty', 'Price¶onetwo/ten,two'],
  ['merge', '2.0.0.0', '2.0.1.0', '2.0.1', '', 'Price¶onetwo/ten,two'],
] as const

test.each(CASES)('%s at %s to %s while %s is written anew', async (kind, at, to, cell, was, after) => {
  const r = await room([['Price', was === '' ? '' : 'Qty'], ['ten', 'two']])
  const [ann, bob] = r.all
  command(ann, at, kind, to) // not sent yet
  await rewrite(bob, cell, () => r.pass(bob))
  expect(await r.shows()).toBe(after)
})

// (a row above moves the cells down, and Bob would write another)
test.each(CASES.filter(([kind, , , cell]) => kind !== 'rowAbove' && cell !== '2.0.1'))('Undo of %s at %s to %s keeps what was written anew in %s since', async (kind, at, to, cell) => {
  const r = await room([['Price', 'Qty'], ['ten', 'two']])
  const [ann, bob] = r.all
  command(ann, at, kind, to)
  await r.pass(ann, bob)
  await rewrite(bob, cell, () => r.pass(ann, bob))
  ann.ed.undo()
  expect(await r.shows()).toBe('onetwo,Qty/ten,two')
  ann.ed.redo()
  expect(await r.shows()).toContain('onetwo')
})

test('an added row someone wrote anew in is not taken back by Undo', async () => {
  const r = await room([['Price'], ['ten']])
  const [ann, bob] = r.all
  command(ann, '2.1.0.0', 'rowBelow')
  await r.pass(ann, bob)
  opInsert(bob.ed, sel('2.2.0.0', 0), 'new')
  await r.pass(ann, bob)
  await rewrite(bob, '2.2.0', () => r.pass(ann, bob))
  ann.ed.undo()
  expect(await r.shows()).toBe('Price/ten/onetwo')
})

test('with changes tracked: Enter and Backspace before the text, then typing', async () => {
  const r = await room([['Price'], ['ten']])
  const [ann, bob] = r.all
  command(ann, '2.1.0.0', 'rowBelow')
  bob.ed.setTracking(true)
  opEnter(bob.ed, sel('2.0.0.0', 0))
  await r.pass(bob)
  opBackspace(bob.ed, sel('2.0.0.1', 0))
  await r.pass(bob)
  opInsert(bob.ed, sel('2.0.0.0', 0), 'NEW ')
  await r.pass(bob)
  expect(await r.shows()).toBe('NEW Price/ten/')
})

test('Undo of one\'s own unsent steps, made again after another\'s, takes back each', async () => {
  const r = await room([['Price', 'Qty'], ['ten', 'two']])
  const [ann, bob] = r.all
  command(ann, '2.1.0.0', 'rowBelow')
  await r.pass(ann, bob)
  command(ann, '2.1.0.0', 'colRight')
  await rewrite(ann, '2.0.0', async () => {})
  opInsert(bob.ed, sel('2.1.1.0', 0), 'B')
  await r.pass(bob)
  await r.pass(ann, bob)
  // (the paste and the Backspace, then the column, then the row)
  for (const table of ['one¶two,,Qty/ten,,Btwo/,,', 'Price,,Qty/ten,,Btwo/,,', 'Price,Qty/ten,Btwo/,', 'Price,Qty/ten,Btwo']) {
    ann.ed.undo()
    expect(await r.shows()).toBe(table)
  }
})

test('with changes tracked, Undo of a column taken out is whole after its header was written anew', async () => {
  const r = await room([['Price', 'Qty'], ['ten', 'two']])
  const [ann, bob] = r.all
  ann.ed.setTracking(true)
  command(ann, '2.0.1.0', 'delCol')
  await r.pass(ann, bob)
  await rewrite(bob, '2.0.0', () => r.pass(ann, bob))
  ann.ed.undo()
  expect(await r.shows()).toBe('onetwo,Qty/ten,two')
  const marked = (ann.st.blocks[2] as any).rows.flatMap((row: any) => row.cells.filter((c: any) => c.tc || c.blocks.some((p: any) => p.runs.some((x: any) => x.tc?.k === 'del'))))
  expect(marked).toEqual([])
})

test.each([true, false])('a row deleted, taken back twice and made again (written in meanwhile: %p)', async (meanwhile) => {
  const r = await room([['Price'], ['ten']])
  const [ann, bob] = r.all
  command(ann, '2.1.0.0', 'rowBelow')
  await r.pass(ann, bob)
  opInsert(bob.ed, sel('2.2.0.0', 0), 'bobs')
  await r.pass(ann, bob)
  if (meanwhile) command(ann, '2.2.0.0', 'delRow')
  await rewrite(bob, '2.2.0', () => r.pass(bob))
  await r.pass(ann, bob)
  if (!meanwhile) command(ann, '2.2.0.0', 'delRow')
  ann.ed.undo()
  ann.ed.undo()
  await r.pass(ann, bob)
  ann.ed.redo()
  expect(await r.shows()).toBe('Price/ten')
})

/** one person changes the table's shape, the others write: what nobody took out is there at the end, and nothing else */
test('random: rows and columns added while cells are written anew', async () => {
  const KINDS = ['type', 'type', 'type', 'enter', 'back', 'paste', 'paste', 'back', 'rowAbove', 'rowBelow', 'colLeft', 'colRight'] as const
  const tokens = (s: string): string[] => s.match(/~\d+;/g) ?? []
  for (let seed = 0; seed < 100; seed++) {
    let s = (seed * 2654435761) >>> 0 || 1
    const rnd = (n: number) => ((s = (Math.imul(s ^ (s >>> 15), 2246822519) + 374761393) >>> 0) >>> 8) % n
    const r = await room([['~1;', '~2;'], ['~3;', '~4;']], ['Ann', 'Bob', 'Cat'].slice(0, 2 + rnd(2)))
    const [typed, removed, offline] = [new Set(['~1;', '~2;', '~3;', '~4;']), new Set<string>(), new Set<(typeof r.all)[number]>()]
    let n = 4
    for (let i = 8 + rnd(14); i > 0; i--) {
      const x = r.all[rnd(r.all.length)]
      if (!rnd(5) && !offline.delete(x)) offline.add(x)
      let kind: (typeof KINDS)[number] = KINDS[rnd(KINDS.length)]
      if (x !== r.all[0] && /row|col/.test(kind)) kind = 'type'
      const t = x.st.blocks[2] as any
      const ri = rnd(t.rows.length)
      const ci = rnd(t.rows[ri].cells.length)
      const blocks = t.rows[ri].cells[ci].blocks
      const pi = rnd(blocks.length)
      const [cell, pa, end] = [`2.${ri}.${ci}`, `2.${ri}.${ci}.${pi}`, plen(blocks[pi].runs)]
      const was = tokens(text(t))
      const caret = (x.ed.input.lastSel = sel(pa, 0))
      if (kind === 'type') {
        typed.add(`~${++n};`)
        opInsert(x.ed, sel(pa, rnd(2) ? end : 0), `~${n};`)
      } else if (kind === 'enter') opEnter(x.ed, caret)
      else if (kind === 'back') opBackspace(x.ed, sel(`${cell}.${Math.min(1, blocks.length - 1)}`, 0))
      else if (kind === 'paste') await rewrite(x, cell, async () => {})
      else command(x, pa, kind as 'rowBelow')
      await x.settle()
      const now = tokens(text(x.st.blocks[2]))
      for (const k of was) if (!now.includes(k)) removed.add(k)
      if (rnd(2)) await r.pass(...r.all.filter((q) => !offline.has(q)))
    }
    const end = tokens(await r.shows())
    expect({ seed, lost: [...typed].filter((k) => !removed.has(k) && !end.includes(k)), back: end.filter((k) => removed.has(k)) }).toEqual({ seed, lost: [], back: [] })
    open.splice(0).forEach((x) => (x.collab.close(), x.close()))
  }
}, 120_000)
