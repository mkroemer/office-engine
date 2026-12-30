/**
 * Folding in a room, at random (#197): two copies and one that joins from a snapshot at some moment hide, unhide, fold,
 * open, filter, sort, insert and delete rows, undo and redo. After each step all copies save the same rows and have the
 * same digest. What folding found of a row is known only to the copies that saw it: nothing they do with an operation
 * may turn on it. `SEEDS=500 bun test ./test/collab-xlsx-folds.test.ts` for a long run.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { getLocalHistory } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { foldGroup, foldLevel, groupsOf } from '../src/core/xlsx/outline'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, unzip } from './xlsx-builder'

const SEEDS = Number(process.env.SEEDS ?? 4)
const FIRST = Number(process.env.FIRST_SEED ?? 1)
const STEPS = 30

const cell = (r: number, v: string, n: number) => `<c r="A${r}" t="inlineStr"><is><t>${v}</t></is></c><c r="B${r}"><v>${n}</v></c>`
const LEVELS = [0, 1, 1, 2, 2, 1, 0, 1, 1, 1, 0, 0]
const source = () =>
  book({
    sheets: [
      {
        name: 'S',
        rows:
          `<row r="1">${cell(1, 'head', 0)}</row>` +
          LEVELS.map((level, i) => `<row r="${i + 2}"${level ? ` outlineLevel="${level}"` : ''}>${cell(i + 2, ['keep', 'out', 'other'][(i * 7) % 3], (i * 5) % 11)}</row>`).join(''),
        tail: '<autoFilter ref="A1:B13"/>',
      },
    ],
  })

type Copy = { client: DocumentClient; collab: Collab; name: string }
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function join(hub: CollabHub, name: string, src: Blob, base = 0): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name }, base })
  for (let i = 0; i < 1000 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(2)
  await client.call('xlsx.load', 0)
  return { client, collab, name }
}

async function settle(copies: Copy[]) {
  for (let i = 0; i < 2000; i++) {
    await sleep(2)
    await Promise.all(copies.map((c) => c.collab.session.idle()))
    if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error(`did not settle: ${copies.map((c) => c.collab.status)}`)
}

/** what the saved file says of its rows: hidden, collapsed, level and cells (a row that says nothing apart) */
async function saved(c: Copy): Promise<string> {
  const xml = await (await unzip((await c.client.call('save')) as Blob)).text('xl/worksheets/sheet1.xml')
  return [...xml.matchAll(/<row ([^>]*?)(?:\/>|>(.*?)<\/row>)/g)]
    .map(([, attrs, cells = '']) => {
      const of = (name: string) => new RegExp(`\\b${name}="([^"]*)"`).exec(attrs)?.[1]
      const text = [...cells.matchAll(/<(?:t|v)(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join(',')
      const says = `${of('hidden') ? 'h' : ''}${of('collapsed') ? 'c' : ''}${of('outlineLevel') ?? ''}${text ? ` ${text}` : ''}`
      return says && `${of('r')}:${says}`
    })
    .filter(Boolean)
    .join('; ')
}

function random(seed: number) {
  let s = (seed * 2654435761) % 2147483647 || 1
  return (n: number) => {
    s = (s * 48271) % 2147483647
    return s % n
  }
}

/** a room of two, a third that joins at some step; `inOrder`: only the latest step is taken back, so that all can be */
async function run(seed: number, inOrder: boolean) {
  const n = random(seed)
  const hub = new CollabHub()
  const src = await source()
  const copies = [await join(hub, 'A', src), await join(hub, 'B', src)]
  await settle(copies)
  // (a snapshot lets the room forget the steps before it: what can all be taken back is what came after)
  let start = ''
  const joinAt = 1 + n(STEPS - 5)
  const done: Copy[] = []
  const undone: Copy[] = []
  const said: string[] = []
  /** the steps each copy still counts from before the join */
  const held = new Map<Copy, number>()
  const history = (c: Copy) => getLocalHistory(c.client)?.undo ?? 0
  const sheetOp = (c: Copy, op: SheetOp) => c.client.call('xlsx.sheetOp', 0, op)
  const same = async (what: string) => {
    const rows = await Promise.all(copies.map(saved))
    const digests = await Promise.all(copies.map((c) => c.client.direct('collab.digest')))
    for (let i = 1; i < copies.length; i++) {
      expect(`${what} ${copies[i].name}: ${rows[i]}`).toBe(`${what} ${copies[i].name}: ${rows[0]}`)
      expect(`${what} ${copies[i].name}: ${digests[i]}`).toBe(`${what} ${copies[i].name}: ${digests[0]}`)
    }
  }

  /** a step the room does not take back, said to the one who asked: the others are not told of anything */
  let refusals = 0
  const refused = (e: Error) => {
    if (!/they stay|cannot|can't/i.test(e.message)) throw e
    refusals++
  }

  for (let step = 0; step < STEPS; step++) {
    if (step === joinAt) {
      const server = await DocumentClient.open(src, { worker: false })
      const snap = decode<any>(encode(await compact(server, { batches: hub.rooms.get('x')!.log })))
      expect(hub.snapshot('x', snap)).toBeTruthy()
      copies.push(await join(hub, 'C', (await server.call('save')) as Blob, snap.seq))
      await settle(copies)
      await same(`seed ${seed}, joined (${said.join(' ')})`)
      start = await saved(copies[0])
      done.length = undone.length = 0
      refusals = 0
      said.push('(C joins)')
      for (const x of copies) held.set(x, history(x))
    }
    const c = copies[n(copies.length)]
    const was = await saved(copies[0])
    const before = history(c)
    let kind = n(11)
    // (rows deleted in a room come back empty when that is undone: the start is not reached again after one)
    if (inOrder && kind === 7) kind = 6
    const at = 1 + n(11)
    let what = ''
    if (kind <= 1) {
      // a group or a level folded or opened, as the margin says it
      const o = await c.client.call('xlsx.outline', 0)
      const groups = o ? groupsOf(o.rows, o.below) : []
      if (!o || !groups.length) continue
      const open = !!n(2)
      const f = n(4) ? foldGroup(o.rows, groups, groups[n(groups.length)], open) : foldLevel(o.rows, groups, 1 + n(3))
      what = f.hide.length ? 'fold' : 'open'
      await sheetOp(c, { op: 'outline', axis: 'rows', ...f })
    } else if (kind === 2) {
      what = `hide${at}`
      await sheetOp(c, { op: 'hideRows', a: at, b: at + n(3), hidden: true })
    } else if (kind === 3) {
      what = `unhide${at}`
      await sheetOp(c, { op: 'hideRows', a: at, b: at + n(3), hidden: false })
    } else if (kind === 4) {
      what = 'filter'
      await sheetOp(c, { op: 'filter', range: { r0: 0, c0: 0, r1: 12, c1: 1 } })
      await sheetOp(c, { op: 'filterBy', col: 0, shown: n(2) ? ['keep'] : ['keep', 'out'] })
    } else if (kind === 5) {
      what = 'unfilter'
      await sheetOp(c, { op: 'filter', range: null })
    } else if (kind === 6) {
      what = `insert${at}`
      await sheetOp(c, { op: 'insertRows', at, n: 1 + n(2) })
    } else if (kind === 7) {
      what = `delete${at}`
      await sheetOp(c, { op: 'deleteRows', at, n: 1 + n(2) })
    } else if (kind === 8) {
      what = 'sort'
      await sheetOp(c, { op: 'sort', range: { r0: 1, c0: 0, r1: 12, c1: 1 }, col: n(2), desc: !!n(2) })
    } else if (kind === 9) {
      const by = inOrder ? done.pop() : c
      if (!by) continue
      what = `undo(${by.name})`
      await by.client.call('xlsx.undo').catch(refused)
      if (inOrder) undone.push(by)
    } else {
      const by = inOrder ? undone.pop() : c
      if (!by) continue
      what = `redo(${by.name})`
      await by.client.call('xlsx.redo').catch(refused)
      if (inOrder) done.push(by)
    }
    await settle(copies)
    said.push(kind >= 9 ? what : `${c.name}:${what}`)
    if (kind < 9 && history(c) > before) {
      for (let i = before; i < history(c); i++) done.push(c)
      undone.length = 0
    }
    await same(`seed ${seed} (${said.join(' ')})`)
    // an edit that is no step here, or a step the room let go of: not all there was can be taken back
    if (kind < 9 && history(c) <= before && (await saved(copies[0])) !== was) refusals++
    if (start) for (const x of copies) if (history(x) !== held.get(x)! + done.filter((by) => by === x).length) refusals++
  }

  if (inOrder) {
    for (let by = done.pop(); by; by = done.pop()) {
      const had = history(by)
      await by.client.call('xlsx.undo').catch(refused)
      await settle(copies)
      if (had - history(by) !== 1) refusals++
      await same(`seed ${seed}, undoing all (${said.join(' ')})`)
    }
    if (!refusals) {
      checked++
      expect(`seed ${seed}: ${await saved(copies[0])} (${said.join(' ')})`).toBe(`seed ${seed}: ${start} (${said.join(' ')})`)
    }
  }
  for (const c of copies) c.collab.close()
}

/** how many runs took everything back, and compared the rows with those at the join */
let checked = 0

describe('folding in a room with a copy that joins from a snapshot', () => {
  for (const inOrder of [true, false])
    test(`${SEEDS} random rooms, ${inOrder ? 'the latest step taken back first: all of it undone gives what there was at the join' : 'each taking back its own steps'}`, async () => {
      for (let seed = FIRST; seed < FIRST + SEEDS; seed++) await run(seed, inOrder)
      // (with few seeds too: the check of the start is not to be skipped by all of them, so more are taken until one is not)
      for (let seed = FIRST + SEEDS; inOrder && !checked && seed < FIRST + SEEDS + 40; seed++) await run(seed, true)
      if (inOrder) expect(checked).toBeGreaterThan(0)
      if (inOrder && process.env.SEEDS) console.log(`${checked} of ${SEEDS} rooms taken back to the join`)
    }, SEEDS * 20_000)
})
