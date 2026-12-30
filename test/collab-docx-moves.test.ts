/**
 * Rooms in which tracked moves are reviewed while the others review them too, type, split, join, delete, undo and redo,
 * by the seeded fuzzer (test/collab-fuzz-lib.ts; its DOCX driver's `moves` file): three replicas, connections that drop
 * and come back, and replicas that join from a server snapshot. Every copy shows and saves the same, and the moved text
 * is neither lost nor doubled.
 *
 *   MOVE_SEEDS=2000 MOVE_FROM=1 bun test test/collab-docx-moves.test.ts    more seeds
 *   MOVE_SEED=17 bun test test/collab-docx-moves.test.ts                   one seed, shrunk
 */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { formatFailure, runSeed, runTrace, shrink, type Action, type Ev } from './collab-fuzz-lib'
import './collab-fuzz-docx'

const env = (k: string) => process.env[k]
const one = env('MOVE_SEED') !== undefined ? Number(env('MOVE_SEED')) : undefined
const first = Number(env('MOVE_FROM') ?? 1)
const seeds = one !== undefined ? [one] : Array.from({ length: Number(env('MOVE_SEEDS') ?? 60) }, (_, i) => first + i)

const realNow = Date.now
beforeAll(() => {
  let t = Date.UTC(2026, 11, 1)
  Date.now = () => (t += 1)
})
afterAll(() => {
  Date.now = realNow
})

test(`${seeds.length} seeds: moves reviewed in a room are neither lost nor doubled`, async () => {
  const failures: string[] = []
  const count: Record<string, number> = {}
  for (const seed of seeds) {
    const f = await runSeed('docx', seed, { ops: 14, clients: 3, base: 'moves', snapshots: seed % 4 === 0 })
    if (!f) continue
    count[f.kind] = (count[f.kind] ?? 0) + 1
    if (failures.length < 4) failures.push(formatFailure(env('MOVE_NOSHRINK') ? f : await shrink(f)))
  }
  if (failures.length) console.log(JSON.stringify(count) + '\n\n' + failures.join('\n\n'))
  expect(count).toEqual({})
}, 900_000)

/**
 * A paragraph with points between its runs (bookmarks here, no move), split by Enter and typed in by one while another
 * accepts the deletion between them. Which copy had written the paragraph again by then differs, and with it the count
 * of the points before each run: runs of two source runs were one run on some copies and two on others.
 */
test('a bookmark around a tracked deletion, Enter and typing while another accepts it: every copy saves the same', async () => {
  const act = (who: number, a: Action): Ev => ({ k: 'act', who, a })
  const events = [act(1, { fam: 'enter', p: 819, o: 551 }), act(1, { fam: 'type', p: 651, o: 547, text: 't6' }), act(2, { fam: 'move', p: 1, o: 820, accept: true })]
  const f = await runTrace('docx', events, 3, 1, undefined, new Set(), 'plain')
  // (the count of capitals is the moves file's: here the deleted ones are accepted away)
  const broken = f && [f.kind, ...f.also.map((x) => x.split(':')[0])].filter((k) => k !== 'loss')
  expect(broken ?? []).toEqual([])
})

// orders of events that once ended with the copies apart, or with a moved text lost or doubled
test('a review made while others, who have not seen it, edit and undo', async () => {
  const act = (who: number, a: Action): Ev => ({ k: 'act', who, a })
  const traces: Ev[][] = [
    [act(0, { fam: 'join', p: 913, o: 426 }), act(1, { fam: 'enter', p: 948, o: 931 }), act(0, { fam: 'undo' }), act(1, { fam: 'review', accept: true })],
    [act(0, { fam: 'move', p: 285, o: 335, accept: false }), act(1, { fam: 'enter', p: 608, o: 246 }), act(1, { fam: 'type', p: 850, o: 535, text: 't12' }), act(1, { fam: 'undo' }), act(1, { fam: 'redo' })],
    [act(0, { fam: 'type', p: 668, o: 690, text: 't7' }), act(0, { fam: 'move', p: 740, o: 11, accept: false }), act(1, { fam: 'join', p: 158, o: 976 }), act(1, { fam: 'review', accept: false }), act(1, { fam: 'join', p: 862, o: 979 })],
  ]
  for (const events of traces) expect(await runTrace('docx', events, 3, 1, undefined, new Set(), 'moves')).toBeNull()
})

// (the text and the mark of a paragraph reviewed in one step: undone in two, the paragraph came back empty and was then
// typed into, and what another had done to it meanwhile, without seeing the review, wrote over that)
test('a review undone while another joins, undoes and redoes, having seen neither: the moved text is still there', async () => {
  const act = (who: number, a: Action): Ev => ({ k: 'act', who, a })
  const to = (who: number, dir: 'up' | 'down', n: number): Ev[] => Array.from({ length: n }, () => ({ k: 'deliver', who, dir }))
  const events = [act(0, { fam: 'join', p: 351, o: 338 }), act(1, { fam: 'review', accept: true }), ...to(1, 'up', 1), ...to(1, 'down', 1), act(0, { fam: 'undo' }), act(1, { fam: 'undo' }), ...to(1, 'up', 1), act(0, { fam: 'redo' }), ...to(0, 'up', 4), ...to(0, 'down', 8), ...to(1, 'down', 8)]
  expect(await runTrace('docx', events, 2, 1, undefined, new Set(), 'moves')).toBeNull()
})

test('text typed where a paragraph was joined away meanwhile is written the same by every copy', async () => {
  // (typed into the paragraph a moved one left behind, while it was joined to the next: a copy took the two for one run)
  const events = [{k:'deliver',who:0,dir: 'down'},{k:'act',who:2,a: {fam: 'type',p: 192,o: 87,text: 't1'}},{k:'act',who:0,a: {fam: 'enter',p: 193,o: 251}},{k:'deliver',who:0,dir: 'down'},{k:'act',who:2,a: {fam: 'join',p: 924,o: 365}},{k:'act',who:0,a: {fam: 'move',p: 474,o: 160,accept: true}},{k:'deliver',who:0,dir: 'up'},{k:'deliver',who:2,dir: 'down'},{k:'act',who:2,a: {fam: 'type',p: 945,o: 135,text: 't9'}}] as Ev[]
  expect(await runTrace('docx', events, 3, 74510, undefined, new Set(), 'moves')).toBeNull()
})

