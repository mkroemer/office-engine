/**
 * What is given to a paragraph while someone else's change is on its way stays, and every copy shows each paragraph as
 * the saved file does when it is read again (#960).
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { at, closeAll, load, room, settle, type Copy } from './docx-copies'

afterEach(closeAll)

const paste = (c: Copy, pa: string, o: number, html: string) =>
  c.ed.pasteRich(at(pa, o), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
const withTable = (who: string) => `<p>${who} one</p><table><tr><td>t</td></tr></table><p>${who} two</p>`

/** the paragraphs: style, space before, outline level, alignment, the looks of its text, text */
const shown = (c: { st: Copy['st'] }) =>
  c.st.blocks.map((b) => {
    if (b.t !== 'p') return '[table]'
    const looks = new Set((b as Paragraph).runs.flatMap((r) => (r.t === 'text' ? [`${r.s.sz}${r.s.b ? ' bold' : ''}`] : [])))
    return `${b.sid ?? ''} ${b.ps.before ?? 0} ${b.ps.outline ?? '-'} ${b.ps.align ?? 'left'} ${[...looks].join('+')} ${runsText((b as Paragraph).runs as RRun[])}`
  })

type Act = (c: Copy) => void
/** Ben's `ben` is on its way while Ann makes `acts`, one after the other */
async function during(body: string, ben: Act | null, ...acts: Act[]) {
  const { copies: [a, b], late } = await room(await bareDocx(body))
  a.ed.input.lastSel = at('1', 1)
  await a.ed.applyCanon('h1')
  await settle(a, b)
  b.wire.ms = 150
  ben?.(b)
  await Bun.sleep(5)
  b.wire.ms = 1
  for (const act of acts) {
    act(a)
    // (long enough for Ben to have it, and for his engine to have worked it out)
    await Bun.sleep(30)
  }
  await Bun.sleep(100)
  await settle(a, b)
  const cat = await late()
  await settle(a, b, cat)
  const want = shown(await load((await a.client.call('save')) as Blob))
  for (const c of [a, b, cat]) expect(shown(c)).toEqual(want)
  return want
}
const body = para('One') + para('Head') + para('End')
const bens: Act = (b) => paste(b, '1', 2, withTable('Ben'))
const enter: Act = (a) => opEnter(a.ed, at('1', 4))
const select = (a: Copy) => void (a.ed.input.lastSel = at('2', 0))

describe('what is given to the line after a heading stays when a table comes into that heading', () => {
  const given: [string, Act, RegExp][] = [
    ['a style', (a) => (select(a), void a.ed.applyCanon('h2')), /^Heading2 \d+ 1 left  $/],
    ['centred', (a) => (select(a), a.ed.setPara({ align: 'center' }, { align: 'center' })), /^Normal 0 - center  $/],
    ['both', (a) => (select(a), void a.ed.applyCanon('h2').then(() => (select(a), a.ed.setPara({ align: 'center' }, { align: 'center' })))), /^Heading2 \d+ 1 center  $/],
  ]
  for (const [name, act, is] of given) {
    test(name, async () => {
      const got = await during(body, bens, enter, act)
      expect(got).toHaveLength(6)
      expect(got[4]).toMatch(is)
    }, 20_000)
    test(`${name}, and Ann pastes a table there, too`, async () => {
      const got = await during(body, bens, enter, act, (a) => paste(a, '1', 2, withTable('Ann')))
      expect(got).toHaveLength(8)
      expect(got[6]).toMatch(is)
    }, 20_000)
  }
  test('with a table right below', async () => {
    const got = await during(para('One') + para('Head') + table([['x']]) + para('End'), bens, enter, given[0][1])
    expect(got[4]).toMatch(given[0][2])
  }, 20_000)
  test('nothing given: it is no heading', async () => {
    expect((await during(body, bens, enter, (a) => paste(a, '1', 2, withTable('Ann'))))[6]).toBe('Normal 0 - left  ')
  }, 20_000)
  test('Enter in the middle: the second half takes the text after it, and the style given to it', async () => {
    const got = await during(body, bens, (a) => opEnter(a.ed, at('1', 3)), given[0][1])
    expect(got.slice(1).map((t) => t.replace(/ .* (\S+)$/, ' $1'))).toEqual(['Heading1 one', '[table]', 'Heading1 twoa', 'Heading2 d', 'Normal End'])
  }, 20_000)
})

describe('text joined to a heading by a deletion over a table looks as the heading', () => {
  const doc = para('One') + para('Head') + table([['x']]) + para('End')
  const across: Act = (a) => opDelete(a.ed, at('1', 2, '3', 1))
  const typed: Act = (b) => opInsert(b.ed, at('0', 0), 'X')
  for (const [name, ben] of [['alone', null], ['while someone types', typed]] as [string, Act | null][])
    test(name, async () => {
      const got = await during(doc, ben, across)
      expect(got[1]).toMatch(/^Heading1 \d+ 0 left 16 Hend$/)
      expect(got).toHaveLength(2)
    }, 20_000)
  test('and Undo gives each its own look again', async () => {
    const got = await during(doc, null, across, (a) => a.ed.undo())
    expect(got).toHaveLength(4)
    expect(got[3]).toBe('Normal 0 - left 11 End')
  }, 20_000)
})

/**
 * Two or three people in a document of headings, texts and tables at once: Enter at the end and in the middle, styles,
 * pasted tables, joined paragraphs, Undo. Each is as slow as it comes, so that there is something of one's own on the way
 * when others' arrives. More by hand: `OWED_FROM=1000 OWED_SEEDS=2000`.
 */
const SEEDS = +(process.env.OWED_SEEDS ?? 12)
async function random(seed: number) {
  let n = seed * 7919 + 13
  const rnd = () => ((n = (Math.imul(n ^ (n >>> 15), 2246822519) + 0x6d2b79f5) | 0), ((n ^ (n >>> 13)) >>> 0) / 2 ** 32)
  const pick = <T>(xs: readonly T[]) => xs[Math.floor(rnd() * xs.length)]
  const { copies } = await room(await bareDocx(para('One') + para('Head') + para('Next') + table([['x']]) + para('End')), ['a', 'b', ...(rnd() < 0.3 ? ['c'] : [])])
  const log: string[] = []
  let k = 0
  try {
    const [first] = copies
    for (const pa of ['1', '2']) {
      first.ed.input.lastSel = at(pa, 1)
      await first.ed.applyCanon(pick(['h1', 'h2', 'title']))
    }
    await settle(...copies)
    for (let round = 0; round < 3; round++) {
      // (one is slow, and what the others do in that time is about the same few paragraphs)
      const slow = Math.floor(rnd() * copies.length)
      await Promise.all(copies.map(async (c, who) => {
        c.wire.ms = who === slow ? 150 : 1
        const acts = Array.from({ length: who === slow ? 1 : 2 + Math.floor(rnd() * 3) }, () => [pick(who === slow ? ['paste', 'paste', 'paste', 'join', 'enter'] : ['enter', 'enter', 'paste', 'paste', 'style', 'join', 'type', 'undo']), rnd(), rnd(), pick([5, 30, 30])] as const)
        for (const [act, where, at0, wait] of acts) {
          const paras = c.st.blocks.flatMap((b, i) => (b.t === 'p' ? [[String(i), plen(b.runs as RRun[])] as const] : []))
          const [pa, end] = paras[1 + Math.floor(where * where * Math.min(3, paras.length - 1))]
          // (Enter mostly at the end, where the line after a heading is made; a paste mostly inside)
          const o = act === 'enter' ? (at0 < 0.8 ? end : Math.floor(end / 2)) : act === 'paste' ? Math.floor(at0 * end) : end
          log.push(`${who} ${act} ${pa}:${o}`)
          if (act === 'enter') opEnter(c.ed, at(pa, o))
          else if (act === 'paste') paste(c, pa, o, withTable(`w${++k}`))
          else if (act === 'style') {
            c.ed.input.lastSel = at(pa, 0)
            await c.ed.applyCanon(at0 < 0.5 ? 'h1' : 'normal')
          } else if (act === 'join') opBackspace(c.ed, at(pa, 0))
          else if (act === 'type') opInsert(c.ed, at(pa, o), `t${++k}`)
          else c.ed.undo()
          await Bun.sleep(wait)
          // (sent; what comes after is fast)
          if (who === slow) c.wire.ms = 1
        }
      }))
      for (const c of copies) c.wire.ms = 1
      await settle(...copies)
      const want = shown(await load((await first.client.call('save')) as Blob))
      for (const c of copies) expect(shown(c)).toEqual(want)
    }
  } catch (e) {
    throw new Error(`seed ${seed}: ${(e as Error).message.slice(0, 900)}\n${log.join('\n')}`)
  } finally {
    closeAll()
  }
}

test('many people at random: every copy shows each paragraph as the file read again does', async () => {
  const bad: string[] = []
  for (let i = 0, seed = +(process.env.OWED_FROM ?? 12); i < SEEDS; i++, seed++) await random(seed).catch((e: Error) => bad.push(e.message))
  if (bad.length) throw new Error(`${bad.length} of ${SEEDS}:\n${bad.slice(0, 3).join('\n\n')}\n${bad.map((b) => b.split(':')[0]).join(', ')}`)
}, 900_000)
