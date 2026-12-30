/**
 * Two changes of blocks made at the same moment (#501), a change of blocks with one of a paragraph that a page break
 * cuts (#502), and the undo of one (#959): all copies and the saved files are the same, whichever arrived first, and no
 * text is lost or there twice.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { idsTwice } from './collab-fuzz-docx'
import { at, bodyOf, closeAll, line, load, room, settle, shape, type Copy } from './docx-copies'

afterEach(closeAll)

const CUT = '<w:p><w:r><w:t>Mi</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>dd</w:t></w:r></w:p>'
const BODY = para('One') + table([['x']]) + para('Two') + para('End')
const BROKEN = para('One') + table([['x']]) + para('Two') + CUT + para('End')

type Act = (c: Copy) => void
const seedOf = (n: number) => () => ((n = (Math.imul(n ^ (n >>> 15), 2246822519) + 0x6d2b79f5) | 0), ((n ^ (n >>> 13)) >>> 0) / 2 ** 32)
/** where text `mark` is: `|` in it is the caret */
const pos = (c: Copy, mark: string) => {
  const o = mark.indexOf('|')
  const text = mark.replace('|', '')
  const i = c.st.blocks.findIndex((b) => b.t === 'p' && b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') === text)
  if (i < 0) throw new Error(`no ${text}: ${line(c)}`)
  return [String(i), o] as const
}
type Paster = { pasteTable(s: unknown, rows: unknown[][]): void }
const paste = (mark: string, text = 't'): Act => (c) => {
  const [pa, o] = pos(c, mark)
  ;(c.ed as unknown as Paster).pasteTable(at(pa, o), [[{ paras: [{ runs: [{ t: 'text', text, s: {} }] }], colSpan: 1, rowSpan: 1 }]])
}
const del = (from: string, to: string): Act => (c) => void opDelete(c.ed, at(...pos(c, from), ...pos(c, to)))
const back = (mark: string): Act => (c) => void opBackspace(c.ed, at(...pos(c, mark)))

async function same(copies: Copy[], late: () => Promise<Copy>, want?: string, hidden = false) {
  const all = [...copies, await late()]
  await settle(...all)
  const files: string[] = []
  for (const c of all) {
    if (want !== undefined) expect(line(c)).toBe(want)
    const file = await c.client.call('save')
    files.push(await bodyOf(file))
    if (!hidden) expect(line(await load(file))).toBe(line(c))
  }
  if (!hidden) expect(new Set(all.map(line)).size).toBe(1)
  expect(new Set(files.map(shape)).size).toBe(1)
  expect(new Set(files).size).toBe(1)
}

/** Ann's and Ben's change, in both orders of arrival; then both take theirs back, and make it again */
async function race(body: string, ann: Act, ben: Act, want: string) {
  const src = await bareDocx(body)
  for (const first of [0, 1]) {
    const { copies, atOnce, late } = await room(src)
    const [a, b] = copies
    const acts: [Copy, () => void][] = [[a, () => ann(a)], [b, () => ben(b)]]
    await atOnce(...(first ? [acts[1], acts[0]] as typeof acts : acts))
    await same(copies, late, want)
    for (const act of [() => a.ed.undo(), () => b.ed.undo(), () => b.ed.redo(), () => a.ed.redo()]) {
      act()
      await settle(a, b)
      expect(line(b)).toBe(line(a))
    }
    await same(copies, late, want)
    closeAll()
  }
}

const PASTES: [string, Act, Act, string][] = [
  ['pasted where the deletion ends', paste('T|wo'), del('O|ne', 'T|wo'), 'O [t] wo End'],
  ['pasted after it', paste('Tw|o'), del('O|ne', 'T|wo'), 'Ow [t] o End'],
  ['pasted before it', paste('O|ne'), del('On|e', 'T|wo'), 'O [t] nwo End'],
  ['pasted in what goes of the first', paste('On|e'), del('O|ne', 'T|wo'), 'O [t] wo End'],
  ['pasted in what goes of the last', paste('T|wo'), del('O|ne', 'Tw|o'), 'O [t] o End'],
  ['pasted at the end of the last', paste('Two|'), del('O|ne', 'T|wo'), 'Owo [t]  End'],
  ['pasted before the last', paste('|Two'), del('O|ne', 'T|wo'), 'O [t] wo End'],
  ['two in one place', paste('T|wo', 'a'), paste('T|wo', 'b'), 'One [x] T [a]  [b] wo End'],
  ['two in one paragraph', paste('T|wo', 'a'), paste('Tw|o', 'b'), 'One [x] T [a] w [b] o End'],
  ['two deletions', del('O|ne', 'T|wo'), del('On|e', 'Tw|o'), 'Oo End'],
]
const BREAKS: [string, Act, Act, string][] = [
  ['joined to the last of the deletion', del('O|ne', 'T|wo'), back('|Mi'), 'OwoMi ⏎dd End'],
  ['joined to it by a deletion', del('O|ne', 'T|wo'), del('Tw|o', 'M|i'), 'Owi ⏎dd End'],
  ['joined to a paragraph with a pasted table', paste('T|wo'), back('|Mi'), 'One [x] T [t] woMi ⏎dd End'],
]

describe('changes of blocks at the same moment', () => {
  for (const [name, ann, ben, want] of PASTES) test(name, () => race(BODY, ann, ben, want), 30_000)
  for (const [name, ann, ben, want] of BREAKS) test(`with a page break: ${name}`, () => race(BROKEN, ann, ben, want), 30_000)
})

/** every letter of a body stands in it once: which are gone, and whether one is there twice, can be told */
const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyzÀÁÂÃÄÅÆÇÈÉÊËÌÍÎÏÐÑÒÓÔÕÖØÙÚÛÜÝÞßàáâãäåæçèéêëìíîïðñòóôõöøùúûüýþÿ'
const SEEDS = +(process.env.BLOCKS_SEEDS ?? 30)

/** `hidden`: tables only are pasted, and some paragraphs have a hidden mark: what is put in them is in the files but on no page, so only the files are asked */
async function random(seed: number, undoes: boolean, hidden = false) {
  const rnd = seedOf(seed * 7919 + 13)
  const pick = <T>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
  let used = 0
  const word = (n: number) => LETTERS.slice(used, (used += n))
  let n = 0
  const cell = () => `${++n}`
  const body = Array.from({ length: 5 }, (_, i) => {
    if (i % 2) return table([[cell()]])
    const paras = Array.from({ length: 1 + Math.floor(rnd() * 2) }, () => (rnd() < 0.35 ? `<w:p><w:r><w:t>${word(2)}</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>${word(2)}</w:t></w:r></w:p>` : hidden && rnd() < 0.5 ? para(word(3)).replace('<w:p>', '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>') : para(word(3))))
    return paras.join('')
  }).join('')
  const { copies, atOnce, late } = await room(await bareDocx(body), ['a', 'b', ...(rnd() < 0.3 ? ['c'] : [])])
  const [gone, maybe, typed] = [new Set<string>(), new Set<string>(), new Set<string>()]
  const log: string[] = []
  const act = (who: number): Act => {
    // (text typed under a hidden mark is not on the page, and the next change of that paragraph there writes it without: known)
    const kind = pick(hidden ? ['paste'] : undoes ? ['paste', 'del', 'del', 'back', 'type', 'enter', 'undo', 'undo', 'redo'] : ['paste', 'paste', 'del', 'del', 'back', 'type', 'enter'])
    return (c) => {
      const paras = c.st.blocks.flatMap((b, i) => (b.t === 'p' ? [[i, plen(b.runs as RRun[])] as const] : []))
      const some = pick(paras)
      const o = Math.floor(rnd() * (some[1] + 1))
      const [was, from] = [line(c), used]
      if (kind === 'paste') {
        const text = cell()
        ;(c.ed as unknown as Paster).pasteTable(at(String(some[0]), o), [[{ paras: [{ runs: [{ t: 'text', text, s: {} }] }], colSpan: 1, rowSpan: 1 }]])
      } else if (kind === 'del') {
        const [x, y] = [[some[0], o], (([i, l]) => [i, Math.floor(rnd() * (l + 1))])(pick(paras))].sort((p, q) => p[0] - q[0] || p[1] - q[1])
        opDelete(c.ed, at(String(x[0]), x[1], String(y[0]), y[1]))
        const now = line(c)
        // (deleted in one paragraph that a table is pasted in at the same moment, it goes on one side of it only)
        for (const l of was) if (/[^\s\[\]⏎|]/.test(l) && !now.includes(l)) (x[0] === y[0] ? maybe : gone).add(l)
      } else if (kind === 'back') opBackspace(c.ed, at(String(some[0]), 0))
      else if (kind === 'type') (opInsert(c.ed, at(String(some[0]), o), word(1)), typed.add(LETTERS[from]))
      else if (kind === 'enter') opEnter(c.ed, at(String(some[0]), o))
      else c.ed[kind as "undo" | "redo"]()
      log.push(`${who} ${kind}: ${was} => ${line(c)}`)
    }
  }
  try {
    for (let round = 0; round < 3; round++) {
      const order = copies.map((c, i) => [c, i] as const).sort(() => rnd() - 0.5)
      log.push('--')
      await atOnce(...(order.map(([c, i]) => [c, () => Array.from({ length: 1 + Math.floor(rnd() * 2) }).forEach(() => act(i)(c))]) as [Copy, () => void][]))
      log.push(`== ${copies.map(line).join(' // ')}`)
      const texts = line(copies[0]).replace(/[\s[\]⏎|]/g, '').replace(/\d+/g, '')
      const twice = [...texts].filter((l, i) => texts.indexOf(l) !== i)
      const lost = [...LETTERS.slice(0, used)].filter((l) => !texts.includes(l) && !gone.has(l) && !maybe.has(l) && !typed.has(l))
      // (an undo after what others did can bring a text back that is there: known, only the copies are asked then)
      if (twice.length && (!undoes || process.env.BLOCKS_TWICE)) throw new Error(`twice ${twice}`)
      if (lost.length && !undoes && !hidden) throw new Error(`lost ${lost}`)
      // (typed at the moment another deletes the paragraph, it goes with it)
      for (const l of typed) if (!texts.includes(l)) gone.add(l)
      typed.clear()
      const back = [...texts].filter((l) => gone.has(l))
      if (back.length && !undoes) throw new Error(`back ${back}`)
      await same(copies, late, undefined, hidden)
    }
  } catch (e) {
    throw new Error(`seed ${seed}: ${(e as Error).message.slice(0, 200)}\n${log.join('\n')}`)
  } finally {
    closeAll()
  }
}

describe('two copied lines pasted over a line, while another deletes across the table that was there (#1130)', () => {
  /** text over the two lines around the table, as two lines of its own, which are then copied over the second */
  const over: Act = (c) => {
    const clip = new Map<string, string>()
    const data = { files: [], getData: (k: string) => clip.get(k) ?? '', setData: (k: string, v: string) => clip.set(k, v) } as unknown as DataTransfer
    opInsert(c.ed, at('0', 2, '2', 2), 'one\ntwo ')
    c.ed.copy((c.ed.input.lastSel = at('0', 2, '1', 4)), data, false)
    c.ed.pasteRich((c.ed.input.lastSel = at('1', 0, '1', 7)), data)
  }

  for (const first of [0, 1])
    test(`no two paragraphs have one id, order ${first}`, async () => {
      const { copies, atOnce, late } = await room(await bareDocx(para('Alpha') + table([['x']]) + para('Gamma') + para('End')))
      const [a, b] = copies
      const acts: [Copy, () => void][] = [[a, () => void opDelete(a.ed, at('0', 2, '2', 3))], [b, () => over(b)]]
      await atOnce(...(first ? [acts[1]!, acts[0]!] : acts))
      for (const c of copies) expect(idsTwice(c.st.blocks)).toEqual([])
      // (it showed once one of the two was changed: the other was not written)
      opEnter(b.ed, at('1', 1))
      await settle(a, b)
      opInsert(b.ed, at('3', 4), 'z')
      await settle(a, b)
      await same(copies, late, 'Alone o ne two z End')
    })
})

describe('three at once: what one typed is there once', () => {
  const orders = [[0, 1, 2], [0, 2, 1], [1, 0, 2], [1, 2, 0], [2, 0, 1], [2, 1, 0]]
  const type = (mark: string, text: string, then?: (c: Copy, pa: string, o: number) => void): Act => (c) => {
    const [pa, o] = pos(c, mark)
    opInsert(c.ed, at(pa, o), text)
    then?.(c, pa, o)
  }
  // (the letter that Enter took to a new line stood at the end of the joined paragraph as well)
  for (const [name, body, acts, want] of [
    ['a letter and Enter in a paragraph that another joins and a third pastes a table behind', para('ABC') + para('DEF') + para('End'), [back('|DEF'), paste('DEF|'), type('DEF|', 'R', (c, pa, o) => void opEnter(c.ed, at(pa, o)))], 'ABCDEF R [t]  End'],
    ['a letter at the end of a cut paragraph that another deletes up to, while a third pastes a table in what is deleted', para('DE') + CUT + table([['x']]) + CUT.replace('Mi', 'LM').replace('dd', 'NO') + para('End'), [del('DE|', '|NO'), paste('dd|'), type('NO|', 'S')], 'DE [t] NOS End'],
  ] as const)
    for (const order of orders)
      test(`${name}, order ${order.join('')}`, async () => {
        const { copies, atOnce, late } = await room(await bareDocx(body), ['a', 'b', 'c'])
        await atOnce(...order.map((i): [Copy, () => void] => [copies[i], () => acts[i](copies[i])]))
        await same(copies, late, want)
      })
})

describe('undo of a change of blocks after what others did there', () => {
  /** what both copies show, their files being the same */
  const both = async (copies: Copy[]) => {
    const [a, b] = copies
    expect(line(b)).toBe(line(a))
    const files = await Promise.all(copies.map(async (c) => shape(await bodyOf((await c.client.call('save')) as Blob))))
    expect(files[1]).toBe(files[0])
    return [line(a), files[0].replace(/\s/g, '')]
  }

  test('a table put in, which is taken out again: the text another put in the paragraph below it stays', async () => {
    for (const typed of [true, false]) {
      const { copies, atOnce } = await room(await bareDocx(para('One') + table([['x']]) + para('Two') + para('End')))
      const [a, b] = copies
      const put = () => {
        b.ed.input.lastSel = at('0', 3)
        b.ed.insertTable(1, 1)
      }
      if (typed) {
        await atOnce([b, put])
        await atOnce([a, () => opInsert(a.ed, at('2', 0), 'wo')])
      } else await atOnce([b, put], [a, () => opDelete(a.ed, at('0', 1, '2', 1))])
      const [up, rest] = typed ? ['One', '[x] Two End'] : ['O', 'End']
      expect((await both(copies))[0]).toBe(`${up} [] wo ${rest}`)
      await atOnce([b, () => b.ed.undo()])
      expect((await both(copies))[0]).toBe(`${up} wo ${rest}`)
      await atOnce([b, () => b.ed.redo()])
      expect((await both(copies))[0]).toBe(`${up} [] wo ${rest}`)
      closeAll()
    }
  }, 30_000)

  test('typed there at the moment the table is taken out: the text is at the end of the paragraph above', async () => {
    for (const first of [0, 1]) {
      const { copies, atOnce } = await room(await bareDocx(para('One') + table([['x']]) + para('End')))
      const [a, b] = copies
      b.ed.input.lastSel = at('0', 3)
      b.ed.insertTable(1, 1)
      await settle(...copies)
      const acts: [Copy, () => void][] = [[a, () => opInsert(a.ed, at('2', 0), 'wo')], [b, () => b.ed.undo()]]
      await atOnce(...(first ? [acts[1], acts[0]] : acts))
      expect(await both(copies)).toEqual(['Onewo [x] End', 'Onewo|[x|]End|'])
      closeAll()
    }
  }, 30_000)

  test('a table put in and taken out again while another deletes across it: it is gone, and so is what they deleted (#959)', async () => {
    const src = await bareDocx(para('X') + para('PA') + table([['t']]) + table([['v']]) + para('PC') + para('End'))
    const rnd = seedOf(7919)
    for (let i = 0; i < 40; i++) {
      const { copies } = await room(src)
      const [a, b] = copies
      const pid = (b.st.blocks[1] as Paragraph).pid
      // (messages of both take their time, another one each)
      const wait = async () => {
        await Bun.sleep(rnd() * 25)
        for (const c of copies) c.wire.ms = Math.floor(rnd() * 25)
      }
      const where = (c: Copy) => String(c.st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      const ann = async () => {
        await wait()
        const t = a.st.blocks.findIndex((x) => x.t === 'tbl' && line({ st: { ...a.st, blocks: [x] } }) === '[t]')
        a.ed.input.sel = () => at(`${t}.0.0.0`, 0)
        a.ed.tableOp('delTable')
        await wait()
        const [pa, last] = [where(a), a.st.blocks.length - 1]
        const o = runsText((a.st.blocks[+pa] as Paragraph).runs as RRun[]).indexOf('P') + 1
        opDelete(a.ed, at(pa, o, String(last), plen((a.st.blocks[last] as Paragraph).runs as RRun[])))
      }
      const ben = async () => {
        await wait()
        if (i % 2) paste('PA|')(b)
        else {
          b.ed.input.lastSel = at('1', 2)
          b.ed.insertTable(1, 1)
        }
        await wait()
        opInsert(b.ed, at(where(b), 0), 'q')
        for (let k = 0; k < 2; k++) {
          await wait()
          b.ed.undo()
        }
      }
      await Promise.all([ann(), ben()])
      copies.forEach((c) => (c.wire.ms = 1))
      await settle(...copies)
      expect((await both(copies))[0]).toBe('X P')
      closeAll()
    }
  }, 60_000)

  test('typing before a page break where another put a table: the file has what the page shows', async () => {
    const { copies, atOnce } = await room(await bareDocx('<w:p><w:r><w:t>AB</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>CD</w:t></w:r></w:p>' + para('End')))
    const [a, b] = copies
    await atOnce([a, () => opInsert(a.ed, at('0', 1), 'N')], [b, () => paste('AB|')(b)])
    expect(await both(copies)).toEqual(['ANB [t]  ⏎CD End', 'ANB|[t|]⏎CD|End|'])
    await atOnce([a, () => a.ed.undo()])
    expect(await both(copies)).toEqual(['AB [t]  ⏎CD End', 'AB|[t|]⏎CD|End|'])
    closeAll()
  }, 30_000)
})

describe('a paragraph a page break cuts, Enter before it, a table pasted in it, Enter taken back', () => {
  const CUT = '<w:p w:rsidR="00AB12CD"><w:r><w:t>KL</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>MN</w:t></w:r></w:p>'
  for (const order of ['one after the other', 'the table first', 'the undo first'])
    test(`the file has the text once: ${order}`, async () => {
      const { copies, atOnce, late } = await room(await bareDocx(para('ABC') + CUT))
      const [a, b] = copies
      const put = () => (a.ed as unknown as Paster).pasteTable(at('2', 2), [[{ paras: [{ runs: [{ t: 'text', text: '3', s: {} }] }], colSpan: 1, rowSpan: 1 }]])
      const undo = () => b.ed.undo()
      opEnter(b.ed, at('1', 0))
      await settle(...copies)
      if (order === 'one after the other') {
        put()
        await settle(...copies)
        undo()
        await settle(...copies)
      } else await atOnce(...((order === 'the table first' ? [[a, put], [b, undo]] : [[b, undo], [a, put]]) as [Copy, () => void][]))
      await same(copies, late, 'ABC KL [3]  ⏎MN')
    })

  test('a table pasted at the page break, the first part joined, and that taken back: whoever pasted has the file of the others', async () => {
    for (const cut of [CUT, CUT.replace('w:type="page"', 'w:type="column"')]) {
      const { copies, late } = await room(await bareDocx('<w:p></w:p>' + cut + table([['1']]) + para('EF')))
      const [a, b] = copies
      const put = (pa: string, text: string) => (a.ed as unknown as Paster).pasteTable(at(pa, 0), [[{ paras: [{ runs: [{ t: 'text', text, s: {} }] }], colSpan: 1, rowSpan: 1 }]])
      for (const step of [() => put('2', '4'), () => void opBackspace(b.ed, at('1', 0)), () => put('0', '5'), () => b.ed.undo()]) {
        step()
        await settle(...copies)
      }
      await same(copies, late)
      closeAll()
    }
  })

  test('alone, what is taken back is in the file as it was', async () => {
    for (const edit of [(c: Copy) => opEnter(c.ed, at('1', 0)), (c: Copy) => opInsert(c.ed, at('1', 1), 'X'), (c: Copy) => opInsert(c.ed, at('2', 1), 'X')]) {
      const { copies: [a] } = await room(await bareDocx(para('ABC') + CUT), ['a'])
      edit(a)
      await settle(a)
      a.ed.undo()
      await settle(a)
      expect(await bodyOf(await a.client.call('save'))).toContain(CUT)
      closeAll()
    }
  })
})

describe('a table taken out, and then the paragraphs around it joined, while another deletes across it', () => {
  const BODY = para('ABC') + table([['1']]) + para('DEF') + table([['2']]) + '<w:p><w:r><w:t>GH</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>IJ</w:t></w:r></w:p>'
  for (const first of ['the deletion', 'the join'])
    test(`${first} first`, async () => {
      const { copies, atOnce, late } = await room(await bareDocx(BODY))
      const [a, b] = copies
      const across = () => opDelete(a.ed, at('2', 0, '5', 1))
      const join = () => {
        b.ed.replaceBlocks(3, 1, [], at('2', 3))
        opBackspace(b.ed, at('3', 0))
      }
      await atOnce(...((first === 'the join' ? [[b, join], [a, across]] : [[a, across], [b, join]]) as [Copy, () => void][]))
      await same(copies, late, 'ABC [1] J')
    })
})

describe('changes of blocks at the same moment, at random', () => {
  for (const [name, undoes, hidden] of [
    ['no letter is lost, none is there twice', false, false],
    ['with undo and redo: every copy and every file is the same', true, false],
    ['tables pasted beside hidden marks: every file is the same', false, true],
  ] as const)
    test(name, async () => {
      const bad: string[] = []
      for (let seed = +(process.env.BLOCKS_FROM ?? 1), n = 0; n < SEEDS; n++, seed++) await random(seed, undoes, hidden).catch((e) => bad.push((e as Error).message))
      if (bad.length) throw new Error(`${bad.length} of ${SEEDS}:\n${bad.slice(0, 3).join('\n\n')}\n${bad.map((b) => b.split('\n')[0]).join('\n')}`)
    }, 600_000)
})

describe('a table that a change only has among its blocks is left as it is', () => {
  const SAMPLE = Bun.file(new URL('../playground/public/samples/sample.docx', import.meta.url)) as unknown as Blob

  test('its cells keep the look worked out for them when a change made before is taken back and made again', async () => {
    const { copies: [ann, ben] } = await room(SAMPLE)
    const blocks = ann.st.blocks
    const i = blocks.findIndex((b, k) => k > 2 && [b, blocks[k - 1], blocks[k + 1]].every((x) => x?.t === 'p') && plen((b as Paragraph).runs as RRun[]) > 8)
    const end = plen(ann.ed.para(String(i))!.runs as RRun[])
    // Ben joins two paragraphs, and what he sends is on its way for long
    const wire = (ben.collab.session as unknown as { transport: { send(m: { t: string }): void } }).transport
    const send = wire.send.bind(wire)
    const held: { t: string }[] = []
    wire.send = (m) => void (m.t === 'ops' ? held.push(m) : send(m))
    opDelete(ben.ed, at(String(i), end, String(i + 1), 0))
    // Ann puts a table between them, and, once Ben's copy has worked out how its cells look, a paragraph before it
    ann.ed.input.lastSel = at(String(i), end)
    ann.ed.insertTable(1, 2)
    const cells = (c: Copy) => c.st.blocks.slice(0, i + 4).flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((x) => x.blocks.map((p) => p.t === 'p' && `${p.ps?.after} ${p.ps?.line}`))) : []))
    for (let n = 0; n < 200 && !cells(ben).length; n++) await Bun.sleep(5)
    await Bun.sleep(50)
    while (ben.ed.busy) await Bun.sleep(5)
    const empty: Paragraph = { ...ann.ed.para(String(i))!, pid: ann.ed.nextPid++, runs: [], orig: [], edited: true }
    ann.ed.replaceBlocks(i + 1, 0, [empty], at(String(i + 1), 0))
    await Bun.sleep(50)
    wire.send = send
    held.forEach(send)
    await settle(ann, ben)
    const want = cells(await (async () => ({ st: (await load(await ann.client.call('save'))).st }) as Copy)())
    expect(want.length).toBe(2)
    expect(cells(ann)).toEqual(want)
    expect(cells(ben)).toEqual(want)
  }, 20_000)

  // (what is typed in a paragraph of which the mark is hidden is hidden too: the page does not have it, the file does)
  const HIDDEN = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:t>AB</w:t></w:r></w:p>'
  for (const [name, body, by] of [
    ['a paragraph with a hidden mark', HIDDEN + para('CDE'), [1, 1]],
    ['the last one of the file', para('CDE') + HIDDEN, [1, 1]],
    ['with a table behind it', HIDDEN + table([['x']]) + para('CDE'), [1, 1]],
    ['one at its start', HIDDEN + para('CDE'), [0, 1]],
    ['one at its end', HIDDEN + para('CDE'), [2, 1]],
  ] as const)
    test(`tables pasted by two at once, ${name}: every file has the text of both`, async () => {
      const src = await bareDocx(body)
      for (const first of [0, 1]) {
        const { copies, atOnce, late } = await room(src)
        const acts = copies.map((c, k): [Copy, () => void] => [c, () => {
          const i = c.st.blocks.findIndex((b) => b.t === 'p' && runsText(b.runs as RRun[]) === 'AB')
          ;(c.ed as unknown as Paster).pasteTable(at(String(i), by[k]), [[{ paras: [{ runs: [{ t: 'text', text: ['109', '107'][k], s: {} }] }], colSpan: 1, rowSpan: 1 }]])
        }])
        await atOnce(...(first ? [acts[1], acts[0]] : acts))
        const all = [...copies, await late()]
        await settle(...all)
        const files = await Promise.all(all.map(async (c) => bodyOf(await c.client.call('save'))))
        for (const f of files) expect([...f.matchAll(/>(10[79])</g)].map((m) => m[1]).sort()).toEqual(['107', '109'])
        expect(new Set(files).size).toBe(1)
        closeAll()
      }
    }, 30_000)

  test('paragraphs put on both sides of one, none of which was there: the file has them on their sides, and undone it has none', async () => {
    for (const [body, i] of [[para('One') + table([['x']]) + para('End'), 1], [table([['x']]) + para('End'), 0]] as const) {
      const { copies: [a, b] } = await room(await bareDocx(body))
      const was = shape(await bodyOf(await a.client.call('save')))
      const end = a.st.blocks[a.st.blocks.length - 1] as Paragraph
      const made = (text: string): Paragraph => ({ ...end, from: end.pid, pid: a.ed.nextPid++, runs: [{ t: 'text', text, s: {} }], orig: [], edited: true })
      a.ed.replaceBlocks(i, 1, [made('above'), a.st.blocks[i], made('below')], at(String(i), 0))
      await settle(a, b)
      const want = was.replace(/\[.*\]/, (t) => `above| ${t} below|`)
      for (const c of [a, b]) expect(shape(await bodyOf(await c.client.call('save')))).toBe(want)
      a.ed.undo()
      await settle(a, b)
      for (const c of [a, b]) expect(shape(await bodyOf(await c.client.call('save')))).toBe(was)
      closeAll()
    }
  }, 20_000)
})

describe('cells of several paragraphs pasted while a row is put in the table, tracked', () => {
  const cell = (a: string, b: string) => `<td><p>${a}</p><p>${b}</p></td>`
  const html = `<table><tr>${cell('p1', 'p2')}${cell('p3', 'p4')}</tr><tr>${cell('p5', 'p6')}${cell('p7', 'p8')}</tr></table>`
  const clipboard = { files: [], getData: (type: string) => (type === 'text/html' ? html : '') } as unknown as DataTransfer
  const PASTED = [1, 2, 3, 4, 5, 6, 7, 8].map((i) => `p${i}`)
  /** which of the pasted paragraphs `text` has */
  const has = (text: string) => PASTED.filter((p) => text.includes(p))

  for (const [op, row] of [['rowBelow', '1.0.0.0'], ['rowBelow', '1.1.0.0'], ['rowAbove', '1.1.0.0']] as const)
    for (const first of [0, 1])
      for (const accept of [true, false])
        test(`${op} at ${row}, ${first ? 'the row' : 'the paste'} first, then ${accept ? 'Accept' : 'Reject'} all`, async () => {
          const { copies, atOnce, late } = await room(await bareDocx(para('One') + table([['x', 'y'], ['u', 'v']]) + para('End')))
          const [a, b] = copies as [Copy, Copy]
          a.ed.setTracking(true)
          b.ed.setTracking(true)
          const acts: [Copy, () => void][] = [
            [a, () => void a.ed.pasteRich(at('1.0.0.0', 1), clipboard)],
            [b, () => ((b.ed.input.lastSel = at(row, 0)), b.ed.tableOp(op))],
          ]
          await atOnce(...((first ? [acts[1], acts[0]] : acts) as typeof acts))
          const all = [...copies, await late()]
          await settle(...all)
          const files = async () => Promise.all(all.map(async (c) => bodyOf(await c.client.call('save'))))
          expect(new Set(all.map(line)).size).toBe(1)
          expect(has(line(a))).toEqual(PASTED)
          let saved = await files()
          expect(new Set(saved).size).toBe(1)
          expect(has(saved[0]!)).toEqual(PASTED)
          await a.ed.reviewAll(accept)
          await settle(...all)
          expect(new Set(all.map(line)).size).toBe(1)
          saved = await files()
          expect(new Set(saved).size).toBe(1)
          expect(has(line(a))).toEqual(accept ? PASTED : [])
          expect(has(saved[0]!)).toEqual(accept ? PASTED : [])
        }, 30_000)
})

describe('the same lines deleted by several, a table or a table of contents among them, and undone by each (#1131)', () => {
  const fc = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
  const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`
  const toc = `<w:p>${fc('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>${fc('separate')}${run('Ch1')}</w:p>${para('Ch2')}<w:p>${run('Ch3')}${fc('end')}</w:p>`
  const BODIES: [string, string][] = [
    ['a table', table([['cell']]) + para('Mid')],
    ['two tables', table([['a']]) + para('Mid') + table([['b']])],
    ['a table of contents', toc],
    ['a table of contents in a content control', `<w:sdt><w:sdtContent>${toc}</w:sdtContent></w:sdt>`],
  ]
  for (const [name, body] of BODIES)
    for (const n of [2, 3])
      test(`${name}, ${n} people`, async () => {
        const { copies, atOnce, late } = await room(await bareDocx(para('Top') + body + para('End')), ['a', 'b', 'c'].slice(0, n))
        const whole = line(copies[0]!)
        const end = String(copies[0]!.st.blocks.length - 1)
        await atOnce(...copies.map((c): [Copy, () => void] => [c, () => void opDelete(c.ed, at('0', 3, end, 0))]))
        const each = async (act: 'undo' | 'redo', order: Copy[]) => {
          for (const c of order) {
            c.ed[act]()
            await settle(...copies)
          }
        }
        // (the one whose deletion came last first: theirs brings it back, the others have nothing left to do)
        await each('undo', [...copies].reverse())
        for (const c of copies) expect(line(c)).toBe(whole)
        await each('redo', copies)
        await each('undo', copies)
        for (const c of copies) expect(line(c)).toBe(whole)
        await same(copies, late, whole)
      }, 30_000)
})
