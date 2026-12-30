/** Accept all / Reject all in a room, headers, tables of contents and formats included: every copy ends as one document. */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { DocxCollab, isSharedCall } from '../src/collab/docx'
import { decode, encode } from '../src/collab/codec'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { MAY_CHANGE } from '../src/core/docx/changes'
import type { Block } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, para, wordPart } from './docx-builder'
import { caret, load as open, textOf } from './docx-table-harness'
import { problems } from './docx-valid'
import { Disk, type Page } from './unsent-disk'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'

const by = (id: number) => `w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z"`
const ins = (id: number, t: string) => `<w:ins ${by(id)}><w:r><w:t>${t}</w:t></w:r></w:ins>`
const del = (id: number, t: string) => `<w:del ${by(id)}><w:r><w:delText>${t}</w:delText></w:r></w:del>`
const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const cell = (x: string) => `<w:tc><w:tcPr/>${x}</w:tc>`
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const src = () =>
  bareDocx(
    para('Alpha') +
      `<w:p>${fld('begin')}<w:r><w:instrText>TOC</w:instrText></w:r>${fld('separate')}${ins(1, 'One')}</w:p><w:p><w:pPr><w:rPr><w:del ${by(2)}/></w:rPr></w:pPr>${del(3, 'Two')}</w:p><w:p>${fld('end')}</w:p>` +
      `<w:p><w:r><w:rPr><w:b/><w:rPrChange ${by(4)}><w:rPr/></w:rPrChange></w:rPr><w:t>Look</w:t></w:r>${ins(5, 'new')}</w:p>` +
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr>${cell(`<w:p>${ins(6, 'in')}${del(7, 'out')}</w:p>`)}</w:tr></w:tbl>${para('cell')}`)}</w:tr><w:tr><w:trPr><w:del ${by(8)}/></w:trPr>${cell(para('row'))}</w:tr></w:tbl>` +
      `<w:p><w:r><w:t>Ome</w:t></w:r><w:ins ${by(9)}><w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/></w:ins><w:del ${by(10)}><w:r/></w:del><w:r><w:t>ga</w:t></w:r></w:p>`,
    {
      files: { 'word/header1.xml': wordPart('hdr', `<w:p>${ins(1, 'Head')}</w:p>`) },
      rels: `<Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/>`,
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>',
    },
  )

/** a header with changes, written in the room */
const HEAD = wordPart('hdr', `<w:p>${ins(1, 'Mine')}${del(2, 'Theirs')}</w:p>`)

async function join(hub: CollabHub, name: string, file: Blob, base = 0, page?: Page) {
  const x = await open(file)
  x.ed.input.sel = () => x.ed.input.lastSel
  x.ed.input.readSel = () => null
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const line = new MemoryTransport(hub, () => 1)
  return { ...x, line, collab: startCollab(x.client, { transport: line, room: 'd', user: { name }, base, keepUnsent: page ?? false }) }
}
type Copy = Awaited<ReturnType<typeof join>>
async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await Bun.sleep(3)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}
/** what a copy shows: text with its look and changes (however its runs are cut), marks, rows */
const said = (c: Copy) => {
  const tc = (x: { k: string; author?: string } | null | undefined) => (x ? `${x.k}:${x.author}` : '')
  const show = (b: Block): unknown =>
    b.t === 'tbl'
      ? b.rows.map((r) => [tc(r.tc), r.cells.map((x) => [tc(x.tc), x.blocks.map(show)])])
      : b.t === 'p' && [b.runs.map((r) => (r.t === 'text' ? [...r.text].map((ch) => [ch, r.s.b, tc(r.tc)]) : [[r.t, tc(r.tc)]])).flat(), tc(b.end), b.ps.align, !!b.ro]
  return JSON.stringify(c.st.blocks.map(show))
}
const paste = (c: Copy, pa: string) => {
  c.ed.input.lastSel = caret(pa)
  c.ed.pasteRich(caret(pa), { files: [], getData: (k: string) => (k === 'text/html' ? '<table><tr><td>h1</td><td>h2</td></tr></table>' : '') } as unknown as DataTransfer)
}
const digests = async (cs: Copy[]) => {
  const all = await Promise.all(cs.map((c) => (c.client as any).direct('collab.digest')))
  expect(new Set(all).size).toBe(1)
  return all[0] as string
}
const files = async (c: Copy) => {
  const zip = await ZipArchive.open(new BlobSource((await c.client.call('save')) as Blob))
  return (await zip.text('word/document.xml'))! + (await zip.text('word/header1.xml'))!
}

const ACTS: [string, (cs: Copy[]) => Promise<unknown>[], decided: boolean][] = [
  ['alone', ([a]) => [a.ed.reviewAll(true)], true],
  ['rejected', ([a]) => [a.ed.reviewAll(false)], true],
  ['while the other types where it changes something', ([a, b]) => [a.ed.reviewAll(true), Promise.resolve(opInsert(b.ed, caret('4', 2), 'xx')), Promise.resolve(opInsert(b.ed, caret('5.0.0.1', 4), '!'))], true],
  ['the other first', ([a, b]) => [Promise.resolve(opInsert(b.ed, caret('4', 2), 'xx')), a.ed.reviewAll(false), Promise.resolve(opInsert(b.ed, caret('6', 5), '!'))], true],
  ['one accepts, the other rejects', ([a, b]) => [a.ed.reviewAll(true), b.ed.reviewAll(false)], true],
  ['both suggest a deletion: a row, and all over the table; one typing in it', ([a, b]) => {
    for (const c of [a, b]) c.ed.setTracking(true)
    b.ed.input.lastSel = caret('5.0.0.1')
    b.ed.tableOp('delRow')
    opDelete(a.ed, { a: { pa: '4', o: 1 }, f: { pa: '6', o: 2 } })
    opInsert(b.ed, caret('5.0.0.1', 2), 'zz')
    return []
  }, false],
  ['both accept', ([a, b]) => [a.ed.reviewAll(true), b.ed.reviewAll(true)], true],
  ['accepted, and taken back', ([a]) => [a.ed.reviewAll(true).then(() => a.ed.undo())], false],
  ['accepted, taken back and done again, the other typing meanwhile', ([a, b]) => [a.ed.reviewAll(true).then(() => (a.ed.undo(), opInsert(b.ed, caret('4', 1), 'y'), a.ed.redo()))], true],
]

describe('accept / reject all in a room', () => {
  test.each(ACTS)('%s', async (_, act, decided) => {
    const file = await src()
    const hub = new CollabHub()
    const cs = [await join(hub, 'A', file), await join(hub, 'B', file)]
    await settle(cs)
    await Promise.all(act(cs))
    await settle(cs)
    await Bun.sleep(20)
    await settle(cs)
    const shown = cs.map(said)
    expect(shown[1]).toBe(shown[0])
    await digests(cs)
    const xml = await files(cs[0])
    if (decided) expect(xml).not.toMatch(MAY_CHANGE)
    else expect(xml).toMatch(/<w:trPr><w:del /)
    // one that joins later, and one from a snapshot
    const late = await join(hub, 'C', file)
    await settle([...cs, late])
    expect(said(late)).toBe(shown[0])
    const taken = await DocumentClient.open(file, { worker: false })
    hub.snapshot('d', decode<Snapshot>(encode(await compact(taken, { batches: hub.rooms.get('d')!.log }))))
    taken.destroy()
    const from = await join(hub, 'D', file, cs[0].collab.session.rev)
    await settle([...cs, late, from])
    expect(said(from)).toBe(shown[0])
    await digests([...cs, late, from])
    from.close()
    for (const c of [...cs, late]) c.close()
  })

  test('decided while a part was deleted, which came back, and taken back: both show the same', async () => {
    const file = await src()
    const hub = new CollabHub()
    const cs = [await join(hub, 'A', file), await join(hub, 'B', file)]
    await settle(cs)
    const before = cs.map(said)
    const [a, b] = cs
    for (const step of [() => opDelete(a.ed, { a: { pa: '0', o: 1 }, f: { pa: '6', o: 2 } }), () => b.ed.reviewAll(false), () => a.ed.undo(), () => b.ed.undo()]) {
      await step()
      await settle(cs)
    }
    expect(cs.map(said)).toEqual(before)
    await digests(cs)
    for (const c of cs) c.close()
  })

  test('while the connection is away it is done at once, and undo takes back that alone', async () => {
    const file = await src()
    const hub = new CollabHub()
    const cs = [await join(hub, 'A', file), await join(hub, 'B', file)]
    await settle(cs)
    const [a, b] = cs
    const text = () => [textOf(a.st.blocks[0]), textOf((a.st.blocks as Block[]).at(-1)!)]
    opInsert(a.ed, caret('6', 5), '!')
    await settle(cs)
    const before = said(b)
    a.line.close()
    expect((await a.ed.reviewAll(true)).left).toBe(0)
    expect(await a.ed.reviewAll(true)).toEqual({ done: 0, left: 0 })
    expect(await files(a)).not.toMatch(MAY_CHANGE)
    opInsert(a.ed, caret('0', 0), 'typed ')
    expect(text()).toEqual(['typed Alpha', 'Omega!'])
    a.ed.undo()
    expect([...text(), MAY_CHANGE.test(await files(a))]).toEqual(['Alpha', 'Omega!', false])
    a.ed.undo()
    await a.collab.session.idle()
    expect([...text(), MAY_CHANGE.test(await files(a))]).toEqual(['Alpha', 'Omega!', true])
    a.line.connect()
    await settle(cs)
    expect(cs.map(said)).toEqual([before, before])
    await digests(cs)
    a.line.close()
    await a.ed.reviewAll(true)
    a.line.connect()
    await settle(cs)
    expect(await files(b)).not.toMatch(MAY_CHANGE)
    await digests(cs)
    for (const c of cs) c.close()
  })

  const head = (c: Copy) => [c.ed.hfNow?.headers.header?.map(textOf), c.ed.pageNow]
  const MEANWHILE: [string, (b: Copy) => Promise<unknown>][] = [
    ['writes the header', (b) => b.client.call('docx.hf', { raw: { header: HEAD } })],
    ['rejects all', (b) => b.ed.reviewAll(false)],
    ['rejects all and takes it back', (b) => b.ed.reviewAll(false).then(() => b.ed.undo())],
    ['changes the page', (b) => b.client.call('docx.page', { ml: 40 })],
  ]
  for (const [what, act] of MEANWHILE)
    for (const [mine, then] of [['', () => {}], [', taken back', (a: Copy) => a.ed.undo()], [', taken back and done again', async (a: Copy) => (a.ed.undo(), await a.collab.session.idle(), a.ed.redo())]] as [string, (a: Copy) => unknown][])
      test(`decided while the connection is away${mine}, and the other ${what}`, async () => {
        const file = await src()
        const hub = new CollabHub()
        const cs = [await join(hub, 'A', file), await join(hub, 'B', file)]
        await settle(cs)
        const [a, b] = cs
        a.line.close()
        await a.ed.reviewAll(true)
        await then(a)
        opInsert(a.ed, caret('0', 0), 'typed ')
        await act(b)
        await Bun.sleep(20)
        a.line.connect()
        await settle(cs)
        await Bun.sleep(20)
        await settle(cs)
        const late = await join(hub, 'C', file)
        await settle([...cs, late])
        const shown = [...cs, late].map(said)
        expect(shown).toEqual([shown[2], shown[2], shown[2]])
        expect(head(a)).toEqual(head(b))
        await digests([...cs, late])
        for (const c of [...cs, late]) c.close()
      })

  test('decided while the connection is away, and the page loaded again', async () => {
    const file = await src()
    const hub = new CollabHub()
    const disk = new Disk()
    const page = disk.page()
    const [a, b] = [await join(hub, 'A', file, 0, page), await join(hub, 'B', file)]
    await settle([a, b])
    a.line.close()
    await a.ed.reviewAll(true)
    opInsert(a.ed, caret('0', 0), 'typed ')
    while (!a.collab.kept) await Bun.sleep(4)
    page.die()
    a.close()
    const again = await join(hub, 'A', file, 0, disk.page())
    for (let i = 0; i < 200 && textOf(b.st.blocks[0]) !== 'typed Alpha'; i++) await Bun.sleep(5)
    await settle([again, b])
    expect(said(again)).toBe(said(b))
    expect(await files(b)).not.toMatch(MAY_CHANGE)
    await digests([again, b])
    for (const c of [again, b]) c.close()
  })

  test('taken back while the connection is away, and the other decides what was written since', async () => {
    const file = await src()
    const hub = new CollabHub()
    const cs = [await join(hub, 'A', file), await join(hub, 'B', file)]
    await settle(cs)
    const [a, b] = cs
    await a.ed.reviewAll(false)
    await b.client.call('docx.hf', { raw: { header: HEAD } })
    await settle(cs)
    a.line.close()
    a.ed.undo()
    await b.ed.reviewAll(true)
    a.line.connect()
    await settle(cs)
    expect(head(a)).toEqual([['Mine'], undefined])
    expect(head(b)).toEqual(head(a))
    await digests(cs)
    for (const c of cs) c.close()
  })

  test('decided right after a header was written, which waits for the others', async () => {
    const file = await src()
    const hub = new CollabHub()
    const cs = [await join(hub, 'A', file), await join(hub, 'B', file)]
    await settle(cs)
    const [a, b] = cs
    const wrote = a.client.call('docx.hf', { raw: { header: HEAD } })
    await a.ed.reviewAll(true)
    await wrote
    await settle(cs)
    expect(head(a)).toEqual([['Mine'], undefined])
    expect(head(b)).toEqual(head(a))
    await digests(cs)
    for (const c of cs) c.close()
  })

  test('what was done in the file ahead of time, and is not put in the document after all, is taken back', async () => {
    const x = await open(await src())
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    const adapter = new DocxCollab(x.client)
    await adapter.ready()
    const op = { t: 'call', method: 'docx.settle', args: ['k', true] } as const
    const was = await adapter.digest()
    await adapter.prepare([op as never], [])
    adapter.taskDone()
    expect(await adapter.digest()).toBe(was)
    const { undo } = await adapter.apply(op as never, 'replay')
    adapter.taskDone()
    const now = await adapter.digest()
    expect(now).not.toBe(was)
    await adapter.revert(undo)
    await adapter.apply(op as never, 'replay')
    adapter.taskDone()
    expect(await adapter.digest()).toBe(now)
    await adapter.revert(undo)
    adapter.taskDone()
    expect(await adapter.digest()).toBe(was)
    adapter.dispose()
    x.close()
  })

  test('the call is taken as a client makes it, and nothing else', () => {
    expect(isSharedCall('docx.settle', ['k', true])).toBe(true)
    expect(isSharedCall('docx.settle', ['k', null])).toBe(true)
    for (const args of [['', true], ['k'], ['k', 1], [1, true], ['k'.repeat(61), true], ['k', true, 1]]) expect(isSharedCall('docx.settle', args)).toBe(false)
    expect(isSharedCall('docx.changes', [true])).toBe(false)
  })
})

describe('random edits, all changes decided and taken back among them: every copy saves the same', () => {
  const RUNS = Number(process.env.FUZZ_SEEDS ?? 12)
  const FROM = Number(process.env.FUZZ_FROM ?? 0)
  for (let run = FROM; run < FROM + RUNS; run++) {
    test(`run ${run}`, async () => {
      let seed = run * 911 + 7
      const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
      const file = await src()
      const hub = new CollabHub()
      const cs = [await join(hub, 'A', file), await join(hub, 'B', file)]
      await settle(cs)
      const log: string[] = []
      for (let step = 0; step < 6; step++) {
        const acts: Promise<unknown>[] = []
        for (let k = 1 + rnd(3), who = rnd(2); k; k--, who = 1 - who) {
          const c = cs[who]
          const pas = (c.st.blocks as Block[]).flatMap((b, bi) => (b.t === 'p' ? [String(bi)] : b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.flatMap((x, ci) => x.blocks.flatMap((_, pi) => (c.ed.para(`${bi}.${ri}.${ci}.${pi}`) ? [`${bi}.${ri}.${ci}.${pi}`] : [])))) : [])).filter((pa) => c.ed.para(pa))
          const pa = pas[rnd(pas.length)]
          const n = textOf(c.ed.para(pa)!).length
          const [o, what] = [rnd(n + 1), rnd(15)]
          log.push(`${'AB'[who]} ${what} ${pa}:${o}`)
          c.ed.input.lastSel = caret(pa, o)
          if (what < 3) opInsert(c.ed, caret(pa, o), 'xyz'[what])
          else if (what === 3) opEnter(c.ed, caret(pa, o))
          else if (what === 4) opBackspace(c.ed, caret(pa, o))
          else if (what === 5) opDelete(c.ed, { a: { pa, o: 0 }, f: { pa, o } })
          else if (what === 6) c.ed.setTracking(!c.ed.tracking)
          else if (what === 7) c.ed.undo()
          else if (what === 8) c.ed.redo()
          else if (what === 9) acts.push(c.ed.reviewAll(!!rnd(2)))
          else if (what === 10) c.ed.tableOp((['rowAbove', 'rowBelow', 'delRow', 'colLeft', 'delCol', 'delTable'] as const)[rnd(6)])
          else if (what === 11) {
            c.line.close()
            setTimeout(() => c.line.connect(), rnd(30))
          } else if (what === 12) acts.push(c.client.call('docx.hf', { raw: { header: HEAD } }))
          else if (what === 13) paste(c, pa)
          else {
            // (a selection from a paragraph over a table)
            const top = pas.filter((x) => !x.includes('.'))
            const [i, j] = [rnd(top.length), rnd(top.length)].sort((x, y) => x - y)
            const over = { a: { pa: top[i], o: 1 }, f: { pa: top[j], o: 1 } }
            if (i < j && [over.a, over.f].every((x) => textOf(c.ed.para(x.pa)!).length)) rnd(2) ? opDelete(c.ed, over) : opInsert(c.ed, over, 'w')
          }
          if (rnd(2)) await Bun.sleep(rnd(4))
        }
        await Promise.all(acts)
        await settle(cs)
      }
      const shown = cs.map(said)
      if (shown[0] !== shown[1]) throw new Error(`the copies differ: ${log.join(', ')}\n${shown.join('\n')}`)
      await digests(cs)
      const late = await join(hub, 'C', file)
      await settle([...cs, late])
      await digests([...cs, late])
      // whatever was made of it, all of it can be decided
      expect((await cs[0].ed.reviewAll(!!rnd(2))).left).toBe(0)
      await settle([...cs, late])
      await digests([...cs, late])
      const xml = await files(late)
      expect(xml).not.toMatch(MAY_CHANGE)
      expect(problems(xml.replace(/^[^]*?<w:body>|<w:sectPr[^]*$/g, '')).filter((x) => !/^field|instruction outside/.test(x))).toEqual([])
      for (const c of [...cs, late]) c.close()
    })
  }
})

test('cells pasted over one with several paragraphs, with tracking on: each copy has what was pasted, and what Undo gives back', async () => {
  const hub = new CollabHub()
  const file = await bareDocx(para('a') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(para('one') + para('two'))}${cell(para('b'))}</w:tr></w:tbl>` + para('z'))
  const cs = [await join(hub, 'A', file), await join(hub, 'B', file)]
  await settle(cs)
  const before = said(cs[1])
  cs[0].ed.setTracking(true)
  paste(cs[0], '1.0.0.0')
  await settle(cs)
  expect(said(cs[0])).toContain('["h",')
  expect(said(cs[1])).toBe(said(cs[0]))
  await digests(cs)
  while (cs[0].ed.canUndo) {
    cs[0].ed.undo()
    await settle(cs)
  }
  expect(cs.map(said)).toEqual([before, before])
  await digests(cs)
  for (const c of cs) c.close()
})
