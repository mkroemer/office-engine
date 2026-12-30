/** Indents and spacing of paragraphs set in the document editor: the spacing menu and the Paragraph dialog (#869) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { ParaShape } from '../src/react/docx/DocxEditor'
import { opEnter } from '../src/react/edit/input'
import { bareDocx, item, listParts, para } from './docx-builder'
import { caret, load } from './docx-table-harness'
import { odtFile } from './odt-builder'
import { closeAll, open as openOdt } from './odt-check'

type Doc = Awaited<ReturnType<typeof load>>
const open: Doc[] = []
afterEach(() => open.splice(0).forEach((d) => d.close()))
async function doc(body: string, parts = {}) {
  const d = await load(await bareDocx(body, parts))
  open.push(d)
  return d
}
/** the paragraph settings of each paragraph of the file, `-` for one without */
const pPrs = async (d: Doc) => [...(await d.xml()).matchAll(/<w:p>(?:<w:pPr>(.*?)<\/w:pPr>)?/g)].map((m) => m[1] ?? '-')
async function put(d: Doc, set: Partial<ParaShape>, from: string, to = from) {
  d.ed.setShape(d.ed.paraShape({ a: { pa: from, o: 0 }, f: { pa: to, o: 1 } })!.paras, set)
  await d.settle()
}
const at = (d: Doc, pa: string) => d.ed.paraShape(caret(pa))!.shape
const NONE: ParaShape = { before: 0, after: 0, left: 0, right: 0, first: 0, line: 1, rule: 'auto' }

describe('what the dialog sets', () => {
  for (const [name, set, xml] of [
    ['space', { before: 6, after: 12.5 }, '<w:spacing w:before="120" w:after="250"/>'],
    ['a first line', { first: 28.35 }, '<w:ind w:firstLine="567"/>'],
    ['a hanging indent: the other lines are further in', { first: -36 }, '<w:ind w:hanging="720" w:left="720"/>'],
    ['a hanging indent from a left one', { first: -36, left: 18 }, '<w:ind w:hanging="720" w:left="1080"/>'],
    ['left and right', { left: 36, right: 20 }, '<w:ind w:left="720" w:right="400"/>'],
    ['lines of a height', { line: 18, rule: 'exact' }, '<w:spacing w:line="360" w:lineRule="exact"/>'],
    ['lines of a height at least', { line: 14.5, rule: 'atLeast' }, '<w:spacing w:line="290" w:lineRule="atLeast"/>'],
    ['another multiple', { line: 1.25, rule: 'auto' }, '<w:spacing w:line="300" w:lineRule="auto"/>'],
  ] as [string, Partial<ParaShape>, string][])
    test(`${name}: in the file, shown again, and undone`, async () => {
      const d = await doc(para('one') + para('two'))
      await put(d, set, '0')
      const tags = (s: string) => [...s.matchAll(/[\w:]+="[^"]*"/g)].map((m) => m[0]).sort()
      const [first, second] = await pPrs(d)
      expect(tags(first)).toEqual(tags(xml))
      expect(second).toBe('-')
      expect(at(d, '0')).toEqual({ ...NONE, ...set })
      const again = await d.reopen()
      open.push(again)
      expect(at(again, '0')).toEqual({ ...NONE, ...set })
      d.ed.undo()
      await d.settle()
      expect(await pPrs(d)).toEqual(['-', '-'])
      expect(d.ed.canUndo).toBe(false)
      d.ed.redo()
      await d.settle()
      expect(tags((await pPrs(d))[0])).toEqual(tags(xml))
    })

  test('what the paragraphs do not share is not there, and stays with each when something else is set', async () => {
    const d = await doc(para('a', '<w:spacing w:before="120" w:after="60"/><w:ind w:left="720" w:hanging="360"/>') + para('b', '<w:spacing w:before="120" w:after="100"/><w:ind w:left="400"/>'))
    const both = d.ed.paraShape({ a: { pa: '0', o: 0 }, f: { pa: '1', o: 1 } })!
    expect(both.shape).toEqual({ before: 6, right: 0, line: 1, rule: 'auto' })
    d.ed.setShape(both.paras, { left: 10 })
    await d.settle()
    expect(at(d, '0')).toMatchObject({ left: 10, first: -18, after: 3 })
    expect(at(d, '1')).toMatchObject({ left: 10, first: 0, after: 5 })
    expect((await pPrs(d))[0]).toContain('<w:ind w:left="560" w:hanging="360"/>')
  })

  test('the same again is no step of Undo, and only what differs is written', async () => {
    const d = await doc(para('a', '<w:ind w:left="720" w:hanging="360"/>') + para('b'))
    const before = await d.xml()
    await put(d, { left: 18, first: -18, before: 0, line: 1, rule: 'auto', right: 0 }, '0')
    expect(d.ed.canUndo).toBe(false)
    expect(await d.xml()).toBe(before)
  })

  test('over the style: none is written as none, and a length in characters or lines goes', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="N"><w:name w:val="Asian"/><w:pPr><w:spacing w:beforeLines="50" w:before="120" w:line="400" w:lineRule="exact"/><w:ind w:firstLineChars="200" w:firstLine="420" w:rightChars="100" w:right="210"/></w:pPr></w:style>'
    const d = await doc(para('a', '<w:pStyle w:val="N"/>') + para('b', '<w:pStyle w:val="N"/><w:ind w:hangingChars="100" w:hanging="210" w:endChars="100" w:end="210"/>'), { styles })
    expect(at(d, '0')).toMatchObject({ first: 21, right: 10.5, before: 6, line: 20, rule: 'exact' })
    await put(d, { first: 0, right: 0, before: 0, line: 1, rule: 'auto' }, '0', '1')
    const [a, b] = await pPrs(d)
    for (const x of [a, b]) {
      expect(x).toContain('w:firstLine="0"')
      expect(x).toContain('w:firstLineChars="0"')
      expect(x).toContain('w:right="0"')
      expect(x).toContain('w:rightChars="0"')
      expect(x).toContain('w:beforeLines="0"')
      expect(x).toContain('w:line="240" w:lineRule="auto"')
      expect(x).not.toMatch(/hanging|w:end/)
    }
    const again = await d.reopen()
    open.push(again)
    expect(at(again, '0')).toEqual(NONE)
    // (its first line stood out of the text, and still does)
    expect(at(again, '1')).toEqual({ ...NONE, left: -10.5 })
  })

  test('left and right are sides of the page in a right-to-left paragraph', async () => {
    const d = await doc(para('שלום', '<w:bidi/><w:ind w:left="720" w:hanging="360"/>'))
    expect(at(d, '0')).toMatchObject({ left: 0, right: 18, first: -18 })
    await put(d, { left: 5, right: 28 }, '0')
    expect((await pPrs(d))[0]).toContain('<w:ind w:left="920" w:hanging="360" w:right="100"/>')
    expect(at(d, '0')).toMatchObject({ left: 5, right: 28, first: -18 })
  })

  test('an indent of the file below zero stays when another setting changes', async () => {
    const d = await doc(para('a', '<w:ind w:left="-400" w:right="-200"/>'))
    await put(d, { before: 6 }, '0')
    expect((await pPrs(d))[0]).toContain('<w:ind w:left="-400" w:right="-200"/>')
    await put(d, { right: 0 }, '0')
    expect((await pPrs(d))[0]).toContain('<w:ind w:left="-400" w:right="0"/>')
  })

  for (const [name, ind, set, want] of [
    ['indented', 'w:left="-567"', { first: 36 }, 'w:left="-567" w:firstLine="720"'],
    ['hanging', 'w:left="-567"', { first: -18 }, 'w:left="-207" w:hanging="360"'],
    ['no indent any more', 'w:left="-360" w:hanging="360"', { first: 0 }, 'w:left="-720" w:firstLine="0"'],
    ['less hanging', 'w:left="0" w:hanging="720"', { first: -18 }, 'w:left="-360" w:hanging="360"'],
    ['the other side', 'w:left="-567" w:right="-300" w:firstLine="200"', { right: 10 }, 'w:left="-567" w:right="200" w:firstLine="200"'],
    ['given by "start" and "end"', 'w:start="-567" w:end="-300"', { first: 36 }, 'w:start="-567" w:end="-300" w:firstLine="720"'],
    ['in characters too', 'w:leftChars="-270" w:left="-567" w:rightChars="-100" w:right="-210"', { first: 36 }, 'w:leftChars="-270" w:left="-567" w:rightChars="-100" w:right="-210" w:firstLine="720"'],
  ] as [string, string, Partial<ParaShape>, string][])
    test(`a left indent below zero, and the first line ${name}: the line furthest out stays where it is`, async () => {
      for (const styled of [false, true]) {
        // (by the paragraph itself, and by its style, which is then not written again)
        const d = await doc(para('a', styled ? '<w:pStyle w:val="N"/>' : `<w:ind ${ind}/>`), styled ? { styles: `<w:style w:type="paragraph" w:styleId="N"><w:name w:val="Out"/><w:pPr><w:ind ${ind}/></w:pPr></w:style>` } : {})
        const was = at(d, '0')
        await put(d, set, '0')
        const said = Object.fromEntries([...(await pPrs(d))[0].matchAll(/w:(\w+)="(-?\d+)"/g)].map((m) => [m[1], m[2]]))
        if (!styled) expect(said).toEqual(Object.fromEntries([...want.matchAll(/w:(\w+)="(-?\d+)"/g)].map((m) => [m[1], m[2]])))
        const again = await d.reopen()
        open.push(again)
        const now = at(again, '0')
        expect([now.left, now.right].map((x) => Math.round(x! * 20))).toEqual([Math.round((set.left ?? was.left!) * 20), Math.round((set.right ?? was.right!) * 20)])
        expect(now.first).toBe(set.first ?? was.first!)
        d.ed.undo()
        await d.settle()
        expect(at(d, '0')).toEqual(was)
      }
    })

  test('one below zero in a right-to-left paragraph, and several at once', async () => {
    const d = await doc(para('שלום', '<w:bidi/><w:ind w:left="-567"/>') + para('b', '<w:ind w:left="-200" w:hanging="100"/>') + para('c'))
    await put(d, { first: 18 }, '0', '2')
    expect((await pPrs(d)).map((x) => [...x.matchAll(/w:(left|firstLine)="(-?\d+)"/g)].map((m) => m[2]).join())).toEqual(['-567,360', '-300,360', '360'])
  })

  test('automatic space is what is shown: another number takes its place, and it stays where nothing is set', async () => {
    const AUTO = '<w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/>'
    const d = await doc(para('a', AUTO) + para('b', AUTO))
    expect(at(d, '0')).toMatchObject({ before: 14, after: 14 })
    await put(d, { before: 20 }, '0')
    expect((await pPrs(d))[0]).toBe('<w:spacing w:before="400" w:after="100" w:afterAutospacing="1"/>')
    expect(at(d, '0')).toMatchObject({ before: 20, after: 14 })
    await put(d, { first: 10 }, '1')
    expect((await pPrs(d))[1]).toBe(`${AUTO}<w:ind w:firstLine="200"/>`)
    // (the menu says "Remove", as there is a space)
    d.ed.input.lastSel = caret('1')
    d.ed.toggleSpace('before')
    await d.settle()
    expect(at(d, '1')).toMatchObject({ before: 0, after: 14 })
    expect((await pPrs(d))[1]).toContain('<w:spacing w:before="0" w:after="100" w:afterAutospacing="1"/>')
  })

  test('a list item keeps its marker, and says its own indent over the one of its level', async () => {
    const d = await doc(item('one') + item('two'), listParts('<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'))
    expect(at(d, '0')).toMatchObject({ left: 18, first: -18 })
    await put(d, { left: 36 }, '0')
    expect((await pPrs(d))[0]).toContain('<w:ind w:left="1080"/>')
    expect(at(d, '0')).toMatchObject({ left: 36, first: -18 })
    expect(d.ed.para('0')?.marker?.text).toBe('1.')
    expect(at(d, '1')).toMatchObject({ left: 18, first: -18 })
  })

  test('in a table cell, with changes tracked and in a new paragraph after Enter', async () => {
    const d = await doc(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para('cell')}</w:tc></w:tr></w:tbl>${para('end')}`)
    d.ed.setTracking(true)
    await put(d, { before: 6, first: 10 }, '0.0.0.0')
    expect((await pPrs(d))[0]).toBe('<w:spacing w:before="120"/><w:ind w:firstLine="200"/>')
    await put(d, { line: 18, rule: 'exact' }, '1')
    opEnter(d.ed, caret('1', 3))
    await d.settle()
    expect(at(d, '2')).toMatchObject({ line: 18, rule: 'exact' })
  })

  test('a multiple of the menu after a height in points', async () => {
    const d = await doc(para('one'))
    await put(d, { line: 18, rule: 'exact' }, '0')
    expect(d.ed.state(caret('0'))?.line).toBeUndefined()
    d.ed.setPara({ line: 1.5 }, { line: 1.5, lineRule: 'auto' }, caret('0'))
    await d.settle()
    expect((await pPrs(d))[0]).toBe('<w:spacing w:line="360" w:lineRule="auto"/>')
    expect(d.ed.state(caret('0'))?.line).toBe(1.5)
  })
})

describe('the paragraphs are found where they are when the dialog is answered', () => {
  test('one typed above meanwhile, one that is gone', async () => {
    const d = await doc(para('one') + para('two') + para('three'))
    const { paras } = d.ed.paraShape({ a: { pa: '1', o: 0 }, f: { pa: '2', o: 2 } })!
    opEnter(d.ed, caret('0', 0))
    opEnter(d.ed, caret('0', 0))
    await d.settle()
    d.ed.setShape(paras, { before: 6 })
    await d.settle()
    expect(d.st.blocks.map((b: any) => b.ps.before ?? 0)).toEqual([0, 0, 0, 6, 6])
    d.ed.setShape([{ pa: '9', pid: 12345 }], { before: 9 })
    expect(d.st.blocks.map((b: any) => b.ps.before ?? 0)).toEqual([0, 0, 0, 6, 6])
  })
})

describe('"Add space" and "Remove space" of the menu', () => {
  test('one that has some keeps it; removed from all; each one step', async () => {
    const d = await doc(para('a') + para('b', '<w:spacing w:before="600"/>') + para('c'))
    d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '2', o: 1 } }
    expect(d.ed.state()).toMatchObject({ before: 0, after: 0 })
    d.ed.toggleSpace('before')
    await d.settle()
    expect(d.st.blocks.map((b: any) => b.ps.before)).toEqual([12, 30, 12])
    expect(d.ed.state()).toMatchObject({ before: 12, after: 0 })
    d.ed.toggleSpace('before')
    await d.settle()
    expect(d.st.blocks.map((b: any) => b.ps.before ?? 0)).toEqual([0, 0, 0])
    d.ed.toggleSpace('after')
    await d.settle()
    expect(d.st.blocks.map((b: any) => b.ps.after)).toEqual([12, 12, 12])
    for (let i = 0; i < 3; i++) d.ed.undo()
    await d.settle()
    expect(d.st.blocks.map((b: any) => b.ps.before ?? 0)).toEqual([0, 30, 0])
    expect(d.ed.canUndo).toBe(false)
  })
})

test('an OpenDocument text keeps them in its own words', async () => {
  const d = await openOdt(await odtFile({ body: '<text:p text:style-name="Standard">one</text:p><text:p text:style-name="Standard">two</text:p>' }))
  const set: ParaShape = { before: 6, after: 3, left: 18, right: 9, first: -18, line: 18, rule: 'atLeast' }
  d.ed.setShape(d.ed.paraShape(caret('0'))!.paras, set)
  await d.settle()
  const { content, blob } = await d.save()
  expect(content).toContain('fo:text-indent="-18pt"')
  expect(content).toContain('style:line-height-at-least="18pt"')
  const again = await openOdt(blob)
  expect(again.ed.paraShape(caret('0'))!.shape).toEqual(set)
  expect(again.ed.paraShape(caret('1'))!.shape).toEqual(NONE)
  closeAll()
})

test('an indent below zero of an OpenDocument text stays too', async () => {
  const d = await openOdt(await odtFile({ auto: '<style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:margin-left="-1cm" fo:margin-right="-0.5cm"/></style:style>', body: '<text:p text:style-name="P1">one</text:p>' }))
  const was = d.ed.paraShape(caret('0'))!.shape
  expect(was.left).toBeLessThan(-28)
  d.ed.setShape(d.ed.paraShape(caret('0'))!.paras, { first: 18 })
  await d.settle()
  const again = await openOdt((await d.save()).blob)
  const now = again.ed.paraShape(caret('0'))!.shape
  expect(now.first).toBe(18)
  for (const k of ['left', 'right'] as const) expect(now[k]).toBeCloseTo(was[k]!, 1)
  closeAll()
})

test('two people set different things of one paragraph at once: every copy ends equal', async () => {
  const src = await bareDocx(para('one') + para('two'))
  const hub = new CollabHub()
  const all = await Promise.all(
    ['A', 'B'].map(async (name) => {
      const e = await load(src)
      open.push(e)
      registerHost(e.client, 'docx', { editor: e.ed, st: e.st })
      return { ...e, collab: startCollab(e.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }),
  )
  const quiet = async () => {
    for (let i = 0; i < 2000; i++) {
      await new Promise((r) => setTimeout(r, i < 10 ? 2 : 1))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.session.rev === all[0].collab.session.rev && !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live')) return
    }
    throw new Error('did not settle')
  }
  await quiet()
  const [a, b] = all
  const put = (d: typeof a, pa: string, set: Partial<ParaShape>) => d.ed.setShape(d.ed.paraShape(caret(pa))!.paras, set)
  put(a, '0', { before: 6, first: -36 })
  put(b, '1', { line: 18, rule: 'exact', right: 10 })
  await quiet()
  put(a, '1', { after: 3 })
  await quiet()
  expect(await a.xml()).toBe(await b.xml())
  expect(b.ed.paraShape(caret('0'))!.shape).toMatchObject({ before: 6, first: -36, left: 0 })
  expect(a.ed.paraShape(caret('1'))!.shape).toMatchObject({ line: 18, rule: 'exact', right: 10, after: 3 })
  all.forEach((x) => x.collab.close())
})
