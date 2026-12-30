/**
 * A field's marks and instruction take no room and are not seen: no edit leaves a field without one of them, and the
 * runs written beside comment marks keep what they are.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { opBackspace, opDeleteForward } from '../src/react/edit/input'
import { clients, commentParts, field, fld, instr, open, p, rangeEnd, rangeStart, run } from './docx-holds'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

type Doc = Awaited<ReturnType<typeof open>>
const back = async (x: Doc, o: number, i = 0, word = false) => {
  opBackspace(x.ed, x.sel(o, o, i), word)
  await x.settle()
}
const forward = async (x: Doc, o: number, i = 0, word = false) => {
  opDeleteForward(x.ed, x.sel(o, o, i), word)
  await x.settle()
}
/** what the body reads as: a field in brackets (its result), paragraphs split by `/` */
const reads = (body: string) =>
  [...body.matchAll(/<w:p[ >]([\s\S]*?)<\/w:p>|<w:p>([\s\S]*?)<\/w:p>/g)]
    .map((m) =>
      [...(m[1] ?? m[2]).matchAll(/fldCharType="(\w+)"|<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((x) => (x[1] === 'begin' ? '[' : x[1] === 'end' ? ']' : x[1] ? '|' : x[2])).join(''),
    )
    .join(' / ')
const saved = async (x: Doc) => reads((await x.save()).body)

// a0 k1 [begin]2 [instruction]3 [separate]4 2024 at 5–8 [end]9 c10 p11
const DATE = p(run('ak'), field('DATE', run('2024')), run('cp'))

describe('one key goes past a field’s marks to what is seen', () => {
  for (const [name, key, o, want] of [
    ['Backspace after the field takes the last of its result', back, 10, 'ak[|202]cp'],
    ['Backspace at the start of the result takes what is before the field', back, 5, 'a[|2024]cp'],
    ['Delete before the field takes the first of its result', forward, 2, 'ak[|024]cp'],
    ['Delete at the end of the result takes what is after the field', forward, 9, 'ak[|2024]p'],
  ] as const)
    test(name, async () => {
      const x = await open(DATE)
      await key(x, o)
      expect(await saved(x)).toBe(want)
    })

  test('at the end of a paragraph that ends in a field, and at the start of one that begins with it', async () => {
    const x = await open(p(field('DATE', run('2024'))) + p(run('end')))
    await back(x, x.end(0))
    expect(await saved(x)).toBe('[|202] / end')
    await forward(x, x.end(0))
    expect(await saved(x)).toBe('[|202]end')
    await forward(x, 0)
    expect(await saved(x)).toBe('[|02]end')
  })

  test('a result corrected at its end stays in the field', async () => {
    const x = await open(DATE)
    await back(x, 10)
    await x.type('5', x.ed.input.sel()?.a.o ?? 8)
    expect(await saved(x)).toBe('ak[|2025]cp')
  })
})

describe('a range takes a field whole or leaves its marks', () => {
  for (const [name, a, b, want] of [
    ['a part of the result and what is after it', 7, 11, 'ak[|20]p'],
    ['what is before the field and a part of its result', 1, 7, 'a[|24]cp'],
    ['all of the text of the result', 5, 9, 'ak[|]cp'],
    ['the whole field', 2, 10, 'akcp'],
    ['more than the whole field', 1, 11, 'ap'],
  ] as const)
    test(name, async () => {
      const x = await open(DATE)
      await x.erase(a, b)
      expect(await saved(x)).toBe(want)
    })

  test('typed over a selection that ends in a field: the marks stay', async () => {
    const x = await open(DATE)
    await x.type('z', 1, 7)
    expect(await saved(x)).toBe('az[|24]cp')
  })

  for (const [name, o, want] of [
    ['inside the result: after the field', 7, 'ak[|2024] / cp'],
    ['at the start of the result: before the field', 5, 'ak / [|2024]cp'],
    ['inside the instruction: before the field', 3, 'ak / [|2024]cp'],
  ] as const)
    test(`Enter does not cut a field: ${name}`, async () => {
      const x = await open(DATE)
      await x.enter(o)
      expect(await saved(x)).toBe(want)
    })

  test('typed where the instruction is stands before the field', async () => {
    const x = await open(DATE)
    await x.type('q', 3)
    expect((await x.save()).body).toContain('>akq</w:t></w:r><w:r><w:fldChar')
  })

  test('suggesting: what is struck out stays on the side of the field mark it was on', async () => {
    const x = await open(DATE)
    x.ed.setTracking(true)
    await x.erase(7, 11)
    const body = (await x.save()).body
    expect(body).toMatch(/>20<[\s\S]*<w:delText[^>]*>24<[\s\S]*fldCharType="end"[\s\S]*<w:delText[^>]*>c</)
  })

  test('a field inside the instruction of another stays with it, and goes with it', async () => {
    const x = await open(p(run('if '), fld('begin'), instr('IF '), field('PAGE', run('1')), instr(' = 1'), fld('separate'), run('yes'), fld('end'), run(' end')))
    const before = (await x.save()).body
    await x.erase(0, 2)
    await x.erase(1, x.text().indexOf('yes') + 1)
    const after = (await x.save()).body
    expect(after.match(/fldCharType/g)).toHaveLength(before.match(/fldCharType/g)!.length)
    expect(after).toContain('>es<')
    await x.erase(0, x.end())
    expect((await x.save()).body).not.toContain('fldChar')
  })
})

describe('a mark that shares its run is a mark as any other', () => {
  const [B, S, E] = ['begin', 'separate', 'end'].map((type) => `<w:fldChar w:fldCharType="${type}"/>`)
  const I = '<w:instrText> REF x </w:instrText>'
  const T = '<w:t>2024</w:t>'
  const r = (inside: string) => `<w:r>${inside}</w:r>`
  for (const [name, middle] of [
    ['separate and result', r(B) + r(I) + r(S + T) + r(E)],
    ['result and end', r(B) + r(I) + r(S) + r(T + E)],
    ['all of the field', r(B + I + S + T + E)],
    ['begin, instruction and separate', r(B + I + S) + r(T) + r(E)],
    ['text before and begin', r('<w:t>x</w:t>' + B) + r(I) + r(S) + r(T) + r(E)],
  ] as const)
    test(`${name} in one run: unedited it stays byte for byte; typed in, and deleted to the end, the field is whole or gone`, async () => {
      const body = p(run('ak'), middle, run('cp'))
      expect((await (await open(body)).save()).body).toBe(body)
      const x = await open(body)
      const at = x.text().indexOf('2024') + 2
      await x.type('Z', at)
      const lead = middle.includes('>x<') ? 'akx' : 'ak'
      expect(await saved(x)).toBe(`${lead}[|20Z24]cp`)
      await x.erase(1, x.text().indexOf('20Z24') + 2)
      expect(await saved(x)).toBe('a[|Z24]cp')
      await x.erase(0, x.end())
      expect((await x.save()).body).not.toContain('fldChar')
    })
})

describe('what else a mark’s run holds', () => {
  const [B, S, E] = ['begin', 'separate', 'end'].map((type) => `<w:fldChar w:fldCharType="${type}"/>`)
  const I = '<w:instrText> REF x </w:instrText>'
  const T = '<w:t>2024</w:t>'
  const PTAB = '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>'
  const r = (inside: string) => `<w:r>${inside}</w:r>`
  const count = (xml: string, what: string | RegExp) => xml.split(what).length - 1

  for (const [name, middle] of [
    ['with the begin mark', r(B + PTAB) + r(I) + r(S) + r(T) + r(E)],
    ['in the instruction', r(B) + r(I + PTAB) + r(S) + r(T) + r(E)],
    ['in the result, with the end mark', r(B) + r(I) + r(S) + r(T + PTAB + E)],
  ] as const)
    test(`an absolute tab ${name}: kept once when typed beside, gone with everything, and no lone mark`, async () => {
      const x = await open(p(run('ak'), middle, run('cp')))
      await x.type('Z', 0)
      const body = (await x.save()).body
      expect(count(body, PTAB)).toBe(1)
      expect(count(body, 'fldChar ')).toBe(3)
      await x.erase(0, x.end())
      expect((await x.save()).body).not.toContain('fldChar')
    })

  for (const [name, held, middle] of [
    ['text after the begin mark', '<w:t>q</w:t>', r(B + '<w:t>q</w:t>') + r(I) + r(S) + r(T) + r(E)],
    ['text before the separate mark', '<w:t>q</w:t>', r(B) + r(I) + r('<w:t>q</w:t>' + S) + r(T) + r(E)],
    ['a tab between instructions', '<w:tab/>', r(B) + r(I + '<w:tab/>' + I) + r(S) + r(T) + r(E)],
    ['a symbol in the instruction', '<w:sym w:font="Wingdings" w:char="F0E0"/>', r(B + '<w:sym w:font="Wingdings" w:char="F0E0"/>' + I) + r(S) + r(T) + r(E)],
  ] as const)
    test(`${name} is kept in the instruction when the paragraph is edited`, async () => {
      const x = await open(p(run('ak'), middle, run('cp')))
      await x.type('Z', 0)
      const body = (await x.save()).body
      expect(count(body, held)).toBe(1)
      expect(body.indexOf(held)).toBeGreaterThan(body.indexOf('"begin"'))
      expect(body.indexOf(held)).toBeLessThan(body.indexOf('"separate"'))
    })

  for (const [name, mark] of [['begin', 0], ['end', 1]] as const)
    test(`a comment’s reference in the run of the ${name} mark is written once`, async () => {
      const REF = '<w:commentReference w:id="1"/>'
      const middle = r(B + (mark ? '' : REF)) + r(I) + r(S) + r(T) + r(E + (mark ? REF : ''))
      const x = await open(p(run('ak'), '<w:commentRangeStart w:id="1"/>', middle, '<w:commentRangeEnd w:id="1"/>', run('cp')), commentParts())
      await x.type('Z', 0)
      expect(count((await x.save()).body, '<w:commentReference ')).toBe(1)
    })
})

describe('runs written beside comment marks are counted', () => {
  const POINT = rangeStart() + rangeEnd()
  for (const [name, body] of [
    ['before a field', p(POINT, field('DATE', run('2024')))],
    ['between text and a field', p(run('on '), POINT, field('DATE', run('2024')))],
    ['before a link written as a field', p(POINT, field('HYPERLINK "https://a.example"', run('2024')), run(' more'))],
  ] as const)
    test(`an empty range ${name}: Enter and Delete, and Enter, typing and Backspace, give the paragraph back`, async () => {
      const x = await open(body + p(run('end')), commentParts())
      const before = await saved(x)
      const last = x.end(0)
      await x.enter(last)
      await forward(x, last)
      expect(await saved(x)).toBe(before)
      await x.enter(last)
      await x.type('q', 0, 0, 1)
      await back(x, 1, 1)
      await back(x, 0, 1)
      expect(await saved(x)).toBe(before)
      const xml = (await x.save()).body
      expect(xml.match(/2024/g)).toHaveLength(1)
      expect(xml.match(/fldCharType="begin"/g)).toHaveLength(1)
      expect(xml.match(/fldCharType="end"/g)).toHaveLength(1)
      expect(xml.match(/commentRangeStart/g)).toHaveLength(1)
    })
})
