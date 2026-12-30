/**
 * The header / footer dialog writes its text back to the part: whatever fields the part has, a letter typed leaves each
 * with its instruction, and no token is written as text.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import type { HFSetResult } from '../src/core/docx/types'
import { ZipArchive } from '../src/core/zip'
import { partOf, strayTokens } from '../src/react/docx/HeaderFooterDialog'
import { clients, field, fld, instr, open, p, run, sdt } from './docx-holds'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const doc = (footer: string) =>
  open(p(run('body')), {
    sectPr: '<w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="12240" w:h="15840"/>',
    files: { 'word/footer1.xml': `<w:ftr ${NS}>${footer}</w:ftr>` },
    rels: '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
    types: '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
  })

/** typing `x` at the end of the first line and applying: what the dialog showed, and the part written */
async function typed(footer: string) {
  const d = await doc(footer)
  const before = partOf(((await d.client.call('docx.hf', {})) as HFSetResult).headers.footer)
  const lines = before.text.split('\n')
  lines[0] += 'x'
  const got = (await d.client.call('docx.hf', { parts: { footer: lines.map((text) => ({ text })) } })) as HFSetResult
  const xml = await (await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob))).text('word/footer1.xml')
  return { before, after: partOf(got.headers.footer).text, xml }
}

/** the instructions of the fields of `xml`, in order; those of deleted ones not */
const instructions = (xml: string) =>
  [...xml.replace(/<w:(del|moveFrom) [^>]*>[\s\S]*?<\/w:\1>/g, '').matchAll(/<w:instrText[^>]*>([^<]*)<|w:instr="([^"]*)"/g)].map((m) => (m[1] ?? m[2]).replace(/&quot;/g, '"').trim())

const INSTRUCTIONS = ['PAGE', 'PAGE \\*roman', 'PAGE \\# 00', 'PAGE  \\* roman', 'NUMPAGES', 'NUMPAGES \\*Arabic', 'SECTIONPAGES', 'DATE', 'DATE \\@ "d MMM"', 'DATE \\* MERGEFORMAT', 'MERGEFIELD City', 'MERGEFIELD Name', 'AUTHOR', 'IF {x} = 1', `FILENAME \\* ${'Upper '.repeat(16)}`]
const attr = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;')

/** a footer of one to six fields of every form, in one or two paragraphs */
function footer(seed: number) {
  let s = seed * 7919 + 3
  const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
  const code = () => INSTRUCTIONS[rnd(rnd(2) ? INSTRUCTIONS.length : 4)]
  const result = () => run(['1', 'ii', 'May', 'Ann'][rnd(4)])
  const gone = (c: string) =>
    `<w:del w:id="${rnd(1e6)}" w:author="a">${fld('begin')}<w:r><w:delInstrText xml:space="preserve"> ${c} </w:delInstrText></w:r>${fld('separate')}<w:r><w:delText>old</w:delText></w:r>${fld('end')}</w:del>`
  const one = (): string => {
    const c = code()
    switch (rnd(9)) {
      case 0:
        return `<w:fldSimple w:instr="${attr(c)}">${rnd(3) ? result() : ''}</w:fldSimple>`
      case 1:
        return gone(c)
      case 2:
        return `<w:ins w:id="${rnd(1e6)}" w:author="a">${field(c, result())}</w:ins>`
      case 3:
        // (a field in the instruction of another)
        return fld('begin') + instr('IF ') + field(code(), result()) + instr(' = 1') + fld('separate') + result() + fld('end')
      case 4:
        // (marks in one run with each other and with text)
        return `<w:r><w:t>a</w:t><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve"> ${c} </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>7</w:t><w:fldChar w:fldCharType="end"/><w:t>b</w:t></w:r>`
      case 5:
        return sdt('<w:id w:val="9"/>', field(c, result()))
      case 6:
        // (one with no result)
        return fld('begin') + instr(c) + fld('end')
      default:
        return field(c, result())
    }
  }
  const paragraphs = ['', '']
  const two = !rnd(3)
  for (let n = 1 + rnd(6); n > 0; n--) {
    const at = two ? rnd(2) : 0
    paragraphs[at] += (rnd(2) ? run([' ', ' of ', 'p. '][rnd(3)]) : '') + one()
  }
  return p(run('on '), paragraphs[0]) + (two ? p(run('and '), paragraphs[1]) : '')
}

describe('the header / footer dialog keeps every field, whatever the part holds', () => {
  const many = Number(process.env.HF_SEEDS) || 150
  test(`${many} random footers, a letter typed`, async () => {
    const failed: string[] = []
    for (let seed = 1; seed <= many; seed++) {
      const body = footer(seed)
      const { before, after, xml } = await typed(body)
      const [was, is] = [instructions(body), instructions(xml)]
      // (a page number field with no result is one object: what its token writes may be a simple field)
      const ours = strayTokens([...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join(''), [])
      const braces = /<w:t(?: [^>]*)?>[^<]*\{(PAGE|NUMPAGES|SECTIONPAGES|DATE|MERGEFIELD|AUTHOR|IF|FILENAME)\b/.test(xml)
      if (JSON.stringify(was) !== JSON.stringify(is) || braces || ours.length || after !== before.text.replace(/(\n|$)/, 'x$1')) failed.push(`seed ${seed}: ${JSON.stringify(before.text)} -> ${JSON.stringify(after)}\n  ${JSON.stringify(was)}\n  ${JSON.stringify(is)}\n  ${body}`)
      for (const c of clients.splice(0)) c.destroy()
    }
    if (failed.length) console.log(`${failed.length} footers failed\n` + failed.slice(0, 4).join('\n'))
    expect(failed.length).toBe(0)
  }, 600_000)

  test('a deleted field is not shown, and stays deleted, for whoever decides on it', async () => {
    const got = await typed(p(run('on '), '<w:del w:id="7" w:author="a">', fld('begin'), '<w:r><w:delInstrText> DATE </w:delInstrText></w:r>', fld('separate'), '<w:r><w:delText>old</w:delText></w:r>', fld('end'), '</w:del>', '<w:ins w:id="8" w:author="a">', field('DATE', run('new')), '</w:ins>'))
    expect(got.before.text).toBe('on {DATE}')
    expect(instructions(got.xml)).toEqual(['DATE'])
    expect(got.xml).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*<w:delText>old</)
  })

  test('a simple field in the result of a complex one is part of it, not one more', async () => {
    const got = await typed(p(run('on '), fld('begin'), instr('IF 1=1'), fld('separate'), `<w:fldSimple w:instr="PAGE">${run('1')}</w:fldSimple>`, run('y'), fld('end'), run(' d '), field('DATE', run('May'))))
    expect(got.before.text).toBe('on {IF 1=1} d {DATE}')
    expect(instructions(got.xml)).toEqual(['IF 1=1', 'PAGE', 'DATE'])
  })

  test('a token that stands for no field of the part is said to be text', () => {
    const tokens = ['{DATE}', '{PAGE \\*roman}']
    expect(strayTokens('{PAGE} {NUMPAGES} {DATE} {PAGE \\*roman} {x} {}', tokens)).toEqual([])
    expect(strayTokens('{DATE #2} {PAGE #2} {MERGEFIELD City} {DATE #2}', tokens)).toEqual(['{DATE #2}', '{PAGE #2}', '{MERGEFIELD City}'])
  })
})

test('a check box or a list of a form is its field: named once, nothing else in the part, and kept when a letter is typed (#210)', async () => {
  const begin = (data: string) => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData>${data}</w:ffData></w:fldChar></w:r>`
  const box = (rest: string) => begin('<w:checkBox><w:default w:val="1"/></w:checkBox>') + instr('FORMCHECKBOX') + rest
  const list = (rest: string) => begin('<w:ddList><w:listEntry w:val="Red"/></w:ddList>') + instr('FORMDROPDOWN') + rest
  for (const rest of [fld('end'), fld('separate') + fld('end')])
    for (const [form, code] of [[box(rest), 'FORMCHECKBOX'], [list(rest), 'FORMDROPDOWN']]) {
      const { before, after, xml } = await typed(p(run('Read '), form, run(' ok ')))
      expect([before.rich, before.text]).toEqual([false, `Read {${code}} ok `])
      expect(after).toBe(`Read {${code}} ok x`)
      expect(instructions(xml)).toEqual([code])
      expect(xml.match(/<w:ffData>/g)).toHaveLength(1)
    }
  // two of them are two
  const two = await typed(p(box(fld('end')), run(' '), box(fld('end'))))
  expect([two.before.rich, two.before.tokens.length, instructions(two.xml).length]).toEqual([false, 2, 2])
  // in a field over several lines, which has no token, it has its own; in one of a line it is of that one
  const far = await typed(p(fld('begin'), instr('QUOTE'), fld('separate'), run('one '), box(fld('end'))) + p(run('two'), fld('end')))
  expect([far.before.rich, far.before.tokens, far.after]).toEqual([false, ['{FORMCHECKBOX}'], 'one {FORMCHECKBOX}x\ntwo'])
  expect((await typed(p(fld('begin'), instr('QUOTE'), fld('separate'), box(fld('end')), fld('end')))).before).toMatchObject({ rich: false, tokens: ['{QUOTE}'], text: '{QUOTE}' })
})
