/**
 * What the header / footer dialog did not change stays as the file has it (#184): a line that is the same byte for byte,
 * the look and the fields of a changed one, and what the dialog does not show.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import type { HFLine, HFSetResult } from '../src/core/docx/types'
import { lineEdits, pairLines } from '../src/core/docx/hf-lines'
import { FontBook } from '../src/core/font'
import type { DrawItem } from '../src/core/draw/types'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { partOf, strayTokens } from '../src/react/docx/HeaderFooterDialog'
import { problems } from './docx-valid'
import { clients, commentParts, field, fld, instr, open, p, rangeEnd, rangeStart, run, sdt } from './docx-holds'
import { testFont } from './font-builder'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const part = (body: string) => `<w:hdr ${NS}>${body}</w:hdr>`

/** a document of `pages` with the header `body`, comments 1 to `comments` and the `styles` */
async function header(body: string, comments = 0, styles = '', pages = p(run('body')), rPrDefault?: string) {
  const cm = comments ? commentParts(comments) : { files: {}, rels: '', types: '' }
  const d = await open(pages, {
    sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>',
    files: { ...cm.files, 'word/header1.xml': part(body) },
    styles,
    rPrDefault,
    rels: cm.rels + '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    types: cm.types + '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
  })
  const saved = async () => {
    const xml = await (await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob))).text('word/header1.xml')
    return xml.slice(xml.indexOf('>', xml.indexOf('<w:hdr')) + 1, xml.lastIndexOf('<'))
  }
  const shown = async () => partOf(((await d.client.call('docx.hf', {})) as HFSetResult).headers.header)
  /** Apply with these lines: the part written, without its root */
  const apply = async (lines: string[], look: Omit<HFLine, 'text'> = {}) => {
    const res = (await d.client.call('docx.hf', { parts: { header: lines.map((text) => ({ text, ...look })) } })) as HFSetResult
    return { xml: await saved(), shown: partOf(res.headers.header), undo: res.undo }
  }
  return { d, saved, shown, apply }
}

const styled = (pPr: string, ...inside: string[]) => p(`<w:pPr>${pPr}</w:pPr>`, ...inside)
/** one of two choices: that of a reader who knows the names `ns`, that of all others */
const alt = (ns: string, choice: string, fallback: string) => `<mc:AlternateContent><mc:Choice Requires="${ns}">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
/** a character of an emoji font, as Word writes it */
const EMOJI = `<w:r><w:rPr>${alt('w16se', '', '<w:rFonts w:ascii="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji"/>')}</w:rPr>${alt('w16se', '<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/>', '<w:t>\u{1F600}</w:t>')}</w:r>`
const PTAB = (to: string) => `<w:r><w:ptab w:relativeTo="margin" w:alignment="${to}" w:leader="none"/></w:r>`
const BOLD = '<w:b/><w:sz w:val="22"/>'
const RED = '<w:i/><w:color w:val="C00000"/>'
const ACME = styled('<w:jc w:val="center"/>', run('ACME draft', BOLD))
const INTERNAL = styled('<w:jc w:val="right"/>', run('Internal only', RED))
const text = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join('')

describe('a change in the header / footer dialog leaves what was not changed (#184)', () => {
  test('a letter typed at the end of the second line is all that changes', async () => {
    const h = await header(ACME + INTERNAL)
    expect(await h.shown()).toMatchObject({ text: 'ACME draft\nInternal only', align: undefined, b: undefined, sz: '11' })
    const got = await h.apply(['ACME draft', 'Internal only!'])
    expect(got.xml).toBe(ACME + INTERNAL.replace('only', 'only!'))
    // taken back: the part as it was
    await h.d.client.call('docx.hf', got.undo)
    expect(await h.saved()).toBe(ACME + INTERNAL)
  })

  test('each property goes on every line, alone', async () => {
    const lines = ['ACME draft', 'Internal only']
    const h = await header(ACME + INTERNAL)
    expect((await h.apply(lines, { align: 'right' })).xml).toBe(ACME.replace('center', 'right') + INTERNAL)
    expect((await h.apply(lines, { align: 'left' })).xml).toBe((ACME + INTERNAL).replace(/<w:pPr><w:jc [^>]*><\/w:pPr>/g, ''))
    const b = await header(ACME + INTERNAL)
    expect((await b.apply(lines, { b: true })).xml).toBe(ACME.replace('<w:b/>', '<w:b/><w:bCs/>') + INTERNAL.replace('<w:i/>', '<w:b/><w:bCs/><w:i/>'))
    expect((await b.apply(lines, { b: false })).xml).toBe(ACME.replace('<w:b/>', '') + INTERNAL)
    const s = await header(ACME + INTERNAL)
    const nine = '<w:sz w:val="18"/><w:szCs w:val="18"/>'
    expect((await s.apply(lines, { sz: 9 })).xml).toBe(ACME.replace('<w:sz w:val="22"/>', nine) + INTERNAL.replace('</w:rPr>', `${nine}</w:rPr>`))
    // (an empty size box: the size of the style)
    expect((await s.apply(lines, { sz: 0 })).xml).toBe(ACME.replace('<w:sz w:val="22"/>', '') + INTERNAL)
  })

  test('what is typed in a line of several looks has the look of its place', async () => {
    const line = styled('<w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs>', run('Acme ', '<w:b/>'), run('Ltd', RED), '<w:r><w:tab/></w:r>', run('page '), field('PAGE \\* roman', run('i', '<w:u w:val="single"/>')))
    const now = async (t: string) => (await (await header(line)).apply([t])).xml
    expect(await now('Acme Big Ltd\tpage {PAGE \\* roman}')).toBe(line.replace('Acme ', 'Acme Big '))
    expect(await now('Acme Limited\tpage {PAGE \\* roman}')).toBe(line.replace('Ltd', 'Limited'))
    expect(await now('Acme\tpage {PAGE \\* roman}')).toBe(line.replace('Acme ', 'Acme').replace(run('Ltd', RED), ''))
    expect(await now('Acme Ltd\tpage {PAGE \\* roman}.')).toBe(line.replace('</w:p>', `${run('.', '<w:u w:val="single"/>')}</w:p>`))
    expect(await now('Acme Ltd\tpa\tge {PAGE \\* roman}')).toContain(`${run('pa')}<w:r><w:tab/></w:r>${run('ge ')}`)
    expect(await now('Acme {NUMPAGES}Ltd\tpage {PAGE \\* roman}')).toContain('<w:fldSimple w:instr=" NUMPAGES "><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>')
  })

  test('lines split, joined, added, moved and taken out keep their looks', async () => {
    const now = async (...lines: string[]) => (await (await header(ACME + INTERNAL)).apply(lines)).xml
    expect(await now('ACME draft', 'Internal', 'only')).toBe(ACME + INTERNAL.replace(' only', '') + INTERNAL.replace('Internal ', ''))
    expect(await now('ACME draft Internal only')).toBe(ACME.replace('draft', 'draft ').replace('</w:p>', `${run('Internal only', RED)}</w:p>`))
    expect(await now('New', 'ACME draft', 'Internal only')).toBe(ACME.replace('ACME draft', 'New') + ACME + INTERNAL)
    expect(await now('ACME draft', 'Internal only', 'New')).toBe(ACME + INTERNAL + INTERNAL.replace('Internal only', 'New'))
    expect(await now('Internal only', 'ACME draft')).toBe(INTERNAL + ACME)
    expect(await now('Internal only')).toBe(INTERNAL)
    expect(await now('ACME draft')).toBe(ACME)
    expect(await now('Something', 'else')).toBe(ACME.replace('ACME draft', 'Something') + INTERNAL.replace('Internal only', 'else'))
  })

  test('pictures, tables, controls, links, bookmarks and tracked changes stay where they are', async () => {
    const pict = '<w:r><w:pict><v:shape id="s1" style="width:10pt;height:10pt"/></w:pict></w:r>'
    const tbl = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${p(run('cell'))}</w:tc></w:tr></w:tbl>`
    const mark = '<w:bookmarkStart w:id="4" w:name="here"/><w:bookmarkEnd w:id="4"/>'
    const link = `<w:hyperlink r:id="rId9">${run('site', '<w:u w:val="single"/>')}</w:hyperlink>`
    const body =
      p(run('One '), pict, mark, run('two')) + tbl +
      sdt('<w:id w:val="7"/><w:showingPlcHdr/>', p(run('Title'))) +
      p(run('See '), link) +
      p(run('kept'), '<w:del w:id="3" w:author="a"><w:r><w:delText>gone</w:delText></w:r></w:del>', run(' hidden', '<w:vanish/>')) +
      p()
    const h = await header(body)
    expect((await h.shown()).text).toBe('One two\nTitle\nSee site\nkept')
    // (typed behind a link, it is not of the link)
    expect((await h.apply(['One two!', 'Title', 'See site.', 'keep'])).xml).toBe(body.replace('two', 'two!').replace('</w:hyperlink>', `</w:hyperlink>${run('.')}`).replace('kept', 'keep'))
    // the line of a picture taken out leaves the picture; the control goes with its line, the table stays
    const less = await h.apply(['See site', 'keep'])
    expect(less.xml).toStartWith(p(pict, mark) + tbl + p(run('See '), link))
    expect(less.shown.text).toBe('\nSee site\nkeep')
  })

  test('a comment outlives the line it is on; one across lines keeps both ends', async () => {
    const a = p(rangeStart(1), run('first'), rangeEnd(1))
    const b = p(rangeStart(2), run('second'))
    const c = p(run('third'), rangeEnd(2))
    const h = await header(a + b + c, 2)
    const xml = (await h.apply(['third'])).xml
    expect(text(xml)).toBe('third')
    for (const id of [1, 2]) for (const tag of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) expect(xml.split(`<w:${tag} w:id="${id}"/>`)).toHaveLength(2)
  })

  test('an emoji of Word, one of two choices of the file: it is there once, whichever line is changed', async () => {
    const line = p(run('Great '), EMOJI, run(' job'))
    const now = async (...lines: string[]) => (await header(line + p(run('second')))).apply(lines)
    expect((await (await header(line)).shown()).text).toBe('Great 😀 job')
    expect((await now('Great 😀 job', 'second!')).xml).toBe(line + p(run('second!')))
    // typed around it, it stays the one of Word; taken out, neither choice is left
    expect((await now('Great, 😀 jobs', 'second')).xml).toBe(p(run('Great, '), EMOJI, run(' jobs')) + p(run('second')))
    const beside = await now('Great 😀! job', 'second')
    expect([beside.shown.text, beside.xml.includes(EMOJI), beside.xml.replace(EMOJI, '').includes('symEx')]).toEqual(['Great 😀! job\nsecond', true, false])
    expect((await now('Great  job', 'second')).xml).not.toMatch(/symEx|😀/)
    // of a line split or moved it goes along once
    for (const lines of [['Great', '😀 job', 'second'], ['second', 'Great 😀 job'], ['Great 😀 jobsecond']]) {
      const got = await now(...lines)
      expect(got.shown.text).toBe(lines.join('\n'))
      expect(got.xml.split('😀')).toHaveLength(2)
    }
    // text that others read as another
    const two = p(run('a '), `<w:r>${alt('unknown', '<w:t>choice</w:t>', '<w:t>fallback</w:t>')}</w:r>`, run(' b'))
    expect((await (await header(two + p(run('second')))).apply(['a fallback b', 'second!'])).xml).toBe(two + p(run('second!')))
    expect((await (await header(two)).apply(['a fall back b'])).xml).toBe(p(run('a '), '<w:r><w:t>fall back</w:t></w:r>', run(' b')))
  })

  test('choices in a field, around lines, and with names of their own', async () => {
    // a field with an emoji goes with its token, whole, where that is put
    const has = field('DATE', run('May') + EMOJI)
    const put = await (await header(p(run('a '), has, run(' b')))).apply(['a b {DATE}'])
    expect([put.shown.text, put.xml.endsWith(`${has}</w:p>`), put.xml.split('😀').length]).toEqual(['a b {DATE}', true, 2])
    expect((await (await header(p(run('a '), has, run(' b')))).apply(['a  b'])).xml).not.toMatch(/symEx|😀|fldChar/)
    const inRun = `<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> DATE </w:instrText><w:fldChar w:fldCharType="separate"/>${alt('w16se', '<w:t>x</w:t>', '<w:t>y</w:t>')}<w:fldChar w:fldCharType="end"/></w:r>`
    expect((await (await header(p(run('a '), inRun, run(' b')))).apply(['{DATE} a  b'])).xml).toStartWith(p(inRun).slice(0, -6))
    expect((await (await header(p(run('a '), inRun, run(' b')))).apply(['a  b'])).xml).toBe(p(run('a '), run(' b')))
    // lines that are one of two choices: a look set, or a range that ends in them, is for every reader
    const lines = alt('unknown', p(run('choice')), p(run('one')) + p(run('two')))
    expect((await (await header(lines)).apply(['one', 'two'], { align: 'right' })).xml).toBe(styled('<w:jc w:val="right"/>', run('one')) + styled('<w:jc w:val="right"/>', run('two')))
    const ends = await (await header(p(rangeStart(1), run('T')) + lines + p(run('Z'), rangeEnd(1)) + p(run('last')), 1)).apply(['T', 'one', 'two', 'last'])
    expect(ends.xml).toBe(p(rangeStart(1), run('T')) + p(run('one')) + p(run('two'), rangeEnd(1)) + p(run('last')))
    // typed beside a link in a choice, it is of no link and in no choice
    const link = alt('unknown', '', `<w:hyperlink w:anchor="top">${run('link')}</w:hyperlink>`)
    expect((await (await header(p(link))).apply(['link!'])).xml).toBe(p(link, run('!')))
    expect((await (await header(p(link))).apply(['!link'])).xml).toBe(p(run('!'), link))
    // what the branch declares goes along
    const own = `<w:r><mc:AlternateContent xmlns:a="urn:a"><mc:Choice Requires="x" xmlns:x="urn:x"/><mc:Fallback xmlns:b="urn:b"><w:t>text</w:t></mc:Fallback></mc:AlternateContent></w:r>`
    expect((await (await header(p(own))).apply(['tent'])).xml).toBe(p('<w:r><w:t xmlns:b="urn:b" xmlns:a="urn:a">tent</w:t></w:r>'))
  })

  test('the three columns of Word: a tab to a place of the page shows as a tab, stays what it is, and goes with its tab', async () => {
    const line = p(run('Left'), PTAB('center'), run('Center'), PTAB('right'), run('Right'))
    const now = async (...lines: string[]) => (await (await header(line + p(run('second')))).apply(lines)).xml.replace(p(run('second')), '')
    expect(await (await header(line)).shown()).toMatchObject({ text: 'Left\tCenter\tRight', rich: false })
    expect(await now('Left\tCenter\tRight!', 'second')).toBe(line.replace('Right', 'Right!'))
    expect(await now('Wholly\tother\ttext', 'second')).toBe(line.replace('Left', 'Wholly').replace('Center', 'other').replace('Right', 'text'))
    expect(await now('LeftCenter\tRight', 'second')).toBe(line.replace(PTAB('center'), ''))
    expect(await now('Left', 'second')).toBe(p(run('Left')))
    expect(await now('Left\tCenter\tRight\tmore', 'second')).toBe(line.replace('</w:p>', '<w:r><w:tab/><w:t xml:space="preserve">more</w:t></w:r></w:p>'))
    // moved, split, and one more like it
    expect(await now('second', 'Left\tCenter\tRight')).toBe(line)
    expect((await now('Left', 'Center\tRight', 'second')).match(/<w:p>|<w:ptab [^>]*alignment="\w+"/g)!.map((x) => /"(\w+)"$/.exec(x)?.[1] ?? 'p')).toEqual(['p', 'p', 'right'])
    expect((await now('Left\tCenter\tRight', 'Left\tCenter\tRight', 'second')).split(PTAB('center'))).toHaveLength(3)
  })

  test('two lines joined keep the deleted and the hidden text of both; a line taken out goes with its own', async () => {
    const gone = (t: string) => `<w:del w:id="5" w:author="a"><w:r><w:delText>${t}</w:delText></w:r></w:del>`
    const hid = run('unseen', '<w:vanish/>')
    const body = p(run('one')) + p(gone('was'), run('two'), hid) + p(run('three'))
    for (const lines of [['onetwo', 'three'], ['one two', 'three'], ['one', 'twothree'], ['one', 'two, three'], ['onetwothree']]) {
      const got = await (await header(body)).apply(lines)
      expect([got.shown.text, got.xml.includes(gone('was')), got.xml.includes(hid)]).toEqual([lines.join('\n'), true, true])
    }
    expect((await (await header(body)).apply(['one', 'three'])).xml).toBe(p(run('one')) + p(run('three')))
  })

  test('the line behind a table taken out: an empty paragraph is left there, which Word wants', async () => {
    const tbl = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${p(run('cell'))}</w:tc></w:tr></w:tbl>`
    const last = styled('<w:jc w:val="right"/>', run('last'))
    const empty = '<w:p><w:pPr><w:jc w:val="right"/></w:pPr></w:p>'
    expect((await (await header(p(run('T')) + tbl + last)).apply(['T'])).xml).toBe(p(run('T')) + tbl + empty)
    expect((await (await header(p(run('T')) + sdt('<w:id w:val="3"/>', tbl) + last)).apply(['T'])).xml).toEndWith(`</w:sdt>${empty}`)
    // (not behind one that is followed by a line, and not where the file has none)
    expect((await (await header(p(run('T')) + tbl + last + p(run('Z')))).apply(['T', 'Z'])).xml).toBe(p(run('T')) + tbl + p(run('Z')))
    expect((await (await header(p(run('T')) + tbl)).apply(['T!'])).xml).toBe(p(run('T!')) + tbl)
    // (what was tracked on the line that is gone is not of the empty one)
    const tracked = styled('<w:jc w:val="right"/><w:rPr><w:ins w:id="7" w:author="a"/></w:rPr><w:pPrChange w:id="8" w:author="a"><w:pPr/></w:pPrChange>', run('last'))
    expect((await (await header(p(run('T')) + tbl + tracked)).apply(['T'])).xml).toMatch(/<\/w:tbl><w:p><w:pPr><w:jc w:val="right"\/>(<w:rPr\/>|<w:rPr><\/w:rPr>)?<\/w:pPr><\/w:p>$/)
  })

  test('a field over several paragraphs stays as it is until a line of it is another: then its result is text, with the fields in it', async () => {
    const inner = field('DATE', run('May'))
    const simple = `<w:fldSimple w:instr=" DATE ">${run('May')}</w:fldSimple>`
    const link = instr('HYPERLINK "https://a.example"')
    for (const code of [instr('IF 1=1'), instr('IF ') + inner + instr(' = 7'), instr('IF ') + simple, link, instr('IF 1=1') + fld('separate')])
      for (const has of ['', inner, simple]) {
        const far = p(run('at '), fld('begin'), code, fld('separate'), run('yes'), has) + p() + p(run('and'), has, fld('end'), run(' end'))
        // (a field of one line has its token there too, one in an instruction is not shown)
        const [one, two] = has ? ['at yes{DATE}', 'and{DATE #2} end'] : ['at yes', 'and end']
        expect(await (await header(far)).shown()).toMatchObject({ text: `${one}\n\n${two}`, tokens: has ? ['{DATE}', '{DATE #2}'] : [] })
        // (its runs say so)
        const dates = ((await (await header(far)).d.client.call('docx.hf', {})) as HFSetResult).headers.header!.flatMap((b) => (b.t === 'p' ? b.runs : [])).filter((r) => 'text' in r && r.text === 'May')
        expect(dates.flatMap((r) => (r.fi ? [r.fi[1]] : []))).toEqual(has ? ['{DATE}', '{DATE #2}'] : [])
        const asText = p(run('at '), run('yes'), has) + p() + p(run('and'), has, run(' end')) + p(run('x'))
        const now = async (...lines: string[]) => (await (await header(far + p(run('x')))).apply(lines)).xml
        // the lines beside it changed, moved, new or taken out
        expect(await now(one, '', two, 'xy')).toBe(far + p(run('xy')))
        expect(await now('x', one, '', two)).toBe(p(run('x')) + far)
        expect(await now('new', one, '', two, 'x')).toEndWith(far + p(run('x')))
        expect(await now(one, '', two)).toBe(far)
        expect(await now(one, '', two, 'new', 'x')).toBe(far + p(run('new')) + p(run('x')))
        // (made from a line of it, a new one has text only)
        const beside = (await now('new yes', one, '', two, 'x')).replace(far, '')
        expect([text(beside), /fld/.test(beside)]).toEqual(['new yesx', false])
        // a line of it typed over, joined, split, moved or taken out, one put in it
        expect(await now(one, '', two.replace('and', 'or'), 'x')).toBe(asText.replace('>and<', '>or<'))
        expect(await now(`in${one.slice(2)}`, '', two, 'x')).toBe(asText.replace('>at <', '>in <'))
        expect(await now(one, 'typed', two, 'x')).toBe(asText.replace('<w:p></w:p>', p(run('typed'))))
        expect(await now(one, '', 'x')).toBe(asText.replace(p(run('and'), has, run(' end')), ''))
        for (const lines of [[`${one} ${two}`, 'x'], [one, two, '', 'x'], [two, '', one, 'x'], [one, '', 'and', two.slice(3).trim(), 'x'], [one, 'new', '', two, 'x'], [one.replace('yes', 'no'), '', two, 'x']]) {
          const got = await (await header(far + p(run('x')))).apply(lines)
          expect(got.xml).not.toMatch(/IF|HYPERLINK/)
          expect(got.xml.split(/<w:fldSimple |"begin"/)).toHaveLength(has ? 3 : 1)
          const plain = (t: string) => t.replaceAll('{DATE #2}', '{DATE}')
          expect(plain(got.shown.text)).toBe(plain(lines.join('\n')))
        }
      }
  })

  test('what a field in the result of another shows is of the outer one', async () => {
    const none = fld('begin') + instr('IF') + field('PAGE', run('8')) + instr('= 2 "two" ""') + fld('separate') + fld('end')
    const h = await header(p(field('IF 1=1', run('in ') + field('DATE', run('May')) + run(' x') + none)))
    const blocks = ((await h.d.client.call('docx.hf', {})) as HFSetResult).headers.header!
    expect(blocks.flatMap((b) => (b.t === 'p' ? b.runs : [])).map((r) => r.fi?.[1])).toEqual(Array(blocks[0].t === 'p' ? blocks[0].runs.length : 0).fill('{IF 1=1}'))
  })

  test('what each page works out in a field over several lines, or beside one, is worked out after another line of it is changed', async () => {
    const em = testFont({ family: 'Test Em', advance: 1000, space: 500 })
    const heading = (t: string) => styled('<w:pStyle w:val="Heading1"/><w:pageBreakBefore/>', run(t))
    const page = field('PAGE', run('8'))
    const sum = fld('begin') + instr('=') + page + instr('+ 40') + fld('separate') + run('48') + fld('end')
    const none = fld('begin') + instr('IF') + page + instr('= 2 "two" ""') + fld('separate') + fld('end')
    const title = field('STYLEREF "heading 1"', run('Old'))
    const simple = `<w:fldSimple w:instr=" PAGE ">${run('8')}</w:fldSimple>`
    for (const code of [instr('HYPERLINK "https://a.example"'), instr('IF') + page + instr('= 1 "'), instr('IF') + sum + instr('= 1 "')]) {
      const far = p(fld('begin'), code, fld('separate'), run('P'), page, run(' '), simple, run(' '), sum, run(' '), title, run(' '), none) + p(run('Addr'), fld('end'))
      const h = await header(far + p(run('F'), sum, none), 0, '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>', styled('<w:pStyle w:val="Heading1"/>', run('One')) + heading('Two') + heading('Three'))
      const pages = async () => {
        const pkg = new OpcPackage(await ZipArchive.open(new BlobSource((await h.d.client.call('save')) as Blob)))
        const drawn = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Test Em', src: em }]), part: async () => null })
        const words = (items: DrawItem[]): string => items.map((i) => (i.t === 'text' ? i.text : i.t === 'group' ? words(i.items) : '')).join('')
        return drawn.map((x) => words(x.items).replaceAll(' ', ''))
      }
      const want = (addr: string, f: string) => ['P1141One', 'P2242Twotwo', 'P3343Three'].map((x, i) => `${x}${addr}${f}${41 + i}${i === 1 ? 'two' : ''}${['One', 'Two', 'Three'][i]}`)
      expect(await pages()).toEqual(want('Addr', 'F'))
      const was = await h.shown()
      expect(was.rich).toBe(false)
      // (the line beside it, then one of it)
      await h.apply(was.text.replace('\nF', '\nG').split('\n'))
      expect(await h.saved()).toStartWith(far)
      expect(await pages()).toEqual(want('Addr', 'G'))
      const now = await h.apply((await h.shown()).text.replace('Addr', 'Road').split('\n'))
      expect(now.xml).not.toContain('HYPERLINK')
      expect(await pages()).toEqual(want('Road', 'G'))
    }
  })

  test('what stands in an instruction over several lines is not shown, and does not come out', async () => {
    for (const has of [field('PAGE', run('2')), `<w:fldSimple w:instr=" PAGE ">${run('2')}</w:fldSimple>`, '<w:fldSimple w:instr=" PAGE "/>', run('hid')]) {
      const body = p(fld('begin'), instr('IF')) + p(has) + p(instr('= 1 "x"'), fld('separate'), run('res'), fld('end'), field('PAGE', run('2')))
      const h = await header(body)
      expect((await h.shown()).text).toBe('\n\nres{PAGE}')
      const got = await h.apply(['', '', 'res{PAGE}!'])
      expect(got.shown.text).toBe('\n\nres{PAGE}!')
      expect(got.xml).toBe(p() + p() + p(run('res'), field('PAGE', run('2')), run('!')))
    }
  })

  test('what is typed or moved into a line of an instruction is seen, and an end of a field alone holds no line', async () => {
    const body = p(run('T')) + p(fld('begin'), instr('IF 1 = 1 "a')) + p(instr('b"'), fld('separate'), run('res')) + p(fld('end')) + p(run('x'))
    const now = async (...lines: string[]) => (await (await header(body)).apply(lines)).shown.text
    expect((await (await header(body)).shown()).text).toBe('T\n\nres\n\nx')
    expect(await now('T', 'typed', 'res', '', 'x')).toBe('T\ntyped\nres\n\nx')
    expect(await now('', 'T', 'res', '', 'x')).toBe('\nT\nres\n\nx')
    expect(await now('T', '', 'res', 'x')).toBe('T\n\nres\nx')
    // one that ends in a table goes when a line is put before the table
    const tbl = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${p(run('cell'), fld('end'))}</w:tc></w:tr></w:tbl>`
    const into = p(fld('begin'), instr('QUOTE'), fld('separate'), run('a')) + tbl + p(run('b'))
    expect((await (await header(into)).apply(['a', 'c'])).xml).toBe(into.replace('>b<', '>c<'))
    expect((await (await header(into)).apply(['a', 'new', 'b'])).xml).not.toMatch(/fldChar|instrText/)
    // one that begins in a table at the top goes when a line is put on top, which comes behind the table
    const out = tbl.replace(p(run('cell'), fld('end')), p(fld('begin'), instr('QUOTE'), fld('separate'), run('cell'))) + p(run('b'), fld('end')) + p(run('c'))
    expect((await (await header(out)).apply(['b', 'd'])).xml).toBe(out.replace('>c<', '>d<'))
    expect((await (await header(out)).apply(['new', 'b', 'c'])).xml).not.toMatch(/fldChar|instrText/)
    expect((await (await header(p(run('T')) + out)).apply(['T', 'new', 'b', 'c'])).xml).toBe(p(run('T')) + p(run('new')) + out)
    // a field behind a mark of none has its token
    const simple = `<w:fldSimple w:instr=" PAGE ">${run('8')}</w:fldSimple>`
    for (const has of [simple, field('PAGE', run('8'))]) expect((await (await header(p(fld('begin'), run('a '), has))).apply(['a {PAGE}!'])).xml).toBe(p(fld('begin'), run('a '), has, run('!')))
    // one all in a table is not of the lines
    const inside = p(run('T')) + tbl.replace(p(run('cell'), fld('end')), p(fld('begin'), instr('QUOTE'), fld('separate'), run('cell')) + p(fld('end'))) + p(run('b'))
    expect((await (await header(inside)).apply(['T', 'new', 'b!'])).xml).toBe(inside.replace('>b<', '>b!<').replace(p(run('T')), p(run('T')) + p(run('new'))))
    expect((await (await header(inside)).apply(['T'])).xml).toBe(inside.replace(p(run('b')), p()))
    // one with no result ends in the line of its end; one that ends in the empty lines at the end stays if none is put after it
    const none = p(run('T')) + p(fld('begin'), instr('SET a'), run('hid')) + p(run('hid'), fld('end'), run('after'))
    expect((await (await header(none)).apply(['T!', '', 'after'])).xml).toBe(none.replace('>T<', '>T!<'))
    expect((await (await header(none)).apply(['T', '', 'after!'])).xml).toBe(p(run('T')) + p() + p(run('after!')))
    const tail = p(run('T')) + p(fld('begin'), instr('QUOTE'), fld('separate'), run('a')) + p(fld('end')) + p()
    expect((await (await header(tail)).apply(['T!', 'a'])).xml).toBe(tail.replace('>T<', '>T!<'))
    expect((await (await header(tail)).apply(['T', 'a', 'new'])).xml).not.toContain('fldChar')
    // one moved, all its lines together, is text too; a comment in an instruction stays
    const moved = p(fld('begin'), instr('QUOTE'), rangeStart(1), instr('x'), rangeEnd(1), fld('separate'), run('a')) + p(run('b'), fld('end')) + ['c', 'd', 'e'].map((t) => p(run(t))).join('')
    const got = (await (await header(moved, 1)).apply(['c', 'd', 'e', 'a', 'b'])).xml
    expect(got).not.toContain('fldChar')
    expect(got).toContain('<w:commentReference w:id="1"/>')
    // a mark with no other to it is of no field, and goes with its line
    for (const lone of [fld('begin'), fld('end')]) expect((await (await header(p(run('a'), lone) + p(run('b')))).apply(['b'])).xml).toBe(p(run('b')))
  })

  test('two lines put in one and a new one beside: as many fields as the dialog has tokens, each line its text', async () => {
    let s = 11
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    const pick = <T,>(xs: T[]) => xs[rnd(xs.length)]
    const line = (t: string) => p(...t.split(/(\{\w+\})/).filter(Boolean).map((x) => (x[0] !== '{' ? run(x) : rnd(2) ? `<w:fldSimple w:instr=" ${x.slice(1, -1)} ">${run('1')}</w:fldSimple>` : field(x.slice(1, -1), run('1')))))
    for (let k = 0; k < 400; k++) {
      const [a, b] = [pick(['ACME', 'ACME Ltd', 'Printed {DATE}', 'Town 12 {DATE}', 'Draft']), pick(['Page {PAGE}', 'Page {PAGE} of {NUMPAGES}', '{PAGE}', 'ACME {PAGE}'])]
      const both = a + pick([' ', ' - ', ', ']) + b
      const added = pick(['Confidential', 'Draft', 'Internal use only'])
      const lines = pick([[added, both], [both, added], [added, both, added]])
      const got = await (await header(line(a) + line(b))).apply(lines)
      expect(got.shown.text).toBe(lines.join('\n'))
      expect(got.xml.split(/<w:fldSimple |fldCharType="begin"/).length).toBe(both.split('{').length)
      for (const c of clients.splice(0)) c.destroy()
    }
  })

  test('a formula, and an instruction that begins with no name of a field, have a token too: the text typed over one is text', async () => {
    const page = field('PAGE', run('7'))
    const formula = fld('begin') + instr('=') + page + instr('+ 40') + fld('separate') + run('47') + fld('end')
    const simple = (code: string) => `<w:fldSimple w:instr=" ${code} ">${run('5')}</w:fldSimple>`
    const kinds: [string, string][] = [
      [formula, '{= + 40}'], [field('=SUM(ABOVE)', run('5')), '{= SUM(ABOVE)}'], [simple('=2+3'), '{= 2+3}'], [fld('begin') + instr('=') + page + fld('end'), '{=}'],
      [field('Total_2', run('5')), '{FIELD Total_2}'], [simple('_Ref12'), '{FIELD _Ref12}'], [field('Überschrift', run('5')), '{FIELD Überschrift}'], [field('AVeryLongNameOfABookmark', run('5')), '{FIELD AVeryLongNameOfABookmark}'],
      [field('', run('5')), '{FIELD}'], [simple(''), '{FIELD}'], [field('unknown', run('5')), '{UNKNOWN}'], [field('DATE\\@ "d"', run('5')), '{DATE \\@ "d"}'], [field('PAGE\\*roman', run('v')), '{PAGE \\*roman}'],
    ]
    for (const [xml, token] of kinds) {
      const body = p(run('Doc '), xml, run(' end')) + p(run('last'))
      const now = async (...lines: string[]) => (await header(body)).apply(lines)
      expect(await (await header(body)).shown()).toMatchObject({ text: `Doc ${token} end\nlast`, tokens: [token] })
      expect(strayTokens(token, [token])).toEqual([])
      expect((await now(`The ${token} end`, 'last')).xml).toBe(body.replace('Doc', 'The'))
      expect((await now('Globex', 'last')).xml).toBe(p(run('Globex')) + p(run('last')))
      expect((await now('Doc 99 end', 'last')).xml).toBe(p(run('Doc '), run('99'), run(' end')) + p(run('last')))
      expect((await now('', 'last')).xml).toBe('<w:p/>' + p(run('last')))
      // moved to the other line, and typed twice
      const moved = await now('Doc end', `last ${token}`)
      expect(moved.shown.text).toBe(`Doc end\nlast ${token}`)
      expect((await now(`Doc ${token} end`, `last ${token}`)).shown.tokens).toHaveLength(2)
    }
  })

  test('braces of the text that read as a token stay text until a token is typed there', async () => {
    const body = p(run('{PAGE} of '), field('PAGE', run('1')), run(' {NUMPAGE'))
    const h = await header(body)
    expect((await h.apply(['{PAGE} of {PAGE} {NUMPAGE!'])).xml).toBe(body.replace('NUMPAGE<', 'NUMPAGE!<'))
    const e = await header(body)
    expect((await e.apply(['{PAGE} of {PAGE} {NUMPAGES}'])).xml).toBe(body.replace(' {NUMPAGE', ' ').replace('</w:p>', '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>'))
  })

  test('a part of a table alone, an empty one and an emptied one', async () => {
    const tbl = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${p(run('cell'))}</w:tc></w:tr></w:tbl>`
    const mark = styled('<w:jc w:val="right"/><w:rPr><w:i/></w:rPr>')
    expect((await (await header(tbl + mark)).apply(['new'])).xml).toBe(tbl + mark.replace('</w:p>', `${run('new', '<w:i/>')}</w:p>`))
    expect((await (await header('')).apply(['new'])).shown.text).toBe('new')
    expect((await (await header(tbl + ACME)).apply([])).xml).toBe('<w:p/>')
  })

  test('an equation is an object: its letters are no text, it stays whole where it is and takes bold and size as an equation does', async () => {
    const mr = (t: string) => `<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>${t}</m:t></m:r>`
    const math = `<m:oMath><m:f><m:num>${mr('1')}</m:num><m:den>${mr('2')}</m:den></m:f></m:oMath>`
    const line = p(run('half '), math, run(' tail'))
    expect(await (await header(line)).shown()).toMatchObject({ text: 'half  tail', rich: true })
    expect((await (await header(line)).apply(['half', 'tail'])).xml).toBe(p(run('half'), math) + p(run('tail')))
    expect((await (await header(line)).apply(['half  tail', 'half  tail'])).xml).toBe(line + p(run('half '), run(' tail')))
    expect((await (await header(line)).apply(['half\t{PAGE} tail'])).xml.split(math)).toHaveLength(2)
    expect((await (await header(line + ACME)).apply(['ACME draft'])).xml).toBe(p(math) + ACME)
    const { xml } = await (await header(line)).apply(['half  tail'], { b: true, sz: 9 })
    expect(problems(part(xml))).toEqual([])
    expect(xml.split('<m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:b/><w:bCs/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><m:t>')).toHaveLength(3)
    expect(xml).not.toMatch(/<m:(b|bCs|sz|szCs)\b/)
    // (one that is the result of a field goes with it)
    const f = p(run('a '), field('QUOTE', math), run(' b'))
    expect((await (await header(f)).apply(['a {QUOTE}', 'b'])).xml).toBe(p(run('a '), field('QUOTE', math)) + p(run('b')))
    expect((await (await header(f)).apply(['a b'])).xml).toBe(p(run('a '), run('b')))
  })

  test('a line moved and typed over at once keeps its look, its link and what is on it', async () => {
    const pict = '<w:r><w:pict><v:shape id="s1" style="width:10pt;height:10pt"/></w:pict></w:r>'
    const at = p(run('12 Main Street, ', '<w:color w:val="808080"/>'), `<w:hyperlink w:anchor="x">${run('our site')}</w:hyperlink>`, pict)
    expect((await (await header(ACME + at)).apply(['99 Main Street, our site', 'ACME draft'])).xml).toBe(at.replace('12', '99') + ACME)
    expect((await (await header(ACME + at)).apply(['99 Main Street, our site', 'ACME last draft'])).xml).toBe(at.replace('12', '99') + ACME.replace('draft', 'last draft'))
    // all of the lines, in another order
    const three = [1, 2, 3].map((n) => styled(`<w:ind w:left="${n}"/>`, run(`${'abc'[n - 1].repeat(4)} ${n}${n} the same`)))
    expect((await (await header(three.join(''))).apply(['cccc 33 the other', 'bbbb 22 the other', 'aaaa 11 the other'])).xml).toBe([...three].reverse().join('').replace(/same/g, 'other'))
    // (also where each has as much of the line at its place as makes the two of them more than one that stays)
    const same = 'k l m n o'
    const two = [styled('<w:ind w:left="1"/>', run(`${same} a b c d e f`)), styled('<w:ind w:left="2"/>', run(`${same} p q r s t u`))]
    expect((await (await header(two.join(''))).apply([`${same} p q r s t`, `${same} a b c d e`])).xml).toBe(two[1].replace(' u<', '<') + two[0].replace(' f<', '<'))
  })

  test('a line that is not nearly another one is not that line moved: the look of its place, no link', async () => {
    const link = (t: string) => `<w:hyperlink w:anchor="sales">${run(t, '<w:rStyle w:val="Hyperlink"/><w:b/>')}</w:hyperlink>`
    const contact = p(run('Contact us'))
    const now = async (body: string, ...lines: string[]) => (await (await header(body)).apply(lines)).xml
    // the line deleted, another typed at the end; the same with a link by a field, and one of a picture beside
    expect(await now(p(link('Sales office')) + contact, 'Contact us', 'Paris office')).toBe(contact + p(run('Paris office', '<w:b/>')))
    expect(await now(p(field('HYPERLINK \\l "sales"', run('Sales office', '<w:u w:val="single"/>'))) + contact, 'Contact us', 'Paris office')).toBe(contact + p(run('Paris office')))
    const logo = '<w:hyperlink w:anchor="home"><w:r><w:pict><v:shape id="s1" style="width:10pt;height:10pt"/></w:pict></w:r></w:hyperlink>'
    expect(await now(p(logo, link('Sales office')) + contact, 'Contact us', 'Paris office')).toBe(contact + p(logo, run('Paris office', '<w:b/>')))
    // a new line beside a link; one split from it is of the link
    expect(await now(p(link('Sales office')), 'Sales office', 'Paris office')).toBe(p(link('Sales office')) + p(run('Paris office', '<w:b/>')))
    expect(await now(p(link('Sales office')), 'Sales', 'office')).toBe(p(link('Sales')) + p(link('office')))
    // the first and the last swapped, the middle one typed over
    const [a, b, c] = [p(run('ACME', '<w:b/>')), p(run('Confidential', RED)), p(run('Page 1', '<w:u w:val="single"/>'))]
    expect(await now(a + b + c, 'Page 2', 'Vertraulich', 'ACME')).toBe(c.replace('1', '2') + b.replace('Confidential', 'Vertraulich') + a)
    // the picture of a line goes along, and leaves no line of its own
    const pict = '<w:r><w:pict><v:shape id="s1" style="width:10pt;height:10pt"/></w:pict></w:r>'
    expect(await now(p(run('Tel 1'), pict) + p(run('Tel 2')) + p(run('Tel 3')), 'Tel 2', 'Tel 3', 'Tel 4')).toBe(p(run('Tel 2')) + p(run('Tel 3')) + p(run('Tel 4'), pict))
  })

  test('three lines put in one have each its look, and what stood on them', async () => {
    const pict = '<w:r><w:pict><v:shape id="s1" style="width:10pt;height:10pt"/></w:pict></w:r>'
    for (const [blank, third] of [['', 'third'], [p(), 'third'], ['', 'the third is the longest of all']]) {
      const { xml, shown } = await (await header(ACME + INTERNAL + blank + p(run(third, '<w:u w:val="single"/>'), pict))).apply([`ACME draft Internal only ${third}`])
      expect(shown.text).toBe(`ACME draft Internal only ${third}`)
      expect(xml.match(/<w:p>/g)).toHaveLength(1)
      for (const x of [BOLD, RED, '<w:u w:val="single"/>', pict]) expect(xml.split(x)).toHaveLength(2)
    }
  })

  test('tracked changes, ids of paragraphs and ranges are there once after a line is split or a field typed twice', async () => {
    const change = (id: number, inside = '') => `<w:b/><w:rPrChange w:id="${id}" w:author="a"><w:rPr>${inside}</w:rPr></w:rPrChange>`
    const mark = '<w:bookmarkStart w:id="4" w:name="here"/>'
    const line = `<w:p w14:paraId="0A0A0A0A" w14:textId="77777777"><w:pPr><w:rPr><w:ins w:id="8" w:author="a"/></w:rPr></w:pPr>${mark}${run('one two', change(9))}<w:bookmarkEnd w:id="4"/><w:ins w:id="10" w:author="a">${run(' three')}</w:ins> ${field('DATE', run('1', change(11)))}</w:p>`
    for (const lines of [['one', 'two three{DATE}'], ['one two three{DATE} and {DATE}'], ['one\ttwo three{DATE}'], ['one two', 'three {DATE}', 'one two three{DATE}']]) {
      const { xml } = await (await header(line)).apply(lines)
      expect(problems(part(xml))).toEqual([])
      const ids = [...xml.matchAll(/<w:(?:ins|rPrChange) w:id="(\d+)"/g)].map((m) => m[1])
      expect(new Set(ids).size).toBe(ids.length)
      for (const once of ['paraId', 'textId', 'bookmarkStart', 'bookmarkEnd', 'w:id="9"']) expect(xml.split(once)).toHaveLength(2)
    }
  })

  test('a page number typed in a tracked insertion is a field with marks: an insertion holds no simple one', async () => {
    const line = p(`<w:ins w:id="10" w:author="a">${run('page of', RED)}</w:ins>`)
    const { xml, shown } = await (await header(line)).apply(['page {PAGE} of'])
    expect(shown.text).toBe('page {PAGE} of')
    expect(problems(part(xml))).toEqual([])
    expect(xml).not.toContain('fldSimple')
    expect(xml.split(`<w:rPr>${RED}</w:rPr>`)).toHaveLength(1 + 3 + 5)
  })

  test('breaks, hyphens and spaces', async () => {
    const line = p('<w:r><w:t>a</w:t><w:cr/><w:t>b</w:t><w:softHyphen/><w:t>c</w:t></w:r>')
    const h = await header(line)
    expect((await h.shown()).text).toBe('a b\u00ADc')
    expect((await h.apply(['a b\u00ADcd'])).xml).toBe(line.replace('>c<', '>cd<'))
    expect((await h.apply(['a bcd'])).xml).toBe(p('<w:r><w:t>a</w:t><w:cr/><w:t>b</w:t><w:t>cd</w:t></w:r>'))
    expect((await h.apply(['abcd'])).xml).toBe(p('<w:r><w:t>a</w:t><w:t>b</w:t><w:t>cd</w:t></w:r>'))
    // (a space at an end of a text is read only where the file says so)
    const plain = await header(p('<w:r><w:t>one</w:t></w:r>'))
    expect((await plain.apply(['one '])).xml).toBe(p(run('one ')))
    // typed: the elements a run has for them
    expect((await (await header(p(run('ab')))).apply(['a\u00ADb'])).xml).toContain('<w:softHyphen/>')
    expect((await (await header(p(run('Alpha')))).apply(['Al\npha'])).xml).toContain('<w:br/>')
  })

  test('alignment and bold are compared with those of the style', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="H"><w:name w:val="H"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>'
    const line = styled('<w:pStyle w:val="H"/>', run('x'))
    const now = async (look: Omit<HFLine, 'text'>) => (await (await header(line, 0, styles)).apply(['x'], look)).xml
    expect(await (await header(line, 0, styles)).shown()).toMatchObject({ align: 'center', b: true })
    expect(await now({ align: 'center' })).toBe(line)
    expect(await now({ align: 'left' })).toBe(line.replace('</w:pPr>', '<w:jc w:val="left"/></w:pPr>'))
    expect(await now({ b: false })).toContain('<w:b w:val="0"/>')
    // (right-to-left text has a size and bold of its own, which the page shows: these are the ones changed too)
    const hebrew = (own: string) => p(run('שלום', `<w:rtl/>${own}`))
    const h = await header(hebrew('<w:bCs/><w:sz w:val="22"/><w:szCs w:val="36"/>'))
    expect(await h.shown()).toMatchObject({ b: true, sz: '18' })
    const got = await h.apply(['שלום'], { b: false, sz: 11 })
    expect(got.shown).toMatchObject({ b: false, sz: '11' })
    expect(got.xml).toMatch(/<w:szCs w:val="22"\/>/)
  })

  test('bold a style or the defaults give to complex scripts only is taken off (#1134)', async () => {
    const line = (ppr: string) => styled(ppr, run('שלום', '<w:rtl/>'))
    const off = '<w:b w:val="0"/><w:bCs w:val="0"/><w:rtl/>'
    const bCs = '<w:style w:type="paragraph" w:styleId="H"><w:name w:val="H"/><w:rPr><w:bCs/></w:rPr></w:style>'
    for (const [styles, ppr, rPrDefault] of [[bCs, '<w:pStyle w:val="H"/>'], ['', '', '<w:bCs/>']] as const) {
      const h = await header(line(ppr), 0, styles, undefined, rPrDefault)
      expect(await h.shown()).toMatchObject({ b: true })
      const got = await h.apply(['שלום'], { b: false })
      expect(got.xml).toContain(off)
      expect(got.shown).toMatchObject({ b: false })
    }
  })

  test('a line of no text: what the dialog does not show stays', async () => {
    const pict = '<w:r><w:pict><v:shape id="s1" style="width:10pt;height:10pt"/></w:pict></w:r>'
    const symbol = '<w:r><w:sym w:font="Wingdings" w:char="F04A"/></w:r>'
    const h = await header(p(pict) + ACME + p(symbol, run('x')))
    expect((await h.apply([''])).xml).toBe(p(pict) + p(symbol))
  })

  test('fields begun and ended far apart: the time grows with the part, not with its square', async () => {
    const far = async (n: number) => {
      const h = await header(p(fld('begin').repeat(n)) + p().repeat(n) + p(fld('end').repeat(n)) + p(run('x')))
      let best = Infinity
      for (let k = 0; k < 3; k++) {
        const t0 = performance.now()
        expect((await h.shown()).text.trim()).toBe('x')
        best = Math.min(best, performance.now() - t0)
      }
      return best
    }
    await far(1000)
    expect((await far(16_000)) / (await far(4000))).toBeLessThan(9)
  }, 60_000)

  test('a header of an RTF file, saved as DOCX', async () => {
    const rtf = String.raw`{\rtf1\ansi{\colortbl;\red192\green0\blue0;}{\header\pard\qc\b ACME draft\par\pard\qr\plain\i\cf1 Internal only\par}\pard body\par}`
    const client = await DocumentClient.open(new File([rtf], 'a.rtf'), { worker: false })
    clients.push(client)
    await client.call('docx.start')
    const was = partOf(((await client.call('docx.hf', {})) as HFSetResult).headers.header)
    expect(was.text).toBe('ACME draft\nInternal only')
    const save = async () => new Map([...(await (await ZipArchive.open(new BlobSource((await client.call('save', 'docx')) as Blob))).text('word/header1.xml')).matchAll(/<w:p\b.*?<\/w:p>/gs)].map((m) => [text(m[0]), m[0]]))
    const before = await save()
    await client.call('docx.hf', { parts: { header: [{ text: 'ACME draft' }, { text: 'Internal only!' }] } })
    const after = await save()
    expect(after.get('ACME draft')).toBe(before.get('ACME draft')!)
    expect(after.get('Internal only!')!.replace('only!', 'only')).toBe(before.get('Internal only')!)
  })

  test('random parts, randomly typed over: the text is what was typed, the lines not touched are as they were', async () => {
    let s = 7
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    const pick = <T,>(xs: T[]) => xs[rnd(xs.length)]
    const words = ['Acme', 'draft', 'of', '—', '日本', '😀', '{x}', 'a&amp;b', '']
    const looks = ['', '<w:b/>', RED, '<w:u w:val="single"/>', '<w:vanish/>']
    let id = 10
    const one = (): string => {
      id++
      const r = run(`${pick(words)} ${pick(words)}`, pick(looks))
      return pick([
        () => r, () => r, () => r,
        () => fld('begin') + instr('=') + field('PAGE', run('2')) + instr('+ 40') + fld('separate') + run('42', pick(looks.slice(0, 3))) + fld('end'),
        () => field(pick(['PAGE', 'DATE \\@ "d"', 'IF 1=1', '= 2 + 3', 'Total_2', '']), run('1', pick(looks.slice(0, 3)))),
        () => `<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:noBreakHyphen/><w:t>c</w:t></w:r>`,
        () => `<w:hyperlink w:anchor="x">${r}</w:hyperlink>`,
        () => field('HYPERLINK "https://a.example"', r),
        () => sdt(`<w:id w:val="${id}"/>`, r),
        () => `<w:ins w:id="${id}" w:author="a">${r}</w:ins>`,
        () => `<w:del w:id="${id}" w:author="a"><w:r><w:delText>gone</w:delText></w:r></w:del>`,
        () => `<w:bookmarkStart w:id="${id}" w:name="b${id}"/>${r}<w:bookmarkEnd w:id="${id}"/>`,
        () => `<m:oMath><m:f><m:num><m:r><m:t>${id}</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>`,
        () => run('fmt change', `<w:b/><w:rPrChange w:id="${id}" w:author="a"><w:rPr/></w:rPrChange>`),
        () => EMOJI, () => PTAB('center'), () => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox/></w:ffData></w:fldChar><w:instrText> FORMCHECKBOX </w:instrText><w:fldChar w:fldCharType="end"/></w:r>`,
        () => alt(pick(['w14', 'w16se']), r, run(`other ${pick(words)}`)),
        () => `<w:r>${alt('w16se', '<w:t>q</w:t>', `<w:t>${pick(words)} s</w:t><w:tab/>`)}<w:t>t</w:t></w:r>`,
        () => '<w:r><w:t>q</w:t><w:pict><v:shape id="s" style="width:9pt;height:9pt"/></w:pict><w:t>r</w:t></w:r>',
      ])()
    }
    const failed: string[] = []
    for (let k = 0; k < 250; k++) {
      const lines = Array.from({ length: 1 + rnd(4) }, () => styled(`<w:jc w:val="${pick(['left', 'center', 'right'])}"/>`, ...Array.from({ length: rnd(5) }, one)))
      // (a field over some of the lines, which has no token)
      let [a, b] = [-1, -1]
      const far = lines.length > 1 && !rnd(4)
      if (far) {
        a = rnd(lines.length - 1)
        b = a + 1 + rnd(lines.length - a - 1)
        lines[a] = lines[a].replace('</w:pPr>', `</w:pPr>${fld('begin')}${instr('QUOTE')}${fld('separate')}`)
        lines[b] = lines[b].replace(/<\/w:p>$/, `${fld('end')}</w:p>`)
      }
      // (some of the lines one of two choices)
      const [c, d] = [rnd(lines.length), rnd(6) ? 0 : 1 + rnd(3)]
      const body = [...lines.slice(0, c), ...(d ? [alt('w16se', p(run('choice')), lines.slice(c, c + d).join(''))] : lines.slice(c, c + d)), ...lines.slice(c + d)].join('')
      const h = await header(body)
      const was = (await h.shown()).text.split('\n')
      const now = [...was]
      const at = rnd(now.length)
      for (let e = 1 + rnd(2); e; e--) {
        const t = now[at]
        const [a, b] = [rnd(t.length + 1), rnd(t.length + 1)].sort((x, y) => x - y)
        // (not a half of a character)
        if (/[\uDC00-\uDFFF]/.test((t[a] ?? '') + (t[b] ?? ''))) continue
        now[at] = t.slice(0, a) + pick(['', 'X', ' y ', '\t', '{PAGE}', '{DATE', '-']) + t.slice(rnd(2) ? a : b)
      }
      if (!rnd(4)) now.splice(rnd(now.length + 1), 0, 'new line')
      // (every third time lines are split, joined, moved or taken out: what is left of them is as typed)
      const lineOps = k % 3 === 0
      if (lineOps) {
        const i = rnd(now.length)
        const cut = now[i].search(/ (?!.*[{}])/)
        pick([
          () => cut > 0 && now.splice(i, 1, now[i].slice(0, cut), now[i].slice(cut)),
          () => now.splice(i, 2, now.slice(i, i + 2).join(' ')),
          () => now.push(...now.splice(i, 1)),
          () => now.splice(i, 1),
        ])()
      }
      if (!now.some((l) => l.trim())) now[0] = 'z'
      const got = await h.apply(now)
      // (a line typed over can hold what is a token only now, or take a number: read as text, the words are the same)
      const plain = (t: string) => t.replace(/ #\d+\}/g, '}').split('\n').filter((l) => l.trim() || !lineOps).join('\n').trimEnd()
      const kept = lines.filter((l, i) => !lineOps && i !== at && was[i]?.trim() && !(i >= a && i <= b) && !got.xml.includes(l))
      // (pictures and equations are never lost)
      const objects = lines.join('').match(/<m:oMath>.*?<\/m:oMath>|<w:pict>/g) ?? []
      const lost = objects.filter((o) => got.xml.split(o).length !== lines.join('').split(o).length)
      // (the field over several lines whole or not at all, a mark for each other one)
      const read = got.xml.replaceAll(alt('w16se', p(run('choice')), '|').split('|')[0], '').replaceAll('</w:p></mc:Fallback></mc:AlternateContent>', '</w:p>')
      const halves = got.xml.includes('QUOTE') !== (far && read.includes(lines.slice(a, b + 1).join(''))) || got.xml.split('"begin"').length !== got.xml.split('"end"').length
      const wrong = problems(part(got.xml)).filter((x) => !(got.xml.includes('QUOTE') && /not ended in its paragraph|end without begin/.test(x)))
      // (each choice is as it was, with all that others read, or none any more)
      const choices = (got.xml.match(/<mc:AlternateContent>(?:(?!<mc:AlternateContent>)[^])*?<\/mc:AlternateContent>/g) ?? []).filter((x) => !body.includes(x))
      // (no formula without its token)
      const formulas = [got.xml.split('+ 40 </w:instrText>').length, got.shown.text.split(/\{= \+ 40(?: #\d+)?\}/).length]
      if (plain(got.shown.text) !== plain(now.join('\n')) || kept.length || lost.length || formulas[0] !== formulas[1] || halves || choices.length || wrong.length) failed.push(`${wrong.join('; ')} ${JSON.stringify(was)} -> ${JSON.stringify(now)}\n  ${JSON.stringify(got.shown.text)}\n  ${body}\n  ${got.xml}`)
      for (const c of clients.splice(0)) c.destroy()
    }
    if (failed.length) console.log(`${failed.length} failed\n` + failed.slice(0, 3).join('\n'))
    expect(failed).toHaveLength(0)
  }, 120_000)
})

describe('lines of a dialog compared', () => {
  test('which line is which', () => {
    expect(pairLines(['a b', 'c d'], ['c d!'])).toEqual([1])
    expect(pairLines(['a', 'b'], ['x', 'a', 'b'])).toEqual([-1, 0, 1])
    expect(pairLines(['a', 'b', 'c'], ['a', 'c'])).toEqual([0, 2])
    expect(pairLines(['a'], ['z'])).toEqual([0])
  })

  test('what of a line is another: a word at a time, a character of two units whole', () => {
    expect(lineEdits('one two', 'one two', [], () => false)).toEqual([])
    expect(lineEdits('one two three', 'one 2 three!', [], () => false)).toEqual([{ at: 4, del: 3, ins: '2' }, { at: 13, del: 0, ins: '!' }])
    expect(lineEdits('a😀b', 'a😁b', [], () => false)).toEqual([{ at: 1, del: 2, ins: '😁' }])
    // a long line typed over whole is compared by its ends only
    const long = Array.from({ length: 5000 }, (_, i) => `w${i}`).join(' ')
    expect(lineEdits(`${long} end`, `${long.replace(/w/g, 'v')} end`, [], () => false).length).toBeLessThan(3)
  })
})
