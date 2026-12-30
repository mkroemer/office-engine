/**
 * What the header / footer dialog shows of a line is what the page shows of it and what the writer finds in the file (#184),
 * for every child a run can have and all that can stand around it: else a line nobody touched counts as changed.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { partLines } from '../src/core/docx/hf-fields'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block, HFSetResult } from '../src/core/docx/types'
import { RAW_TREE } from '../src/core/docx/writer'
import { OpcPackage } from '../src/core/opc'
import { parseRaw, type RChild } from '../src/core/raw'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { partOf } from '../src/react/docx/HeaderFooterDialog'
import { clients, open, p, run, sdt } from './docx-holds'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:x="urn:example"'
const part = (body: string) => `<w:hdr ${NS} mc:Ignorable="w14 w16se x">${body}</w:hdr>`

async function header(body: string) {
  const d = await open(p(run('body')), {
    sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>',
    styles: '<w:style w:type="character" w:styleId="Gone"><w:name w:val="Gone"/><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Unseen"><w:name w:val="Unseen"/><w:rPr><w:vanish/></w:rPr></w:style>',
    files: { 'word/header1.xml': part(body) },
    rels: '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
  })
  const blocks = ((await d.client.call('docx.hf', {})) as HFSetResult).headers.header!
  /** the part and the dialog's text with these lines; the header is as it was after */
  const apply = async (lines: string[]) => {
    const res = (await d.client.call('docx.hf', { parts: { header: lines.map((text) => ({ text })) } })) as HFSetResult
    const blob = (await d.client.call('save')) as Blob
    const xml = await (await ZipArchive.open(new BlobSource(blob))).text('word/header1.xml')
    await d.client.call('docx.hf', res.undo)
    return { xml: xml.slice(xml.indexOf('>', xml.indexOf('<w:hdr')) + 1, xml.lastIndexOf('<')), text: partOf(res.headers.header).text }
  }
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return { blocks, apply, raw: partLines<RChild>(parseRaw(part(body)), RAW_TREE, doc.styles).map((l) => l.text) }
}

/** the text of each paragraph as the page draws it: no deleted text, a field once, no object */
const drawn = (blocks: Block[]): string[] => {
  const out: string[] = []
  const seen = new Set<number>()
  for (const b of blocks) {
    if (b.t !== 'p') continue
    // (a page break makes a paragraph of no line)
    if (b.line !== undefined || !out.length) out.push('')
    for (const r of b.runs) {
      if (r.tc?.k === 'del') continue
      if (r.fi) {
        if (!seen.has(r.fi[0])) out[out.length - 1] += r.fi[1]
        seen.add(r.fi[0])
      } else if (r.t === 'text' || (r.t === 'ref' && (r.ptab || r.form))) out[out.length - 1] += r.text.replace(/\r\n|[\r\n]/g, ' ')
    }
  }
  return out
}

const r = (x: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}${x}</w:r>`
const alt = (choices: [string, string][], fallback?: string) => `<mc:AlternateContent>${choices.map(([ns, x]) => `<mc:Choice Requires="${ns}">${x}</mc:Choice>`).join('')}${fallback === undefined ? '' : `<mc:Fallback>${fallback}</mc:Fallback>`}</mc:AlternateContent>`
const EMOJI = alt([['w16se', '<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/>']], '<w:t>\u{1F600}</w:t>')
/** a field of a form, with the data of its value */
const FORM = (data: string, code: string, result = '') => `<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="F1"/>${data}</w:ffData></w:fldChar><w:instrText> ${code} </w:instrText>${result}<w:fldChar w:fldCharType="end"/>`
const CHILDREN: [string, string][] = [
  ['t', '<w:t>text</w:t>'],
  ['t of nothing', '<w:t/>'],
  ['t with blanks', '<w:t xml:space="preserve"> a\tb&#10;c&#13;&#10;d&#13;\ne </w:t>'],
  ['t of references', '<w:t>&amp;amp; &lt;b&gt; &#x1F600;&#233;<![CDATA[<c>&amp;]]></w:t>'],
  ['t of what is no reference', '<w:t>&nbsp; &#xFFFFFF; & b</w:t>'],
  ['t with a comment', '<w:t>a<!-- b --><?c d?>e</w:t>'],
  ['tab', '<w:tab/>'],
  ['ptab', '<w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/>'],
  ...['', 'page', 'column', 'textWrapping'].map((type): [string, string] => [`br ${type}`, `<w:br${type && ` w:type="${type}"`}/>`]),
  ['br clear', '<w:br w:type="textWrapping" w:clear="all"/>'],
  ...['cr', 'noBreakHyphen', 'softHyphen', 'pgNum', 'dayShort', 'monthShort', 'yearShort', 'dayLong', 'monthLong', 'yearLong', 'annotationRef', 'footnoteRef', 'endnoteRef', 'separator', 'continuationSeparator', 'lastRenderedPageBreak'].map((n): [string, string] => [n, `<w:${n}/>`]),
  ['sym', '<w:sym w:font="Wingdings" w:char="F0E0"/>'],
  ['ruby', `<w:ruby><w:rubyPr/><w:rt>${r('<w:t>ann</w:t>')}</w:rt><w:rubyBase>${r('<w:t>base</w:t>')}</w:rubyBase></w:ruby>`],
  ['object', '<w:object><v:rect id="o1" style="width:9pt;height:9pt"/></w:object>'],
  ['pict', `<w:pict><v:rect id="o2" style="width:9pt;height:9pt"><v:textbox><w:txbxContent>${p(run('box'))}</w:txbxContent></v:textbox></v:rect></w:pict>`],
  ['drawing', '<w:drawing/>'],
  ['delText', '<w:delText>gone</w:delText>'],
  ['instrText', '<w:instrText> PAGE </w:instrText>'],
  ['delInstrText', '<w:delInstrText> PAGE </w:delInstrText>'],
  ['contentPart', '<w:contentPart r:id="rId9"/>'],
  ['unknown', '<x:t>none</x:t>'],
  ['unknown with a text in it', '<x:box><w:t>none</w:t></x:box>'],
  ['emoji', EMOJI],
  ['a page number', ['<w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText>', '<w:fldChar w:fldCharType="separate"/><w:t>2</w:t>', '<w:fldChar w:fldCharType="end"/>'].join('')],
  ['a check box', FORM('<w:checkBox><w:default w:val="1"/></w:checkBox>', 'FORMCHECKBOX')],
  ['a check box with a result of nothing', FORM('<w:checkBox/>', 'FORMCHECKBOX', '<w:fldChar w:fldCharType="separate"/>')],
  ['a check box that another program wrote a text for', FORM('<w:checkBox/>', 'FORMCHECKBOX', '<w:fldChar w:fldCharType="separate"/><w:t>x</w:t>')],
  ['a list', FORM('<w:ddList><w:listEntry w:val="Red"/><w:listEntry w:val="Blue"/></w:ddList>', 'FORMDROPDOWN', '<w:fldChar w:fldCharType="separate"/>')],
  ['a text field', FORM('<w:textInput/>', 'FORMTEXT', '<w:fldChar w:fldCharType="separate"/><w:t>typed</w:t>')],
  ['two check boxes', FORM('<w:checkBox/>', 'FORMCHECKBOX') + FORM('<w:checkBox/>', 'FORMCHECKBOX')],
  ['several', '<w:t>a</w:t><w:tab/><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>b</w:t><w:br/><w:t>c</w:t>'],
]
/** what can stand around the runs of a line, or in one */
const AROUND: [string, (child: string) => string][] = [
  ['plain', (c) => r(c)],
  ['bold', (c) => r(c, '<w:b/>')],
  ['hidden', (c) => r(c, '<w:vanish/>')],
  ['not hidden', (c) => r(c, '<w:rStyle w:val="Gone"/><w:vanish w:val="0"/>')],
  ['hidden by its style', (c) => r(c, '<w:rStyle w:val="Gone"/>')],
  ['hidden for who reads the fallback', (c) => r(c, alt([['w16se', '']], '<w:vanish/>'))],
  ...['ins', 'del', 'moveFrom', 'moveTo'].map((n): [string, (c: string) => string] => [n, (c) => `<w:${n} w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z">${r(c)}</w:${n}>`]),
  ['hyperlink', (c) => `<w:hyperlink w:anchor="x">${r(c)}</w:hyperlink>`],
  ['smartTag', (c) => `<w:smartTag w:uri="u" w:element="e">${r(c)}</w:smartTag>`],
  ['customXml', (c) => `<w:customXml w:uri="u" w:element="e">${r(c)}</w:customXml>`],
  ['sdt', (c) => sdt('<w:id w:val="3"/>', r(c))],
  ['bdo', (c) => `<w:bdo w:val="rtl">${r(c)}</w:bdo>`],
  ['dir', (c) => `<w:dir w:val="rtl">${r(c)}</w:dir>`],
  ['fldSimple', (c) => `<w:fldSimple w:instr=" DATE ">${r(c)}</w:fldSimple>`],
  ['a field', (c) => ['begin', 'separate', 'end'].map((t) => r(`<w:fldChar w:fldCharType="${t}"/>`)).join(r(c)).replace(r(c), r('<w:instrText> DATE </w:instrText>'))],
  ['unknown', (c) => `<x:wrap>${r(c)}</x:wrap>`],
  ['a choice known', (c) => alt([['w14', r(c)]], run('fallback'))],
  ['a choice not known', (c) => alt([['x', run('choice')]], r(c))],
  ['a choice of two names, one not known', (c) => alt([['w14 x', run('choice')]], r(c))],
  ['several choices', (c) => alt([['x', run('one')], ['wps', r(c)], ['w14', run('three')]], run('fallback'))],
  ['choices without a fallback', (c) => alt([['x', run('one')], ['w14', r(c)]])],
  ['a choice not known without a fallback', (c) => alt([['x', r(c)]])],
  ['a choice in the run', (c) => r(alt([['w14', c]], '<w:t>fallback</w:t>'))],
  ['a fallback in the run', (c) => r(alt([['x', '<w:t>choice</w:t>']], c))],
  ['choices in choices', (c) => alt([['w14', r(alt([['x', '<w:t>no</w:t>']], c))]], run('fallback'))],
]

/** what can stand around the paragraphs of a part */
const HOLDS: [string, (lines: string) => string][] = [
  ['sdt', (x) => sdt('<w:id w:val="4"/>', x)],
  ['customXml', (x) => `<w:customXml w:uri="u" w:element="e">${x}</w:customXml>`],
  ['smartTag', (x) => `<w:smartTag w:uri="u" w:element="e">${x}</w:smartTag>`],
  ['ins', (x) => `<w:ins w:id="8" w:author="A">${x}</w:ins>`],
  ['del', (x) => `<w:del w:id="8" w:author="A">${x}</w:del>`],
  ['unknown', (x) => `<x:wrap>${x}</x:wrap>`],
  ['a table', (x) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>${x}</w:tc></w:tr></w:tbl>`],
  ['a choice known', (x) => alt([['w14', x]], p(run('fallback')))],
  ['a choice not known', (x) => alt([['x', p(run('choice'))]], x)],
  ['several choices', (x) => alt([['x', p(run('one'))], ['wps', x], ['w14', p(run('three'))]], p(run('fallback')))],
  ['a choice not known without a fallback', (x) => alt([['x', x]])],
  ['choices in a control', (x) => sdt('<w:id w:val="4"/>', alt([['x', p(run('choice'))]], x))],
  ['a control in choices', (x) => alt([['x', p(run('choice'))]], sdt('<w:id w:val="4"/>', x))],
  ['choices in choices', (x) => alt([['w14', alt([['x', p(run('choice'))]], x)]], p(run('fallback')))],
]

describe('the dialog, the page and the file agree on the text of a header (#184)', () => {
  test('every child of a run, in all that can stand around it; a line beside one that is changed stays as it is', async () => {
    const wrong: string[] = []
    for (const [child, x] of CHILDREN)
      for (const [around, wrap] of AROUND) {
        const line = p(run('a '), wrap(x), run(' b'))
        const h = await header(line + p(run('second')))
        const lines = h.blocks.flatMap((b) => (b.t === 'p' && b.line !== undefined ? [b.line] : []))
        const say = (what: string, ...more: unknown[]) => wrong.push(`${child} / ${around}: ${what} ${JSON.stringify(more)}`)
        if (JSON.stringify(lines) !== JSON.stringify(h.raw)) say('file', lines, h.raw)
        // (a tab that is a character of a text is a blank in the dialog)
        const page = drawn(h.blocks).map((l) => (child === 't with blanks' ? l.replace('\t', ' ') : l))
        if (page.join('\n') !== lines.join('\n')) say('page', lines, page)
        const got = await h.apply([lines[0], 'second!'])
        if (got.xml !== line + p(run('second!'))) say('touched', got.xml)
      }
    expect(wrong).toEqual([])
  }, 120_000)

  test('typed beside any of them the line reads as typed, for every reader: outside the choices, or in no choice any more', async () => {
    const wrong: string[] = []
    for (const [child, x] of CHILDREN)
      for (const [around, wrap] of AROUND) {
        const line = p(run('a '), wrap(x), run(' b'))
        const h = await header(line + p(run('second')))
        const [was] = h.raw
        const of = was.slice(2, -2)
        for (const now of [`!${was}`, `${was}!`, `a Q${of} b`, `a ${of}Q b`, `a Q b`, 'a  b', ...(/^\w{2,}$/.test(of) ? [`a ${of[0]}Q${of.slice(1)} b`, `a ${of.slice(1)} b`] : []), `a ${of}${of && !/[{ ]/.test(of) ? of : ''} b`, `${of}`, 'other']) {
          if (!now.trim() || now === was) continue
          const got = await h.apply([now, 'second'])
          const say = (what: string) => wrong.push(`${child} / ${around}: ${what} ${JSON.stringify([was, now])} ${JSON.stringify(got.text)} ${got.xml}`)
          if (got.text !== `${now}\nsecond`) say('text')
          const open = got.xml.replace(/<mc:AlternateContent>(?:(?!<\/?mc:AlternateContent>)[^])*<\/mc:AlternateContent>/g, '').replace(/<mc:AlternateContent>(?:(?!<\/?mc:AlternateContent>)[^])*<\/mc:AlternateContent>/g, '')
          if (now.includes('Q') && !open.includes('Q')) say('in a choice')
        }
      }
    expect(wrong).toEqual([])
  }, 120_000)

  test('all that can stand around the lines: a line beside is changed, or one of them', async () => {
    const wrong: string[] = []
    for (const [name, wrap] of HOLDS) {
      const held = wrap(p(run('one')) + p(run('two')))
      const body = p(run('T')) + held + p(run('Z'))
      const h = await header(body)
      const lines = h.blocks.flatMap((b) => (b.t === 'p' && b.line !== undefined ? [b.line] : []))
      const say = (what: string, ...more: unknown[]) => wrong.push(`${name}: ${what} ${JSON.stringify(more)}`)
      if (JSON.stringify(lines) !== JSON.stringify(h.raw)) say('file', lines, h.raw)
      if (JSON.stringify(drawn(h.blocks)) !== JSON.stringify(lines)) say('page', lines, drawn(h.blocks))
      expect((await h.apply(['T!', ...lines.slice(1, -1), 'Z!'])).xml).toBe(body.replace('>T<', '>T!<').replace('>Z<', '>Z!<'))
      const [t, ...own] = lines
      const [first = '', second = ''] = own.length > 1 ? own : []
      for (const now of [[t, `${first}!`, second, 'Z'], [t, first, `${second}!`, 'Z'], [t, first, 'N', second, 'Z'], [t, first, second, 'N', 'Z'], [t, 'N', first, second, 'Z'], [t, second, first, 'Z'], [t, first, 'Z'], [t, second, 'Z'], [t, `${first} ${second}`, 'Z'], [t, `${first}${second}`, 'Z'], [t, 'Z'], [t, first], [second, first]]) {
        if (!first && now.length !== 2) continue
        const lines = now.map((l) => l || 'x')
        const got = await h.apply(lines)
        if (got.text !== lines.join('\n')) say('text', lines, got.text, got.xml)
        // (what is new or changed is not in one of several choices alone)
        const alone = got.xml.replace(/<mc:AlternateContent>[^]*<\/mc:AlternateContent>/, '')
        for (const l of lines) if (/[!N]/.test(l) && !alone.includes(l.replace(/^(one|two)!$/, '$1!'))) say('in a choice', lines, got.xml)
      }
    }
    expect(wrong).toEqual([])
  })

  test('a line that the dialog and the writer read otherwise is not changed when it comes back as it was', async () => {
    const line = p(r(`<w:t>a${alt([['x', '']], 'b')}</w:t>`))
    const h = await header(p(run('T')) + line + p(run('Z')))
    const lines = h.blocks.flatMap((b) => (b.t === 'p' && b.line !== undefined ? [b.line] : []))
    expect([lines, h.raw]).toEqual([['T', 'ab', 'Z'], ['T', 'a', 'Z']])
    for (const now of [['T!', 'ab', 'Z'], ['new', 'T', 'ab', 'Z'], ['ab', 'Z']]) expect((await h.apply(now)).xml).toContain(line)
    // (of two lines that show the same each is the one at its place)
    const two = await header(p(run('ab')) + line + p(run('Z')))
    expect((await two.apply(['ab', 'ab', 'Z!'])).xml).toBe(p(run('ab')) + line + p(run('Z!')))
  })

  test('a document with hidden text in its style, and a line that is hidden whole', async () => {
    const line = `<w:p><w:pPr><w:pStyle w:val="Unseen"/></w:pPr>${run('a')}${r('<w:t>b</w:t>', '<w:vanish w:val="0"/>')}</w:p>`
    const h = await header(line + p(run('second')))
    expect([h.raw, drawn(h.blocks)]).toEqual([['b', 'second'], ['b', 'second']])
    expect((await h.apply(['b', 'second!'])).xml).toBe(line + p(run('second!')))
  })
})
