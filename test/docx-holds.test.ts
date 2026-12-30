/**
 * What a run stands in (comment ranges, content controls, fields, links) is kept when its paragraph is edited,
 * whatever kind of run it is (#600, #632, #767, #633).
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { HFSetResult } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { partOf } from '../src/react/docx/HeaderFooterDialog'
import { markRange, type RRun } from '../src/react/edit/rich'
import { clients, commentParts, field, open, p, rangeEnd, rangeStart, run, sdt } from './docx-holds'

afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

describe('a comment on what is not text stays when the paragraph is edited (#600)', () => {
  const OBJECTS: [string, string][] = [
    ['an equation', '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a+b</m:t></m:r></m:oMath>'],
    ['a footnote mark', '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>'],
    ['a symbol', '<w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>'],
    ['a NUMPAGES field', '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>3</w:t></w:r></w:fldSimple>'],
    ['a NUMPAGES field written with marks', field('NUMPAGES', run('3'))],
    ['a simple DATE field', '<w:fldSimple w:instr=" DATE "><w:r><w:t>2026</w:t></w:r></w:fldSimple>'],
    ['a page break', '<w:r><w:br w:type="page"/></w:r>'],
    ['nothing', ''],
  ]
  for (const [name, xml] of OBJECTS)
    test(name, async () => {
      const d = await open(p(run('Sum '), rangeStart(), xml, rangeEnd(), run(' here')), commentParts())
      const last = d.st.blocks.length - 1
      await d.type('x', d.end(last), d.end(last), last)
      const saved = await d.save()
      expect(saved.comments).toContain('remark 1')
      expect(saved.body.match(/commentRangeStart/g)).toHaveLength(1)
      expect(saved.body.match(/commentRangeEnd/g)).toHaveLength(1)
      expect(saved.body.match(/commentReference/g)).toHaveLength(1)
      // the range is where it was: around the object, between the two texts
      const inside = /commentRangeStart w:id="\d+"\/>([\s\S]*?)<w:commentRangeEnd/.exec(saved.body)![1]
      if (!xml) expect(inside).toBe('')
      else expect(inside.length).toBeGreaterThan(10)
      expect(inside).not.toContain('here')
      expect(inside).not.toContain('Sum')
      // shown in the panel (an empty range has no run to show it on)
      if (xml) expect([...d.ed.commentPlaces().keys()]).toHaveLength(1)
    })

  test('a reference alone in an empty paragraph, and an empty range there', async () => {
    for (const inside of ['<w:r><w:commentReference w:id="1"/></w:r>', rangeStart() + rangeEnd()]) {
      const d = await open(p(inside), commentParts())
      await d.type('x', d.end())
      const saved = await d.save()
      expect(saved.comments).toContain('remark 1')
      expect(saved.body.match(/commentReference/g)).toHaveLength(1)
    }
  })

  test('deleting the object, or the commented text, still removes the comment', async () => {
    const d = await open(p(run('Sum '), rangeStart(), '<w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>', rangeEnd(), run(' here')), commentParts())
    await d.erase(4, 5)
    const saved = await d.save()
    expect(saved.body).not.toContain('comment')
    expect(saved.comments).not.toContain('remark 1')
  })

  test('a comment made over a symbol covers it', async () => {
    const d = await open(p(run('ab'), '<w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>', run('cd')))
    expect(markRange(d.para().runs as RRun[], 2, 3, 'x', true).map((r) => r.cm)).toEqual([undefined, ['x'], undefined])
  })
})

describe('a content control stays around what is typed into it (#632)', () => {
  const PR = '<w:tag w:val="Client"/><w:id w:val="66"/><w:text/>'
  const form = (content = run('North Ltd'), pr = PR) => open(p(run('Client: '), sdt(pr, content), run('.')))
  /** the text inside the control and outside it, as saved */
  const read = async (d: Awaited<ReturnType<typeof form>>) => {
    const { body } = await d.save()
    const words = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')
    const inside = /<w:sdtContent>([\s\S]*?)<\/w:sdtContent>/.exec(body)?.[1]
    return { inside: inside === undefined ? undefined : words(inside), all: words(body), body }
  }

  test('select all of it and type', async () => {
    const d = await form()
    await d.over('North Ltd', 'S')
    await d.type('outh Ltd', 9)
    expect(await read(d)).toMatchObject({ inside: 'South Ltd', all: 'Client: South Ltd.' })
  })

  test('delete it with Backspace, then type', async () => {
    const d = await form()
    const { opBackspace } = await import('../src/react/edit/input')
    for (let o = 17; o > 8; o--) {
      opBackspace(d.ed, d.sel(o))
      await d.settle()
    }
    await d.type('S', 8)
    await d.type('outh', 9)
    expect(await read(d)).toMatchObject({ inside: 'South', all: 'Client: South.' })
  })

  test('select it and delete, then type', async () => {
    const d = await form()
    await d.erase(8, 17)
    await d.type('42', 8)
    expect(await read(d)).toMatchObject({ inside: '42' })
  })

  test('the first word of it, and across its start', async () => {
    const d = await form()
    await d.over('North', 'South')
    expect(await read(d)).toMatchObject({ inside: 'South Ltd', all: 'Client: South Ltd.' })
    const e = await form()
    await e.over(': North', ' - South')
    // (the selection begins before the control: what is typed stands there)
    expect(await read(e)).toMatchObject({ inside: ' Ltd', all: 'Client - South Ltd.' })
  })

  test('at the end, and replacing the last word; before it and after what follows it nothing goes in', async () => {
    const d = await form()
    await d.type(' Co', 17)
    await d.over('Ltd', 'Inc')
    expect(await read(d)).toMatchObject({ inside: 'North Inc Co' })
    await d.type('!', d.end())
    await d.type('A ', 0)
    expect(await read(d)).toMatchObject({ inside: 'North Inc Co', all: 'A Client: North Inc Co.!' })
  })

  test('a control that shows its prompt no longer does when filled; one not filled still does', async () => {
    const pr = '<w:showingPlcHdr/>' + PR
    const d = await form(run('Click here', '<w:rStyle w:val="PlaceholderText"/>'), pr)
    await d.type('!', 0)
    expect((await read(d)).body).toContain('<w:showingPlcHdr/>')
    await d.over('Click here', '42')
    const got = await read(d)
    expect(got.inside).toBe('42')
    expect(got.body).not.toContain('showingPlcHdr')
  })

  test('nested controls, a smart tag, and pasted text over the content', async () => {
    const d = await open(p(run('a '), sdt('<w:id w:val="1"/>', sdt('<w:id w:val="2"/>', `<w:smartTag w:uri="urn:x" w:element="place">${run('Oslo')}</w:smartTag>`)), run(' b')))
    await d.over('Oslo', 'Rome')
    const { body } = await d.save()
    expect(body).toMatch(/<w:sdt>.*<w:sdt>.*<w:smartTag [^>]*><w:r><w:t[^>]*>Rome<\/w:t><\/w:r><\/w:smartTag>.*<\/w:sdt>.*<\/w:sdt>/)
    const { opInsertRuns } = await import('../src/react/edit/input')
    opInsertRuns(d.ed, d.sel(2, 6), [[{ t: 'text', text: 'Bern', s: {} } as RRun]])
    await d.settle()
    expect((await d.save()).body).toMatch(/<w:smartTag [^>]*><w:r><w:t[^>]*>Bern<\/w:t><\/w:r><\/w:smartTag>/)
  })

  test('an edit in a room of one, undone and redone', async () => {
    const d = await form()
    const before = (await d.save()).body
    await d.over('North Ltd', 'South')
    const after = (await d.save()).body
    d.ed.undo()
    await d.settle()
    expect((await d.save()).body).toBe(before)
    d.ed.redo()
    await d.settle()
    expect((await d.save()).body).toBe(after)
  })

  test('a control around whole paragraphs that are all deleted goes, one that keeps one stays', async () => {
    const block = sdt('<w:id w:val="9"/>', p(run('one')) + '<w:bookmarkStart w:id="3" w:name="kept"/>' + p(run('two')) + '<w:bookmarkEnd w:id="3"/>')
    const d = await open(p(run('before')) + block + p(run('after')))
    const { opDelete } = await import('../src/react/edit/input')
    opDelete(d.ed, { a: { pa: '0', o: 3 }, f: { pa: '3', o: 2 } })
    await d.settle()
    const { body } = await d.save()
    expect(body).not.toContain('w:sdt')
    expect(body).toContain('w:name="kept"')
    const e = await open(p(run('before')) + block + p(run('after')))
    opDelete(e.ed, { a: { pa: '0', o: 3 }, f: { pa: '1', o: 3 } })
    await e.settle()
    expect((await e.save()).body).toContain('<w:sdtContent>')
  })
})

describe('text typed at the edge of a field stays out of its result (#767)', () => {
  const ref = field('REF _Ref1 \\h', run('Figure ') + run('1'))
  const date = field('DATE \\@ "yyyy"', run('2024'))
  const doc = () => open(p(ref, run(' shows the sales.')) + p(run('Signed on '), date))
  /** the text of each field's result, and all the text, as saved */
  const read = async (d: Awaited<ReturnType<typeof doc>>) => {
    const { body } = await d.save()
    const words = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')
    return { results: [...body.matchAll(/w:fldCharType="separate"\/>([\s\S]*?)w:fldCharType="end"/g)].map((m) => words(m[1])), all: body.split('</w:p>').slice(0, -1).map(words) }
  }
  /** the offset of the first character of `what` in block `i`, and past its last */
  const span = (d: Awaited<ReturnType<typeof doc>>, what: string, i = 0) => [d.text(i).indexOf(what), d.text(i).indexOf(what) + what.length]

  test('at the start of the line and at its end', async () => {
    const d = await doc()
    await d.type('Here ', span(d, 'Figure')[0])
    await d.type(' in Paris', span(d, '2024', 1)[1], undefined, 1)
    expect(await read(d)).toEqual({ results: ['Figure 1', '2024'], all: ['Here Figure 1 shows the sales.', 'Signed on 2024 in Paris'] })
  })

  test('every caret position of the same point of the screen', async () => {
    const d = await doc()
    const [a] = span(d, '2024', 1)
    const markers = 3
    for (let o = a - markers; o <= a; o++) {
      const e = await doc()
      await e.type('x', o, o, 1)
      expect((await read(e)).results[1]).toBe('2024')
    }
    for (let o = a + 4; o <= d.end(1); o++) {
      const e = await doc()
      await e.type('x', o, o, 1)
      expect((await read(e)).results[1]).toBe('2024')
    }
  })

  test('between two characters of a result it stays; so does a letter of it corrected', async () => {
    const d = await doc()
    const [a, b] = span(d, '2024', 1)
    await d.type('-', a + 2, a + 2, 1)
    expect((await read(d)).results[1]).toBe('20-24')
    const e = await doc()
    const { opBackspace } = await import('../src/react/edit/input')
    opBackspace(e.ed, e.sel(b, b, 1))
    await e.settle()
    await e.type('5', b - 1, b - 1, 1)
    expect((await read(e)).results[1]).toBe('2025')
  })

  test('a field in a field: outside both; Enter at the edge leaves the field whole', async () => {
    const inner = field('REF a', run('in'))
    const d = await open(p(run('a '), field('IF 1 = 1', inner + run(' out'))))
    const first = d.text().indexOf('in')
    await d.type('x', first)
    expect((await d.save()).body).toContain('<w:r><w:t xml:space="preserve">a x</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/>')
    const e = await doc()
    await e.enter(e.text(1).indexOf('2024'), 1)
    const { body } = await e.save()
    expect(body.split('</w:p>')[2]).toContain('fldCharType="begin"')
  })
})

describe('a link written as a HYPERLINK field is removed and changed like any other (#633)', () => {
  const link = field('HYPERLINK "https://old.example/a"', run('this page', '<w:rStyle w:val="Hyperlink"/>'))
  const doc = () => open(p(run('See '), link, run(' now')))
  const hrefs = (d: Awaited<ReturnType<typeof doc>>) => d.para().runs.flatMap((r) => (r.t === 'text' && r.href ? [r.href] : []))

  test('remove', async () => {
    const d = await doc()
    const a = d.text().indexOf('this')
    await d.ed.setLink(null, d.sel(a + 2))
    await d.settle()
    const { body } = await d.save()
    expect(body).not.toContain('fldChar')
    expect(body).not.toContain('old.example')
    expect(body).not.toContain('hyperlink')
    expect(d.text()).toBe('See this page now')
    expect(hrefs(d)).toEqual([])
    d.ed.undo()
    await d.settle()
    expect((await d.save()).body).toContain('HYPERLINK "https://old.example/a"')
  })

  test('with changes tracked, the field goes too and no mark of it is left as a deletion', async () => {
    const d = await doc()
    d.ed.setTracking(true)
    await d.ed.setLink(null, d.sel(d.text().indexOf('this') + 1))
    await d.settle()
    const { body } = await d.save()
    expect(body).not.toContain('fldChar')
    expect(body).not.toContain('<w:del ')
  })

  test('change the address, with part of it selected', async () => {
    const d = await doc()
    const a = d.text().indexOf('this')
    await d.ed.setLink('https://new.example/b', d.sel(a, a + 4))
    await d.settle()
    const { body } = await d.save()
    expect(body).not.toContain('fldChar')
    expect(body).not.toContain('old.example')
    expect(body).toMatch(/<w:hyperlink r:id="[^"]+"><w:r>.*this page<\/w:t><\/w:r><\/w:hyperlink>/)
    expect([...new Set(hrefs(d))]).toEqual(['https://new.example/b'])
  })

  test('text pasted or typed into it leaves the field', async () => {
    const { opInsertRuns } = await import('../src/react/edit/input')
    const d = await doc()
    const a = d.text().indexOf('page')
    opInsertRuns(d.ed, d.sel(a), [[{ t: 'text', text: 'long ', s: {} } as RRun]])
    await d.settle()
    expect((await d.save()).body).toContain('HYPERLINK "https://old.example/a"')
    const e = await doc()
    await e.over('this page', 'that one')
    const { body } = await e.save()
    expect(body).toContain('HYPERLINK')
    expect(body).toContain('that one')
  })

  test('an edit elsewhere and of its text keeps the field; a bookmark link too', async () => {
    const d = await doc()
    await d.type('!', d.end())
    await d.over('page', 'place')
    const { body } = await d.save()
    expect(body).toContain('HYPERLINK "https://old.example/a"')
    expect(body).not.toContain('w:hyperlink')
    expect(body).toContain('this place')
    const e = await open(p(field('HYPERLINK \\l "top"', run('up')), run(' x')))
    await e.ed.setLink(null, e.sel(e.text().indexOf('up') + 1))
    await e.settle()
    expect((await e.save()).body).not.toContain('fldChar')
  })
})

describe('a change in the header / footer dialog keeps the fields that are still there (#669)', () => {
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  const footer = p(run('Page '), field('PAGE \\* roman', run('i')), run(' of '), field('SECTIONPAGES', run('1')), run(', printed '), field('DATE \\@ "dd/MM/yyyy"', run('01/01/2025')), '<w:fldSimple w:instr=" AUTHOR "><w:r><w:t>Ann</w:t></w:r></w:fldSimple>', field('FILENAME', ''))
  const doc = () =>
    open(p(run('body')), {
      sectPr: '<w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="12240" w:h="15840"/>',
      files: { 'word/footer1.xml': `<w:ftr ${NS}>${footer}</w:ftr>` },
      rels: '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
      types: '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
    })
  const DATE = '{DATE \\@ "dd/MM/yyyy"}'
  const TOKENS = `Page {PAGE \\* roman} of {SECTIONPAGES}, printed ${DATE}{AUTHOR}{FILENAME}`
  const change = async (text: string, extra: object = {}) => {
    const d = await doc()
    const headers = (await d.client.call('docx.hf', { parts: { footer: [{ text, ...extra }] } })) as HFSetResult
    const blob = (await d.client.call('save')) as Blob
    const xml = await (await ZipArchive.open(new BlobSource(blob))).text('word/footer1.xml')
    return { xml, headers, instr: [...xml.matchAll(/<w:instrText[^>]*>([^<]*)<|w:instr="([^"]*)"/g)].map((m) => (m[1] ?? m[2]).trim()) }
  }

  test('the dialog shows each field as a token', async () => {
    const d = await doc()
    const headers = (await d.client.call('docx.hf', {})) as HFSetResult
    expect(partOf(headers.headers.footer)).toMatchObject({ text: TOKENS, rich: false })
  })

  test('text typed at the end changes nothing else', async () => {
    const got = await change(TOKENS + '.')
    expect(got.instr).toEqual(['PAGE \\* roman', 'SECTIONPAGES', 'DATE \\@ "dd/MM/yyyy"', 'AUTHOR', 'FILENAME'])
    for (const t of ['01/01/2025', 'Ann', 'Page ']) expect(got.xml).toContain(t)
    expect(partOf(got.headers.headers.footer).text).toBe(TOKENS + '.')
  })

  test('a token taken out takes its field; bold goes on the fields kept; other braces are text', async () => {
    const got = await change(`${DATE} {TOC} {PAGE \\* roman}/{PAGE \\* roman} {NUMPAGES}`, { b: true, sz: 9 })
    expect(got.instr).toEqual(['DATE \\@ "dd/MM/yyyy"', 'PAGE \\* roman', 'PAGE \\* roman', 'NUMPAGES'])
    expect(got.xml).toContain('{TOC}')
    const runs = got.xml.match(/<w:r>/g)!.length
    expect(got.xml.match(/<w:b\/>/g)).toHaveLength(runs)
    expect(got.xml.match(/<w:sz w:val="18"\/>/g)).toHaveLength(runs)
  })

  const merge = p(field('MERGEFIELD Name', run('Ann')), run(' / '), field('MERGEFIELD City', run('Rome')))
  const alike = p(field('DATE', run('one')), run(' and '), field('DATE \\* MERGEFORMAT', run('two')))
  /** the footer `of`, written again as `text`: its dialog's text, and the instruction and result of each field written */
  const rewrite = async (of: string, text?: string) => {
    const d = await open(p(run('body')), {
      sectPr: '<w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="12240" w:h="15840"/>',
      files: { 'word/footer1.xml': `<w:ftr ${NS}>${of}</w:ftr>` },
      rels: '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
      types: '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
    })
    const got = (await d.client.call('docx.hf', text === undefined ? {} : { parts: { footer: [{ text }] } })) as HFSetResult
    const xml = await (await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob))).text('word/footer1.xml')
    const fields = [...xml.matchAll(/<w:instrText[^>]*>([^<]*)<[\s\S]*?<w:t[^>]*>([^<]*)</g)].map((m) => `${m[1].trim()}=${m[2]}`)
    return { shown: partOf(got.headers.footer).text, fields, xml }
  }

  test('fields of one name are told apart: taken out, swapped and copied, each is itself', async () => {
    const [name, city] = ['{MERGEFIELD Name}', '{MERGEFIELD City}']
    expect((await rewrite(merge)).shown).toBe(`${name} / ${city}`)
    expect((await rewrite(merge, ` / ${city}`)).fields).toEqual(['MERGEFIELD City=Rome'])
    expect((await rewrite(merge, `${city} / ${name}`)).fields).toEqual(['MERGEFIELD City=Rome', 'MERGEFIELD Name=Ann'])
    expect((await rewrite(merge, `${city}${city}`)).fields).toEqual(['MERGEFIELD City=Rome', 'MERGEFIELD City=Rome'])
  })

  test('two alike are numbered, and the one left is the one its token says', async () => {
    expect((await rewrite(alike)).shown).toBe('{DATE} and {DATE #2}')
    expect((await rewrite(alike, 'and {DATE #2}')).fields).toEqual(['DATE \\* MERGEFORMAT=two'])
    expect((await rewrite(alike, '{DATE} and')).fields).toEqual(['DATE=one'])
  })

  test('a token that is no field of the part is text', async () => {
    const got = await rewrite(merge, '{MERGEFIELD Street} {MERGEFIELD}')
    expect(got.fields).toEqual([])
    expect(got.xml).toContain('>{MERGEFIELD Street} {MERGEFIELD}<')
  })
})
