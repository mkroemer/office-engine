/** White space that counts in pasted HTML: `white-space`, the tabs of Word (#638) */
import { afterEach, describe, expect, test } from 'bun:test'
import { htmlToParas, parseHtml, fileParas, type PastedPara } from '../src/core/html'
import { bareDocx, para, table } from './docx-builder'
import { problems } from './docx-valid'
import { closeAll, open, textOf, zipOf } from './odt-check'

afterEach(closeAll)

const lines = (ps: PastedPara[]): string[] => ps.map((p) => (p.table ? p.table.map((r) => r.map((c) => lines(c.paras).join('/')).join('|')).join(';') : p.runs.map((r) => ('text' in r ? r.text : '')).join('')))
const read = (html: string, tables = true) => lines(htmlToParas(html, false, { tables, paste: true }))
const mail = (html: string) => lines(htmlToParas(html, false, { tables: true, layout: true }))

describe('white-space', () => {
  for (const [name, html, want] of [
    ['of a code editor: each line a block', '<div style="font-family: Consolas;white-space: pre;"><div>def add(a):</div><div><span>    </span><span>return</span><span> a</span></div><br><div>\tb  c</div></div>', ['def add(a):', '    return a', '', '\tb  c']],
    ['of a piece of text', '<p><span style="white-space:pre-wrap">Name:&#9;Alice&#9;Signed</span></p>', ['Name:\tAlice\tSigned']],
    ['spaces at both ends, and alone between two pieces', '<p><span style="white-space:pre-wrap">  a </span><span style="white-space:pre-wrap">  </span><b style="white-space:pre-wrap">b  </b></p>', ['  a   b  ']],
    ['line breaks; the last one ends the text', '<p style="white-space:pre-wrap">a\r\n  b\n</p><p>c</p>', ['a\n  b', 'c']],
    ['white space after the last line break is no line', '<pre>a\n   </pre><p>c</p>', ['a', 'c']],
    ['break-spaces, preserve, and with more words', '<p style="white-space:break-spaces">a  b</p><p style="white-space-collapse:preserve">a  b</p><p style="white-space: preserve nowrap">a  b</p><p style="WHITE-SPACE: PRE !important">a  b</p>', ['a  b', 'a  b', 'a  b', 'a  b']],
    ['the longhand of today’s browsers holds', '<p style="white-space:pre-wrap;white-space-collapse:collapse">a  b</p>', ['a b']],
    ['turned off inside', '<div style="white-space:pre"><p style="white-space:normal">a  b</p><p>a  b</p></div>', ['a b', 'a  b']],
    ['<pre> as before, now with the spaces it begins with', '<pre>  a\n    b</pre>', ['  a\n    b']],
    ['<pre> that says otherwise', '<pre style="white-space:normal">a  b</pre>', ['a b']],
    ['a tab in a span of its own (Safari)', '<p>a<span style="white-space:pre">\t</span>b</p>', ['a\tb']],
    ['nothing said, or something else', '<p>a  b\n\tc</p><p style="white-space:nowrap">a  b</p><p style="white-space:pre-line">a  b</p><p style="white-space:prefix">a  b</p>', ['a b c', 'a b', 'a b', 'a b']],
    ['the source laid out between blocks is no text', '<div style="white-space:pre-wrap">\n  <p>a</p>\n  <ul>\n    <li>\n      <p>b</p>\n    </li>\n  </ul>\n</div>', ['a', 'b']],
    ['a table starts anew', '<div style="white-space:pre"><table><tr><td>\n  a  b\n</td><td style="white-space:pre-wrap">a  b</td></tr></table></div>', ['a b|a  b']],
  ] as const)
    test(name, () => expect(read(html).filter((x, i, all) => x || (i && all[i - 1] === '    return a'))).toEqual([...want]))
  test('a mail and a file are read as before', () => {
    const html = '<div style="white-space:pre-wrap">a  b</div><p>a<span style="mso-tab-count:1">    </span>b</p><pre>  a  b</pre>'
    expect(mail(html).filter(Boolean)).toEqual(['a b', 'a b', 'a  b'])
    expect(lines(fileParas(parseHtml(html), { from: new Map() }))).toEqual(['a b', 'a b', 'a  b'])
  })
})

describe('the tabs of Word', () => {
  for (const [name, html, want] of [
    ['one', "<p class=MsoNormal>Name:<span style='mso-tab-count:1'>      </span>Alice</p>", 'Name:\tAlice'],
    ['several, in spaces that do not break', "<p>Name:<span\nstyle='color:red;mso-tab-count:3'>\u00a0\u00a0\u00a0 </span>Alice</p>", 'Name:\t\t\tAlice'],
    ['with dots, in a table of contents', "<p><a href='#_Toc1'>Start<span style='mso-tab-count:1 dotted'>.......... </span>3</a></p>", 'Start\t3'],
    ['first in the paragraph', "<p><span style='mso-tab-count:1'>      </span>Alice</p>", '\tAlice'],
    ['none, no number, or with words of its own', "<p>a<span style='mso-tab-count:0'> </span>b<span style='mso-tab-count:x'> </span>c<span style='mso-tab-count:1'>word</span></p>", 'a b cword'],
  ] as const)
    test(name, () => expect(read(html)).toEqual([want]))
})

describe('in the document', () => {
  const docx = async (body: string) => open(await bareDocx(body), {}, 'x.docx')
  test('copied and pasted in one document: the tabs and spaces are there, also in the saved file', async () => {
    const d = await docx('<w:p><w:r><w:t>Name:</w:t><w:tab/><w:t>Alice</w:t><w:tab/><w:t xml:space="preserve">Signed  twice</w:t></w:r></w:p>' + para('') + table([['']]) + para(''))
    const data: Record<string, string> = {}
    d.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: '0', o: 25 } }, { setData: (t: string, x: string) => (data[t] = x) } as unknown as DataTransfer, false)
    for (const pa of ['1', '2.0.0.0']) {
      const at = { pa, o: 0 }
      d.ed.pasteRich((d.ed.input.lastSel = { a: at, f: at }), { files: [], getData: (t: string) => data[t] ?? '' } as unknown as DataTransfer)
      await Bun.sleep(2)
      await d.settle()
    }
    const blob = (await d.client.call('save')) as Blob
    const xml = await (await zipOf(blob)).text('word/document.xml')
    expect([problems(xml), xml.match(/<w:tab\/>/g)?.length]).toEqual([[], 6])
    for (const x of [d, await open(blob, {}, 'again.docx')]) {
      expect(textOf(x.st.blocks[1] as never)).toBe('Name:\tAlice\tSigned  twice')
      expect(textOf((x.st.blocks[2] as { rows: { cells: { blocks: unknown[] }[] }[] }).rows[0].cells[0].blocks[0] as never)).toBe('Name:\tAlice\tSigned  twice')
    }
  })
})
