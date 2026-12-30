/** Lists that share a definition count together; one that sets a start of its own begins there once (#750) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { opDelete, opEnter } from '../src/react/edit/input'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'
import { closeAll, type Doc, open } from './odt-check'
import { odtFile } from './odt-builder'

afterEach(closeAll)

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const lvl = (l: number, text: string, extra = '') => `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>${extra}<w:lvlText w:val="${text}"/></w:lvl>`
const start = (l: number, n: number) => `<w:lvlOverride w:ilvl="${l}"><w:startOverride w:val="${n}"/></w:lvlOverride>`
const abstract = (id: number) => `<w:abstractNum w:abstractNumId="${id}">${lvl(0, '%1.')}${lvl(1, '%1.%2')}${lvl(2, '%1.%2.%3')}</w:abstractNum>`
/** a document with these lists of one definition (their overrides); `more`: definitions and lists besides */
const parts = (nums: string[], more = ''): DocxParts => ({
  rels: `<Relationship Id="rIdL" Type="${R}/numbering" Target="numbering.xml"/>`,
  types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
  files: { 'word/numbering.xml': wordPart('numbering', abstract(0) + (more.match(/<w:abstractNum .*<\/w:abstractNum>/)?.[0] ?? '') + nums.map((o, i) => `<w:num w:numId="${i + 1}"><w:abstractNumId w:val="0"/>${o}</w:num>`).join('') + more.replace(/<w:abstractNum .*<\/w:abstractNum>/, '')) },
})
/** items "list" or "list.level", named a, b, c… */
const items = (...at: string[]) =>
  at.map((x, i) => {
    const [num, l = '0'] = x.split('.')
    return `<w:p><w:pPr><w:numPr><w:ilvl w:val="${l}"/><w:numId w:val="${num}"/></w:numPr></w:pPr><w:r><w:t>${String.fromCharCode(97 + i)}</w:t></w:r></w:p>`
  }).join('')
const marks = (blocks: Block[]): string[] => blocks.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => marks(c.blocks))) : b.t === 'p' && b.marker ? [b.marker.text] : []))
const docx = async (nums: string[], ...at: string[]) => open(await bareDocx(items(...at), parts(nums)), {}, 'x.docx')
const numbers = async (nums: string[], ...at: string[]) => marks((await docx(nums, ...at)).st.blocks).join(' ')

describe('a list that restarts (#750)', () => {
  test('the lists of one definition count together from there', async () => {
    expect(await numbers(['', start(0, 1)], '1', '1', '2', '1', '2')).toBe('1. 2. 1. 2. 3.')
    expect(await numbers(['', start(0, 5)], '1', '2', '2', '1')).toBe('1. 5. 6. 7.')
  })
  test('each list restarts once, and one that is first begins at its start', async () => {
    expect(await numbers(['', start(0, 1), start(0, 1)], '1', '1', '2', '2', '3', '2', '1')).toBe('1. 2. 1. 2. 1. 2. 3.')
    expect(await numbers([start(0, 3), ''], '1', '2', '1')).toBe('3. 4. 5.')
  })
  test('an item of a lower level restarts below the number it stands under', async () => {
    const all = start(0, 1) + start(1, 1) + start(2, 1)
    expect(await numbers(['', all], '1', '1', '1.1', '1.1', '2.1', '2.1', '1')).toBe('1. 2. 2.1 2.2 2.1 2.2 3.')
    // the level above restarts at its own first item of the list, and what is below counts from the start again
    expect(await numbers(['', all], '1', '1', '2.1', '2', '2.1')).toBe('1. 2. 2.1 1. 1.1')
    // at the beginning of the text there is no number to stand under
    expect(await numbers([all], '1.1', '1', '1.1')).toBe('1.1 2. 2.1')
  })
  test('lists of other definitions do not count along', async () => {
    const d = await open(await bareDocx(items('1', '1', '2', '3', '1', '3'), parts(['', start(0, 1)], abstract(1) + '<w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>')), {}, 'x.docx')
    expect(marks(d.st.blocks)).toEqual(['1.', '2.', '1.', '1.', '2.', '2.'])
  })
  test('edited: the item that restarts deleted, Undo, Enter in it; the saved file opens with the same numbers', async () => {
    const d = await docx(['', start(0, 1)], '1', '1', '2', '1', '2')
    const same = async (want: string) => {
      await d.settle()
      expect(marks(d.st.blocks).join(' ')).toBe(want)
      expect(marks((await open(await d.client.call('save'), {}, 'y.docx')).st.blocks).join(' ')).toBe(want)
    }
    opDelete(d.ed, { a: { pa: '1', o: 1 }, f: { pa: '2', o: 1 } })
    // (the next item of that list restarts)
    await same('1. 2. 3. 1.')
    d.ed.undo()
    await same('1. 2. 1. 2. 3.')
    opEnter(d.ed, d.select('c', 1))
    await same('1. 2. 1. 2. 3. 4.')
  })
})

describe('files converted: lists that count apart still do (#750)', () => {
  const same = async (d: Doc, want: string) => {
    expect(marks(d.st.blocks).join(' ')).toBe(want)
    // (as a Word document too)
    const blob = await d.client.call('save')
    if (await blob.slice(0, 2).text() === 'PK') expect(marks((await open(blob, {}, 'y.docx')).st.blocks).join(' ')).toBe(want)
  }
  const html = (body: string) => open(new Blob([`<html><body>${body}</body></html>`]), {}, 'x.html')
  test('HTML: a list in a table in an item, lists after one another, a list in an item', async () => {
    await same(await html('<ol><li>a</li><li>b<table><tr><td><ol><li>x</li><li>y</li><li>z</li></ol></td></tr></table></li><li>c</li></ol>'), '1. 2. 1. 2. 3. 3.')
    await same(await html('<ol><li>a</li><li>b</li></ol><p>t</p><ol start="4"><li>c</li></ol><ol><li>d</li></ol>'), '1. 2. 4. 1.')
    await same(await html('<ol><li>a<ol><li>x</li><li>y</li></ol></li><li>b<ol><li>z</li></ol></li><li>c</li></ol>'), '1. 1. 2. 2. 1. 3.')
  })
  test('Markdown: a list in an item, one in a quote in an item', async () => {
    const md = (s: string) => open(new Blob([s]), {}, 'x.md')
    const numbers = async (s: string) => marks((await md(s)).st.blocks).join(' ')
    expect(await numbers('1. a\n   1. x\n   2. y\n2. b\n   1. z\n3. c\n')).toBe('1. a. b. 2. a. 3.')
    expect(await numbers('1. a\n2. b\n\n   > 1. q\n   > 2. r\n   > 3. s\n\n3. c\n')).toBe('1. 2. a. b. c. 3.')
  })
  test('OpenDocument: a list that goes on after another of the same style', async () => {
    const style = '<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/><text:list-level-style-number text:level="2" style:num-format="1" style:num-suffix="." text:display-levels="2"/></text:list-style>'
    const li = (x: string) => `<text:list-item><text:p>${x}</text:p></text:list-item>`
    const list = (id: string, body: string, attrs = '') => `<text:list xml:id="${id}" text:style-name="L"${attrs}>${body}</text:list>`
    const file = async (native: boolean) => open(await odtFile({ auto: style, body: list('A', li('a') + li('b')) + list('B', li('c')) + list('C', li('d'), ' text:continue-list="A"') + list('D', li('e'), ' text:continue-list="B"') }), { nativeOdf: native }, 'x.odt')
    for (const native of [false, true]) expect(marks((await file(native)).st.blocks)).toEqual(['1.', '2.', '1.', '3.', '2.'])
    await same(await file(false), '1. 2. 1. 3. 2.')
  })
  describe('OpenDocument: an item with a start value (review of #953)', () => {
    const FMT = [(n: number) => `${n}`, (n: number) => String.fromCharCode(96 + n), (n: number) => ' i ii iii iv v vi vii viii ix x xi xii xiii xiv xv'.split(' ')[n]]
    const styled = (starts: number[]) => `<text:list-style style:name="L">${starts.map((n, i) => `<text:list-level-style-number text:level="${i + 1}" style:num-format="${'1ai'[i]}" style:num-suffix="." text:start-value="${n}" text:display-levels="${i + 1}"/>`).join('')}</text:list-style>`
    const item = (sv?: number, inner = '') => `<text:list-item${sv === undefined ? '' : ` text:start-value="${sv}"`}><text:p>x</text:p>${inner && `<text:list>${inner}</text:list>`}</text:list-item>`
    const list = (id: string, body: string, from?: string) => `<text:list xml:id="${id}" text:style-name="L"${from ? ` text:continue-list="${from}"` : ''}>${body}</text:list>`
    const shown = async (body: string, starts = [1, 1, 1]) => {
      const out: string[] = []
      for (const nativeOdf of [false, true]) out.push(marks((await open(await odtFile({ auto: styled(starts), body }), { nativeOdf }, 'x.odt')).st.blocks).join(' '))
      expect(out[1]).toBe(out[0])
      return out[0]
    }
    test('in a list in an item: the outer list goes on', async () => {
      const body = list('A', item(undefined, item(4) + item()) + item() + item())
      expect(await shown(body)).toBe('1. 1.d. 1.e. 2. 3.')
      await same(await open(await odtFile({ auto: styled([1, 1, 1]), body }), {}, 'x.odt'), '1. 1.d. 1.e. 2. 3.')
    })
    test('it is for that item: below the next one the list begins at the start of its style', async () => {
      expect(await shown(list('A', item(undefined, item() + item(4, item(3) + item())) + item(undefined, item(undefined, item()) + item())))).toBe('1. 1.a. 1.d. 1.d.iii. 1.d.iv. 2. 2.a. 2.a.i. 2.b.')
      expect(await shown(list('A', item(undefined, item(4)) + item(undefined, item())), [1, 2, 1])).toBe('1. 1.d. 2. 2.b.')
    })
    test('two lists that go on from one: as one list by its id, or each from where that was', async () => {
      const [a, b, c] = [list('A', item() + item()), list('B', item(7) + item(), 'A'), list('C', item(undefined, item()) + item(), 'A')]
      expect(await shown(a + b + c)).toBe('1. 2. 7. 8. 9. 9.a. 10.')
      expect(await shown(a + b.replace('text:continue-list="A"', 'text:continue-numbering="true"') + c)).toBe('1. 2. 7. 8. 3. 3.a. 4.')
    })
    test('random lists show what counting them item by item gives', async () => {
      let seed = 7
      const rnd = (n: number) => ((seed = (seed * 1103515245 + 12345) % 2147483648), Math.floor((seed / 2147483648) * n))
      for (let round = 0; round < 60; round++) {
        const starts = [0, 1, 2].map(() => (rnd(3) ? 1 : 1 + rnd(4)))
        const want: string[] = []
        const items = (c: number[], l: number): string =>
          Array.from({ length: 1 + rnd(4) }, () => {
            const sv = rnd(3) ? undefined : 1 + rnd(8)
            c[l] = sv ?? (c.length > l ? c[l] + 1 : starts[l])
            c.length = l + 1
            want.push(c.map((n, k) => FMT[k](n) + '.').join(''))
            return item(sv, l < 2 && !rnd(2) ? items(c, l + 1) : '')
          }).join('')
        const lists: number[][] = []
        const body = Array.from({ length: 1 + rnd(4) }, (_, i) => {
          const from = i && !rnd(2) ? rnd(i) : undefined
          lists.push(from === undefined ? [] : lists[from])
          return list(`L${i}`, items(lists[i], 0), from === undefined ? undefined : `L${from}`)
        }).join('')
        expect(`${round}: ${await shown(body, starts)}`).toBe(`${round}: ${want.join(' ')}`)
      }
    })
  })
  test('RTF: old numbering that begins at 5, then one that begins at 1', async () => {
    const pn = (n: number, x: string) => String.raw`\pard{\*\pn\pnlvlbody\pndec\pnstart${n}{\pntxta .}}` + x + String.raw`\par`
    const d = await open(new Blob([String.raw`{\rtf1\ansi ` + pn(5, 'a') + pn(5, 'b') + String.raw`\pard t\par` + pn(1, 'c') + pn(1, 'd') + '}']), {}, 'x.rtf')
    expect(marks(d.st.blocks)).toEqual(['5.', '6.', '1.', '2.'])
  })
})
