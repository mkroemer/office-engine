/** What Track changes records for edits made through the editor: only what the edit changed (#630 #631), paragraph marks too (#770). */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { docxToMarkdown, docxToText } from '../src/react/file/text'
import type { RRun } from '../src/react/edit/rich'
import { findAll } from '../src/core/find'
import { runsText } from '../src/react/edit/rich'
import { bareDocx } from './docx-builder'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, zipOf } from './odt-check'

afterEach(closeAll)

const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const BY = 'w:author="Alice" w:date="2026-10-01T09:00:00Z"'
const del = (x: string, id = 1) => `<w:del w:id="${id}" ${BY}><w:r><w:delText xml:space="preserve">${x}</w:delText></w:r></w:del>`
const ins = (x: string, id = 2) => `<w:ins w:id="${id}" ${BY}>${t(x)}</w:ins>`
const docx = async (...paras: string[]) => {
  const d = await open(await bareDocx(paras.map((p) => `<w:p>${p}</w:p>`).join('')), {}, 'test.docx')
  d.ed.setTracking(true)
  return d
}
/** each paragraph, its changes as [+ins] / [-del] */
const shown = (d: Doc) =>
  d.st.blocks
    .filter((b): b is Paragraph => b.t === 'p')
    .map((p) => p.runs.map((r) => (r.tc ? `[${r.tc.k === 'ins' ? '+' : '-'}${'text' in r ? r.text : r.t}]` : r.t === 'text' ? r.text : '^')).join(''))
const documentXml = async (d: Doc) => (await zipOf(await d.client.call('save'))).text('word/document.xml')

/** Find and Replace all, as the view does it: from the last match */
const replaceAll = (d: Doc, q: string, by: string) => {
  const found = d.st.blocks.flatMap((b, i) => (b.t === 'p' ? findAll(runsText(b.runs as RRun[]), q, 100).map(([a, b]) => ({ pa: String(i), a, b })) : []))
  for (const m of found.reverse()) opInsert(d.ed, { a: { pa: m.pa, o: m.a }, f: { pa: m.pa, o: m.b } }, by)
}

describe('a command that changes no text leaves no mark (#630)', () => {
  const commands: [string, (d: Doc) => void][] = [
    ['a comment', (d) => expect(d.ed.markComment('c1', d.ed.commentRange()!)).toBe(true)],
    ['bold', (d) => d.ed.toggle('b')],
    ['justify', (d) => d.ed.setPara({ align: 'justify' }, { align: 'justify' })],
    ['indent', (d) => d.ed.indent(1)],
    ['a list', (d) => d.ed.toggleList('bullet')],
  ]
  for (const [name, run] of commands) {
    test(`${name}: nothing is struck out, and what another had deleted stays deleted`, async () => {
      const d = await docx(t('Pay within ') + del('30') + ins('15') + t(' days of the invoice.'))
      d.select('Pay', 4, 21)
      run(d)
      await d.settle()
      expect(shown(d).join('')).toBe('Pay within [-30][+15] days of the invoice.')
      const xml = await documentXml(d)
      expect(xml.match(/<w:del /g)).toHaveLength(1)
      expect(xml.match(/<w:ins /g)).toHaveLength(1)
      d.ed.review(true, true)
      await d.settle()
      expect(shown(d).join('')).toBe('Pay within 15 days of the invoice.')
    })
  }

  test('justify on two paragraphs, then Reject all: the two are still two', async () => {
    const d = await docx(t('First clause.'), t('Second clause.'))
    d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '1', o: 14 } }
    d.ed.setPara({ align: 'justify' }, { align: 'justify' })
    await d.settle()
    expect(d.ed.changeCount()).toBe(0)
    d.ed.review(false, true)
    await d.settle()
    expect(shown(d)).toEqual(['First clause.', 'Second clause.'])
  })

  test('a paragraph with a picture or note reference in the selection', async () => {
    const d = await docx(t('One') + '<w:r><w:footnoteReference w:id="1"/></w:r>' + t(' two'))
    d.select('One')
    d.ed.toggle('i')
    await d.settle()
    expect(d.ed.changeCount()).toBe(0)
  })
})

describe('an edit away from the caret is marked where it is made (#631)', () => {
  for (const [name, text, want] of [
    ['two matches', 'Alice pays the price and Alice signs', '[-Alice][+Bob] pays the price and [-Alice][+Bob] signs'],
    ['three matches', 'Alice pays and Alice signs and Alice leaves', '[-Alice][+Bob] pays and [-Alice][+Bob] signs and [-Alice][+Bob] leaves'],
  ]) {
    test(`Replace all with the caret in another paragraph, ${name}`, async () => {
      const d = await docx(t(text), t('End'))
      d.select('End', 0)
      replaceAll(d, 'Alice', 'Bob')
      await d.settle()
      expect(shown(d)).toEqual([want, 'End'])
      d.ed.review(true, true)
      await d.settle()
      expect(shown(d)).toEqual([text.replaceAll('Alice', 'Bob'), 'End'])
    })
  }

  test('Replace all with a note reference between the matches: Reject all gives the original back', async () => {
    const d = await docx(t('Alice pays the price') + '<w:r><w:footnoteReference w:id="1"/></w:r>' + t(' and Alice signs'), t('End'))
    d.select('End', 0)
    replaceAll(d, 'Alice', 'Bob')
    await d.settle()
    d.ed.review(false, true)
    await d.settle()
    expect(shown(d)).toEqual(['Alice pays the price^ and Alice signs', 'End'])
  })

  // what an input method does: the composed text replaces the selection the composition started on, and the caret
  // the page shows is behind it by then
  for (const [name, after, o, text, want] of [
    ['before a word', ' total within ten days', 7, ' full', 'Pay the[+ full] total within ten days'],
    ['before a note', ' within ten days', 13, ' soon', 'Pay the total[+ soon]^ within ten days'],
  ] as const) {
    test(`composed text ${name}`, async () => {
      const d = await docx(name === 'before a note' ? t('Pay the total') + '<w:r><w:footnoteReference w:id="1"/></w:r>' + t(after) : t('Pay the' + after))
      const sel = d.select('Pay', o)
      const caret = { a: { pa: '0', o: o + text.length }, f: { pa: '0', o: o + text.length } }
      Object.defineProperty(d.ed.input, 'caret', { get: () => caret })
      opInsert(d.ed, sel, text, { remount: true })
      await d.settle()
      expect(shown(d)).toEqual([want])
    })
  }

  test('deleted text that is put in is not made new', async () => {
    const d = await docx(t('a word'))
    opInsertRuns(d.ed, d.select('a ', 2), [[{ t: 'text', text: 'old ', s: {}, tc: { k: 'del', author: 'Alice' } } as RRun]])
    await d.settle()
    expect(shown(d)).toEqual(['a [-old ]word'])
  })
})

/** each paragraph, `¶+` / `¶-` after one whose mark is a tracked change */
const marked = (d: Doc) => {
  const text = shown(d)
  return d.st.blocks.filter((b): b is Paragraph => b.t === 'p').map((p, i) => text[i] + (p.end ? `¶${p.end.k === 'ins' ? '+' : '-'}` : ''))
}
/** the caret where the last edit left it */
const caret = (d: Doc) => (d.ed.input.lastSel = d.ed.pendingSel ?? d.ed.input.lastSel)!
const press = async (d: Doc, op: typeof opBackspace) => {
  op(d.ed, caret(d))
  await d.settle()
}
const reopened = async (d: Doc) => open(await d.client.call('save'), {}, 'again.docx')
/** the text of the paragraphs after Accept all or Reject all of the saved file */
const decided = async (d: Doc, accept: boolean) => {
  const again = await reopened(d)
  again.ed.review(accept, true)
  await again.settle()
  expect(again.ed.changeCount()).toBe(0)
  return shown(await reopened(again))
}

describe('Enter and joining paragraphs are marked (#770)', () => {
  const MARK = (tag: string) => new RegExp(`<w:pPr><w:rPr><w:${tag} w:id="\\d+" w:author="Me" w:date="[^"]+" w16du:dateUtc="[^"]+"/></w:rPr></w:pPr>`)

  test('Enter writes the mark as inserted; the file read again is accepted and rejected', async () => {
    const d = await docx(t('Alpha'))
    d.select('Alpha', 2)
    await press(d, opEnter)
    expect(marked(d)).toEqual(['Al¶+', 'pha'])
    expect(d.ed.changeCount()).toBe(1)
    expect(await documentXml(d)).toMatch(MARK('ins'))
    expect(marked(await reopened(d))).toEqual(['Al¶+', 'pha'])
    expect(await decided(d, true)).toEqual(['Al', 'pha'])
    expect(await decided(d, false)).toEqual(['Alpha'])
  })

  test('Backspace at a paragraph start keeps both, the mark deleted', async () => {
    const d = await docx(t('Alpha'), t('Beta'))
    d.select('Beta', 0)
    await press(d, opBackspace)
    expect(marked(d)).toEqual(['Alpha¶-', 'Beta'])
    expect(caret(d).a).toEqual({ pa: '0', o: 5 })
    expect(await documentXml(d)).toMatch(MARK('del'))
    // (again: the letter before the mark)
    await press(d, opBackspace)
    expect(marked(d)).toEqual(['Alph[-a]¶-', 'Beta'])
    expect(await decided(d, true)).toEqual(['AlphBeta'])
    expect(await decided(d, false)).toEqual(['Alpha', 'Beta'])
  })

  test('Delete at a paragraph end, and on past the deleted mark', async () => {
    const d = await docx(t('Alpha'), t('Beta'))
    d.select('Alpha', 5)
    await press(d, opDeleteForward)
    expect(caret(d).a).toEqual({ pa: '1', o: 0 })
    await press(d, opDeleteForward)
    expect(marked(d)).toEqual(['Alpha¶-', '[-B]eta'])
  })

  test('a mark of my own goes for good', async () => {
    const d = await docx(t('Alpha'))
    d.select('Alpha', 2)
    await press(d, opEnter)
    await press(d, opBackspace)
    expect(marked(d)).toEqual(['Alpha'])
    expect(d.ed.changeCount()).toBe(0)
    expect(await documentXml(d)).not.toMatch(/<w:(ins|del) /)
  })

  test('Enter in an empty paragraph, at the start and at the end', async () => {
    for (const [text, o, want] of [['', 0, ['¶+', '']], ['ab', 0, ['¶+', 'ab']], ['ab', 2, ['ab¶+', '']]] as const) {
      const d = await docx(text && t(text))
      d.select(text, o)
      await press(d, opEnter)
      expect(marked(d)).toEqual([...want])
      expect(await decided(d, false)).toEqual([text])
    }
  })

  test('a selection over paragraphs, deleted or typed over', async () => {
    for (const typed of ['', 'X']) {
      const d = await docx(t('one'), t('two'), t('three'))
      d.ed.input.lastSel = { a: { pa: '0', o: 1 }, f: { pa: '2', o: 2 } }
      if (typed) opInsert(d.ed, d.ed.input.lastSel, typed)
      else opDelete(d.ed, d.ed.input.lastSel)
      await d.settle()
      // (what is typed stands where the selection began: the paragraph it is in is that one, with its look)
      expect(marked(d)).toEqual([`o${typed && '[+X]'}[-ne]¶-`, '[-two]¶-', '[-th]ree'])
      expect(await decided(d, true)).toEqual([`o${typed}ree`])
      expect(await decided(d, false)).toEqual(['one', 'two', 'three'])
      d.ed.undo()
      await d.settle()
      expect(marked(d)).toEqual(['one', 'two', 'three'])
      d.ed.redo()
      await d.settle()
      expect(await decided(d, false)).toEqual(['one', 'two', 'three'])
    }
  })

  test('lines pasted are inserted with their marks', async () => {
    const d = await docx(t('ab'), t('cd'))
    d.select('ab', 1)
    opInsert(d.ed, caret(d), 'x\ny\nz')
    await d.settle()
    expect(marked(d)).toEqual(['a[+x]¶+', '[+y]¶+', '[+z]b', 'cd'])
    expect(await decided(d, false)).toEqual(['ab', 'cd'])
    expect(await decided(d, true)).toEqual(['ax', 'y', 'zb', 'cd'])
  })

  test('in a table cell', async () => {
    const cell = (x: string) => `<w:tc><w:p>${t(x)}</w:p></w:tc>`
    const d = await open(await bareDocx(`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell('Alpha')}</w:tr></w:tbl><w:p/>`), {}, 'test.docx')
    d.ed.setTracking(true)
    const inCell = (x: Doc) => (x.st.blocks[0] as Table).rows[0].cells[0].blocks.map((b) => (b as Paragraph).runs.map((r) => ('text' in r ? r.text : '')).join('') + ((b as Paragraph).end ? '¶' : ''))
    d.select('Alpha', 2)
    await press(d, opEnter)
    expect(inCell(d)).toEqual(['Al¶', 'pha'])
    const again = await reopened(d)
    expect(inCell(again)).toEqual(['Al¶', 'pha'])
    again.ed.review(false, true)
    await again.settle()
    expect(inCell(await reopened(again))).toEqual(['Alpha'])
  })

  test('the change at the caret, and a step to it', async () => {
    const d = await docx(t('Alpha'), t('Beta'))
    d.select('Beta', 0)
    await press(d, opBackspace)
    d.select('Beta', 2)
    d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    expect(d.ed.gotoChange(1)).toBe(true)
    expect(d.ed.pendingSel).toEqual({ a: { pa: '0', o: 5 }, f: { pa: '1', o: 0 } })
    expect(d.ed.review(true)).toBe(1)
    await d.settle()
    expect(marked(d)).toEqual(['AlphaBeta'])

    const e = await docx(t('Alpha'), t('Beta'))
    e.select('Beta', 0)
    await press(e, opBackspace)
    caret(e)
    expect(e.ed.review(false)).toBe(1)
    await e.settle()
    expect(marked(e)).toEqual(['Alpha', 'Beta'])
  })

  test('marks of a file from Word, one a deletion of an inserted one', async () => {
    const mark = `<w:pPr><w:rPr><w:ins w:id="7" ${BY}/><w:del w:id="8" ${BY}/></w:rPr></w:pPr>`
    for (const accept of [true, false]) {
      const d = await docx(mark + t('one'), t('two'))
      expect((d.st.blocks[0] as Paragraph).end).toMatchObject({ k: 'del', author: 'Alice', ins: { k: 'ins' } })
      opInsert(d.ed, d.select('two', 3), '!')
      opInsert(d.ed, d.select('one', 0), '>')
      await d.settle()
      expect(await documentXml(d)).toContain(`<w:ins w:id="7" ${BY}/><w:del w:id="8" ${BY}/>`)
      d.ed.review(accept, true)
      await d.settle()
      expect(shown(d)).toEqual([accept ? '>onetwo!' : 'onetwo'])
    }
  })

  test('a download reads a deleted mark as joined', async () => {
    const d = await docx(t('Alpha'), t('Beta'))
    d.select('Beta', 0)
    await press(d, opBackspace)
    expect(docxToText(d.st.blocks).trim()).toBe('AlphaBeta')
  })

  test('random edits: Reject all gives the original, Accept all what they give with Track changes off', async () => {
    let seed = 1
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const original = ['Alpha beta', 'Gamma', '', 'delta epsilon']
    for (let run = 0; run < 150; run++) {
      seed = run * 977 + 13
      const docs = [await docx(...original.map((x) => x && t(x))), await docx(...original.map((x) => x && t(x)))]
      docs[1].ed.setTracking(false)
      const [on, off] = docs
      const log: string[] = []
      for (let step = 0; step < 8; step++) {
        // (a place in the document as it reads: the tracked one has the deleted text too)
        const lines = (await live(off)).map((l) => l.length)
        const a = [rnd(lines.length), 0]
        a[1] = rnd(lines[a[0]] + 1)
        const b = rnd(3) ? a : [rnd(lines.length), 0]
        if (b !== a) b[1] = rnd(lines[b[0]] + 1)
        const [s, e] = [a, b].sort((x, y) => x[0] - y[0] || x[1] - y[1])
        const kind = rnd(4)
        log.push(`${['type', 'enter', 'backspace', 'delete'][kind]} ${s}..${e}`)
        for (const d of docs) {
          const caret = s[0] === e[0] && s[1] === e[1]
          const from = place(d, s, caret ? kind === 3 : true)
          const sel = { a: from, f: caret ? from : place(d, e, false) }
          d.ed.input.lastSel = sel
          if (kind === 0) opInsert(d.ed, sel, 'xy')
          else if (kind === 1) opEnter(d.ed, sel)
          else if (kind === 2) opBackspace(d.ed, sel)
          else opDeleteForward(d.ed, sel)
          await d.settle()
        }
        expect([log, await live(on)]).toEqual([log, await live(off)])
      }
      expect([log, await decided(on, false)]).toEqual([log, original])
      expect([log, await decided(on, true)]).toEqual([log, shown(await reopened(off))])
      // and undone, step by step, the original
      while (on.ed.canUndo) {
        on.ed.undo()
        await on.settle()
      }
      expect([log, marked(on)]).toEqual([log, original])
      closeAll()
    }
  }, 120_000)
})

/** the paragraphs as they read with the changes accepted */
const live = async (d: Doc) => docxToText(d.st.blocks).replace(/\n$/, '').split('\n')
/**
 * The place `[line, offset]` of what reads accepted, in a document that may hold deleted text and marks. Deleted text
 * between two such places: `after` it, where a key that goes forward starts
 */
const place = (d: Doc, [line, o]: number[], after: boolean) => {
  let n = 0
  let at = 0
  for (const [i, b] of (d.st.blocks as Paragraph[]).entries()) {
    let k = 0
    for (const r of b.runs as RRun[]) {
      // (the earliest of them for a key that goes back: before the deleted text a line starts with)
      if (!after && n === line && o === at) return { pa: String(i), o: k }
      const len = r.t === 'text' ? r.text!.length : 1
      if ((r as { tc?: { k: string } }).tc?.k !== 'del') {
        if (n === line && (after ? o < at + len : o <= at + len)) return { pa: String(i), o: k + o - at }
        at += len
      }
      k += len
    }
    if (!after && n === line && o === at) return { pa: String(i), o: k }
    if ((b as Paragraph).end?.k !== 'del') {
      if (n === line) return { pa: String(i), o: k }
      n++
      at = 0
    }
  }
  throw new Error(`no place ${line},${o}`)
}

test('a file saved with marked paragraph marks is what the format allows', async () => {
  const d = await docx(t('one'), t('two'), t('three'))
  d.ed.input.lastSel = { a: { pa: '0', o: 1 }, f: { pa: '2', o: 2 } }
  opDelete(d.ed, d.ed.input.lastSel)
  await d.settle()
  opEnter(d.ed, { a: { pa: '2', o: 4 }, f: { pa: '2', o: 4 } })
  d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 1 } }
  d.ed.toggle('b')
  await d.settle()
  expect(problems(await documentXml(d))).toEqual([])
})

describe('what an accepted or rejected mark leaves, page breaks and looks included', () => {
  const BR = '<w:r><w:br w:type="page"/></w:r>'
  const styles = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
  const p = (c: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${c}</w:p>`
  const HEAD = '<w:pStyle w:val="Heading1"/>'
  const file = async (body: string, tracking = true) => {
    const d = await open(await bareDocx(body, { styles }), {}, 'test.docx')
    d.ed.setTracking(tracking)
    return d
  }
  /** each paragraph of the saved file: `H:` a heading, `B:` with a page break before it, `|` a page break in its text */
  const saved = async (d: Doc) =>
    (await documentXml(d))
      .split('</w:p>')
      .slice(0, -1)
      .map((x) => (x.includes('Heading1') ? 'H:' : '') + (/<w:pageBreakBefore\/>/.test(x) ? 'B:' : '') + [...x.matchAll(/<w:br w:type="page"\/>|<w:(?:t|delText)(?: [^>]*)?>([^<]*)</g)].map((m) => m[1] ?? '|').join(''))
  /** the file read again, then Accept all or Reject all */
  const decided = async (d: Doc, accept: boolean) => {
    const again = await open(await d.client.call('save'), {}, 'again.docx')
    again.ed.review(accept, true)
    await again.settle()
    expect(again.ed.changeCount()).toBe(0)
    return saved(again)
  }
  const at = (d: Doc, pa: string, o: number, f = pa, fo = o) => (d.ed.input.lastSel = { a: { pa, o }, f: { pa: f, o: fo } })

  test('a deleted mark after a page break at the end: the text stays in its order, once', async () => {
    const d = await file(p(t('before') + BR, `<w:rPr><w:del w:id="1" ${BY}/></w:rPr>`) + p(t('Next')) + p(t('Last')), false)
    d.ed.review(true, true)
    await d.settle()
    expect(await saved(d)).toEqual(['before|Next', 'Last'])
    const mine = await file(p(t('before') + BR) + p(t('Next')) + p(t('Last')))
    opBackspace(mine.ed, at(mine, '2', 0))
    await mine.settle()
    expect(await decided(mine, true)).toEqual(['before|Next', 'Last'])
  })

  test('Enter at the start of the text after a page break, Reject all: once', async () => {
    const d = await file(p(t('Alpha')) + p(t('Beta') + BR + t('tail')) + p(t('Gamma')))
    opEnter(d.ed, at(d, '2', 0))
    await d.settle()
    expect(await decided(d, false)).toEqual(['Alpha', 'Beta|tail', 'Gamma'])
    d.ed.review(false, true)
    await d.settle()
    expect(await saved(d)).toEqual(['Alpha', 'Beta|tail', 'Gamma'])
  })

  test('Enter at the end of a paragraph that ends in a page break, Reject all: no empty one', async () => {
    const d = await file(p(t('Beta') + BR) + p(t('Gamma')))
    opEnter(d.ed, at(d, '1', 0))
    await d.settle()
    expect(await decided(d, false)).toEqual(['Beta|', 'Gamma'])
  })

  for (const [name, edit] of [
    ['Enter', (d: Doc) => opEnter(d.ed, d.ed.input.lastSel!)],
    ['lines pasted', (d: Doc) => opInsert(d.ed, d.ed.input.lastSel!, 'a\nb')],
  ] as const) {
    test(`${name} over a selection that ends at the start of a heading, Reject all: the heading is one`, async () => {
      const d = await file(p(t('one')) + p(t('Chapter two'), HEAD) + p(t('z')))
      at(d, '0', 1, '1', 0)
      edit(d)
      await d.settle()
      expect(await decided(d, false)).toEqual(['one', 'H:Chapter two', 'z'])
    })
  }

  test('Enter before a paragraph that starts a page, Reject all: it still does', async () => {
    const d = await file(p(t('Alpha')) + p(t('Gamma'), '<w:pageBreakBefore/>'))
    opEnter(d.ed, at(d, '1', 0))
    await d.settle()
    expect(await decided(d, false)).toEqual(['Alpha', 'B:Gamma'])
  })

  for (const [name, all] of [
    ['Reject all', true],
    ['Reject of the selection', false],
  ] as const) {
    test(`paragraphs inserted before one that starts a page, ${name}: it still does`, async () => {
      const mark = (x: string) => p(ins(x), `<w:rPr><w:ins w:id="7" ${BY}/></w:rPr>`)
      const chapter = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style>'
      for (const pPr of ['<w:pageBreakBefore/><w:jc w:val="center"/>', HEAD]) {
        const body = p(t('Alpha')) + mark('new') + (all ? mark('more') : '') + p(t('Gamma'), pPr) + p(t('Last'))
        const d = await open(await bareDocx(body, { styles: chapter }), {}, 'test.docx')
        const gamma = (await documentXml(d)).match(/<w:p>(?:(?!<w:p>).)*Gamma.*?<\/w:p>/)![0]
        at(d, '1', 0, '2', 0)
        d.ed.review(false, all)
        await d.settle()
        const xml = await documentXml(d)
        expect(xml).toContain(gamma)
        expect(await saved(d)).toHaveLength(3)
        expect(d.st.blocks.map((b) => !!(b as Paragraph).pb)).toEqual([false, true, false])
        d.ed.undo()
        await d.settle()
        expect(await saved(d)).toHaveLength(all ? 5 : 4)
        d.ed.redo()
        await d.settle()
        expect(await documentXml(d)).toBe(xml)
      }
    })
  }

  for (const [where, pa, o] of [['in a paragraph', '1', 2], ['at the start of one that starts a page', '2', 0], ['at the end of one', '1', 5]] as const) {
    test(`Insert page break ${where} is a break in the text that a reject takes out`, async () => {
      const body = p(t('First')) + p(t('Alpha'), '<w:jc w:val="center"/>') + p(t('Gamma'), '<w:pageBreakBefore/>')
      const d = await file(body)
      const before = await saved(d)
      const xml = await documentXml(d)
      at(d, pa, o)
      d.ed.insertPageBreak()
      await d.settle()
      const written = await documentXml(d)
      // as Word writes it: the break and the paragraph mark after it inserted, and no property that no change says
      expect(written).toMatch(/<w:p>(?:(?!<\/w:p>).)*<w:rPr><w:ins [^>]*\/><\/w:rPr><\/w:pPr>(?:(?!<\/w:p>).)*<w:ins [^>]*><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:br w:type="page"\/><\/w:r><\/w:ins><\/w:p>/)
      expect(written.split('<w:pageBreakBefore/>')).toHaveLength(2)
      expect(d.st.blocks).toHaveLength(5)
      const again = await d.client.call('save')
      d.ed.undo()
      await d.settle()
      expect(await documentXml(d)).toBe(xml)
      const r = await open(again, {}, 'again.docx')
      r.ed.review(false, true)
      await r.settle()
      expect(await saved(r)).toEqual(before)
      expect((await documentXml(r)).split('<w:pageBreakBefore/>')).toHaveLength(2)
      const a = await open(again, {}, 'again.docx')
      a.ed.review(true, true)
      await a.settle()
      expect(await documentXml(a)).toContain('<w:br w:type="page"/></w:r></w:p>')
      expect(await documentXml(a)).not.toContain('<w:ins ')
    })
  }

  test('a page break just inserted goes without a trace with a deletion over it', async () => {
    const d = await file(p(t('Alpha')) + p('') + p(t('Gamma')))
    at(d, '1', 0)
    d.ed.insertPageBreak()
    await d.settle()
    opDelete(d.ed, at(d, '0', 3, '4', 2))
    await d.settle()
    expect(await documentXml(d)).not.toMatch(/pageBreakBefore|w:br /)
  })

  test('a download reads a deleted heading line as Accept all does', async () => {
    const d = await file(p(t('Old heading'), HEAD) + p(t('body text')))
    opDelete(d.ed, at(d, '0', 0, '1', 0))
    await d.settle()
    const tracked = docxToMarkdown(d.st.blocks)
    d.ed.review(true, true)
    await d.settle()
    expect(tracked).toBe(docxToMarkdown(d.st.blocks))
    expect(tracked).not.toContain('#')
  })

  for (const [from, want] of [
    [0, ['H:New title ', 'body text']],
    [4, ['H:Old New title body text']],
  ] as const) {
    test(`typed over a heading line ${from ? 'from inside it' : 'whole'} with its break, Accept all: a heading, as with Track changes off`, async () => {
      const results = []
      for (const tracking of [false, true]) {
        const d = await file(p(t('Old title'), HEAD) + p(t('body text')), tracking)
        opInsert(d.ed, at(d, '0', from, '1', 0), 'New title ')
        await d.settle()
        results.push(tracking ? await decided(d, true) : await saved(d))
      }
      expect(results[1]).toEqual(results[0])
      expect(results[0]).toEqual([...want])
    })
  }

  for (const [name, format] of [
    ['a heading', (d: Doc) => d.ed.setPara({ style: 'Heading1' }, {}, d.ed.input.lastSel!)],
    ['a list item', (d: Doc) => d.ed.toggleList('bullet')],
    ['centred', (d: Doc) => d.ed.setPara({ align: 'center' }, { align: 'center' })],
  ] as const) {
    test(`a new line above a paragraph made ${name}, Reject all: the paragraph is as it was`, async () => {
      const d = await file(p(t('Body text')))
      opEnter(d.ed, at(d, '0', 0))
      await d.settle()
      at(d, '0', 0)
      format(d)
      await d.settle()
      opInsert(d.ed, at(d, '0', 0), 'New title')
      await d.settle()
      await decided(d, false)
      d.ed.review(false, true)
      await d.settle()
      const xml = await documentXml(d)
      expect(await saved(d)).toEqual(['Body text'])
      expect(xml).not.toMatch(/Heading1|<w:numPr>|<w:jc /)
    })
  }

  test('accepting one change at a time gives what Accept all gives', async () => {
    const results = []
    for (const all of [true, false]) {
      const d = await file(p(t('Title'), HEAD) + p(t('Body')) + p(t('Quoted'), '<w:jc w:val="center"/>'))
      opEnter(d.ed, at(d, '0', 5))
      await d.settle()
      opDelete(d.ed, at(d, '1', 0, '2', 0))
      await d.settle()
      opDelete(d.ed, at(d, '2', 0, '3', 0))
      await d.settle()
      if (all) d.ed.review(true, true)
      else {
        for (let i = 0; i < 20 && d.ed.changeCount(); i++) {
          at(d, '0', 0)
          d.ed.gotoChange(1)
          d.ed.input.lastSel = d.ed.pendingSel ?? d.ed.input.lastSel
          d.ed.review(true)
          await d.settle()
        }
      }
      await d.settle()
      results.push((await documentXml(d)).match(/<w:body>.*<\/w:body>/s)![0])
    }
    expect(results[1]).toBe(results[0])
  })

  // the author's own inserted mark goes without a trace; where in the removal it lies says nothing about what else goes
  for (const [name, body, enter, from, to] of [
    ['after a page break', p(t('before') + BR + t('after')), ['1', 5], ['0', 1], ['3', 0]],
    ['before a page break', p(t('before') + BR + t('after')), ['0', 3], ['0', 1], ['3', 0]],
    ['between two page breaks', p(t('one') + BR + t('two') + BR + t('three')), ['1', 3], ['0', 1], ['4', 0]],
    ['before two page breaks', p(t('one') + BR + t('two') + BR + t('three')), ['0', 1], ['0', 0], ['4', 0]],
  ] as const) {
    test(`a selection deleted over one's own mark ${name}: the page breaks stay marked`, async () => {
      const results = []
      for (const tracking of [false, true]) {
        const d = await file(body + p(t('Next')) + p(t('Last')), tracking)
        const before = await saved(d)
        opEnter(d.ed, at(d, enter[0], enter[1]))
        await d.settle()
        opDelete(d.ed, at(d, from[0], from[1], to[0], to[1]))
        await d.settle()
        if (!tracking) results.push(await saved(d))
        else {
          expect(await decided(d, false)).toEqual(before)
          results.push(await decided(d, true))
        }
      }
      expect(results[1]).toEqual(results[0])
    })
  }
})

describe('text typed or pasted over a paragraph chosen with a triple click (#661)', () => {
  const over = { a: { pa: '0', o: 0 }, f: { pa: '1', o: 0 } }
  for (const [name, run, want] of [
    ['typed', (d: Doc) => opInsert(d.ed, over, 'New'), ['New', 'Second']],
    ['pasted, two lines', (d: Doc) => opInsert(d.ed, over, 'one\ntwo'), ['one', 'two', 'Second']],
    ['pasted, with a line break at its end', (d: Doc) => opInsert(d.ed, over, 'New\n'), ['New', 'Second']],
  ] as const) {
    test(`${name}: the paragraph after it has no change in it, accepted and rejected`, async () => {
      for (const accept of [true, false]) {
        const d = await docx(t('First'), t('Second'))
        d.ed.input.lastSel = over
        run(d)
        await d.settle()
        expect(marked(d).at(-1)).toBe('Second')
        expect(shown(d).join('')).toContain('[-First]')
        d.ed.review(accept, true)
        await d.settle()
        expect(shown(d)).toEqual(accept ? [...want] : ['First', 'Second'])
      }
    })
  }
})

describe('the part after an inserted page break, joined with the paragraph after it, stays behind its break (#667)', () => {
  const PAGE = '<w:r><w:br w:type="page"/></w:r>'
  const at = (pa: number, o: number, to = pa, p = o) => ({ a: { pa: String(pa), o }, f: { pa: String(to), o: p } })
  /** `marked`, with `⏎` before a part after a page break */
  const page = (d: Doc) => marked(d).map((x, i) => ((d.st.blocks[i] as Paragraph).br ? `⏎${x}` : x))
  const joins: [string, (d: Doc, part: number, end: number) => void, string][] = [
    ['Backspace', (d, part) => opBackspace(d.ed, at(part + 1, 0)), '[+twom]'],
    ['Delete', (d, part, end) => opDeleteForward(d.ed, at(part, end)), '[+twom]'],
    ['a selection over it deleted', (d, part, end) => opDelete(d.ed, at(part, end - 1, part + 1, 0)), '[+twm]'],
    ['a selection over it typed over', (d, part, end) => opInsert(d.ed, at(part, end - 1, part + 1, 0), 'X'), '[+twXm]'],
  ]
  for (const [name, join, want] of joins) {
    test(`${name}: pasted with its break`, async () => {
      const d = await docx(t('one') + PAGE + t('two'), t('mid'), t('end'))
      const before = await documentXml(d)
      const kept: Record<string, string> = {}
      const clip = { files: [], setData: (k: string, v: string) => (kept[k] = v), getData: (k: string) => kept[k] ?? '' } as unknown as DataTransfer
      const from = at(0, 0, 2, 1)
      d.ed.copy((d.ed.input.lastSel = from), clip, false)
      d.ed.pasteRich((d.ed.input.lastSel = at(3, 3)), clip)
      await d.settle()
      expect(page(d)).toEqual(['one', '⏎two', 'mid', 'end[+one]', '⏎[+two]¶+', '[+m]'])
      join(d, 4, 3)
      await d.settle()
      const now = ['one', '⏎two', 'mid', 'end[+one]', `⏎${want}`]
      expect(page(d)).toEqual(now)
      expect(page(await reopened(d))).toEqual(now)
      expect(await decided(d, false)).toEqual(['one', 'two', 'mid', 'end'])
      while (d.ed.canUndo) {
        d.ed.undo()
        await d.settle()
      }
      expect(await documentXml(d)).toBe(before)
      while (d.ed.canRedo) {
        d.ed.redo()
        await d.settle()
      }
      expect(page(await reopened(d))).toEqual(now)
    })
  }

  test('a break the file has as inserted', async () => {
    const d = await docx(`${t('one')}<w:ins w:id="1" ${BY}>${PAGE}</w:ins>${ins('two')}`, t('mid'))
    opDelete(d.ed, (d.ed.input.lastSel = at(1, 3, 2, 0)))
    await d.settle()
    const now = ['one', '⏎[+two]¶-', 'mid']
    expect(page(d)).toEqual(now)
    expect(page(await reopened(d))).toEqual(now)
    // (a line of my own put behind it, and joined again)
    opEnter(d.ed, at(1, 3))
    opInsert(d.ed, at(2, 0), 'new')
    await d.settle()
    opBackspace(d.ed, at(2, 0))
    await d.settle()
    expect(page(await reopened(d))).toEqual(page(d))
  })
})
