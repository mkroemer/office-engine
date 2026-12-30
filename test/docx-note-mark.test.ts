/** Footnotes and endnotes with a mark of their own (`*`, `†`) in place of a number (#314). */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Paragraph } from '../src/core/docx/types'
import { opBackspace, opDelete, opDeleteForward, opInsert } from '../src/react/edit/input'
import { docxToHtml, docxToMarkdown, docxToText } from '../src/react/file/text'
import { bareDocx } from './docx-builder'
import { closeAll, type Doc, open, zipOf } from './odt-check'
import { odtFile } from './odt-builder'

afterEach(closeAll)

const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const ref = (id: number, own = '', on = '1', kind = 'footnote') =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference${own ? ` w:customMarkFollows="${on}"` : ''} w:id="${id}"/>${own ? `<w:t>${own}</w:t>` : ''}</w:r>`
const docx = async (...paras: string[]) => open(await bareDocx(paras.map((p) => `<w:p>${p}</w:p>`).join('')), {}, 'test.docx')
const shown = (d: Doc, i = 0) => (d.st.blocks[i] as Paragraph).runs.map((r) => ('text' in r ? r.text : '')).join('')
const documentXml = async (b: Blob) => (await zipOf(b)).text('word/document.xml')

describe('a note with a mark of its own', () => {
  test('DOCX: the mark alone is shown, and the numbers go on without it', async () => {
    const d = await docx(
      t('A') + ref(1) + t(' B') + ref(2, '†') + t(' C') + ref(3) + t(' D') + ref(4, 'x', '0') + t(' E') + ref(5, '*', 'true'),
      t('F') + ref(1, '‡', '1', 'endnote') + t(' G') + ref(2, '', '', 'endnote'),
    )
    expect(shown(d)).toBe('A1 B† C2 D3x E*')
    expect(shown(d, 1)).toBe('F‡ Gi')
    expect(docxToText(d.st.blocks)).toContain('A1 B† C2 D3x E*')
    expect(docxToMarkdown(d.st.blocks)).toContain('A<sup>1</sup> B<sup>†</sup> C<sup>2</sup> D<sup>3x</sup> E<sup>\\*</sup>')
    expect(docxToHtml(d.st.blocks)).toContain('B<sup>†</sup> C<sup>2</sup>')
  })

  test('a mark in a run of its own, and text that goes on in the run of the mark', async () => {
    const d = await docx(t('One') + '<w:r><w:footnoteReference w:customMarkFollows="1" w:id="1"/></w:r>' + t('*') + ref(2), t('Two') + ref(3, '* and more') + ref(4))
    expect(shown(d)).toBe('One*1')
    expect(shown(d, 1)).toBe('Two* and more2')
  })

  test('the paragraph edited, undone and redone: the note keeps its mark, in the view and in the saved file', async () => {
    const d = await docx(t('One') + ref(1, '†') + t(' two') + ref(2) + t(' three'))
    opInsert(d.ed, d.select('One', 3), '!')
    await d.settle()
    expect(shown(d)).toBe('One!† two1 three')
    d.ed.undo()
    await d.settle()
    expect(shown(d)).toBe('One† two1 three')
    d.ed.redo()
    await d.settle()
    const blob = await d.client.call('save')
    expect(await documentXml(blob)).toMatch(/<w:footnoteReference w:customMarkFollows="1" w:id="1"\/>(<\/w:r><w:r>(<w:rPr>.*?<\/w:rPr>)?)?<w:t[^>]*>†/)
    const again = await open(blob, {}, 'again.docx')
    expect(shown(again)).toBe('One!† two1 three')
  })

  test('the places in the text are what they were: an edit an older release sent lands where it was made', async () => {
    const d = await docx(t('One') + ref(1, '**') + t(' two') + ref(2))
    // (the reference is one place, each letter of its mark another)
    const runs = (d.st.blocks[0] as Paragraph).runs
    expect(runs.map((r) => (r.t === 'text' ? r.text : r.t))).toEqual(['One', 'ref', '**', ' two', 'ref'])
    opBackspace(d.ed, d.select('One', 6))
    await d.settle()
    expect(shown(d)).toBe('One* two1')
    // the reference taken out: the note goes, the numbers stay
    opDelete(d.ed, d.select('One', 3, 5))
    await d.settle()
    expect(shown(d)).toBe('One two1')
    expect(await documentXml(await d.client.call('save'))).not.toContain('customMarkFollows')
    d.ed.undo()
    d.ed.undo()
    await d.settle()
    expect(shown(d)).toBe('One** two1')
  })

  test('the note goes with the last of its mark, and what is typed before the mark stands before the note', async () => {
    const step = async (own: string, edit: (d: Doc) => void, tracking = false) => {
      const d = await docx(t('One') + ref(1, own) + t(' two') + ref(2))
      d.ed.setTracking(tracking)
      edit(d)
      await d.settle()
      const xml = await documentXml(await d.client.call('save'))
      return [shown(d), xml.includes('customMarkFollows')]
    }
    // Backspace after it, Delete before it, the mark selected alone
    expect(await step('†', (d) => opBackspace(d.ed, d.select('One', 5)))).toEqual(['One two1', false])
    expect(await step('†', (d) => opDeleteForward(d.ed, d.select('One', 3)))).toEqual(['One two1', false])
    expect(await step('†', (d) => opDelete(d.ed, d.select('One', 4, 5)))).toEqual(['One two1', false])
    // a letter of two: the note stays
    expect(await step('**', (d) => opBackspace(d.ed, d.select('One', 6)))).toEqual(['One* two1', true])
    expect(await step('**', (d) => opDeleteForward(d.ed, d.select('One', 3)))).toEqual(['One* two1', true])
    // between the two, which look like one place: before both
    expect(await step('†', (d) => opBackspace(d.ed, d.select('One', 4)))).toEqual(['On† two1', true])
    expect(await step('†', (d) => opInsert(d.ed, d.select('One', 4), '!'))).toEqual(['One!† two1', true])
    const d = await docx(t('One') + ref(1, '†'))
    opInsert(d.ed, d.select('One', 4), '!')
    await d.settle()
    expect((d.st.blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.text : r.t))).toEqual(['One!', 'ref', '†'])
    // the selection from before the two over a letter of two, and one that ends between the two
    expect(await step('**', (d) => opDelete(d.ed, d.select('One', 3, 5)))).toEqual(['One* two1', true])
    expect(await step('†', (d) => opDelete(d.ed, d.select('One', 1, 4)))).toEqual(['O† two1', true])
    // what is typed after the mark goes on in its run, and is not the mark
    const typed = (d: Doc) => (opInsert(d.ed, d.select('One', 5), 'st'), opBackspace(d.ed, d.select('One', 5)))
    expect(await step('†', typed)).toEqual(['Onest two1', false])
  })

  /** the text of a paragraph with what is struck out in ~, the reference of a marked note as ^ */
  const struck = (d: Doc) => (d.st.blocks[0] as Paragraph).runs.map((r) => (r.tc?.k === 'del' ? '~' : '') + (r.t === 'ref' && r.own !== undefined ? '^' : 'text' in r ? r.text : '') + (r.tc?.k === 'del' ? '~' : '')).join('').replaceAll('~~', '')
  /** what a key does at the caret it left, several times */
  const press = (d: Doc, op: typeof opBackspace, times: number) => {
    const seen: string[] = []
    for (let i = 0; i < times; i++) {
      op(d.ed, d.ed.input.lastSel!)
      d.ed.input.lastSel = d.ed.pendingSel
      seen.push(`${struck(d)} ${d.ed.input.lastSel!.a.o}`)
    }
    return seen
  }
  const suggest = async (own: string, a: number, b = a, ...more: string[]) => {
    const d = await docx(t('One') + ref(1, own) + t(' two') + ref(2), ...more)
    d.ed.setTracking(true)
    d.select('One', a, b)
    return d
  }

  test('Track changes: the reference and its mark are struck out together, by each way to delete them', async () => {
    let d = await suggest('†', 5)
    expect(press(d, opBackspace, 2)).toEqual(['One~^†~ two1 3', 'On~e^†~ two1 2'])
    d = await suggest('†', 3)
    expect(press(d, opDeleteForward, 2)).toEqual(['One~^†~ two1 5', 'One~^† ~two1 6'])
    // two letters: the note goes with the last one that is left
    d = await suggest('**', 6)
    expect(press(d, opBackspace, 3)).toEqual(['One^*~*~ two1 5', 'One~^**~ two1 3', 'On~e^**~ two1 2'])
    d = await suggest('**', 3)
    expect(press(d, opDeleteForward, 3)).toEqual(['One^~*~* two1 5', 'One~^**~ two1 6', 'One~^** ~two1 7'])
    d = await suggest('**', 5)
    opDeleteForward(d.ed, d.ed.input.lastSel!)
    opBackspace(d.ed, d.select('One', 5))
    expect(struck(d)).toBe('One~^**~ two1')
    // (one change, also when the clock went on between the two keys)
    for (const [op, o] of [[opBackspace, 6], [opDeleteForward, 3]] as const) {
      d = await suggest('**', o)
      press(d, op, 1)
      await Bun.sleep(1010)
      press(d, op, 1)
      expect((d.st.blocks[0] as Paragraph).runs.filter((r) => r.tc).length).toBe(2)
    }
    // by word, and selections
    d = await suggest('†', 5)
    opBackspace(d.ed, d.ed.input.lastSel!, true)
    expect(struck(d)).toBe('~One^†~ two1')
    d = await suggest('†', 3)
    opDeleteForward(d.ed, d.ed.input.lastSel!, true)
    expect(struck(d)).toBe('One~^†~ two1')
    for (const [a, b, want] of [[4, 5, 'One~^†~ two1'], [3, 5, 'One~^†~ two1'], [2, 7, 'On~e^† t~wo1'], [1, 4, 'O~ne~^† two1']] as const) {
      d = await suggest('†', a, b)
      opDelete(d.ed, d.ed.input.lastSel!)
      expect(struck(d)).toBe(want)
    }
    d = await suggest('**', 4, 5)
    opDelete(d.ed, d.ed.input.lastSel!)
    expect(struck(d)).toBe('One^~*~* two1')
    // typed over: the new text stands after the two
    d = await suggest('†', 4, 5)
    opInsert(d.ed, d.ed.input.lastSel!, 'x')
    expect(struck(d)).toBe('One~^†~x two1')
    // from the mark on into the next paragraph
    d = await suggest('†', 4, 4, t('Next'))
    d.ed.input.lastSel = { a: { pa: '0', o: 4 }, f: { pa: '1', o: 2 } }
    opDelete(d.ed, d.ed.input.lastSel)
    expect([struck(d), (d.st.blocks[1] as Paragraph).runs.map((r) => ((r.tc ? '-' : '') + ('text' in r ? r.text : ''))).join('|')]).toEqual(['One~^† two~', '-Ne|xt'])
  })

  test('Track changes: accepted, both are gone; rejected or undone, both are back', async () => {
    const marked = /<w:footnoteReference w:customMarkFollows="1" w:id="1"\/>/
    const saved = async (d: Doc) => (await d.settle(), documentXml(await d.client.call('save')))
    for (const [own, presses] of [['†', 1], ['**', 2]] as const) {
      const made = async () => {
        const d = await suggest(own, 4 + own.length)
        press(d, opBackspace, presses)
        return d
      }
      let d = await made()
      const xml = await saved(d)
      expect(xml).toMatch(/<w:del [^>]*><w:r>(?:(?!<\/w:del>).)*<w:footnoteReference w:customMarkFollows="1" w:id="1"\/>/)
      // (opened again, they are still one deletion: accepted there, both are gone)
      const again = await open(await d.client.call('save'), {}, 'again.docx')
      expect(struck(again)).toBe(`One~^${own}~ two1`)
      again.ed.review(true, true)
      expect(await saved(again)).not.toMatch(marked)
      d.ed.review(true, true)
      expect(shown(d)).toBe('One two1')
      expect(await saved(d)).not.toMatch(marked)
      d.ed.undo()
      expect(struck(d)).toBe(`One~^${own}~ two1`)
      d.ed.review(false, true)
      expect(struck(d)).toBe(`One^${own} two1`)
      expect(await saved(d)).toMatch(marked)
      d = await made()
      for (let i = 0; i < presses; i++) d.ed.undo()
      expect(struck(d)).toBe(`One^${own} two1`)
      // the change at the caret, and the mark selected
      d = await made()
      d.select('One', 4, 4 + own.length)
      d.ed.review(true)
      expect(await saved(d)).not.toMatch(marked)
    }
  })

  test('Track changes: a note someone else suggested is struck out, one’s own is gone', async () => {
    const mark = ref(1, '†')
    const by = (author: string) => `<w:ins w:id="9" w:author="${author}" w:date="2026-01-01T00:00:00Z">${mark}</w:ins>`
    for (const [author, want] of [['Someone', 'One~^†~ two'], ['Me', 'One two']]) {
      const d = await docx(t('One') + by(author) + t(' two'))
      d.ed.setTracking(true)
      d.select('One', 5)
      press(d, opBackspace, 1)
      expect(struck(d)).toBe(want)
      await d.settle()
      d.ed.review(true, true)
      await d.settle()
      expect(await documentXml(await d.client.call('save'))).not.toContain('customMarkFollows')
    }
  })

  test('an edit after an undo: what stands beside an object in one run is written once', async () => {
    const drawn = '<w:r><w:sym w:font="Arial" w:char="2192"/><w:t>**</w:t></w:r>'
    for (const [run, want] of [[ref(1, '**'), 'One!* two'], [ref(1).replace('</w:r>', '<w:t>**</w:t></w:r>'), 'One!1* two'], [drawn, 'One!→* two']]) {
      const d = await docx(t('One') + run + t(' two'))
      opBackspace(d.ed, d.select('One', 6))
      await d.settle()
      d.ed.undo()
      await d.settle()
      opBackspace(d.ed, d.select('One', 6))
      opInsert(d.ed, d.select('One', 3), '!')
      await d.settle()
      const again = await open(await d.client.call('save'), {}, 'again.docx')
      expect([shown(d), shown(again)]).toEqual([want, want])
    }
  })

  test('Track changes in a room: the other copy shows and saves the same, and accepts it', async () => {
    const src = await bareDocx(`<w:p>${t('One') + ref(1, '**') + t(' two') + ref(2)}</w:p>`)
    const hub = new CollabHub()
    const copies = await Promise.all(['Ann', 'Bob'].map(async (name) => {
      const d = await open(src, {}, 'test.docx')
      registerHost(d.client, 'docx', { editor: d.ed, st: d.st })
      return { d, collab: startCollab(d.client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) }
    }))
    const [ann, bob] = copies.map((c) => c.d)
    const settled = async () => {
      for (let i = 0; i < 500; i++) {
        await Bun.sleep(3)
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.d.ed.busy) && copies[0].collab.session.rev === copies[1].collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    const both = async (want: string) => {
      await settled()
      expect([struck(ann), struck(bob)]).toEqual([want, want])
      const files = await Promise.all(copies.map(async (c) => documentXml(await c.d.client.call('save'))))
      expect(files[0]).toBe(files[1])
      return files[0]
    }
    await settled()
    ann.ed.setTracking(true)
    ann.select('One', 6)
    press(ann, opBackspace, 2)
    await both('One~^**~ two1')
    ann.ed.undo()
    await both('One^*~*~ two1')
    ann.ed.redo()
    await both('One~^**~ two1')
    // (the other types before it: it is where it was)
    opInsert(bob.ed, bob.select('One', 3), '!')
    await both('One!~^**~ two1')
    bob.ed.review(true, true)
    expect(await both('One! two1')).not.toContain('customMarkFollows')
    bob.ed.undo()
    await both('One!~^**~ two1')
    bob.ed.review(false, true)
    expect(await both('One!^** two1')).toContain('customMarkFollows')
    for (const c of copies) c.collab.close()
  })

  test('a numbered note whose format shows nothing is not one with a mark', async () => {
    const settings = `<?xml version="1.0"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnotePr><w:numFmt w:val="none"/></w:footnotePr></w:settings>`
    const d = await open(await bareDocx(`<w:p>${t('One')}${ref(1)}<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>st</w:t></w:r></w:p>`, {
      files: { 'word/settings.xml': settings },
      rels: '<Relationship Id="rIdSet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
      types: '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
    }), {}, 'none.docx')
    expect(shown(d)).toBe('Onest')
    opDelete(d.ed, d.select('One', 4, 6))
    await d.settle()
    expect(shown(d)).toBe('One')
    expect(await documentXml(await d.client.call('save'))).toContain('footnoteReference')
  })

  test('ODT: the mark alone, in the text and in the note', async () => {
    const note = (cit: string, text: string, kind = 'footnote') => `<text:note text:note-class="${kind}">${cit}<text:note-body><text:p>${text}</text:p></text:note-body></text:note>`
    const own = (m: string) => `<text:note-citation text:label="${m}">${m}</text:note-citation>`
    const auto = '<text:note-citation>1</text:note-citation>'
    const file = await odtFile({ auto: '', body: `<text:p>A${note(own('&amp;'), 'Marked.')} B${note(auto, 'Counted.')} C${note(own('†'), 'At the end.', 'endnote')}</text:p>` })
    const d = await open(file, {})
    expect(shown(d)).toBe('A& B1 C†')
    const zip = await zipOf(await d.client.call('save'))
    const foot = await zip.text('word/footnotes.xml')
    expect(foot.match(/<w:footnoteRef\/>/g)?.length).toBe(1)
    expect(foot).toMatch(/<w:t>&amp;<\/w:t><\/w:r>.*Marked\./)
    expect(await zip.text('word/endnotes.xml')).toMatch(/<w:t>†<\/w:t><\/w:r>.*At the end\./)
  })

  test('ODT saved as .odt after an edit next to it: the note as the file had it', async () => {
    const note = '<text:note text:id="ftn1" text:note-class="footnote"><text:note-citation text:label="†">†</text:note-citation><text:note-body><text:p>Marked.</text:p></text:note-body></text:note>'
    const d = await open(await odtFile({ auto: '', body: `<text:p>One${note} two</text:p>` }))
    opInsert(d.ed, d.select('One', 3), '!')
    const { content } = await d.save()
    expect(content).toContain(`One!${note} two`)
    // (text like the mark, typed after it, is text)
    opInsert(d.ed, d.select('One', 6), '†')
    expect((await d.save()).content).toMatch(/<\/text:note>(<text:span[^>]*>)?†(<\/text:span>)? two/)
  })

  test('ODT: a letter of the mark made bold: the mark is not written a second time', async () => {
    const note = '<text:note text:id="ftn1" text:note-class="footnote"><text:note-citation text:label="**">**</text:note-citation><text:note-body><text:p>Marked.</text:p></text:note-body></text:note>'
    const d = await open(await odtFile({ auto: '', body: `<text:p>One${note} two</text:p>` }))
    d.select('One', 5, 6)
    d.ed.toggle('b')
    const { blob, content } = await d.save()
    expect(content).toContain(`One${note} two`)
    expect(shown(await open(blob, {}))).toBe('One** two')
  })
})
