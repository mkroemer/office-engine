/** What is typed where text was deleted goes on in the look of what is gone, also when nothing with it is left (#745) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Paragraph, StyleInfo } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

const looks = (st: DocState) => st.blocks.map((b) => (b as Paragraph).runs.map((r) => (r.t !== 'text' ? '*' : r.text + [r.s.b && '<b>', r.s.i && '<i>', r.s.sz !== 11 && `<${r.s.sz}>`, r.s.color, r.href && '<link>', r.cm && '<cm>', r.tc && `<${r.tc.k}>`].filter(Boolean).join(''))).join('|'))

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  let at: Sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
  ed.input.sel = () => at
  ed.input.readSel = () => null
  const select = (o: number, to = o, pa = '0', pb = pa) => (at = ed.input.lastSel = { a: { pa, o }, f: { pa: pb, o: to } })
  /** an edit at the caret, which is then where the edit left it */
  const key = (fn: (s: Sel) => void) => {
    fn(at)
    const { a, f } = ed.pendingSel!
    at = ed.input.lastSel = { a, f }
  }
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  return {
    client,
    ed,
    st,
    select,
    settle,
    type: (s: string) => [...s].forEach((c) => key((x) => opInsert(ed, x, c))),
    back: (word = false) => key((x) => opBackspace(ed, x, word)),
    forward: () => key((x) => opDeleteForward(ed, x)),
    del: () => key((x) => opDelete(ed, x)),
    looks: () => looks(st),
    /** what the saved file reads as */
    saved: async () => {
      await settle()
      return looks((await load(await client.call('save'))).st)
    },
  }
}
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const B = '<w:b/>'
const open = async (body: string, parts = {}) => load(await bareDocx(body, parts))

describe('the look of the caret after a deletion (#745)', () => {
  test('bold, italic, a size switched on, the first letter taken back and typed again', async () => {
    const x = await open(para('Result:'))
    x.select(7)
    x.type(' ')
    x.ed.toggle('b')
    x.type('x')
    x.back()
    expect(x.ed.state()!.b).toBe(true)
    x.type('paid')
    expect(x.looks()).toEqual(['Result: |paid<b>'])
    expect(await x.saved()).toEqual(['Result: |paid<b>'])
    // each letter made of a letter, a Backspace and the letter meant, as some input methods do; and all of it taken back
    x.back(true)
    x.ed.toggle('i')
    x.ed.setSize(20)
    for (const c of 'đủ') {
      x.type('d')
      x.back()
      x.type(c)
    }
    expect(x.looks()).toEqual(['Result: |đủ<b><i><20>'])
    expect(await x.saved()).toEqual(['Result: |đủ<b><i><20>'])
  })

  test('the text of the file, whose look is in its own run', async () => {
    const x = await open(p(run('see '), run('W', B + '<w:color w:val="C00000"/><w:sz w:val="40"/>'), run(' here')))
    x.select(5)
    x.back()
    expect(x.ed.state()).toMatchObject({ b: true, sz: 20, color: '#c00000' })
    x.type('V')
    const want = ['see |V<b><20>#c00000| here']
    expect(x.looks()).toEqual(want)
    expect(await x.saved()).toEqual(want)
    x.ed.undo()
    x.ed.undo()
    expect(x.looks()).toEqual(['see |W<b><20>#c00000| here'])
  })

  test('the first letter of a bold word that has more; a selected word deleted', async () => {
    const x = await open(p(run('see '), run('World', B), run(' here')))
    x.select(5)
    x.back()
    x.type('V')
    expect(x.looks()).toEqual(['see |Vorld<b>| here'])
    x.select(4, 9)
    x.del()
    x.type('Moon')
    expect(await x.saved()).toEqual(['see |Moon<b>| here'])
    // the first character says it: plain text before bold is plain
    x.select(2, 8)
    x.del()
    x.type('n')
    expect(x.looks()).toEqual(['sen here'])
  })

  test('switched off again, or a plain letter deleted after it: plain', async () => {
    const x = await open(para('Result: '))
    x.select(8)
    x.ed.toggle('b')
    x.type('x')
    x.back()
    x.ed.toggle('b')
    expect(x.ed.state()!.b).toBe(false)
    x.type('a')
    x.back()
    x.ed.toggle('b')
    x.type('x')
    x.back()
    x.back()
    x.type('b')
    expect(await x.saved()).toEqual(['Result:b'])
  })

  test('Delete takes what is after the caret: the look at the caret stays what it was', async () => {
    const x = await open(p(run('see '), run('W', B), run(' here')))
    x.select(4)
    x.forward()
    x.type('a')
    expect(x.looks()).toEqual(['see a here'])
    x.ed.toggle('b')
    x.type('x')
    x.back()
    x.forward()
    x.type('b')
    expect(x.looks()).toEqual(['see a|b<b>|here'])
  })

  test('elsewhere in the paragraph, or in another one: not', async () => {
    const x = await open(p(run('see '), run('W', B), run(' here')) + para('last'))
    x.select(5)
    x.back()
    x.select(2)
    x.type('1')
    x.select(5)
    x.back()
    x.select(4, 4, '1')
    x.type('2')
    expect(x.looks()).toEqual(['se1e here', 'last2'])
  })

  test('a link, a note or a picture deleted: what is typed there is text beside it, without its look', async () => {
    const link = `<w:hyperlink r:id="rId50">${run('L', '<w:b/><w:color w:val="0563C1"/>')}</w:hyperlink>`
    const note = '<w:r><w:rPr><w:b/><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>'
    const x = await open(p(run('a '), link) + p(run('b'), note), { rels: '<Relationship Id="rId50" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>' })
    x.select(3)
    x.back()
    x.type('n')
    x.select(2, 2, '1')
    x.back()
    x.type('n')
    expect(x.looks()).toEqual(['a n', 'bn'])
    expect(await x.saved()).toEqual(['a n', 'bn'])
  })

  test('in a comment: the look, not the comment', async () => {
    const x = await open(p(run('a '), run('Wo', B)))
    x.ed.markComment('7', x.ed.commentRange(x.select(2, 4))!)
    x.select(4)
    x.back()
    x.back()
    x.type('n')
    expect(x.looks()).toEqual(['a |n<b>'])
  })

  test('suggesting: beside the text marked as deleted, and as an insertion taken back', async () => {
    const x = await open(p(run('see '), run('W', B)))
    x.ed.setTracking(true)
    x.select(5)
    x.back()
    expect(x.ed.state()!.b).toBe(true)
    x.type('V')
    x.back()
    x.type('U')
    expect(x.looks()).toEqual(['see |U<b><ins>|W<b><del>'])
    expect(await x.saved()).toEqual(['see |U<b><ins>|W<b><del>'])
  })

  test('all of the text of a paragraph deleted, and lines pasted there', async () => {
    const x = await open(p(run('Wo', B)))
    x.select(0, 2)
    x.del()
    x.ed.insertText('one\ntwo')
    expect(x.looks()).toEqual(['one<b>', 'two<b>'])
  })
})

describe('the paragraph gets another style while the caret stays (review of #950)', () => {
  const styles =
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="40"/></w:rPr></w:style>'
  const HEAD = '<b><20>#1f3864'
  const LIST = [{ id: 'Normal', name: 'Normal', canon: 'normal' }, { id: 'H1', name: 'heading 1', canon: 'h1' }] as StyleInfo[]
  const start = async (sid = '') => {
    const x = await open(`<w:p>${sid && `<w:pPr><w:pStyle w:val="${sid}"/></w:pPr>`}${run('Titlex')}</w:p>`, { styles })
    x.ed.styles = LIST
    x.select(6)
    x.back()
    return x
  }
  for (const wait of [true, false])
    test(`what is typed then looks like the text beside it, on the page and in the file${wait ? '' : ' (typed at once)'}`, async () => {
      for (const [from, to, look] of [['', 'h1', HEAD], ['H1', 'normal', '']] as const) {
        const x = await start(from)
        await x.settle()
        await x.ed.applyCanon(to)
        if (wait) await x.settle()
        if (wait) expect(!!x.ed.state()!.b).toBe(!!look)
        x.type('s')
        await x.settle()
        expect(x.looks()).toEqual(['Titles' + look])
        expect(await x.saved()).toEqual(['Titles' + look])
      }
    })
  test('the style itself changed: the same', async () => {
    const x = await start('H1')
    await x.settle()
    x.ed.styled((await x.client.call('docx.styleSet', 'H1', { sz: 30 }))!)
    for (let i = 0; i < 200 && x.looks()[0] === 'Title' + HEAD; i++) await Bun.sleep(2)
    x.type('s')
    expect(x.looks()).toEqual(['Titles' + HEAD.replace('20', '30')])
    expect(await x.saved()).toEqual(['Titles' + HEAD.replace('20', '30')])
  })
  test('aligned, and undone: the look is kept', async () => {
    const x = await open(p(run('see '), run('W', B)))
    x.select(5)
    x.back()
    x.ed.setPara({ align: 'center' })
    await x.settle()
    x.type('V')
    expect(x.looks()).toEqual(['see |V<b>'])
  })
  test('by someone else in a room', async () => {
    const hub = new CollabHub()
    const join = async (name: string) => {
      const x = await open(`<w:p>${run('Titlex')}</w:p>`, { styles })
      x.ed.styles = LIST
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
    }
    const [a, b] = [await join('A'), await join('B')]
    const same = async () => {
      for (let i = 0; i < 400; i++) {
        await Bun.sleep(3)
        await Promise.all([a, b].map((c) => c.collab.session.idle()))
        if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    await same()
    a.select(6)
    a.back()
    await same()
    b.select(0)
    await b.ed.applyCanon('h1')
    await same()
    a.type('s')
    await same()
    for (const c of [a, b]) {
      expect(c.looks()).toEqual(['Titles' + HEAD])
      expect(await c.saved()).toEqual(['Titles' + HEAD])
      c.collab.close()
    }
  })
})
