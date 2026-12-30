/** What a decision over the file answers: every part it changed that the view holds a copy of, in every copy of a room. */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { DocComment } from '../src/core/comments'
import { bareDocx, wordPart } from './docx-builder'
import { load } from './docx-table-harness'

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const by = (id: number) => `w:id="${id}" w:author="Ann" w:date="2024-01-01T00:00:00Z"`
let n = 0
const t = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
const changed = (of: string) => `<w:p>${t(`${of} `)}<w:ins ${by(++n)}>${t('new')}</w:ins><w:del ${by(++n)}><w:r><w:delText>old</w:delText></w:r></w:del></w:p>`
const mark = (kind: string) => `<w:r><w:${kind}Reference w:id="1"/></w:r>`
const note = (kind: string, of: string) => wordPart(`${kind}s`, `<w:${kind} w:id="1">${changed(of)}</w:${kind}>`)

/** tracked changes in a note, an endnote, a comment, a text box and a header */
const src = () =>
  bareDocx(
    `<w:p>${t('Calls')}${mark('footnote')}${mark('endnote')}<w:commentRangeStart w:id="0"/>${t(' both')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>` +
      `<w:p><w:r><w:pict><v:shape id="s1" type="#_x0000_t202" style="width:200pt;height:60pt"><v:textbox><w:txbxContent>${changed('Box')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`,
    {
      files: {
        'word/footnotes.xml': note('footnote', 'Foot'),
        'word/endnotes.xml': note('endnote', 'End'),
        'word/comments.xml': wordPart('comments', `<w:comment w:id="0" w:author="Ann" w:date="2024-01-01T00:00:00Z">${changed('See')}</w:comment>`),
        'word/header1.xml': wordPart('hdr', changed('Head')),
      },
      rels:
        `<Relationship Id="rFn" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rEn" Type="${R}/endnotes" Target="endnotes.xml"/>` +
        `<Relationship Id="rCm" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rHd" Type="${R}/header" Target="header1.xml"/>`,
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      sectPr: '<w:headerReference w:type="default" r:id="rHd"/><w:pgSz w:w="12240" w:h="15840"/>',
    },
  )

type Loaded = Awaited<ReturnType<typeof load>>
/** the text of blocks, those of text boxes in them too */
const text = (blocks: unknown): string => (JSON.stringify(blocks, (k, v) => (k === 'pid' || k === 'item' || k === 'tid' || k === 'src' ? undefined : v)).match(/"text":"[^"]*"/g) ?? []).join()
/** what the worker answers a view that asks for the parts beside the body */
async function read(d: Loaded) {
  const notes = await d.client.call('docx.notes')
  return {
    foot: text([...notes.foot]),
    end: text([...notes.end]),
    comments: ((await d.client.call('comments.list')) as DocComment[]).map((c) => c.text),
  }
}

describe('a decision over the file', () => {
  for (const accept of [true, false])
    test(`names what it changed (${accept ? 'accept' : 'reject'})`, async () => {
      const d = await load(await src())
      const before = await read(d)
      const told: string[] = []
      d.client.on('comment', ({ c }) => void told.push(c!.text))
      const res = (await d.client.call('docx.settle', 'key', accept))!
      const word = accept ? 'new' : 'old'
      expect(res.noteText).toBe(true)
      // (a comment reads as with its changes accepted until they are decided: only rejecting gives it another text)
      const shown = accept ? [] : ['See old']
      expect((res.comments ?? []).map((c) => c.text)).toEqual(shown)
      expect(told).toEqual(shown)
      expect(text(res.hf!.headers.header)).toContain(word)
      // (the paragraph of the text box is converted again)
      expect(res.pids.length).toBeGreaterThan(0)
      const after = await read(d)
      const saved = await load((await d.client.call('save')) as Blob)
      expect(after).toEqual(await read(saved))
      expect(after).not.toEqual(before)
      const back = (await d.client.call('docx.settle', 'key', null))!
      expect(back.noteText).toBe(true)
      expect((back.comments ?? []).map((c) => c.text)).toEqual(accept ? [] : ['See new'])
      expect(await read(d)).toEqual(before)
      d.close()
      saved.close()
    })

  test('one that changes the body alone names no notes and no comments', async () => {
    const d = await load(await bareDocx(`<w:p><w:r><w:rPr><w:b/><w:rPrChange ${by(1)}><w:rPr/></w:rPrChange></w:rPr><w:t>Look</w:t></w:r></w:p>`))
    const res = (await d.client.call('docx.settle', 'key', true))!
    expect([res.noteText, res.comments]).toEqual([undefined, undefined])
    d.close()
  })

  test('tells every copy of a room, its undo too, and one who joins afterwards', async () => {
    const file = await src()
    const hub = new CollabHub()
    const join = async (name: string) => {
      const x = await load(file)
      x.ed.input.sel = () => x.ed.input.lastSel
      x.ed.input.readSel = () => null
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      let notes = 0
      x.ed.onNoteText = () => void notes++
      // (a view reads the list of comments as it opens)
      const comments = new Map((await x.client.call('comments.list')).map((c) => [c.id, c.text]))
      x.client.on('comment', ({ id, c }) => void (c && comments.set(id, c.text)))
      const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, keepUnsent: false })
      return { ...x, collab, said: () => ({ notes, comments: [...comments.values()] }) }
    }
    type Copy = Awaited<ReturnType<typeof join>>
    const all: Copy[] = [await join('A'), await join('B')]
    const settle = async () => {
      for (let i = 0; i < 500; i++) {
        await Bun.sleep(3)
        await Promise.all(all.map((c) => c.collab.session.idle()))
        if (all.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(all.map((c) => c.collab.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    await settle()
    const [a, b] = all as [Copy, Copy]
    await a.ed.reviewAll(false)
    await settle()
    expect(b.said()).toEqual({ notes: 1, comments: ['See old'] })
    all.push(await join('C'))
    await settle()
    expect(all[2]!.said()).toEqual({ notes: 1, comments: ['See old'] })
    a.ed.undo()
    await settle()
    for (const c of [b, all[2]!]) expect(c.said()).toEqual({ notes: 2, comments: ['See new'] })
    for (const c of all) c.close()
  })
})
