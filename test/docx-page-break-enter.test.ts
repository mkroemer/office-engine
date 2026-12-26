/**
 * A paragraph made from one with "page break before" (Enter, a paste, a table's cells) does not have the break in the
 * file either: the file breaks its pages where the editor shows it (#153).
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import type { DocxOp } from '../src/collab/docx'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Paragraph, StyleInfo } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

const style = (id: string, pPr = '', next = '') =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/>${next && `<w:next w:val="${next}"/>`}<w:pPr>${pPr}</w:pPr></w:style>`
const HEADING = (next = '') => `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>${next && `<w:next w:val="${next}"/>`}<w:pPr><w:pageBreakBefore/></w:pPr></w:style>`
const STYLES = style('Chapter', '<w:pageBreakBefore/>') + style('Part', '<w:pageBreakBefore/>', 'Plain') + style('Lead', '', 'Chapter') + style('Plain')
const DIRECT = '<w:pageBreakBefore/>'
const STYLED = '<w:pStyle w:val="Chapter"/>'
const OFF = '<w:pageBreakBefore w:val="0"/>'
const doc = (pPr: string) => bareDocx(para('One') + para('Chapter', pPr) + para('End'), { styles: STYLES })

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.styles = [{ id: 'Part', name: 'Part', next: 'Plain' }, { id: 'Lead', name: 'Lead', next: 'Chapter' }] as StyleInfo[]
  return { client, st, ed }
}
type Opened = Awaited<ReturnType<typeof load>>

const idle = async (c: Opened) => {
  await sleep(1)
  while (c.ed.busy) await sleep(1)
}

/** the blocks as text: `^` before a paragraph (or part) that starts a page, a table in brackets */
const said = (blocks: Block[]): string[] =>
  blocks.map((b) => (b.t === 'p' ? (b.pb ? '^' : '') + runsText(b.runs as RRun[]) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => said(c.blocks).join('/')).join('|')).join(';')}]` : '§'))

const xmlOf = async (file: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(file))).bytes('word/document.xml'))
const parasOf = (xml: string) => xml.match(/<w:p>.*?<\/w:p>/gs) ?? []

/** the editor shows `want`, and so does the file it saves (twice alike); returns the file's XML */
async function shows(c: Opened, want: string[]): Promise<string> {
  await idle(c)
  expect(said(c.st.blocks)).toEqual(want)
  const file = await c.client.call('save')
  const again = await load(file)
  expect(said(again.st.blocks)).toEqual(want)
  again.client.destroy()
  const xml = await xmlOf(file)
  expect(await xmlOf(await c.client.call('save'))).toBe(xml)
  return xml
}

const at = (pa: number | string, o: number, b = pa, p = o): Sel => ({ a: { pa: String(pa), o }, f: { pa: String(b), o: p } })
/** what the page asks the editor for goes to where the caret is */
const caret = (c: Opened, sel: Sel) => {
  c.ed.input.sel = () => sel
  c.ed.input.lastSel = sel
}
const paste = async (c: Opened, sel: Sel, html: string) => {
  expect(c.ed.pasteRich(sel, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)).toBe(true)
  await sleep(5)
  await idle(c)
}

async function solo(src: Blob, run: (c: Opened, was: string) => Promise<void>) {
  const c = await load(src)
  try {
    await run(c, await xmlOf(src))
  } finally {
    c.client.destroy()
  }
}

describe('docx: a paragraph made from one with "page break before"', () => {
  for (const [name, pPr] of [['its own', DIRECT], ["its style's", STYLED]] as const) {
    test(`${name}: Enter leaves the break with the first half; undo, redo, a join`, async () => {
      for (const [o, a, b] of [[4, 'Chap', 'ter'], [0, '', 'Chapter'], [7, 'Chapter', '']] as const)
        await solo(await doc(pPr), async (c, was) => {
          opEnter(c.ed, at(1, o))
          const split = await shows(c, ['One', '^' + a, b, 'End'])
          // (written off only where the style would break the page again)
          expect(split.includes(OFF)).toBe(pPr === STYLED)
          c.ed.undo()
          expect(await shows(c, ['One', '^Chapter', 'End'])).toBe(was)
          c.ed.redo()
          expect(await shows(c, ['One', '^' + a, b, 'End'])).toBe(split)
          opBackspace(c.ed, at(2, 0))
          expect(await shows(c, ['One', '^Chapter', 'End'])).toBe(was)
          c.ed.undo()
          expect(await shows(c, ['One', '^' + a, b, 'End'])).toBe(split)
          opDeleteForward(c.ed, at(1, a.length))
          expect(await shows(c, ['One', '^Chapter', 'End'])).toBe(was)
        })
    })

    test(`${name}: Enter again and again, without waiting for the engine`, async () => {
      await solo(await doc(pPr), async (c) => {
        opEnter(c.ed, at(1, 4))
        opEnter(c.ed, at(2, 1))
        opEnter(c.ed, at(1, 2))
        await shows(c, ['One', '^Ch', 'ap', 't', 'er', 'End'])
      })
    })

    test(`${name}: lines pasted, as text and as HTML`, async () => {
      await solo(await doc(pPr), async (c, was) => {
        opInsert(c.ed, at(1, 4), 'x\ny\nz')
        await shows(c, ['One', '^Chapx', 'y', 'zter', 'End'])
        c.ed.undo()
        expect(await shows(c, ['One', '^Chapter', 'End'])).toBe(was)
        await paste(c, at(1, 4), '<p>x</p><p>y</p><ul><li>z</li></ul>')
        await shows(c, ['One', '^Chapx', 'y', 'zter', 'End'])
      })
    })

    test(`${name}: a table pasted into it, and one inserted after it`, async () => {
      await solo(await doc(pPr), async (c, was) => {
        await paste(c, at(1, 4), '<table><tr><td>a</td><td></td></tr></table>')
        await shows(c, ['One', '^Chap', '[a|]', 'ter', 'End'])
        c.ed.undo()
        expect(await shows(c, ['One', '^Chapter', 'End'])).toBe(was)
      })
      // (last in the body: an empty paragraph follows the table)
      await solo(await bareDocx(para('One') + para('Chapter', pPr), { styles: STYLES }), async (c) => {
        caret(c, at(1, 2))
        c.ed.insertTable(1, 2)
        await shows(c, ['One', '^Chapter', '[|]', ''])
      })
    })

    test(`${name}: in a table cell; rows and columns made from the cell`, async () => {
      const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para('Chapter', pPr)}</w:tc></w:tr></w:tbl>`
      await solo(await bareDocx(para('One') + cell + para('End'), { styles: STYLES }), async (c, was) => {
        opEnter(c.ed, at('1.0.0.0', 4))
        await shows(c, ['One', '[^Chap/ter]', 'End'])
        c.ed.undo()
        expect(said(c.st.blocks)).toEqual(['One', '[^Chapter]', 'End'])
        expect(parasOf(await xmlOf(await c.client.call('save')))).toEqual(parasOf(was))
        caret(c, at('1.0.0.0', 0))
        c.ed.tableOp('rowBelow')
        await shows(c, ['One', '[^Chapter;]', 'End'])
        c.ed.tableOp('colRight')
        await shows(c, ['One', '[^Chapter|;|]', 'End'])
        caret(c, at('1.0.0.0', 0, '1.1.1.0'))
        expect(c.ed.mergeCells()).toBe(true)
        await shows(c, ['One', '[^Chapter;]', 'End'])
        caret(c, at('1.0.0.0', 0))
        expect(c.ed.unmergeCell()).toBe(true)
        await shows(c, ['One', '[^Chapter|;|]', 'End'])
      })
    })

    test(`${name}: the break turned off and on, before and after the Enter`, async () => {
      await solo(await doc(pPr), async (c, was) => {
        c.ed.setPara({ pageBreak: false }, {}, at(1, 0))
        await shows(c, ['One', 'Chapter', 'End'])
        opEnter(c.ed, at(1, 4))
        await shows(c, ['One', 'Chap', 'ter', 'End'])
        c.ed.setPara({ pageBreak: true }, {}, at(2, 0))
        await shows(c, ['One', 'Chap', '^ter', 'End'])
        opEnter(c.ed, at(2, 1))
        await shows(c, ['One', 'Chap', '^t', 'er', 'End'])
        c.ed.setPara({ pageBreak: false }, {}, at(2, 0))
        await shows(c, ['One', 'Chap', 't', 'er', 'End'])
        for (let i = 0; i < 5; i++) c.ed.undo()
        expect(await shows(c, ['One', '^Chapter', 'End'])).toBe(was)
      })
    })

    test(`${name}: with a page break in its text`, async () => {
      const cut = `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>First</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>Second</w:t></w:r></w:p>`
      const src = await bareDocx(para('One') + cut + para('End'), { styles: STYLES })
      await solo(src, async (c, was) => {
        opEnter(c.ed, at(1, 3))
        await shows(c, ['One', '^Fir', 'st', '^Second', 'End'])
        c.ed.undo()
        expect(await shows(c, ['One', '^First', '^Second', 'End'])).toBe(was)
        opEnter(c.ed, at(2, 3))
        await shows(c, ['One', '^First', '^Sec', 'ond', 'End'])
      })
      // (turned off for the paragraph: its first part says so, the second one starts a page all the same)
      await solo(src, async (c) => {
        c.ed.setPara({ pageBreak: false }, {}, at(1, 0))
        await shows(c, ['One', 'First', '^Second', 'End'])
        opEnter(c.ed, at(2, 3))
        await shows(c, ['One', 'First', '^Sec', 'ond', 'End'])
      })
    })
  }

  test('a page break in the text of a paragraph without the property stays as it is', async () => {
    const cut = '<w:p><w:r><w:t>First</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>Second</w:t></w:r></w:p>'
    await solo(await bareDocx(cut + para('End')), async (c, was) => {
      opEnter(c.ed, at(1, 3))
      const xml = await shows(c, ['First', '^Sec', 'ond', 'End'])
      expect(xml).not.toContain('pageBreakBefore')
      expect(xml.match(/w:type="page"/g)).toHaveLength(1)
      c.ed.undo()
      expect(await shows(c, ['First', '^Second', 'End'])).toBe(was)
      opEnter(c.ed, at(0, 3))
      await shows(c, ['Fir', 'st', '^Second', 'End'])
    })
  })

  test('a page break put in, then Enter', async () => {
    await solo(await bareDocx(para('One') + para('End')), async (c) => {
      caret(c, at(0, 1))
      c.ed.insertPageBreak()
      await shows(c, ['O', '^ne', 'End'])
      opEnter(c.ed, at(1, 1))
      await shows(c, ['O', '^n', 'e', 'End'])
      // (one more, in a paragraph that has none for that reason)
      caret(c, at(2, 0))
      c.ed.insertPageBreak()
      await shows(c, ['O', '^n', '', '^e', 'End'])
    })
  })

  test('the style picked afterwards says whether a page starts', async () => {
    for (const pPr of [DIRECT, STYLED])
      await solo(await doc(pPr), async (c) => {
        opEnter(c.ed, at(1, 4))
        await shows(c, ['One', '^Chap', 'ter', 'End'])
        c.ed.setPara({ style: 'Plain' }, {}, at(2, 0))
        expect(await shows(c, ['One', '^Chap', 'ter', 'End'])).not.toContain(OFF)
        c.ed.setPara({ style: 'Part' }, {}, at(2, 0))
        expect(await shows(c, ['One', '^Chap', '^ter', 'End'])).not.toContain(OFF)
        c.ed.undo()
        await shows(c, ['One', '^Chap', 'ter', 'End'])
      })
  })

  test('the style that follows says so too, at the end of a paragraph', async () => {
    await solo(await doc('<w:pStyle w:val="Part"/>'), async (c) => {
      opEnter(c.ed, at(1, 7))
      expect(await shows(c, ['One', '^Chapter', '', 'End'])).not.toContain(OFF)
    })
    await solo(await doc('<w:pStyle w:val="Lead"/>'), async (c) => {
      opEnter(c.ed, at(1, 7))
      await shows(c, ['One', 'Chapter', '^', 'End'])
    })
  })

  test('a style given another look keeps the halves as they are', async () => {
    await solo(await doc(STYLED), async (c) => {
      opEnter(c.ed, at(1, 4))
      await idle(c)
      c.ed.styled(await c.client.call('docx.styleSet', 'Chapter', { b: true, align: 'center' }))
      await sleep(5)
      await shows(c, ['One', '^Chap', 'ter', 'End'])
      for (const i of [1, 2]) expect((c.st.blocks[i] as Paragraph).ps.align).toBe('center')
    })
  })

  test('a file that turns the break of a style off keeps it so', async () => {
    await solo(await doc(STYLED + OFF), async (c, was) => {
      opEnter(c.ed, at(1, 4))
      expect((await shows(c, ['One', 'Chap', 'ter', 'End'])).split(OFF)).toHaveLength(3)
      c.ed.undo()
      expect(await shows(c, ['One', 'Chapter', 'End'])).toBe(was)
    })
  })
})

describe('docx: Enter before the engine has said what a style picked does', () => {
  /** `run` with and without waiting for the engine after each step; the same is shown and written */
  const both = async (src: Blob, run: (c: Opened, step: () => Promise<void>) => Promise<unknown>) => {
    const files: string[] = []
    for (const waits of [true, false])
      await solo(src, async (c) => {
        await run(c, async () => void (waits && (await idle(c))))
        await idle(c)
        files.push(await xmlOf(await c.client.call('save')))
      })
    expect(files[1]).toBe(files[0])
  }
  const cellDoc = () =>
    bareDocx(para('One') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${para('Chapter')}</w:tc></w:tr></w:tbl>` + para('End'), { styles: STYLES })

  test('a style with the break, Enter once and twice, taken back', async () => {
    await both(await doc(''), async (c, step) => {
      c.ed.setPara({ style: 'Chapter' }, {}, at(1, 0))
      await step()
      opEnter(c.ed, at(1, 4))
      await step()
      if (!c.ed.busy) await shows(c, ['One', '^Chap', 'ter', 'End'])
      opEnter(c.ed, at(2, 1))
      await shows(c, ['One', '^Chap', 't', 'er', 'End'])
      for (let i = 0; i < 3; i++) {
        c.ed.undo()
        await step()
      }
      expect(await shows(c, ['One', 'Chapter', 'End'])).toBe(await xmlOf(await doc('')))
    })
  })

  test('a style picked and at once undone, then Enter: nothing is written of it', async () => {
    await both(await doc(''), async (c, step) => {
      c.ed.setPara({ style: 'Chapter' }, {}, at(1, 0))
      await step()
      c.ed.undo()
      await step()
      opEnter(c.ed, at(1, 4))
      expect(await shows(c, ['One', 'Chap', 'ter', 'End'])).not.toMatch(/pageBreakBefore|pStyle/)
      c.ed.setPara({ style: 'Chapter' }, {}, at(2, 0))
      await shows(c, ['One', 'Chap', '^ter', 'End'])
    })
  })

  test('the style it had given back, and the property turned off, at once', async () => {
    await both(await doc(STYLED), async (c, step) => {
      c.ed.setPara({ style: 'Plain' }, {}, at(1, 0))
      await step()
      opEnter(c.ed, at(1, 4))
      await step()
      c.ed.setPara({ style: 'Chapter' }, {}, at(1, 0))
      await step()
      opEnter(c.ed, at(1, 2))
      expect(await shows(c, ['One', '^Ch', 'ap', 'ter', 'End'])).toContain(OFF)
    })
    await both(await doc(DIRECT), async (c, step) => {
      c.ed.setPara({ pageBreak: false }, {}, at(1, 0))
      await step()
      c.ed.setPara({ pageBreak: true }, {}, at(1, 0))
      await step()
      opEnter(c.ed, at(1, 4))
      await shows(c, ['One', '^Chap', 'ter', 'End'])
    })
  })

  test('at the end, where the style says which one follows', async () => {
    for (const [picked, want, off] of [['Chapter', '', true], ['Part', '', false], ['Lead', '^', false]] as const)
      await both(await doc(''), async (c, step) => {
        c.ed.setPara({ style: picked }, {}, at(1, 0))
        await step()
        opEnter(c.ed, at(1, 7))
        const xml = await shows(c, ['One', (picked === 'Lead' ? '' : '^') + 'Chapter', want, 'End'])
        expect(xml.includes(OFF)).toBe(off)
      })
  })

  test('in a table cell', async () => {
    await both(await cellDoc(), async (c, step) => {
      c.ed.setPara({ style: 'Chapter' }, {}, at('1.0.0.0', 0))
      await step()
      opEnter(c.ed, at('1.0.0.0', 4))
      await step()
      opEnter(c.ed, at('1.0.0.1', 1))
      await step()
      caret(c, at('1.0.0.0', 0))
      c.ed.tableOp('rowBelow')
      await shows(c, ['One', '[^Chap/t/er;]', 'End'])
    })
  })

  test('a style made from the text, then Enter', async () => {
    // (the built-in heading is not in the file: it is added, then given to the paragraph; the second one has the break)
    for (const [target, src, want] of [['@h1', await doc(''), 'Chap'], ['Chapter', await doc(''), '^Chap']] as const)
      await solo(src, async (c) => {
        caret(c, at(1, 2))
        await c.ed.updateStyle(target)
        opEnter(c.ed, at(1, 4))
        await shows(c, ['One', want, 'ter', 'End'])
      })
  })

  test('a heading pasted, with paragraphs after it', async () => {
    const h1 = (c: Opened, next?: string) => {
      c.ed.styles = [{ id: 'Heading1', name: 'heading 1', next }] as StyleInfo[]
    }
    const sids = (c: Opened) => c.st.blocks.map((b) => (b as Paragraph).sid)
    for (const next of [undefined, 'Normal'])
      for (const [into, pPr] of [['Normal', ''], ['Sub', '<w:pStyle w:val="Sub"/>']] as const) {
        const src = await bareDocx(para('One') + para('Chapter', pPr) + para('End'), { styles: HEADING(next) + style('Sub') })
        await solo(src, async (c, was) => {
          h1(c, next)
          await paste(c, at(1, 4), '<h1>A</h1><p>B</p>')
          expect(await shows(c, ['One', '^ChapA', 'Bter', 'End'])).not.toContain(OFF)
          expect(sids(c)).toEqual(['Normal', 'Heading1', into, 'Normal'])
          c.ed.undo()
          expect(await shows(c, ['One', 'Chapter', 'End'])).toBe(was)
          await paste(c, at(1, 4), '<h1>A</h1><p>B</p><p>C</p>')
          await shows(c, ['One', '^ChapA', 'B', 'Cter', 'End'])
          expect(sids(c)).toEqual(['Normal', 'Heading1', next ?? into, next ?? into, 'Normal'])
        })
      }
    // each heading pasted is one of its own, a list item after one is not a heading
    await solo(await bareDocx(para('One') + para('End'), { styles: HEADING() }), async (c) => {
      h1(c)
      await paste(c, at(0, 3), '<p>x</p><h1>A</h1><h1>B</h1><ul><li>l</li></ul><p>z</p>')
      await shows(c, ['Onex', '^A', '^B', 'l', 'z', 'End'])
      expect(sids(c)).toEqual(['Normal', 'Heading1', 'Heading1', 'Normal', 'Normal', 'Normal'])
    })
    // into a paragraph whose own style has the break: what is left of it after the paste does not start a page
    await solo(await bareDocx(para('One') + para('Chapter', STYLED) + para('End'), { styles: STYLES + HEADING() }), async (c) => {
      h1(c)
      await paste(c, at(1, 4), '<h1>A</h1><p>B</p>')
      await shows(c, ['One', '^ChapA', 'Bter', 'End'])
    })
  })

  test('a document without a page break says nothing of one', async () => {
    await solo(await doc(''), async (c) => {
      opEnter(c.ed, at(1, 4))
      opInsert(c.ed, at(2, 0), 'a\nb')
      caret(c, at(2, 0))
      c.ed.insertTable(1, 1)
      expect(await xmlOf(await c.client.call('save'))).not.toContain('pageBreakBefore')
    })
  })
})

describe('collab docx: a paragraph made from one with "page break before"', () => {
  async function join(hub: CollabHub, name: string, src: Blob) {
    const x = await load(src)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) }
  }
  type Copy = Awaited<ReturnType<typeof join>>
  async function settle(cs: Copy[]) {
    for (let i = 0; i < 500; i++) {
      await sleep(3)
      await Promise.all(cs.map((c) => c.collab.session.idle()))
      if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  async function same(cs: Copy[], want: string[]) {
    await settle(cs)
    const files: string[] = []
    for (const c of cs) files.push(await shows(c, want))
    expect(new Set(files).size).toBe(1)
    expect(new Set(await Promise.all(cs.map((c) => c.client.call('collab.digest')))).size).toBe(1)
  }
  async function room(src: Blob, run: (cs: Copy[], hub: CollabHub) => Promise<void>) {
    const hub = new CollabHub()
    const cs = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
    try {
      await settle(cs)
      await run(cs, hub)
    } finally {
      for (const c of cs) {
        c.collab.close()
        c.client.destroy()
      }
    }
  }

  test('every copy has it, one that joins late too; undo gives the file back', async () => {
    for (const pPr of [DIRECT, STYLED]) {
      const src = await doc(pPr)
      await room(src, async (cs, hub) => {
        opEnter(cs[0].ed, at(1, 4))
        await same(cs, ['One', '^Chap', 'ter', 'End'])
        cs[0].ed.undo()
        await same(cs, ['One', '^Chapter', 'End'])
        for (const c of cs) expect(await xmlOf(await c.client.call('save'))).toBe(await xmlOf(src))
        cs[0].ed.redo()
        await same(cs, ['One', '^Chap', 'ter', 'End'])
        opEnter(cs[1].ed, at(2, 1))
        const want = ['One', '^Chap', 't', 'er', 'End']
        await same(cs, want)
        // the whole history
        const late = await join(hub, 'Cy', src)
        cs.push(late)
        await same(cs, want)
        // a snapshot
        const taken = await DocumentClient.open(src, { worker: false })
        const snap = await compact(taken, { batches: hub.rooms.get('d')!.log })
        const fresh = await DocumentClient.open(src, { worker: false })
        await compact(fresh, { from: decode<Snapshot>(encode(snap)), batches: [] })
        expect(await fresh.call('collab.digest')).toBe((await late.client.call('collab.digest'))!)
        for (const c of [taken, fresh]) c.destroy()
      })
    }
  })

  test('a style picked and Enter at once, a heading pasted: every copy has the same', async () => {
    await room(await doc(''), async (cs, hub) => {
      cs[0].ed.setPara({ style: 'Chapter' }, {}, at(1, 0))
      opEnter(cs[0].ed, at(1, 4))
      await same(cs, ['One', '^Chap', 'ter', 'End'])
      cs[1].ed.setPara({ style: 'Plain' }, {}, at(2, 0))
      cs[1].ed.setPara({ style: 'Chapter' }, {}, at(2, 0))
      opEnter(cs[1].ed, at(2, 1))
      await same(cs, ['One', '^Chap', '^t', 'er', 'End'])
      cs[0].ed.styles = [{ id: 'Chapter', name: 'heading 1' }] as StyleInfo[]
      await paste(cs[0], at(0, 3), '<h1>A</h1><p>B</p>')
      const want = ['^OneA', 'B', '^Chap', '^t', 'er', 'End']
      await same(cs, want)
      cs.push(await join(hub, 'Cy', await doc('')))
      await same(cs, want)
    })
  })

  test('Enter while the other types in the paragraph, whoever the hub has first', async () => {
    for (const pPr of [DIRECT, STYLED])
      for (const first of [0, 1])
        await room(await doc(pPr), async (cs) => {
          const edits = [() => opEnter(cs[0].ed, at(1, 4)), () => opInsert(cs[1].ed, at(1, 7), '!')]
          edits[first]()
          await sleep(2)
          edits[1 - first]()
          await same(cs, ['One', '^Chap', 'ter!', 'End'])
        })
  })

  test('the Enter of an older editor: both halves break in the file, and are shown so', async () => {
    for (const pPr of [DIRECT, STYLED])
      await room(await doc(pPr), async (cs) => {
        // (as it sent it: nothing said of the second half's break)
        const p = cs[0].st.blocks[1] as Paragraph
        const [r] = p.runs as (RRun & { text: string })[]
        const half = (text: string) => [{ ...r, text }] as Paragraph['runs']
        const op: DocxOp = {
          t: 'paras', before: [p.pid!], base: ['Chapter'],
          next: [{ ...p, runs: half('Chap'), edited: true, keepSect: false }, { ...p, runs: half('ter'), pid: 2_990_000_001, from: p.pid, orig: [], edited: true, keepSect: true, pb: false, ver: 0 }] as unknown as Paragraph[],
        }
        await (cs[0].collab.session as unknown as { submit(op: DocxOp): Promise<unknown> }).submit(op)
        await same(cs, ['One', '^Chap', '^ter', 'End'])
        // and an Enter in it is one of today
        opEnter(cs[1].ed, at(2, 1))
        await same(cs, ['One', '^Chap', '^t', 'er', 'End'])
      })
  })
})
