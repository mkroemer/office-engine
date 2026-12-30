/**
 * The commands on the text of a slide: what they change (the text selected, fields with it, a paragraph without text),
 * what they write (the file's sizes, nothing where the file inherits), and what Undo takes back.
 */
import { describe, expect, test } from 'bun:test'
import { htmlToParas } from '../src/core/html'
import { docxBodyHtml } from '../src/react/file/text'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { SlideModel, SlideOp } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { stepSize } from '../src/react/edit/format-values'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

const run = (text: string, rPr = '', kids = '') => `<a:r><a:rPr lang="en-US"${rPr}>${kids}</a:rPr><a:t>${text}</a:t></a:r>`
const field = (rPr: string | undefined, type = 'slidenum') => `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="${type}">${rPr === undefined ? '' : `<a:rPr lang="en-US"${rPr}/>`}<a:t>1</a:t></a:fld>`
const para = (runs: string, pPr = '', end = '') => `<a:p>${pPr}${runs}${end}</a:p>`
const fill = (hex: string) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`

function deck(paras: string, o: { body?: string; style?: string } = {}) {
  const z = { ...SAMPLE }
  const shape =
    '<p:sp><p:nvSpPr><p:cNvPr id="900" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="4000000"/></a:xfrm></p:spPr>' +
    `<p:txBody><a:bodyPr>${o.body ?? ''}</a:bodyPr><a:lstStyle>${o.style ?? ''}</a:lstStyle>${paras}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shape + '</p:spTree>'))
  return zipSync(z)
}

async function editorOn(client: DocumentClient) {
  const editor = new PptxEditor(client)
  const begin = async () => {
    const model = (await client.call('pptx.slide', 0)) as SlideModel
    const el = model.els.find((e) => e.t === 'shape' && e.sid === 900)
    if (el?.t !== 'shape' || !el.text) throw new Error('no box')
    editor.begin(0, 900, el.text)
    select(0, 0)
    return el.text
  }
  /** selects from offset `o` of paragraph `pa` to offset `o2` of paragraph `pa2` (none: a caret) */
  const select = (pa: number, o: number, pa2 = pa, o2 = o) => {
    editor.input.lastSel = { a: { pa: String(pa), o }, f: { pa: String(pa2), o: o2 } }
  }
  const all = () => select(0, 0, editor.paras.length - 1, plen(editor.paras[editor.paras.length - 1].runs))
  const sel = (): Sel => editor.input.lastSel!
  const after = () => {
    if (editor.pendingSel) editor.input.lastSel = editor.pendingSel
    editor.pendingSel = null
  }
  const type = (text: string) => (opInsert(editor, sel(), text), after())
  const backspace = () => (opBackspace(editor, sel()), after())
  const enter = () => (opEnter(editor, sel()), after())
  /** the paragraphs of the box as saved */
  const saved = async () => {
    await editor.flush()
    const zip = await ZipArchive.open(new BlobSource((await client.call('save')) as Blob))
    const xml = await zip.text('ppt/slides/slide1.xml')
    return xml.slice(xml.indexOf('name="T"')).split('</p:txBody>')[0].replace(/^.*?<\/a:lstStyle>|^.*?<a:lstStyle\/>/s, '')
  }
  const text = await begin()
  return { editor, begin, select, all, type, backspace, enter, saved, text, after }
}

async function session(paras: string, o: { body?: string; style?: string } = {}) {
  const engine = new Engine(() => {})
  await engine.open(new Blob([deck(paras, o) as BlobPart]), { name: 'a.pptx' })
  const client = { call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient
  const history = () => engine.call('pptx.history', []) as Promise<{ undo: number; redo: number }>
  return { ...(await editorOn(client)), client, engine, history }
}

const attrs = (xml: string, name: string) => [...xml.matchAll(new RegExp(` ${name}="([^"]*)"`, 'g'))].map((m) => m[1])

describe('larger and smaller go by each run’s own size (#821)', () => {
  const two = para(run('Total ', ' sz="2400"') + run('1,250', ' sz="4000"'))
  for (const [d, sizes] of [[1, ['2800', '4400']], [-1, ['2000', '3600']]] as const) {
    test(d > 0 ? 'Increase' : 'Decrease', async () => {
      const s = await session(two)
      s.all()
      s.editor.stepSize(d)
      expect(attrs(await s.saved(), 'sz')).toEqual([...sizes])
    })
  }

  test('a part of each run, over two paragraphs, selected backwards', async () => {
    const s = await session(para(run('aabb', ' sz="1200"')) + para(run('ccdd', ' sz="2000"')))
    s.select(1, 2, 0, 2)
    s.editor.stepSize(1)
    const xml = await s.saved()
    expect(attrs(xml, 'sz')).toEqual(['1200', '1400', '2400', '2000'])
    expect(xml.match(/<a:t>[^<]*/g)).toEqual(['<a:t>aa', '<a:t>bb', '<a:t>cc', '<a:t>dd'])
  })

  test('with a caret, the size typed next, a step for each press', async () => {
    const s = await session(para(run('ab', ' sz="2400"')))
    s.select(0, 2)
    s.editor.stepSize(1)
    s.editor.stepSize(1)
    expect(s.editor.state()!.sz).toBe(32)
    s.type('c')
    expect(attrs(await s.saved(), 'sz')).toEqual(['2400', '3200'])
  })

  test('a run of the size a level gives steps from that size', async () => {
    const s = await session(para(run('a')), { style: '<a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr>' })
    s.all()
    s.editor.stepSize(1)
    expect(attrs((await s.saved()).split('</a:p>')[0], 'sz')).toEqual(['3600'])
  })

  test('the sizes gone through', () => {
    expect([1, 7, 8, 10, 40, 72, 96, 100, 400].map((n) => stepSize(n, 1))).toEqual([2, 8, 9, 10.5, 44, 80, 100, 110, 400])
    expect([1, 7, 8, 9, 44, 96, 100, 120, 10.2].map((n) => stepSize(n, -1))).toEqual([1, 6, 7, 8, 40, 88, 96, 110, 10])
  })
})

describe('in a box that shrinks its text, a size is that of the file (#694)', () => {
  const body = '<a:normAutofit fontScale="62500" lnSpcReduction="20000"/>'
  const five = ['one', 'two'].map((t) => para(run(t, ' sz="3200"'))).join('')

  test('the box says 32 for text drawn at 20; a step and a typed size are written as said, and drawn shrunk', async () => {
    for (const [act, sz] of [['step', 36], ['type', 24]] as const) {
      const s = await session(five, { body })
      s.all()
      expect(s.editor.state()!.sz).toBe(32)
      if (act === 'step') s.editor.stepSize(1)
      else s.editor.setSize(24)
      expect(s.editor.state()!.sz).toBe(sz)
      expect(s.editor.text()!.paras.map((p) => p.runs[0].sz)).toEqual([sz * 0.625, sz * 0.625])
      const xml = await s.saved()
      expect(attrs(xml, 'sz')).toEqual([String(sz * 100), String(sz * 100)])
      // read back after the write: the same
      expect(s.editor.state()!.sz).toBe(sz)
      s.editor.stepSize(-1)
      expect(attrs(await s.saved(), 'sz')[0]).toBe(String(stepSize(sz, -1) * 100))
    }
  })

  test('at a caret, and in an empty paragraph', async () => {
    const s = await session(para(run('a', ' sz="3200"')) + para('', '', '<a:endParaRPr lang="en-US" sz="2000"/>'), { body })
    s.select(0, 1)
    expect(s.editor.state()!.sz).toBe(32)
    s.editor.stepSize(1)
    expect(s.editor.state()!.sz).toBe(36)
    s.type('b')
    s.select(1, 0)
    expect(s.editor.state()!.sz).toBe(20)
    s.type('c')
    expect(attrs(await s.saved(), 'sz')).toEqual(['3200', '3600', '2000', '2000'])
  })
})

describe('fields are formatted with the text around them (#824)', () => {
  const line = para(run('Page ', ' sz="2400"') + field(' sz="2400"') + run(' end', ' sz="2400"'))

  test('bold and larger: all three parts', async () => {
    const s = await session(line)
    s.all()
    s.editor.toggle('b')
    s.editor.stepSize(1)
    const xml = await s.saved()
    expect(attrs(xml, 'sz')).toEqual(['2800', '2800', '2800'])
    expect(attrs(xml, 'b')).toEqual(['1', '1', '1'])
    expect(xml).toContain('type="slidenum"><a:rPr lang="en-US" sz="2800" b="1"/><a:t>1</a:t></a:fld>')
  })

  test('the field alone: switched on and off again, though the text before it is not bold', async () => {
    const s = await session(line)
    s.select(0, 5, 0, 6)
    s.editor.toggle('b')
    expect(s.editor.state()!.b).toBe(true)
    expect(attrs(await s.saved(), 'b')).toEqual(['1'])
    s.editor.toggle('b')
    expect(attrs(await s.saved(), 'b')).toEqual(['0'])
  })

  test('a field without properties gets them before its text; colour, then Undo', async () => {
    const s = await session(para(field(undefined, 'datetime1')))
    s.all()
    s.editor.setColor('#ff0000')
    expect(await s.saved()).toMatch(/type="datetime1"><a:rPr><a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill><\/a:rPr><a:t>/)
    s.editor.undo()
    expect(await s.saved()).not.toContain('FF0000')
  })

  test('formatted again after the box was left and entered', async () => {
    const s = await session(line)
    s.all()
    s.editor.toggle('b')
    await s.saved()
    s.editor.end()
    await s.editor.flush()
    await s.begin()
    s.all()
    s.editor.toggle('i')
    const xml = await s.saved()
    expect(attrs(xml, 'b')).toEqual(['1', '1', '1'])
    expect(attrs(xml, 'i')).toEqual(['1', '1', '1'])
  })
})

describe('a change of level keeps the indents, bullets off takes the hanging one (#822)', () => {
  const item = '<a:pPr marL="457200" indent="-457200"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>'
  const pPr = (xml: string) => [...xml.matchAll(/<a:pPr[^>]*>/g)].map((m) => m[0])

  test('Increase indent moves the margin a level; left, entered and decreased, it is as before', async () => {
    const s = await session(para(run('item'), item))
    s.editor.indentLevel(1)
    expect(pPr(await s.saved())).toEqual(['<a:pPr marL="914400" indent="-457200" lvl="1">'])
    s.editor.end()
    await s.editor.flush()
    await s.begin()
    s.editor.indentLevel(-1)
    expect(pPr(await s.saved())).toEqual(['<a:pPr marL="457200" indent="-457200">'])
  })

  test('a paragraph with no margins of its own gets none', async () => {
    const s = await session(para(run('plain')))
    s.editor.indentLevel(1)
    expect(await s.saved()).toContain('<a:pPr lvl="1"/>')
  })

  test('off: no margin and no indent, the inherited one neither; on again: hanging', async () => {
    const s = await session(para(run('item')), { style: '<a:lvl1pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:lvl1pPr>' })
    s.editor.toggleBullet('bullet')
    expect(s.editor.text()!.paras[0]).toMatchObject({ marL: 0, indent: 0 })
    expect(await s.saved()).toContain('<a:pPr marL="0" indent="0"><a:buNone/></a:pPr>')
    s.editor.end()
    await s.editor.flush()
    await s.begin()
    s.editor.toggleBullet('bullet')
    expect(await s.saved()).toContain('marL="342900" indent="-342900"')
  })

  test('off at the second level keeps the level’s place, and a level with bullets off moves it', async () => {
    const s = await session(para(run('item'), '<a:pPr lvl="1" marL="914400" indent="-457200"><a:buChar char="•"/></a:pPr>'))
    s.editor.toggleBullet('bullet')
    expect(await s.saved()).toContain('<a:pPr lvl="1" marL="457200" indent="0"><a:buNone/>')
    s.editor.indentLevel(-1)
    expect(await s.saved()).toContain('<a:pPr marL="0" indent="0"><a:buNone/>')
  })

  test('off over a selection leaves a paragraph that is no list item as it is', async () => {
    const s = await session(para(run('item'), item) + para(run('first line'), '<a:pPr indent="457200"/>'))
    s.all()
    s.editor.toggleBullet('bullet')
    expect(await s.saved()).toContain('<a:pPr indent="457200"/>')
  })
})

describe('Tab over selected paragraphs is the level, no character in their place (#636)', () => {
  const lvls = (s: Awaited<ReturnType<typeof session>>) => s.editor.paras.map((p) => p.pp?.lvl ?? p.base.lvl ?? 0)
  const tab = (s: Awaited<ReturnType<typeof session>>, shift = false) => s.editor.tab(s.editor.input.lastSel!, shift)
  const three = para(run('one')) + para(run('two')) + para(run('three'))

  test('several, all the text of one; not a part of a line, nor the caret', async () => {
    const s = await session(three)
    s.select(0, 1, 1, 2)
    expect([tab(s), lvls(s)]).toEqual([true, [1, 1, 0]])
    s.select(2, 0, 2, 5)
    expect([tab(s), lvls(s)]).toEqual([true, [1, 1, 1]])
    s.select(0, 0, 1, 0)
    expect([tab(s, true), lvls(s)]).toEqual([true, [0, 1, 1]])
    s.select(0, 0, 0, 2)
    expect([tab(s), lvls(s)]).toEqual([false, [0, 1, 1]])
    s.select(0, 3)
    expect([tab(s), tab(s, true), lvls(s)]).toEqual([false, true, [0, 1, 1]])
    expect(await s.saved()).toContain('two')
  })

  test('nothing to take back: no step, and Redo stays', async () => {
    const s = await session(three)
    s.all()
    tab(s)
    s.editor.undo()
    s.all()
    const was = s.editor.paras
    expect([tab(s, true), s.editor.paras === was]).toEqual([true, true])
    s.editor.redo()
    expect(lvls(s)).toEqual([1, 1, 1])
  })
})

describe('Clear formatting takes what the run says of its look away (#823)', () => {
  test('nothing is written where nothing was, and a symbol font stays however it is named', async () => {
    const symbol = '<a:latin typeface="Wingdings"/>'
    const s = await session(para(run('J', ' b="1"', symbol) + '<a:r><a:t>plain</a:t></a:r>' + field(undefined)))
    s.all()
    s.editor.clearFormat()
    expect((await s.saved()).split('</a:p>')[0]).toBe(
      `<a:p><a:r><a:rPr lang="en-US">${symbol}</a:rPr><a:t>J</a:t></a:r><a:r><a:t>plain</a:t></a:r><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:t>1</a:t></a:fld>`,
    )
  })

  const styled = run('Styled', ' sz="4000" b="1" spc="100"', `${fill('C00000')}<a:latin typeface="Georgia"/>`)

  test('nothing is left but the language; nothing is written as off', async () => {
    const s = await session(para(styled))
    s.all()
    s.editor.clearFormat()
    expect(await s.saved()).toBe('<a:p><a:r><a:rPr lang="en-US"/><a:t>Styled</a:t></a:r></a:p>')
    expect(s.editor.state()).toMatchObject({ b: false, sz: 18, font: expect.anything() })
  })

  test('the look is the level’s: bold where that is bold, its size and colour', async () => {
    const s = await session(para(run('t', ' sz="2000" b="0"')), { style: `<a:lvl1pPr><a:defRPr sz="3200" b="1">${fill('00B050')}</a:defRPr></a:lvl1pPr>` })
    s.all()
    s.editor.clearFormat()
    expect(s.editor.state()).toMatchObject({ b: true, sz: 32, color: '#00b050' })
    expect((await s.saved()).split('</a:p>')[0]).toBe('<a:p><a:r><a:rPr lang="en-US"/><a:t>t</a:t></a:r>')
  })

  test('a link and a symbol font stay; a field is cleared too; what is set after goes on top', async () => {
    const s = await session(para(run('a', ' b="1"', '<a:sym typeface="Wingdings"/><a:hlinkClick r:id="rId1"/>') + field(' i="1"')))
    s.all()
    s.editor.clearFormat()
    s.editor.toggle('u')
    const xml = await s.saved()
    expect(xml).toContain('<a:rPr lang="en-US" u="sng"><a:sym typeface="Wingdings"/><a:hlinkClick r:id="rId1"/></a:rPr>')
    expect(xml).toContain('type="slidenum"><a:rPr lang="en-US" u="sng"/>')
    expect(xml).not.toContain(' b="')
    expect(xml).not.toContain(' i="')
  })

  test('at a caret: the text typed next has none of the run’s look, a choice made before it none either', async () => {
    const s = await session(para(styled))
    s.select(0, 6)
    s.editor.toggle('i')
    s.editor.clearFormat()
    s.type('x')
    expect(await s.saved()).toContain('<a:r><a:rPr lang="en-US"/><a:t>x</a:t></a:r>')
  })

  test('over two paragraphs from the middle, selected backwards, with an empty one between', async () => {
    const s = await session(para(run('abcd', ' b="1"')) + para('', '', '<a:endParaRPr lang="en-US" b="1"/>') + para(run('efgh', ' b="1"')))
    s.select(2, 2, 0, 2)
    s.editor.clearFormat()
    const xml = await s.saved()
    expect(attrs(xml, 'b')).toEqual(['1', '1'])
    expect(xml).toContain('<a:endParaRPr lang="en-US"/>')
  })

  test('a selection that ends at the start of an empty paragraph does not have it', async () => {
    const s = await session(para(run('ab')) + para('', '', '<a:endParaRPr lang="en-US" b="1"/>'))
    s.select(0, 0, 1, 0)
    s.editor.clearFormat()
    expect(await s.saved()).toContain('<a:endParaRPr lang="en-US" b="1"/>')
  })
})

describe('text keeps its look in a box that is emptied (#695)', () => {
  const look = ' sz="4400" b="1"'
  const inner = `${fill('C00000')}<a:latin typeface="Georgia"/>`
  const heading = para(run('Revenue 2025', look, inner))
  const kept = `<a:rPr lang="en-US" sz="4400" b="1">${inner}</a:rPr>`

  test('select all, Backspace, type', async () => {
    const s = await session(heading)
    s.all()
    s.backspace()
    expect(s.editor.state()).toMatchObject({ sz: 44, b: true, color: '#c00000' })
    expect(s.editor.text()!.paras[0]).toMatchObject({ endSz: 44, end: { b: true, color: '#c00000' } })
    s.type('Cost 2026')
    expect(await s.saved()).toBe(`<a:p><a:r>${kept}<a:t>Cost 2026</a:t></a:r></a:p>`)
  })

  test('typing over the whole text', async () => {
    const s = await session(heading)
    s.all()
    s.type('Cost')
    expect(await s.saved()).toBe(`<a:p><a:r>${kept}<a:t>Cost</a:t></a:r></a:p>`)
  })

  test('emptied, left and entered again: the look is in the end of the paragraph', async () => {
    const s = await session(heading)
    s.all()
    s.backspace()
    expect(await s.saved()).toBe(`<a:p>${kept.replaceAll('a:rPr', 'a:endParaRPr')}</a:p>`)
    s.editor.end()
    await s.editor.flush()
    await s.begin()
    expect(s.editor.state()).toMatchObject({ sz: 44, b: true })
    s.type('Cost')
    // (the colour and the font are the end mark's, which the run is made from)
    expect(await s.saved()).toContain(`<a:r>${kept}<a:t>Cost</a:t></a:r>`)
  })

  test('letter by letter, from a box of two runs and two paragraphs; Undo takes all back', async () => {
    const s = await session(para(run('ab', ' sz="4400"')) + para(run('c', ' sz="2000"')))
    const before = await s.saved()
    s.select(1, 1)
    for (let i = 0; i < 4; i++) s.backspace()
    expect(await s.saved()).toContain('<a:endParaRPr lang="en-US" sz="4400"/>')
    for (let i = 0; i < 8; i++) s.editor.undo()
    expect(await s.saved()).toBe(before)
  })

  test('Enter at the start and at the end of a line leave empty lines of its look', async () => {
    const s = await session(heading)
    s.enter()
    s.select(1, 12)
    s.enter()
    const xml = await s.saved()
    expect(xml.match(/<a:endParaRPr lang="en-US" sz="4400" b="1">/g)).toHaveLength(2)
  })

  test('a format given to an empty paragraph is that of its text', async () => {
    const s = await session(para(run('a')) + para('', '', '<a:endParaRPr lang="en-US"/>') + para(run('b')))
    s.all()
    s.editor.toggle('b')
    expect(await s.saved()).toContain('<a:endParaRPr lang="en-US" b="1"/>')
    s.select(1, 0)
    s.type('x')
    expect(await s.saved()).toContain('<a:r><a:rPr lang="en-US" b="1"/><a:t>x</a:t></a:r>')
  })

  test('a paragraph that was empty tells the look it inherits, to text typed there', async () => {
    const s = await session('<a:p><a:endParaRPr lang="en-US"/></a:p>', { style: `<a:lvl1pPr><a:defRPr sz="3200">${fill('FFFFFF')}</a:defRPr></a:lvl1pPr>` })
    s.type('Plan')
    expect(s.editor.text()!.paras[0].runs[0]).toMatchObject({ color: '#ffffff', sz: 32 })
    expect(await s.saved()).toBe('<a:p><a:r><a:rPr lang="en-US"/><a:t>Plan</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>')
  })
})

describe('Undo in a text that has nothing more to take back (#818)', () => {
  test('says so, and the steps of the text leave the history: Redo in the box brings them again', async () => {
    const s = await session(para(run('Title')))
    const pasts: boolean[] = []
    s.editor.onPast = (redo) => pasts.push(redo)
    s.editor.undo()
    expect(pasts).toEqual([false])
    s.select(0, 5)
    s.type(' WRONG')
    await s.editor.flush()
    s.editor.undo()
    s.editor.redo()
    s.editor.redo()
    // (typed since: nothing of the presentation's to bring back)
    expect(pasts).toEqual([false])
    s.editor.undo()
    s.editor.end()
    await s.editor.flush()
    expect(await s.history()).toEqual({ undo: 0, redo: 0 })
    expect(await s.saved()).toContain('<a:t>Title</a:t>')
  })

  test('the alignment made between two runs of typing is taken back in its turn', async () => {
    const s = await session(para(run('Title')))
    const anchor = () => s.client.call('pptx.shapes', 0, [{ op: 'anchor', sid: 900, anchor: 'b' }])
    s.type('ABC ')
    s.editor.apart(anchor)
    s.select(0, 9)
    s.type(' x')
    await s.editor.flush()
    const undo = async () => {
      await s.client.call('pptx.undo', false)
      const xml = strFromU8(unzipSync(new Uint8Array(await ((await s.client.call('save')) as Blob).arrayBuffer()))['ppt/slides/slide1.xml'])
      return [xml.match(/<a:t>[^<]*Title[^<]*<\/a:t>/)![0], /anchor="b"/.test(xml)]
    }
    expect((await s.history()).undo).toBe(3)
    expect(s.editor.typed).toBe(true)
    s.editor.end()
    await s.editor.flush()
    expect(await undo()).toEqual(['<a:t>ABC Title</a:t>', true])
    expect(await undo()).toEqual(['<a:t>ABC Title</a:t>', false])
    expect(await undo()).toEqual(['<a:t>Title</a:t>', false])
  })

  test('typing undone, then an alignment: no empty step between it and what was before', async () => {
    const s = await session(para(run('Title')))
    await s.client.call('pptx.shapes', 0, [{ op: 'fill', top: 900, color: '#ff0000' }])
    s.type('a')
    await s.editor.flush()
    s.editor.undo()
    s.editor.apart(() => s.client.call('pptx.shapes', 0, [{ op: 'anchor', sid: 900, anchor: 'b' }]))
    await s.editor.flush()
    expect((await s.history()).undo).toBe(2)
  })

  test('in a room: the writes of a text undone in the box are no steps, and both copies are alike', async () => {
    const hub = new CollabHub()
    const open = async (name: string) => {
      const client = await DocumentClient.open(new Blob([deck(para(run('Title'))) as BlobPart]), { worker: false, name: 'a.pptx' })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name } }) }
    }
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all([a, b].map((x) => x.collab.session.idle()))
        if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    const a = await open('Ann')
    const b = await open('Bob')
    await settle()
    await a.client.call('pptx.shapes', 0, [{ op: 'anchor', sid: 900, anchor: 'b' }])
    const s = await editorOn(a.client)
    s.type('one ')
    await s.editor.flush()
    s.type('two ')
    await s.editor.flush()
    for (let i = 0; i < 8; i++) s.editor.undo()
    await s.editor.flush()
    s.editor.end()
    await s.editor.flush()
    expect(await a.client.call('pptx.history')).toEqual({ undo: 1, redo: 0 })
    await a.client.call('pptx.undo', false)
    await settle()
    const xml = async (x: typeof a) => strFromU8(unzipSync(new Uint8Array(await ((await x.client.call('save')) as Blob).arrayBuffer()))['ppt/slides/slide1.xml'])
    expect(await xml(a)).toBe(await xml(b))
    expect(await xml(a)).toContain('<a:t>Title</a:t>')
    expect(await xml(a)).not.toContain('anchor="b"')
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)
})

describe('in a room, only what a person typed and undid again, with nobody else in between, leaves their history (#818)', () => {
  /** two people on one box; `settle` waits until both have all of it */
  async function room(transport = (hub: CollabHub): MemoryTransport => new MemoryTransport(hub)) {
    const hub = new CollabHub()
    const open = async (name: string) => {
      const client = await DocumentClient.open(new Blob([deck(para(run('Title'))) as BlobPart]), { worker: false, name: 'a.pptx' })
      return { client, collab: startCollab(client, { transport: transport(hub), room: 'r', user: { name } }) }
    }
    const a = await open('Ann')
    const b = await open('Bob')
    const both = [a, b]
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 2))
        await Promise.all(both.map((x) => x.collab.session.idle()))
        if (both.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    const xml = async (x: typeof a) => strFromU8(unzipSync(new Uint8Array(await ((await x.client.call('save')) as Blob).arrayBuffer()))['ppt/slides/slide1.xml'])
    const text = async (x: typeof a) => [...(await xml(x)).split('name="T"')[1].split('</p:txBody>')[0].matchAll(/<a:t>([^<]*)/g)].map((m) => m[1]).join('')
    const history = async (x: typeof a) => ((await x.client.call('pptx.history')) as { undo: number }).undo
    const close = () => {
      for (const x of both) {
        x.collab.close()
        x.client.destroy()
      }
    }
    await settle()
    return { a, b, settle, xml, text, history, close }
  }
  type Room = Awaited<ReturnType<typeof room>>
  type Box = Awaited<ReturnType<typeof editorOn>>
  const undoAll = async (s: Box) => {
    while (s.editor.typed) s.editor.undo()
    await s.editor.flush()
    s.editor.end()
    await s.editor.flush()
  }

  const read = async (x: Room['a']) => (await x.client.call('pptx.slide', 0)) as SlideModel

  /** holds back what it is given to send, until `release` */
  class Held extends MemoryTransport {
    private held?: Parameters<MemoryTransport['send']>[0][]
    hold() {
      this.held = []
    }
    release() {
      for (const m of this.held!.splice(0)) super.send(m)
      this.held = undefined
    }
    override send(m: Parameters<MemoryTransport['send']>[0]) {
      if (this.held) this.held.push(m)
      else super.send(m)
    }
  }
  /** an input method's composition in the box, ended with `data` by `end` */
  const compose = (s: Box) => {
    const input = s.editor.input as unknown as { composing: Sel | null; onCompEnd(e: { data: string }): void }
    input.composing = s.editor.input.lastSel
    return (data: string) => (input.onCompEnd({ data }), s.after())
  }

  test('no view hears of the slide with what was typed here taken off, while it is put on again over another’s change (#690)', async () => {
    const lines: Held[] = []
    const r = await room((hub) => (lines.push(new Held(hub)), lines.at(-1)!))
    const s = await editorOn(r.a.client)
    const heard: string[] = []
    r.a.client.on('collab:pptx', ({ slide, model }) => {
      if (slide !== 0 || !model) return
      s.editor.incoming(model)
      s.after()
      const el = model.els.find((e) => e.t === 'shape' && e.sid === 900)
      heard.push(el?.t === 'shape' ? el.text!.paras[0].runs.map((x) => x.text).join('') : '')
      heard.push(s.editor.paras[0].runs.map((x) => x.text).join(''))
    })
    // Ann's words are on their way when Bob's change of the same slide arrives
    lines[0].hold()
    s.select(0, 5)
    s.type(' ann')
    await s.editor.flush()
    await r.b.client.call('pptx.shapes', 0, [{ op: 'fill', top: 900, color: '#ff0000' }])
    for (let i = 0; i < 300 && !r.a.collab.session.rev; i++) await new Promise((ok) => setTimeout(ok, 2))
    await r.a.collab.session.idle()
    expect(r.a.collab.pending).toBeGreaterThan(0)
    lines[0].release()
    await r.settle()
    expect(heard.length).toBeGreaterThan(0)
    expect([...new Set(heard)]).toEqual(['Title ann'])
    expect(await r.text(r.a)).toBe('Title ann')
    expect(await r.xml(r.a)).toBe(await r.xml(r.b))
    r.close()
  }, 30_000)

  test('a composition that ends with nothing writes nothing, and the box then takes what another wrote meanwhile (#690)', async () => {
    const r = await room()
    const s = await editorOn(r.a.client)
    s.select(0, 5)
    const end = compose(s)
    const other = await editorOn(r.b.client)
    other.type('BOB ')
    await other.editor.flush()
    await r.settle()
    s.editor.incoming(await read(r.a))
    end('')
    await s.editor.flush()
    await r.settle()
    s.after()
    expect(await r.text(r.a)).toBe('BOB Title')
    expect(await r.xml(r.a)).toBe(await r.xml(r.b))
    expect(s.editor.paras[0].runs.map((x) => x.text).join('')).toBe('BOB Title')
    r.close()
  }, 30_000)

  test('typing taken back before it was sent writes nothing, and the box then takes what another wrote meanwhile (#690)', async () => {
    const r = await room()
    const s = await editorOn(r.a.client)
    s.select(0, 5)
    s.type('!')
    const other = await editorOn(r.b.client)
    other.type('BOB ')
    await other.editor.flush()
    await r.settle()
    s.editor.incoming(await read(r.a))
    s.backspace()
    await s.editor.flush()
    await r.settle()
    s.after()
    expect(await r.text(r.a)).toBe('BOB Title')
    expect(s.editor.paras[0].runs.map((x) => x.text).join('')).toBe('BOB Title')
    r.close()
  }, 30_000)

  /** what a view keeps of the slides, by number, and drops as `PptxView` does: on news of a new list, and on its own */
  const viewOf = (client: DocumentClient) => {
    const slides = new Map<number, SlideModel>()
    client.on('collab:pptx', (res) => {
      if (res.meta) slides.clear()
      else if (res.model && res.slide !== undefined) slides.set(res.slide, res.model)
    })
    const run = async (op: SlideOp) => {
      Object.assign(client.info.pptx!, await client.call('pptx.slides', op))
      slides.clear()
    }
    return { slides, run }
  }

  for (const [name, op] of [
    ['deletes an earlier slide', { op: 'delete', index: 0 }],
    ['adds a slide before it', { op: 'add', after: 0 }],
    ['moves it', { op: 'move', from: 2, to: 0 }],
    ['duplicates an earlier slide', { op: 'duplicate', index: 0 }],
  ] as const)
    test(`one who ${name} and edits a shape before the room answered is shown each slide under its number (#690)`, async () => {
      const lines: Held[] = []
      const r = await room((hub) => (lines.push(new Held(hub)), lines.at(-1)!))
      const view = viewOf(r.a.client)
      lines[0].hold()
      const listed = view.run(op)
      const top = ((await r.a.client.call('pptx.slide', 2)) as SlideModel).els.find((e) => e.top !== undefined)!.top!
      const edit = r.a.client.call('pptx.shapes', 2, [{ op: 'fill', top, color: '#ff0000' }])
      await r.a.collab.session.idle()
      lines[0].release()
      await Promise.all([listed, edit])
      await r.settle()
      for (const [i, model] of view.slides) expect(model).toEqual((await r.a.client.call('pptx.slide', i)) as SlideModel)
      expect(await r.xml(r.a)).toBe(await r.xml(r.b))
      r.close()
    }, 30_000)

  /** the box of `s` as the view has it in a room: its text written before the slides are renumbered */
  const hosted = (client: DocumentClient, s: Box) => registerHost(client, 'pptx', { endEditing: () => s.editor.end(), flushText: () => s.editor.flush() })
  /** `settle`, failing and not waiting for ever when a session does not go on */
  const goesOn = (r: Room) => Promise.race([r.settle(), new Promise((_, no) => setTimeout(() => no(new Error('a session hangs')), 3000))])

  test('a link pasted in one copy is the same link in every copy, and Undo takes it from all (#379)', async () => {
    const r = await room()
    const box = await editorOn(r.a.client)
    box.select(0, 5)
    const clip = { getData: (k: string) => (k === 'text/html' ? ' <a href="https://example.com/x">site</a>' : '') } as unknown as DataTransfer
    expect(box.editor.pasteRich(box.editor.input.lastSel!, clip)).toBe(true)
    box.after()
    await box.editor.flush()
    await r.settle()
    const link = async (x: typeof r.a) => /hlinkClick[^>]*r:id="([^"]+)"/.exec(await r.xml(x))?.[1]
    expect(await link(r.a)).toBeDefined()
    expect(await link(r.b)).toBe(await link(r.a))
    expect(await r.xml(r.b)).toBe(await r.xml(r.a))
    expect(JSON.stringify(await read(r.b))).toContain('https://example.com/x')
    box.editor.undo()
    await box.editor.flush()
    await r.settle()
    expect(await link(r.b)).toBeUndefined()
    r.close()
  })

  test('another adds a slide while something typed is not yet written: it is written, and both go on', async () => {
    const r = await room()
    const s = await editorOn(r.a.client)
    const off = hosted(r.a.client, s)
    s.select(0, 5)
    s.type(' ann')
    await r.b.client.call('pptx.slides', { op: 'add', after: -1 })
    await goesOn(r)
    expect(r.a.client.info.pptx!.slides).toEqual(r.b.client.info.pptx!.slides)
    // (the slide of the box is the second one now)
    const title = async (x: Room['a']) => JSON.stringify(await x.client.call('pptx.slide', 1))
    expect(await title(r.a)).toContain('Title ann')
    expect(await title(r.b)).toContain('Title ann')
    off()
    r.close()
  }, 30_000)

  test('catching up tells of a deleted slide before another gets its part name: what is typed then is not written there', async () => {
    const lines: MemoryTransport[] = []
    const r = await room((hub) => (lines.push(new MemoryTransport(hub)), lines.at(-1)!))
    const slides = () => r.a.client.info.pptx!.slides
    const last = slides().length - 1
    const part = slides()[last].path
    const seen: boolean[] = []
    r.a.client.on('collab:pptx', () => seen.push(slides().some((s) => s.path === part)))
    lines[0].drop()
    await r.b.client.call('pptx.slides', { op: 'delete', index: last })
    await r.b.client.call('pptx.slides', { op: 'add', after: last - 1 })
    expect(r.b.client.info.pptx!.slides[last].path).toBe(part)
    await r.b.client.call('pptx.shapes', 0, [{ op: 'fill', top: 900, color: '#ff0000' }])
    lines[0].connect()
    await r.settle()
    // (one notice for each batch: a box open on the slide is closed by the first)
    expect(seen).toEqual([false, true, true])
    expect(await r.xml(r.a)).toBe(await r.xml(r.b))
    r.close()
  }, 30_000)

  test('text typed while one’s own slide command waits for the room is written to its slide, and the session goes on', async () => {
    const lines: Held[] = []
    const r = await room((hub) => (lines.push(new Held(hub)), lines.at(-1)!))
    const view = viewOf(r.a.client)
    lines[0].hold()
    // (the slide before the box's goes: there is none before the first, so one is added there)
    const listed = view.run({ op: 'add', after: -1 })
    await r.a.collab.session.idle()
    const s = await editorOn(r.a.client)
    const off = hosted(r.a.client, s)
    s.select(0, 5)
    s.type(' ann')
    lines[0].release()
    await goesOn(r)
    await listed
    // (and more once the box's slide has its new number)
    s.type(' more')
    await s.editor.flush()
    await goesOn(r)
    const title = async (x: Room['a']) => JSON.stringify(await x.client.call('pptx.slide', 1))
    expect(await title(r.a)).toContain('Title ann more')
    expect(await title(r.b)).toContain('Title ann more')
    expect(await r.xml(r.a)).toBe(await r.xml(r.b))
    off()
    r.close()
  }, 30_000)

  test('an open box takes what another typed meanwhile, its caret where it was, and keeps it when typed on (#690)', async () => {
    const r = await room()
    const s = await editorOn(r.a.client)
    s.select(0, 5)
    const other = await editorOn(r.b.client)
    other.type('BOB ')
    await other.editor.flush()
    await r.settle()
    s.editor.incoming(await read(r.a))
    s.after()
    expect(s.editor.input.lastSel).toEqual({ a: { pa: '0', o: 9 }, f: { pa: '0', o: 9 } })
    s.type(' ALICE')
    await s.editor.flush()
    await r.settle()
    expect(await r.text(r.a)).toBe('BOB Title ALICE')
    expect(await r.xml(r.a)).toBe(await r.xml(r.b))
    // Undo takes back this one's typing alone
    s.editor.undo()
    await s.editor.flush()
    s.editor.end()
    await s.editor.flush()
    await r.settle()
    expect(await r.text(r.a)).toBe('BOB Title')
    r.close()
  }, 30_000)

  test('a paragraph another added is taken too, and after typing that was written: it stays in the history', async () => {
    const r = await room()
    const s = await editorOn(r.a.client)
    s.select(0, 5)
    s.type(' one')
    await s.editor.flush()
    await r.settle()
    const other = await editorOn(r.b.client)
    other.select(0, 0)
    other.enter()
    other.select(0, 0)
    other.type('New')
    await other.editor.flush()
    await r.settle()
    s.editor.incoming(await read(r.a))
    s.after()
    expect(s.editor.paras).toHaveLength(2)
    expect(s.editor.input.lastSel?.a).toEqual({ pa: '1', o: 9 })
    expect(s.editor.typed).toBe(false)
    s.editor.end()
    await s.editor.flush()
    await r.settle()
    expect(await r.text(r.a)).toBe('NewTitle one')
    // (leaving the box does not take what was typed before out of the history)
    expect(await r.history(r.a)).toBe(1)
    r.close()
  }, 30_000)

  test('a change of the slide that leaves the text as it is keeps the typing to undo', async () => {
    const r = await room()
    const s = await editorOn(r.a.client)
    s.select(0, 5)
    s.type(' one')
    await s.editor.flush()
    await r.settle()
    await r.b.client.call('pptx.shapes', 0, [{ op: 'fill', top: 900, color: '#ff0000' }])
    await r.settle()
    s.editor.incoming(await read(r.a))
    expect(s.editor.typed).toBe(true)
    // (with something typed and not yet written, the box keeps its own)
    s.type(' two')
    const other = await editorOn(r.b.client)
    other.type('BOB ')
    await other.editor.flush()
    await r.settle()
    s.editor.incoming(await read(r.a))
    expect(s.editor.paras[0].runs.map((x) => x.text).join('')).toBe('Title one two')
    s.editor.end()
    await s.editor.flush()
    r.close()
  }, 30_000)

  test('a step on a slide that another deletes does not take the earlier typing with it', async () => {
    const r = await room()
    const c = r.a.client
    const s = await editorOn(c)
    s.select(0, 5)
    s.type(' KEPT')
    await s.editor.flush()
    s.editor.end()
    await s.editor.flush()
    const other = (await c.call('pptx.slide', 1)) as SlideModel
    const el = other.els.find((e) => e.top !== undefined)!
    await c.call('pptx.shapes', 1, [{ op: 'xfrm', top: el.top!, box: { ...el.box, x: el.box.x + 10 } }])
    await r.settle()
    await s.begin()
    s.select(0, 10)
    s.type(' x')
    await s.editor.flush()
    expect(await s.editor.behind()).toBe(2)
    await r.b.client.call('pptx.slides', { op: 'delete', index: 1 })
    await r.settle()
    expect(await s.editor.behind()).toBe(1)
    await undoAll(s)
    await r.settle()
    expect(await r.history(r.a)).toBe(1)
    await c.call('pptx.undo', false)
    await r.settle()
    expect(await r.text(r.a)).toBe('Title')
    r.close()
  }, 30_000)

  for (const settled of [true, false])
    test(`another wrote the text ${settled ? 'between the typing and its Undo' : 'while the Undo was on its way'}: Undo still brings theirs back`, async () => {
      const r = await room()
      const s = await editorOn(r.a.client)
      s.select(0, 5)
      s.type(' one')
      await s.editor.flush()
      await r.settle()
      const other = await editorOn(r.b.client)
      other.type('BOB ')
      await other.editor.flush()
      if (settled) await r.settle()
      await undoAll(s)
      await r.settle()
      expect(await r.history(r.a)).toBe(2)
      await r.a.client.call('pptx.undo', false)
      await r.settle()
      expect(await r.text(r.a)).toContain('BOB ')
      expect(await r.xml(r.a)).toBe(await r.xml(r.b))
      r.close()
    }, 30_000)

  // each person's history against the rule of one that passes nothing over: every write is a step, but those of an
  // entry that was all undone while nobody else wrote the text
  async function play(r: Room, seed: number) {
    let x = seed
    const pick = (n: number) => (x = (x * 48271) % 2147483647) % n
    const people = await Promise.all(
      [r.a, r.b].map(async (who) => ({ who, box: await editorOn(who.client), open: false, steps: 0, writes: 0, wrote: 0, others: 0 })),
    )
    for (const p of people) p.box.editor.end()
    for (let i = 0; i < 60; i++) {
      const k = pick(2)
      const p = people[k]
      const o = people[1 - k]
      const does = pick(6)
      const box = p.box
      if (!p.open) {
        if (does === 0 && p.steps) {
          await p.who.client.call('pptx.undo', false)
          p.steps--
          p.writes++
        } else {
          await box.begin()
          box.all()
          box.select(0, plen(box.editor.paras[0].runs))
          p.open = true
          p.wrote = 0
          p.others = o.writes
        }
      } else if (does < 3) {
        box.type(`${k}${i} `)
        await box.editor.flush()
        p.steps++
        p.writes++
        p.wrote++
      } else {
        const undo = does < 5 && box.editor.typed
        if (undo) {
          while (box.editor.typed) box.editor.undo()
          await box.editor.flush()
          p.steps++
          p.writes++
          p.wrote++
        }
        box.editor.end()
        await box.editor.flush()
        if (undo && o.writes === p.others) p.steps -= p.wrote
        p.open = false
      }
      await r.settle()
      expect([i, k, await r.history(p.who)]).toEqual([i, k, p.steps])
      expect(await r.xml(r.a)).toBe(await r.xml(r.b))
    }
  }

  for (const seed of [1, 7, 42, 1234])
    test(`entering, typing, undoing and leaving, two people at random (seed ${seed})`, async () => {
      const r = await room()
      await play(r, seed)
      r.close()
    }, 60_000)
})

describe('copy, cut and paste of text (#379)', () => {
  /** the clipboard of a copy or a paste */
  const clipboard = (set: Record<string, string> = {}) => {
    const data = new Map(Object.entries(set))
    return { data, at: { setData: (k: string, v: string) => void data.set(k, v), getData: (k: string) => data.get(k) ?? '' } as unknown as DataTransfer }
  }
  const PRIVATE = 'application/x-office-engine-slide-text'
  const item = (text: string, rPr = '', lvl = 0) => para(run(text, rPr), `<a:pPr marL="${342900 + lvl * 457200}" lvl="${lvl}" indent="-342900"><a:buChar char="•"/></a:pPr>`)
  type Box = Awaited<ReturnType<typeof session>>
  const paste = (s: Box, clip: ReturnType<typeof clipboard>) => {
    expect(s.editor.pasteRich(s.editor.input.lastSel!, clip.at)).toBe(true)
    s.after()
  }
  const copy = (s: Box, cut = false) => {
    const clip = clipboard()
    expect(s.editor.copy(s.editor.input.lastSel!, clip.at, cut)).toBe(true)
    s.after()
    return clip
  }
  const texts = (xml: string) => xml.match(/<a:t>[^<]*/g)?.map((t) => t.slice(5)) ?? []
  const paras = (xml: string) => xml.split('</a:p>').slice(0, -1)

  test('cut and pasted back: the same paragraphs, no bullet in the text, and one Undo for each', async () => {
    const s = await session(item('alpha', ' b="1"') + item('beta', '', 1))
    const was = await s.saved()
    s.all()
    const clip = copy(s, true)
    expect(clip.data.get('text/plain')).toBe('alpha\nbeta')
    expect(clip.data.get('text/html')).not.toContain('•')
    expect(clip.data.get('text/html')).toMatch(/<ul>\s*<li><strong>alpha<\/strong>\s*<ul>\s*<li>beta/)
    paste(s, clip)
    expect(await s.saved()).toBe(was)
    s.editor.undo()
    s.editor.undo()
    expect(await s.saved()).toBe(was)
  })

  test('pasted into another box: the list items with their level and what the text has of its own', async () => {
    const from = await session(item('alpha', ' b="1"') + para(run('beta', ' sz="2800"', fill('FF0000') + '<a:latin typeface="Courier New"/>'), '<a:pPr marL="800100" lvl="1" indent="-342900"><a:buChar char="•"/></a:pPr>'))
    from.all()
    const clip = copy(from)
    clip.data.delete(PRIVATE)
    const to = await session(para('', '<a:pPr><a:buChar char="•"/></a:pPr>'))
    paste(to, clip)
    const xml = await to.saved()
    const [a, b] = paras(xml)
    expect(texts(a)).toEqual(['alpha'])
    expect(a).toContain('b="1"')
    expect(a).not.toContain('sz=')
    expect(b).toContain('lvl="1"')
    expect(b).toContain('sz="2800"')
    expect(b).toContain('FF0000')
    expect(b).toContain('typeface="Courier New"')
  })

  test('from another program: bold, colour, a nested item and a link, several into the middle of a paragraph', async () => {
    const s = await session(item('leftright'))
    s.select(0, 4)
    const html = '<ul><li>one <b>bold</b><ul><li><i style="color:#ff0000">nested</i></li></ul></li><li><a href="https://example.com/a?x=1&amp;y=2">link</a></li></ul>'
    paste(s, clipboard({ 'text/html': html, 'text/plain': 'x' }))
    const xml = await s.saved()
    const [a, b, c] = paras(xml)
    expect(texts(a)).toEqual(['leftone ', 'bold'])
    expect(a).toContain('b="1"')
    expect(a).not.toContain('lvl="1"')
    expect(texts(b)).toEqual(['nested'])
    expect(b).toContain('lvl="1"')
    expect(b).toContain('i="1"')
    expect(b).toContain('FF0000')
    expect(texts(c)).toEqual(['link', 'right'])
    expect(c).toContain('hlinkClick')
    expect(c).not.toContain('oeLink')
    // the link has its relationship, and reads as one
    const model = (await s.client.call('pptx.slide', 0)) as SlideModel
    const box = model.els.find((e) => e.t === 'shape' && e.sid === 900)
    expect(box?.t === 'shape' && box.text!.paras[2].runs[0].href).toBe('https://example.com/a?x=1&y=2')
    // text typed after it is not in the link
    s.type('!')
    expect((await s.saved()).match(/hlinkClick/g)).toHaveLength(1)
    s.editor.undo()
    s.editor.undo()
    expect(texts(await s.saved())).toEqual(['leftright'])
  })

  /** the attributes of the run that has `text` */
  const lookOf = (xml: string, text: string) => [...xml.matchAll(/<a:rPr([^>]*?)\/?>(?:<\/a:rPr>)?<a:t>([^<]*)/g)].find((m) => m[2].includes(text))![1]

  test('text that says nothing of its look takes the look where it lands', async () => {
    for (const html of ['<span>web</span>', '<p>web</p>']) {
      const s = await session(para(run('big', ' sz="4000" b="1"')))
      s.select(0, 2)
      paste(s, clipboard({ 'text/html': html }))
      const of = lookOf(await s.saved(), 'web')
      expect([of.includes('sz="4000"'), of.includes('b="1"')]).toEqual([true, true])
    }
    // (over a selection: as typed there; what the text says of itself is over it)
    for (const [from, to] of [[6, 10], [0, 10]]) {
      const deck = para(run('plain ') + run('bold', ' b="1" sz="4000"'))
      const typed = await session(deck)
      typed.select(0, from, 0, to)
      typed.type('new')
      const s = await session(deck)
      s.select(0, from, 0, to)
      paste(s, clipboard({ 'text/html': '<i>new</i>' }))
      const of = lookOf(await s.saved(), 'new')
      expect(of).toContain(' i="1"')
      expect(of.replace(' i="1"', '')).toBe(lookOf(await typed.saved(), 'new'))
    }
  })

  test('tabs and spaces arrive in another box, the ones at the ends of a paragraph too', async () => {
    const from = await session(para(run('a\tb')) + para(run('c  d   e')) + para(run(' lead  mid ')) + para(run('word ')))
    from.all()
    const clip = copy(from)
    clip.data.delete(PRIVATE)
    // (a sheet takes the plain text: each tab is the next cell; a document reads the HTML as another box does)
    expect(clip.data.get('text/plain')).toBe('a\tb\nc  d   e\n lead  mid \nword ')
    const inDocument = htmlToParas(clip.data.get('text/html')!, true, { tables: true, paste: true }).map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join(''))
    expect(inDocument).toEqual(['a\tb', 'c  d   e', ' lead  mid ', 'word '])
    const to = await session(para(''))
    paste(to, clip)
    expect(texts(await to.saved())).toEqual(['a\tb', 'c  d   e', ' lead  mid ', 'word '])
    // and from a document, whose writer is the same
    const run_ = (text: string) => ({ t: 'p' as const, ps: {}, runs: [{ t: 'text' as const, text, s: {} }] })
    const other = await session(para(''))
    paste(other, clipboard({ 'text/html': docxBodyHtml([run_(' lead  mid '), run_('word ')], undefined, 'clipboard') }))
    expect(texts(await other.saved())).toEqual([' lead  mid ', 'word '])
  })

  test('the numbers of copied items are those they have', async () => {
    const n = (text: string) => para(run(text), '<a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicPeriod"/></a:pPr>')
    const s = await session(n('one') + n('two') + n('three'))
    s.select(1, 0, 2, 5)
    expect(copy(s).data.get('text/html')).toContain('<ol start="2">')
  })

  test('an address that would run something is pasted as its text', async () => {
    const s = await session(para(run('a')))
    s.select(0, 1)
    paste(s, clipboard({ 'text/html': '<a href="javascript:alert(1)">b</a>' }))
    const xml = await s.saved()
    expect(texts(xml).join('')).toBe('ab')
    expect(xml).not.toContain('hlinkClick')
  })

  test('a line copied with its break is a line again where it is pasted', async () => {
    const s = await session(item('alpha', ' b="1"') + item('beta') + item('gamma'))
    s.select(0, 0, 1, 0)
    const clip = copy(s, true)
    expect(texts(await s.saved())).toEqual(['beta', 'gamma'])
    s.select(1, 0)
    paste(s, clip)
    const xml = await s.saved()
    expect(paras(xml).map((p) => texts(p).join(''))).toEqual(['beta', 'alpha', 'gamma'])
    expect(paras(xml)[1]).toContain('b="1"')
  })

  test('words of one line are words: no list item, and the paragraph pasted into stays as it is', async () => {
    const s = await session(item('alpha beta'))
    s.select(0, 6, 0, 10)
    const clip = copy(s)
    expect(clip.data.get('text/html')).not.toContain('<li')
    const to = await session(para(run('x')))
    clip.data.delete(PRIVATE)
    to.select(0, 1)
    paste(to, clip)
    const xml = await to.saved()
    expect(texts(xml).join('')).toBe('xbeta')
    expect(xml).not.toContain('buChar')
  })

  test('2,000 paragraphs', async () => {
    const s = await session(item('a'))
    s.select(0, 1)
    const t = performance.now()
    paste(s, clipboard({ 'text/html': '<ul>' + Array.from({ length: 2000 }, (_, i) => `<li>line ${i}</li>`).join('') + '</ul>' }))
    const xml = await s.saved()
    expect(paras(xml)).toHaveLength(2000)
    expect(performance.now() - t).toBeLessThan(20_000)
  })

  /** `pre link post`, `link` a link */
  const linked = async () => {
    const s = await session(para(run('pre  post')))
    s.select(0, 4)
    paste(s, clipboard({ 'text/html': '<a href="https://example.com/">link</a>' }))
    expect((await s.saved()).match(/hlinkClick/g)).toHaveLength(1)
    return s
  }
  /** the texts of the runs that are a link */
  const inLink = (xml: string) => [...xml.matchAll(/<a:r>(?:(?!<\/a:r>).)*?<\/a:r>/gs)].filter((m) => m[0].includes('hlinkClick')).map((m) => texts(m[0])[0])

  test('pasted over linked text, or after it, text is a link exactly where typed text would be', async () => {
    for (const [from, to] of [[4, 8], [4, 13], [2, 6], [6, 10], [5, 7], [8, 8], [4, 4]]) {
      const typed = await linked()
      typed.select(0, from, 0, to)
      typed.type('new')
      const s = await linked()
      s.select(0, from, 0, to)
      paste(s, clipboard({ 'text/html': '<span>new</span>' }))
      expect([from, to, inLink(await s.saved()).join('')]).toEqual([from, to, inLink(await typed.saved()).join('')])
    }
    // (all of the link selected: none is left)
    const whole = await linked()
    whole.select(0, 4, 0, 8)
    paste(whole, clipboard({ 'text/html': '<span>new</span>' }))
    expect(await whole.saved()).not.toContain('hlinkClick')
    // (two paragraphs, over the link and what follows it)
    const s = await linked()
    s.select(0, 4, 0, 13)
    paste(s, clipboard({ 'text/html': '<p>one</p><p>two</p>' }))
    expect(await s.saved()).not.toContain('hlinkClick')
  })

  test('a copy that ends with a line break breaks the line in another box too', async () => {
    for (const each of [para, (r: string) => para(r, '<a:pPr><a:buChar char="•"/></a:pPr>')]) {
      const from = await session(each(run('one')) + each(run('two')))
      from.select(0, 0, 1, 0)
      const clip = copy(from)
      clip.data.delete(PRIVATE)
      const to = await session(para(run('XY')))
      to.select(0, 1)
      paste(to, clip)
      expect(paras(await to.saved()).map((p) => texts(p).join(''))).toEqual(['Xone', 'Y'])
      // (and begins with one)
      from.select(0, 3, 1, 3)
      const led = copy(from)
      led.data.delete(PRIVATE)
      const other = await session(para(run('XY')))
      other.select(0, 1)
      paste(other, led)
      expect(paras(await other.saved()).map((p) => texts(p).join(''))).toEqual(['X', 'twoY'])
    }
  })

  test('no-break and ideographic spaces arrive in another box, at the ends of a paragraph and within it', async () => {
    const said = ['\u00a0\u00a0x\u00a0', '\u3000y\u3000', 'a\u3000\u00a0\u00a0b', '\u2003', 'z\u2003']
    const from = await session(said.map((t) => para(run(t))).join(''))
    from.all()
    const clip = copy(from)
    clip.data.delete(PRIVATE)
    const to = await session(para(''))
    paste(to, clip)
    expect(paras(await to.saved()).map((p) => texts(p).join(''))).toEqual(said)
  })
})

describe('Tab in a list item (#380)', () => {
  const item = (text: string) => para(run(text), '<a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr>')
  const box = () => session(item('one') + item('two'))

  test('at the start, with a whole line or with several selected: the level', async () => {
    for (const sel of [[0, 0, 0, 0], [0, 0, 0, 3], [0, 0, 1, 0], [0, 1, 1, 2]] as const) {
      const s = await box()
      s.select(sel[0], sel[1], sel[2], sel[3])
      expect(s.editor.tab(s.editor.input.lastSel!, false)).toBe(true)
      expect(s.editor.paras[0].pp?.lvl).toBe(1)
    }
  })

  test('within a line: left to be typed', async () => {
    for (const sel of [[0, 3, 0, 3], [0, 1, 0, 1], [0, 0, 0, 2], [0, 1, 0, 3]] as const) {
      const s = await box()
      s.select(sel[0], sel[1], sel[2], sel[3])
      expect(s.editor.tab(s.editor.input.lastSel!, false)).toBe(false)
      expect(s.editor.paras[0].pp?.lvl).toBeUndefined()
    }
  })
})

describe('a command of the text is done again (#444)', () => {
  const two = para(run('one', ' sz="2400"')) + para(run('two', ' sz="4000"'))
  const session2 = async () => {
    const s = await session(two)
    const again = () => {
      s.after()
      s.editor.lastCommand.repeat({ words: (op) => s.editor.apply(op) })
      s.after()
    }
    s.editor.onAgain = again
    return s
  }

  for (const [name, command, got] of [
    ['bold, not toggled off', (e: PptxEditor) => e.toggle('b'), /<a:rPr[^>]* b="1"/g],
    ['italic', (e: PptxEditor) => e.toggle('i'), /<a:rPr[^>]* i="1"/g],
    ['a color', (e: PptxEditor) => e.setColor('#ff0000'), /FF0000/g],
    ['alignment', (e: PptxEditor) => e.setAlign('right'), /algn="r"/g],
    ['a list', (e: PptxEditor) => e.toggleBullet('number'), /buAutoNum/g],
    ['a level', (e: PptxEditor) => e.indentLevel(1), /lvl="1"/g],
    ['a baseline', (e: PptxEditor) => e.toggleBaseline('sup'), /baseline="30000"/g],
  ] as const) {
    test(name, async () => {
      const s = await session2()
      s.select(0, 0, 0, 3)
      command(s.editor)
      s.after()
      s.select(1, 0, 1, 3)
      s.editor.again()
      s.after()
      expect((await s.saved()).match(got)).toHaveLength(2)
    })
  }

  test('one size larger than its own; Delete over what is selected; Undo comes first, typing forgets', async () => {
    const s = await session2()
    s.select(0, 0, 0, 3)
    s.editor.stepSize(1)
    s.after()
    s.select(1, 0, 1, 3)
    s.editor.again()
    expect(attrs(await s.saved(), 'sz')).toEqual(['2800', '4400'])
    s.select(0, 0, 0, 1)
    s.editor.deleting(() => opDelete(s.editor, s.editor.input.lastSel!))
    s.after()
    s.select(1, 0, 1, 2)
    s.editor.again()
    s.after()
    const texts = () => s.editor.paras.map((p) => p.runs.map((r) => ('text' in r ? r.text : '')).join(''))
    expect(texts()).toEqual(['ne', 'o'])
    s.editor.undo()
    s.after()
    s.editor.again()
    s.after()
    expect(texts()).toEqual(['ne', 'o'])
    s.select(1, 1)
    s.type('x')
    s.select(0, 0, 0, 2)
    s.editor.again()
    expect(texts()).toEqual(['ne', 'ox'])
  })
})

describe('Change case (#444)', () => {
  const tr = (text: string, rPr = '') => `<a:r><a:rPr lang="tr-TR"${rPr}/><a:t>${text}</a:t></a:r>`
  const texts = (e: PptxEditor) => e.paras.map((p) => p.runs.map((r) => ('text' in r ? r.text : '')).join(''))

  test('the word at the caret, then the selection: by the run’s language, looks kept, saved, taken back', async () => {
    const s = await session(para(run('one ', ' b="1"') + run('two')) + para(tr('ılık izmir')))
    s.select(0, 5)
    s.editor.changeCase()
    s.after()
    expect(texts(s.editor)).toEqual(['one Two', 'ılık izmir'])
    s.select(1, 0, 1, 10)
    s.editor.changeCase()
    s.after()
    expect(texts(s.editor)).toEqual(['one Two', 'Ilık İzmir'])
    const xml = await s.saved()
    expect(attrs(xml, 'b')).toEqual(['1'])
    expect([...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1])).toEqual(['one ', 'Two', 'Ilık İzmir'])
    s.editor.undo()
    s.after()
    expect(texts(s.editor)).toEqual(['one Two', 'ılık izmir'])
    // (done again elsewhere: the case that was given, not the next one)
    s.select(0, 0, 0, 3)
    s.editor.lastCommand.repeat({ words: (op) => s.editor.apply(op) })
    expect(texts(s.editor)[0]).toBe('One Two')
  })
})
