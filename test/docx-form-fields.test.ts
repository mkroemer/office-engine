/** The check boxes and drop-down lists of a form (Word's legacy form fields): what each shows, and that its field stays whole (#210) */
import { afterEach, describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import type { Inline } from '../src/core/docx/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { opBackspace } from '../src/react/edit/input'
import { docxBodyHtml, docxToText } from '../src/react/file/text'
import { clients, fld, instr, open, p, run, sdt } from './docx-holds'
import { problems } from './docx-valid'
import { buildFont } from './font-tables'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const begin = (data: string) => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="F1"/><w:enabled/>${data}</w:ffData></w:fldChar></w:r>`
const box = (inside: string) => begin(`<w:checkBox><w:sizeAuto/>${inside}</w:checkBox>`) + instr('FORMCHECKBOX') + fld('end')
const TICKED = box('<w:default w:val="1"/>')
const list = (result: string, items: string[]) => begin(`<w:ddList>${result}${items.map((x) => `<w:listEntry w:val="${x}"/>`).join('')}</w:ddList>`) + instr('FORMDROPDOWN') + fld('end')
const COLORS = ['Red', 'Green', 'Blue']

/** what the paragraphs read as */
const shown = async (...lines: string[]) => docxToText((await open(lines.map((x) => p(x)).join(''))).st.blocks).trimEnd().split(/\n+/)
const marks = (body: string) => [...body.matchAll(/fldCharType="(\w)/g)].map((m) => m[1]).join('')

describe('what a field of a form shows', () => {
  test('a check box: the value it has, else its default', async () => {
    expect(await shown(TICKED + run(' I agree'), box('<w:default w:val="0"/>') + run(' b'), box('<w:default w:val="0"/><w:checked/>') + run(' c'), box('<w:default w:val="1"/><w:checked w:val="0"/>') + run(' d'), box('') + run(' e'))).toEqual(['☒ I agree', '☐ b', '☒ c', '☐ d', '☐ e'])
  })

  test('a drop-down list: the entry chosen, else the default, else the first', async () => {
    const at = (result: string, items = COLORS) => run('[') + list(result, items) + run(']')
    expect(await shown(at('<w:result w:val="1"/>'), at('<w:default w:val="2"/>'), at('<w:result w:val="0"/><w:default w:val="2"/>'), at(''))).toEqual(['[Green]', '[Blue]', '[Red]', '[Red]'])
    // an entry the list does not have, an empty one, no entries: the room Word gives it
    for (const x of [at('<w:result w:val="7"/>'), at('<w:result w:val="-1"/>'), at('<w:result w:val="1"/>', ['a', '']), at('', [])]) expect(await shown(x)).toEqual([`[${'\u2002'.repeat(5)}]`])
  })

  test('the size of a box that has one of its own; else that of its text', async () => {
    const size = async (x: string) => ((await open(p(x))).para().runs.find((r) => r.t === 'ref') as Extract<Inline, { t: 'ref' }>).s.sz
    expect(await size(begin('<w:checkBox><w:size w:val="40"/><w:default w:val="0"/></w:checkBox>') + instr('FORMCHECKBOX') + fld('end'))).toBe(20)
    expect(await size(TICKED)).toBe(11)
    for (const bad of ['-4', 'x', '99999', '']) expect(await size(begin(`<w:checkBox><w:size w:val="${bad}"/></w:checkBox>`) + instr('FORMCHECKBOX') + fld('end'))).toBe(11)
  })

  test('with a separator, an empty run, all in one run, beside text in its run, in a table and a content control', async () => {
    const data = '<w:ffData><w:checkBox><w:default w:val="1"/></w:checkBox></w:ffData>'
    const [b, i, s, e] = [`<w:fldChar w:fldCharType="begin">${data}</w:fldChar>`, '<w:instrText> FORMCHECKBOX </w:instrText>', '<w:fldChar w:fldCharType="separate"/>', '<w:fldChar w:fldCharType="end"/>']
    const r = (x: string) => `<w:r>${x}</w:r>`
    expect(await shown(
      r(b) + r(i) + r('') + r(s) + r('<w:rPr><w:noProof/></w:rPr>') + r(e) + run(' a'),
      r(b + i + e) + run(' b'),
      r(`<w:t>x</w:t>${b}`) + r(i) + r(`${e}<w:t xml:space="preserve"> c</w:t>`),
      sdt('<w:id w:val="5"/>', r(b) + r(i) + r(e)) + run(' d'),
    )).toEqual(['☒ a', '☒ b', 'x☒ c', '☒ d'])
  })

  test('one with a result of its own is shown as that says, and other fields as before', async () => {
    const data = '<w:ddList><w:result w:val="1"/><w:listEntry w:val="Red"/><w:listEntry w:val="Green"/></w:ddList>'
    expect(await shown(
      begin(data) + instr('FORMDROPDOWN') + fld('separate') + run('Vert') + fld('end'),
      begin('<w:textInput/>') + instr('FORMTEXT') + fld('separate') + run('typed') + fld('end'),
      run('a') + begin('<w:checkBox/>') + instr('REF x') + fld('end') + fld('begin') + instr('FORMCHECKBOX') + fld('end') + run('b'),
    )).toEqual(['Vert', 'typed', 'ab'])
  })

  test('not inside the instruction of another field, nor in hidden text', async () => {
    expect(await shown(run('a') + fld('begin') + instr('IF ') + TICKED + instr(' = 1') + fld('separate') + run('yes') + fld('end'), run('b') + TICKED.replace(/<w:r>/g, '<w:r><w:rPr><w:vanish/></w:rPr>'))).toEqual(['ayes', 'b'])
  })

  test('the HTML and the PDF have it: a box is a character where a font has it, else drawn, never a "?"', async () => {
    const x = await open(p(TICKED, run(' yes '), box('<w:default w:val="0"/>'), run(' no '), list('<w:result w:val="1"/>', COLORS)))
    expect(docxBodyHtml(x.st.blocks)).toContain('☒')
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource((await x.client.call('save')) as Blob)))
    const input = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
    const items = async (fonts: FontBook) => (await docxPages(input, { fonts, part: async () => null }))[0].items
    const texts = (all: DrawItem[]) => all.filter((i): i is Extract<DrawItem, { t: 'text' }> => i.t === 'text').map((i) => i.text).join('').replace(/\s/g, '')
    const none = await items(new FontBook([]))
    expect(texts(none)).toBe('yesnoGreen')
    const boxes = none.filter((i): i is Extract<DrawItem, { t: 'path' }> => i.t === 'path' && !!i.stroke)
    // (the outline of one is five commands, the cross four more)
    expect(boxes.map((i) => i.d.length)).toEqual([9, 5])
    expect((boxes[1].d[0] as { x: number }).x).toBeGreaterThan((boxes[0].d[0] as { x: number }).x + 20)
    const font = buildFont({ family: 'Boxes', advances: [1000, 1000, 1000], chars: [[0x2610, 1], [0x2612, 2]] })
    expect(texts(await items(new FontBook([{ family: 'Boxes', src: font }])))).toBe('☒yes☐noGreen')
  })
})

describe('the field of the form in the saved file', () => {
  const LINE = p(run('ab '), TICKED, run(' cd '), list('<w:result w:val="1"/>', COLORS), run(' ef'))

  test('unedited, and with the text beside it edited, it is what the file had', async () => {
    const x = await open(LINE)
    expect((await x.save()).body).toBe(LINE)
    await x.type('Z', 3)
    await x.type('Y', x.text().indexOf(' cd') + 1)
    const { body } = await x.save()
    expect(body).toBe(LINE.replace('ab ', 'ab Z').replace('> cd', '> Ycd'))
    expect(x.text()).toBe('ab Z\ufffc Ycd \ufffc ef')
  })

  test('one with a run that is hidden, by itself or by a style, is no box: text typed beside it leaves its three runs as they were', async () => {
    const styles = '<w:style w:type="character" w:styleId="Gone"><w:name w:val="Gone"/><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type="character" w:styleId="Under"><w:name w:val="Under"/><w:basedOn w:val="Gone"/></w:style><w:style w:type="paragraph" w:styleId="GoneP"><w:name w:val="GoneP"/><w:rPr><w:vanish/></w:rPr></w:style>'
    const runs = TICKED.split(/(?<=<\/w:r>)/)
    const hide = (which: string, rPr: string) => runs.map((r, i) => (which[i] === 'h' ? r.replace('<w:r>', `<w:r><w:rPr>${rPr}</w:rPr>`) : r)).join('')
    for (const which of ['h--', '-h-', '--h', 'hh-', 'h-h', '-hh', 'hhh'])
      for (const look of ['<w:vanish/>', '<w:rStyle w:val="Gone"/>', '<w:rStyle w:val="Under"/>']) {
        const line = p(run('ab '), hide(which, look), run(' cd'))
        const x = await open(line, { styles })
        expect(x.para().runs.some((r) => r.t === 'ref')).toBe(false)
        await x.type('Z', 0)
        // (an end that is hidden where the begin is not: the field is open to the reader, and its paragraph read only)
        const typed = /^-.h$/.test(which) ? line : line.replace('ab ', 'Zab ')
        expect([which, look, (await x.save()).body]).toEqual([which, look, typed])
      }
    // (the marks of a hidden paragraph shown again: the style of the paragraph hides the instruction)
    const shownAgain = '<w:vanish w:val="0"/>'
    const line = `<w:p><w:pPr><w:pStyle w:val="GoneP"/></w:pPr>${run('ab ', shownAgain)}${hide('h-h', shownAgain)}${run(' cd', shownAgain)}</w:p>`
    const x = await open(line, { styles })
    await x.type('Z', 0)
    expect((await x.save()).body).toBe(line.replace('ab ', 'Zab '))
    // and one a style hides that its runs show is a box
    const y = await open(p(hide('hhh', '<w:rStyle w:val="Gone"/>' + shownAgain), run(' cd')), { styles })
    expect(y.para().runs[0]).toMatchObject({ t: 'ref', text: '☒' })
    await y.type('Z', y.end())
    expect(marks((await y.save()).body)).toBe('be')
  })

  test('one Backspace takes it whole; Undo brings it back', async () => {
    const x = await open(LINE)
    opBackspace(x.ed, x.sel(4))
    await x.settle()
    const { body } = await x.save()
    expect(x.text()).toBe('ab  cd \ufffc ef')
    expect(body).not.toContain('checkBox')
    expect(marks(body)).toBe('be')
    expect(problems(body)).toEqual([])
    x.ed.undo()
    await x.settle()
    expect((await x.save()).body).toBe(LINE)
  })

  test('a format goes on the runs of its field, and a range over it stays', async () => {
    const x = await open(LINE)
    x.ed.input.sel = () => x.sel(0, x.end())
    x.ed.format({ b: true }, { b: true })
    await x.settle()
    const { body } = await x.save()
    expect(body.match(/<w:b\/>/g)!.length).toBe(9)
    expect(problems(body)).toEqual([])
    const again = await open(body)
    expect((again.para().runs.filter((r) => r.t === 'ref') as Extract<Inline, { t: 'ref' }>[]).map((r) => [r.text, r.s.b])).toEqual([['☒', true], ['Green', true]])
  })

  test('one deleted as a tracked change: rejected it is there, accepted it is gone', async () => {
    const body = LINE.replace(TICKED, `<w:del w:id="4" w:author="Ann" w:date="2026-01-01T00:00:00Z">${TICKED.replace('<w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText>', '<w:delInstrText xml:space="preserve"> FORMCHECKBOX </w:delInstrText>')}</w:del>`)
    for (const accept of [true, false]) {
      const y = await open(body)
      expect((y.para().runs.find((r) => r.t === 'ref' && r.text === '☒') as Extract<Inline, { t: 'ref' }>).tc?.k).toBe('del')
      y.ed.review(accept, true)
      await y.settle()
      const saved = (await y.save()).body
      expect(marks(saved)).toBe(accept ? 'be' : 'bebe')
      expect(saved).not.toMatch(/<w:del\b|delInstr/)
      expect(problems(saved)).toEqual([])
    }
  })

  test('one whose runs are each in a change of the same person is one change', async () => {
    const ins = (x: string, id: number) => `<w:ins w:id="${id}" w:author="Ann" w:date="2026-01-01T00:00:00Z">${x}</w:ins>`
    const [a, b, c] = TICKED.split(/(?<=<\/w:r>)/)
    const x = await open(p(run('q '), ins(a, 1), ins(b, 2), ins(c, 3), run(' r')))
    expect(x.para().runs.map((r) => (r.t === 'ref' ? [r.text, r.tc?.k] : r.t))).toEqual(['text', ['☒', 'ins'], 'text'])
    await x.type('Z', 0)
    expect((await x.save()).body.match(/<w:ins /g)).toHaveLength(3)
    x.ed.review(true, true)
    await x.settle()
    const { body } = await x.save()
    expect(body).not.toContain('<w:ins ')
    expect(marks(body)).toBe('be')
  })
})
