/** what is copied, cut or dragged inside a document arrives as it was */
import { expect, test } from 'bun:test'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { bareDocx, item, listParts, para, table, wordPart } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const run = (s: string, rpr = '') => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:t xml:space="preserve">${s}</w:t></w:r>`
const p = (runs: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`
const NOTES = {
  files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:type="separator" w:id="-1">${p('<w:r><w:separator/></w:r>')}</w:footnote><w:footnote w:id="1">${p('<w:r><w:footnoteRef/></w:r>' + run('See the annual report.'))}</w:footnote>`) },
  rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
  types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
}
const COMMENTS = {
  files: { 'word/comments.xml': wordPart('comments', `<w:comment w:id="0" w:author="Ann" w:initials="A">${p(run('Check this'))}</w:comment>`) },
  rels: `<Relationship Id="rIdC" Type="${R}/comments" Target="comments.xml"/>`,
  types: '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
}
const HEADING = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>'

async function open(doc: Blob, params: Record<string, string | boolean> = {}) {
  const body = Buffer.from(await doc.arrayBuffer())
  const v = await viewer(
    { src: 'gen/t.docx', editable: true, onSave: true, ...params },
    { viewport: { width: 1600, height: 2000 }, setup: (v) => v.page.route('**/gen/t.docx', (r) => r.fulfill({ body, contentType: 'application/octet-stream' })) },
  )
  await v.page.locator('.de-ebar').waitFor()
  await v.page.waitForTimeout(400)
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  return v
}
const wait = (v: Viewer, ms = 400) => v.page.waitForTimeout(ms)
const press = async (v: Viewer, key: string) => {
  await v.page.keyboard.press(key)
  await wait(v)
}
/** from offset `ao` of the text node holding `a` to offset `bo` of that holding `b` */
async function select(v: Viewer, a: string, ao: number, b = a, bo = ao) {
  const ok = await v.page.evaluate(([a, ao, b, bo]) => {
    const root = document.querySelector<HTMLElement>('.de-pages')!
    const find = (t: string) => {
      const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      for (let n = w.nextNode(); n; n = w.nextNode()) if (n.textContent!.includes(t) && !n.parentElement?.closest('[contenteditable=false]')) return [n, n.textContent!.indexOf(t)] as const
      return null
    }
    const x = find(a as string)
    const y = find(b as string)
    if (!x || !y) return false
    root.focus()
    getSelection()!.setBaseAndExtent(x[0], x[1] + (ao as number), y[0], y[1] + (bo as number))
    return true
  }, [a, ao, b, bo] as const)
  if (!ok) throw new Error(`no text ${a} / ${b}`)
  await wait(v, 200)
}
/** a selection from the start of paragraph `from` to the start of paragraph `to`, as a triple click and Shift+↓ make one */
async function selectParas(v: Viewer, from: number, to: number) {
  await v.page.evaluate(([from, to]) => {
    const root = document.querySelector<HTMLElement>('.de-pages')!
    const all = root.querySelectorAll('.de-page-inner [data-pa]')
    root.focus()
    getSelection()!.setBaseAndExtent(all[from], 0, all[to], 0)
  }, [from, to])
  await wait(v, 200)
}
async function part(v: Viewer, name: string) {
  const zip = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes as BlobPart])))
  return zip.has(name) ? await zip.text(name) : ''
}
/** document.xml's body, shortened: elements without their prefix, text in quotes */
const body = async (v: Viewer) =>
  (await part(v, 'word/document.xml')).replace(/^.*<w:body>|<w:sectPr[^]*$/g, '').replace(/ xml:space="preserve"/g, '').replace(/<w:t>/g, '“').replace(/<\/w:t>/g, '”').replace(/<(\/?)w:/g, '<$1')
/** the text of each paragraph of the saved body */
const texts = async (v: Viewer) => (await body(v)).match(/<p[ >][^]*?<\/p>|<p\/>/g)!.map((x) => (x.match(/“[^”]*”/g) ?? []).join('').replace(/[“”]/g, ''))
const count = (s: string, re: RegExp) => s.match(re)?.length ?? 0
const clipboard = (v: Viewer) =>
  v.page.evaluate(async () => {
    const out: Record<string, string> = {}
    for (const i of await navigator.clipboard.read()) for (const t of i.types) if (t.startsWith('text')) out[t] = await (await i.getType(t)).text()
    return out
  })

const FIELD = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run('2026') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
const MATH = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a+b</m:t></m:r></m:oMath>'
const rich = () =>
  bareDocx(
    p(run('Sales grew') + '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>') +
      p(run('Total ') + MATH) +
      p(run('Date ') + FIELD) +
      p(run('Box ') + '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>') +
      para('End'),
    NOTES,
  )
const counts = async (v: Viewer) => {
  const x = await body(v)
  return { note: count(x, /<footnoteReference /g), math: count(x, /<m:oMath[ >]/g), begin: count(x, /fldCharType="begin"/g), end: count(x, /fldCharType="end"/g), sym: count(x, /<sym /g), direct: count(x, /<color |<rFonts |<b w:val="0"/g) }
}

test('#639 cut and paste moves a footnote, an equation, a field and a symbol with their paragraphs', async () => {
  const v = await open(await rich())
  await selectParas(v, 0, 3)
  await press(v, 'ControlOrMeta+x')
  await select(v, 'End', 3)
  await press(v, 'Enter')
  await press(v, 'ControlOrMeta+v')
  expect(await counts(v)).toEqual({ note: 1, math: 1, begin: 1, end: 1, sym: 1, direct: 0 })
  expect(await texts(v)).toEqual(['Box ', 'End', 'Sales grew', 'Total ', 'Date 2026', ''])
  expect(await part(v, 'word/footnotes.xml')).toContain('See the annual report.')
  // (three steps: the cut, the Enter and the paste)
  await press(v, 'ControlOrMeta+z')
  await press(v, 'ControlOrMeta+z')
  await press(v, 'ControlOrMeta+z')
  expect(await texts(v)).toEqual(['Sales grew', 'Total ', 'Date 2026', 'Box ', 'End'])
  expect(await counts(v)).toEqual({ note: 1, math: 1, begin: 1, end: 1, sym: 1, direct: 0 })
  expect(v.errors).toEqual([])
})

test('#639 a copy has its own equation and field, and no second mark of the note', async () => {
  const v = await open(await rich())
  await selectParas(v, 0, 3)
  await press(v, 'ControlOrMeta+c')
  await select(v, 'End', 3)
  await press(v, 'Enter')
  await press(v, 'ControlOrMeta+v')
  expect(await counts(v)).toEqual({ note: 1, math: 2, begin: 2, end: 2, sym: 1, direct: 0 })
  expect(await texts(v)).toEqual(['Sales grew', 'Total ', 'Date 2026', 'Box ', 'End', 'Sales grew', 'Total ', 'Date 2026', ''])
  expect(v.errors).toEqual([])
})

test('#639 part of a field is copied as its text', async () => {
  const v = await open(await bareDocx(p(run('Date ') + FIELD + run(' after')) + para('End')))
  await select(v, 'Date ', 0, '2026', 2)
  await press(v, 'ControlOrMeta+c')
  await select(v, 'End', 3)
  await press(v, 'ControlOrMeta+v')
  expect(await counts(v)).toMatchObject({ begin: 1, end: 1 })
  expect((await texts(v))[1]).toBe('EndDate 20')
})

const commented = () => bareDocx(p(run('Alpha ') + '<w:commentRangeStart w:id="0"/>' + run('beta gamma') + '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' + run(' delta')) + para('Third'), COMMENTS)

test('#348 cut and paste takes the comment along, a copy leaves it on the original', async () => {
  const v = await open(await commented())
  await select(v, 'beta gamma', 0, 'beta gamma', 10)
  await press(v, 'ControlOrMeta+x')
  await select(v, 'Third', 5)
  await press(v, 'ControlOrMeta+v')
  let x = await body(v)
  expect(x).toMatch(/Third”<\/r><commentRangeStart[^>]*\/><r>“beta gamma”<\/r><commentRangeEnd/)
  expect(await part(v, 'word/comments.xml')).toContain('Check this')
  // pasted a second time, the comment stays where it went
  await press(v, 'ControlOrMeta+v')
  x = await body(v)
  expect([count(x, /<commentRangeStart/g), count(x, /<commentRangeEnd/g)]).toEqual([1, 1])
  expect(x).toMatch(/<commentRangeStart[^>]*\/><r>“beta gamma”<\/r><commentRangeEnd[^>]*\/><r>(<rPr>.*?<\/rPr>)?<commentReference[^>]*\/><\/r><r>“beta gamma”/)
  expect(v.errors).toEqual([])
})

const mixed = () =>
  bareDocx(
    para('first line') + para('third line') + para('alpha') + para('') + para('beta') + p(run('arial20', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="40"/>')) + para('justified', '<w:ind w:left="1440"/><w:jc w:val="both"/>') + para('plain'),
  )

test('#217 a whole line, empty lines, font and size, justification and indent arrive as they were', async () => {
  let v = await open(await mixed())
  await selectParas(v, 0, 1)
  await press(v, 'ControlOrMeta+c')
  await select(v, 'third line', 0)
  await press(v, 'ControlOrMeta+v')
  expect((await texts(v)).slice(0, 3)).toEqual(['first line', 'first line', 'third line'])

  v = await open(await mixed())
  await select(v, 'alpha', 0, 'beta', 4)
  await press(v, 'ControlOrMeta+c')
  await select(v, 'plain', 5)
  await press(v, 'Enter')
  await press(v, 'ControlOrMeta+v')
  expect((await texts(v)).slice(8)).toEqual(['alpha', '', 'beta'])

  v = await open(await mixed())
  await select(v, 'arial20', 0, 'arial20', 7)
  await press(v, 'ControlOrMeta+c')
  await select(v, 'plain', 5)
  await press(v, 'ControlOrMeta+v')
  expect(await body(v)).toMatch(/“plain”<\/r><r><rPr><rFonts w:ascii="Arial" w:hAnsi="Arial"\/><sz w:val="40"\/><\/rPr>“arial20”/)

  v = await open(await mixed())
  await selectParas(v, 6, 7)
  await press(v, 'ControlOrMeta+c')
  await select(v, 'plain', 5)
  await press(v, 'Enter')
  await press(v, 'ControlOrMeta+v')
  expect(count(await body(v), /<ind w:left="1440"\/><jc w:val="both"\/>/g)).toBe(2)
  expect(v.errors).toEqual([])
})

const withTable = () =>
  bareDocx(para('Head', '<w:pStyle w:val="Heading1"/>') + item('Item') + table([['c1'], ['c2']]) + para('Last'), { ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'), styles: HEADING })

test('#345 a selection with a table, whole or in part, puts no page markup on the clipboard', async () => {
  const v = await open(await withTable())
  for (const pick of [
    async () => {
      await v.page.getByText('Last', { exact: true }).click()
      await press(v, 'ControlOrMeta+a')
    },
    () => select(v, 'Head', 0, 'Last', 2),
    () => select(v, 'Head', 2, 'c1', 1),
    () => select(v, 'c2', 1, 'Last', 2),
  ]) {
    await pick()
    await press(v, 'ControlOrMeta+c')
    const html = (await clipboard(v))['text/html']
    expect(html).toContain('<table')
    expect(html).not.toMatch(/de-p|de-marker|de-col-resize|contenteditable|data-o=/)
  }
  expect(v.errors).toEqual([])
})

test('#345 copied with a table and pasted, the heading, the item and the table are there again', async () => {
  const v = await open(await withTable())
  await select(v, 'Head', 0, 'Last', 4)
  await press(v, 'ControlOrMeta+c')
  await select(v, 'Last', 4)
  await press(v, 'Enter')
  await press(v, 'ControlOrMeta+v')
  const x = await body(v)
  expect([count(x, /<tbl>/g), count(x, /w:val="Heading1"/g), count(x, /<numPr>/g)]).toEqual([2, 2, 2])
  // (the last paragraph of the document was copied whole, its mark too)
  expect(await texts(v)).toEqual(['Head', 'Item', 'c1', 'c2', 'Last', 'Head', 'Item', 'c1', 'c2', 'Last', ''])
  await press(v, 'ControlOrMeta+z')
  expect(count(await body(v), /<tbl>/g)).toBe(1)
  expect(v.errors).toEqual([])
})

test('a table cut with the paragraphs round it is that table where it is pasted', async () => {
  const v = await open(await bareDocx(para('one') + table([['c1'], ['c2']]) + para('two') + para('end')))
  await selectParas(v, 0, 4)
  await press(v, 'ControlOrMeta+x')
  await select(v, 'end', 3)
  await press(v, 'Enter')
  await press(v, 'ControlOrMeta+v')
  const x = await body(v)
  expect([count(x, /<tbl>/g), count(x, /<tblBorders>/g)]).toEqual([1, 1])
  expect(await texts(v)).toEqual(['end', 'one', 'c1', 'c2', 'two', ''])
  expect(v.errors).toEqual([])
})

test('cells cut and pasted into cells keep a footnote they hold', async () => {
  const note = '<w:r><w:footnoteReference w:id="1"/></w:r>'
  const tc = (s: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(s)}</w:tc>`
  const grid = '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
  const v = await open(await bareDocx(`<w:tbl><w:tblPr/>${grid}<w:tr>${tc(run('a1') + note)}${tc(run('b1'))}</w:tr><w:tr>${tc(run('a2'))}${tc(run('b2'))}</w:tr></w:tbl>` + para('end'), NOTES))
  await select(v, 'a1', 0, 'b1', 2)
  await press(v, 'ControlOrMeta+x')
  await select(v, 'a2', 0, 'b2', 2)
  await press(v, 'ControlOrMeta+v')
  expect(count(await body(v), /<footnoteReference /g)).toBe(1)
  expect(await texts(v)).toEqual(['', '', 'a1', 'b1', 'end'])
  expect(v.errors).toEqual([])
})

/** the middle of the gap before character `o` of the text node holding `text` */
const point = (v: Viewer, text: string, o: number) =>
  v.page.evaluate(([text, o]) => {
    const root = document.querySelector<HTMLElement>('.de-pages')!
    const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let n = w.nextNode(); n; n = w.nextNode())
      if (n.textContent!.includes(text as string)) {
        const r = document.createRange()
        r.setStart(n, n.textContent!.indexOf(text as string) + (o as number))
        r.collapse(true)
        const b = r.getBoundingClientRect()
        return { x: b.left + 0.5, y: b.top + b.height / 2 }
      }
    throw new Error('no text')
  }, [text, o] as const)

/** drags what is selected, taken at `from`, to `to` */
async function drag(v: Viewer, from: { x: number; y: number }, to: { x: number; y: number }, key?: string) {
  await v.page.mouse.move(from.x, from.y)
  await v.page.mouse.down()
  // (Chromium on a Mac takes a move at once for a new selection, not a drag)
  await wait(v, 300)
  await v.page.mouse.move(from.x + 8, from.y, { steps: 3 })
  if (key) await v.page.keyboard.down(key)
  await v.page.mouse.move(to.x, to.y, { steps: 8 })
  await v.page.mouse.up()
  if (key) await v.page.keyboard.up(key)
  await wait(v, 700)
}

const lines = () => bareDocx(para('First paragraph here') + para('Second paragraph here') + para('Third paragraph here') + para('Fourth paragraph here') + para('Fifth paragraph here'))
const words = () => bareDocx(para('one two three four five') + para('next'))

test('#640 a paragraph dragged lands where it is dropped, in one step', async () => {
  const v = await open(await lines())
  await v.page.getByText('Second paragraph here').click({ clickCount: 3 })
  await drag(v, await point(v, 'Second', 3), await point(v, 'Fourth', 0))
  expect(await texts(v)).toEqual(['First paragraph here', 'Third paragraph here', 'Second paragraph here', 'Fourth paragraph here', 'Fifth paragraph here'])
  await press(v, 'ControlOrMeta+z')
  expect(await texts(v)).toEqual(['First paragraph here', 'Second paragraph here', 'Third paragraph here', 'Fourth paragraph here', 'Fifth paragraph here'])
  await v.page.getByText('Fourth paragraph here').click({ clickCount: 3 })
  await drag(v, await point(v, 'Fourth', 3), await point(v, 'Second', 0))
  expect(await texts(v)).toEqual(['First paragraph here', 'Fourth paragraph here', 'Second paragraph here', 'Third paragraph here', 'Fifth paragraph here'])
  expect(v.errors).toEqual([])
})

test('#640 a word dragged within its line lands where it is dropped; into itself, nothing; with Ctrl or Alt it is copied', async () => {
  const v = await open(await words())
  const line = async () => (await texts(v))[0]
  await select(v, 'one', 14, 'one', 18)
  await drag(v, await point(v, 'one', 16), await point(v, 'one', 4))
  expect(await line()).toBe('one fourtwo three  five')
  await press(v, 'ControlOrMeta+z')
  expect(await line()).toBe('one two three four five')
  await select(v, 'one', 4, 'one', 7)
  await drag(v, await point(v, 'one', 5), await point(v, 'one', 19))
  expect(await line()).toBe('one  three four twofive')
  await press(v, 'ControlOrMeta+z')
  await select(v, 'one', 4, 'one', 13)
  await drag(v, await point(v, 'one', 6), await point(v, 'one', 10))
  expect(await line()).toBe('one two three four five')
  await select(v, 'one', 0, 'one', 3)
  await drag(v, await point(v, 'one', 1), await point(v, 'next', 4), process.platform === 'darwin' ? 'Alt' : 'Control')
  expect(await texts(v)).toEqual(['one two three four five', 'nextone'])
  expect(v.errors).toEqual([])
})

test('#640 list items dragged below a paragraph are still there, and a footnote goes with its sentence', async () => {
  let v = await open(await bareDocx(item('Apple') + item('Pear') + item('Plum') + para('Target line'), listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')))
  await select(v, 'Apple', 0, 'Pear', 4)
  await drag(v, await point(v, 'Apple', 2), await point(v, 'Target', 0))
  expect((await texts(v)).join('|')).toBe('|Plum|Apple|PearTarget line')
  await press(v, 'ControlOrMeta+z')
  expect(await texts(v)).toEqual(['Apple', 'Pear', 'Plum', 'Target line'])

  v = await open(await bareDocx(p(run('Sales grew by ten') + '<w:r><w:footnoteReference w:id="1"/></w:r>') + para('Prepared by Alice'), NOTES))
  await selectParas(v, 0, 1)
  await drag(v, await point(v, 'Sales', 3), await point(v, 'Prepared', 17))
  expect(await texts(v)).toEqual(['Prepared by AliceSales grew by ten', ''])
  expect(count(await body(v), /<footnoteReference /g)).toBe(1)
  expect(v.errors).toEqual([])
})

test('#640 with changes tracked a drag is a deletion there and an insertion here', async () => {
  const v = await open(await words())
  await v.page.locator('button[aria-label*="rack"]').first().click()
  await select(v, 'one', 4, 'one', 7)
  await drag(v, await point(v, 'one', 5), await point(v, 'next', 4))
  const x = await body(v)
  expect(x).toMatch(/<del [^>]*><r><delText>two<\/delText>/)
  expect(x).toMatch(/next”<\/r><ins [^>]*><r>“two”/)
  expect(v.errors).toEqual([])
})

/** puts on the clipboard what another program would */
const give = (v: Viewer, html: string, plain: string, png: boolean) =>
  v.page.evaluate(
    async ([h, t, png]) => {
      const c = Object.assign(document.createElement('canvas'), { width: 20, height: 10 })
      const image = await new Promise<Blob>((r) => c.toBlob((b) => r(b!)))
      await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([h as string], { type: 'text/html' }), 'text/plain': new Blob([t as string], { type: 'text/plain' }), ...(png ? { 'image/png': image } : {}) })])
    },
    [html, plain, png] as const,
  )

test('#637 cells from a spreadsheet are a table, a picture alone is a picture, text with a picture is the text', async () => {
  const cases: [html: string, plain: string, tables: number, pictures: number, text: string][] = [
    ['<table><tr><td>Month</td><td>Sales</td></tr><tr><td>North</td><td>1200</td></tr></table>', 'Month\tSales\nNorth\t1200', 1, 0, 'MonthSalesNorth1200'],
    ['<table><tr><td>Month</td></tr></table>', 'Month', 1, 0, 'Month'],
    ['<img src="https://img.example/a.png" alt="Chart">', '', 0, 1, ''],
    ['<p>Before <img src="file:///tmp/a.png"> after</p>', 'Before  after', 0, 1, 'Before  after'],
  ]
  for (const [html, plain, tables, pictures, text] of cases) {
    const v = await open(await bareDocx(para('S') + para('')))
    await select(v, 'S', 1)
    await press(v, 'Enter')
    await give(v, html, plain, true)
    await press(v, 'ControlOrMeta+v')
    await wait(v, 600)
    const x = await body(v)
    expect([html, count(x, /<tbl>/g), count(x, /<a:blip /g), (await texts(v)).slice(1).join('')]).toEqual([html, tables, pictures, text])
    expect(v.errors).toEqual([])
  }
})

test('pasted into another document: the style by its name, font, size, justification and indent', async () => {
  const styles = '<w:style w:type="paragraph" w:styleId="Q"><w:name w:val="Quote"/><w:qFormat/><w:rPr><w:i/></w:rPr></w:style>'
  const from = await open(await bareDocx(para('quoted', '<w:pStyle w:val="Q"/>') + p(run('big', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="40"/>'), '<w:ind w:left="720"/><w:jc w:val="both"/>') + p(run('a note') + '<w:r><w:footnoteReference w:id="1"/></w:r>') + para('end'), { ...NOTES, styles }))
  await selectParas(from, 0, 3)
  await press(from, 'ControlOrMeta+c')
  const data = await clipboard(from)
  const v = await open(await bareDocx(para('S'), { styles: styles.replace('"Q"', '"Citation"') }))
  await select(v, 'S', 1)
  await press(v, 'Enter')
  await give(v, data['text/html'], data['text/plain'], false)
  await press(v, 'ControlOrMeta+v')
  const x = await body(v)
  expect(x).toContain('<pStyle w:val="Citation"/>')
  expect(x).toMatch(/<ind w:left="720"\/><jc w:val="both"\/>/)
  expect(x).toMatch(/Arial[^]*<sz w:val="40"\/>[^]*“big”/)
  expect(count(x, /footnoteReference|<vertAlign/g)).toBe(0)
  expect((await texts(v)).slice(1)).toEqual(['quoted', 'big', 'a note', ''])
  expect(v.errors).toEqual([])
})

test('text dragged from elsewhere on the page is pasted where it is dropped', async () => {
  const v = await open(await words())
  await v.page.evaluate(() => {
    const d = Object.assign(document.createElement('div'), { id: 'outside', draggable: true, textContent: 'drag me' })
    d.style.cssText = 'position:fixed;left:0;top:0;width:80px;height:30px;z-index:9999;background:#fff'
    d.addEventListener('dragstart', (e) => e.dataTransfer!.setData('text/plain', 'DROPPED '))
    document.body.append(d)
  })
  await drag(v, { x: 20, y: 15 }, await point(v, 'one', 4))
  expect(await texts(v)).toEqual(['one DROPPED two three four five', 'next'])
  await press(v, 'ControlOrMeta+z')
  expect(await texts(v)).toEqual(['one two three four five', 'next'])
  expect(v.errors).toEqual([])
})

test('cut and pasted inside a table cell, a sentence keeps its footnote', async () => {
  const cell = (runs: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${p(runs)}</w:tc>`
  const t = `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr>${cell(run('cell one') + '<w:r><w:footnoteReference w:id="1"/></w:r>')}${cell(run('cell two'))}</w:tr></w:tbl>`
  const v = await open(await bareDocx(t + para('end'), NOTES))
  await v.page.getByText('cell one').click({ clickCount: 3 })
  await press(v, 'ControlOrMeta+x')
  await select(v, 'cell two', 8)
  await press(v, 'ControlOrMeta+v')
  const x = await body(v)
  expect(count(x, /<footnoteReference /g)).toBe(1)
  expect(await texts(v)).toEqual(['', 'cell twocell one', 'end'])
  expect(v.errors).toEqual([])
})

const HEADED = () => bareDocx(p(run('Chapter one'), '<w:pStyle w:val="Heading1"/>') + para('') + item('') + para('end'), { ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'), styles: HEADING })

test('a heading copied: its whole text into an empty paragraph is a heading, into an empty item the item stays, a part of it is text', async () => {
  const pasted = async (end: number, into: number) => {
    const v = await open(await HEADED())
    await select(v, 'Chapter', 0, 'Chapter', end)
    await press(v, 'ControlOrMeta+c')
    await v.page.locator(`.de-page-inner [data-pa="${into}"]`).click()
    await press(v, 'ControlOrMeta+v')
    expect(v.errors).toEqual([])
    return (await body(v)).match(/<p>[^]*?<\/p>|<p\/>/g)!
  }
  expect((await pasted(11, 1))[1]).toContain('<pStyle w:val="Heading1"/>')
  const item = (await pasted(11, 2))[2]
  expect(item).toContain('<numPr>')
  expect(item).toContain('Chapter one')
  expect(item).not.toContain('Heading1')
  expect((await pasted(7, 1))[1]).not.toContain('Heading1')
})

test('a heading copied with its mark (a triple click) stands before what it is pasted into', async () => {
  const v = await open(await HEADED())
  await v.page.getByText('Chapter one').click({ clickCount: 3 })
  await press(v, 'ControlOrMeta+c')
  await v.page.locator('.de-page-inner [data-pa="2"]').click()
  await press(v, 'ControlOrMeta+v')
  const paras = (await body(v)).match(/<p>[^]*?<\/p>|<p\/>/g)!
  expect(paras[2]).toContain('<pStyle w:val="Heading1"/>')
  expect(paras[3]).toContain('<numPr>')
  expect(v.errors).toEqual([])
})

const RTL = '<w:p><w:pPr><w:bidi/><w:ind w:start="720"/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>שלום</w:t></w:r></w:p>'

test('a right-to-left paragraph stays on its side, in another document and back', async () => {
  const from = await open(await bareDocx(RTL + para('end')))
  await selectParas(from, 0, 1)
  await press(from, 'ControlOrMeta+c')
  const data = await clipboard(from)
  expect(data['text/html']).toContain('margin-right:36pt')
  // left to right: at the right, the indent (of the other side) not brought
  const ltr = await open(await bareDocx(para('S')))
  await select(ltr, 'S', 1)
  await press(ltr, 'Enter')
  await give(ltr, data['text/html'], data['text/plain'], false)
  await press(ltr, 'ControlOrMeta+v')
  let x = (await body(ltr)).match(/<p[ >][^]*?<\/p>/g)![1]
  expect(x).toContain('<jc w:val="right"/>')
  expect(x).not.toContain('<ind ')
  // and back into a right-to-left one: still at the right, which the file of such a paragraph calls its start
  await ltr.page.getByText('שלום').click({ clickCount: 3 })
  await press(ltr, 'ControlOrMeta+c')
  const again = await clipboard(ltr)
  const rtl = await open(await bareDocx(p(run('S'), '<w:bidi/>')))
  await select(rtl, 'S', 1)
  await press(rtl, 'Enter')
  await give(rtl, again['text/html'], again['text/plain'], false)
  await press(rtl, 'ControlOrMeta+v')
  x = (await body(rtl)).match(/<p[ >][^]*?<\/p>/g)![1]
  expect(x).toContain('<bidi/>')
  expect(x).not.toMatch(/<jc w:val="(right|end)"\/>/)
  // right to left into right to left: the indent too
  const same = await open(await bareDocx(p(run('S'), '<w:bidi/>')))
  await select(same, 'S', 1)
  await press(same, 'Enter')
  await give(same, data['text/html'], data['text/plain'], false)
  await press(same, 'ControlOrMeta+v')
  expect((await body(same)).match(/<p[ >][^]*?<\/p>/g)![1]).toMatch(/<ind w:(left|start)="720"\/>/)
  expect(same.errors).toEqual([])
})

test('a paragraph with a footnote dragged while changes are tracked: rejected, the document is as it was', async () => {
  const v = await open(await bareDocx(p(run('Sales grew by ten') + '<w:r><w:footnoteReference w:id="1"/></w:r>') + para('Prepared by Alice') + para('end'), NOTES))
  const was = await body(v)
  for (const [from, to] of [[0, 1], [1, 0]] as const) {
    await v.page.locator('button[aria-label*="rack"]').first().click()
    await selectParas(v, from, from + 1)
    await drag(v, await point(v, from ? 'Prepared' : 'Sales', 3), await point(v, to ? 'end' : 'Sales', to ? 3 : 0))
    expect(await body(v)).not.toBe(was)
    await v.pick('Review changes', 'Reject all changes')
    await wait(v, 700)
    expect(await body(v)).toBe(was)
    await v.page.locator('button[aria-label*="rack"]').first().click()
  }
  expect(v.errors).toEqual([])
})

test('a commented text cut, pasted and undone has its comment where it was', async () => {
  const v = await open(await commented())
  const was = await body(v)
  await select(v, 'beta gamma', 0, 'beta gamma', 10)
  await press(v, 'ControlOrMeta+x')
  await press(v, 'ControlOrMeta+z')
  expect(await body(v)).toBe(was)
  await select(v, 'beta gamma', 0, 'beta gamma', 10)
  await press(v, 'ControlOrMeta+x')
  await select(v, 'Third', 5)
  await press(v, 'ControlOrMeta+v')
  await press(v, 'ControlOrMeta+z')
  await press(v, 'ControlOrMeta+z')
  expect(await body(v)).toBe(was)
  expect(await part(v, 'word/comments.xml')).toContain('Check this')
  expect(v.errors).toEqual([])
})
