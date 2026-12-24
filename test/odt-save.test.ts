/**
 * OpenDocument text files saved as .odt (`nativeOdf`): what was edited is written into content.xml, the rest of the
 * file is what it was. `check` opens every saved file again and compares it with the document that was saved.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { unzipSync, zipSync } from 'fflate'
import { readFileSync } from 'node:fs'
import { startCollab } from '../src/collab'
import type { DocComment } from '../src/core/comments'
import type { Block, Paragraph } from '../src/core/docx/types'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { DocumentClient, type OpenOptions } from '../src/core/worker/client'
import { parseXml } from '../src/core/xml'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { ODT, odtFile, PNG, RICH } from './odt-builder'

const fixture = (name: string) => new Blob([readFileSync(new URL(`./fixtures/legacy/${name}`, import.meta.url))])
const rich = () => odtFile(RICH)
const simple = (body: string, auto = '') => odtFile({ body, auto })
const P = (text: string, style = 'Standard') => `<text:p text:style-name="${style}">${text}</text:p>`

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

const zipOf = (b: Blob) => ZipArchive.open(new BlobSource(b))
const bytesOf = async (b: Blob) => new Uint8Array(await b.arrayBuffer())
const textOf = (p: Paragraph) => p.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'field' ? `{${r.kind}}` : `[${r.t}]`)).join('')

async function open(src: Blob, opts: OpenOptions = { nativeOdf: true }, name = 'test.odt') {
  const client = await DocumentClient.open(src, { worker: false, name, ...opts })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  const warnings: string[] = []
  client.on('warning', (w) => warnings.push(w.text))
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  let failed: string | undefined
  client.on('docx:done', (d) => (failed = d.error))
  await client.call('docx.start')
  if (failed) throw new Error(failed)
  const ed = new DocxEditor(client, st, () => {})
  const settle = async () => {
    for (let i = 0; ed.busy && i < 3000; i++) await Bun.sleep(1)
    expect(ed.busy).toBe(false)
  }
  /** the place of the paragraph that starts with a text (in the body or a cell) */
  const at = (text: string): string => {
    for (const [i, b] of st.blocks.entries()) {
      if (b.t === 'p' && textOf(b).startsWith(text)) return String(i)
      if (b.t === 'tbl') for (const [r, row] of b.rows.entries()) for (const [c, cell] of row.cells.entries()) for (const [k, x] of cell.blocks.entries()) if (x.t === 'p' && textOf(x).startsWith(text)) return `${i}.${r}.${c}.${k}`
    }
    throw new Error(`no paragraph “${text}”`)
  }
  /** selects from `a` to `b` in the paragraph that starts with `text`; `a` alone: the caret; neither: all of it */
  const select = (text: string, a?: number, b = a) => {
    const pa = at(text)
    const [i, r, c, k] = pa.split('.').map(Number)
    const top = st.blocks[i]
    const p = (top.t === 'tbl' ? top.rows[r].cells[c].blocks[k] : top) as Paragraph
    const len = p.runs.reduce((n, x) => n + (x.t === 'text' ? x.text.length : 1), 0)
    return (ed.input.lastSel = { a: { pa, o: a ?? 0 }, f: { pa, o: b ?? len } })
  }
  const save = async () => {
    await settle()
    const blob = await client.call('save')
    const zip = await zipOf(blob)
    return { blob, zip, content: await zip.text('content.xml'), styles: zip.has('styles.xml') ? await zip.text('styles.xml') : '', manifest: zip.has('META-INF/manifest.xml') ? await zip.text('META-INF/manifest.xml') : '' }
  }
  const undoAll = async () => {
    for (let i = 0; ed.canUndo && i < 100; i++) {
      ed.undo()
      await settle()
    }
  }
  return { client, st, ed, settle, at, select, save, undoAll, warnings }
}
type Doc = Awaited<ReturnType<typeof open>>

/** what the reader makes of a block, without what differs from file to file (ids, languages, rounding) */
function plain(b: Block): unknown {
  const round = (v: unknown) => (typeof v === 'number' ? Math.round(v) : v)
  if (b.t === 'tbl') return b.rows.map((r) => r.cells.map((c) => [c.colSpan, c.rowSpan, c.shd, c.borders, c.blocks.map(plain)]))
  if (b.t !== 'p') return b.t
  const runs: { k: string; x: string }[] = []
  for (const r of b.runs) {
    if (r.t !== 'text') {
      runs.push({ k: r.t, x: r.t === 'img' ? `${Math.round(r.w)}×${Math.round(r.h)} ${r.alt ?? ''}` : '' })
      continue
    }
    if (!r.text) continue
    const { lang: _, ...s } = r.s as Record<string, unknown>
    const k = JSON.stringify([Object.entries(s).filter(([, v]) => v !== undefined && v !== false).map(([a, v]) => [a === 'hl' ? 'shd' : a, round(v)]).sort((x, y) => String(x[0]).localeCompare(String(y[0]))), r.href, r.cm?.length])
    const last = runs[runs.length - 1]
    if (last?.k === k) last.x += r.text
    else runs.push({ k, x: r.text })
  }
  const ps = Object.entries(b.ps).filter(([k, v]) => v !== undefined && v !== false && v !== 0 && k !== 'outline').map(([k, v]) => [k, k === 'line' ? Math.round((v as number) * 20) : round(v)]).sort((x, y) => String(x[0]).localeCompare(String(y[0])))
  return [b.sid, ps, b.marker?.text, runs]
}

/** the saved file, opened again, shows the document that was saved; and undoing everything gives the file back */
async function check(d: Doc, original: string) {
  const out = await d.save()
  parseXml(out.content)
  parseXml(out.styles || '<x/>')
  const again = await open(out.blob)
  expect(again.client.info.ext).toBe('odt')
  expect(again.st.blocks.map(plain)).toEqual(d.st.blocks.map(plain))
  await d.undoAll()
  expect((await d.save()).content).toBe(original)
  return out
}
const contentOf = async (b: Blob) => (await zipOf(b)).text('content.xml')
/** what two texts do not have in common */
function diff(a: string, b: string) {
  let i = 0
  while (i < a.length && a[i] === b[i]) i++
  let j = 0
  while (j < Math.min(a.length, b.length) - i && a[a.length - 1 - j] === b[b.length - 1 - j]) j++
  return { was: a.slice(i, a.length - j), now: b.slice(i, b.length - j) }
}

describe('a file saved as it was opened', () => {
  for (const [name, src] of [
    ['sample.odt', () => fixture('sample.odt')],
    ['pandoc.odt', () => fixture('pandoc.odt')],
    ['textutil.odt', () => fixture('textutil.odt')],
    ['a document with everything', rich],
  ] as const)
    test(`${name}: the same bytes`, async () => {
      const file = await src()
      const d = await open(file)
      expect(d.client.info).toMatchObject({ kind: 'docx', converted: 'odt', ext: 'odt' })
      const out = await d.save()
      expect(out.blob.type).toBe(ODT)
      expect(await bytesOf(out.blob)).toEqual(await bytesOf(file))
      expect(d.warnings).toEqual([])
    })
})

describe('one edited paragraph', () => {
  test('is the only thing that changes; every other entry is copied', async () => {
    const file = await rich()
    const was = await zipOf(file)
    const before = await was.text('content.xml')
    const d = await open(file)
    opInsert(d.ed, d.select('Between lists', 7), ' the')
    const out = await d.save()
    expect(out.content).toBe(before.replace('>Between lists<', '>Between the lists<'))
    expect(out.zip.list().map((e) => e.name)).toEqual(was.list().map((e) => e.name))
    expect(out.zip.list()[0]).toMatchObject({ name: 'mimetype', method: 0 })
    // (at the very start of the file, as file(1) and others look for it)
    expect(new TextDecoder().decode((await bytesOf(out.blob)).subarray(30, 38 + ODT.length))).toBe('mimetype' + ODT)
    for (const e of was.list()) if (e.name !== 'content.xml') expect(await out.zip.bytes(e.name)).toEqual(await was.bytes(e.name))
    expect(d.warnings).toEqual([])
  })

  test('keeps the elements in it: a comment, notes, fields, tracked changes, bookmarks, frames', async () => {
    const file = await rich()
    const before = await contentOf(file)
    for (const start of ['Chapter one', 'Commented', 'Notes', 'Fields', 'Tracked', '[img] picture', 'Column text one', 'Sub', 'Landscape', 'The end with']) {
      const d = await open(file)
      const pa = d.at(start)
      const p = d.st.blocks[Number(pa)] as Paragraph
      const o = p.runs.reduce((n, r) => n + (r.t === 'text' ? r.text.length : 1), 0)
      opInsert(d.ed, (d.ed.input.lastSel = { a: { pa, o }, f: { pa, o } }), '!')
      const { was, now } = diff(before, (await d.save()).content)
      expect([start, was, now]).toEqual([start, '', '!'])
      expect(d.warnings).toEqual([])
    }
  })

  test('undone and redone: from the document, not from a log of edits', async () => {
    const file = await rich()
    const before = await contentOf(file)
    const d = await open(file)
    opInsert(d.ed, d.select('Between', 7), 'X')
    await d.settle()
    d.select('Interrupting')
    d.ed.toggle('b')
    await d.settle()
    opEnter(d.ed, d.select('Number two', 6))
    await d.settle()
    const changed = (await d.save()).content
    await d.undoAll()
    expect((await d.save()).content).toBe(before)
    while (d.ed.canRedo) {
      d.ed.redo()
      await d.settle()
    }
    expect((await d.save()).content).toBe(changed)
  })
})

describe('text and its look', () => {
  const body = P('Some words here') + P('Second paragraph')
  const cases: [string, (ed: DocxEditor) => void, RegExp][] = [
    ['bold', (ed) => ed.toggle('b'), /fo:font-weight="bold"/],
    ['italic', (ed) => ed.toggle('i'), /fo:font-style="italic"/],
    ['underline', (ed) => ed.toggle('u'), /style:text-underline-style="solid"/],
    ['strike', (ed) => ed.toggle('strike'), /style:text-line-through-style="solid"/],
    ['size', (ed) => ed.setSize(20), /fo:font-size="20pt"/],
    ['color', (ed) => ed.setColor('#ff0000'), /fo:color="#ff0000"/],
    ['highlight', (ed) => ed.setHighlight('#ffff00'), /fo:background-color="#ffff00"/],
    ['font', (ed) => ed.setFont('Courier New'), /Courier New/],
  ]
  for (const [what, run, attr] of cases)
    test(what, async () => {
      const file = await simple(body)
      const d = await open(file)
      d.select('Some words', 5, 10)
      run(d.ed)
      await d.settle()
      const out = await check(d, await contentOf(file))
      const m = /Some <text:span text:style-name="([^"]+)">words<\/text:span> here/.exec(out.content)!
      expect(m).not.toBeNull()
      expect(new RegExp(`<style:style style:name="${m[1]}" style:family="text">.*?</style:style>`).exec(out.content)![0]).toMatch(attr)
      expect(out.content).toContain(P('Second paragraph'))
    })

  test('taken off again where a span gives it', async () => {
    const file = await rich()
    const d = await open(file)
    d.select('[img]First page', 12, 17)
    d.ed.toggle('b')
    await d.settle()
    await check(d, await contentOf(file))
  })

  test('new styles take no name that is used, whatever it is', async () => {
    const auto = ['T1', 'T2', 'P1', 'constructor', '__proto__'].map((n) => `<style:style style:name="${n}" style:family="text"><style:text-properties fo:color="#00ff00"/></style:style>`).join('')
    const file = await simple(`${P('Some <text:span text:style-name="constructor">green</text:span> and <text:span text:style-name="__proto__">more</text:span> words')}${P('Other', 'toString')}`, auto)
    const d = await open(file)
    d.select('Some green', 3, 13)
    d.ed.toggle('b')
    await d.settle()
    d.select('Other')
    d.ed.setPara({ align: 'center' })
    await d.settle()
    const out = await check(d, await contentOf(file))
    const names = [...out.content.matchAll(/<style:style style:name="([^"]+)"/g)].map((m) => m[1])
    expect(new Set(names).size).toBe(names.length)
    expect(names.length).toBeGreaterThan(5)
  })

  test('tabs, repeated spaces, line breaks and markup characters', async () => {
    const file = await simple(P('ab'))
    const d = await open(file)
    opInsert(d.ed, d.select('ab', 1), '\t<x>  & "q"   \u00a0]]>')
    await d.settle()
    const o = textOf(d.st.blocks[0] as Paragraph).length - 1
    opInsert(d.ed, d.select('a', o), '\n', { label: 'linebreak' })
    const out = await check(d, await contentOf(file))
    expect(out.content).toContain('a<text:tab/>&lt;x&gt; <text:s/>&amp; ')
    expect(out.content).toContain('<text:line-break/>b</text:p>')
  })

  test('a count of spaces is not made longer than it is read', async () => {
    const file = await simple(P('a<text:s text:c="999999999"/>b'))
    const d = await open(file)
    opInsert(d.ed, d.select('a', 1), 'x')
    const out = await d.save()
    expect(out.content.length).toBeLessThan((await contentOf(file)).length + 200)
  })

  test('hyperlinks: a new one, one changed, one removed', async () => {
    const file = await simple(P('See the site') + P('Old <text:a xlink:type="simple" xlink:href="https://example.com/a">link</text:a> here'))
    const d = await open(file)
    d.select('See the', 8, 12)
    await d.ed.setLink('https://example.com/?a=1&b=2')
    await d.settle()
    d.select('Old link', 4, 8)
    await d.ed.setLink('https://example.com/b')
    await d.settle()
    const out = await d.save()
    expect(out.content).toContain('xlink:href="https://example.com/?a=1&amp;b=2"')
    expect(out.content).toContain('xlink:href="https://example.com/b"')
    expect(out.content).not.toContain('https://example.com/a"')
    await check(d, await contentOf(file))
  })
})

describe('paragraphs', () => {
  test('alignment, indents and spacing', async () => {
    const file = await simple(P('One') + P('Two') + P('Three'))
    const d = await open(file)
    d.select('Two')
    d.ed.setPara({ align: 'center' })
    await d.settle()
    d.ed.setPara({ line: 1.5 })
    await d.settle()
    d.ed.setPara({ after: 12, before: 6 })
    await d.settle()
    d.ed.indent(1)
    await d.settle()
    const out = await check(d, await contentOf(file))
    const name = /<text:p text:style-name="([^"]+)">Two/.exec(out.content)![1]
    const style = new RegExp(`<style:style style:name="${name}".*?</style:style>`).exec(out.content)![0]
    for (const a of ['fo:text-align="center"', 'fo:line-height="150%"', 'fo:margin-bottom="12pt"', 'fo:margin-top="6pt"', 'fo:margin-left="36pt"', 'style:parent-style-name="Standard"']) expect(style).toContain(a)
    expect(out.content).toContain(P('One'))
    expect(out.content).toContain(P('Three'))
  })

  test('split, joined, new and deleted ones', async () => {
    const file = await rich()
    const original = await contentOf(file)
    const steps: ((d: Doc) => void)[] = [
      (d) => opEnter(d.ed, d.select('Between lists', 7)),
      (d) => opBackspace(d.ed, { a: { pa: d.at('Interrupting'), o: 0 }, f: { pa: d.at('Interrupting'), o: 0 } }),
      (d) => opEnter(d.ed, d.select('Landscape', 4)),
      (d) => opEnter(d.ed, d.select('Column text two', 15)),
      (d) => opDelete(d.ed, { a: { pa: d.at('After a break'), o: 0 }, f: { pa: d.at('Tab'), o: 3 } }),
    ]
    for (const step of steps) {
      const d = await open(file)
      step(d)
      await d.settle()
      await check(d, original)
    }
  })

  test('styles: a heading made of a paragraph, a paragraph of a heading, one the file does not have', async () => {
    const file = await simple(P('Plain') + '<text:h text:style-name="Heading_20_1" text:outline-level="1">Head</text:h>' + P('Last'))
    const d = await open(file)
    d.select('Plain')
    await d.ed.applyCanon('h2')
    await d.settle()
    d.select('Head')
    await d.ed.applyCanon('normal')
    await d.settle()
    d.select('Last')
    await d.ed.applyCanon('h3')
    await d.settle()
    const out = await d.save()
    expect(out.content).toMatch(/<text:h text:style-name="Heading_20_2" text:outline-level="2" text:is-list-header="true">Plain<\/text:h>/)
    expect(out.content).toMatch(/<text:p text:style-name="[^"]+">Head<\/text:p>/)
    expect(out.content).toMatch(/<text:h text:style-name="[^"]+" text:outline-level="3">Last<\/text:h>/)
    const h3 = /text:style-name="([^"]+)" text:outline-level="3"/.exec(out.content)![1]
    expect(out.styles).toContain(`style:name="${h3}"`)
    const again = await open(out.blob)
    expect(again.st.blocks.map((b) => (b.t === 'p' ? [textOf(b), b.sid] : b.t))).toEqual(d.st.blocks.map((b) => (b.t === 'p' ? [textOf(b), b.sid] : b.t)))
  })

  test('the look of a named style', async () => {
    const file = await simple(P('Body', 'Text_20_body') + P('Plain'))
    const d = await open(file)
    const sid = (d.st.blocks[0] as Paragraph).sid
    d.ed.styled(await d.client.call('docx.styleSet', sid!, { b: true, color: '#0000ff' }))
    const out = await d.save()
    expect(out.content).toBe(await contentOf(file))
    const { was, now } = diff(await (await zipOf(file)).text('styles.xml'), out.styles)
    expect(was).toBe('')
    expect(now).toContain('fo:font-weight="bold"')
    expect(now).toContain('fo:color="#0000ff"')
  })

  test('page and column breaks', async () => {
    const file = await simple(P('Before after') + P('Last'))
    const d = await open(file)
    d.select('Before', 7)
    d.ed.insertPageBreak()
    await d.settle()
    const out = await d.save()
    expect(out.content).toMatch(/fo:break-before="page"/)
    const again = await open(out.blob)
    expect(again.st.blocks.map((b) => b.t === 'p' && textOf(b)).filter(Boolean)).toEqual(['Before ', 'after', 'Last'])
  })
})

describe('lists', () => {
  test('new ones, bulleted and numbered, nested, and ended again', async () => {
    const file = await simple(['One', 'Two', 'Three', 'Four'].map((t) => P(t)).join(''))
    const d = await open(file)
    d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '2', o: 1 } }
    d.ed.toggleList('number')
    await d.settle()
    d.select('Two', 1)
    d.ed.indent(1)
    await d.settle()
    d.select('Four')
    d.ed.toggleList('bullet')
    await d.settle()
    const markers = d.st.blocks.map((b) => b.t === 'p' && b.marker?.text)
    const out = await check(d, await contentOf(file))
    expect(markers[0]).toBe('1.')
    expect(markers[2]).toBe('2.')
    expect(out.content).toMatch(/<text:list text:style-name="[^"]+"><text:list-item><text:p[^>]*>One<\/text:p><text:list><text:list-item><text:p[^>]*>Two<\/text:p><\/text:list-item><\/text:list><\/text:list-item><text:list-item><text:p[^>]*>Three<\/text:p><\/text:list-item><\/text:list>/)
  })

  test('items of the file: added, moved in and out, taken out, deleted', async () => {
    const file = await rich()
    const original = await contentOf(file)
    const steps: ((d: Doc) => void)[] = [
      (d) => opEnter(d.ed, d.select('Number one', 10)),
      (d) => (d.select('Bullet two', 1), d.ed.indent(1)),
      (d) => (d.select('Nested b', 1), d.ed.indent(-1)),
      (d) => (d.select('Number two', 1), d.ed.toggleList('number')),
      (d) => (d.select('Bullet one', 1), d.ed.toggleList('bullet')),
      (d) => (d.select('Between lists', 1), d.ed.toggleList('number')),
      (d) => opDelete(d.ed, { a: { pa: d.at('Number one'), o: 0 }, f: { pa: d.at('Number two'), o: 0 } }),
      (d) => opEnter(d.ed, d.select('Number nine', 6)),
      (d) => (d.select('In cell', 1), d.ed.indent(1)),
    ]
    for (const [i, step] of steps.entries()) {
      const d = await open(file)
      step(d)
      await d.settle()
      const out = await check(d, original)
      // what was not touched is there as it was
      for (const s of ['<text:p text:style-name="P2">Deep</text:p>', '<text:p text:style-name="Text_20_body">Interrupting</text:p>']) expect([i, out.content.includes(s)]).toEqual([i, true])
    }
  })
})

describe('tables', () => {
  test('text of a cell: only its paragraph changes, and a value it no longer shows goes', async () => {
    const file = await rich()
    const before = await contentOf(file)
    const d = await open(file)
    opInsert(d.ed, d.select('Head A', 4), 'er')
    await d.settle()
    expect((await d.save()).content).toBe(before.replace('Head A<', 'Header A<'))
    opInsert(d.ed, d.select('3.5', 3), '1')
    const out = await check(d, before)
    expect(out.content).toContain('<text:p text:style-name="Standard">3.51</text:p>')
    expect(out.content).not.toContain('office:value="3.5"')
    // the table in a cell, and the header rows
    expect(out.content).toContain(/<table:table table:name="Inner".*?<\/table:table>/s.exec(before)![0])
    expect(out.content).toContain('<table:table-header-rows>')
  })

  test('rows and columns, merged cells, colors', async () => {
    const file = await rich()
    const original = await contentOf(file)
    for (const step of [
      (d: Doc) => d.ed.tableOp('rowBelow'),
      (d: Doc) => d.ed.tableOp('colRight'),
      (d: Doc) => d.ed.tableOp('delRow'),
      (d: Doc) => d.ed.setCellShade('#00ff00'),
    ]) {
      const d = await open(file)
      d.select('Last', 1)
      step(d)
      await d.settle()
      await check(d, original)
    }
  })

  test('a new one, and one deleted', async () => {
    const file = await rich()
    const d = await open(file)
    d.select('Between lists', 13)
    d.ed.insertTable(2, 3)
    await d.settle()
    d.select('Last', 1)
    d.ed.tableOp('delTable')
    await d.settle()
    const out = await d.save()
    expect(out.content.match(/<table:table /g)?.length).toBe(1)
    expect(out.content.match(/<table:table-cell /g)?.length).toBe(6)
    const again = await open(out.blob)
    expect(again.st.blocks.filter((b) => b.t === 'tbl').map((b) => b.t === 'tbl' && [b.rows.length, b.rows[0].cells.length])).toEqual([[2, 3]])
  })

  test('rows and cells that repeat are not written out without bound', async () => {
    const cell = `<table:table-cell table:number-columns-repeated="2">${P('r')}</table:table-cell>`
    const table = (rows: number) => `<table:table table:name="T"><table:table-column table:number-columns-repeated="2"/><table:table-row table:number-rows-repeated="${rows}">${cell}</table:table-row></table:table>${P('end')}`
    const few = await simple(table(3))
    const d = await open(few)
    opInsert(d.ed, d.select('r', 1), 'x')
    const out = await check(d, await contentOf(few))
    expect(out.content.match(/>rx?<\/text:p>/g)?.length).toBe(6)

    const many = await open(await simple(table(1e9)))
    opInsert(many.ed, many.select('r', 1), 'x')
    await expect(many.save()).rejects.toThrow('more rows or columns')
    await many.undoAll()
    opInsert(many.ed, many.select('end', 3), '!')
    expect((await many.save()).content).toContain('table:number-rows-repeated="1000000000"')
  })
})

describe('pictures', () => {
  /** the browser's Image, which gives a picture's size, for one test (others look whether there is one) */
  const picture = () => {
    const g = globalThis as { Image?: unknown }
    const had = 'Image' in g
    const was = g.Image
    g.Image = class {
      naturalWidth = 40
      naturalHeight = 30
      onload?: () => void
      set src(_: string) {
        setTimeout(() => this.onload?.())
      }
    }
    return () => {
      if (had) g.Image = was
      else delete g.Image
    }
  }

  test('a new one is in the package and in the manifest; undone, both are the file’s', async () => {
    const restore = picture()
    try {
      const file = await rich()
      const d = await open(file)
      d.select('Between lists', 7)
      await d.ed.insertImages([new File([PNG], 'x.png', { type: 'image/png' })])
      const out = await d.save()
      const path = /xlink:href="(Pictures\/[0-9A-F]+\.png)"/.exec(out.content)![1]
      expect(await out.zip.bytes(path)).toEqual(PNG)
      expect(out.manifest).toContain(`<manifest:file-entry manifest:full-path="${path}" manifest:media-type="image/png"/>`)
      expect(out.zip.list()[0].name).toBe('mimetype')
      parseXml(out.manifest)
      const again = await open(out.blob)
      expect(again.st.blocks.map(plain)).toEqual(d.st.blocks.map(plain))
      await d.undoAll()
      expect(await bytesOf((await d.save()).blob)).toEqual(await bytesOf(file))
    } finally {
      restore()
    }
  })

  test('a deleted one leaves the package and the manifest, unless something else shows it', async () => {
    const d = await open(await rich())
    opDelete(d.ed, d.select('[img] picture', 0, 1))
    const out = await d.save()
    expect(out.content).not.toContain('Pictures/a.png')
    expect(out.zip.has('Pictures/a.png')).toBe(false)
    expect(out.manifest).not.toContain('Pictures/a.png')
    expect(out.manifest).toContain('Pictures/b.png')

    const img = (n: number) => `<draw:frame draw:name="i${n}" text:anchor-type="as-char" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>`
    const twice = await open(await odtFile({ body: P(`${img(1)}one`) + P(`${img(2)}two`), files: { 'Pictures/a.png': PNG } }))
    opDelete(twice.ed, twice.select('[img]one', 0, 1))
    expect((await twice.save()).zip.has('Pictures/a.png')).toBe(true)
  })

  test('another size and description', async () => {
    const file = await rich()
    const d = await open(file)
    d.select('[img] picture', 0, 1)
    d.ed.resizeImage(0.5)
    await d.settle()
    const out = await check(d, await contentOf(file))
    expect(out.content).toMatch(/draw:name="Image1"[^>]*svg:width="36pt" svg:height="18pt"/)
    expect(out.content).toContain('<svg:title>T</svg:title><svg:desc>D</svg:desc>')
  })
})

describe('comments', () => {
  const author = { name: 'Zoë <b>' }
  const comment = (id: string, text: string): DocComment => ({ id, author, time: '2026-03-04T05:06:07Z', text })

  test('a new one', async () => {
    const file = await rich()
    const d = await open(file)
    d.select('Between lists', 0, 7)
    const range = d.ed.commentRange()!
    await d.client.call('comments.set', '2000000A', comment('2000000A', 'Two\nlines & more'))
    expect(d.ed.markComment('2000000A', range)).toBe(true)
    const out = await d.save()
    const now = out.content
    expect(now).toContain('<dc:creator>Zoë &lt;b&gt;</dc:creator>')
    expect(now).toContain('<text:p>Two</text:p><text:p>lines &amp; more</text:p></office:annotation>Between<office:annotation-end ')
    const again = await open(out.blob)
    expect((await again.client.call('comments.list')).map((c) => c.text)).toContain('Two\nlines & more')
  })

  test('one of the file: answered, resolved, changed, deleted', async () => {
    const file = await rich()
    const before = await contentOf(file)
    const d = await open(file)
    const [c, point] = await d.client.call('comments.list')
    await d.client.call('comments.set', c.id, { ...c, done: true })
    expect((await d.save()).content).toBe(before.replace('loext:resolved="false"', 'loext:resolved="true"'))
    await d.client.call('comments.set', c.id, { ...c, text: 'Changed' })
    let out = await d.save()
    expect(out.content).toContain('Changed</text:p></office:annotation>range of words<office:annotation-end')
    await d.client.call('comments.set', c.id, c)
    expect((await d.save()).content).toBe(before)
    await d.client.call('comments.set', '2000000B', { ...comment('2000000B', 'Reply'), parent: c.id })
    out = await d.save()
    expect(out.content).toContain('<text:p>Reply</text:p>')
    expect(d.warnings).toEqual(['Replies to comments are saved in the OpenDocument file as comments of their own'])
    await d.client.call('comments.set', '2000000B', null)
    await d.client.call('comments.set', point.id, null)
    out = await d.save()
    expect(out.content).not.toContain('<text:p>Point</text:p>')
    expect(out.content).toContain('here and a point comment.')
  })
})

describe('what an OpenDocument file has no place for', () => {
  test('page setup, headers and footers: refused before they are made', async () => {
    const d = await open(await rich())
    await expect(d.client.call('docx.page', { w: 400 })).rejects.toThrow('cannot be changed')
    await expect(d.client.call('docx.hf', { header: [], footer: [] } as never)).rejects.toThrow('cannot be changed')
    expect(d.warnings.length).toBe(2)
  })

  test('changes tracked in the editor: told when made, not saved until they are decided', async () => {
    const file = await simple(P('Some words'))
    const d = await open(file)
    d.ed.setTracking(true)
    opInsert(d.ed, d.select('Some', 4), ' more')
    await d.settle()
    expect(d.warnings.join()).toContain('Tracked changes cannot be saved')
    await expect(d.save()).rejects.toThrow('accept or reject')
    // the Word document can hold them
    expect(await (await zipOf(await d.client.call('save', 'docx'))).text('word/document.xml')).toContain('<w:ins ')
    d.ed.review(true, true)
    await d.settle()
    expect((await d.save()).content).toContain('>Some more words</text:p>')
  })

  test('a signature is of the file as it was', async () => {
    const signature = 'META-INF/documentsignatures.xml'
    const file = await odtFile({ body: P('Signed'), files: { [signature]: '<x/>' } })
    const d = await open(file)
    expect((await d.save()).zip.has(signature)).toBe(true)
    opInsert(d.ed, d.select('Signed', 6), '!')
    const out = await d.save()
    expect(out.zip.has(signature)).toBe(false)
    expect(out.manifest).not.toContain(signature)
    expect(d.warnings.join()).toContain('signature')
  })
})

describe('the option', () => {
  test('off: the document and the file saved are those of before', async () => {
    const file = fixture('sample.odt')
    const off = await open(file, {})
    expect(off.client.info.ext).toBeUndefined()
    const blob = await off.client.call('save')
    expect(blob.type).toContain('wordprocessingml')
    const document = await (await zipOf(blob)).text('word/document.xml')
    expect(document).not.toContain('oeo')
    // and it is what a file opened with it is edited as
    const on = await open(file)
    expect(on.st.blocks.map(plain)).toEqual(off.st.blocks.map(plain))
    const docx = await on.client.call('save', 'docx')
    expect(docx.type).toBe(blob.type)
    expect(await (await zipOf(docx)).text('word/document.xml')).not.toContain('oeo')
    expect((await open(docx, {}, 'a.docx')).st.blocks.map(plain)).toEqual((await open(blob, {}, 'a.docx')).st.blocks.map(plain))
  })

  test('a template and a flat file are saved as Word documents, without a word', async () => {
    for (const file of [await odtFile({ body: P('T'), mime: `${ODT}-template` }), new Blob([`<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:mimetype="${ODT}"><office:body><office:text><text:p>Flat</text:p></office:text></office:body></office:document>`])]) {
      const d = await open(file)
      expect(d.client.info).toMatchObject({ converted: 'odt' })
      expect(d.client.info.ext).toBeUndefined()
      expect((await d.client.call('save')).type).toContain('wordprocessingml')
      expect(d.warnings).toEqual([])
    }
  })

  test('spreadsheets and presentations are too, for now', async () => {
    for (const [name, type] of [['sample.ods', 'spreadsheetml'], ['sample.odp', 'presentationml']]) {
      const client = await DocumentClient.open(fixture(name), { worker: false, name, nativeOdf: true })
      clients.push(client)
      expect(client.info.ext).toBeUndefined()
      expect((await client.call('save')).type).toContain(type)
    }
  })

  test('a file that changes could not be put into is saved as a Word document, and that is told', async () => {
    const deep = '<text:span>'.repeat(80) + 'x' + '</text:span>'.repeat(80)
    const d = await open(await simple(P(deep)))
    expect(d.client.info.ext).toBeUndefined()
    expect(d.warnings.join()).toContain('saved as a Word document')
  })

  test('not in a room', async () => {
    const d = await open(await simple(P('x')))
    const transport = { connect() {}, send() {}, close() {} }
    expect(() => startCollab(d.client, { transport, room: 'r', user: { name: 'A' } })).toThrow('nativeOdf')
  })
})

test('text from the file is not taken for markup, nor marks for text', async () => {
  const file = await simple(P(' oeo:n="5" &lt;oeo:src oeo:n="1"/&gt; $&amp; $1 &amp;amp;') + P('Next'))
  const d = await open(file)
  opInsert(d.ed, d.select('Next', 4), '$& $1 $`')
  const out = await check(d, await contentOf(file))
  expect(out.content).toContain('Next$&amp; $1 $`</text:p>')
  const docx = await open(await d.client.call('save', 'docx'), {}, 'a.docx')
  expect(textOf(docx.st.blocks[0] as Paragraph)).toContain('oeo:n="5" <oeo:src oeo:n="1"/> $&')
})

test('the folders of the package stay in it', async () => {
  const zip = await zipOf(await simple(P('Text')))
  const files: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = { mimetype: [await zip.bytes('mimetype'), { level: 0 }], 'Configurations2/images/': new Uint8Array() }
  for (const e of zip.list()) files[e.name] ??= await zip.bytes(e.name)
  const d = await open(new Blob([zipSync(files) as BlobPart]))
  opInsert(d.ed, d.select('Text', 4), '!')
  const out = Object.keys(unzipSync(await bytesOf((await d.save()).blob)))
  expect(out).toEqual(Object.keys(files))
})
