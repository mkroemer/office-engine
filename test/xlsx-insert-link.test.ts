/** #413: links put in, edited and taken off in a sheet, and an address typed into a cell, as the saved file has them */
import { describe, expect, test } from 'bun:test'
import type { CellLink, LinkHeld, SheetOp } from '../src/core/xlsx/types'
import { MAX_LINKED } from '../src/core/xlsx/types'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const sheets = (more = {}) => [{ name: 'Data', rows: rows([['Site', 'Two', 3], ['a', null, null]]), ...more }, { name: 'Other Sheet', rows: rows([[1]]) }]
const range = (a: string, b = a) => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })
const link = (o: Opened, a: string, to: LinkHeld | null, more: Partial<Extract<SheetOp, { op: 'link' }>> = {}) => o.engine.call('xlsx.sheetOp', [0, { op: 'link', range: range(a), link: to, ...more }])
const type = (o: Opened, ref: string, input: string) => o.engine.call('xlsx.set', [0, [{ ...at(ref), input, link: true }]])
const links = async (o: Opened, ref: string) => ((await o.engine.call('xlsx.cell', [0, at(ref).r, at(ref).c])) as { links?: CellLink[] } | undefined)?.links?.filter((l) => l.from === 'file') ?? []
/** the color and the underline of a cell, by the formats the sheet has at the end */
const look = async (o: Opened, ref: string) => {
  const { r, c } = at(ref)
  const cell = ((await o.engine.call('xlsx.block', [0, r, r + 1])) as any).rows[0]?.cells.find((x: any) => x[0] === c)
  const css = (o.engine as any).xlsx.styles.xfs[cell?.[2] ?? 0].css
  return `${css.color ?? '-'} ${css.textDecoration ?? '-'}`
}
const LINK = '#0563c1 underline'
const PLAIN = '- -'
const saved = async (o: Opened) => {
  const files = await o.save()
  const xml = await files.text('xl/worksheets/sheet1.xml')
  const rels = await files.text('xl/worksheets/_rels/sheet1.xml.rels').catch(() => '')
  return { links: [...xml.matchAll(/<hyperlink [^>]*>/g)].map((m) => m[0].replace(/r:id="([^"]*)"/, (_, id) => `to="${new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(rels)?.[0].match(/Target="([^"]*)"/)?.[1]}"`)), xml }
}

describe('a link put in', () => {
  test('on a cell with text: its address, its look and its entry in the file; one Undo', async () => {
    const o = await openBook(await book({ sheets: sheets() }))
    await link(o, 'A1', { to: 'https://site.test/a?b=1&c=2' })
    expect(await links(o, 'A1')).toEqual([{ from: 'file', href: 'https://site.test/a?b=1&c=2' }])
    expect(await o.shown(0, 0, 0)).toBe('Site')
    expect(await look(o, 'A1')).toBe(LINK)
    expect((await saved(o)).links).toEqual(['<hyperlink ref="A1" to="https://site.test/a?b=1&amp;c=2"/>'])
    await o.engine.call('xlsx.undo', [])
    expect([await links(o, 'A1'), await look(o, 'A1')]).toEqual([[], PLAIN])
    expect((await saved(o)).xml).not.toContain('hyperlink')
    await o.engine.call('xlsx.redo', [])
    expect([(await links(o, 'A1')).length, await look(o, 'A1')]).toEqual([1, LINK])
  })

  test('on an empty cell: the address, or the text asked for, is its text', async () => {
    const o = await openBook(await book({ sheets: sheets() }))
    await link(o, 'B2', { to: 'mailto:ann@mail.test' }, { text: 'ann@mail.test' })
    await link(o, 'C2', { to: 'https://site.test' })
    expect([await o.shown(0, 1, 1), await o.shown(0, 1, 2)]).toEqual(['ann@mail.test', 'https://site.test'])
    expect(await look(o, 'B2')).toBe(LINK)
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect([await o.shown(0, 1, 1), await o.shown(0, 1, 2), await links(o, 'B2')]).toEqual(['', '', []])
  })

  test('to a place in the workbook, which follows its sheet and its rows', async () => {
    const o = await openBook(await book({ sheets: sheets() }))
    await link(o, 'A1', { at: "'Other Sheet'!B3" })
    expect(await links(o, 'A1')).toEqual([{ from: 'file', location: "'Other Sheet'!B3", goto: { sheet: 1, r: 2, c: 1 } }])
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 1, name: 'Sales' }])
    await o.engine.call('xlsx.sheetOp', [1, { op: 'insertRows', at: 0, n: 2 }])
    expect((await saved(o)).links).toEqual(['<hyperlink ref="A1" location="Sales!B5"/>'])
  })

  test('on several cells: one on each; on a merged cell: on its first', async () => {
    const o = await openBook(await book({ sheets: sheets({ tail: '<mergeCells count="1"><mergeCell ref="B1:C1"/></mergeCells>' }) }))
    await o.engine.call('xlsx.sheetOp', [0, { op: 'link', range: range('A1', 'C2'), link: { to: 'https://site.test' } }])
    expect((await saved(o)).links.map((l) => /ref="(\w+)"/.exec(l)![1])).toEqual(['A1', 'B1', 'A2', 'B2', 'C2'])
    // (only the first cell is given a text, and it has one)
    expect(await o.shown(0, 1, 1)).toBe('')
  })

  test('on a filtered list: only on the rows that are shown, and only from those is it taken off', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>', tail: '<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter>' }] }))
    await o.engine.call('xlsx.sheetOp', [0, { op: 'link', range: range('A1', 'A3'), link: { at: 'Data!C1' } }])
    expect((await saved(o)).links).toEqual(['<hyperlink ref="A1" location="Data!C1"/>', '<hyperlink ref="A3" location="Data!C1"/>'])
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'link', range: range('A1', 'A3'), link: { at: 'Data!C1' }, skip: [] }])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'link', range: range('A1', 'A3'), link: null }])
    expect((await saved(o)).links).toEqual(['<hyperlink ref="A2" location="Data!C1"/>'])
  })

  test('not put with a text into an empty cell of an array formula: that is one formula', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="array" ref="B1:B3">A1:A3*1</f><v>1</v></c></row><row r="3"><c r="B3"><v>0</v></c></row>' }] }))
    const { xml } = await saved(o)
    await expect(link(o, 'B2', { to: 'https://site.test' })).rejects.toThrow('part of an array formula')
    expect((await saved(o)).xml).toBe(xml)
    // (on a cell that shows something it is a look and an address only)
    await link(o, 'B3', { to: 'https://site.test' })
    expect((await saved(o)).xml).toContain('<f t="array" ref="B1:B3">A1:A3*1</f>')
  })

  test('of a cell that a merge empties: gone with its text, back with it by Undo', async () => {
    const o = await openBook(await book({ sheets: sheets({ tail: '<hyperlinks><hyperlink ref="B1:B2" location="Data!A2"/></hyperlinks>' }) }))
    const before = (await saved(o)).links
    await o.engine.call('xlsx.sheetOp', [0, { op: 'merge', range: range('A1', 'B1') }])
    const merged = (await saved(o)).links
    expect(merged).toEqual(['<hyperlink ref="B2" location="Data!A2"/>'])
    await o.engine.call('xlsx.undo', [])
    expect([(await saved(o)).links, await o.shown(0, 0, 1)]).toEqual([before, 'Two'])
    await o.engine.call('xlsx.redo', [])
    expect((await saved(o)).links).toEqual(merged)
  })

  test('refused: a link that runs code or names another scheme, one to nothing, too many cells; nothing is changed', async () => {
    const o = await openBook(await book({ sheets: sheets() }))
    for (const to of ['javascript:alert(1)', ' java\tscript:alert(1)', 'data:text/html,x', 'file:///etc/passwd', '']) expect(link(o, 'A1', { to }), to).rejects.toThrow('cannot be used')
    expect(link(o, 'A1', { at: '' })).rejects.toThrow('cannot be used')
    expect(o.engine.call('xlsx.sheetOp', [0, { op: 'link', range: { r0: 0, c0: 0, r1: MAX_LINKED, c1: 0 }, link: { to: 'https://site.test' } }])).rejects.toThrow('Too many cells')
    expect((await saved(o)).xml).not.toContain('hyperlink')
    expect(await look(o, 'A1')).toBe(PLAIN)
  })
})

describe('a link edited and taken off', () => {
  test('a new address keeps the look the cell was given since, and the tip of the file', async () => {
    const o = await openBook(await book({ sheets: sheets({ tail: '<hyperlinks><hyperlink ref="A1" location="B2" tooltip="Read me" display="Shown"/></hyperlinks>' }) }))
    await o.engine.call('xlsx.format', [0, range('A1'), { color: '#ff0000' }])
    await link(o, 'A1', { to: 'https://new.test' })
    expect(await links(o, 'A1')).toEqual([{ from: 'file', href: 'https://new.test', tooltip: 'Read me' }])
    expect((await saved(o)).xml).toContain('display="Shown"')
    expect(await look(o, 'A1')).toBe('#ff0000 -')
  })

  test('taken off: the text stays, the look of a link goes, one of the author stays', async () => {
    const o = await openBook(await book({ sheets: sheets() }))
    await link(o, 'A1', { to: 'https://site.test' })
    await link(o, 'B1', { to: 'https://site.test' })
    await o.engine.call('xlsx.format', [0, range('B1'), { color: '#ff0000' }])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'link', range: { r0: 0, c0: 0, r1: 1_048_575, c1: 2 }, link: null }])
    expect([await o.shown(0, 0, 0), await look(o, 'A1'), await look(o, 'B1')]).toEqual(['Site', PLAIN, '#ff0000 underline'])
    expect((await saved(o)).links).toEqual([])
    await o.engine.call('xlsx.undo', [])
    expect((await saved(o)).links).toHaveLength(2)
    expect(await look(o, 'A1')).toBe(LINK)
  })

  test('part of a link over a range: the other cells keep theirs', async () => {
    const o = await openBook(await book({ sheets: sheets({ tail: '<hyperlinks><hyperlink ref="A1:A3" location="B2"/></hyperlinks>' }) }))
    await link(o, 'A2', null)
    expect([(await links(o, 'A1')).length, (await links(o, 'A2')).length, (await links(o, 'A3')).length]).toEqual([1, 0, 1])
  })
})

describe('an address typed into a cell', () => {
  test('is saved as its link, with the look of one; one Undo takes back both', async () => {
    const o = await openBook(await book({ sheets: sheets() }))
    await type(o, 'B2', 'www.site.test')
    await type(o, 'C2', 'ann@mail.test')
    expect((await saved(o)).links).toEqual(['<hyperlink ref="B2" to="https://www.site.test"/>', '<hyperlink ref="C2" to="mailto:ann@mail.test"/>'])
    expect([await look(o, 'B2'), await o.shown(0, 1, 1)]).toEqual([LINK, 'www.site.test'])
    await o.engine.call('xlsx.undo', [])
    expect([await links(o, 'C2'), await o.shown(0, 1, 2)]).toEqual([[], ''])
    // emptied: the link goes with the text
    await type(o, 'B2', '')
    expect(await links(o, 'B2')).toEqual([])
  })

  test('not a text with an address in it, one after an apostrophe, a formula, a table header, nor what is pasted or set by a host', async () => {
    const o = await openBook(await book({ sheets: sheets() }))
    for (const [ref, input] of [['A3', 'see www.site.test'], ['A4', "'www.site.test"], ['A5', '="www.site.test"'], ['A6', 'site.test'], ['A7', 'javascript:alert(1)']] as const) {
      await type(o, ref, input)
      expect(await links(o, ref), input).toEqual([])
    }
    await o.set(0, 'A8', 'www.site.test')
    expect(await links(o, 'A8')).toEqual([])
  })

  test('on a protected sheet: only where it lets links be put in', async () => {
    const open = async (flag: string) => openBook(await book({ sheets: sheets({ tail: `<sheetProtection sheet="1"${flag}/>` }) }))
    const shut = await open('')
    expect(link(shut, 'A1', { to: 'https://site.test' })).rejects.toThrow('changing links is not allowed')
    const lets = await open(' insertHyperlinks="0"')
    // (its cells are locked all the same)
    expect(link(lets, 'A1', { to: 'https://site.test' })).rejects.toThrow('protected')
  })
})

describe('what a file for Excel may have', () => {
  /** `n` links in column F, one a row */
  const many = (n: number, more = '') => `<hyperlinks>${Array.from({ length: n }, (_, i) => `<hyperlink ref="F${i + 1}" location="B2"/>`).join('')}${more}</hyperlinks>`
  const MOST = 65_530
  const count = async (o: Opened) => (await saved(o)).links.length
  const over = (n: number) => ({ r0: 0, c0: 7, r1: n - 1, c1: 7 })
  const add = (o: Opened, n: number, to: LinkHeld | null = { to: 'https://site.test' }, g = over(n)) => o.engine.call('xlsx.sheetOp', [0, { op: 'link', range: g, link: to }])

  test('two ranges at once, with room for one: neither gets it; with room for both, one Undo takes both off', async () => {
    const o = await openBook(await book({ sheets: sheets({ tail: many(MOST - 5) }) }))
    const both = (n: number) => o.engine.call('xlsx.sheetOps', [0, [over(4), { ...over(n), c0: 9, c1: 9 }].map((g) => ({ op: 'link', range: g, link: { to: 'https://site.test' } })), true])
    await expect(both(4)).rejects.toThrow('Too many links')
    expect(await count(o)).toBe(MOST - 5)
    expect(await look(o, 'H1')).toBe(PLAIN)
    await both(1)
    expect(await count(o)).toBe(MOST)
    await o.engine.call('xlsx.undo', [])
    expect(await count(o)).toBe(MOST - 5)
  })

  test('an address, or a place in the workbook, of 2,079 characters; a longer one is refused, or, typed, stays text', async () => {
    const o = await openBook(await book({ sheets: sheets() }))
    const long = (n: number) => 'https://site.test/'.padEnd(n, 'a')
    await link(o, 'A1', { to: long(2079) })
    await link(o, 'B1', { at: `Data!${'A1,'.repeat(691)}A` })
    await type(o, 'A3', long(2079))
    const had = (await saved(o)).links
    expect(had).toHaveLength(3)
    for (const x of [{ to: long(2080) }, { to: long(9000) }, { at: 'A'.repeat(2080) }]) expect(link(o, 'A1', x)).rejects.toThrow('too long: Excel takes 2,079 characters')
    await type(o, 'B3', long(2080))
    // (what is counted is the address the file gets, not the text typed)
    await type(o, 'C3', `www.${'b'.repeat(2068)}.test`)
    expect([(await o.shown(0, 2, 1)).length, await look(o, 'B3'), await links(o, 'B3'), await links(o, 'C3')]).toEqual([2080, PLAIN, [], []])
    expect((await saved(o)).links).toEqual(had)
    // over a linked cell: a text that names one address does not lead to another
    await type(o, 'A3', long(2100))
    expect(await links(o, 'A3')).toEqual([])
    await o.engine.call('xlsx.undo', [])
    expect((await saved(o)).links).toEqual(had)
  })

  test('65,530 links on a sheet: the last ones go in, one more is refused or stays text; one changed is none more', async () => {
    const o = await openBook(await book({ sheets: sheets({ tail: many(MOST - 3) }) }))
    expect(add(o, 4)).rejects.toThrow('Too many links: a sheet takes 65,530')
    expect([await count(o), await o.shown(0, 0, 7)]).toEqual([MOST - 3, ''])
    await add(o, 2)
    await type(o, 'A3', 'www.site.test')
    await type(o, 'B3', 'www.site.test')
    expect([await count(o), await o.shown(0, 2, 1), await look(o, 'A3'), await look(o, 'B3')]).toEqual([MOST, 'www.site.test', LINK, PLAIN])
    // changed: another address for ten cells that have one, typed and put in
    await add(o, 10, { to: 'https://other.test' }, { r0: 0, c0: 5, r1: 9, c1: 5 })
    await type(o, 'F11', 'www.other.test')
    expect(await count(o)).toBe(MOST)
    // of ten cells five have none
    expect(add(o, 10, undefined, { r0: 0, c0: 7, r1: 6, c1: 7 })).rejects.toThrow('Too many links')
    // room again once one is taken off; the other sheet has its own
    await link(o, 'F20', null)
    await type(o, 'B4', 'www.site.test')
    expect([await count(o), (await links(o, 'B4')).length]).toEqual([MOST, 1])
    await o.engine.call('xlsx.sheetOp', [1, { op: 'link', range: over(5), link: { to: 'https://site.test' } }])
    expect((await o.engine.call('xlsx.cell', [1, 4, 7]) as any).links).toHaveLength(1)
  }, 60_000)

  test('a link over a range counts as one until part of it is changed: then as one for each cell', async () => {
    const o = await openBook(await book({ sheets: sheets({ tail: many(MOST - 10, '<hyperlink ref="H1:H13" location="B2"/>') }) }))
    // (one cell of 13 changed or freed: twelve entries at least)
    expect(add(o, 1, null)).rejects.toThrow('Too many links')
    expect(add(o, 3)).rejects.toThrow('Too many links')
    expect(await count(o)).toBe(MOST - 9)
    await add(o, 13, null)
    expect(await count(o)).toBe(MOST - 10)
    await add(o, 10)
    expect(await count(o)).toBe(MOST)
  }, 60_000)

  test('a file that came with more keeps them, and may change them; it gets no further ones', async () => {
    const o = await openBook(await book({ sheets: sheets({ tail: many(MOST + 5) }) }))
    await link(o, 'F1', { to: 'https://site.test' })
    expect(link(o, 'A1', { to: 'https://site.test' })).rejects.toThrow('Too many links')
    await link(o, 'F2', null)
    expect(await count(o)).toBe(MOST + 4)
    // and back, by Undo
    await o.engine.call('xlsx.undo', [])
    expect(await count(o)).toBe(MOST + 5)
  }, 60_000)
})
