/**
 * The order of day and month in the texts of formulas that leave it open (`">=01/12/2026"` alone): the first such formula
 * typed says it for the workbook, by the locale of whoever types it, and every copy and the file saved hold it.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { dateOrderOpen, evaluateFormula, parseFormula } from '../src/core/xlsx/formula'
import { ZipArchive } from '../src/core/zip'
import { book, rows, unzip, type BookSpec } from './xlsx-builder'

const PART = 'docProps/custom.xml'
/** 15 January, 5 December, 20 December and 12 May 2026 beside an amount */
const DATA = [[46037, 100], [46361, 1000], [46376, 2000], [46154, 50]]
const source = (more: Partial<BookSpec> = {}, extra: (string | { f: string; v: number })[] = []) =>
  book({ sheets: [{ name: 'S', rows: rows([...DATA, ...extra.map((x) => [x])]) }, { name: 'T', rows: rows([[1]]) }], ...more })
const FORMULAS = ['=SUMIF(A1:A4,">=01/12/2026",B1:B4)', '=SUMIF(A1:A4,"05/12/2026",B1:B4)', '=TEXT(DATEVALUE("05/12/2026"),"yyyy-mm-dd")', '=COUNTIF(A1:A4,">=01/12/2026")']
const DAY = ['3000', '1000', '2026-12-05', '2']
const MONTH = ['3150', '50', '2026-05-12', '4']

const open = async (src: Blob) => {
  const c = await DocumentClient.open(src, { worker: false })
  // (reads every sheet)
  await c.direct('collab.digest')
  return c
}
/** types `inputs` down column D of sheet `sheet`, from row `r` */
const type = (c: DocumentClient, inputs: string[], locale?: string, r = 0, sheet = 0) => c.call('xlsx.set', sheet, inputs.map((input, i) => ({ r: r + i, c: 3, input })), locale ? { locale } : undefined)
const value = async (c: DocumentClient, r: number, k = 3, sheet = 0) => (await c.call('xlsx.cell', sheet, r, k))?.value
const values = (c: DocumentClient, n = 4, r = 0) => Promise.all(Array.from({ length: n }, (_, i) => value(c, r + i)))
const customOf = async (c: DocumentClient) => {
  const zip = await unzip(await c.call('save'))
  return zip.has(PART) ? zip.text(PART) : undefined
}
/** the parts of a saved file */
const parts = async (b: Blob) => {
  const zip = await ZipArchive.open(new BlobSource(b))
  return Object.fromEntries(await Promise.all(zip.list().map(async (e) => [e.name, await zip.text(e.name)]))) as Record<string, string>
}

describe('alone', () => {
  for (const [locale, want] of [['en-GB', DAY], ['de-DE', DAY], [undefined, DAY], ['en-US', MONTH]] as const)
    test(`typed with ${locale ?? 'no locale'}, and in the file saved, opened by anybody and computed again`, async () => {
      const a = await open(await source())
      await type(a, FORMULAS, locale)
      expect(await values(a)).toEqual([...want])
      const file = await a.call('save')
      const b = await open(file)
      await b.call('xlsx.set', 0, [{ r: 0, c: 1, input: '101' }, { r: 3, c: 1, input: '51' }, { r: 0, c: 0, input: '46038' }], { locale: 'en-US' })
      expect(await values(b)).toEqual(want === DAY ? DAY : ['3152', '51', '2026-05-12', '4'])
      expect(await customOf(b)).toBe(await customOf(a))
      expect(Object.keys(await parts(file)).includes(PART)).toBe(want === DAY)
      for (const c of [a, b]) c.destroy()
    })

  test('what the formula says of itself goes before, and nothing else is read otherwise', async () => {
    const a = await open(await source({}, ['05/12/2026']))
    await type(a, ['=MONTH("12/25/2026")', '=DAY("05/12/2026")', '=DAY("5/12/26")', '=DAY("25/12/26")', '=DAY(A5)', '=DAY("2026-12-05")', '=DAY("12/25/2026")+DAY("05/12/2026")', '=DAY("12/25/2026")+IFERROR(DAY("25/12/2026"),0)'], 'en-GB')
    expect(await values(a, 8)).toEqual(['12', '5', '5', '25', '12', '5', '37', '25'])
    a.destroy()
  })

  test('a formula without such a date marks no workbook, nor does what nobody typed', async () => {
    const a = await open(await source())
    await type(a, ['=SUM(B1:B4)', '=DATEVALUE("2026-12-05")', '=MONTH("25/12/2026")', '="due 05/12/2026"', '=DAY("05/05/2026")', "'=DAY(\"05/12/2026\")", '05/12/2026', '=12/5/2026'], 'en-GB')
    expect(await customOf(a)).toBeUndefined()
    // (a value of a list, a text file: `year` 0; a formula Replace makes; then one by hand)
    await a.call('xlsx.set', 0, [{ r: 9, c: 3, input: '=DAY("05/12/2026")' }], { locale: 'en-GB', year: 0 })
    await a.call('xlsx.set', 0, [{ r: 9, c: 3, input: '' }, { r: 10, c: 3, input: '=DAY("2026-12-05")' }], { locale: 'en-GB' })
    await a.call('xlsx.replace', 0, '2026-12-05', '05/12/2026', { formulas: true })
    expect(await value(a, 10)).toBe('12')
    expect(await customOf(a)).toBeUndefined()
    a.destroy()
  })

  test('a workbook that has such formulas goes on reading them as it did, on any sheet and also one typed over', async () => {
    const f = { f: 'DAY("05/12/2026")', v: 12 }
    const a = await open(await book({ sheets: [{ name: 'S', rows: rows(DATA) }, { name: 'T', rows: rows([[null, null, null, f]]) }] }))
    await type(a, FORMULAS, 'en-GB')
    expect(await values(a)).toEqual(MONTH)
    await type(a, ['=DAY("05/12/2026")+0'], 'en-GB', 0, 1)
    expect(await value(a, 0, 3, 1)).toBe('12')
    expect(await customOf(a)).toBeUndefined()
    a.destroy()
    // the same the other way round: an en-US hand in a workbook read day first
    const b = await open(await source())
    await type(b, [FORMULAS[0]], 'en-GB')
    await type(b, FORMULAS, 'en-US')
    expect(await values(b)).toEqual(DAY)
    // and once none is left, the next one says
    await type(b, ['', '', '', ''])
    await type(b, FORMULAS, 'en-US')
    expect(await values(b)).toEqual(MONTH)
    expect(await customOf(b)).toBeUndefined()
    b.destroy()
  })

  test('only a text that is read as a date says it, or is held to it', async () => {
    const other = ['="10/11/12"', '=IF(B1="10-11-12",1,0)', '="05/12/"&"2026"', '=B1&" 01/02/03"', '=SUBSTITUTE("01/02/03","/","-")', '=LEN("01/02/2026")', '=VLOOKUP("10-11-12",A1:B4,2,FALSE)', '=MATCH("04-05-06",A1:A4,0)', '=IF(B1=1,"01-02-03","x")', '=HYPERLINK("x","01/02/2026")', '=+"01/02/2026"', '=LET(n,1,"01/02/2026")', '="01/02/2026"&""', '=XLOOKUP("10-11-12",A1:A4,B1:B4,"")']
    for (const f of other) {
      const a = await open(await source())
      await type(a, [f], 'en-GB')
      await type(a, ['=DAY("05/12/2026")'], 'en-US', 1)
      expect([f, await value(a, 1)]).toEqual([f, '12'])
      // (nor does the one there keep the next from saying it)
      await type(a, [''], 'en-US', 1)
      await type(a, ['=DAY("05/12/2026")'], 'en-GB', 1)
      expect([f, await value(a, 1)]).toEqual([f, '5'])
      a.destroy()
    }
    const read = [
      ['=DAY("05/12/2026"+0)', '5'], ['=DAY(--"05/12/2026")', '5'], ['=DAY(IF(TRUE,"05/12/2026",""))', '5'], ['=DAY(LEFT("05/12/2026",10))', '5'], ['=DAY(+"05/12/2026")', '5'], ['=SUM(COUNTIF(A1:A4,{">=01/12/2026","x"}))', '2'],
      ['=LET(d,"05/12/2026",DAY(d))', '5'], ['="05/12/2026"%', '463.61'], ['=LOOKUP(1,{1,"05/12/2026";2,"x";3,"y"})-46356', '5'], ['=XLOOKUP(1,{1,2},{"05/12/2026","x"})-46356', '5'], ['=XLOOKUP(9,B1:B4,A1:A4,"05/12/2026")-46356', '5'], ['=DAY(LOOKUP(2,{1,2},{"","05/12/2026"}))', '5'], ['=DAY(VLOOKUP(1,{1,"05/12/2026"},2,FALSE))', '5'], ['=DAY(HLOOKUP(1,{1;"05/12/2026"},2,FALSE))', '5'], ['=ROUND("05/12/2026"%*100,0)-46356', '5'], ['=DAY("05/12/"&"2026 "&"")+0*DAY("05/12/2026"&"")', '5'], ['=LAMBDA(d,DAY(d))("05/12/2026")', '5'], ['=DAY("05-12-2026")', '5'], ['=DAY("5-12-26")', '5'], ['=DAY("5/12/26")', '5'],
    ]
    for (const [f, want] of read) {
      const a = await open(await source())
      await type(a, [f], 'en-GB')
      await type(a, [f], 'en-US', 1)
      expect([f, ...(await values(a, 2))]).toEqual([f, want, want])
      a.destroy()
    }
  })

  test('where days are counted from 1904 a day before is no date, and holds nothing', async () => {
    for (const [date1904, want] of [['1', '5'], ['0', '12']]) {
      const a = await open(await source({ pr: `date1904="${date1904}"` }))
      await type(a, ['=IFERROR(DAY("05/12/1903"),0)'], 'en-US')
      await type(a, ['=DAY("05/12/2026")'], 'en-GB', 1)
      expect([date1904, await value(a, 1)]).toEqual([date1904, want])
      a.destroy()
    }
  })

  test('a formula that went with its sheet holds nothing', async () => {
    const a = await open(await source())
    await type(a, ['=DAY("05/12/2026")'], 'en-US', 0, 1)
    await type(a, ['=DAY("05/12/2026")'], 'en-GB')
    expect(await value(a, 0)).toBe('12')
    await type(a, [''])
    await a.call('xlsx.bookOp', { op: 'delete', index: 1 })
    await type(a, ['=DAY("05/12/2026")'], 'en-GB')
    expect(await value(a, 0)).toBe('5')
    a.destroy()
  })

  test('what the name of a sheet looks like says nothing', () => {
    expect(dateOrderOpen(`DAY("05/12/2026")+'"25-12-2026"'!B1`, false)).toBe(true)
  })

  test('what does not hold the order (`dateOrderOpen`) has one value in both, whatever the formula and its names', () => {
    let seed = 7
    const rand = () => (seed = (seed * 1664525 + 1013904223) >>> 0) / 4294967296
    const pick = <T,>(xs: T[]) => xs[Math.floor(rand() * xs.length)]
    const TEXTS = ['"05/12/2026"', '">=05/12/2026"', '"5-12-26"', '"10-11-12"', '"25/12/2026"', '"12/25/2026"', '"2026-12-05"', '"05/12/2026 10:30"', '"05/05/2026"', '"31/12/1903"', '{"05/12/2026",1}']
    const NAMES = ['NA', 'NB', 'NC']
    const gen = (depth: number): string => {
      const x = rand()
      if (depth <= 0 || x < 0.25) return pick([...TEXTS, ...TEXTS, 'A1', 'A5', 'A1:A5'])
      const a = () => gen(depth - 1)
      if (x < 0.35) return pick(NAMES)
      if (x < 0.55) return `${pick(['DAY', 'DATEVALUE', 'LEN', 'T', 'TRIM', 'ISNUMBER', 'N', '-', '+'])}(${a()})`
      if (x < 0.65) return `(${a()}${pick(['+', '&', '=', '>='])}${a()})`
      return pick([
        () => `IF(${a()},${a()},${a()})`, () => `IFERROR(${a()},${a()})`, () => `COUNTIF(A1:A5,${a()})`, () => `LET(q,${a()},${pick(['q', 'DAY(q)', 'LEN(q)'])})`, () => `LAMBDA(q,${pick(['q', 'DAY(q)', a()])})(${a()})`,
        () => `${pick(NAMES)}(${a()})`, () => `SUM(MAP(${a()},${pick(NAMES)}))`, () => `XLOOKUP(${a()},{1},${a()},${a()})`, () => `LOOKUP(1,{1},${a()})`, () => `VLOOKUP(1,${a()},1,FALSE)`, () => `INDEX(${a()},1)`, () => `TEXTJOIN(",",TRUE,${a()})`,
      ])()
    }
    const cells = [46037, 46361, 46376, 46154, '05/12/2026']
    let [open, turned] = [0, 0]
    for (let i = 0; i < 6000; i++) {
      const defs = Object.fromEntries(NAMES.map((n) => [n, rand() < 0.5 ? `LAMBDA(w,${pick(['w', 'DAY(w)', gen(1)])})` : gen(1)]))
      const f = gen(3)
      const date1904 = i % 2 > 0
      const asts = Object.fromEntries(NAMES.map((n) => [n, parseFormula(defs[n])]))
      const [month, day] = [false, true].map((dayFirst) => JSON.stringify(evaluateFormula(f, { provider: { value: (_, r, c) => (c ? null : (cells[r] ?? null)), bounds: () => ({ rows: 5, cols: 1 }), date1904, dayFirst, name: (n) => asts[n.toUpperCase()] }, sheet: 'S', r: 9, c: 9 })))
      if (dateOrderOpen(f, date1904) || NAMES.some((n) => dateOrderOpen(defs[n], date1904, true))) open++
      else expect([f, defs, day]).toEqual([f, defs, month])
      if (day !== month) turned++
    }
    // (and the formulas made are of both kinds)
    expect([open > 1000, open < 5000, turned > 100]).toEqual([true, true, true])
  })

  test('Undo and Redo take the order with the formula', async () => {
    const a = await open(await source({}, [{ f: 'DAY("05/12/2026")', v: 12 }]))
    await a.call('xlsx.set', 0, [{ r: 4, c: 0, input: '' }])
    await type(a, FORMULAS, 'en-GB')
    expect(await values(a)).toEqual(DAY)
    await a.call('xlsx.undo')
    expect(await customOf(a)).toBeUndefined()
    await a.call('xlsx.undo')
    await a.call('xlsx.set', 1, [{ r: 0, c: 0, input: '2' }])
    expect(await value(a, 4, 0)).toBe('12')
    await a.call('xlsx.set', 0, [{ r: 4, c: 0, input: '' }])
    await type(a, FORMULAS, 'en-GB')
    await a.call('xlsx.undo')
    await a.call('xlsx.redo')
    expect(await values(a)).toEqual(DAY)
    expect(await customOf(a)).toContain('dmy')
    a.destroy()
  })

  test('a sheet duplicated, the formula filled and copied read alike', async () => {
    const a = await open(await source())
    await type(a, [FORMULAS[0].replace(/([AB])(\d)/g, '$$$1$$$2')], 'en-GB')
    await a.call('xlsx.sheetOp', 0, { op: 'fill', dir: 'down', range: { r0: 0, c0: 3, r1: 2, c1: 3 } } as never)
    await a.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
    expect(await values(a, 3)).toEqual(['3000', '3000', '3000'])
    // (the copy stands after its original)
    expect(await value(a, 2, 3, 1)).toBe('3000')
    a.destroy()
  })
})

describe('the file', () => {
  const PROPS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<op:Properties xmlns:op="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><op:property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpwstr>A &amp; B</vt:lpwstr></op:property></op:Properties>'
  const OWN = '<op:property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="FormulaDateOrder"><vt:lpwstr xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">dmy</vt:lpwstr></op:property>'
  const withProps = (xml = PROPS, more: Partial<BookSpec> = {}) =>
    source({
      types: '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>',
      parts: {
        [PART]: xml,
        '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>',
      },
      ...more,
    })

  test('the property is a part of its own, named by the package, and saving twice writes it once', async () => {
    const a = await open(await source())
    await type(a, FORMULAS, 'en-GB')
    await a.call('save')
    const p = await parts(await a.call('save'))
    expect(p[PART].match(/<property /g)).toHaveLength(1)
    expect(p[PART]).toContain('pid="2" name="FormulaDateOrder"')
    expect(p['_rels/.rels'].match(/relationships\/custom-properties" Target="docProps\/custom.xml"/g)).toHaveLength(1)
    expect(p['[Content_Types].xml'].match(/PartName="\/docProps\/custom.xml" ContentType="application\/vnd.openxmlformats-officedocument.custom-properties\+xml"/g)).toHaveLength(1)
    a.destroy()
  })

  test('the properties a file has stay, whether ours comes or goes', async () => {
    const a = await open(await withProps())
    await type(a, FORMULAS, 'en-GB')
    expect(await customOf(a)).toBe(PROPS.replace('</op:Properties>', `${OWN}</op:Properties>`))
    const b = await open(await a.call('save'))
    expect(await values(b)).toEqual(DAY)
    await type(b, ['', '', '', ''])
    await type(b, FORMULAS, 'en-US')
    expect(await values(b)).toEqual(MONTH)
    expect(await customOf(b)).toBe(PROPS)
    for (const c of [a, b]) c.destroy()
  })

  test('a strict file, a property in another case and one with the last number there is', async () => {
    const strict = PROPS.replace(/http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/(custom-properties|docPropsVTypes)/g, (_, x) => `http://purl.oclc.org/ooxml/officeDocument/${x === 'custom-properties' ? 'customProperties' : x}`)
    const src = await withProps(strict)
    const zip = await parts(src)
    const rels = zip['_rels/.rels'].replace('http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties', 'http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties')
    const a = await open(await withProps(strict, { parts: { [PART]: strict, '_rels/.rels': rels } }))
    await type(a, FORMULAS, 'en-GB')
    const file = await a.call('save')
    const p = await parts(file)
    expect(p['_rels/.rels']).toBe(rels)
    expect(p[PART]).toContain('<vt:lpwstr xmlns:vt="http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes">dmy<')
    const b = await open(file)
    await type(b, [FORMULAS[0]], 'en-US')
    expect(await value(b, 0)).toBe('3000')
    // (Excel tells names apart without their case)
    const c = await open(await withProps(PROPS.replace('</op:Properties>', `${OWN.replace('FormulaDateOrder', 'formuladateorder').replace('dmy', ' DMY ')}</op:Properties>`), { sheets: [{ name: 'S', rows: rows([...DATA, [{ f: 'DAY("05/12/2026")', v: 5 }]]) }] }))
    await type(c, FORMULAS, 'en-US')
    expect(await values(c)).toEqual(DAY)
    expect((await customOf(c))!.match(/formuladateorder/gi)).toHaveLength(1)
    const d = await open(await withProps(PROPS.replace('pid="2"', 'pid="2147483647"')))
    await type(d, FORMULAS, 'en-GB')
    expect((await customOf(d))!.match(/pid="\d+"/g)).toEqual(['pid="2147483647"', 'pid="2"'])
    for (const x of [a, b, c, d]) x.destroy()
  })

  test('names, conditional formats and lists are read as the cells are, and set nothing', async () => {
    const cf = '<conditionalFormatting sqref="A1:A4"><cfRule type="expression" dxfId="0" priority="1"><formula>$A1&gt;=DATEVALUE("01/12/2026")</formula></cfRule></conditionalFormatting>'
    const list = '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="F1"><formula1>INDIRECT("A"&amp;DAY("02/01/2026"))</formula1></dataValidation></dataValidations>'
    const styles =
      '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs></styleSheet>'
    const names = '<definedName name="CUT">DATEVALUE("01/12/2026")</definedName><definedName name="CRIT">"&gt;=01/12/2026"</definedName><definedName name="LATER">CUT+1</definedName><definedName name="LAST">DATEVALUE("31/12/2026")</definedName>'
    const read = async (a: DocumentClient) => {
      const block = await a.call('xlsx.block', 0, 0, 4, true)
      await type(a, ['=DAY(CUT)', '=COUNTIF(A1:A4,CRIT)', '=DAY(LATER)', '=DAY(CUT)+DAY("25/12/2026")', '=DAY("01/12/2026")+DAY(CUT)', '=DAY(LAST)'])
      return [block.rows.filter((r) => (r as { cf?: unknown }).cf).map((r) => r.r), (await a.call('xlsx.listValues', 0, 0, 5))?.inputs, await values(a, 6)]
    }
    const all = { sheets: [{ name: 'S', rows: rows(DATA), tail: cf + list }, { name: 'T' }], styles, names }
    const month = await open(await source(all))
    expect(await read(month)).toEqual([[0, 1, 2, 3], ['46037'], ['12', '4', '13', '37', '24', '31']])
    expect(await customOf(month)).toBeUndefined()
    const day = await open(await withProps(PROPS.replace('</op:Properties>', `${OWN}</op:Properties>`), all))
    expect(await read(day)).toEqual([[1, 2], ['46361'], ['1', '2', '2', '26', '2', '31']])
    for (const c of [month, day]) c.destroy()
    // what a text decides is read by it in either workbook, what none does by the workbook's order, and a text of a cell month first
    const more = Object.entries({ US: 'DATEVALUE("12/25/2026")', UK: 'DATEVALUE("25/12/2026")', DUE: 'DATEVALUE(S!$H$1)', GIVES: 'IF(TRUE,"05/12/2026","")', AGAIN: 'GIVES', READS: 'LAMBDA(d,DATEVALUE(d))', PLUS: 'LAMBDA(x,DATEVALUE("05/12/2026")+x)', BACK: 'LAMBDA(x,DATEVALUE("12/25/2026")-x)', PART: '"10-11-12"', LOOKS: 'IF(S!$B$1=PART,0,S!$H$1)', TELLS: 'LAMBDA(x,"05/12/2026")', CODE1: 'LAMBDA(d,IF(d="10-11-12",0,DATEVALUE(d)))', CODE2: 'LAMBDA(d,IF(d=PART,0,DATEVALUE(d)))', LATE: 'IF(S!$B$1>0,"12/25/2026","")' })
    const spec = { sheets: [{ name: 'S', rows: rows([[46037, 100, null, null, null, null, null, '05/12/2026'], ...DATA.slice(1)]) }, { name: 'T' }], names: more.map(([n, f]) => `<definedName name="${n}">${f.replace(/"/g, '&quot;')}</definedName>`).join('') }
    const wants = [
      ['US', '46381', '46381'], ['UK', '46381', '46381'], ['US+0*DAY("25/12/2026")', '46381', '46381'], ['UK+0*DAY("12/25/2026")', '46381', '46381'], ['DAY("05/12/2026")+0*US', '12', '5'],
      ['DAY(DUE)', '12', '12'], ['DAY(DUE)+DAY("05/12/2026")', '24', '17'], ['DAY(GIVES)', '12', '5'], ['DAY(AGAIN)', '12', '5'], ['DAY(GIVES)+DAY("25/12/2026")', '30', '30'],
      ['DAY(READS("05/12/2026"))', '12', '5'], ['DAY(READS("25/12/2026"))', '25', '25'], ['DAY(READS(H1))', '12', '12'], ['SUM(MAP({"05/12/2026","06/12/2026"},READS))-2*DATE(2026,5,12)', '31', '415'],
      ['DAY(PLUS(0))', '12', '5'], ['DAY(PLUS(0))+0*DAY("12/25/2026")', '12', '5'], ['DAY(BACK(0))+DAY("05/12/2026")', '37', '30'], ['IF(B1=PART,0,DAY(H1))', '12', '12'], ['IF(B1="10-11-12",0,DAY(H1))', '12', '12'],
      ['DAY(LOOKS)', '12', '12'], ['DAY(TELLS(1))', '12', '5'], ['IFERROR(CODE1("25/12/2026"),7)', '7', '7'], ['IFERROR(CODE2("25/12/2026"),7)', '7', '7'],
      ['DATEVALUE(LATE)', '46381', '46381'],
    ]
    for (const [i, src] of [await source(spec), await withProps(PROPS.replace('</op:Properties>', `${OWN}</op:Properties>`), spec)].entries()) {
      const c = await open(src)
      await type(c, wants.map(([f]) => `=${f}`), i ? 'en-US' : 'en-GB')
      const got = await values(c, wants.length)
      expect(wants.map(([f], r) => [f, got[r]])).toEqual(wants.map((w) => [w[0], w[i + 1]]))
      c.destroy()
    }
    // each of them is computed already: the first formula typed does not turn it around
    const scale = '<conditionalFormatting sqref="A1:A4"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="formula" val="DATEVALUE(&quot;01/12/2026&quot;)"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FFFF0000"/></colorScale></cfRule></conditionalFormatting>'
    const newer = '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="2" id="{00000000-0000-0000-0000-000000000001}"><xm:f>$A1&gt;=DATEVALUE("01/12/2026")</xm:f><x14:dxf/></x14:cfRule><xm:sqref>A1:A4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>'
    const with1 = (tail: string) => ({ sheets: [{ name: 'S', rows: rows(DATA), tail }], styles })
    for (const more of [with1(cf), with1(scale), with1(newer), with1(list), { names }, { names: '<definedName name="GIVEN">IF(TRUE,"05/12/2026","")</definedName>' }]) {
      const a = await open(await source(more))
      await type(a, ['=DAY("05/12/2026")'], 'en-GB')
      expect(await value(a, 0)).toBe('12')
      a.destroy()
    }
  })

  test('a file that does not use it is saved as before: no part, no relationship, its properties byte for byte', async () => {
    for (const src of [await source(), await withProps(), await withProps('<Properties')]) {
      const before = await parts(src)
      const a = await open(src)
      await type(a, ['=SUM(B1:B4)', FORMULAS[0]], 'en-US')
      const after = await parts(await a.call('save'))
      expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort())
      for (const p of ['_rels/.rels', '[Content_Types].xml', PART]) expect([p, after[p]]).toEqual([p, before[p]])
      a.destroy()
    }
  })
})

describe('in a room', () => {
  type Copy = { client: DocumentClient; collab: Collab; transport: MemoryTransport }
  const join = async (hub: CollabHub, name: string, src: Blob, base = 0): Promise<Copy> => {
    const client = await open(src)
    const transport = new MemoryTransport(hub, () => 1)
    const collab = startCollab(client, { transport, room: 'r', user: { name }, base })
    for (let i = 0; i < 300 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 5))
    return { client, collab, transport }
  }
  const settle = async (copies: Copy[]) => {
    for (let i = 0; i < 600; i++) {
      await new Promise((r) => setTimeout(r, 5))
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  /** every copy, one that joins now, a server's and one that joins from its snapshot hold the same; what the first shows */
  const alike = async (hub: CollabHub, src: Blob, copies: Copy[], n: number) => {
    await settle(copies)
    const late = await join(hub, 'late', src)
    const server = await open(src)
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('r')!.log })))
    const file = await server.call('save')
    expect(hub.snapshot('r', snap)).toBe(true)
    const joined = await join(hub, 'joined', file, snap.seq)
    await settle([...copies, late, joined])
    const all = [...copies.map((c) => c.client), late.client, server, joined.client]
    const state = await Promise.all(all.map(async (c) => [await c.direct('collab.digest'), await values(c, n), !!(await customOf(c))]))
    for (const s of state) expect(s).toEqual(state[0])
    // the server's file, opened alone and computed again
    const alone = await open(file)
    await alone.call('xlsx.set', 0, [{ r: 0, c: 1, input: '100' }])
    expect(await values(alone, n)).toEqual(state[0][1] as string[])
    for (const c of [late, joined]) (c.collab.close(), c.client.destroy())
    for (const c of [server, alone]) c.destroy()
    return state[0][1] as string[]
  }
  const room = async (src: Blob) => {
    const hub = new CollabHub()
    return { hub, a: await join(hub, 'a', src), b: await join(hub, 'b', src) }
  }
  const close = (...copies: Copy[]) => copies.forEach((c) => (c.collab.close(), c.client.destroy()))

  test('the one who types first says it, for the other locale too', async () => {
    const src = await source()
    for (const [first, second, want] of [['en-GB', 'en-US', DAY], ['en-US', 'en-GB', MONTH]] as const) {
      const { hub, a, b } = await room(src)
      await type(a.client, [FORMULAS[0], FORMULAS[1]], first)
      await settle([a, b])
      await type(b.client, [FORMULAS[2], FORMULAS[3]], second, 2)
      expect(await alike(hub, src, [a, b], 4)).toEqual([...want])
      close(a, b)
    }
  }, 60_000)

  test('typed on both sides at once in cells apart, the one the room takes first says it', async () => {
    const src = await source()
    for (const gbFirst of [true, false]) {
      const { hub, a, b } = await room(src)
      const [first, second] = gbFirst ? [a, b] : [b, a]
      // (the second is out of reach while it types: it has computed its own by its own order)
      second.transport.drop()
      await type(b.client, [FORMULAS[0], FORMULAS[1]], 'en-US', 2)
      const other = type(a.client, [FORMULAS[0], FORMULAS[1]], 'en-GB')
      await other
      expect([await values(a.client, 2), await values(b.client, 2, 2)]).toEqual([DAY.slice(0, 2), MONTH.slice(0, 2)])
      await settle([first])
      second.transport.connect()
      const want = (gbFirst ? DAY : MONTH).slice(0, 2)
      expect(await alike(hub, src, [a, b], 4)).toEqual([...want, ...want])
      close(a, b)
    }
  }, 60_000)

  test('the last formula of the other order taken away at the same moment, by any edit', async () => {
    const src = await source({}, [{ f: 'DAY("05/12/2026")', v: 12 }])
    const A5 = { r0: 4, c0: 0, r1: 4, c1: 0 }
    for (const gone of [
      (c: DocumentClient) => c.call('xlsx.set', 0, [{ r: 4, c: 0, input: '' }]),
      (c: DocumentClient) => c.call('xlsx.sheetOp', 0, { op: 'clear', range: A5 }),
      (c: DocumentClient) => c.call('xlsx.replace', 0, '05/12/2026', '2026-12-05', { formulas: true }, { r: 4, c: 0 }),
      (c: DocumentClient) => c.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 4, n: 1 }),
    ])
      for (const goneFirst of [true, false]) {
        const { hub, a, b } = await room(src)
        const [first, second] = goneFirst ? [b, a] : [a, b]
        second.transport.drop()
        const edits = [gone(b.client), type(a.client, FORMULAS, 'en-GB')]
        await edits[goneFirst ? 0 : 1]
        await settle([first])
        second.transport.connect()
        await Promise.all(edits)
        expect(await alike(hub, src, [a, b], 4)).toEqual(goneFirst ? DAY : MONTH)
        close(a, b)
      }
  }, 90_000)

  test('an Undo made out of reach, of a formula taken away under the other order', async () => {
    const src = await source()
    const { hub, a, b } = await room(src)
    const F = '=DAY("05/12/2026")'
    for (const [c, r, locale] of [[a, 0, 'en-GB'], [b, 1, 'en-US']] as const)
      for (const f of [F, '']) {
        await type(c.client, [f], locale, r)
        await settle([a, b])
      }
    await a.client.call('xlsx.undo')
    await settle([a, b])
    a.transport.drop()
    const undo = a.client.call('xlsx.undo')
    await type(b.client, [F], 'en-US', 2)
    await settle([b])
    a.transport.connect()
    await undo
    expect((await alike(hub, src, [a, b], 3))[2]).toBe('12')
    close(a, b)
  }, 60_000)

  test('another copy goes by what the operation says, and by nothing it does not know', async () => {
    const F = '=DAY("05/12/2026")'
    const apply = async (c: DocumentClient, r: number, more: object, op: object = {}) =>
      (c.direct as (...a: unknown[]) => Promise<unknown>)('collab.xlsx.apply', { t: 'set', id: `x${r}`, sheet: 'xl/worksheets/sheet1.xml', cells: [{ r, c: 3, input: F, ...more }], ...op }, 'remote')
    for (const [more, op, want] of [
      [{ read: ['f', 'day'] }, {}, '5'], [{ read: ['f', 'month'] }, {}, '12'], [{ read: ['f', 'constructor'] }, {}, '12'], [{ read: ['f', 5] }, {}, '12'], [{ read: ['f'] }, { locale: 'en-GB' }, '12'], [{}, { locale: 'en-GB' }, '12'],
    ] as [object, object, string][]) {
      const c = await open(await source())
      await apply(c, 0, more, op)
      expect([more, await value(c, 0)]).toEqual([more, want])
      c.destroy()
    }
    // the order is part of what the copies compare, also with no formula left
    const [gb, us] = [await open(await source()), await open(await source())]
    for (const [c, locale] of [[gb, 'en-GB'], [us, 'en-US']] as const) for (const f of [F, '']) await type(c, [f], locale)
    expect(await gb.direct('collab.digest')).not.toBe(await us.direct('collab.digest'))
    // a reading that is none of ours leaves it as it is, and the next one turns it back
    await apply(gb, 1, { read: ['f', 'constructor'] })
    expect(await value(gb, 1)).toBe('5')
    await type(gb, [''], 'en-GB', 1)
    await apply(gb, 0, { read: ['f', 'month'] })
    await apply(us, 0, { read: ['f', 'month'] })
    expect(await gb.direct('collab.digest')).toBe(await us.direct('collab.digest'))
    for (const c of [gb, us]) c.destroy()
  })

  test('Undo and Redo, by the one who typed it, in every copy', async () => {
    const src = await source({}, [{ f: 'DAY("05/12/2026")', v: 12 }])
    const { hub, a, b } = await room(src)
    const undo = async (n: number, what: 'xlsx.undo' | 'xlsx.redo' = 'xlsx.undo') => {
      for (let i = 0; i < n; i++) await a.client.call(what)
      await settle([a, b])
    }
    await a.client.call('xlsx.set', 0, [{ r: 4, c: 0, input: '' }])
    await type(a.client, FORMULAS, 'en-GB')
    expect(await alike(hub, src, [a, b], 4)).toEqual(DAY)
    await undo(2)
    // (the file's own formula is back, and read as it was)
    await b.client.call('xlsx.set', 0, [{ r: 5, c: 3, input: '=A5+0' }])
    await settle([a, b])
    expect([await value(a.client, 5), await value(b.client, 5)]).toEqual(['12', '12'])
    expect((await alike(hub, src, [a, b], 6))[5]).toBe('12')
    await undo(2, 'xlsx.redo')
    expect((await alike(hub, src, [a, b], 6)).slice(0, 4)).toEqual(DAY)
    // others are read by it since: it stays when the first is taken back
    // (on another sheet, in the cell of the same place)
    await type(b.client, [FORMULAS[2]], 'en-US', 0, 1)
    await settle([a, b])
    await undo(1)
    await alike(hub, src, [a, b], 8)
    for (const c of [a, b]) expect([await value(c.client, 0), await value(c.client, 0, 3, 1), !!(await customOf(c.client))]).toEqual([undefined, '2026-12-05', true])
    close(a, b)
  }, 60_000)
})
