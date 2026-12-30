/**
 * What a saved workbook keeps of the file it was read from. The editor patches what it changes and carries the rest
 * through; where it writes XML from its model, the model carries what it does not understand as the file had it:
 * the x14 extensions (validations, conditional formats, sparklines), what a cell holds besides its value (rich value
 * metadata, runs, data tables), the references of parts other than the sheet, the note shapes, the panes of a view,
 * and the line breaks of attribute values.
 */
import { describe, expect, test } from 'bun:test'
import { at, book, openBook, rows } from './xlsx-builder'
import { escAttr, getAttr, parseRaw, rootEl, setAttr } from '../src/core/raw'
import { attrValue } from '../src/core/xml'
import { carryCut, cutAfter, cutEdited, pasteCut, pendingCut } from '../src/core/xlsx/clip'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const SHEET1 = 'xl/worksheets/sheet1.xml'
const SHEET2 = 'xl/worksheets/sheet2.xml'

const sheetOp = (o: Awaited<ReturnType<typeof openBook>>, sheet: number, op: any) => o.engine.call('xlsx.sheetOp', [sheet, op])
const bookOp = (o: Awaited<ReturnType<typeof openBook>>, op: any) => o.engine.call('xlsx.bookOp', [op])

describe('x14 extensions follow the sheet', () => {
  const x14dv = (f: string, sq: string) =>
    `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>${f}</xm:f></x14:formula1><xm:sqref>${sq}</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`

  test('renaming the sheet a list reads keeps <xm:f> inside <x14:formula1>', async () => {
    const o = await openBook(
      await book({ sheets: [{ name: 'Data', rows: rows([[1], [2], [3]]) }, { name: 'S2', rows: rows([[1]]), tail: x14dv('Data!$A$1:$A$3', 'D1') }] }),
    )
    await o.load(1)
    await bookOp(o, { op: 'rename', index: 0, name: 'Renamed' })
    const xml = await (await o.save()).text(SHEET2)
    expect(xml).toContain('<x14:formula1><xm:f>Renamed!$A$1:$A$3</xm:f></x14:formula1>')
    expect(xml).toContain('<xm:sqref>D1</xm:sqref>')
  })

  test('inserting rows moves the ranges (<xm:sqref>) and the formulas (<xm:f>) of x14 validations, conditional formats and sparklines', async () => {
    const tail =
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" priority="2" id="{1}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="formula"><xm:f>Sheet1!$A$10</xm:f></x14:cfvo></x14:dataBar></x14:cfRule><xm:sqref>A10:A12</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>` +
      `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Sheet1!A10:A12</xm:f><xm:sqref>B10</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>` +
      `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Sheet1!$A$10:$A$12</xm:f></x14:formula1><xm:sqref>D10</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`
    const o = await openBook(await book({ sheets: [{ name: 'Sheet1', rows: rows([[1]]) + '<row r="10"><c r="A10"><v>1</v></c></row>', tail }] }))
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 2 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('<xm:sqref>A12:A14</xm:sqref>')
    expect(xml).toContain('<xm:f>Sheet1!$A$12</xm:f>')
    expect(xml).toContain('<xm:f>Sheet1!A12:A14</xm:f>')
    expect(xml).toContain('<xm:sqref>B12</xm:sqref>')
    expect(xml).toContain('<x14:formula1><xm:f>Sheet1!$A$12:$A$14</xm:f></x14:formula1>')
    expect(xml).toContain('<xm:sqref>D12</xm:sqref>')
    expect(xml).not.toContain('<xm:sqref>A10:A12</xm:sqref>')
  })

  test('deleting the rows an x14 validation applies to takes it away, with its list and the count', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'Sheet1', rows: rows([[1], [2], [3]]), tail: x14dv('$A$1:$A$3', 'D2') }] }))
    await sheetOp(o, 0, { op: 'deleteRows', at: 1, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).not.toContain('x14:dataValidation')
    expect(xml).not.toContain('<xm:sqref>')
    expect(xml).toContain('</worksheet>')
  })
})

describe('what a cell holds besides its value survives rows written again', () => {
  const cells =
    '<row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t>Bold</t></r><r><t xml:space="preserve"> plain</t></r></is></c><c r="B1" vm="1" t="e"><v>#VALUE!</v></c><c r="C1"><f t="dataTable" ref="C1:C1" dt2D="0" dtr="0" r1="B3"/><v>3</v></c></row>' +
    '<row r="2"><c r="A2"><f ca="1">B3*2</f><v>2</v></c><c r="B2"><v>0.1</v></c></row>' +
    '<row r="3"><c r="A3" t="inlineStr"><is><t>lead</t><phoneticPr fontId="1"/></is></c><c r="B3"><v>1</v></c></row>'
  const open = async () => openBook(await book({ sheets: [{ name: 'S', rows: cells }] }))

  test('an inserted row keeps vm, the runs of inline text, a data table, ca and the phonetic guides', async () => {
    const o = await open()
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('vm="1"')
    expect(xml).toContain('<is><r><rPr><b/></rPr><t>Bold</t></r><r><t xml:space="preserve"> plain</t></r></is>')
    // (the table's input cell B3 moved to B4 with the row)
    expect(xml).toMatch(/<f t="dataTable" ref="C2:C2" dt2D="0" dtr="0" r1="B4"\/><v>3<\/v>/)
    expect(xml).toMatch(/<f ca="1">B4\*2<\/f>/)
    expect(xml).toContain('<is><t>lead</t><phoneticPr fontId="1"/></is>')
  })

  test('a cell the user gave another value keeps no rich value, runs or data table; the others keep theirs', async () => {
    const o = await open()
    await o.set(0, 'B1', '7')
    await o.set(0, 'A1', 'typed')
    await o.set(0, 'C1', '8')
    const xml = await (await o.save()).text(SHEET1)
    const cell = (ref: string) => new RegExp(`<c r="${ref}"[^>]*>.*?</c>`).exec(xml)![0]
    expect(cell('B1')).not.toContain('vm=')
    expect(cell('A1')).not.toContain('<r>')
    expect(cell('A1')).toContain('typed')
    expect(cell('C1')).not.toContain('dataTable')
    expect(cell('C1')).toContain('<v>8</v>')
    // not edited: still as the file had them
    expect(cell('A3')).toContain('<phoneticPr fontId="1"/>')
    expect(cell('A2')).toContain('ca="1"')
  })

  test('a formula cell computed to another value drops vm, and keeps ca', async () => {
    const o = await openBook(
      await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c><c r="B1" vm="2"><f ca="1">A1+1</f><v>2</v></c></row>' }] }),
    )
    await o.set(0, 'A1', '5')
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    const b = /<c r="B2"[^>]*>.*?<\/c>/.exec(xml)![0]
    expect(b).toContain('<f ca="1">A2+1</f>')
    expect(b).toContain('<v>6</v>')
    expect(b).not.toContain('vm=')
  })

  test('inserting a column moves the extras with their cells', async () => {
    const o = await open()
    await sheetOp(o, 0, { op: 'insertCols', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toMatch(/<c r="C1"[^>]*vm="1"/)
    expect(xml).toMatch(/<f t="dataTable" ref="D1:D1" dt2D="0" dtr="0" r1="C3"\/>/)
  })
})

describe('what other parts and sheets reference follows the cells', () => {
  const PIVOT_CACHE = (sheet: string, ref: string) =>
    `<pivotCacheDefinition xmlns="${MAIN}"><cacheSource type="worksheet"><worksheetSource ref="${ref}" sheet="${sheet}"/></cacheSource></pivotCacheDefinition>`
  const PIVOT_TABLE = `<pivotTableDefinition xmlns="${MAIN}" name="PT"><location ref="E3:G9" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/></pivotTableDefinition>`
  const PT_TYPES = '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>'
  const sheetRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`

  test('inserting rows moves the pivot table and the range its cache reads, and a rename names the sheet', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'Data', rows: rows([[1, 2, 3]]) }],
        types: PT_TYPES,
        parts: {
          'xl/pivotCache/pivotCacheDefinition1.xml': PIVOT_CACHE('Data', 'A1:C10'),
          'xl/pivotTables/pivotTable1.xml': PIVOT_TABLE,
          'xl/worksheets/_rels/sheet1.xml.rels': sheetRels,
        },
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 2 })
    let saved = await o.save()
    expect(await saved.text('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('ref="A3:C12"')
    expect(await saved.text('xl/pivotTables/pivotTable1.xml')).toContain('<location ref="E5:G11"')
    await bookOp(o, { op: 'rename', index: 0, name: 'Numbers' })
    saved = await o.save()
    expect(await saved.text('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('sheet="Numbers"')
  })

  test('the formula of a conditional format and the location of a link on ANOTHER sheet follow rows inserted in the sheet they name', async () => {
    const o = await openBook(
      await book({
        sheets: [
          { name: 'Sheet1', rows: '<row r="10"><c r="A10"><v>1</v></c></row>' },
          {
            name: 'S2',
            rows: rows([[1]]),
            tail:
              '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Sheet1!$A$10=1</formula></cfRule></conditionalFormatting>' +
              '<hyperlinks><hyperlink ref="B1" location="Sheet1!A10" display="go"/></hyperlinks>',
          },
        ],
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 2 })
    const xml = await (await o.save()).text(SHEET2)
    expect(xml).toContain('<formula>Sheet1!$A$12=1</formula>')
    expect(xml).toContain('location="Sheet1!A12"')
    // its own cells did not move
    expect(xml).toContain('sqref="A1"')
  })

  test('undoing the insert puts them back', async () => {
    const o = await openBook(
      await book({
        sheets: [
          { name: 'Sheet1', rows: '<row r="10"><c r="A10"><v>1</v></c></row>' },
          { name: 'S2', rows: rows([[1]]), tail: '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Sheet1!$A$10=1</formula></cfRule></conditionalFormatting>' },
        ],
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 2 })
    await o.engine.call('xlsx.undo', [])
    const xml = await (await o.save()).text(SHEET2)
    expect(xml).toContain('<formula>Sheet1!$A$10=1</formula>')
  })

  test('a conditional format value that is a formula follows the rows', async () => {
    const o = await openBook(
      await book({
        sheets: [
          {
            name: 'Sheet1',
            rows: rows([[1]]),
            tail: '<conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="formula" val="$B$5"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>',
          },
        ],
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('<cfvo type="formula" val="$B$6"/>')
    expect(xml).toContain('sqref="A2"')
  })

  test('the cells a form control of the sheet is linked to follow the rows', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'S', rows: rows([[1]]) }],
        parts: {
          'xl/ctrlProps/ctrlProp1.xml': `<formControlPr xmlns="${MAIN}" objectType="Drop" fmlaLink="$B$2" fmlaRange="$A$1:$A$3"/>`,
          'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/></Relationships>`,
        },
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    expect(await (await o.save()).text('xl/ctrlProps/ctrlProp1.xml')).toContain('fmlaLink="$B$3" fmlaRange="$A$2:$A$4"')
  })
})

describe('the note shapes of sheets and notes nobody changed', () => {
  const types = '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/><Override PartName="/xl/comments2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>'
  const relsFor = (n: number) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing${n}.vml"/><Relationship Id="rId2" Type="${REL}/comments" Target="../comments${n}.xml"/></Relationships>`
  const comments = (text: string) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="${MAIN}"><authors><author>Ann</author></authors><commentList><comment ref="B2" authorId="0" shapeId="0"><text><t>Ann:\n${text}</t></text></comment><comment ref="A3" authorId="0" shapeId="0"><text><t>Ann:\nsecond</t></text></comment></commentList></comments>`
  const HEAD = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/>`
  // a note box the user made big and set to show all the time
  const shape = (id: number, r: number, c: number, show: boolean) =>
    `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;width:300pt;height:150pt;z-index:1;visibility:${show ? 'visible' : 'hidden'}" fillcolor="#ffffe1"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:Anchor>${c + 1}, 15, ${r}, 2, ${c + 6}, 15, ${r + 8}, 16</x:Anchor>${show ? '<x:Visible/>' : ''}<x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`
  const make = () =>
    book({
      sheets: [
        { name: 'A', rows: rows([['a', 'b'], ['c', 'd'], ['e', 'f']]), tail: '<legacyDrawing r:id="rId1"/>' },
        { name: 'B', rows: rows([['a', 'b'], ['c', 'd'], ['e', 'f']]), tail: '<legacyDrawing r:id="rId1"/>' },
      ],
      types,
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': relsFor(1),
        'xl/worksheets/_rels/sheet2.xml.rels': relsFor(2),
        'xl/comments1.xml': comments('one'),
        'xl/comments2.xml': comments('two'),
        'xl/drawings/vmlDrawing1.vml': HEAD + shape(1025, 1, 1, true) + shape(1026, 2, 0, false) + '</xml>',
        'xl/drawings/vmlDrawing2.vml': HEAD + shape(2049, 1, 1, true) + shape(2050, 2, 0, false) + '</xml>',
      },
    })

  test('a sheet whose notes did not change keeps its VML as it was, when another sheet is edited', async () => {
    const o = await openBook(await make())
    const list = (await o.engine.call('comments.list', [])) as any[]
    const note = list.find((c) => c.text === 'two' && c.at.sheet.endsWith('sheet2.xml'))
    await o.engine.call('comments.set', [note.id, { ...note, text: 'changed' }])
    const saved = await o.save()
    const a = await saved.text('xl/drawings/vmlDrawing1.vml')
    expect(a).toContain('width:300pt;height:150pt')
    expect(a).toContain('visibility:visible')
    expect(a).toContain('<x:Anchor>2, 15, 1, 2, 7, 15, 9, 16</x:Anchor>')
    expect(await saved.text('xl/comments1.xml')).toContain('<author>Ann</author>')
  })

  test('in a sheet that changed, the notes that did not keep their own shape; a note that moved takes its box along', async () => {
    const o = await openBook(await make())
    const list = (await o.engine.call('comments.list', [])) as any[]
    const note = list.find((c) => c.text === 'two' && c.at.sheet.endsWith('sheet2.xml'))
    await o.engine.call('comments.set', [note.id, { ...note, text: 'changed' }])
    await sheetOp(o, 1, { op: 'insertRows', at: 0, n: 1 })
    const saved = await o.save()
    const b = await saved.text('xl/drawings/vmlDrawing2.vml')
    // B2 -> B3 (shown, big), A3 -> A4 (hidden, big)
    expect(b).toContain('<x:Row>2</x:Row><x:Column>1</x:Column>')
    expect(b).toContain('<x:Anchor>2, 15, 2, 2, 7, 15, 10, 16</x:Anchor>')
    expect(b.match(/width:300pt;height:150pt/g)?.length).toBe(2)
    expect(b.match(/visibility:visible/g)?.length).toBe(1)
    // the numbers of the shapes the file had are kept: no two shapes share one
    const ids = [...b.matchAll(/id="(_x0000_s\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(ids.length)
  })
})

describe('the view of a sheet when only part of it changed', () => {
  const view = (inner: string) => `<sheetViews><sheetView workbookViewId="0">${inner}</sheetView></sheetViews>`

  test('a split pane that is not frozen stays when gridlines are turned off', async () => {
    const split = '<pane xSplit="2400" ySplit="1800" topLeftCell="C5" activePane="bottomRight" state="split"/><selection pane="topRight" activeCell="C1" sqref="C1"/><selection pane="bottomRight" activeCell="C5" sqref="C5"/>'
    const o = await openBook(await book({ sheets: [{ name: 'S', head: view(split), rows: rows([[1, 2], [3, 4]]) }] }))
    await sheetOp(o, 0, { op: 'gridlines', show: false })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('showGridLines="0"')
    expect(xml).toContain('<pane xSplit="2400" ySplit="1800" topLeftCell="C5" activePane="bottomRight" state="split"/>')
    expect(xml).toContain('<selection pane="topRight" activeCell="C1" sqref="C1"/>')
  })

  test('freezing replaces what was frozen, and keeps the selection that names no pane', async () => {
    const frozen = '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection activeCell="B3" sqref="B3"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/>'
    const o = await openBook(await book({ sheets: [{ name: 'S', head: view(frozen), rows: rows([[1, 2], [3, 4]]) }] }))
    await sheetOp(o, 0, { op: 'freeze', rows: 2, cols: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>')
    expect(xml).not.toContain('<pane ySplit="1"')
    expect(xml).toContain('<selection activeCell="B3" sqref="B3"/>')
    expect(xml).not.toContain('pane="bottomLeft"')
  })

  test('a frozen pane that did not change is not touched by an edit of the grid lines', async () => {
    const frozen = '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/>'
    const o = await openBook(await book({ sheets: [{ name: 'S', head: view(frozen), rows: rows([[1, 2], [3, 4]]) }] }))
    await sheetOp(o, 0, { op: 'gridlines', show: false })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('<selection pane="bottomLeft" activeCell="A5" sqref="A5"/>')
  })
})

describe('line breaks in attribute values', () => {
  test('escAttr writes tab, line feed and carriage return as character references', () => {
    expect(escAttr('a\tb\nc\rd"<&')).toBe('a&#9;b&#10;c&#13;d&quot;&lt;&amp;')
  })

  test('read as XML reads them: written as themselves they are spaces, as references they are kept; a value read and written again means the same', () => {
    const raw = 'a\tb\r\nc\nd&#10;e&#9;f'
    expect(attrValue(raw)).toBe('a b c d\ne\tf')
    const n = rootEl(parseRaw(`<x v="${raw}"/>`))!
    expect(getAttr(n, 'v')).toBe('a b c d\ne\tf')
    setAttr(n, 'v', getAttr(n, 'v'))
    expect(attrValue(/v="([^"]*)"/.exec(n.a)![1])).toBe('a b c d\ne\tf')
  })

  test('a filter value with a line break is written once as a reference, and reads back with its break', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['h'], ['a\nb'], ['c']]), tail: '<autoFilter ref="A1:A3"/>' }] }))
    await sheetOp(o, 0, { op: 'filter', range: { r0: 0, c0: 0, r1: 2, c1: 0 } })
    await sheetOp(o, 0, { op: 'filterBy', col: 0, shown: ['a\nb'] })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).not.toContain('&amp;#')
    expect(xml).toContain('<filter val="a&#10;b"/>')
  })
})

describe('a move, a sort and a deleted sheet are followed like rows inserted', () => {
  const ALL_CFVO = ['num', 'percent', 'percentile', 'formula', 'min', 'max']
  const CF = (sqref: string, formula: string) => `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="1"><formula>${formula}</formula></cfRule></conditionalFormatting>`
  const DV = (sqref: string, f = '"1,2"') => `<dataValidations count="1"><dataValidation type="list" sqref="${sqref}"><formula1>${f}</formula1></dataValidation></dataValidations>`
  const LINKS = (inner: string) => `<hyperlinks>${inner}</hyperlinks>`
  const CHART = '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>Data!$A$1:$A$2</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>'
  const NAMES = '<definedName name="Vals">Data!$A$1:$A$2</definedName>'
  const chart = { 'xl/charts/chart1.xml': CHART }
  const call = (o: Awaited<ReturnType<typeof openBook>>, method: string, args: unknown[]) => o.engine.call(method as never, args as never) as Promise<any>
  const range = (ref: string) => {
    const [a, b = a] = ref.split(':').map(at)
    return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
  }
  /** cut `ref` of `sheet` and paste it at `to` of `onto`, as the view does */
  const cut = async (o: Awaited<ReturnType<typeof openBook>>, sheet: number, ref: string, to: string, onto = sheet) => {
    const src = range(ref)
    const clip = await call(o, 'xlsx.copy', [sheet, src])
    await sheetOp(o, sheet, { op: 'clear', range: src, hidden: true })
    const t = at(to)
    await sheetOp(o, onto, { op: 'paste', range: { r0: t.r, c0: t.c, r1: t.r + src.r1 - src.r0, c1: t.c + src.c1 - src.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: src.r0, c0: src.c0 }, moved: true })
  }
  /** the saved file opened again: what it says of a sheet, and that the app reads it */
  const reopened = async (o: Awaited<ReturnType<typeof openBook>>) => {
    const saved = await o.save()
    const again = await openBook(saved.blob)
    return { saved, again }
  }

  const SPARK = (f: string, at: string) => `<x14:sparkline><xm:f>${f}</xm:f><xm:sqref>${at}</xm:sqref></x14:sparkline>`
  // one of the cells that will be cut, one of cells that stay
  const SPARKS = `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines>${SPARK('Data!A1:A2', 'B1')}${SPARK('Data!A3:B3', 'B2')}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`
  const moving = () =>
    book({
      sheets: [
        {
          name: 'Data',
          rows: rows([[1], [2], [{ f: 'SUM(Vals)', v: 3 }]]),
          tail: CF('A1:A2', 'A1&gt;0') + DV('A1:A2') + LINKS('<hyperlink ref="A1" location="Data!A2"/>') + SPARKS,
        },
        { name: 'Other', rows: rows([[{ f: 'Data!A1+1', v: 2 }]]), tail: CF('A1', 'Data!$A$2&gt;0') + LINKS('<hyperlink ref="A1" location="Data!A1"/>') },
      ],
      names: NAMES,
      parts: chart,
    })

  test('a range cut and pasted takes its name, formats, validation, links and chart series with it (#244)', async () => {
    const o = await openBook(await moving())
    await o.load(1)
    await cut(o, 0, 'A1:A2', 'D1')
    const { saved, again } = await reopened(o)
    const sheet = await saved.text(SHEET1)
    expect(await saved.text('xl/workbook.xml')).toContain('<definedName name="Vals">Data!$D$1:$D$2</definedName>')
    expect(sheet).toContain('<conditionalFormatting sqref="D1:D2">')
    expect(sheet).toContain('<formula>D1&gt;0</formula>')
    expect(sheet).toContain('sqref="D1:D2"><formula1>')
    expect(sheet).toContain('<hyperlink ref="D1" location="Data!D2"/>')
    expect(await saved.text('xl/charts/chart1.xml')).toContain('<c:f>Data!$D$1:$D$2</c:f>')
    // a series of a sparkline names its sheet, moved or not
    expect(sheet).toContain(SPARK('Data!D1:D2', 'B1') + SPARK('Data!A3:B3', 'B2'))
    const other = await saved.text(SHEET2)
    expect(other).toContain('<formula>Data!$D$2&gt;0</formula>')
    expect(other).toContain('location="Data!D1"')
    expect(sheet).toContain('<f>SUM(Vals)</f><v>3</v>')
    expect(await again.shown(0, 2, 0)).toBe('3')
    expect(((await call(again, 'xlsx.cell', [0, 0, 3])) as { links: any[] }).links[0].location).toBe('Data!D2')

    // taken back: all of it, and made again
    await call(o, 'xlsx.undo', [])
    await call(o, 'xlsx.undo', [])
    let back = await o.save()
    expect(await back.text('xl/workbook.xml')).toContain('Data!$A$1:$A$2')
    expect(await back.text(SHEET1)).toContain(CF('A1:A2', 'A1&gt;0'))
    expect(await back.text(SHEET1)).toContain('sqref="A1:A2"><formula1>')
    expect(await back.text(SHEET1)).toContain('<hyperlink ref="A1" location="Data!A2"/>')
    expect(await back.text('xl/charts/chart1.xml')).toContain('<c:f>Data!$A$1:$A$2</c:f>')
    expect(await back.text(SHEET2)).toContain('location="Data!A1"')
    expect(await o.shown(0, 2, 0)).toBe('3')
    await call(o, 'xlsx.redo', [])
    await call(o, 'xlsx.redo', [])
    back = await o.save()
    expect(await back.text(SHEET1)).toContain('<conditionalFormatting sqref="D1:D2">')
    expect(await back.text('xl/workbook.xml')).toContain('Data!$D$1:$D$2')
    expect(await o.shown(0, 2, 0)).toBe('3')
  })

  test('cells cut out of a longer range take their part of a format and a validation; a name over more than them stays', async () => {
    const o = await openBook(
      await book({
        sheets: [
          {
            name: 'Data',
            rows: rows([[1], [2], [3], [4]]),
            tail:
              '<conditionalFormatting sqref="A1:A4"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>' +
              CF('A1:A4', 'A1&gt;$E$1') +
              DV('A1:A4') +
              LINKS('<hyperlink ref="A1:A4" location="Data!A1:A4"/>'),
          },
        ],
        names: NAMES,
      }),
    )
    await cut(o, 0, 'A3:A4', 'C3')
    const { saved } = await reopened(o)
    const sheet = await saved.text(SHEET1)
    // one rule over both pieces: a scale stays one scale
    expect(sheet).toContain('<conditionalFormatting sqref="A1:A2 C3:C4"><cfRule type="colorScale"')
    expect(sheet).toContain('<conditionalFormatting sqref="A1:A2 C3:C4"><cfRule type="expression" priority="1"><formula>A1&gt;$E$1</formula>')
    expect(sheet).toMatch(/<dataValidation [^>]*sqref="A1:A2 C3:C4"/)
    // (the links of the cells cut travel with them, an element for each cell)
    expect(sheet).toContain('<hyperlink ref="A1" location="Data!A1:A4"/><hyperlink ref="A2" location="Data!A1:A4"/><hyperlink ref="C3" location="Data!A1:A4"/><hyperlink ref="C4" location="Data!A1:A4"/>')
    expect(await saved.text('xl/workbook.xml')).toContain('Data!$A$1:$A$2')
  })

  test('what was on the cells pasted over is gone with them, a note too; the note of a cell cut goes with it', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: rows([[1, 'x'], [2, 'y']]), tail: CF('B1:B2', 'B1=1') + DV('B1') + LINKS('<hyperlink ref="B2" location="Data!A1"/>') }] }))
    const note = (id: string, r: number, c: number, text: string) => call(o, 'comments.set', [id, { id, author: { name: 'Ann' }, time: '', text, at: { sheet: SHEET1, r, c } }])
    await note('{11111111-1111-1111-1111-111111111111}', 0, 0, 'Check me')
    await note('{22222222-2222-2222-2222-222222222222}', 1, 1, 'overwritten')
    await cut(o, 0, 'A1:A2', 'B1')
    const { saved, again } = await reopened(o)
    const sheet = await saved.text(SHEET1)
    expect(sheet).not.toContain('conditionalFormatting')
    expect(sheet).not.toContain('dataValidation')
    expect(sheet).not.toContain('hyperlink')
    const list = (await call(again, 'comments.list', [])) as any[]
    expect(list.map((c) => [c.text, c.at.r, c.at.c])).toEqual([['Check me', 0, 1]])
    await call(o, 'xlsx.undo', [])
    expect(((await call(o, 'comments.list', [])) as any[]).map((c) => [c.text, c.at.r, c.at.c]).sort()).toEqual([['Check me', 0, 0], ['overwritten', 1, 1]])
    expect(await (await o.save()).text(SHEET1)).toContain('<hyperlink ref="B2" location="Data!A1"/>')
  })

  test('cut to another sheet: names, formats, validation, links and notes go there', async () => {
    const o = await openBook(
      await book({
        sheets: [
          { name: 'Data', rows: rows([[1], [2]]), tail: CF('A1:A2', 'A1&gt;$B$1') + DV('A1:A2') + '<hyperlinks xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><hyperlink ref="A1" r:id="rId9"/></hyperlinks>' },
          { name: 'Other', rows: rows([[9]]) },
        ],
        names: NAMES,
        parts: { 'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>` },
      }),
    )
    await o.load(1)
    await cut(o, 0, 'A1:A2', 'C3', 1)
    const { saved, again } = await reopened(o)
    await again.load(1)
    const [one, two] = [await saved.text(SHEET1), await saved.text(SHEET2)]
    expect(one).not.toContain('conditionalFormatting')
    expect(one).not.toContain('<hyperlink ')
    expect(two).toContain('<conditionalFormatting sqref="C3:C4">')
    expect(two).toContain('<formula>C3&gt;Data!$B$1</formula>')
    expect(two).toMatch(/<dataValidation [^>]*sqref="C3:C4"/)
    expect(two).toContain('<hyperlink ref="C3"')
    expect(await saved.text('xl/workbook.xml')).toContain('Other!$C$3:$C$4')
    expect(((await call(again, 'xlsx.cell', [1, 2, 2])) as { links: any[] }).links).toEqual([{ from: 'file', href: 'https://example.com/' }])
    await call(o, 'xlsx.undo', [])
    await call(o, 'xlsx.undo', [])
    const back = await o.save()
    expect(await back.text(SHEET1)).toContain('<conditionalFormatting sqref="A1:A2">')
    expect(await back.text(SHEET1)).toContain('<hyperlink ref="A1" r:id="rId9"/>')
    expect(await back.text(SHEET2)).not.toContain('hyperlink')
    expect(await back.text(SHEET2)).not.toContain('conditionalFormatting')
  })

  test('a sort takes the links of the rows with them (#244)', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['h'], ['b'], ['a']]), tail: LINKS('<hyperlink ref="A2" location="S!A1"/>') }] }))
    await sheetOp(o, 0, { op: 'sort', range: range('A2:A3'), col: 0 })
    const { saved } = await reopened(o)
    expect(await saved.text(SHEET1)).toContain('<hyperlink ref="A3" location="S!A1"/>')
    expect(((await call(o, 'xlsx.cell', [0, 2, 0])) as { links: any[] }).links).toHaveLength(1)
    await call(o, 'xlsx.undo', [])
    expect(await (await o.save()).text(SHEET1)).toContain('<hyperlink ref="A2" location="S!A1"/>')
    await call(o, 'xlsx.redo', [])
    expect(await (await o.save()).text(SHEET1)).toContain('<hyperlink ref="A3" location="S!A1"/>')
  })

  const scale = (ref: string) =>
    `<conditionalFormatting sqref="A1:A3"><cfRule type="iconSet" priority="1"><iconSet>${ALL_CFVO.map((t) => (t === 'min' || t === 'max' ? `<cfvo type="${t}"/>` : `<cfvo type="${t}" val="${ref}"/>`)).join('')}</iconSet></cfRule></conditionalFormatting>`

  test('a threshold taken from a cell follows it, whatever its type: rows inserted, the sheet renamed (#245)', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1], [2], [3]]), tail: scale('$B$3') }, { name: 'T', rows: rows([[1]]), tail: scale('S!$B$3') }] }))
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    await bookOp(o, { op: 'rename', index: 0, name: 'Numbers' })
    const { saved } = await reopened(o)
    const one = await saved.text(SHEET1)
    expect(one.match(/val="\$B\$4"/g)).toHaveLength(4)
    expect((await saved.text(SHEET2)).match(/val="Numbers!\$B\$4"/g)).toHaveLength(4)
  })

  test('deleting a sheet: charts, formats, thresholds and sparklines that name it read #REF!, links to it go (#246)', async () => {
    const x14 = `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Data!A1:A3</xm:f><xm:sqref>B1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`
    const o = await openBook(
      await book({
        sheets: [
          { name: 'Data', rows: rows([[1], [2], [3]]) },
          { name: 'Dash', rows: rows([[1]]), tail: CF('A1', 'Data!$A$1&gt;0') + scale('Data!$A$1') + LINKS('<hyperlink ref="A1" location="\'Data\'!A1"/><hyperlink ref="A2" location="Dash!A1"/>') + x14 },
        ],
        parts: chart,
      }),
      1,
    )
    await bookOp(o, { op: 'delete', index: 0 })
    const { saved, again } = await reopened(o)
    const xml = await saved.text(SHEET2)
    expect(xml).not.toMatch(/Data!|'Data'/)
    expect(xml).toContain('<formula>#REF!&gt;0</formula>')
    expect(xml.match(/val="#REF!"/g)).toHaveLength(4)
    expect(xml).toContain('<xm:f>#REF!</xm:f><xm:sqref>B1</xm:sqref>')
    expect(xml).toContain('<hyperlinks><hyperlink ref="A2" location="Dash!A1"/></hyperlinks>')
    const c = await saved.text('xl/charts/chart1.xml')
    expect(c).toContain('<c:f>#REF!</c:f>')
    expect(c).toContain('<c:v>1</c:v>')
    expect(((await call(again, 'xlsx.cell', [0, 0, 0])) as { links?: unknown[] }).links).toBeUndefined()
  })

  test('the cost of a move grows with the links and rules there are, not with their product by the cells moved', async () => {
    const time = async (n: number) => {
      const links = Array.from({ length: n }, (_, i) => `<hyperlink ref="A${i + 1}" location="Data!A${i + 1}"/>`).join('')
      const cfs = Array.from({ length: n / 4 }, (_, i) => CF(`A${i + 1}`, `A${i + 1}&gt;0`)).join('')
      const o = await openBook(await book({ sheets: [{ name: 'Data', rows: rows(Array.from({ length: n }, (_, i) => [i])), tail: cfs + LINKS(links) }] }))
      const t = performance.now()
      await cut(o, 0, `A1:A${n}`, 'C1')
      await o.save()
      return performance.now() - t
    }
    await time(500)
    const small = await time(2000)
    const large = await time(8000)
    // four times as much: a product would be sixteen times the time
    expect(large).toBeLessThan(Math.max(small, 20) * 10)
  }, 60_000)

  test("a rule's references are judged over every cell it is on, not the one they are written for", async () => {
    const tail = (ref: string, f: string) => CF(ref, f) + DV(ref, f)
    const grid = rows([[1, 1], [2, 1], [3, 1], [4, 1], [5, 1]])
    // B1:B5 reads A1 … A5: only one of those is cut, so the rule reads where it read
    let o = await openBook(await book({ sheets: [{ name: 'S', rows: grid, tail: tail('B1:B5', 'A1&gt;0') }] }))
    await cut(o, 0, 'A1', 'E1')
    let sheet = await (await o.save()).text(SHEET1)
    expect(sheet).toContain(CF('B1:B5', 'A1&gt;0'))
    expect(sheet).toContain('sqref="B1:B5"><formula1>A1&gt;0</formula1>')
    // $A1 on A1:D5: the cell cut reads itself where it is now, every other one reads what it read
    o = await openBook(await book({ sheets: [{ name: 'S', rows: grid, tail: tail('A1:D5', '$A1&gt;2') }] }))
    await cut(o, 0, 'A1', 'F1')
    sheet = await (await o.save()).text(SHEET1)
    expect(sheet).toContain(CF('B1:D1 A2:D5', '$A1&gt;2') + CF('F1', '$F1&gt;2'))
    expect(sheet).toContain('sqref="B1:D1 A2:D5"><formula1>$A1&gt;2</formula1>')
    expect(sheet).toContain('sqref="F1"><formula1>$F1&gt;2</formula1>')
    // the area with the top-left-most cell is written first, and the formula for its first cell
    o = await openBook(await book({ sheets: [{ name: 'S', rows: grid, tail: CF('A3:A5', '$B$1=1') }] }))
    await cut(o, 0, 'A3', 'A1')
    expect(await (await o.save()).text(SHEET1)).toContain('<conditionalFormatting sqref="A1 A4:A5">')
  })

  test('a rule cut in two does not leave two of one id; one that comes to a sheet where its priority is taken goes after', async () => {
    const id = '{11111111-2222-3333-4444-555555555555}'
    // (the cells cut read the column they read before, the others too: two rules, one for each)
    const x14 = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="1" id="${id}"><xm:f>A1&gt;E1</xm:f></x14:cfRule><xm:sqref>A1:A4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`
    const legacy = `<conditionalFormatting sqref="A1:A4"><cfRule type="expression" priority="2"><formula>A1&gt;E1</formula><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}"><x14:id>${id}</x14:id></ext></extLst></cfRule></conditionalFormatting>`
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1], [2], [3], [4]]), tail: legacy + x14 }] }))
    await cut(o, 0, 'A3:A4', 'C3')
    const sheet = await (await o.save()).text(SHEET1)
    const extension = [...sheet.matchAll(/<x14:cfRule [^>]*id="([^"]+)"/g)].map((m) => m[1])
    const paired = [...sheet.matchAll(/<x14:id>([^<]+)</g)].map((m) => m[1])
    expect(new Set(extension).size).toBe(2)
    expect(extension).toContain(id)
    // each rule is still paired with its own extension
    expect(paired.sort()).toEqual([...extension].sort())

    const two = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]), tail: CF('A1', 'A1&gt;0') }, { name: 'T', rows: rows([[1]]), tail: CF('B1', 'B1&gt;0') }] }))
    await cut(two, 0, 'A1', 'C3', 1)
    expect([...(await (await two.save()).text(SHEET2)).matchAll(/priority="(\d+)"/g)].map((m) => m[1])).toEqual(['1', '2'])
  })

  test('a link cut to another sheet keeps the address it names, however its file declares the relationship', async () => {
    const rels = `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>`
    const sheet = (holder: string, link: string) => `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><hyperlinks${holder}>${link}</hyperlinks></worksheet>`
    const written = [
      sheet('', `<hyperlink xmlns:r="${REL}" ref="A1" r:id="rId1"/>`),
      sheet('', `<hyperlink ref="A1" xmlns:q="${REL}" q:id="rId1"/>`),
      sheet(` xmlns:d="${REL}"`, '<hyperlink ref="A1" d:id="rId1"/>'),
    ]
    for (const xml of written) {
      const o = await openBook(await book({ sheets: [{ name: 'S' }, { name: 'T' }], parts: { [SHEET1]: xml, 'xl/worksheets/_rels/sheet1.xml.rels': rels } }))
      await cut(o, 0, 'A1', 'B2', 1)
      const { saved, again } = await reopened(o)
      expect(await saved.text(SHEET2)).toMatch(new RegExp(`<hyperlink ref="B2" r:id="[^"]+"( xmlns:r="${REL}")?/>`))
      await again.load(1)
      expect(((await call(again, 'xlsx.cell', [1, 1, 1])) as { links: any[] }).links).toEqual([{ from: 'file', href: 'https://example.org/' }])
      await call(o, 'xlsx.undo', [])
      await call(o, 'xlsx.undo', [])
      // (put back where it was declared)
      expect(await (await o.save()).text(SHEET1)).toContain(xml.slice(xml.indexOf('<hyperlinks')).replace('</worksheet>', ''))
    }
  })

  test('a cut not pasted yet follows what moves its cells, and is a plain paste when they are no block any more', async () => {
    const block = { sheet: SHEET1, r0: 2, c0: 0, h: 1, w: 1 }
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['x'], ['keep'], ['cut']]), tail: LINKS('<hyperlink ref="A2" location="S!A1"/><hyperlink ref="A3" location="S!A2"/>') }] }))
    const clip = await call(o, 'xlsx.copy', [0, range('A3')])
    await sheetOp(o, 0, { op: 'clear', range: range('A3'), hidden: true })
    const res = (await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })) as any
    const at = cutAfter(block, res.relocated)!
    expect(at).toEqual({ ...block, r0: 3 })
    // taken back and made again: it goes back and comes again
    expect(cutAfter(at, ((await call(o, 'xlsx.undo', [])) as any).relocated)).toEqual(block)
    expect(cutAfter(block, ((await call(o, 'xlsx.redo', [])) as any).relocated)).toEqual(at)
    // (the cells as the view pastes them: what they name followed the rows with them)
    const cut = carryCut(pendingCut(clip.cells, at.sheet, 'S', 2, 0), res.relocated, () => 'S')
    await sheetOp(o, 0, { op: 'paste', range: range('E1'), cells: pasteCut(cut, at, 'S'), from: { sheet: at.sheet, r0: at.r0, c0: at.c0 }, moved: true })
    // the link of the cell cut went with it; that of the cell above stays where the row put it
    expect(await (await o.save()).text(SHEET1)).toContain('<hyperlink ref="A3" location="S!A2"/><hyperlink ref="E1" location="S!A3"/>')
    // (no block any more)
    const two = { sheet: SHEET1, r0: 2, c0: 0, h: 2, w: 1 }
    expect(cutAfter(two, { kind: 'shift', sheet: SHEET1, axis: 'row', at: 3, n: 1 })).toBeNull()
    expect(cutAfter(two, { kind: 'shift', sheet: SHEET1, axis: 'row', at: 3, n: -1 })).toBeNull()
    expect(cutAfter(two, { kind: 'shift', sheet: SHEET1, axis: 'row', at: 0, n: -2 })).toEqual({ ...two, r0: 0 })
    expect(cutAfter(two, { kind: 'shift', sheet: SHEET1, axis: 'row', at: 4, n: -1 })).toEqual(two)
    expect(cutAfter(two, { kind: 'sort', sheet: SHEET1, range: range('A1:C9') })).toBeNull()
    expect(cutAfter(two, { kind: 'drop', sheet: SHEET1 })).toBeNull()
  })

  /** a cut held as XlsxView holds it: the cells emptied, what is done meanwhile, then the paste. Each step returns the edit's result */
  async function cutPaste(grid: any[][], from: string, to: string, between: any[] = []) {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }, { name: 'T', rows: rows([[0]]) }] }))
    const sheets = [{ path: SHEET1, name: 'S' }, { path: SHEET2, name: 'T' }]
    const clip = await call(o, 'xlsx.copy', [0, range(from)])
    await sheetOp(o, 0, { op: 'clear', range: clip.range, hidden: true })
    let pending = pendingCut(clip.cells, SHEET1, 'S', clip.range.r0, clip.range.c0)
    for (const step of between) pending = cutEdited(pending, (typeof step === 'string' ? await call(o, `xlsx.${step}`, []) : step.remote ? { sheet: 1, range: range('A1'), recalc: [], remote: true } : step.set ? await call(o, 'xlsx.set', [0, [step.set]]) : await sheetOp(o, 0, step)) as any, sheets)
    const dest = range(to)
    const held = pending.at
    const cells = pasteCut(pending, held ?? dest, 'S')
    const size = { r1: dest.r0 + clip.cells.length - 1, c1: dest.c0 + clip.cells[0].length - 1 }
    await sheetOp(o, 0, { op: 'paste', range: { ...dest, ...size }, cells, from: held ? { sheet: held.sheet, r0: held.r0, c0: held.c0 } : { sheet: SHEET1, r0: clip.range.r0, c0: clip.range.c0 }, ...(held ? { moved: true } : { kept: true }) })
    return { move: !!held, f: async (ref: string) => (await o.formula(0, at(ref).r, at(ref).c))?.slice(1), shown: async (ref: string) => o.shown(0, at(ref).r, at(ref).c) }
  }

  test('a change elsewhere carries a pending cut along, its formulas with it', async () => {
    const x = await cutPaste([[1], [{ f: 'A1+1', v: 2 }], [{ f: 'A2*10', v: 20 }]], 'A1:A2', 'E1', [{ op: 'insertRows', at: 0, n: 1 }])
    expect(x.move).toBe(true)
    expect([await x.f('E1'), await x.f('E2'), await x.f('A4')]).toEqual([undefined, 'E1+1', 'E2*10'])
  })

  test('a change in the cells a cut emptied ends the move: they go in as cut, what reads them stays', async () => {
    // B1 and B2 are cut: $B$1 is among them and follows, A1 is not and stays; A3 reads B2 from outside and stays
    const grid = [[1, 10], [2, { f: '$B$1+A1', v: 11 }], [{ f: 'B2*2', v: 22 }]]
    for (const [between, outer, dependent] of [
      [[{ set: { r: 0, c: 1, input: '7' } }], 'A1', 'B2*2'],
      [[{ op: 'insertRows', at: 1, n: 1 }], 'A1', 'B3*2'],
      [[{ op: 'sort', range: range('A1:B2'), col: 0, desc: true }], 'A1', 'B2*2'],
      [['undo'], 'A1', 'B2*2'],
      // (for good: taken back, the edit that ended it does not bring the move back)
      [[{ set: { r: 0, c: 1, input: '7' } }, 'undo'], 'A1', 'B2*2'],
    ] as const) {
      const x = await cutPaste(grid, 'B1:B2', 'F1', [...between])
      expect(x.move).toBe(false)
      const reader = (between[0] as { op?: string }).op === 'insertRows' ? 'A4' : 'A3'
      expect([await x.f('F2'), await x.f(reader)]).toEqual([`$F$1+${outer}`, dependent])
    }
  })

  test('a large pending cut keeps few of its former states, and rows no change touched once; past them an Undo is carried', () => {
    const cells = Array.from({ length: 50_000 }, (_, i) => [[1, '1', 0], [1, '1', 0, i ? 'D1' : 'SUM(D10:D400)']] as any)
    const sheets = [{ path: SHEET1, name: 'S' }]
    const row = (at: number, n: number, undone = false): any => ({ sheet: 0, range: range('A1'), recalc: [], relocated: { kind: 'shift', sheet: SHEET1, axis: 'row', at, n }, ...(undone ? { undone } : {}) })
    const cut = pendingCut(cells, SHEET1, 'S', 100_000, 0)
    let now = cut
    // row 11 is deleted sixty times, then every delete is undone
    for (let i = 0; i < 60; i++) now = cutEdited(now, row(10, -1), sheets)
    expect(now.cells[0][1]![3]).toBe('SUM(D10:D340)')
    expect(now.before!.length).toBe(10)
    expect(now.cells[1]).toBe(cut.cells[1])
    for (let i = 0; i < 60; i++) now = cutEdited(now, row(10, 1, true), sheets)
    expect(now.cells[0][1]![3]).toBe('SUM(D10:D400)')
    expect(now.at).toEqual(cut.at)
    // changes from before the cut undone: each is carried, none is taken for a change to undo
    const past = [row(10, -1, true), row(10, -1, true), row(10, 1), row(10, 1), row(10, -1, true)]
    const read = past.map((res) => (now = cutEdited(now, res, sheets)).cells[0][1]![3])
    expect(read).toEqual(['SUM(D10:D399)', 'SUM(D10:D398)', 'SUM(D10:D399)', 'SUM(D10:D400)', 'SUM(D10:D399)'])
    // a small one keeps as many as can be undone
    let small = pendingCut(cells.slice(0, 2), SHEET1, 'S', 100_000, 0)
    for (let i = 0; i < 60; i++) small = cutEdited(small, row(10, -1), sheets)
    expect(small.before!.length).toBe(60)
  })

  test('an Undo gives a pending cut its formulas back: what a delete took out of one does not come back by itself', async () => {
    const col = [[1], [2], [3], [4], [5], [0], [{ f: 'SUM(A1:A5)', v: 15 }]]
    for (const row of [0, 4]) {
      const del = { op: 'deleteRows', at: row, n: 1 }
      for (const between of [[del, 'undo'], [del, 'undo', 'redo', 'undo'], [del, del, 'undo', 'undo']]) {
        const x = await cutPaste(col, 'A7', 'D3', between)
        expect([x.move, await x.f('D3'), await x.shown('D3')]).toEqual([true, 'SUM(A1:A5)', '15'])
      }
      // redone, the delete is carried as before; put in again by hand, it is no Undo, and is carried too
      expect(await (await cutPaste(col, 'A7', 'D3', [del, 'undo', 'redo'])).f('D3')).toBe('SUM(A1:A4)')
      expect(await (await cutPaste(col, 'A7', 'D3', [del, { op: 'insertRows', at: row, n: 1 }])).f('D3')).toBe(row ? 'SUM(A1:A4)' : 'SUM(A2:A5)')
      // someone else's change in between: from there on an Undo is carried as any change is
      expect(await (await cutPaste(col, 'A7', 'D3', [del, { remote: true }, 'undo'])).f('D3')).toBe(row ? 'SUM(A1:A4)' : 'SUM(A2:A5)')
    }
    const wide = [[1, 2, 3, 4], [], [], [], [], [0, 0, 0, 9], [{ f: 'SUM(A1:D1)+$D$6', v: 19 }]]
    const x = await cutPaste(wide, 'A7', 'F3', [{ op: 'deleteCols', at: 3, n: 1 }, 'undo'])
    expect(await x.f('F3')).toBe('SUM(A1:D1)+$D$6')
    // a move that has ended stays ended: the formulas alone come back
    const y = await cutPaste(col, 'A7', 'D3', [{ op: 'deleteRows', at: 6, n: 1 }, 'undo'])
    expect([y.move, await y.f('D3')]).toEqual([false, 'SUM(A1:A5)'])
  })

  test('the references of cells cut stay apart from what comes to stand where they were', async () => {
    // the row cut is deleted: what was below comes to its address, and is not taken for one of the cells cut
    const grid = [[1], [2], [3], [4], [{ f: 'A6+A4+B5', v: 10 }, 5], [6]]
    const x = await cutPaste(grid, 'A5:B5', 'D2', [{ op: 'deleteRows', at: 4, n: 1 }])
    expect(x.move).toBe(false)
    expect(await x.f('D2')).toBe('A5+A4+E2')
    // and cut through: the row below the inserted one stands where the second cell cut was
    const y = await cutPaste([[{ f: 'A2+A3', v: 5 }], [2], [3]], 'A1:A2', 'D1', [{ op: 'insertRows', at: 1, n: 1 }])
    expect([y.move, await y.f('D1')]).toEqual([false, 'D2+A4'])
  })

  test('a move costs what it touches: no more after many moves, and next to nothing for a sheet it says nothing to', async () => {
    const links = Array.from({ length: 2000 }, (_, i) => `<hyperlink ref="C${i + 1}" location="S!A1"/>`).join('')
    // (every move of this cell moves what the links name, so each of them is written again)
    const mover = async (column: string, start = 'A1') => {
      const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1]]), tail: LINKS(links) }] }))
      let was = start
      let row = 0
      return async (to = `${column}${++row}`) => {
        const t = performance.now()
        await cut(o, 0, was, to)
        was = to
        return performance.now() - t
      }
    }
    const [few, many] = [await mover('E'), await mover('E')]
    for (let i = 0; i < 2; i++) await few()
    for (let i = 0; i < 40; i++) await many()
    /** the quickest of each of two moves made in turn: what each costs, not what else the machine did meanwhile */
    const least = async (a: () => Promise<number>, b: () => Promise<number>) => {
      let [x, y] = [Infinity, Infinity]
      for (let i = 0; i < 8; i++) [x, y] = [Math.min(x, await a()), Math.min(y, await b())]
      return [x, y]
    }
    const [early, late] = await least(few, many)
    expect(late).toBeLessThan(Math.max(early, 3) * 2.5)
    // and moves of a cell nothing is on and nothing names write none of them
    const apart = await mover('M', 'H1')
    for (let i = 0; i < 2; i++) await apart()
    const [touched, untouched] = await least(many, apart)
    expect(untouched).toBeLessThan(touched / 3)
  }, 60_000)
})
