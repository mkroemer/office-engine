import { describe, expect, test } from 'bun:test'
import { strFromU8 } from 'fflate'
import { Engine } from '../src/core/worker/engine'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { assertPackageClosed, unzipBlob } from './package-closed'
import { book, rows } from './xlsx-builder'

const sample = async () => new Blob([await Bun.file(`${import.meta.dir}/../playground/public/samples/sample.xlsx`).arrayBuffer()])

async function open(src: Blob, sheet = 0) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(src, {})
  const load = async (i: number) => {
    await engine.call('xlsx.load', [i])
    while (!events.some((e) => e.event === 'xlsx:progress' && e.data.sheet === i && e.data.done)) await new Promise((r) => setTimeout(r, 10))
  }
  await load(sheet)
  const cells = async (i: number, r0 = 0, r1 = 80) => {
    const b: any = await engine.call('xlsx.block', [i, r0, r1])
    return new Map<string, string>(b.rows.flatMap((row: any) => row.cells.map((c: any) => [`${row.r}:${c[0]}`, c[1]])))
  }
  const progress = (i: number) => events.filter((e) => e.event === 'xlsx:progress' && e.data.sheet === i).map((e) => e.data)
  return { engine, info, load, cells, progress }
}

describe('N1-019 duplicate sheet', () => {
  test('a copy with the cells, formats, widths and merges; own-sheet references name the copy; edits made here are copied', async () => {
    const o = await open(await sample())
    const names = o.info.xlsx!.sheets.map((s) => s.name)
    const name = names[0]
    await o.engine.call('xlsx.set', [0, [{ r: 70, c: 0, input: 'edited' }, { r: 71, c: 0, input: `='${name}'!A71&"!"` }, { r: 72, c: 0, input: '=A71' }]])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'merge', range: { r0: 80, c0: 0, r1: 81, c1: 1 } }])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'colWidth', c0: 7, c1: 7, px: 150 }])
    await o.engine.call('xlsx.format', [0, { r0: 70, c0: 0, r1: 70, c1: 0 }, { b: true }])
    const res: any = await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    expect(res.sheets.map((s: any) => s.name)).toEqual([name, `${name} (2)`, ...names.slice(1)])
    await o.load(1)
    const a = await o.cells(0, 0, 100)
    const b = await o.cells(1, 0, 100)
    expect(b.get('70:0')).toBe('edited')
    // every value of the original is in the copy, but for the cell that named the original
    for (const [k, v] of a) if (k !== '71:0') expect(b.get(k)).toBe(v)
    const own: any = await o.engine.call('xlsx.cell', [1, 71, 0])
    expect(own.formula).toBe(`='${name} (2)'!A71&"!"`)
    expect(((await o.engine.call('xlsx.cell', [1, 72, 0])) as any).formula).toBe('=A71')
    const p = o.progress(1)
    expect(p.find((x) => x.colInfo)?.colInfo.some((ci: any) => ci.min === 7 && ci.w === 150)).toBe(true)
    expect(p.filter((x) => x.done).at(-1).merges).toContainEqual({ r0: 80, c0: 0, r1: 81, c1: 1 })
    // the copy is its own sheet: editing it leaves the original alone
    await o.engine.call('xlsx.set', [1, [{ r: 70, c: 0, input: 'copy only' }]])
    expect((await o.cells(0, 70, 71)).get('70:0')).toBe('edited')
    // saved and reopened: both sheets are there
    const saved = (await o.engine.call('save', [])) as Blob
    const re = await open(saved, 1)
    expect(re.info.xlsx!.sheets.map((s) => s.name)[1]).toBe(`${name} (2)`)
    expect((await re.cells(1, 70, 71)).get('70:0')).toBe('copy only')
    // a second copy gets the next number
    const again: any = await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    expect(again.sheets[1].name).toBe(`${name} (3)`)
  }, 60000)
})

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const rels = (...list: [string, string, boolean?][]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([type, target, external], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`

/** a sheet with a relationship of every kind a sheet has */
const related = () =>
  book({
    names:
      '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$2</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$1:$1</definedName>' +
      '<definedName name="Local" localSheetId="1">Other!$A$1</definedName><definedName name="Global">Data!$A$1</definedName>',
    sheets: [
      {
        name: 'Data',
        rows: rows([['a', 'link'], [1, 2]]),
        tail:
          '<hyperlinks><hyperlink ref="B1" r:id="rId1"/><hyperlink ref="A2" location="Data!B2" r:id="rId1"/></hyperlinks>' +
          '<pageSetup paperSize="9" orientation="landscape" r:id="rId2"/>' +
          '<customProperties><customPr name="x" r:id="rId3"/></customProperties>' +
          '<drawing r:id="rId4"/><legacyDrawing r:id="rId5"/><picture r:id="rId6"/>' +
          '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls><control shapeId="1" r:id="rId7"/></controls></mc:Choice></mc:AlternateContent>' +
          '<tableParts count="1"><tablePart r:id="rId8"/></tableParts>' +
          `<extLst><ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:x14="${X14}"><x14:slicerList><x14:slicer xmlns:q="${REL}" q:id="rId9"/></x14:slicerList></ext></extLst>`,
      },
      { name: 'Other', rows: rows([[1]]) },
    ],
    types: '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/><Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels(
        ['hyperlink', 'https://example.org/?a=1&amp;b=$2', true],
        ['printerSettings', '../printerSettings/printerSettings1.bin'],
        ['customProperty', '../customProperty1.bin'],
        ['drawing', '../drawings/drawing1.xml'],
        ['vmlDrawing', '../drawings/vmlDrawing1.vml'],
        ['image', '../media/image1.png'],
        ['ctrlProp', '../ctrlProps/ctrlProp1.xml'],
        ['table', '../tables/table1.xml'],
        ['slicer', '../slicers/slicer1.xml'],
      ),
      'xl/printerSettings/printerSettings1.bin': new Uint8Array([1, 2, 3]),
      'xl/customProperty1.bin': new Uint8Array([4]),
      'xl/drawings/drawing1.xml': '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>',
      'xl/drawings/vmlDrawing1.vml': '<xml/>',
      'xl/media/image1.png': new Uint8Array([5]),
      'xl/ctrlProps/ctrlProp1.xml': `<formControlPr xmlns="${X14}" objectType="CheckBox"/>`,
      'xl/tables/table1.xml': '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="link"/></tableColumns></table>',
      'xl/slicers/slicer1.xml': `<slicers xmlns="${X14}"/>`,
    },
  })

describe('#243 a duplicated sheet has no id without its relationship', () => {
  test('what is one sheet\'s own is copied, the picture shared, links kept, the rest left out; local names go along', async () => {
    const blob = await related()
    const o = await open(blob)
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    const saved = (await o.engine.call('save', [])) as Blob
    await assertPackageClosed(saved, blob)
    const z = await unzipBlob(saved)
    const path = 'xl/worksheets/sheet3.xml'
    const copy = strFromU8(z[path])
    const own = strFromU8(z[path.replace('worksheets/', 'worksheets/_rels/') + '.rels'])
    // the link with an address, its relationship with it
    expect(copy).toContain('<hyperlink ref="B1" r:id="rId1"/>')
    expect(own).toContain('Target="https://example.org/?a=1&amp;b=$2" TargetMode="External"')
    // printer settings and the custom property: parts of its own
    expect(copy).toContain('r:id="rId2"')
    expect(own).toContain('Target="../printerSettings/printerSettings2.bin"')
    expect(z['xl/printerSettings/printerSettings2.bin']).toEqual(new Uint8Array([1, 2, 3]))
    expect(own).toContain('Target="../customProperty2.bin"')
    // the picture behind the cells: one part for both
    expect(copy).toContain('<picture r:id="rId6"/>')
    expect(own).toContain('Target="../media/image1.png"')
    // controls and slicers are not copied, nor a drawing with nothing in it, and nothing is left of what named them
    for (const gone of ['<drawing', 'legacyDrawing', 'control', 'AlternateContent', 'slicer', 'extLst']) expect([gone, copy.includes(gone)]).toEqual([gone, false])
    // the table is the copy's own, under another name and id (`T2` would be a cell)
    expect(copy).toContain('<tablePart r:id="rId8"/>')
    expect(own).toContain('Target="../tables/table2.xml"')
    expect(strFromU8(z['xl/tables/table2.xml'])).toContain('id="2" name="T_2" displayName="T_2"')
    const wb = strFromU8(z['xl/workbook.xml'])
    expect(wb).toContain("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"1\">'Data (2)'!$A$1:$B$2</definedName>")
    expect(wb).toContain("<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"1\">'Data (2)'!$1:$1</definedName>")
    expect(wb).toContain('<definedName name="Local" localSheetId="2">Other!$A$1</definedName>')
    expect(wb.match(/name="Global"/g)).toHaveLength(1)
    // the original is as it was
    expect(strFromU8(z['xl/worksheets/_rels/sheet1.xml.rels'])).toBe(strFromU8((await unzipBlob(blob))['xl/worksheets/_rels/sheet1.xml.rels']))
    // read again, and a copy of the copy
    const again = await open(saved, 1)
    await again.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 1 }])
    await assertPackageClosed((await again.engine.call('save', [])) as Blob, saved)
  })

  test('a list of controls with an empty fallback goes with its controls', async () => {
    const blob = await related()
    const zip = await unzipBlob(blob)
    const empty = strFromU8(zip['xl/worksheets/sheet1.xml']).replace('</mc:Choice></mc:AlternateContent>', '</mc:Choice><mc:Fallback/></mc:AlternateContent>')
    const o = await open(await rebuildZip(await ZipArchive.open(new BlobSource(blob)), new Map([['xl/worksheets/sheet1.xml', empty]]), blob.type))
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    const copy = strFromU8((await unzipBlob((await o.engine.call('save', [])) as Blob))['xl/worksheets/sheet3.xml'])
    for (const gone of ['controls', 'AlternateContent', 'Fallback']) expect([gone, copy.includes(gone)]).toEqual([gone, false])
  })

  test('a copy edited, and duplicated after edits, stays closed; its link opens', async () => {
    const o = await open(await related())
    await o.engine.call('xlsx.set', [0, [{ r: 5, c: 0, input: '=A2' }]])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 1 }])
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    await o.load(1)
    await o.engine.call('xlsx.sheetOp', [1, { op: 'insertRows', at: 0, n: 1 }])
    const saved = (await o.engine.call('save', [])) as Blob
    await assertPackageClosed(saved, await related())
    const again = await open(saved, 1)
    const b: any = await again.engine.call('xlsx.cell', [1, 2, 1])
    expect(b.links?.[0].href).toContain('example.org')
  })
})

/** the names a saved workbook keeps for the filters, as `localSheetId: cells` */
const filterNames = async (o: Awaited<ReturnType<typeof open>>) =>
  [...strFromU8((await unzipBlob((await o.engine.call('save', [])) as Blob))['xl/workbook.xml']).matchAll(/name="_xlnm._FilterDatabase" localSheetId="(\d+)"[^>]*>([^<]*)</g)].map((m) => `${m[1]}: ${m[2]}`)

describe('the name a workbook keeps for a filter is what the sheet\'s filter says, on a copy of the sheet too', () => {
  const plain = () => book({ sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2], [3, 4]]) }] })
  const range = { r0: 0, c0: 0, r1: 2, c1: 1 }
  const both = ['0: S!$A$1:$B$3', "1: 'S (2)'!$A$1:$B$3"]
  const duplicate = (o: Awaited<ReturnType<typeof open>>) => o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])

  test('the same whether the filter was saved before the copy was made or not (copies of a room), read or not', async () => {
    const a = await open(await plain())
    await a.engine.call('xlsx.sheetOp', [0, { op: 'filter', range }])
    // (as a copy that joins from a snapshot opens it)
    const b = await open((await a.engine.call('save', [])) as Blob)
    await duplicate(a)
    await duplicate(b)
    expect(await filterNames(a)).toEqual(both)
    expect(await filterNames(b)).toEqual(both)
    await b.load(1)
    expect(await filterNames(b)).toEqual(both)
  })

  test('a filter taken off before the copy is made leaves no name for the copy', async () => {
    const a = await open(await plain())
    await a.engine.call('xlsx.sheetOp', [0, { op: 'filter', range }])
    const o = await open((await a.engine.call('save', [])) as Blob)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'filter', range: null }])
    await duplicate(o)
    expect(await filterNames(o)).toEqual([])
  })

  test('a sheet with a filter and no name: the copy gets it, the sheet nobody changed stays as it was', async () => {
    const o = await open(await book({ sheets: [{ name: 'S', rows: rows([['a', 'b'], [1, 2], [3, 4]]), tail: '<autoFilter ref="A1:B3"/>' }] }))
    await duplicate(o)
    expect(await filterNames(o)).toEqual([both[1]])
  })
})
