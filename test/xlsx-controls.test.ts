import { describe, expect, test } from 'bun:test'
import { assertPackageClosed } from './package-closed'
import { book, openBook, rows } from './xlsx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const corner = (tag: string, col: number, row: number) => `<${tag}><xdr:col>${col}</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>7</xdr:rowOff></${tag}>`
const anchor = (top: number, bottom: number) => `<anchor moveWithCells="1">${corner('from', 1, top)}${corner('to', 3, bottom)}</anchor>`
const shape = (type: string, at: string, more = '') => `<v:shape id="_x0000_s1025"><x:ClientData ObjectType="${type}"><x:Anchor>${at}</x:Anchor>${more}</x:ClientData></v:shape>`
const note = shape('Note', '1, 15, 2, 2, 3, 15, 6, 16', '<x:Row>2</x:Row><x:Column>0</x:Column>')

/** a check box beside rows 3 to 5, linked to A3 of its own sheet */
const checkbox = () =>
  book({
    sheets: [
      {
        name: 'Data',
        rows: rows([['a'], ['b'], [true]]),
        tail:
          '<legacyDrawing r:id="rId2"/>' +
          `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xdr="${XDR}"><mc:Choice Requires="x14"><controls><control shapeId="1025" r:id="rId1" name="Box"><controlPr>${anchor(2, 4)}</controlPr></control></controls></mc:Choice></mc:AlternateContent>`,
      },
    ],
    types: '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/><Relationship Id="rId2" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>`,
      'xl/ctrlProps/ctrlProp1.xml': `<formControlPr xmlns="${X14}" objectType="CheckBox" fmlaLink="$A$3"/>`,
      'xl/drawings/vmlDrawing1.vml': `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">${shape('Checkbox', '1, 0, 2, 0, 3, 0, 4, 0', '<x:FmlaLink>$A$3</x:FmlaLink><x:FmlaRange>Data!$A$1:$A$3</x:FmlaRange>')}${note}</xml>`,
    },
  })

const parts = async (o: Awaited<ReturnType<typeof openBook>>, src: Blob) => {
  const saved = await o.save()
  await assertPackageClosed(saved.blob, src)
  return { sheet: await saved.text('xl/worksheets/sheet1.xml'), vml: await saved.text('xl/drawings/vmlDrawing1.vml'), prop: await saved.text('xl/ctrlProps/ctrlProp1.xml') }
}

describe('#249 a form control follows the rows and columns in every record of it', () => {
  test('rows inserted above: the anchors of the sheet and of the VML move, the linked cell reads the same in both; undone', async () => {
    const src = await checkbox()
    const o = await openBook(src)
    const before = await parts(o, src)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
    const p = await parts(o, src)
    expect(p.sheet).toContain(anchor(4, 6))
    expect(p.vml).toContain('<x:Anchor>1, 0, 4, 0, 3, 0, 6, 0</x:Anchor><x:FmlaLink>$A$5</x:FmlaLink><x:FmlaRange>Data!$A$3:$A$5</x:FmlaRange>')
    expect(p.prop).toContain('fmlaLink="$A$5"')
    // the note's shape is the note's to place
    expect(p.vml).toContain(note)
    await o.engine.call('xlsx.undo', [])
    const back = await parts(o, src)
    expect([back.vml, back.prop]).toEqual([before.vml, before.prop])
    expect(back.sheet).toContain(anchor(2, 4))
  }, 60000)

  test('a column inserted, and rows deleted through the control', async () => {
    const src = await checkbox()
    const o = await openBook(src)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertCols', at: 0, n: 1 }])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 3, n: 4 }])
    const p = await parts(o, src)
    expect(p.sheet).toContain('<xdr:col>2</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>2</xdr:row>')
    expect(p.sheet).toContain('<xdr:col>4</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>3</xdr:row>')
    expect(p.vml).toContain('<x:Anchor>2, 0, 2, 0, 4, 0, 3, 0</x:Anchor><x:FmlaLink>$B$3</x:FmlaLink>')
  }, 60000)

  test('a sheet renamed: the VML names it as it is called now', async () => {
    const src = await checkbox()
    const o = await openBook(src)
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Now & then' }])
    const p = await parts(o, src)
    expect(p.vml).toContain("<x:FmlaRange>'Now &amp; then'!$A$1:$A$3</x:FmlaRange>")
  }, 60000)

  test('#1250 a text box on another sheet follows rows inserted on the sheet it links to, without moving its own anchor', async () => {
    const src = await book({
      sheets: [
        { name: 'Overview', rows: rows([['=Data!B6']]), tail: '<drawing r:id="rId1"/>' },
        { name: 'Data', rows: rows([['h', 'v'], ['a', 1], ['b', 2], ['c', 3], ['d', 4], ['total', 10]]) },
      ],
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
        'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor>${corner('xdr:from', 1, 2)}${corner('xdr:to', 3, 4)}<xdr:sp macro="" textlink="Data!$B$6"><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
      },
    })
    const o = await openBook(src)
    await o.engine.call('xlsx.sheetOp', [1, { op: 'insertRows', at: 2, n: 1 }])
    const saved = await o.save()
    await assertPackageClosed(saved.blob, src)
    const drawing = await saved.text('xl/drawings/drawing1.xml')
    expect(drawing).toContain('textlink="Data!$B$7"')
    expect(drawing).toContain(corner('xdr:from', 1, 2))
    await o.engine.call('xlsx.undo', [])
    expect(await (await o.save()).text('xl/drawings/drawing1.xml')).toContain('textlink="Data!$B$6"')
  }, 60000)

  test('#1250 the controls of another sheet too; their places, and links to their own sheet, stay', async () => {
    const own = (link: string) => `<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Checkbox"><x:Anchor>1, 0, 7, 0, 3, 0, 9, 0</x:Anchor><x:FmlaLink>${link}</x:FmlaLink></x:ClientData></v:shape>`
    const src = await book({
      sheets: [
        { name: 'Overview', rows: rows([['x']]), tail: '<legacyDrawing r:id="rId1"/>' },
        { name: 'Data', rows: rows([['a'], ['b'], [true]]) },
      ],
      types: '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId2" Type="${REL}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/></Relationships>`,
        'xl/ctrlProps/ctrlProp1.xml': `<formControlPr xmlns="${X14}" objectType="CheckBox" fmlaLink="Data!$A$3" fmlaRange="$A$3"/>`,
        'xl/drawings/vmlDrawing1.vml': `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">${own('Data!$A$3')}${own('$A$3')}</xml>`,
      },
    })
    const o = await openBook(src)
    const { vml } = await parts(o, src)
    await o.engine.call('xlsx.sheetOp', [1, { op: 'insertRows', at: 0, n: 2 }])
    const now = await parts(o, src)
    expect(now.prop).toContain('fmlaLink="Data!$A$5" fmlaRange="$A$3"')
    expect(now.vml).toBe(vml.replace('Data!$A$3', 'Data!$A$5'))
    await o.engine.call('xlsx.sheetOp', [1, { op: 'deleteRows', at: 4, n: 1 }])
    expect((await parts(o, src)).prop).toContain('fmlaLink="Data!#REF!" fmlaRange="$A$3"')
  }, 60000)
})
