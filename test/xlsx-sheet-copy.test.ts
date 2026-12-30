/** A duplicated sheet takes along what belongs to it: tables, comments, pictures, charts, shapes, pivot tables. */
import { describe, expect, test } from 'bun:test'
import { strFromU8 } from 'fflate'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { DocComment } from '../src/core/comments'
import { DocumentClient } from '../src/core/worker/client'
import { assertPackageClosed, unzipBlob, type Unzipped } from './package-closed'
import { book, openBook, rows } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const rels = (...list: [string, string][]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`

const at = (c: number, r: number) => `<xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff>`
const anchor = (body: string, r = 4) => `<xdr:twoCellAnchor><xdr:from>${at(0, r)}</xdr:from><xdr:to>${at(3, r + 5)}</xdr:to>${body}<xdr:clientData/></xdr:twoCellAnchor>`
const drawing = `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${REL}">${[
  anchor('<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic>'),
  anchor(`<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rId2"/></a:graphicData></a:graphic></xdr:graphicFrame>`, 10),
  anchor('<xdr:sp macro="" textlink="Data!$A$2"><xdr:nvSpPr><xdr:cNvPr id="4" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>', 16),
].join('')}</xdr:wsDr>`
const chart = `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Data!$A$2:$A$3</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`
const table = `<table xmlns="${NS}" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" id="1" name="Sales" displayName="Sales" ref="A1:B3" xr:uid="{11111111-0000-4000-8000-000000000000}"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Qty"/><tableColumn id="2" name="Twice"><calculatedColumnFormula>Sales[[#This Row],[Qty]]*2+Data!$A$2</calculatedColumnFormula></tableColumn></tableColumns></table>`
const vml = (color: string) =>
  `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/><v:shape id="_x0000_s1025" type="#_x0000_t202" fillcolor="${color}"><x:ClientData ObjectType="Note"><x:Row>1</x:Row><x:Column>3</x:Column></x:ClientData></v:shape></xml>`

const full = (extra: { tail?: string; parts?: Record<string, string>; sheetRels?: [string, string][]; names?: string } = {}) =>
  book({
    names: `<definedName name="Mine" localSheetId="0">SUM(Sales[Qty])+Data!$A$2</definedName>${extra.names ?? ''}`,
    sheets: [
      {
        name: 'Data',
        rows: rows([['Qty', 'Twice', null, { f: 'SUM(Sales[Qty])' }], [1, { f: 'Sales[[#This Row],[Qty]]*2+Data!$A$2', v: 3 }, null, { f: 'SUM(Data!A2:A3)' }], [2, { f: 'Sales[[#This Row],[Qty]]*2+Data!$A$2', v: 5 }]]),
        tail:
          '<conditionalFormatting sqref="A2"><cfRule type="expression" priority="1"><formula>AND(Data!$A$2&gt;0,SUM(Sales[Qty])&gt;0)</formula></cfRule></conditionalFormatting>' +
          '<dataValidations count="1"><dataValidation type="list" sqref="C2"><formula1>Data!$A$2:$A$3</formula1></dataValidation></dataValidations>' +
          (extra.tail ?? '<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/><tableParts count="1"><tablePart r:id="rId4"/></tableParts>'),
      },
      { name: 'Other', rows: rows([[{ f: 'SUM(Sales[Qty])+Data!A2' }]]) },
    ],
    types:
      '<Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' +
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels(...(extra.sheetRels ?? ([['drawing', '../drawings/drawing1.xml'], ['vmlDrawing', '../drawings/vmlDrawing1.vml'], ['comments', '../comments1.xml'], ['table', '../tables/table1.xml']] as [string, string][]))),
      'xl/drawings/drawing1.xml': drawing,
      'xl/drawings/_rels/drawing1.xml.rels': rels(['image', '../media/image1.png'], ['chart', '../charts/chart1.xml']),
      'xl/media/image1.png': 'png',
      'xl/charts/chart1.xml': chart,
      'xl/tables/table1.xml': table,
      'xl/comments1.xml': `<comments xmlns="${NS}"><authors><author>Zed</author></authors><commentList><comment ref="D2" authorId="0"><text><r><rPr><b/></rPr><t>Zed:</t></r><r><t xml:space="preserve">\nCheck me</t></r></text></comment></commentList></comments>`,
      'xl/drawings/vmlDrawing1.vml': vml('#ff0000'),
      ...extra.parts,
    },
  })

const thread = (n: number) => `{${String(n).repeat(8)}-1111-4111-8111-111111111111}`
const comment = async (o: Awaited<ReturnType<typeof openBook>>, sheet: string) => {
  await o.engine.call('comments.set', [thread(1), { id: thread(1), author: { name: 'Ann', id: 'u1' }, time: '2026-11-07T09:00:00Z', text: 'Too few @Bob', mentions: [{ name: 'Bob', id: 'u2' }], at: { sheet, r: 2, c: 0 } }])
  await o.engine.call('comments.set', [thread(2), { id: thread(2), parent: thread(1), author: { name: 'Bob', id: 'u2' }, time: '2026-11-07T09:05:00Z', text: 'Ordered' }])
}
const duplicate = (o: Awaited<ReturnType<typeof openBook>>, index = 0) => o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index }]) as Promise<any>
const save = async (o: Awaited<ReturnType<typeof openBook>>) => (await o.engine.call('save', [])) as Blob
/** the relationships of the sheet part `n`, by their types */
const related = (z: Unzipped, part: string) => {
  const i = part.lastIndexOf('/')
  const xml = strFromU8(z[`${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`] ?? new Uint8Array())
  return Object.fromEntries([...xml.matchAll(/Type="[^"]*\/(\w+)" Target="([^"]*)"/g)].map((m) => [m[1], m[2].replace(/^\.\./, 'xl').replace(/^\/|^(?!xl\/)/, (s) => (s ? '' : part.slice(0, i) + '/'))]))
}
const text = (z: Unzipped, part: string) => strFromU8(z[part])
const sheetOfCopy = 'xl/worksheets/sheet3.xml'

describe('#725 #728 a duplicated sheet takes what belongs to it', () => {
  test('the table gets a name and id of its own; the copy\'s formulas, rules and names are about the copy', async () => {
    const blob = await full()
    const o = await openBook(blob)
        const res = await duplicate(o)
    expect(res.notCopied).toBeUndefined()
    const saved = await save(o)
    await assertPackageClosed(saved, blob)
    const z = await unzipBlob(saved)
    const own = related(z, sheetOfCopy)
    const made = text(z, own.table)
    expect(made).toContain('id="2" name="Sales2" displayName="Sales2" ref="A1:B3"')
    expect(made).not.toContain('xr:uid')
    expect(made).toContain("<calculatedColumnFormula>Sales2[[#This Row],[Qty]]*2+'Data (2)'!$A$2</calculatedColumnFormula>")
    const sheet = text(z, sheetOfCopy)
    expect(sheet).toContain('<f>SUM(Sales2[Qty])</f>')
    expect(sheet).toContain("<f>Sales2[[#This Row],[Qty]]*2+'Data (2)'!$A$2</f>")
    expect(sheet).toContain("<f>SUM('Data (2)'!A2:A3)</f>")
    expect(sheet).toContain("<formula>AND('Data (2)'!$A$2&gt;0,SUM(Sales2[Qty])&gt;0)</formula>")
    expect(sheet).toContain("<formula1>'Data (2)'!$A$2:$A$3</formula1>")
    expect(text(z, 'xl/workbook.xml')).toContain("<definedName name=\"Mine\" localSheetId=\"1\">SUM(Sales2[Qty])+'Data (2)'!$A$2</definedName>")
    // the original and the other sheet read as they did
    expect(text(z, 'xl/worksheets/sheet1.xml')).toContain('<f>SUM(Sales[Qty])</f>')
    expect(text(z, 'xl/worksheets/sheet2.xml')).toContain('<f>SUM(Sales[Qty])+Data!A2</f>')
    expect(text(z, 'xl/tables/table1.xml')).toBe(table)
    // the copy computes from its own cells
    await o.load(1)
    await o.engine.call('xlsx.set', [1, [{ r: 1, c: 0, input: '100' }]])
    expect(await o.shown(1, 0, 3)).toBe('102')
    expect(await o.shown(0, 0, 3)).toBe('3')
    // and a copy of the copy takes the next names
    await duplicate(o, 1)
    const twice = await unzipBlob(await save(o))
    expect(Object.keys(twice).filter((p) => p.startsWith('xl/tables/')).map((p) => /displayName="([^"]*)"/.exec(text(twice, p))![1]).sort()).toEqual(['Sales', 'Sales2', 'Sales22'])
  })

  test('pictures, charts and shapes: a drawing and a chart of its own, the picture shared, the cells the copy\'s', async () => {
    const blob = await full()
    const o = await openBook(blob)
        await duplicate(o)
    const saved = await save(o)
    const z = await unzipBlob(saved)
    const own = related(z, sheetOfCopy)
    expect(own.drawing).toBe('xl/drawings/drawing2.xml')
    expect(text(z, own.drawing)).toContain("textlink=\"'Data (2)'!$A$2\"")
    const below = text(z, 'xl/drawings/_rels/drawing2.xml.rels')
    expect(below).toContain('Target="../media/image1.png"')
    expect(below).toContain('Target="../charts/chart2.xml"')
    expect(text(z, 'xl/charts/chart2.xml')).toContain("<c:f>'Data (2)'!$A$2:$A$3</c:f>")
    expect(text(z, 'xl/charts/chart1.xml')).toBe(chart)
    expect(text(z, 'xl/drawings/drawing1.xml')).toBe(drawing)
    expect(Object.keys(z).filter((p) => p.startsWith('xl/media/'))).toEqual(['xl/media/image1.png'])
  })

  test('a pivot chart and a chart of the newer kind are about the copy', async () => {
    const CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex'
    const blob = await full({
      names: '<definedName name="_xlchart.v1.0" hidden="1">Data!$A$2:$A$3</definedName>',
      parts: {
        'xl/charts/chart1.xml': chart.replace('<c:chart>', '<c:pivotSource><c:name>[0]Data!PivotTable1</c:name><c:fmtId val="0"/></c:pivotSource><c:chart>'),
        'xl/drawings/_rels/drawing1.xml.rels': rels(['image', '../media/image1.png'], ['chart', '../charts/chart1.xml'], ['chartEx', '../charts/chartEx1.xml']),
        'xl/charts/chartEx1.xml': `<cx:chartSpace xmlns:cx="${CX}"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>_xlchart.v1.0</cx:f></cx:numDim></cx:data></cx:chartData></cx:chartSpace>`,
      },
    })
    const o = await openBook(blob)
    await duplicate(o)
    const z = await unzipBlob(await save(o))
    const below = text(z, 'xl/drawings/_rels/drawing2.xml.rels')
    expect(below).toContain('Target="../charts/chartEx2.xml"')
    expect(text(z, 'xl/charts/chart2.xml')).toContain("<c:name>[0]'Data (2)'!PivotTable1</c:name>")
    expect(text(z, 'xl/charts/chartEx2.xml')).toContain("<cx:f>'Data (2)'!$A$2:$A$3</cx:f>")
  })

  test('rows inserted before the copy is made: the copy\'s pictures are where the original\'s are', async () => {
    const o = await openBook(await full())
        await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 2 }])
    await duplicate(o)
    const z = await unzipBlob(await save(o))
    const rowsOf = (p: string) => [...text(z, p).matchAll(/<xdr:row>(\d+)</g)].map((m) => Number(m[1]))
    expect(rowsOf(related(z, sheetOfCopy).drawing)).toEqual(rowsOf('xl/drawings/drawing1.xml'))
    expect(rowsOf(related(z, sheetOfCopy).drawing)[0]).toBe(6)
  })

  test('notes and threads with replies, authors, mentions and the note\'s look', async () => {
    const blob = await full()
    const o = await openBook(blob)
        await comment(o, 'xl/worksheets/sheet1.xml')
    await duplicate(o)
    const list = (await o.engine.call('comments.list', [])) as DocComment[]
    const of = (l: DocComment[], sheet: string) => {
      const roots = l.filter((c) => !c.parent && c.at && 'sheet' in c.at && c.at.sheet === sheet)
      return roots.map((c) => ({ at: `${(c.at as any).r}:${(c.at as any).c}`, text: c.text, by: c.author.name, mentions: c.mentions?.map((m) => m.name), replies: l.filter((x) => x.parent === c.id).map((x) => `${x.author.name}: ${x.text}`) })).sort((a, b) => a.at.localeCompare(b.at))
    }
    expect(of(list, sheetOfCopy)).toEqual(of(list, 'xl/worksheets/sheet1.xml'))
    expect(of(list, sheetOfCopy)).toHaveLength(2)
    expect(new Set(list.map((c) => c.id)).size).toBe(6)
    const saved = await save(o)
    await assertPackageClosed(saved, blob)
    const z = await unzipBlob(saved)
    const own = related(z, sheetOfCopy)
    expect(own.comments).not.toBe(related(z, 'xl/worksheets/sheet1.xml').comments)
    expect(text(z, own.comments)).toContain('<t>Zed:</t>')
    const shapes = text(z, own.vmlDrawing)
    expect(shapes).toContain('fillcolor="#ff0000"')
    const ids = Object.keys(z).filter((p) => p.endsWith('.vml')).flatMap((p) => [...text(z, p).matchAll(/<v:shape id="([^"]*)"/g)].map((m) => m[1]))
    expect(new Set(ids).size).toBe(ids.length)
    // read again: the same threads, with the same ids
    const re = await openBook(saved)
        await re.load(1)
    const back = (await re.engine.call('comments.list', [])) as DocComment[]
    expect(of(back, sheetOfCopy)).toEqual(of(list, sheetOfCopy))
    expect(back.map((c) => c.id).sort()).toEqual(list.map((c) => c.id).sort())
  })

  test('every copy of a room makes the same parts, one that opened a saved file too', async () => {
    const a = await openBook(await full())
        await comment(a, 'xl/worksheets/sheet1.xml')
    await a.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 1 }])
    const b = await openBook(await save(a))
        for (const o of [a, b]) await duplicate(o)
    const [x, y] = [await unzipBlob(await save(a)), await unzipBlob(await save(b))]
    expect(Object.keys(y).sort()).toEqual(Object.keys(x).sort())
    for (const p of Object.keys(x)) expect([p, text(y, p)]).toEqual([p, text(x, p)])
  })

  test('pivot tables and header pictures are copied; what is not is told', async () => {
    const pivot = `<pivotTableDefinition xmlns="${NS}" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" name="PivotTable1" cacheId="1" xr:uid="{22222222-0000-4000-8000-000000000000}"><location ref="F1:G2" firstHeaderRow="1" firstDataRow="1" firstDataCol="0"/></pivotTableDefinition>`
    const blob = await full({
      tail: '<legacyDrawingHF r:id="rId1"/><controls><control shapeId="1" r:id="rId3"/></controls><oleObjects><oleObject progId="x" shapeId="2" r:id="rId4"/></oleObjects>',
      sheetRels: [['vmlDrawing', '../drawings/vmlDrawing2.vml'], ['pivotTable', '../pivotTables/pivotTable1.xml'], ['ctrlProp', '../ctrlProps/ctrlProp1.xml'], ['oleObject', '../embeddings/oleObject1.bin'], ['slicer', '../slicers/slicer1.xml'], ['timeline', '../timelines/timeline1.xml'], ['queryTable', '../queryTables/queryTable1.xml']],
      parts: {
        'xl/drawings/vmlDrawing2.vml': '<xml/>',
        'xl/pivotTables/pivotTable1.xml': pivot,
        'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(['pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml']),
        'xl/pivotCache/pivotCacheDefinition1.xml': `<pivotCacheDefinition xmlns="${NS}"/>`,
        'xl/ctrlProps/ctrlProp1.xml': '<formControlPr/>',
        'xl/embeddings/oleObject1.bin': 'x',
        'xl/slicers/slicer1.xml': '<slicers/>',
        'xl/timelines/timeline1.xml': '<timelines/>',
        'xl/queryTables/queryTable1.xml': '<queryTable/>',
      },
    })
    const o = await openBook(blob)
        const res = await duplicate(o)
    expect(res.notCopied).toEqual(['controls', 'objects', 'queries', 'slicers', 'timelines'])
    const z = await unzipBlob(await save(o))
    const own = related(z, sheetOfCopy)
    expect(Object.keys(own).sort()).toEqual(['pivotTable', 'vmlDrawing'])
    expect(own.pivotTable).toBe('xl/pivotTables/pivotTable2.xml')
    expect(text(z, own.pivotTable)).toBe(pivot.replace(/ xr:uid="[^"]*"/, ''))
    expect(text(z, 'xl/pivotTables/_rels/pivotTable2.xml.rels')).toContain('pivotCacheDefinition1.xml')
    expect(own.vmlDrawing).toBe('xl/drawings/vmlDrawingHF1.vml')
    expect(text(z, sheetOfCopy)).toContain('<legacyDrawingHF r:id="rId1"/>')
  })

  test('hostile and odd: a missing part, a table without a name, two tables of one name, thousands of anchors, within 5 s', async () => {
    const many = `<xdr:wsDr xmlns:xdr="${XDR}">${anchor('<xdr:sp><xdr:spPr/></xdr:sp>').repeat(5000)}</xdr:wsDr>`
    const blob = await full({
      tail: '<drawing r:id="rId1"/><tableParts count="3"><tablePart r:id="rId2"/><tablePart r:id="rId3"/><tablePart r:id="rId4"/></tableParts><legacyDrawing r:id="rId5"/>',
      sheetRels: [['drawing', '/xl/drawings/drawing1.xml'], ['table', '../tables/table1.xml'], ['table', '../tables/table2.xml'], ['table', '../tables/table3.xml'], ['vmlDrawing', '../drawings/missing.vml']],
      parts: {
        'xl/drawings/drawing1.xml': many,
        'xl/drawings/_rels/drawing1.xml.rels': rels(),
        'xl/tables/table2.xml': `<table xmlns="${NS}" ref="D5:D6"><tableColumns count="1"><tableColumn id="1" name="x"/></tableColumns></table>`,
        'xl/tables/table3.xml': `<table xmlns="${NS}" id="1" name="Sales" displayName="Sales" ref="F5:F6"><tableColumns count="1"><tableColumn id="1" name="x"/></tableColumns></table>`,
      },
    })
    const o = await openBook(blob)
        const from = performance.now()
    await duplicate(o)
    const z = await unzipBlob(await save(o))
    expect(performance.now() - from).toBeLessThan(5000)
    const made = Object.keys(z).filter((p) => /xl\/tables\/table[4-9]\.xml/.test(p)).map((p) => /id="(\d+)" name="([^"]*)"/.exec(text(z, p))!.slice(1))
    expect(made.sort()).toEqual([['2', 'Sales2'], ['3', 'Sales3']])
    expect(text(z, sheetOfCopy).match(/<tablePart /g)).toHaveLength(2)
    expect(text(z, sheetOfCopy)).toContain('count="2"')
  })
})

describe('#725 #728 in a shared session', () => {
  const settle = async (cs: Collab[]) => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }

  test('one duplicates while the other comments and types: every copy holds the same parts and comments', async () => {
    const hub = new CollabHub()
    const file = await full()
    const join = async (name: string, latency: number) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => latency), room: 'x', user: { name } }) }
    }
    const a = await join('Ann', 40)
    const b = await join('Bob', 0)
    await settle([a.collab, b.collab])
    const sheet = a.client.info.xlsx!.sheets[0].path
    const made = a.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
    await b.client.call('comments.set', thread(1), { id: thread(1), author: { name: 'Bob' }, time: '2026-11-07T09:00:00Z', text: 'before the copy arrives', at: { sheet, r: 2, c: 0 } })
    await b.client.call('xlsx.set', 0, [{ r: 2, c: 0, input: '7' }])
    await made
    await settle([a.collab, b.collab])
    const of = async (c: DocumentClient) => ({
      comments: ((await c.call('comments.list')) as DocComment[]).map((x) => `${x.id} ${x.text} ${JSON.stringify(x.at)}`).sort(),
      parts: Object.entries(await unzipBlob(await c.call('save'))).map(([p, v]) => [p, strFromU8(v)]).sort(),
    })
    const [x, y] = [await of(a.client), await of(b.client)]
    expect(y).toEqual(x)
    // (the comment was ordered before the copy: the copy has it, under one id everywhere)
    expect(x.comments).toHaveLength(4)
  })
})

/** a sheet with one note on A1 whose drawing has the block `block` of shape numbers */
const noted = (names: string[], blocks: (number | string)[], header?: { idmap: string; shape: number }) =>
  book({
    sheets: names.map((name, i) => ({ name, rows: rows([[i + 1]]), tail: `<legacyDrawing r:id="rId1"/>${header && !i ? '<legacyDrawingHF r:id="rId3"/>' : ''}` })),
    types:
      '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' +
      names.map((_, i) => `<Override PartName="/xl/comments${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`).join(''),
    parts: {
      ...Object.fromEntries(
        names.flatMap((_, i) => {
          const b = blocks[i]
          return [
            [`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, rels(['vmlDrawing', `../drawings/vmlDrawing${i + 1}.vml`], ['comments', `../comments${i + 1}.xml`], ...(header && !i ? ([['vmlDrawing', '../drawings/vmlDrawingHead.vml']] as [string, string][]) : []))],
            [`xl/comments${i + 1}.xml`, `<comments xmlns="${NS}"><authors><author>Zed</author></authors><commentList><comment ref="A1" authorId="0"><text><t>note ${i}</t></text></comment></commentList></comments>`],
            [`xl/drawings/vmlDrawing${i + 1}.vml`, vmlOf(String(b), Number(String(b).split(',')[0]) * 1024 + 1)],
          ]
        }),
      ),
      ...(header
        ? { 'xl/drawings/vmlDrawingHead.vml': `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${header.idmap}"/></o:shapelayout><v:shapetype id="_x0000_t75" o:spt="75"/><v:shape id="CH" o:spid="_x0000_s${header.shape}" type="#_x0000_t75"/></xml>` }
        : {}),
    },
  })
const vmlOf = (idmap: string, id: number) =>
  `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${idmap}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/><v:shape id="_x0000_s${id}" type="#_x0000_t202" fillcolor="#123456"><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>`

/** every block a drawing of the file claims, and every shape number: none twice */
async function numbers(o: Awaited<ReturnType<typeof openBook>>) {
  const z = await unzipBlob(await save(o))
  const all = Object.keys(z).filter((p) => p.endsWith('.vml')).map((p) => text(z, p))
  const blocks = all.flatMap((v) => (/<o:idmap[^>]*data="([^"]*)"/.exec(v)?.[1] ?? '').split(',').filter(Boolean))
  const shapes = all.flatMap((v) => [...v.matchAll(/_x0000_s(\d+)/g)].map((m) => m[1]))
  const twice = (l: string[]) => l.filter((x, i) => l.indexOf(x) !== i)
  return { blocks: twice(blocks), shapes: twice(shapes), drawings: all.length, z }
}

describe('#728 shape numbers are the workbook\'s: no two drawings have one', () => {
  const clean = async (o: Awaited<ReturnType<typeof openBook>>, drawings: number) => {
    const n = await numbers(o)
    expect([n.drawings, n.blocks, n.shapes]).toEqual([drawings, [], []])
  }

  test('the first of two sheets duplicated: the copy takes a block the second has not', async () => {
    const o = await openBook(await noted(['S1', 'S2'], [1, 2]))
    await o.load(1)
    await duplicate(o)
    await clean(o, 3)
  })

  test('two sheets duplicated one after another', async () => {
    const o = await openBook(await noted(['S1', 'S2'], [1, 2]))
    await o.load(1)
    await duplicate(o, 0)
    await duplicate(o, 2)
    await clean(o, 4)
  })

  test('blocks not in the order of the sheets, and a drawing with a list of them', async () => {
    const o = await openBook(await noted(['S1', 'S2'], ['2,4', 1]))
    await o.load(1)
    await duplicate(o, 0)
    await duplicate(o, 0)
    // (a note on the second sheet changed: its drawing is written again, and keeps its block)
    const list = (await o.engine.call('comments.list', [])) as DocComment[]
    const second = list.find((c) => c.text === 'note 1')!
    await o.engine.call('comments.set', [second.id, { ...second, text: 'changed' }])
    await clean(o, 4)
    const n = await numbers(o)
    expect(text(n.z, 'xl/drawings/vmlDrawing2.vml')).toContain('data="1"')
  })

  test('the pictures of a header and footer: a copy of their drawing has numbers of its own, its types as they were', async () => {
    const o = await openBook(await noted(['S1'], [1], { idmap: '3', shape: 3073 }))
    await duplicate(o)
    await clean(o, 4)
    const n = await numbers(o)
    const made = text(n.z, 'xl/drawings/vmlDrawingHF1.vml')
    const block = Number(/data="(\d+)"/.exec(made)![1])
    expect(made).toContain(`o:spid="_x0000_s${block * 1024 + 1}"`)
    expect(made).toContain('<v:shapetype id="_x0000_t75"')
    expect(made).toContain('type="#_x0000_t75"')
  })
})
