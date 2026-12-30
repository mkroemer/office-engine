/** A workbook with a chart sheet between its two sheets and colored tabs, for the tests of the tabs (#196) */
import { book, rows, type BookSpec } from './xlsx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const rels = (type: string, target: string) => `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/${type}" Target="${target}"/></Relationships>`
const tab = (color: string) => `<sheetPr><tabColor ${color}/></sheetPr>`

export function chartBook(view = 'activeTab="0"', more: BookSpec['sheets'] = []): Promise<Blob> {
  return book({
    view,
    sheets: [
      { name: 'Data', head: tab('rgb="FF7030A0"'), rows: rows([['a', 1], ['b', 2]]) },
      { name: 'Graph', kind: 'chartsheet' },
      { name: 'Notes', head: tab('theme="9" tint="0.5999"'), rows: rows([['n']]) },
      ...more,
    ],
    types: '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
    parts: {
      'xl/chartsheets/sheet2.xml': `${XML}<chartsheet xmlns="${NS}" xmlns:r="${REL}">${tab('rgb="FFFFC000"')}<sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
      'xl/chartsheets/_rels/sheet2.xml.rels': rels('drawing', '../drawings/drawing1.xml'),
      'xl/drawings/drawing1.xml': `${XML}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${REL}" xmlns:c="${C}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9000000" cy="6000000"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
      'xl/drawings/_rels/drawing1.xml.rels': rels('chart', '../charts/chart1.xml'),
      'xl/charts/chart1.xml': `${XML}<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${REL}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Data!$A$1:$A$2</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$1:$B$2</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
    },
  })
}
