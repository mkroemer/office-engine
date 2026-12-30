/** Drawings as Word writes them, one per row of the issues about the shapes and pictures of a document */
import { png } from '../src/core/pptx/shadow'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { para, type DocxParts } from './docx-builder'

const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'
export const EMU_CM = 360000

/** an inline drawing `cx` × `cy` EMU around `graphic` */
export const inline = (cx: number, cy: number, uri: string, graphic: string) =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="D"/><a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

export const wsp = (spPr: string, extra = '', bodyPr = '<wps:bodyPr/>') => `<wps:wsp xmlns:wps="${WPS}"><wps:spPr>${spPr}</wps:spPr>${extra}${bodyPr}</wps:wsp>`
export const txbx = (...lines: string[]) => `<wps:txbx><w:txbxContent>${lines.map((l) => para(l)).join('')}</w:txbxContent></wps:txbx>`
export const geom = (prst: string) => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`
export const solid = (hex: string) => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`
export const ln = (hex: string, inner = '', w = 25400) => `<a:ln w="${w}">${solid(hex)}${inner}</a:ln>`

export const shape = (cx: number, cy: number, spPr: string, extra = '', bodyPr?: string) => inline(cx, cy, WPS, wsp(spPr, extra, bodyPr))

export const group = (cx: number, cy: number, children: string) =>
  inline(cx, cy, WPG, `<wpg:wgp xmlns:wpg="${WPG}" xmlns:wps="${WPS}"><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="0" y="0"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></wpg:grpSpPr>${children}</wpg:wgp>`)

export const at = (x: number, y: number, cx: number, cy: number) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`

export const pic = (cx: number, cy: number, spPr = geom('rect'), blip = '', crop = '') =>
  `<pic:pic><pic:blipFill><a:blip r:embed="rImg">${blip}</a:blip>${crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${at(0, 0, cx, cy)}${spPr}</pic:spPr></pic:pic>`

export const picture = (spPr?: string, blip?: string, crop?: string) =>
  inline(3 * EMU_CM, 2 * EMU_CM, 'http://schemas.openxmlformats.org/drawingml/2006/picture', pic(3 * EMU_CM, 2 * EMU_CM, spPr, blip, crop))

/** a picture red on the left, blue on the right */
export async function redBlue(): Promise<DocxParts> {
  const w = 60
  const h = 40
  const rows = new Uint8Array(h * (1 + w * 4))
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) rows.set(x < w / 2 ? [255, 0, 0, 255] : [0, 0, 255, 255], y * (1 + w * 4) + 1 + x * 4)
  return {
    files: { 'word/media/rb.png': await png(w, h, rows) },
    rels: '<Relationship Id="rImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/rb.png"/>',
    types: '<Default Extension="png" ContentType="image/png"/>',
  }
}

/** word/document.xml of a saved file */
export async function documentXml(blob: Blob): Promise<string> {
  const zip = await ZipArchive.open(new BlobSource(blob))
  return new TextDecoder().decode(await zip.bytes('word/document.xml'))
}
