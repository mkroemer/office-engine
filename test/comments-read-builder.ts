/** Files with comments as Office writes them, for tests: a deck with classic comments, a document whose comment is `body` */
import { blankPptx } from '../src/core/convert'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { wordDocx } from './comments-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const P15 = 'http://schemas.microsoft.com/office/powerpoint/2012/main'

export interface Classic {
  text: string
  idx: number
  author?: number
  /** author and index of the comment it answers */
  answers?: [author: number, idx: number]
  at?: [number, number]
}

/** a p:cm as PowerPoint 2013 to 2019 write it */
const cm = (c: Classic, i: number) =>
  `<p:cm authorId="${c.author ?? 1}" dt="2026-01-02T03:0${i % 10}:05.000" idx="${c.idx}"><p:pos x="${c.at?.[0] ?? 10}" y="${c.at?.[1] ?? 10}"/><p:text>${c.text}</p:text><p:extLst><p:ext uri="{C676402C-5697-4E1C-873F-D02D1690AC5C}"><p15:threadingInfo xmlns:p15="${P15}" timeZoneBias="-420">${c.answers ? `<p15:parentCm authorId="${c.answers[0]}" idx="${c.answers[1]}"/>` : ''}</p15:threadingInfo></p:ext></p:extLst></p:cm>`

/** a deck of one slide with these classic comments, in this order in the file (authors 1 Ann, 2 Bob) */
export async function classicDeck(list: Classic[]): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(await blankPptx()))
  const rel = async (path: string, add: string) => [path, (await zip.text(path)).replace('</Relationships>', `${add}</Relationships>`)] as const
  const files = new Map<string, string>([
    await rel('ppt/slides/_rels/slide1.xml.rels', `<Relationship Id="rId9" Type="${REL}/comments" Target="../comments/comment1.xml"/>`),
    await rel('ppt/_rels/presentation.xml.rels', `<Relationship Id="rId99" Type="${REL}/commentAuthors" Target="commentAuthors.xml"/>`),
    ['ppt/commentAuthors.xml', `<p:cmAuthorLst xmlns:p="${P}"><p:cmAuthor id="1" name="Ann" initials="A" lastIdx="9" clrIdx="0"/><p:cmAuthor id="2" name="Bob" initials="B" lastIdx="9" clrIdx="1"/></p:cmAuthorLst>`],
    ['ppt/comments/comment1.xml', `<p:cmLst xmlns:p="${P}">${list.map(cm).join('')}</p:cmLst>`],
    [
      '[Content_Types].xml',
      (await zip.text('[Content_Types].xml')).replace('</Types>', '<Override PartName="/ppt/comments/comment1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.comments+xml"/><Override PartName="/ppt/commentAuthors.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"/></Types>'),
    ],
  ])
  return rebuildZip(zip, files, 'application/vnd.openxmlformats-officedocument.presentationml.presentation')
}

/** `wordDocx` with its first comment made of these runs */
export async function commentDocx(runs: string): Promise<Blob> {
  const base = await wordDocx()
  const zip = await ZipArchive.open(new BlobSource(base))
  const xml = (await zip.text('word/comments.xml')).replace('<w:r><w:t>Is this right?</w:t></w:r>', () => runs)
  return rebuildZip(zip, new Map([['word/comments.xml', xml]]), base.type)
}
/** the comment of the report: `non‑stop → link` */
export const HYPHEN_AND_ARROW =
  '<w:r><w:t>non</w:t></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:t xml:space="preserve">stop </w:t></w:r><w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r><w:r><w:t xml:space="preserve"> link</w:t></w:r>'
