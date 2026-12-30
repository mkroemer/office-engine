/**
 * The document a Markdown text is read into: blocks, their text as inline nodes. Every string here is the text
 * itself (references and backslash escapes read, nothing escaped): what writes HTML, or a document, from the tree
 * escapes it once, where it writes it. Addresses are as written, not yet checked: whoever follows or loads one checks
 * it first.
 */

export type Inline =
  /**
   * `\n` in it is a soft line break. `tag` (the viewer's reading only, see parseSource): the text is a raw `<strong>`,
   * `<em>`, `<del>`, `<sup>` or `<sub>`, or the end of one, which stands alone
   */
  | { t: 'text'; text: string; tag?: boolean; made?: Construct }
  | { t: 'br' }
  | { t: 'code'; text: string }
  | { t: 'math'; tex: string; display: boolean }
  | { t: 'em' | 'strong' | 'del'; children: Inline[] }
  /** the mark of a footnote, `[^label]` */
  | { t: 'note'; note: NoteText; made?: Construct }
  | {
      t: 'link'
      href: string
      title?: string
      /** the definition it was written with: the links of one share it */
      def?: object
      children: Inline[]
      made?: Construct
      /** written `<address>`: shown with its brackets when the address is not one to follow */
      angle?: boolean
    }
  | { t: 'image'; src: string; title?: string; def?: object; children: Inline[]; made?: Construct }

/**
 * Something of a block's text that is more than text to a reader of Markdown (noted for the viewer only, see
 * parseSource): what a save must neither add nor drop unseen
 */
export interface Construct {
  kind: 'html' | 'tag' | 'link' | 'reference' | 'picture' | 'footnote' | 'math' | 'charref'
  /** as it is written */
  lit: string
  /** what of it is read as text */
  shown: string
  /** the address of a link or a picture, the TeX of a formula */
  target?: string
  /** the title of a link or a picture */
  title?: string
  /** a picture that is not in the document: its alt text as the document has it */
  alt?: string
  /** an address written bare: the text is the link */
  bare?: boolean
  /** the mark the runs of the document that show it carry (see `unitsOfSource`) */
  id?: string
}

/** a footnote: a definition `[^label]: text` that the text has a mark of */
export interface NoteText {
  label: string
  /** by the order of the first marks, from 1 */
  number: number
  /** how many marks it has */
  uses: number
  blocks: Block[]
  /** its first and last line */
  lines: [first: number, last: number]
}

export type Align = '' | 'left' | 'center' | 'right'

export type Block =
  | { t: 'paragraph'; children: Inline[] }
  | { t: 'heading'; level: number; children: Inline[] }
  | { t: 'rule' }
  /** `lang`: the first word after the fence, lower-cased ('' for none and for indented code); each line ends in `\n` */
  | { t: 'code'; lang: string; text: string; fenced: boolean }
  | { t: 'quote'; children: Block[] }
  | { t: 'list'; ordered: boolean; start: number; tight: boolean; items: ListItem[] }
  /** every row has at most as many cells as the header */
  | { t: 'table'; align: Align[]; head: Inline[][]; rows: Inline[][][] }

export interface ListItem {
  /** a task list item: whether it is ticked */
  checked?: boolean
  children: Block[]
}
