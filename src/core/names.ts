/** the characters that change the direction text is shown in: marks, embeddings, overrides and isolates */
const DIRECTION = /[\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]/g

/**
 * A name from a file, as it is shown and saved. Direction controls can show a name as another one (its extension moved
 * to the middle), so they are taken out rather than isolated: an isolate would not stop an override inside the name, and
 * a saved file must not carry them. Arabic and Hebrew letters keep their own direction without them.
 */
export const cleanName = (name: string) => name.replace(DIRECTION, '')

export const extOf = (name?: string) => /\.([^./\\]+)$/.exec(name ?? '')?.[1].toLowerCase() ?? ''

/** the name of the file inside a gzip-compressed one: x.svgz → x.svg, x.csv.gz → x.csv; null for other names */
export function unpackedName(name = ''): string | null {
  const ext = extOf(name)
  return ext === 'svgz' ? name.slice(0, -1) : ext === 'gz' ? name.slice(0, -3) : null
}

/**
 * A file's name without its extension, as its sheet is called (x.csv.gz → x). An extension begins with a letter: what
 * follows the last point of `Sales 25.12.2026` is a year.
 */
export const fileBase = (name = '') => (unpackedName(name) ?? name).replace(/\.[a-z][^./\\\s]*$/i, '')

/**
 * A name a sheet can have: at most 31 characters, none of \ / ? * [ ] : and no control character, and no apostrophe at
 * either end (Excel refuses those; a name ending with one cannot be quoted in a formula, and other programs drop the
 * sheet). A file named so, a rename and a new sheet all go through here. An emoji is not cut in half.
 */
export function sheetName(raw: string): string {
  const name = raw.trim().slice(0, 31).replace(/[\ud800-\udbff]$/, '').replace(/[\\/?*[\]:\u0000-\u001f]/g, '_').replace(/^'|'$/g, '_').trim()
  return name.toLowerCase() === 'history' ? `${name}_` : name
}

/** why Excel does not take a name for a sheet (31 UTF-16 units at most; `History` is its own) */
export type SheetNameFault = 'empty' | 'long' | 'chars' | 'quote' | 'reserved'

/**
 * What is wrong with a name that a person, or an application, gives a sheet (spaces around it aside): such a name is
 * refused, not changed. Names made from a file's are changed to fit instead (`sheetName`).
 */
export function sheetNameFault(raw: string): SheetNameFault | undefined {
  const name = raw.trim()
  if (!name) return 'empty'
  if (name.length > 31) return 'long'
  if (/[\\/?*[\]:\u0000-\u001f]/.test(name)) return 'chars'
  if (/^'|'$/.test(name)) return 'quote'
  return name.toLowerCase() === 'history' ? 'reserved' : undefined
}

/** `xlsx.bookOp` as the library's caller asks for it: a sheet name it gives has to be one a sheet can have */
export function checkSheetName(op: { op: string; name?: string }) {
  if ((op.op === 'rename' || op.op === 'add') && op.name !== undefined && sheetNameFault(op.name)) throw new Error('Invalid sheet name')
}
