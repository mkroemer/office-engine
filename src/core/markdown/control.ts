/**
 * Control characters in a Markdown file (the separators in a scanned barcode, a form feed between two printed pages). A
 * document cannot hold them, so it has their pictures instead (␝ for the group separator), and a save writes the
 * characters again: without that they would be gone from every paragraph of the file, edited or not. The Ctrl+Z an old
 * DOS program ends a file with is not part of the text.
 */
const CONTROL = /[\u0001-\u0008\u000b\u000c\u000e-\u001f]/
const PICTURES = 0x2400

/** where a text ends without the Ctrl+Z after it. (Looked for from the end: `/\u001a+$/` begins again at each one that is not there) */
export function endOfText(text: string): number {
  let n = text.length
  while (n && text.charCodeAt(n - 1) === 0x1a) n--
  return n
}

export interface Held {
  /** the file's text as its document holds it */
  text: string
  /** text written in the document's characters, as the file's */
  file(text: string): string
}

export function heldText(md: string): Held {
  if (!CONTROL.test(md)) return { text: md, file: (t) => t }
  const body = md.slice(0, endOfText(md))
  const end = md.slice(body.length)
  // (a file that has the picture itself could not be told from one that has the character: that one is left out)
  const shown = new Set([...new Set(body.match(new RegExp(CONTROL, 'g')))].filter((c) => !body.includes(String.fromCharCode(PICTURES + c.charCodeAt(0)))))
  return {
    text: shown.size ? body.replace(new RegExp(CONTROL, 'g'), (c) => (shown.has(c) ? String.fromCharCode(PICTURES + c.charCodeAt(0)) : c)) : body,
    file: (t) => t.replace(/[\u2400-\u241f]/g, (p) => (shown.has(String.fromCharCode(p.charCodeAt(0) - PICTURES)) ? String.fromCharCode(p.charCodeAt(0) - PICTURES) : p)) + end,
  }
}
