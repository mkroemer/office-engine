import { escText } from '../raw'

/** the content of a run (its prefix `W`) that shows `text` */
export function textContentXml(text: string, W: string): string {
  let out = ''
  // (the non-breaking and the optional hyphen are elements of their own in a run, as Word writes them: the parser reads
  // them as U+2011 and U+00AD, which as characters of a w:t are not the same to Word: a font may lack them)
  for (const piece of text.split(/(\t|\n|\u2011|\u00AD)/)) {
    if (!piece) continue
    if (piece === '\t') out += `<${W}tab/>`
    else if (piece === '\n') out += `<${W}br/>`
    else if (piece === '\u2011') out += `<${W}noBreakHyphen/>`
    else if (piece === '\u00AD') out += `<${W}softHyphen/>`
    else out += `<${W}t xml:space="preserve">${escText(piece)}</${W}t>`
  }
  return out
}
