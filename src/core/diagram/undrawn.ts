/**
 * The lines of a diagram that its reader could not take. Neither Mermaid's nor PlantUML's whole language is read here
 * and never will be, so a line that is not understood does not take the drawing from the reader: the rest is drawn,
 * and the picture itself ends by saying which lines are not in it. A line is so either read, or on the list of those
 * that change nothing, or named under the drawing. Only where nothing can be drawn is it an error.
 */
import type { Rendered } from './graph'
import { DiagramError, esc, lineHeight, Svg, textWidth, THEME } from './svg'

/** how many of the lines are named, and how much of one */
const NAMED = 3
const SHOWN = 60
const SIZE = 12
const PAD = 8

export class Undrawn {
  /** what is being read, as an error names it: `Mermaid sequence diagram` */
  what: string
  private lines: { line: number; text: string; open?: boolean; then?: string }[] = []

  /** `written`: a line as the file has it, where the readers see it rewritten (several lines put into one, definitions expanded) */
  constructor(what: string, private written?: (line: number) => string | undefined) {
    this.what = what
  }

  /** a line that is not in the drawing */
  add(line: number, text: string): void {
    this.lines.push({ line, text: this.written?.(line)?.trim() || text })
  }

  /**
   * A block the text never closes. The programs these texts are written for refuse such a text; here it is drawn as
   * far as it goes, since it was drawn so before, and the picture says that the end is missing.
   */
  unclosed(line: number, text: string, then?: string): void {
    this.lines.push({ line, text: this.written?.(line)?.trim() || text, open: true, then })
  }

  private quoted(text: string): string {
    const chars = [...text.replace(/\s+/g, ' ').trim()]
    return `“${chars.length > SHOWN ? chars.slice(0, SHOWN).join('') + '…' : chars.join('')}”`
  }

  private sorted() {
    return [...this.lines].sort((a, b) => a.line - b.line)
  }

  /** what is written under the drawing, line by line; empty when everything was read */
  private note(): string[] {
    const all = this.sorted()
    const out = all.slice(0, NAMED).map((x) => `${x.open ? 'Never closed' : 'Not drawn'}: line ${x.line} ${this.quoted(x.text)}${x.then ? ` (${x.then})` : ''}`)
    if (all.length > NAMED) out.push(`and ${all.length - NAMED} more`)
    return out
  }

  /** the error of a text of which nothing can be drawn, when a line that was not read may be why */
  error(): DiagramError | undefined {
    const first = this.sorted()[0]
    return first && new DiagramError(`${this.what}, line ${first.line}: ${first.open ? 'never closed' : 'cannot read'} ${this.quoted(first.text)}`)
  }

  /** the picture with the note under it: in its size, and in its description for those who do not see it */
  under(r: Rendered): Rendered {
    const note = this.note()
    if (!note.length) return r
    const text = note.join('; ')
    const lh = lineHeight(SIZE)
    const w = Math.ceil(Math.max(r.w, ...note.map((l) => textWidth(l, SIZE) + 2 * PAD)))
    const h = r.h + note.length * lh + PAD
    // (what `Svg.toString` wrote around the drawing is written again, larger)
    const drawing = r.svg.slice(r.svg.indexOf('>') + 1, -'</svg>'.length).replace(/^<rect x="0" y="0" width="\d+" height="\d+" fill="#ffffff"\/>/, '')
    const svg = new Svg().raw(`<desc>${esc(text)}</desc>`).raw(drawing)
    note.forEach((l, k) => svg.text(PAD, r.h + k * lh + lh / 2, l, { size: SIZE, color: THEME.muted }))
    return { svg: svg.toString(w, h), w, h, note: text }
  }
}
