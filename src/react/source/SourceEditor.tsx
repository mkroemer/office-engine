import { memo, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react'
import { indentUnit, nextIndent, shiftLines, wholeLines } from '../../core/indent'
import { HIGHLIGHT_MAX, LANGUAGE_NAME, languageOf, lineHighlighter, type Token } from '../../core/syntax'
import { WayOut } from '../common/focus'
import { isApple } from '../common/keys'
import { Icon } from '../edit/Toolbar'
import { langOf, useStrings } from '../strings'
import { sizeObserver } from '../common/dom'

export interface SourceEditorProps {
  text: string
  /** the language it is colored in ("markdown", "html", "typescript"…; an unknown one: plain) */
  language: string
  /** what the header calls it (default: the language's name) */
  label?: string
  onChange: (text: string) => void
  readOnly?: boolean
  /** a line under the header (e.g. what editing the source does) */
  notice?: string
  onCopy?: () => void
  onDownload?: () => void
  /** the whole view is the source (a source file), not a pane beside the document */
  full?: boolean
}

/** one colored line; a line whose tokens did not change is not drawn again (unchanged lines get the same tokens back) */
const Line = memo(function Line({ toks }: { toks: Token[] }) {
  return (
    <>
      {toks.map(([c, t], k) => (c ? <span key={k} className={`de-tk-${c}`}>{t}</span> : t))}
      {'\n'}
    </>
  )
})

/** lines are drawn in blocks of this many; the blocks in view, with two more above and below, in colors */
const BLOCK = 20

const textOf = (toks: Token[]) => toks.map(([, s]) => s).join('')

/**
 * A block of lines. Out of view it is its text in one piece: no element per token, and as wide and as high as the
 * textarea has those lines. One whose lines did not change is not drawn again. (It is given its own lines, not the
 * file's: a development build of React looks through what a component is given each time it is drawn.)
 */
const Block = memo(
  function Block({ lines, colored }: { lines: Token[][]; colored: boolean }) {
    // (lines with nothing to color are one piece in view too: a long one is not drawn anew as it is scrolled past)
    if (colored && lines.some((toks) => toks.some(([c]) => c)))
      return (
        <div>
          {lines.map((toks, k) => (
            <Line key={k} toks={toks} />
          ))}
        </div>
      )
    return <div>{lines.map(textOf).join('\n') + '\n'}</div>
  },
  (a, b) => a.colored === b.colored && a.lines.length === b.lines.length && a.lines.every((toks, k) => toks === b.lines[k]),
)

/** the first of `n` for which `is` holds; it holds for all after that one */
function firstThat(n: number, is: (i: number) => boolean): number {
  let lo = 0
  while (lo < n) {
    const mid = (lo + n) >> 1
    if (is(mid)) n = mid
    else lo = mid + 1
  }
  return lo
}

/**
 * The text of a Markdown / HTML / SVG / diagram / source file, editable, with line numbers and syntax colors: a
 * transparent textarea over the colored text, both sized by their content in one grid cell (they scroll together).
 * The whole text is drawn, so the page itself knows how wide and how high it is; the colors are drawn for the lines in
 * view alone, and a key draws again only the block of lines it changed.
 * The colors are only drawn: the text is the textarea's, as typed.
 */
export function SourceEditor({ text, language, label, onChange, readOnly, notice, onCopy, onDownload, full }: SourceEditorProps) {
  const t = useStrings()
  const id = languageOf(language)
  const name = label ?? (id !== 'text' ? LANGUAGE_NAME[id ?? language] : undefined) ?? t.source.source
  // past the limit, or in no known language: the text as it is, in one piece
  const colored = !!id && id !== 'text' && text.length <= HIGHLIGHT_MAX
  const highlight = useMemo(() => lineHighlighter(colored ? id : undefined), [colored, id])
  const lines = useMemo(() => highlight(text).toks, [highlight, text])
  const count = lines.length
  const gutter = useMemo(() => Array.from({ length: count }, (_, k) => k + 1).join('\n'), [count])
  const scroll = useRef<HTMLDivElement>(null)
  const code = useRef<HTMLPreElement>(null)
  /** the blocks of lines the pane shows */
  const [view, setView] = useState({ from: 0, to: 4 })
  const look = () => {
    const el = scroll.current
    const blocks = code.current?.children
    // (a pane not shown has nothing in view: it is looked at again when it is)
    if (!el || !blocks || !el.clientHeight) return
    const pane = el.getBoundingClientRect()
    const from = firstThat(blocks.length, (i) => blocks[i].getBoundingClientRect().bottom > pane.top)
    const to = firstThat(blocks.length, (i) => blocks[i].getBoundingClientRect().top >= pane.bottom)
    setView((v) => (v.from === from && v.to === to ? v : { from, to }))
  }
  useLayoutEffect(() => {
    // (a pane resized or shown, or a text of another size: a font arrived, the page zoomed)
    const seen = sizeObserver(scroll.current!, look)
    seen.observe(scroll.current!)
    seen.observe(code.current!)
    return () => seen.disconnect()
  }, [])
  // (other lines: what is at the place scrolled to may be others)
  useLayoutEffect(look, [lines])
  const [out] = useState(() => new WayOut())
  const insert = (el: HTMLTextAreaElement, s: string) => {
    // execCommand keeps the native undo history; setRangeText where it is gone
    const doc = el.ownerDocument
    // (Chrome puts in the lines of an `insertText` one by one, in a time that grows with the square of their number: as
    // HTML, which a textarea takes as the text it is, they go in at once)
    const end = el.selectionStart + s.length
    if (s.includes('\n') && doc.execCommand?.('insertHTML', false, s.replace(/&/g, '&amp;').replace(/</g, '&lt;'))) {
      // (after a line break that ends the text, it leaves the caret before that)
      el.setSelectionRange(end, end)
      return
    }
    if (!doc.execCommand?.('insertText', false, s)) {
      el.setRangeText(s, el.selectionStart, el.selectionEnd, 'end')
      onChange(el.value)
    }
  }
  /** the selected lines one level in or out, as one step of the undo history */
  const shift = (el: HTMLTextAreaElement, out: boolean) => {
    const edit = shiftLines(el.value, el.selectionStart, el.selectionEnd, indentUnit(el.value), out)
    if (!edit) return
    const way = el.selectionDirection
    el.setSelectionRange(edit.from, edit.to)
    insert(el, edit.text)
    el.setSelectionRange(edit.start, edit.end, way)
  }
  /**
   * The pane scrolls across to the character at `at`: the field is as wide as its longest line, and the browser scrolls
   * for none of the places a script gives the caret. Its place is that of the colored copy, which has the same text.
   */
  const show = (at: number) => {
    const sc = scroll.current!
    const walk = sc.ownerDocument.createTreeWalker(code.current!, 4 /* NodeFilter.SHOW_TEXT */)
    for (let n = walk.nextNode() as Text | null, rest = at; n; n = walk.nextNode() as Text | null) {
      if (rest >= n.length) {
        rest -= n.length
        continue
      }
      const range = sc.ownerDocument.createRange()
      range.setStart(n, rest)
      // (the box of the character there, a line break too: an empty range has none at some places)
      range.setEnd(n, rest + 1)
      const x = range.getBoundingClientRect().left
      const { left, right } = sc.getBoundingClientRect()
      // (the line numbers stay at the left of the pane)
      const from = sc.querySelector('.de-src-gutter')!.getBoundingClientRect().right
      if (x < Math.max(left, from)) sc.scrollLeft -= Math.max(left, from) - x + 24
      else if (x > right - 24) sc.scrollLeft += x - right + 48
      return
    }
  }
  /** Home / End on a Mac, whose browser scrolls the pane and leaves the caret: the ends of the line, as elsewhere here */
  const toLineEnd = (el: HTMLTextAreaElement, end: boolean, extend: boolean) => {
    const back = el.selectionDirection === 'backward'
    const [anchor, focus] = back ? [el.selectionEnd, el.selectionStart] : [el.selectionStart, el.selectionEnd]
    const next = el.value.indexOf('\n', focus)
    const to = end ? (next < 0 ? el.value.length : next) : focus && el.value.lastIndexOf('\n', focus - 1) + 1
    el.setSelectionRange(extend ? Math.min(anchor, to) : to, extend ? Math.max(anchor, to) : to, extend && to < anchor ? 'backward' : 'forward')
    show(to)
  }
  const onKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    const el = e.currentTarget
    // (a text that is read only has a caret too)
    if ((e.key === 'Home' || e.key === 'End') && isApple() && !e.altKey && !e.metaKey && !e.ctrlKey) {
      e.preventDefault()
      return toLineEnd(el, e.key === 'End', e.shiftKey)
    }
    // (Escape then Tab, or Shift+Tab, leaves the field: Tab alone indents)
    if (e.key === 'Escape') return out.arm()
    // (Shift, on its way to Shift+Tab, is no key of its own)
    if (e.key === 'Shift') return
    const leaves = out.takes(e)
    if (readOnly || e.altKey || e.metaKey || e.ctrlKey || e.nativeEvent.isComposing) return
    if (e.key === 'Tab' && !leaves) {
      e.preventDefault()
      if (e.shiftKey || wholeLines(el.value, el.selectionStart, el.selectionEnd)) shift(el, e.shiftKey)
      else insert(el, indentUnit(el.value))
    } else if (e.key === 'Enter' && !e.shiftKey) {
      // keep the indentation of the line, a level more after one that opens a block
      const start = el.value.lastIndexOf('\n', el.selectionStart - 1) + 1
      const line = el.value.slice(start, el.selectionStart)
      const own = /^[ \t]*/.exec(line)![0]
      const indent = nextIndent(line, indentUnit(el.value), id)
      if (!indent) return
      e.preventDefault()
      // between two brackets: the closing one goes to a line of its own, as far in as the one that opens
      const closes = indent.length > own.length && /[}\])]/.test(el.value[el.selectionEnd] ?? '')
      const caret = el.selectionStart + 1 + indent.length
      insert(el, '\n' + indent + (closes ? '\n' + own : ''))
      if (closes) el.setSelectionRange(caret, caret)
    }
  }
  return (
    <div className={full ? 'de-src de-src-full' : 'de-src'} data-testid={full ? 'de-code' : 'de-source'} data-language={id ?? ''}>
      <div className="de-src-head" lang={langOf(t)}>
        <span className="de-src-title">
          <Icon name="code" size={15} />
          {name}
        </span>
        <span className="de-src-lines">
          {t.source.lines(count, t.locale)}
        </span>
        <span style={{ flex: 1 }} />
        {onCopy && (
          <button type="button" className="de-src-btn" onClick={onCopy} title={t.source.copy}>
            <Icon name="copy" size={15} />
          </button>
        )}
        {onDownload && (
          <button type="button" className="de-src-btn" onClick={onDownload} title={t.source.download}>
            <Icon name="save" size={15} />
          </button>
        )}
      </div>
      {notice && <div className="de-src-notice" lang={langOf(t)}>{notice}</div>}
      <div className="de-src-scroll" ref={scroll} onScroll={look}>
        <pre className="de-src-gutter" aria-hidden="true">
          {gutter}
        </pre>
        <div className="de-src-code">
          <pre className="de-src-hl" aria-hidden="true" ref={code}>
            {Array.from({ length: Math.ceil(count / BLOCK) }, (_, i) => (
              <Block key={i} lines={lines.slice(i * BLOCK, (i + 1) * BLOCK)} colored={i >= view.from - 2 && i < view.to + 2} />
            ))}
          </pre>
          <textarea
            className="de-src-input"
            value={text}
            readOnly={readOnly}
            onChange={(e) => onChange(e.target.value)}
            onKeyDown={onKeyDown}
            spellCheck={false}
            autoCapitalize="off"
            autoComplete="off"
            autoCorrect="off"
            wrap="off"
            rows={1}
            cols={1}
            aria-label={t.source.input(name)}
            data-testid="de-source-input"
          />
        </div>
      </div>
    </div>
  )
}
