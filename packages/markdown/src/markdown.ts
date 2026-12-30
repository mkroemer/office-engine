/**
 * Markdown → HTML for showing in a page: CommonMark, and GitHub's tables, task lists, footnotes,
 * strikethrough and bare links.
 * The text is read into a tree (blocks.ts, inline.ts, tree.ts) and written from it. The HTML is safe to set as
 * innerHTML: every string of the tree is escaped where it is written, raw HTML in the source is shown as text, and
 * links / images keep only harmless URLs.
 * ```mermaid / ```plantuml / ```dot code blocks become SVG drawings, `$…$` / `$$…$$` TeX math MathML.
 */
import { DIAGRAM_NAME, FENCE_LANG, renderDiagrams } from '../../../src/core/diagram'
import { texMathml } from '../../../src/core/math/tex'
import { highlight, languageOf } from '../../../src/core/syntax'
import { safeHref } from '../../../src/core/url'
import { parseMarkdown } from '../../../src/core/markdown/blocks'
import { encodeUrl, esc } from '../../../src/core/markdown/inline'
import type { Block, Inline, NoteText } from '../../../src/core/markdown/tree'

export interface MarkdownOptions {
  /** Draw ```mermaid, ```plantuml / ```puml and ```dot / ```graphviz code blocks as SVG. Default true. */
  diagrams?: boolean
  /** `id` attributes on headings (from their text) so `#links` reach them. Default true. */
  headingIds?: boolean
  /** `$…$` and `$$…$$` TeX math as MathML (the TeX kept in an annotation). Default true. */
  math?: boolean
  /** `[^1]` with a line `[^1]: text` as a footnote: a raised number, and the text in a list at the end. Default true. */
  footnotes?: boolean
  /** `\(…\)` and `\[…\]` too are math, inline and display (in plain Markdown they are escaped brackets). Default false. */
  bracketMath?: boolean
  /** Color code blocks in a known language: `<span class="hl-keyword">` and the like around their tokens. Default false. */
  highlight?: boolean
}

interface Ctx {
  diagrams: boolean
  ids: boolean
  slugs: Map<string, number>
  highlight: boolean
  written: Written
}

/** marks written so far of each footnote: a second one has an `id` of its own */
type Marks = Map<NoteText, number>

/** the class of each token kind (see src/core/syntax) */
const HL: Record<string, string> = {
  c: 'comment', k: 'keyword', s: 'string', n: 'number', o: 'operator', a: 'attr', t: 'tag', m: 'meta', f: 'function', y: 'type', h: 'heading', b: 'bold', i: 'italic',
}

/** a code block's text as HTML: escaped, its tokens in spans when it is in a language the highlighter knows */
function codeHtml(body: string, lang: string, ctx: Ctx): string {
  const id = languageOf(lang)
  if (!ctx.highlight || !id || id === 'text') return esc(body)
  return highlight(id, body)
    .map(([c, t]) => (c && HL[c] ? `<span class="hl-${HL[c]}">${esc(t)}</span>` : esc(t)))
    .join('')
}

/** URLs a picture may load: web, relative, and data: images */
function safeSrc(src: string): string | undefined {
  const s = src.trim()
  if (/^data:image\/(png|jpe?g|gif|webp|svg\+xml|avif|bmp);/i.test(s)) return s
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(s.replace(/[\u0000- ]/g, ''))?.[1].toLowerCase()
  return !scheme || scheme === 'http' || scheme === 'https' ? s : undefined
}

/** what a link or a picture has in its tag: the address as written (none when it is not to be followed), the title */
interface Target {
  address: string | undefined
  title: string
}

/** the targets of the definitions already written: an address is checked and encoded once, however often it is used */
interface Written {
  marks: Marks
  links: Map<object, Target>
  images: Map<object, Target>
}

function target(def: object | undefined, known: Map<object, Target>, url: string, title: string | undefined, safe: (url: string) => string | undefined): Target {
  let t = def && known.get(def)
  if (t) return t
  const ok = safe(url)
  t = { address: ok === undefined ? undefined : esc(encodeUrl(ok)), title: title ? ` title="${esc(title)}"` : '' }
  if (def) known.set(def, t)
  return t
}

/** (the address is checked as it is meant, after every reference and escape in it was read) */
const linkHref = (href: string) => (href ? safeHref(href) : '')

/** the text of inline nodes without their marks: what a picture's `alt` says */
function plainText(nodes: Inline[]): string {
  let out = ''
  // (a stack of its own: emphasis and pictures may be inside one another any number of times)
  const todo = [...nodes].reverse()
  while (todo.length) {
    const n = todo.pop()!
    if (n.t === 'text' || n.t === 'code') out += n.text
    else if (n.t === 'br') out += '\n'
    else if (n.t === 'note') out += `[^${n.note.label}]`
    else if (n.t === 'math') out += n.display ? `$$${n.tex}$$` : `$${n.tex}$`
    else for (let k = n.children.length - 1; k >= 0; k--) todo.push(n.children[k])
  }
  return out
}

function inlineHtml(nodes: Inline[], written: Written): string {
  let out = ''
  // what is still to be written, the next last: a node, or the end tag of one written
  const todo: (Inline | string)[] = [...nodes].reverse()
  let links = 0
  const around = (open: string, children: Inline[], close: string) => {
    out += open
    todo.push(close)
    for (let k = children.length - 1; k >= 0; k--) todo.push(children[k])
  }
  while (todo.length) {
    const n = todo.pop()!
    if (typeof n === 'string') {
      if (n === '</a>') links--
      out += n
    } else if (n.t === 'text') out += esc(n.text)
    else if (n.t === 'br') out += '<br>\n'
    else if (n.t === 'code') out += `<code>${esc(n.text)}</code>`
    else if (n.t === 'math') out += texMathml(n.tex, n.display)
    else if (n.t === 'note') {
      const k = (written.marks.get(n.note) ?? 0) + 1
      written.marks.set(n.note, k)
      // (no link in a link)
      const id = noteId(n.note)
      out += `<sup class="footnote-ref">${links ? n.note.number : `<a href="#fn-${id}" id="fnref-${id}${k > 1 ? `-${k}` : ''}" data-footnote-ref>${n.note.number}</a>`}</sup>`
    }
    else if (n.t === 'image') {
      const { address, title } = target(n.def, written.images, n.src, n.title, safeSrc)
      const alt = esc(plainText(n.children))
      out += address === undefined ? alt : `<img src="${address}" alt="${alt}"${title}>`
    } else if (n.t === 'link') {
      const { address, title } = target(n.def, written.links, n.href, n.title, linkHref)
      if (address === undefined) around(n.angle ? '&lt;' : '', n.children, n.angle ? '&gt;' : '')
      // (a page cannot have a link in a link)
      else if (links) around('', n.children, '')
      else {
        links++
        around(`<a href="${address}"${title}>`, n.children, '</a>')
      }
    } else around(`<${n.t}>`, n.children, `</${n.t}>`)
  }
  return out
}

function headingHtml(level: number, html: string, ctx: Ctx): string {
  if (!ctx.ids) return `<h${level}>${html}</h${level}>`
  const base =
    html
      .replace(/<annotation\b[\s\S]*?<\/annotation>/g, '')
      .replace(/<sup class="footnote-ref">.*?<\/sup>/g, '')
      .replace(/<[^>]*>/g, '')
      .replace(/&\w+;|&#\d+;/g, '')
      .toLowerCase()
      .replace(/[^\p{L}\p{N}\s_-]/gu, '')
      .trim()
      .replace(/\s+/g, '-') || 'section'
  // `a`, `a-1`… : past those another heading has (`# a-1` among them). Where each name got to is kept, so none is tried twice
  let id = base
  let n = ctx.slugs.get(base) ?? 0
  while (ctx.slugs.has(id)) id = `${base}-${++n}`
  ctx.slugs.set(base, n)
  if (id !== base) ctx.slugs.set(id, 0)
  return `<h${level} id="${esc(id)}">${html}</h${level}>`
}

function codeBlock(block: Block & { t: 'code' }, ctx: Ctx): string {
  const { lang } = block
  // (which diagram or colors, whatever stands around the name: ```{mermaid}, ```{.python})
  const name = lang.replace(/[^\w+#.-]/g, '')
  const body = block.text.slice(0, -1)
  const end = block.text ? '\n' : ''
  const diagram = FENCE_LANG[name]
  if (diagram && ctx.diagrams) {
    try {
      return renderDiagrams(diagram, body)
        .map((d) => `<figure class="md-diagram md-${diagram}">${d.svg}</figure>`)
        .join('\n')
    } catch (e) {
      return (
        `<div class="md-diagram-error"><p>${esc(DIAGRAM_NAME[diagram])} diagram not drawn: ${esc((e as Error).message)}</p>` +
        `<pre><code class="language-${name}">${esc(body)}\n</code></pre></div>`
      )
    }
  }
  // (indented code has no language to color)
  return `<pre><code${lang ? ` class="language-${esc(lang)}"` : ''}>${block.fenced ? codeHtml(body, name, ctx) : esc(body)}${end}</code></pre>`
}

/** `tight`: the blocks of an item in a list without blank lines, whose paragraphs are their text only */
function blocksHtml(blocks: Block[], ctx: Ctx, tight: boolean): string {
  const out: string[] = []
  for (const b of blocks) {
    if (b.t === 'paragraph') out.push(tight ? inlineHtml(b.children, ctx.written) : `<p>${inlineHtml(b.children, ctx.written)}</p>`)
    else if (b.t === 'heading') out.push(headingHtml(b.level, inlineHtml(b.children, ctx.written), ctx))
    else if (b.t === 'rule') out.push('<hr>')
    else if (b.t === 'code') out.push(codeBlock(b, ctx))
    else if (b.t === 'quote') out.push(`<blockquote>\n${blocksHtml(b.children, ctx, false)}\n</blockquote>`)
    else if (b.t === 'list') {
      out.push(b.ordered ? `<ol${b.start !== 1 ? ` start="${b.start}"` : ''}>` : '<ul>')
      for (const item of b.items) {
        const body = blocksHtml(item.children, ctx, b.tight)
        if (item.checked === undefined) out.push(`<li>${body}</li>`)
        else out.push(`<li class="task-list-item"><input type="checkbox" disabled${item.checked ? ' checked' : ''}> ${body}</li>`)
      }
      out.push(b.ordered ? '</ol>' : '</ul>')
    } else {
      const cell = (tag: string, c: Inline[], k: number) => `<${tag}${b.align[k] ? ` style="text-align:${b.align[k]}"` : ''}>${inlineHtml(c, ctx.written)}</${tag}>`
      let html = `<table>\n<thead>\n<tr>${b.head.map((c, k) => cell('th', c, k)).join('')}</tr>\n</thead>`
      if (b.rows.length) html += `\n<tbody>\n${b.rows.map((r) => `<tr>${r.map((c, k) => cell('td', c, k)).join('')}</tr>`).join('\n')}\n</tbody>`
      out.push(html + '\n</table>')
    }
  }
  return out.join('\n')
}

/** what names a footnote in the page: its label, as GitHub has it */
const noteId = (n: NoteText) => esc(encodeUrl(n.label))

/** the footnotes as GitHub has them: a list after the text, each with a way back to its marks */
function notesHtml(notes: NoteText[], ctx: Ctx): string {
  const items = notes.map((n) => {
    const id = noteId(n)
    const back = Array.from({ length: ctx.written.marks.get(n) ?? 0 }, (_, k) => {
      const [more, idx] = k ? [`-${k + 1}`, `${n.number}-${k + 1}`] : ['', String(n.number)]
      return `<a href="#fnref-${id}${more}" class="footnote-backref" data-footnote-backref data-footnote-backref-idx="${idx}" aria-label="Back to reference ${idx}">↩${k ? `<sup class="footnote-ref">${k + 1}</sup>` : ''}</a>`
    }).join(' ')
    const html = blocksHtml(n.blocks, ctx, false)
    // (at the end of its last paragraph)
    const body = n.blocks[n.blocks.length - 1]?.t === 'paragraph' ? `${html.slice(0, -'</p>'.length)} ${back}</p>` : `${html}${html && '\n'}${back}`
    return `<li id="fn-${id}">\n${body}\n</li>`
  })
  return `<section class="footnotes" data-footnotes>\n<ol>\n${items.join('\n')}\n</ol>\n</section>`
}

/** Markdown text → HTML. */
export function markdownToHtml(md: string, opts: MarkdownOptions = {}): string {
  const notes: NoteText[] | undefined = opts.footnotes === false ? undefined : []
  const blocks = parseMarkdown(md, opts.math === false ? false : opts.bracketMath ? 'brackets' : true, notes)
  const ctx: Ctx = { diagrams: opts.diagrams !== false, ids: opts.headingIds !== false, slugs: new Map(), highlight: !!opts.highlight, written: { links: new Map(), images: new Map(), marks: new Map() } }
  // (no heading takes their names)
  for (const n of notes ?? []) for (const name of ['fn-', 'fnref-']) ctx.slugs.set(name + noteId(n), 0)
  const html = blocksHtml(blocks, ctx, false)
  return notes?.length ? `${html}\n${notesHtml(notes, ctx)}` : html
}
