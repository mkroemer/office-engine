/**
 * Mermaid: flowchart / graph, sequenceDiagram, classDiagram, stateDiagram, erDiagram, pie, gantt and mindmap.
 * https://mermaid.js.org/intro/syntax-reference.html
 */
import type { GanttTask, TreeNode } from './charts'
import { GraphBuilder, type Dir, type GEdge, type GNode, type Graph, type Head, type NodeStyle, type Rendered, type Section, type Shape } from './graph'
import { renderModel, type Model } from './model'
import { SequenceBuilder, type MsgHead, type PKind } from './sequence'
import { color, DiagramError, labelText, replaceBetween, unMarkdown } from './svg'
import { Undrawn } from './undrawn'
import { dict } from '../dict'

/**
 * How long a Mermaid text, and one statement of it, may be. The statements are read with patterns, many of which
 * take the square of a long run of spaces or dashes to say it is not theirs: a megabyte on one line kept the worker
 * for hours. (Mermaid itself stops at 50 000 characters of text.)
 */
const MAX_TEXT = 500_000
const MAX_STATEMENT = 4000

/** Lines without comments and directives; the front matter title. */
function prepare(src: string): { lines: string[]; nums: number[]; title?: string } {
  if (src.length > MAX_TEXT) throw new DiagramError('The diagram is too large to draw')
  let text = src.replace(/^\ufeff/, '').replace(/\r\n?/g, '\n')
  let title: string | undefined
  const nl = (m: string) => m.replace(/[^\n]/g, '')
  const fm = /^\s*---\n([\s\S]*?)\n---[ \t]*(\n|$)/.exec(text)
  if (fm) {
    title = /^title:\s*(.+)$/m.exec(fm[1])?.[1].trim().replace(/^(["'])(.*)\1$/, '$2')
    text = nl(fm[0]) + text.slice(fm[0].length)
  }
  text = replaceBetween(text, '%%{', '}%%', nl)
  // `nums`: the 1-based line of the source each kept line came from (for error messages)
  const lines: string[] = []
  const nums: number[] = []
  text.split('\n').forEach((l, k) => {
    if (/^\s*%%/.test(l)) return
    if (l.length > MAX_STATEMENT) throw tooLong(k + 1, l)
    lines.push(l)
    nums.push(k + 1)
  })
  return { lines, nums, title }
}

const tooLong = (line: number, what: string) => new DiagramError(`Mermaid, line ${line}: too long to read (${what.length} characters, ${MAX_STATEMENT} at most)`)

/** a statement the reader cannot make sense of */
const bad = (kind: string, line: number, what: string, why = 'cannot read') => new DiagramError(`Mermaid ${kind}, line ${line}: ${why} “${what.replace(/\s+/g, ' ').trim().slice(0, 60)}”`)

/** `l` without a `%%` comment at its end: one after white space, outside quotes */
function uncommented(l: string): string {
  for (let at = l.indexOf('%%'), from = 0, open = false; at >= 0; at = l.indexOf('%%', at + 1)) {
    for (; from < at; from++) if (l[from] === '"') open = !open
    if (!open && at && /\s/.test(l[at - 1])) return l.slice(0, at)
  }
  return l
}

/**
 * Mermaid reads the keywords of these diagrams in any case: `Loop x` and `End` are `loop x` and `end`. Returns the line
 * with the one of `words` it begins with written as the readers look for it. A name that only looks like one (`End` of
 * an ER diagram, `Alt->>B: x`) is left to the caller to tell apart.
 */
function keyword(words: string[]): (l: string) => string {
  const re = new RegExp(`^(?:${words.join('|')})(?![\\w.-])(?=\\s*$|\\s+[^\\s{:<-])`, 'i')
  return (l) => l.replace(re, (w) => words.find((x) => x.toLowerCase() === w.toLowerCase())!)
}

/**
 * The statements of a diagram that is read line by line, each with its line: trimmed, without a comment or a `;` at its
 * end, and without `accTitle` / `accDescr`, which describe the diagram and are no part of the picture. Every one that
 * is left is read by its reader, or is on its list of what changes nothing, or is named under the drawing.
 */
function statements(body: string[], nums: number[], left: Undrawn): { l: string; line: number }[] {
  const out: { l: string; line: number }[] = []
  let inDescr = false
  const trimmed = body.map((raw) => {
    const l = uncommented(raw).trim()
    // (the `;` of `#59;` and `&amp;` is the text's)
    return l.endsWith(';') && !/[#&]#?\w{1,10};$/.test(l) ? l.slice(0, -1).trim() : l
  })
  // (looked for once: no `accDescr {` after it is closed)
  let close = trimmed.length - 1
  while (close >= 0 && !trimmed[close].endsWith('}')) close--
  trimmed.forEach((l, k) => {
    if (inDescr) inDescr = !l.endsWith('}')
    // (one that is never closed takes nothing with it: named, and what follows is read)
    else if (/^accDescr\s*\{/.test(l)) {
      if (l.endsWith('}')) return
      if (k < close) inDescr = true
      else left.unclosed(nums[k], l)
    } else if (l && !/^(?:accTitle|accDescr)\s*:/.test(l)) out.push({ l, line: nums[k] })
  })
  return out
}

/** joins the lines of a quoted string or a `@{ … }` block that goes on over several lines (the line numbers of the joined ones are kept) */
function joinOpen(lines: string[], nums: number[], kind: string): { lines: string[]; nums: number[] } {
  const out: string[] = []
  const on: number[] = []
  for (let k = 0; k < lines.length; k++) {
    let l = lines[k]
    const start = nums[k]
    // (each line read once: what is open after it is what was open before, and what the line opens and closes)
    let q = false
    let brace = 0
    const read = (t: string) => {
      for (let i = 0; i < t.length; i++) {
        if (t[i] === '"') q = !q
        else if (!q && t[i] === '@' && t[i + 1] === '{') brace++
        else if (!q && t[i] === '}' && brace) brace--
      }
    }
    read(l)
    while (q || brace > 0) {
      if (++k >= lines.length) throw bad(kind, start, l, 'unterminated string or block in')
      l += '\n' + lines[k]
      if (l.length > MAX_STATEMENT) throw tooLong(start, l)
      read('\n' + lines[k])
    }
    out.push(l)
    on.push(start)
  }
  return { lines: out, nums: on }
}

export function parseMermaid(src: string): Model {
  const { lines, nums, title } = prepare(src)
  const k = lines.findIndex((l) => l.trim())
  if (k < 0) throw new DiagramError('The diagram is empty')
  const head = lines[k].trim()
  const kw = /^[\w-]+/.exec(head)?.[0] ?? head
  const body = lines.slice(k + 1)
  const bodyNums = nums.slice(k + 1)
  const left = new Undrawn('Mermaid')
  switch (kw) {
    case 'graph':
    case 'flowchart':
    case 'flowchart-elk':
      return { t: 'graph', graph: flowchart(head, body, bodyNums, left, title), left }
    case 'sequenceDiagram':
      return { t: 'sequence', seq: sequence(body, bodyNums, left, title), left }
    case 'classDiagram':
    case 'classDiagram-v2':
      return { t: 'graph', graph: classDiagram(body, bodyNums, left, title), left }
    case 'stateDiagram':
    case 'stateDiagram-v2':
      return { t: 'graph', graph: stateDiagram(body, bodyNums, left, title), left }
    case 'erDiagram':
      return { t: 'graph', graph: erDiagram(body, bodyNums, left, title), left }
    case 'pie':
      return { t: 'pie', pie: pie(head, body, bodyNums, left, title), left }
    case 'gantt':
      return { t: 'gantt', gantt: gantt(body, bodyNums, left, title), left }
    case 'mindmap':
      return { t: 'tree', root: mindmap(body), title }
    default:
      throw new DiagramError(`Mermaid “${kw}” diagrams are not supported yet`)
  }
}

export const renderMermaid = (src: string): Rendered => renderModel(parseMermaid(src))

// ---------------------------------------------------------------- shared

const DIRS: Record<string, Dir> = dict({ TB: 'TB', TD: 'TB', BT: 'BT', LR: 'LR', RL: 'RL' })

/** Mermaid label text: quotes, markdown strings, icons, entities and <br> */
export function mText(raw: string): string {
  let s = raw.trim()
  if (/^".*"$/s.test(s)) s = s.slice(1, -1)
  if (/^`.*`$/s.test(s)) s = unMarkdown(s.slice(1, -1))
  s = s.replace(/\bfa[bkrs]?:fa-[\w-]+\s*/g, '')
  return labelText(s).trim()
}

/** `fill:#f9f,stroke:#333,stroke-width:4px,color:#fff,stroke-dasharray: 5 5` */
function cssStyle(s: string): NodeStyle {
  const st: NodeStyle = {}
  for (const decl of s.split(/,(?![^(]*\))/)) {
    const k = decl.indexOf(':')
    if (k < 0) continue
    const prop = decl.slice(0, k).trim().toLowerCase()
    const v = decl.slice(k + 1).trim().replace(/;$/, '')
    if (prop === 'fill' || prop === 'background') st.fill = color(v)
    else if (prop === 'stroke') st.stroke = color(v)
    else if (prop === 'color') st.color = color(v)
    else if (prop === 'stroke-width') st.sw = Math.min(8, parseFloat(v) || 1)
    else if (prop === 'stroke-dasharray') st.dash = /^[\d.\s]+$/.test(v) ? v : '5 5'
    else if (prop === 'font-weight') st.bold = /bold|[6-9]00/.test(v)
    else if (prop === 'font-style') st.italic = v === 'italic'
  }
  return st
}

const merge = (a: NodeStyle | undefined, b: NodeStyle): NodeStyle => {
  const out: NodeStyle = { ...a }
  for (const [k, v] of Object.entries(b)) if (v !== undefined) (out as Record<string, unknown>)[k] = v
  return out
}

/** the label of a link: |text|, |"a text with | in it"| */
const PIPED = /\|(?:\s*"[^"]*"\s*|[^|]*)\|/y

/** splits at `sep` outside quotes and brackets */
function splitTop(s: string, sep: string, pipes = false): string[] {
  const out: string[] = []
  let depth = 0
  let q = ''
  let cur = ''
  // (`pipes`: the label of a link, |…|, is one thing too; a pipe no other one follows is a character)
  let label = -1
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]
    if (i < label) {
      cur += ch
      continue
    }
    if (q) {
      if (ch === q) q = ''
    } else if (ch === '"' || ch === '`') q = ch
    else if ('([{'.includes(ch)) depth++
    else if (')]}'.includes(ch)) depth = Math.max(0, depth - 1)
    else if (pipes && ch === '|' && !depth) {
      PIPED.lastIndex = i
      if (PIPED.test(s)) label = PIPED.lastIndex
    } else if (ch === sep && !depth) {
      out.push(cur)
      cur = ''
      continue
    }
    cur += ch
  }
  out.push(cur)
  return out
}

// ---------------------------------------------------------------- flowchart

const OPENERS: [string, string[], Shape[]][] = [
  ['(((', [')))'], ['doublecircle']],
  ['((', ['))'], ['circle']],
  ['([', ['])'], ['stadium']],
  ['[[', [']]'], ['subroutine']],
  ['[(', [')]'], ['cylinder']],
  ['{{', ['}}'], ['hexagon']],
  ['[/', ['/]', '\\]'], ['lean-r', 'trap-b']],
  ['[\\', ['\\]', '/]'], ['lean-l', 'trap-t']],
  ['[', [']'], ['rect']],
  ['(', [')'], ['round']],
  ['{', ['}'], ['diamond']],
  ['>', [']'], ['flag']],
]

const NEW_SHAPES: Record<string, Shape> = dict({
  rect: 'rect', rectangle: 'rect', proc: 'rect', process: 'rect', rounded: 'round', event: 'round', stadium: 'stadium', pill: 'stadium', terminal: 'stadium',
  subproc: 'subroutine', subprocess: 'subroutine', subroutine: 'subroutine', 'fr-rect': 'subroutine', cyl: 'cylinder', cylinder: 'cylinder', database: 'cylinder', db: 'cylinder',
  circle: 'circle', circ: 'circle', 'dbl-circ': 'doublecircle', 'double-circle': 'doublecircle', diam: 'diamond', diamond: 'diamond', decision: 'diamond', question: 'diamond',
  hex: 'hexagon', hexagon: 'hexagon', prepare: 'hexagon', 'lean-r': 'lean-r', 'lean-right': 'lean-r', 'in-out': 'lean-r', 'lean-l': 'lean-l', 'lean-left': 'lean-l', 'out-in': 'lean-l',
  'trap-b': 'trap-b', trapezoid: 'trap-b', priority: 'trap-b', 'trap-t': 'trap-t', 'inv-trapezoid': 'trap-t', manual: 'trap-t', odd: 'flag', flag: 'flag', doc: 'note', document: 'note',
  'sm-circ': 'start', start: 'start', 'small-circle': 'start', 'fr-circ': 'end', stop: 'end', 'framed-circle': 'end', fork: 'bar', join: 'bar', text: 'none', 'notch-rect': 'note', card: 'note',
  'f-circ': 'point', junction: 'point',
})

interface FlowCtx {
  b: GraphBuilder
  clusters: string[]
  classes: Map<string, string[]>
  defs: Map<string, NodeStyle>
}

/**
 * What a node id is made of, as mermaid's own lexer has it: no white space, bracket or quote, and nothing that begins
 * an arrow (`--`, `-.`, `->`, `==`), a class (`:::`) or a comment (`%%`). `src/a-b.ts` and `com.example.Foo` are ids.
 */
const ID_PART = String.raw`(?:[\p{L}\p{M}\p{N}_$!#'*+,.?\\/&\x60]|:(?!::)|%(?!%)|-(?=[^>.-]))`
const ID = new RegExp(`^${ID_PART}+`, 'u')
/** `click a.js "https://…"`: a node is named; an arrow or a list (`click & b --> c`) after the word, and the word is the id of one */
const CLICK = new RegExp(String.raw`^(?:click|callback|link)\s+(?!&\s)${ID_PART}`, 'u')
/** the text of a link and the arrow after it, once begun: `text -->`; what follows is a node */
// (the spaces around the text are taken at once: a text ends in none, and after \s+(?!\s) there is one way to go on,
// so `A --` and thousands of spaces is given up at once, not after every split of them)
const linkText = (begin: string, end: string) => new RegExp(String.raw`^\s*([<ox]?)${begin}("[^"]*"|(?:.*?\S)??)(?<!\s(?=\s))\s*(${end})([>ox]?)(?=[\s"]|${ID_PART}|$)`, 'u')
const LINK_TEXTS = [
  // -- text -->, == text ==>, -. text .->: ended by an arrow of its own kind, so `-- a == b -->` is one link
  // (a quoted text may hold any of them, and |)
  linkText(String.raw`--\s+(?!\s)`, '-{2,}'),
  linkText(String.raw`==\s+(?!\s)`, '={2,}'),
  linkText(String.raw`-\.\s+(?!\s)`, String.raw`\.+-`),
  // --text-->, ==text==>, -.text.->: ended by an arrow of its kind that is one for certain, as `A--B--C` are two links.
  // (--x and --o begin an arrow, not a text)
  linkText('--(?![->xo])', '-{3,}|--(?=[>xo])'),
  linkText('==(?![=>xo])', '={3,}|==(?=[>xo])'),
  linkText(String.raw`-\.(?![-.])`, String.raw`\.+-`),
]

/** reads a node at `i`: id, shape and text, `:::class`, `@{…}`; returns its id and the next index */
function readNode(s: string, i: number, ctx: FlowCtx): [string, number] | null {
  while (s[i] === ' ' || s[i] === '\t') i++
  const m = ID.exec(s.slice(i))
  if (!m) return null
  const id = m[0]
  i += id.length
  let patch: Partial<GNode> = {}
  if (s.startsWith('@{', i)) {
    const end = s.indexOf('}', i)
    if (end > 0) {
      const body = s.slice(i + 2, end)
      const shape = /shape\s*:\s*["']?([\w-]+)/.exec(body)?.[1]
      const label = /label\s*:\s*("([^"]*)"|'([^']*)'|[^,]+)/.exec(body)
      if (shape && NEW_SHAPES[shape]) patch.shape = NEW_SHAPES[shape]
      if (label) patch.label = mText(label[2] ?? label[3] ?? label[1])
      i = end + 1
    }
  } else {
    for (const [open, closes, shapes] of OPENERS) {
      if (!s.startsWith(open, i)) continue
      let j = i + open.length
      let text = ''
      while (s[j] === ' ') j++
      if (s[j] === '"') {
        const e = s.indexOf('"', j + 1)
        if (e < 0) break
        text = s.slice(j, e + 1)
        j = e + 1
        while (s[j] === ' ') j++
      }
      let best = -1
      let which = 0
      closes.forEach((c, k) => {
        const at = s.indexOf(c, j)
        if (at >= 0 && (best < 0 || at < best)) {
          best = at
          which = k
        }
      })
      if (best < 0) break
      if (!text) text = s.slice(j, best)
      patch = { label: mText(text), shape: shapes[which] }
      i = best + closes[which].length
      break
    }
  }
  // (`A:::done-->B`: the arrow is none of its name)
  const cls = /^:::(\w+(?:-\w+)*)/.exec(s.slice(i))
  if (cls) {
    ctx.classes.set(id, [...(ctx.classes.get(id) ?? []), cls[1]])
    i += cls[0].length
  }
  if (!ctx.b.isCluster(id)) {
    const n = ctx.b.node(id, patch)
    const cur = ctx.clusters[ctx.clusters.length - 1]
    if (cur !== undefined && cur !== id && (n.cluster === undefined || ctx.clusters.includes(n.cluster))) n.cluster = cur
  }
  return [id, i]
}

const HEAD: Record<string, Head> = dict({ '>': 'arrow', o: 'circle', x: 'cross' })

/** reads an edge at `i` */
function readEdge(s: string, i: number): [Omit<GEdge, 'from' | 'to'> & { id?: string }, number] | null {
  // an edge id: `A e1@--> B`
  const idm = /^\s*([\p{L}\p{N}_-]+)@(?=[-=.~<ox])/u.exec(s.slice(i))
  if (idm) i += idm[0].length
  const rest = s.slice(i)
  let m: RegExpExecArray | null = null
  for (const re of LINK_TEXTS) if ((m = re.exec(rest))) break
  let text: string | undefined
  let tail = ''
  let run = ''
  let head = ''
  if (m) {
    ;[, tail, text, run, head] = m
  } else {
    m = /^\s*(~{3,})/.exec(rest)
    if (m) return [{ line: 'hidden', minlen: 1 }, i + m[0].length]
    // (after a `>` whatever a name begins with may follow: `A-->-b`)
    m = /^\s*([<ox]?)(-{2,}|={2,}|-\.+-)(>|[ox]?(?![-=]))/.exec(rest)
    if (!m) return null
    ;[, tail, run, head] = m
  }
  const dotted = run.includes('.')
  let len = m[0].length
  const pipe = /^\s*\|(?:\s*("[^"]*")\s*|([^|]*))\|/.exec(rest.slice(len))
  if (pipe) {
    text = pipe[1] ?? pipe[2]
    len += pipe[0].length
  }
  // `x` / `o` starting the next node name: only a head when followed by a space or the end
  if ((head === 'x' || head === 'o') && /^[\p{L}\p{N}_]/u.test(rest.slice(len)) && !pipe) {
    head = ''
    len--
  }
  const thick = run.includes('=')
  // the longer the arrow, the more ranks it spans: --> / --- / -.-> are one
  const extra = dotted ? (run.match(/\./g)?.length ?? 1) - 1 : run.length - (head ? 2 : 3)
  return [
    {
      id: idm?.[1],
      label: text !== undefined && text.trim() ? mText(text) : undefined,
      head: HEAD[head] ?? 'none',
      tail: tail === '<' ? 'arrow' : tail === 'o' ? 'circle' : tail === 'x' ? 'cross' : 'none',
      line: thick ? 'thick' : dotted ? 'dashed' : 'solid',
      minlen: 1 + Math.max(0, Math.min(extra, 6)),
    },
    i + len,
  ]
}

function flowchart(head: string, body0: string[], nums0: number[], left: Undrawn, title?: string): Graph {
  left.what = 'Mermaid flowchart'
  const { lines: body, nums } = joinOpen(body0, nums0, 'flowchart')
  const d = /^\w+\s+(\w+)/.exec(head)?.[1]?.toUpperCase()
  const b = new GraphBuilder(DIRS[d ?? 'TB'] ?? 'TB', 'rect')
  const ctx: FlowCtx = { b, clusters: [], classes: new Map(), defs: new Map() }
  const linkStyles: [string, NodeStyle][] = []
  const edgeIds = new Set<string>()
  const statements = body.flatMap((l, k) => splitTop(l, ';', true).map((t) => ({ st: t.trim(), line: nums[k] }))).filter((x) => x.st)
  // a header written on one line: "graph LR; A --> B"
  const inline = splitTop(head, ';', true).slice(1).map((t) => ({ st: t.trim(), line: (nums0[0] ?? 2) - 1 })).filter((x) => x.st)
  let inDescr = false
  const all = [...inline, ...statements]
  let close = all.length - 1
  while (close >= 0 && !all[close].st.endsWith('}')) close--
  for (const [at, { st, line }] of all.entries()) {
    let m: RegExpExecArray | null
    // `accDescr { … }` block: free text
    if (inDescr) {
      if (st.endsWith('}')) inDescr = false
      continue
    }
    if (/^accDescr\s*\{/.test(st)) {
      if (!st.endsWith('}') && at >= close) left.unclosed(line, st)
      else inDescr = !st.endsWith('}')
      continue
    }
    // `e1@{ animate: true }`: properties of an edge id, not drawn
    if ((m = /^([\p{L}\p{N}_-]+)@\{/u.exec(st)) && edgeIds.has(m[1])) continue
    if ((m = /^subgraph\s+([\s\S]*)$/.exec(st))) {
      const rest = m[1].trim()
      let id = rest
      let label = rest
      const br = /^([^\s[]+)\s*\[([\s\S]*)\]$/.exec(rest)
      if (br) {
        id = br[1]
        label = br[2]
      }
      label = mText(label.replace(/^'([\s\S]*)'$/, '$1'))
      id = id.replace(/^(["'])([\s\S]*)\1$/, '$2')
      const parent = ctx.clusters[ctx.clusters.length - 1]
      b.cluster(id, label, parent)
      ctx.clusters.push(id)
      continue
    }
    if (st === 'end') {
      ctx.clusters.pop()
      continue
    }
    if (/^direction\s+\w+$/.test(st)) continue
    if ((m = /^classDef\s+([\w,-]+)\s+(.+)$/.exec(st))) {
      for (const name of m[1].split(',')) ctx.defs.set(name.trim(), merge(ctx.defs.get(name.trim()), cssStyle(m[2])))
      continue
    }
    if ((m = /^class\s+([^\s]+)\s+([\w-]+)$/.exec(st))) {
      for (const id of m[1].split(',')) ctx.classes.set(id.trim(), [...(ctx.classes.get(id.trim()) ?? []), m[2]])
      continue
    }
    if ((m = /^style\s+([^\s]+)\s+(.+)$/.exec(st))) {
      const st2 = cssStyle(m[2])
      for (const id of m[1].split(',')) {
        if (b.isCluster(id)) {
          const c = b.g.clusters.find((x) => x.id === id)!
          c.style = merge(c.style, st2)
        } else b.node(id).style = merge(b.get(id)?.style, st2)
      }
      continue
    }
    if ((m = /^linkStyle\s+([\d,\s]+|default)\s+(.+)$/.exec(st))) {
      linkStyles.push([m[1].trim(), cssStyle(m[2])])
      continue
    }
    // (statements that are not drawn: by their keyword and what follows it, a node that is called `link` is a node)
    if (/^(?:accTitle\s*:|accDescr\b\s*[:{]|(?:click|callback|link)\s+["'])/.test(st) || CLICK.test(st)) continue
    // chain: nodes (& nodes) (edge nodes)*
    let i = 0
    let prev: string[] = []
    let pending: Omit<GEdge, 'from' | 'to'> | null = null
    for (;;) {
      const group: string[] = []
      for (;;) {
        const r = readNode(st, i, ctx)
        if (!r) break
        group.push(r[0])
        i = r[1]
        const amp = /^\s*&\s*/.exec(st.slice(i))
        if (!amp) break
        i += amp[0].length
      }
      // not a node where one must be: a statement that is not understood, or an edge without a target
      if (!group.length) throw bad('flowchart', line, st)
      if (pending) for (const a of prev) for (const z of group) b.edge({ ...pending, from: a, to: z })
      prev = group
      const e = readEdge(st, i)
      if (!e) {
        const left = st.slice(i).trim()
        if (left && !left.startsWith('%%')) throw bad('flowchart', line, left)
        break
      }
      if (e[0].id) edgeIds.add(e[0].id)
      pending = e[0]
      i = e[1]
    }
  }
  // classes
  const def = ctx.defs.get('default')
  for (const n of b.g.nodes) {
    let st = def ? merge(undefined, def) : n.style
    if (def && n.style) st = merge(st, n.style)
    for (const c of ctx.classes.get(n.id) ?? []) st = merge(st, ctx.defs.get(c) ?? {})
    if (st) n.style = st
  }
  for (const c of b.g.clusters) for (const k of ctx.classes.get(c.id) ?? []) c.style = merge(c.style, ctx.defs.get(k) ?? {})
  for (const [which, st] of linkStyles) {
    const ids = which === 'default' ? b.g.edges.map((_, k) => k) : which.split(',').map((x) => Number(x.trim()))
    for (const k of ids) {
      const e = b.g.edges[k]
      if (!e) continue
      if (st.stroke) e.color = st.stroke
      if (st.sw) e.sw = st.sw
      if (st.dash) e.line = 'dashed'
    }
  }
  b.g.title = title
  return b.g
}

// ---------------------------------------------------------------- sequence

const SEQ_ARROWS: [string, boolean, MsgHead, boolean][] = [
  ['<<-->>', true, 'filled', true],
  ['<<->>', false, 'filled', true],
  ['-->>', true, 'filled', false],
  ['->>', false, 'filled', false],
  ['--x', true, 'cross', false],
  ['-x', false, 'cross', false],
  ['--)', true, 'open', false],
  ['-)', false, 'open', false],
  ['-->', true, 'none', false],
  ['->', false, 'none', false],
]

const CSS_COLORS = new Set('aqua black blue brown coral cyan fuchsia gold gray grey green indigo ivory khaki lavender lime magenta maroon navy olive orange orchid pink plum purple red salmon silver tan teal tomato turquoise violet wheat white yellow transparent lightblue lightgreen lightgrey lightgray lightyellow lightpink darkblue darkgreen darkred darkgray darkgrey skyblue steelblue crimson beige azure'.split(' '))

const P_KIND: Record<string, PKind> = dict({ participant: 'participant', actor: 'actor', boundary: 'boundary', control: 'control', entity: 'entity', database: 'database', collections: 'collections', queue: 'queue' })

function sequence(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid sequence diagram'
  const b = new SequenceBuilder()
  b.s.title = title
  /** the blocks that are open, each with the line that opened it */
  const blocks: { box: boolean; line: number; l: string }[] = []
  // the arrow ends the sender's name; what follows it is read by hand (patterns for it take the square of its spaces)
  const arrowRe = new RegExp(`^(.+?)(${SEQ_ARROWS.map(([a]) => a.replace(/[()|]/g, '\\$&')).join('|')})(.*)$`)
  // (a keyword is one only as a word of its own: `opt-api->>DB` is a message)
  const word = (names: string) => new RegExp(`^(${names})(?![\\w.-])\\s*(.*)$`)
  const BLOCK = word('loop|alt|opt|par|par_over|critical|break|rect')
  const ELSE = word('else|and|option')
  const keyed = keyword(['participant', 'actor', 'create', 'destroy', 'autonumber', 'title', 'activate', 'deactivate', 'note', 'box', 'loop', 'alt', 'opt', 'par_over', 'par', 'critical', 'break', 'rect', 'else', 'and', 'option', 'end', 'links', 'link', 'properties', 'details'])
  for (const { l: written, line } of statements(body, nums, left)) {
    let m: RegExpExecArray | null
    const l = arrowRe.test(written) ? written : keyed(written)
    // (`#` begins a comment)
    if (l.startsWith('#')) continue
    // links of an actor's menu and the like: nothing a picture shows
    if (/^(?:links?|properties|details)\s+[^:>]+:/.test(l)) continue
    if ((m = /^(?:create\s+)?(participant|actor)\s+(.+?)(?:@\{(.*)\})?(?:\s+as\s+(.+))?$/.exec(l))) {
      const id = m[2].trim()
      const typ = m[3] ? /"type"\s*:\s*"(\w+)"/.exec(m[3])?.[1] : undefined
      b.participant(id, { kind: P_KIND[typ ?? m[1]] ?? 'participant', label: m[4] ? mText(m[4]) : id })
      continue
    }
    if ((m = /^destroy\s+(.+)$/.exec(l))) {
      b.push({ t: 'destroy', who: m[1].trim() })
      continue
    }
    if ((m = /^autonumber(?:\s+(off)|(?:\s+(\d+(?:\.\d+)?))?(?:\s+(\d+(?:\.\d+)?))?)$/.exec(l))) {
      if (m[1]) b.autonumber('stop')
      else b.autonumber('start', { start: m[2], step: m[3] ? Number(m[3]) : undefined })
      continue
    }
    if ((m = /^title(?![\w.-])\s*:?\s*(.+)$/.exec(l))) {
      b.s.title = mText(m[1])
      continue
    }
    if ((m = /^(activate|deactivate)\s+(.+)$/.exec(l))) {
      b.push({ t: 'act', who: m[2].trim(), on: m[1] === 'activate' })
      continue
    }
    if ((m = /^note\s+(left of|right of|over)\s+([^:]+):(.*)$/i.exec(l))) {
      const pos = m[1].toLowerCase().startsWith('left') ? 'left' : m[1].toLowerCase().startsWith('right') ? 'right' : 'over'
      b.push({ t: 'note', pos, who: m[2].split(',').map((x) => x.trim()), text: mText(m[3]) })
      continue
    }
    if ((m = word('box').exec(l))) {
      blocks.push({ box: true, line, l: written })
      // `box Aqua Title`, `box rgb(1,2,3) Title`, `box transparent Title`, `box Title`
      const c = /^(rgba?\([^)]*\)|#[0-9a-fA-F]{3,8}|[A-Za-z]+)(?:\s+(.*)|$)/.exec(m[2].trim())
      const fill = c && (/^(?:rgb|#)/i.test(c[1]) || CSS_COLORS.has(c[1].toLowerCase())) ? color(c[1]) : undefined
      b.beginBox(mText(fill !== undefined && c ? c[2] ?? '' : m[2]), fill)
      continue
    }
    if ((m = BLOCK.exec(l))) {
      blocks.push({ box: false, line, l: written })
      const kind = m[1] === 'par_over' ? 'par' : m[1]
      b.push({ t: 'block', kind, label: kind === 'rect' ? '' : mText(m[2]), fill: kind === 'rect' ? color(m[2]) : undefined })
      continue
    }
    if ((m = ELSE.exec(l))) {
      // (outside a block there is nothing for it to part)
      if (!blocks.some((x) => !x.box)) left.add(line, written)
      else b.push({ t: 'else', label: mText(m[2]) })
      continue
    }
    if (l === 'end') {
      const open = blocks.pop()
      // (one `end` too many: mermaid refuses the text, here it closes nothing and is named)
      if (!open) left.add(line, written)
      else if (open.box) b.endBox()
      else b.push({ t: 'end' })
      continue
    }
    if ((m = arrowRe.exec(l))) {
      const arrow = SEQ_ARROWS.find(([a]) => a === m![2])!
      let rest = m[3].trim()
      const sign = rest[0] === '+' || rest[0] === '-' ? rest[0] : ''
      if (sign) rest = rest.slice(1).trim()
      const colon = rest.indexOf(':')
      const to = (colon < 0 ? rest : rest.slice(0, colon)).trim()
      if (to && to[0] !== '>') {
        b.push({
          t: 'msg',
          from: m[1].trim(),
          to,
          text: mText(colon < 0 ? '' : rest.slice(colon + 1).replace(/^\s*(?:no)?wrap:/, '')),
          dashed: arrow[1],
          head: arrow[2],
          both: arrow[3],
          activate: sign === '+',
          deactivate: sign === '-',
        })
        continue
      }
    }
    left.add(line, written)
  }
  for (const x of blocks) left.unclosed(x.line, x.l)
  return b.s
}

// ---------------------------------------------------------------- class diagram

interface ClassInfo {
  label?: string
  stereo?: string
  attrs: string[]
  methods: string[]
}

/** `List~int~` → `List<int>`, `Map~String, List~int~~` → `Map<String, List<int>>`; a `~` with no pair stays */
function generic(s: string): string {
  const at: number[] = []
  for (let i = s.indexOf('~'); i >= 0; i = s.indexOf('~', i + 1)) at.push(i)
  if (at.length < 2) return s
  const open: number[] = []
  const out = [...s]
  // (positions of characters, not of code units)
  const index = (i: number) => (/[\ud800-\udfff]/.test(s) ? [...s.slice(0, i)].length : i)
  at.forEach((i, k) => {
    // opens: nothing is open, or a name follows and enough marks are left to close all
    const opens = /[\p{L}\p{N}_>\]]/u.test(s[i - 1] ?? '') && /[\p{L}\p{N}_\[\x60]/u.test(s[i + 1] ?? '') && (!open.length || at.length - k - 1 >= open.length + 1)
    if (opens) open.push(i)
    else if (open.length) {
      out[index(open.pop()!)] = '<'
      out[index(i)] = '>'
    }
  })
  return out.join('')
}

const MARK: Record<string, Head> = dict({ '<|': 'triangle', '|>': 'triangle', '*': 'diamond', o: 'odiamond', '<': 'open', '>': 'open', '()': 'ocircle' })

/** a class as a relation or a member names it: `Duck`, `List~int~`, `` `My Class` `` */
const bare = (name: string) => name.replace(/^`([^`]*)`/, '$1')
const classId = (name: string) => bare(name.replace(/:::[\w-]+$/, '')).replace(/~.*~$/, '')

// (in these, what may be left out takes the white space after it: a run of spaces is shared out one way only)
const CLASS_LINE = /^class\s+(`[^`]*`|[^\s\[\]{}~:<`"]+)(~[^{\[]*~)?\s*(?:\["([^"]*)"\]\s*)?(?::::[\w-]+\s*)?(?:<<([^<>]*)>>\s*)?(\{.*)?$/u
const RELATION = /^(`[^`]*`(?:~[^\s~`"]*~)?|[^\s"`]+?)\s*(?:"([^"]*)"\s*)?(<\||\*|o|<|\(\))?(--|\.\.)(\|>|\*|o|>|\(\))?\s*(?:"([^"]*)"\s*)?(`[^`]*`(?:~[^\s~`"]*~)?(?::::[\w-]+)?|[^\s":`]+(?::::[\w-]+)?)\s*(?::\s*(.*))?$/
const MEMBER_OF = /^(`[^`]*`|[^\s:`"]+)\s*:\s*(.+)$/

function classDiagram(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid class diagram'
  const b = new GraphBuilder('TB', 'rect')
  const info = new Map<string, ClassInfo>()
  const ns: string[] = []
  /** the lines that opened the namespaces, and the body, that are not closed yet */
  const opened: { line: number; l: string }[] = []
  let bodyAt = { line: 0, l: '' }
  const cls = (name: string) => {
    const id = classId(name)
    if (!info.has(id)) info.set(id, { attrs: [], methods: [], label: /~.*~/.test(name) ? generic(bare(name.replace(/:::[\w-]+$/, ''))) : undefined })
    b.node(id, {}, ns[ns.length - 1])
    return info.get(id)!
  }
  const member = (c: ClassInfo, raw: string) => {
    const t = generic(raw.trim())
    if (!t) return
    const st = /^<<(.+)>>$/.exec(t)
    if (st) c.stereo = st[1]
    else if (t.includes('(')) c.methods.push(t.replace(/[$*]$/, ''))
    else c.attrs.push(t.replace(/[$*]$/, ''))
  }
  let inBody: ClassInfo | null = null
  let notes = 0
  for (const { l, line } of statements(body, nums, left)) {
    if (inBody) {
      if (l === '}') inBody = null
      else member(inBody, l)
      continue
    }
    let m: RegExpExecArray | null
    if ((m = /^direction\s+(\w+)$/.exec(l))) {
      b.g.dir = DIRS[m[1].toUpperCase()] ?? 'TB'
      continue
    }
    if ((m = /^namespace\s+([^\s\[{]+)\s*(?:\["([^"]*)"\]\s*)?(?::::[\w-]+\s*)?\{\s*(\})?$/.exec(l))) {
      b.cluster(m[1], m[2] ?? m[1], ns[ns.length - 1])
      if (!m[3]) {
        ns.push(m[1])
        opened.push({ line, l })
      }
      continue
    }
    if (l === '}' && ns.length) {
      ns.pop()
      opened.pop()
      continue
    }
    if ((m = CLASS_LINE.exec(l))) {
      const c = cls(m[1] + (m[2] ?? ''))
      if (m[3]) c.label = m[3]
      if (m[4]) c.stereo = m[4]
      if (m[5]) {
        // `{ +quack() }` on the line, or a body the lines after it fill
        const whole = m[5].endsWith('}')
        member(c, m[5].slice(1, whole ? -1 : undefined))
        if (!whole) {
          inBody = c
          bodyAt = { line, l }
        }
      }
      continue
    }
    if ((m = /^<<([^<>]+)>>\s*(`[^`]*`|\S+)$/.exec(l))) {
      cls(m[2]).stereo = m[1]
      continue
    }
    if ((m = /^note\s+(?:for\s+(`[^`]*`|\S+)\s+)?"(.*)"$/s.exec(l))) {
      const id = `__note${notes++}`
      b.node(id, { label: mText(m[2]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } })
      if (m[1]) b.edge({ from: id, to: classId(m[1]), line: 'dashed', head: 'none' })
      continue
    }
    // styles and links of classes: not drawn (a class of such a name is followed by its arrow or its `:`)
    if (/^(?:classDef|cssClass|click|callback|link|style)\s+(?![-.<*|:(]|o[-.])/.test(l)) continue
    if ((m = RELATION.exec(l))) {
      const [, a, la, ma, kind, mb, lb, z, label] = m
      cls(a)
      cls(z)
      b.edge({
        from: classId(a),
        to: classId(z),
        tail: ma ? MARK[ma] : 'none',
        head: mb ? MARK[mb] : 'none',
        line: kind === '..' ? 'dashed' : 'solid',
        label: label ? mText(label) : undefined,
        tailLabel: la || undefined,
        headLabel: lb || undefined,
      })
      continue
    }
    if ((m = MEMBER_OF.exec(l))) {
      member(cls(m[1]), m[2])
      continue
    }
    left.add(line, l)
  }
  for (const x of inBody ? [...opened, bodyAt] : opened) left.unclosed(x.line, x.l)
  for (const n of b.g.nodes) {
    const c = info.get(n.id)
    if (!c) continue
    const header: string[][] = []
    if (c.stereo) header.push([`«${c.stereo}»`])
    header.push([c.label ?? n.id])
    const sections: Section[] = [{ rows: header, bold: true, center: true }]
    if (c.attrs.length || c.methods.length) sections.push({ rows: c.attrs.map((a) => [a]) }, { rows: c.methods.map((a) => [a]) })
    n.sections = sections
  }
  b.g.title = title
  return b.g
}

// ---------------------------------------------------------------- state diagram

function stateDiagram(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid state diagram'
  const b = new GraphBuilder('TB', 'round')
  const scope: string[] = []
  /** the lines that opened the composite states in `scope` */
  const opened: { line: number; l: string }[] = []
  /** the line that began the note being read */
  let noteAt = { line: 0, l: '' }
  let at0 = { line: 0, l: '' }
  const desc = new Map<string, string[]>()
  const defs = new Map<string, NodeStyle>()
  const classes = new Map<string, string[]>()
  const styles = new Map<string, NodeStyle>()
  let notes = 0
  let noteLines: string[] | null = null
  let noteFor: string | undefined
  let declared: string | undefined
  /** what a new state is in */
  const cur = () => b.inside(scope[scope.length - 1])
  const state = (raw: string, asTarget: boolean): string => {
    let id = raw.trim()
    const cls = /:::([\w-]+)$/.exec(id)
    if (cls) {
      id = id.slice(0, cls.index).trim()
      classes.set(id, [...(classes.get(id) ?? []), cls[1]])
    }
    if (id === '[*]') {
      const sid = `${cur() ?? ''}__${asTarget ? 'end' : 'start'}`
      b.node(sid, { label: '', shape: asTarget ? 'end' : 'start' }, cur())
      return sid
    }
    if (!b.isCluster(id)) b.node(id, {}, cur())
    return id
  }
  const composite = (id: string, label: string) => {
    b.cluster(id, label, cur())
    scope.push(id)
    opened.push(at0)
  }
  const region = () => {
    const c = scope[scope.length - 1]
    // (outside a composite state there is nothing to part)
    if (c !== undefined) b.part(c)
  }
  const note = (text: string, of: string | undefined, id = `__note${notes++}`) => {
    b.node(id, { label: text, shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
    if (of !== undefined) b.edge({ from: of, to: id, line: 'dashed', head: 'none' })
  }
  // (the text of a note keeps what looks like a comment or an end of a statement)
  // (by their line: searching the statements again for each line took the square of a long text)
  const keyed = keyword(['state', 'note', 'direction', 'classDef', 'class', 'style', 'hide', 'scale', 'click'])
  const read = new Map(statements(body, nums, left).map((x) => [x.line, x.l.includes('-->') ? x.l : keyed(x.l)]))
  for (let k = 0; k < body.length; k++) {
    if (noteLines) {
      const t = body[k].trim()
      if (/^end\s*note$/i.test(t)) {
        note(noteLines.join('\n'), noteFor)
        noteLines = null
      } else noteLines.push(t)
      continue
    }
    const line = nums[k]
    const l = read.get(line)
    if (l === undefined) continue
    at0 = { line, l }
    let m: RegExpExecArray | null
    // (`#` begins a comment)
    if (l.startsWith('#')) continue
    if (l === '--') {
      region()
      continue
    }
    if (l === '{' && declared !== undefined) {
      composite(declared, declared)
      declared = undefined
      continue
    }
    declared = undefined
    if ((m = /^direction\s+(\w+)$/.exec(l))) {
      // (the direction of one composite state is not drawn)
      if (!scope.length) b.g.dir = DIRS[m[1].toUpperCase()] ?? 'TB'
      continue
    }
    // what only tunes mermaid's own drawing
    if (/^hide empty description$|^scale\s+\d+\s+width$|^click\s/i.test(l)) continue
    if ((m = /^state\s+(?:"([^"]*)"\s+as\s+)?([^\s{}"<:\[]+)\s*(?:(?:<<|\[\[)(fork|join|choice)(?:>>|\]\])\s*)?(?::::([\w-]+)\s*)?(?:(\{)\s*)?(\})?$/.exec(l))) {
      const [, label, id, kind, cls, open, shut] = m
      if (cls) classes.set(id, [...(classes.get(id) ?? []), cls])
      if (open) {
        composite(id, label ? mText(label) : id)
        if (shut) {
          scope.pop()
          opened.pop()
        }
        continue
      }
      if (!b.isCluster(id)) b.node(id, kind === 'fork' || kind === 'join' ? { shape: 'bar', label: '' } : kind === 'choice' ? { shape: 'diamond', label: '' } : label ? { label: mText(label) } : {}, cur())
      declared = id
      continue
    }
    // `state A : text`, as `A : text`
    if ((m = /^state\s+([^\s{}"<:\[]+)\s*:(?!:)\s*(.+)$/.exec(l))) {
      const id = state(m[1], false)
      desc.set(id, [...(desc.get(id) ?? []), mText(m[2])])
      continue
    }
    // `state "Long name" { … }`: the name is the id too
    if ((m = /^state\s+"([^"]+)"\s*(\{)?$/.exec(l))) {
      if (m[2]) composite(m[1], mText(m[1]))
      else state(m[1], false)
      continue
    }
    if (l === '}') {
      // (one too many: named, as it closes nothing)
      if (scope.pop() === undefined) left.add(line, l)
      opened.pop()
      continue
    }
    if ((m = /^note\s+(left of|right of|over)\s+([^\s:]+)\s*(?::\s*(.*))?$/i.exec(l))) {
      const of = state(m[2], false)
      if (m[3] !== undefined) note(mText(m[3]), of)
      else {
        noteLines = []
        noteFor = of
        noteAt = { line, l }
      }
      continue
    }
    // a note on its own: `note "text" as N`
    if ((m = /^note\s+"([^"]*)"\s+as\s+(\S+)$/i.exec(l))) {
      note(mText(m[1]), undefined, m[2])
      continue
    }
    if ((m = /^classDef\s+([\w,-]+)\s+(.+)$/.exec(l))) {
      for (const name of m[1].split(',')) defs.set(name, merge(defs.get(name), cssStyle(m[2])))
      continue
    }
    if ((m = /^style\s+([^\s]+)\s+(.+)$/.exec(l))) {
      for (const id of m[1].split(',')) styles.set(id, cssStyle(m[2]))
      continue
    }
    const arrow = l.indexOf('-->')
    // (a `:` before the arrow, but for `:::`, begins a description that holds it)
    if (arrow > 0 && !/(?<!:):(?!:)/.test(l.slice(0, arrow))) {
      const rest = l.slice(arrow + 3)
      const colon = /(?<!:):(?!:)/.exec(rest)
      const to = (colon ? rest.slice(0, colon.index) : rest).trim()
      if (to) {
        const a = state(l.slice(0, arrow), false)
        const z = state(to, true)
        const label = colon ? rest.slice(colon.index + 1).trim() : ''
        b.edge({ from: a, to: z, head: 'arrow', label: label ? mText(label) : undefined })
        continue
      }
    }
    if ((m = /^([^\s:]+(?::::[\w-]+)?)\s*:(?!:)\s*(.+)$/.exec(l))) {
      const id = state(m[1], false)
      desc.set(id, [...(desc.get(id) ?? []), mText(m[2])])
      continue
    }
    if ((m = /^class\s+([^\s,]+(?:\s*,\s*[^\s,]+)*)\s+([\w-]+)$/.exec(l))) {
      for (const id of m[1].split(',')) classes.set(id.trim(), [...(classes.get(id.trim()) ?? []), m[2]])
      continue
    }
    if (/^(?:\[\*\]|[^\s:{}"<>\[\]]+)(?::::[\w-]+)?$/.test(l)) {
      state(l, false)
      continue
    }
    left.add(line, l)
  }
  // (the lines of a note that no `end note` closes are in no drawing)
  for (const x of noteLines ? [...opened, noteAt] : opened) left.unclosed(x.line, x.l)
  // a composite state with nothing in it is a state (the innermost first; an empty region of one stays a region)
  for (const c of [...b.g.clusters].reverse()) if (!c.id.includes('\u0000')) b.dissolve(c.id, 'round')
  const styled = (id: string, old: NodeStyle | undefined) => {
    let out = old
    for (const c of classes.get(id) ?? []) out = merge(out, defs.get(c) ?? {})
    const own = styles.get(id)
    return own ? merge(out, own) : out
  }
  for (const n of b.g.nodes) {
    const d = desc.get(n.id)
    if (d && n.shape === 'round') n.sections = [{ rows: [[n.label]], bold: true, center: true }, { rows: d.map((x) => [x]) }]
    n.style = styled(n.id, n.style)
  }
  for (const c of b.g.clusters) {
    // (a composite state described: the description is its title)
    const d = desc.get(c.id)
    if (d) c.label = d.join('\n')
    c.style = styled(c.id, c.style)
  }
  b.g.title = title
  return b.g
}

// ---------------------------------------------------------------- ER diagram

const CARD: Record<string, Head> = dict({ '|o': 'zero-one', 'o|': 'zero-one', '||': 'one', '}o': 'zero-many', 'o{': 'zero-many', '}|': 'one-many', '|{': 'one-many' })
const CARD_WORDS: Record<string, Head> = dict({
  'one or zero': 'zero-one', 'zero or one': 'zero-one', 'one or more': 'one-many', 'one or many': 'one-many', 'many(1)': 'one-many', '1+': 'one-many',
  'zero or more': 'zero-many', 'zero or many': 'zero-many', 'many(0)': 'zero-many', '0+': 'zero-many', 'only one': 'one', '1': 'one',
})

/**
 * An entity where a relation or a block names it: `"Order Item"`, `LINE-ITEM`, `p[Person]`, `PERSON:::big`. A bare
 * name holds no `--` or `..`, which are the relation's (`A||--o{B` needs no space).
 */
const ENTITY = String.raw`(?:"[^"]*"|(?:[\p{L}\p{M}\p{N}_*]|-(?!-)|\.(?![.\-]))+)(?:\[[^\]]*\])?(?::::[\w,-]+)?`

function erDiagram(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid ER diagram'
  /** the lines that opened the subgraphs, and the entity, that are not closed yet */
  const opened: { line: number; l: string }[] = []
  let entityAt = { line: 0, l: '' }
  const b = new GraphBuilder('TB', 'rect')
  const attrs = new Map<string, string[][]>()
  const labels = new Map<string, string>()
  const groups: string[] = []
  let inEntity: string | null = null
  const entity = (raw: string) => {
    let t = raw.trim().replace(/:::[\w,-]+$/, '')
    const alias = /\[\s*"?([^"\]]*)"?\s*\]$/.exec(t)
    if (alias) t = t.slice(0, alias.index).trim()
    const id = t.replace(/^"(.*)"$/, '$1')
    // (a subgraph, which relations may name)
    if (b.isCluster(id)) return id
    if (alias?.[1]) labels.set(id, alias[1])
    b.node(id, {}, groups[groups.length - 1])
    if (!attrs.has(id)) attrs.set(id, [])
    return id
  }
  const words = Object.keys(CARD_WORDS)
    .concat('many', 'one')
    .sort((x, y) => y.length - x.length)
    .map((w) => w.replace(/[()+]/g, '\\$&'))
    .join('|')
  const card = (w: string): Head => CARD_WORDS[w.toLowerCase()] ?? (w.toLowerCase() === 'many' ? 'zero-many' : 'one')
  const symRe = new RegExp(String.raw`^(${ENTITY})\s*(\|o|o\||\|\||\}o|o\{|\}\||\|\{)(--|\.\.|\.-|-\.)(\|o|o\||\|\||\}o|o\{|\}\||\|\{)\s*(${ENTITY})\s*(?::\s*(.*))?$`, 'u')
  const wordRe = new RegExp(String.raw`^(${ENTITY})\s+(${words})\s+(to|optionally to)\s+(${words})\s+(${ENTITY})\s*(?::\s*(.*))?$`, 'iu')
  const alone = new RegExp(`^${ENTITY}$`, 'u')
  /** an attribute: type, name, keys, comment */
  const attribute = (l: string): boolean => {
    // (the spaces after a key are read with the comma or with what follows, never either way: `PK  PK  PK … x`
    // was tried in every split of its spaces)
    const m = /^(\S+)\s+(\S+)((?:(?:\s+|(?<=,))(?:PK|FK|UK)(?:\s*,)?)*)\s*(?:"(.*)")?$/.exec(l)
    if (m) attrs.get(inEntity!)!.push([generic(m[1]), m[2], m[3].replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim(), m[4] ?? ''])
    return !!m
  }
  const keyed = keyword(['direction', 'subgraph', 'end'])
  for (const { l: written, line } of statements(body, nums, left)) {
    let m: RegExpExecArray | null
    // (`End` is an entity where no subgraph is open)
    const l = inEntity !== null || (!groups.length && /^end$/i.test(written)) ? written : keyed(written)
    if (inEntity !== null) {
      if (l === '}') inEntity = null
      else if (!attribute(l)) left.add(line, l)
      continue
    }
    if ((m = /^direction\s+(\w+)$/.exec(l))) {
      // (the direction of one subgraph is not drawn)
      if (!groups.length) b.g.dir = DIRS[m[1].toUpperCase()] ?? 'TB'
      continue
    }
    // colors and classes of entities: not drawn
    if (/^(?:style|classDef|class)\s+[\w,-]+\s+[^\s|{}]/.test(l) && !wordRe.test(l)) continue
    if (/^click\s/.test(l)) continue
    if ((m = /^subgraph\s+(?:"([^"]*)"|([^\s\[]+))\s*(?:\[\s*"?([^"\]]*)"?\s*\])?$/.exec(l))) {
      const id = m[1] ?? m[2]
      b.cluster(id, mText(m[3] ?? id), groups[groups.length - 1])
      groups.push(id)
      opened.push({ line, l })
      continue
    }
    if (l === 'end' && groups.length) {
      groups.pop()
      opened.pop()
      continue
    }
    if ((m = symRe.exec(l))) {
      const a = entity(m[1])
      const z = entity(m[5])
      b.edge({ from: a, to: z, tail: CARD[m[2]], head: CARD[m[4]], line: m[3] === '--' ? 'solid' : 'dashed', label: (m[6] && mText(m[6])) || undefined })
      continue
    }
    if ((m = wordRe.exec(l))) {
      const a = entity(m[1])
      const z = entity(m[5])
      b.edge({ from: a, to: z, tail: card(m[2]), head: card(m[4]), line: m[3].toLowerCase() === 'to' ? 'solid' : 'dashed', label: (m[6] && mText(m[6])) || undefined })
      continue
    }
    // `CAR {`, its attributes on lines of their own, or all on this one
    const open = l.indexOf('{')
    if (open > 0 && alone.test(l.slice(0, open).trim())) {
      inEntity = entity(l.slice(0, open))
      entityAt = { line, l }
      const rest = l.slice(open + 1).trim()
      const whole = rest.endsWith('}')
      const one = (whole ? rest.slice(0, -1) : rest).trim()
      if (one && !attribute(one)) left.add(line, l)
      if (whole) inEntity = null
      continue
    }
    if (alone.test(l)) {
      entity(l)
      continue
    }
    left.add(line, l)
  }
  for (const x of inEntity !== null ? [...opened, entityAt] : opened) left.unclosed(x.line, x.l)
  for (const n of b.g.nodes) {
    const rows = attrs.get(n.id) ?? []
    const shown = rows.map((r) => r.filter((c, k) => k < 2 || c))
    n.sections = [{ rows: [[labels.get(n.id) ?? n.id]], bold: true, center: true }]
    if (rows.length) n.sections.push({ rows: shown })
  }
  b.g.title = title
  return b.g
}

// ---------------------------------------------------------------- pie

function pie(head: string, body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid pie chart'
  let showData = /\bshowData\b/.test(head)
  let t = /\btitle\s+(.+)$/.exec(head)?.[1] ?? title
  const slices: { label: string; value: number }[] = []
  for (const { l, line } of statements(body, nums, left)) {
    let m: RegExpExecArray | null
    if ((m = /^title\s+(.+)$/.exec(l))) t = m[1]
    else if (l === 'showData') showData = true
    else if ((m = /^(["'])((?:(?!\1).)*)\1\s*:\s*([-\d.eE+]+)$/.exec(l))) slices.push({ label: mText(m[2]), value: Number(m[3]) })
    else left.add(line, l)
  }
  return { title: t ? mText(t) : undefined, showData, slices }
}

// ---------------------------------------------------------------- gantt

const UNIT: Record<string, number> = dict({ ms: 1, s: 1e3, m: 60e3, h: 3600e3, d: 864e5, w: 7 * 864e5, M: 30 * 864e5, y: 365 * 864e5 })

/** a date in `fmt` (dayjs-style tokens), UTC */
export function parseDate(s: string, fmt: string): number | undefined {
  s = s.trim()
  if (fmt === 'X') return Number(s) * 1000
  if (fmt === 'x') return Number(s)
  const order: string[] = []
  const re = fmt.replace(/YYYY|YY|MM|M|DD|D|HH|H|mm|ss|SSS|[.*+?^${}()|[\]\\]/g, (t) => {
    if (/^[.*+?^${}()|[\]\\]$/.test(t)) return '\\' + t
    order.push(t)
    return t === 'YYYY' ? '(\\d{4})' : t === 'SSS' ? '(\\d{3})' : t.length === 1 ? '(\\d{1,2})' : '(\\d{2})'
  })
  const m = new RegExp(`^${re}$`).exec(s)
  if (!m) {
    const t = Date.parse(s.length === 10 ? s + 'T00:00:00Z' : s)
    return Number.isFinite(t) ? t : undefined
  }
  const v: Record<string, number> = {}
  order.forEach((t, k) => (v[t[0]] = Number(m[k + 1])))
  const year = v.Y !== undefined ? (order.includes('YY') ? 2000 + v.Y : v.Y) : 1970
  return Date.UTC(year, (v.M ?? 1) - 1, v.D ?? 1, v.H ?? 0, v.m ?? 0, v.s ?? 0, v.S ?? 0)
}

/** the days of the week as `excludes` names them, from Sunday (as `getUTCDay` counts) */
const WEEKDAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday']
/** the days all the tasks of a chart may step over, one by one, for `excludes` */
const MAX_EXCLUDED = 500_000

function gantt(body: string[], nums: number[], left: Undrawn, title?: string) {
  left.what = 'Mermaid Gantt chart'
  let fmt = 'YYYY-MM-DD'
  let t = title
  const sections: { name: string; tasks: GanttTask[] }[] = []
  const byId = new Map<string, GanttTask>()
  let last: GanttTask | undefined
  const today = (() => {
    const d = new Date()
    return Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())
  })()
  // `excludes` / `includes`: days of the week, `weekends`, dates
  const excluded = new Set<string>()
  const included = new Set<string>()
  let weekend = 6
  let inclusive = false
  const off = (at: number) => {
    const day = new Date(at).getUTCDay()
    const date = Math.floor(at / 864e5)
    if (included.has(`d${date}`)) return false
    return excluded.has(WEEKDAYS[day]) || excluded.has(`d${date}`) || (excluded.has('weekends') && (day === weekend % 7 || day === (weekend + 1) % 7))
  }
  let stepped = 0
  /**
   * Where a duration from `start` to `end` ends when the days left out do not count, as mermaid reckons it: each such
   * day in it adds a day. `shown` is where its bar stops, before the days left out that follow it.
   */
  const skip = (start: number, end: number): { end: number; shown: number } => {
    let shown = end
    let out = false
    for (let at = start + 864e5; at <= end; at += 864e5) {
      if (++stepped > MAX_EXCLUDED) throw new DiagramError('The Gantt chart is too large to draw (too many excluded days)')
      if (!out) shown = end
      out = off(at)
      if (out) end += 864e5
    }
    // (the bar stays where it was when days left out moved the end over to the next day that counts)
    return { end, shown }
  }
  const days = (list: string, into: Set<string>) => {
    for (const w of list.toLowerCase().split(/[\s,]+/)) {
      const date = /^\d/.test(w) ? parseDate(w, fmt.toLowerCase() === 'yyyy-mm-dd' ? 'YYYY-MM-DD' : fmt) : undefined
      if (date !== undefined) into.add(`d${Math.floor(date / 864e5)}`)
      else if (w) into.add(w)
    }
  }
  const keyed = keyword(['dateFormat', 'title', 'excludes', 'includes', 'weekend', 'inclusiveEndDates', 'section'])
  for (const { l: written, line } of statements(body, nums, left)) {
    let m: RegExpExecArray | null
    // (with a colon, a line written in another case stays the task it was drawn as)
    const l = written.includes(':') ? written : keyed(written)
    if ((m = /^dateFormat\s+(.+)$/.exec(l))) fmt = m[1].trim()
    else if ((m = /^title\s+(.+)$/.exec(l))) t = m[1]
    else if ((m = /^(excludes|includes)\s+(.+)$/.exec(l))) days(m[2], m[1] === 'excludes' ? excluded : included)
    else if ((m = /^weekend\s+(friday|saturday)$/.exec(l))) weekend = m[1] === 'friday' ? 5 : 6
    else if (l === 'inclusiveEndDates') inclusive = true
    // how mermaid draws its axis and its today line, and what answers a click: keywords to mermaid before the text of
    // a task is looked for, whatever they hold (`todayMarker stroke-width:5px,…` is no task)
    else if (/^(?:(?:axisFormat|tickInterval|todayMarker|displayMode)(?:\s|$)|weekday\s+\w+day$|topAxis$|click\s+\S+\s+(?:href|call)\s)/i.test(l)) continue
    else if ((m = /^section\s+(.*)$/.exec(l))) sections.push({ name: mText(m[1]), tasks: [] })
    else if ((m = /^([^:]+?)\s*:\s*(.+)$/.exec(l))) {
      const name = mText(m[1])
      const parts = m[2].split(',').map((x) => x.trim()).filter(Boolean)
      const task: GanttTask = { name, start: 0, end: 0 }
      while (parts.length && /^(done|active|crit|milestone|vert)$/.test(parts[0])) {
        const tag = parts.shift() as 'done' | 'active' | 'crit' | 'milestone' | 'vert'
        // (a `vert` marker is drawn as a milestone)
        task[tag === 'vert' ? 'milestone' : tag] = true
      }
      let id: string | undefined
      if (parts.length >= 3) id = parts.shift()
      let startRaw: string | undefined
      let endRaw: string | undefined
      if (parts.length >= 2) [startRaw, endRaw] = parts
      else endRaw = parts[0]
      // "id, duration": an id is a word that is not a duration, a date or a dependency
      const startAt = (s: string | undefined): number => {
        if (!s) return last ? last.end : today
        const after = /^after\s+(.+)$/.exec(s)
        if (after) {
          const ends = after[1].split(/\s+/).map((x) => byId.get(x)?.end).filter((x): x is number => x !== undefined)
          return ends.length ? Math.max(...ends) : last ? last.end : today
        }
        return parseDate(s, fmt) ?? (last ? last.end : today)
      }
      if (parts.length === 2 && !/^after\s/.test(startRaw!) && parseDate(startRaw!, fmt) === undefined && !/^\d/.test(startRaw!)) {
        id = startRaw
        startRaw = undefined
      }
      task.start = startAt(startRaw)
      const dur = endRaw && /^([\d.]+)\s*(ms|s|m|h|d|w|M|y)$/.exec(endRaw)
      const until = endRaw && /^until\s+(.+)$/.exec(endRaw)
      if (dur) task.end = task.start + Number(dur[1]) * UNIT[dur[2]]
      else if (until) task.end = byId.get(until[1].trim())?.start ?? task.start
      else if (endRaw) {
        const date = parseDate(endRaw, fmt)
        task.end = date === undefined ? task.start + 864e5 : inclusive ? date + 864e5 : date
      } else task.end = task.start + 864e5
      if (task.milestone) task.end = task.start
      // (a task that ends on a date written YYYY-MM-DD ends there; mermaid counts the days of any other)
      else if (!/^\d{4}-\d{2}-\d{2}$/.test(endRaw ?? '') && excluded.size && Math.abs(task.end) <= 8.64e15) Object.assign(task, skip(task.start, task.end))
      if (id) byId.set(id, task)
      if (!sections.length) sections.push({ name: '', tasks: [] })
      sections[sections.length - 1].tasks.push(task)
      last = task
    } else left.add(line, written)
  }
  // (times of day only: the axis names no date)
  return { title: t ? mText(t) : undefined, sections, timesOnly: !/[YMD]/.test(fmt) }
}

// ---------------------------------------------------------------- mindmap

const TREE_SHAPES: [RegExp, TreeNode['shape']][] = [
  [/^[\w-]*\(\((.*)\)\)$/, 'circle'],
  [/^[\w-]*\)\)(.*)\(\($/, 'cloud'],
  [/^[\w-]*\)(.*)\($/, 'cloud'],
  [/^[\w-]*\{\{(.*)\}\}$/, 'hexagon'],
  [/^[\w-]*\[(.*)\]$/, 'rect'],
  [/^[\w-]*\((.*)\)$/, 'round'],
]

function mindmap(body: string[]): TreeNode {
  const stack: { indent: number; n: TreeNode }[] = []
  let root: TreeNode | undefined
  for (const raw of body) {
    if (!raw.trim()) continue
    const text = raw.trim().replace(/:::[\w\s-]+$/, '').trim()
    if (/^::icon\(/.test(text) || !text) continue
    const indent = raw.replace(/\t/g, '    ').search(/\S/)
    let label = text
    let shape: TreeNode['shape'] = undefined
    for (const [re, sh] of TREE_SHAPES) {
      const m = re.exec(text)
      if (m) {
        label = m[1]
        shape = sh
        break
      }
    }
    const node: TreeNode = { label: mText(label), shape, children: [] }
    if (!root) {
      root = node
      stack.push({ indent, n: node })
      continue
    }
    while (stack.length > 1 && stack[stack.length - 1].indent >= indent) stack.pop()
    stack[stack.length - 1].n.children.push(node)
    stack.push({ indent, n: node })
  }
  if (!root) throw new DiagramError('The mind map is empty')
  return root
}
