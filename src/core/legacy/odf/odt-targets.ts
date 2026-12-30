/**
 * What a link to a place in a text document names: `#Name|outline` (a heading by its text, after its number when it
 * has one), `|table`, `|frame`, `|graphic`, `|ole` and `|region` (a section). A plain `#name` is a bookmark's.
 */
import { type ONode, textContent } from './common'

const KIND = /\|(outline|table|frame|graphic|ole|region)$/

/** whether a link's name (without its "#") is that of a place: a heading, a table, a frame… */
export const namesPlace = (name: string) => KIND.test(name)
const ELEMENT: Record<string, string> = { table: 'table:table', frame: 'draw:frame', graphic: 'draw:frame', ole: 'draw:frame', region: 'text:section' }
const NAME: Record<string, string> = { 'table:table': 'table:name', 'draw:frame': 'draw:name', 'text:section': 'text:name' }
/** what stands in a heading and is not its text */
const ASIDE = new Set(['text:note', 'office:annotation', 'office:annotation-end', 'draw:frame', 'draw:a', 'draw:g', 'draw:custom-shape', 'draw:rect', 'draw:line', 'text:number'])

const spaces = (s: string) => s.replace(/\s+/g, ' ').trim()
const headingText = (n: ONode | string): string => (typeof n === 'string' ? n : ASIDE.has(n.name) ? '' : n.name.startsWith('text:s') || n.name === 'text:tab' || n.name === 'text:line-break' ? textContent(n) : n.kids.map(headingText).join(''))

interface Heading {
  node: ONode
  text: string
  /** where it stands in the outline: the count at each level down to its own */
  number: number[]
}

/**
 * The element each of `targets` (hrefs without their "#") names in `body`; a target that names nothing is not in it.
 * `outline`: the outline style, for where its levels begin.
 */
export function linkTargets(body: ONode, targets: Set<string>, outline?: ONode): Map<string, ONode> {
  const out = new Map<string, ONode>()
  const wanted = [...targets].filter((t) => KIND.test(t))
  if (!wanted.length) return out
  const headings: Heading[] = []
  const named = new Map<string, ONode>()
  const starts = new Map<number, number>()
  for (const l of outline?.kids ?? []) if (typeof l !== 'string') starts.set(Number(l.attrs['text:level']), Number(l.attrs['text:start-value'] ?? 1))
  const count: number[] = []
  // (in document order, without recursion: a file says how deep its elements go)
  const stack: ONode[] = [body]
  while (stack.length) {
    const n = stack.pop()!
    if (n.name === 'text:h') {
      const level = Math.max(1, Math.min(10, Number(n.attrs['text:outline-level'] ?? 1) || 1))
      if (n.attrs['text:is-list-header'] !== 'true') {
        const start = n.attrs['text:start-value']
        const next = start !== undefined ? Number(start) : count[level - 1] === undefined || n.attrs['text:restart-numbering'] === 'true' ? (starts.get(level) ?? 1) : count[level - 1] + 1
        for (let k = 0; k < level - 1; k++) count[k] ??= starts.get(k + 1) ?? 1
        count.length = level - 1
        count.push(next)
      }
      headings.push({ node: n, text: spaces(headingText(n)), number: count.slice(0, level) })
    }
    const name = NAME[n.name]
    if (name && n.attrs[name] !== undefined) {
      const key = `${n.name}\n${n.attrs[name]}`
      if (!named.has(key)) named.set(key, n)
    }
    for (let i = n.kids.length - 1; i >= 0; i--) {
      const k = n.kids[i]
      if (typeof k !== 'string' && k.name !== 'text:tracked-changes') stack.push(k)
    }
  }
  // (looked up once per link: a file may have thousands of headings of one text, and as many links to them)
  const byText = new Map<string, Heading>()
  /** by the text and the end of the number ("1", "2.1"), the first heading that has both */
  const byNumber = new Map<string, Heading>()
  for (const h of headings) {
    if (!byText.has(h.text)) byText.set(h.text, h)
    for (let k = 0; k < h.number.length; k++) {
      const key = `${h.number.slice(k).join('.')}\n${h.text}`
      if (!byNumber.has(key)) byNumber.set(key, h)
    }
  }
  for (const target of wanted) {
    const kind = KIND.exec(target)![1]
    const name = target.slice(0, -kind.length - 1)
    if (kind !== 'outline') {
      const n = named.get(`${ELEMENT[kind]}\n${name}`)
      if (n) out.set(target, n)
      continue
    }
    const text = spaces(name)
    // a heading of just this text, else the text after a number ("2.1.Results", "2.1 Results")
    let found = byText.get(text)
    const m = found ? null : /^((?:\d+\.)*\d+)[.):]?\s*/.exec(text)
    if (m) {
      const rest = text.slice(m[0].length)
      // (of headings with one text, the one the number is that of)
      found = byNumber.get(`${m[1].split('.').map(Number).join('.')}\n${rest}`) ?? byText.get(rest)
    }
    if (found) out.set(target, found.node)
  }
  return out
}

/** the targets of the links of some XML trees that are places in the document */
export function internalLinks(...roots: (ONode | undefined)[]): Set<string> {
  const out = new Set<string>()
  const stack = roots.filter((r): r is ONode => !!r)
  while (stack.length) {
    const n = stack.pop()!
    const href = n.attrs['xlink:href']
    if (href?.startsWith('#')) out.add(href.slice(1))
    for (const k of n.kids) if (typeof k !== 'string') stack.push(k)
  }
  return out
}
