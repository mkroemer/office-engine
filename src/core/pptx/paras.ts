/**
 * The paragraphs of a slide's text: what their items are, and what an edit writes. The editor gives the whole text back,
 * built again from what it models: a paragraph that says what one in the file says is left as the file has it.
 */
import { attrText, clone, isNode, kidOf, local, serialize, textContent, type RChild, type RNode, takenBranch } from '../raw'
import { runsAlone, type XEl, SLIDE_UNDERSTOOD } from '../xml'

/**
 * The items of a paragraph, in order: runs, line breaks, fields, and equations (`a14:m`, or an `mc:AlternateContent`
 * that is more than runs: one item, whole). A reference to a run of a template counts them. (Runs alone in an
 * `mc:AlternateContent` are the paragraph's own.)
 */
function items<T>(kids: T[], name: (c: T) => string, choice: (alt: T) => T[]): T[] {
  return kids.flatMap((c) => {
    const n = name(c)
    if (n === 'r' || n === 'br' || n === 'fld' || n === 'm') return [c]
    if (n !== 'AlternateContent') return []
    const held = choice(c)
    return runsAlone(held.map(name)) ? held.filter((x) => ['r', 'br', 'fld'].includes(name(x))) : [c]
  })
}

const elements = (n: RNode | undefined) => n?.c.filter(isNode) ?? []

/** the items of a paragraph of the file */
export const rawItems = (p: RNode): RNode[] => items(elements(p), (c) => local(c.q), (c) => elements(takenBranch(c, SLIDE_UNDERSTOOD)))

/** the items of a paragraph as read (the tree has already taken a branch of an `mc:AlternateContent`) */
export const readItems = (p: XEl): XEl[] => items(p.c, (c) => c.n, (c) => c.c)

/** an element as what it says: attributes in one order, no white space between elements */
function said(n: RChild): string {
  if (typeof n === 'string') return n.trim() ? n : ''
  const attrs = [...n.a.matchAll(/([\w.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => `${m[1]}=${JSON.stringify(attrText(m[2] ?? m[3] ?? ''))}`)
  return `<${n.q} ${attrs.sort().join(' ')}>${n.c.map(said).join('')}</>`
}

/** properties (`rPr`, `pPr`, `endParaRPr`); none and an empty element are the same */
const props = (n: RNode | undefined) => (!n || (!n.a.trim() && !n.c.some(isNode)) ? '' : said({ ...n, q: '' }))

const textOf = (c: RNode) => {
  const t = kidOf(c, 't')
  return t ? textContent(t) : ''
}

/**
 * What a paragraph says: runs of the same properties count as one, a field is all it says, an equation is all its bytes
 */
function key(p: RNode): string {
  const out: [string, string, string?][] = []
  for (const c of rawItems(p)) {
    const l = local(c.q)
    if (l === 'r') {
      const text = textOf(c)
      const sig = props(kidOf(c, 'rPr'))
      const last = out[out.length - 1]
      if (!text) continue
      if (last?.[0] === 'r' && last[1] === sig) last[2] += text
      else out.push(['r', sig, text])
    } else if (l === 'br') out.push(['br', props(kidOf(c, 'rPr'))])
    else if (l === 'fld') out.push(['fld', said(c)])
    else out.push(['eq', serialize(c)])
  }
  return JSON.stringify([props(kidOf(p, 'pPr')), props(kidOf(p, 'endParaRPr')), out])
}

/** for each of `built` the paragraph of `cur` that says the same, or -1: in order, each at most once */
function align(cur: string[], built: string[]): number[] {
  const out = built.map(() => -1)
  let head = 0
  while (head < cur.length && head < built.length && cur[head] === built[head]) (out[head] = head), head++
  let tail = 0
  while (tail < cur.length - head && tail < built.length - head && cur[cur.length - 1 - tail] === built[built.length - 1 - tail]) {
    out[built.length - 1 - tail] = cur.length - 1 - tail
    tail++
  }
  // between the two: the next one that says the same, after the last one taken
  const at = new Map<string, number[]>()
  for (let j = cur.length - tail - 1; j >= head; j--) (at.get(cur[j]) ?? at.set(cur[j], []).get(cur[j])!).push(j)
  let last = head - 1
  for (let i = head; i < built.length - tail; i++) {
    const list = at.get(built[i])
    while (list?.length && list[list.length - 1] <= last) list.pop()
    if (list?.length) out[i] = last = list.pop()!
  }
  return out
}

/**
 * What to write for the paragraphs `built` from an edit, the text having had `cur`. `template(i)`: the paragraph of the
 * text as it was before it was edited that `built[i]` was made from, which an undo inside the text gives back.
 */
export function keepParas(cur: RNode[], built: RNode[], template: (i: number) => RNode | undefined): RNode[] {
  // (most paragraphs are written as they are read: what one says is worked out once for those that are the same XML)
  const known = new Map<string, string>()
  const says = (p: RNode) => {
    const xml = serialize(p)
    let k = known.get(xml)
    if (k === undefined) known.set(xml, (k = key(p)))
    return k
  }
  const match = align(cur.map(says), built.map(says))
  return built.map((p, i) => {
    if (match[i] >= 0) return cur[match[i]]
    const t = template(i)
    return t && says(t) === says(p) ? clone(t) : p
  })
}
