/**
 * The formula objects of a text document: MathML, in a part of the package or inline in flat XML, read into the tree
 * the OMML writer takes (`math/omml.ts`), so that Word's equations show and keep them.
 */
import { nodeOmml } from '../../math/omml'
import { ACCENTS } from '../../math/omml-mathml'
import { dict } from '../../dict'
import { BIG_CHARS, INTEGRAL, styled, type Font } from '../../math/symbols'
import type { MNode } from '../../math/tex'
import { decodeWhole } from '../../limits'
import { child, type OdfPackage, type ONode, parseOdfXml, textContent } from './common'

/** how much of a formula is read as one: what is larger or deeper shows as its text */
const MAX_BYTES = 1 << 20
const MAX_DEPTH = 40
const MAX_NODES = 5000
/** big operators of one row that take what follows them as their operand, each inside the one before */
const MAX_BIG = 16

const local = (n: ONode) => (n.name.startsWith('math:') ? n.name.slice(5) : n.name)
const elements = (n: ONode) => n.kids.filter((k): k is ONode => typeof k !== 'string')
const isMath = (n: ONode | undefined) => !!n && local(n) === 'math'

/** the `math` element of a `draw:object`, when it is a formula */
export async function readFormula(pkg: OdfPackage, object: ONode): Promise<ONode | undefined> {
  const inline = elements(object).find(isMath)
  if (inline) return inline
  const href = object.attrs['xlink:href']
  if (!href) return undefined
  try {
    const bytes = await pkg.file({ name: 'draw:object', attrs: { 'xlink:href': `${href.replace(/\/+$/, '')}/content.xml` }, kids: [] })
    if (!bytes || bytes.length > MAX_BYTES) return undefined
    const xml = decodeWhole(new TextDecoder(), bytes, 'A formula', 'of text')
    // (a chart or a drawing is an object too)
    if (!/<(?:[\w.-]+:)?math[\s>]/.test(xml.slice(0, 2000))) return undefined
    const root = parseOdfXml(xml)
    return isMath(root) ? root : undefined
  } catch {
    // (damaged, or nested past what is read)
    return undefined
  }
}

const VARIANTS = new Set<string>(['bold', 'italic', 'bold-italic', 'double-struck', 'script', 'bold-script', 'fraktur', 'bold-fraktur', 'sans-serif', 'bold-sans-serif', 'sans-serif-italic', 'sans-serif-bold-italic', 'monospace'])
/** other characters an accent is written as, as the ones the OMML writer knows */
const ACCENT_CHARS: Record<string, string> = dict({ ...ACCENTS, '\u030a': '˚', 'ˆ': '^', '˜': '~' })
/** what MathML's operator dictionary has as an accent, whether the file says so or not */
const ACCENT_MARKS = new Set([...'^ˇ~´`˙¨˘˚¯‾_→←↔⏞⏟⏜⏝⏠⏡⎴⎵\u20db\u20dc'])
const OPEN = '([{⟨⌈⌊|‖'
const CLOSE = ')]}⟩⌉⌋|‖'

class Reader {
  private count = 0

  node(n: ONode, depth: number): MNode {
    const tag = local(n)
    if (++this.count > MAX_NODES || depth > MAX_DEPTH) throw new RangeError('A formula too large to convert')
    const attrs: Record<string, string> = {}
    for (const [k, v] of Object.entries(n.attrs)) attrs[k.replace(/^math:/, '')] = v
    const a = Object.keys(attrs).length ? { a: attrs } : {}
    if (tag === 'mi' || tag === 'mn' || tag === 'mo' || tag === 'mtext' || tag === 'ms') {
      let x = textContent(n).replace(/[ \t\r\n]+/g, ' ').trim()
      const variant = attrs.mathvariant
      // (the characters of that alphabet: a run of OMML says few of them by a property)
      if (variant && VARIANTS.has(variant) && !(tag === 'mi' && variant === 'italic' && [...x].length === 1)) x = Array.from(x, (c) => styled(c, variant as Font)).join('')
      const t = tag === 'ms' ? 'mtext' : tag
      const big = t === 'mo' && BIG_CHARS.has(x)
      return { t, x, ...a, ...(big ? { n: { op: INTEGRAL.has(x) ? ('side' as const) : ('display' as const) } } : {}) }
    }
    const kids = () => elements(n).filter((k) => local(k) !== 'annotation' && local(k) !== 'annotation-xml').map((k) => this.node(k, depth + 1))
    const row = (k: MNode[]): MNode => (k.length === 1 ? k[0] : this.row(k))
    switch (tag) {
      case 'math':
      case 'mrow':
        return this.row(kids())
      case 'semantics': {
        const first = elements(n)[0]
        return first ? this.node(first, depth + 1) : { t: 'mrow', k: [] }
      }
      case 'maction':
        return kids()[0] ?? { t: 'mrow', k: [] }
      case 'msqrt':
      case 'mtd':
        return { t: tag, k: [row(kids())], ...a }
      case 'mfenced': {
        const open = attrs.open ?? '('
        const close = attrs.close ?? ')'
        const separators = [...(attrs.separators ?? ',').replace(/\s/g, '')]
        const inner = kids().flatMap((k, i): MNode[] => (i && separators.length ? [{ t: 'mo', x: separators[Math.min(i - 1, separators.length - 1)] }, k] : [k]))
        return { t: 'mrow', k: inner, n: { fence: [open, close] } }
      }
      case 'mmultiscripts': {
        const [base, ...rest] = elements(n)
        let out = base ? this.node(base, depth + 1) : { t: 'mrow', k: [] }
        let before = false
        const script = (e: ONode | undefined): MNode => (e && local(e) !== 'none' ? this.node(e, depth + 1) : { t: 'mrow', k: [] })
        const pre: MNode[] = []
        for (let i = 0; i < rest.length; i++) {
          if (local(rest[i]) === 'mprescripts') before = true
          else {
            const [sub, sup] = [script(rest[i]), script(rest[++i])]
            if (before) pre.push({ t: 'msubsup', k: [{ t: 'mrow', k: [] }, sub, sup] })
            else out = { t: 'msubsup', k: [out, sub, sup] }
          }
        }
        return pre.length ? { t: 'mrow', k: [...pre, out] } : out
      }
      case 'none':
        return { t: 'mrow', k: [] }
      case 'mover':
      case 'munder': {
        const k = kids()
        const script = k[1]
        if (script?.t !== 'mo' || !script.x) return { t: tag, k, ...a }
        const written = script.x
        const x = ACCENT_CHARS[written] ?? written
        let mark: MNode = { ...script, x }
        // the two bars that look alike: a file that does not say which stretches has pandoc's, whose \overline is U+00AF
        // and whose \bar is U+203E
        if (x === '¯' || x === '‾') mark = { ...script, x: '¯', a: { ...script.a, stretchy: script.a?.stretchy ?? (x === '¯' ? 'true' : 'false') } }
        // the element says whether it is an accent, else the operator does, else its character
        const said = tag === 'mover' ? 'accent' : 'accentunder'
        const accent = attrs[said] ?? script.a?.accent ?? (ACCENT_MARKS.has(x) ? 'true' : undefined)
        return { t: tag, k: [k[0], mark], ...(accent ? { a: { ...attrs, [said]: accent } } : a) }
      }
      default: {
        const k = kids()
        return k.length || !textContent(n).trim() ? { t: tag, k, ...a } : { t: 'mtext', x: textContent(n).trim() }
      }
    }
  }

  /** a row; one that a pair of brackets holds whole is a delimiter object */
  private row(k: MNode[]): MNode {
    let big = 0
    for (const x of k) {
      const op = x.n?.op ? x : x.k?.[0]?.n?.op ? x.k[0] : undefined
      if (op && ++big > MAX_BIG) op.n = undefined
    }
    const [first, last] = [k[0], k[k.length - 1]]
    const fence = (x: MNode | undefined, set: string) => x?.t === 'mo' && !!x.x && set.includes(x.x) && x.a?.stretchy !== 'false' || (x?.t === 'mo' && x.a?.fence === 'true' && !!x.x && set.includes(x.x))
    // (a bracket that says it stretches and has no partner holds what follows it: pandoc's `cases`)
    const lone = k.length > 1 && first.t === 'mo' && !!first.x && OPEN.includes(first.x) && first.a?.stretchy === 'true' && first.a.form === 'prefix' && !k.slice(1).some((x) => x.t === 'mo' && !!x.x && CLOSE.includes(x.x))
    if (lone) return { t: 'mrow', k: k.slice(1), n: { fence: [first.x!, ''] } }
    if (k.length < 2 || !fence(first, OPEN) || !fence(last, CLOSE)) return { t: 'mrow', k }
    // (the two belong together: nothing between them closes the first)
    let open = 0
    for (let i = 1; i < k.length - 1; i++) {
      const x = k[i]
      if (x.t !== 'mo' || !x.x || x.x === '|' || x.x === '‖') continue
      if (OPEN.includes(x.x)) open++
      else if (CLOSE.includes(x.x) && --open < 0) return { t: 'mrow', k }
    }
    const inner = k.slice(1, -1).map((x) => (x.a?.fence ? { ...x, a: { ...x.a, fence: 'false' } } : x))
    return { t: 'mrow', k: inner, n: { fence: [first.x!, last.x!] } }
  }
}

/** what a formula says of itself in words: what LibreOffice wrote it as, TeX, else its symbols in a row */
function formulaText(math: ONode): string {
  const semantics = child(math, 'semantics') ?? child(math, 'math:semantics')
  const note = semantics && elements(semantics).find((k) => local(k) === 'annotation')
  const tokens = (n: ONode | string, depth: number): string => (typeof n === 'string' ? n : depth > 200 || local(n).startsWith('annotation') ? '' : n.kids.map((k) => tokens(k, depth + 1)).join(''))
  return ((note && textContent(note).trim()) || tokens(math, 0).replace(/\s+/g, ' ').trim()).slice(0, 4000)
}

/** the equation of a `math` element; else its text, for what cannot be made one */
export function formulaXml(math: ONode, lone: boolean): { omml: string } | { text: string } {
  try {
    const omml = nodeOmml(new Reader().node(math, 0), lone && (math.attrs.display ?? math.attrs['math:display']) === 'block')
    if (omml) return { omml }
  } catch (e) {
    if (!(e instanceof RangeError)) throw e
  }
  return { text: formulaText(math) }
}
