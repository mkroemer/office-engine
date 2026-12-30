/**
 * Office Math (OMML) as a MathML tree, to be typeset by the browser. Only for showing: an equation is saved from its own
 * XML. Text of the file goes into token elements only, and every element and attribute name is one written here.
 * (`linear.ts` reads the same elements as a line of text.)
 */
import { kid, kids, type XEl } from '../xml'
import { styled, type Font } from './symbols'
import { cellStyle, enclosed, type MNode, type Side, type Strike } from './tex'

const el = (t: string, k: MNode[], a?: Record<string, string>): MNode => ({ t, k, ...(a ? { a } : {}) })
const tok = (t: string, x: string, a?: Record<string, string>): MNode => ({ t, x, ...(a ? { a } : {}) })
const row = (k: MNode[]): MNode => (k.length === 1 ? k[0] : el('mrow', k))

const on = (e: XEl | undefined) => !!e && e.a.val !== '0' && e.a.val !== 'false' && e.a.val !== 'off'
const chr = (pr: XEl | undefined, name: string, dflt: string) => kid(pr, name)?.a.val ?? dflt

/** the characters of a math run as numbers, names and operators */
function tokens(r: XEl): MNode[] {
  let s = ''
  for (const c of r.c) if (c.n === 't') s += c.t
  // (an element of math has `m:rPr` and the drawing's `a:rPr`, both of the name `rPr`)
  const prs = kids(r, 'rPr')
  if (prs.some((p) => on(kid(p, 'nor')))) return s ? [tok('mtext', s.replace(/^ | $/g, '\u00a0'))] : []
  const val = (name: string) => prs.map((p) => kid(p, name)?.a.val).find(Boolean)
  const font = alphabet(val('scr'), val('sty'))
  const plain = !font && val('sty') === 'p'
  // (a "&" that is not literal marks where the rows of an equation array line up)
  const lit = prs.some((p) => on(kid(p, 'lit')))
  // (the browser only knows `mathvariant="normal"`: another alphabet is written in its own characters)
  if (font) s = Array.from(s, (c) => styled(c, font)).join('')
  return (s.match(plain ? /\p{Nd}+(?:[.,]\p{Nd}+)*|\p{L}[\p{L}\p{M}]*|\s+|./gsu : /\p{Nd}+(?:[.,]\p{Nd}+)*|\p{L}\p{M}*|\s+|./gsu) ?? []).map((t) =>
    /^\p{Nd}/u.test(t) ? tok('mn', t) : /^\p{L}/u.test(t) ? tok('mi', t, plain ? { mathvariant: 'normal' } : undefined) : /^\s/.test(t) ? tok('mtext', '\u00a0') : tok('mo', t, t === '&' && lit ? { form: 'infix' } : undefined),
  )
}

/** the math alphabet of a run's `m:scr` and `m:sty`; undefined for the usual one (italic letters, or upright) */
function alphabet(scr: string | undefined, sty: string | undefined): Font | undefined {
  const bold = sty === 'b' || sty === 'bi'
  if (scr === 'double-struck' || scr === 'monospace') return scr
  if (scr === 'script' || scr === 'fraktur') return bold ? `bold-${scr}` : scr
  if (scr === 'sans-serif') return sty === 'p' ? 'sans-serif' : sty === 'b' ? 'bold-sans-serif' : sty === 'bi' ? 'sans-serif-bold-italic' : 'sans-serif-italic'
  return sty === 'b' ? 'bold' : sty === 'bi' ? 'bold-italic' : undefined
}

const list = (e: XEl | undefined): MNode[] => (e?.c ?? []).flatMap(nodes)
/** the content of the argument `name` of `e`, as one node */
const arg = (e: XEl, name: string): MNode => row(list(kid(e, name)))
const table = (rows: MNode[][]): MNode => el('mtable', rows.map((r) => el('mtr', r.map((c) => el('mtd', [c])))))

const isMark = (n: MNode) => n.t === 'mo' && n.x === '&' && !n.a
/** `n` without the alignment marks inside it (one within a fraction or a function lines nothing up) */
const unmarked = (n: MNode): MNode => (n.k ? { ...n, k: n.k.filter((c) => !isMark(c)).map(unmarked) } : n)

/** the rows of an equation array, split at their marks into columns aligned right and left in turn */
function equations(e: XEl): MNode {
  const rows = kids(e, 'e').map((a) => {
    const cells: MNode[][] = [[]]
    for (const n of list(a)) isMark(n) ? cells.push([]) : cells[cells.length - 1].push(unmarked(n))
    return cells.map(row)
  })
  const n = Math.max(1, ...rows.map((r) => r.length))
  if (n === 1) return table(rows)
  const side = (i: number) => (i % 2 ? 'left' : 'right')
  const trs = rows.map((r) => el('mtr', Array.from({ length: n }, (_, i) => el('mtd', [r[i] ?? row([])], { columnalign: side(i), ...cellStyle(side(i), i, '0em 2em') }))))
  return el('mtable', trs, { columnalign: Array.from({ length: n }, (_, i) => side(i)).join(' '), columnspacing: '0em 2em' })
}

function nodes(e: XEl): MNode[] {
  switch (e.n) {
    case 'r':
      return tokens(e)
    case 'f': {
      const type = kid(kid(e, 'fPr'), 'type')?.a.val
      if (type === 'lin') return [el('mrow', [arg(e, 'num'), tok('mo', '/'), arg(e, 'den')])]
      return [el('mfrac', [arg(e, 'num'), arg(e, 'den')], type === 'noBar' ? { linethickness: '0' } : undefined)]
    }
    case 'sSup':
      return [el('msup', [arg(e, 'e'), arg(e, 'sup')])]
    case 'sSub':
      return [el('msub', [arg(e, 'e'), arg(e, 'sub')])]
    case 'sSubSup':
      return [el('msubsup', [arg(e, 'e'), arg(e, 'sub'), arg(e, 'sup')])]
    case 'sPre':
      return [el('mmultiscripts', [arg(e, 'e'), el('mprescripts', []), arg(e, 'sub'), arg(e, 'sup')])]
    case 'rad': {
      const deg = list(kid(e, 'deg'))
      return [!deg.length || on(kid(kid(e, 'radPr'), 'degHide')) ? el('msqrt', [arg(e, 'e')]) : el('mroot', [arg(e, 'e'), row(deg)])]
    }
    case 'nary': {
      const pr = kid(e, 'naryPr')
      const sign = chr(pr, 'chr', '∫')
      const op = tok('mo', sign, { largeop: 'true' })
      const sub = list(kid(e, 'sub'))
      const sup = list(kid(e, 'sup'))
      // (limits not told where to stand: beside an integral, above and below anything else, as Office has it)
      const loc = kid(pr, 'limLoc')?.a.val
      const beside = loc ? loc === 'subSup' : /^[\u222b-\u2233\u2a0c-\u2a1c]/.test(sign)
      const head =
        sub.length && sup.length ? el(beside ? 'msubsup' : 'munderover', [op, row(sub), row(sup)])
        : sub.length ? el(beside ? 'msub' : 'munder', [op, row(sub)])
        : sup.length ? el(beside ? 'msup' : 'mover', [op, row(sup)])
        : op
      return [el('mrow', [head, arg(e, 'e')])]
    }
    case 'd': {
      const pr = kid(e, 'dPr')
      const fence = (c: string) => (c ? [tok('mo', c, { fence: 'true', stretchy: 'true' })] : [])
      const parts = kids(e, 'e').map((a) => row(list(a)))
      return [el('mrow', [...fence(chr(pr, 'begChr', '(')), ...parts.flatMap((p, i) => (i ? [tok('mo', chr(pr, 'sepChr', '|'), { separator: 'true' }), p] : [p])), ...fence(chr(pr, 'endChr', ')'))])]
    }
    case 'func':
      return [el('mrow', [arg(e, 'fName'), tok('mo', '\u2061'), arg(e, 'e')])]
    case 'acc':
      // (the combining marks OMML names accents by, as the spacing characters that stand over a base)
      return [el('mover', [arg(e, 'e'), tok('mo', ACCENTS[chr(kid(e, 'accPr'), 'chr', '\u0302')] ?? chr(kid(e, 'accPr'), 'chr', '\u0302'))], { accent: 'true' })]
    case 'bar': {
      const under = kid(kid(e, 'barPr'), 'pos')?.a.val !== 'top'
      return [el(under ? 'munder' : 'mover', [arg(e, 'e'), tok('mo', '‾', { stretchy: 'true' })])]
    }
    case 'groupChr': {
      const pr = kid(e, 'groupChrPr')
      const over = kid(pr, 'pos')?.a.val === 'top'
      return [el(over ? 'mover' : 'munder', [arg(e, 'e'), tok('mo', chr(pr, 'chr', '⏟'), { stretchy: 'true' })])]
    }
    case 'limLow':
      return [el('munder', [arg(e, 'e'), arg(e, 'lim')])]
    case 'limUpp':
      return [el('mover', [arg(e, 'e'), arg(e, 'lim')])]
    case 'm':
      return [table(kids(e, 'mr').map((r) => kids(r, 'e').map((a) => row(list(a)))))]
    case 'eqArr':
      return [equations(e)]
    case 'borderBox': {
      const pr = kid(e, 'borderBoxPr')
      const sides = (['top', 'bottom', 'left', 'right'] as Side[]).filter((s) => !on(kid(pr, `hide${s === 'bottom' ? 'Bot' : s[0].toUpperCase() + s.slice(1)}`)))
      const strikes = (['h', 'v', 'bltr', 'tlbr'] as Strike[]).filter((k) => on(kid(pr, `strike${k.toUpperCase()}`)))
      return [enclosed(arg(e, 'e'), sides, strikes)]
    }
    case 'phant': {
      const show = kid(kid(e, 'phantPr'), 'show')
      return [show && !on(show) ? el('mphantom', [arg(e, 'e')]) : arg(e, 'e')]
    }
    default:
      // properties (…Pr) are no content; the rest (oMath, box, …) is what it holds
      return e.n.endsWith('Pr') ? [] : list(e)
  }
}

export const ACCENTS: Record<string, string> = Object.assign(Object.create(null), { '\u0300': '`', '\u0301': '´', '\u0302': '^', '\u0303': '~', '\u0304': '¯', '\u0305': '‾', '\u0306': '˘', '\u0307': '˙', '\u0308': '¨', '\u030c': 'ˇ', '\u20d6': '←', '\u20d7': '→', '\u20e1': '↔' })

/**
 * The equation of a paragraph's item (`a14:m`, or an `mc:AlternateContent` of math and runs) as a `math` element;
 * null when there is nothing in it. Display math (`m:oMathPara`) is marked `displaystyle`.
 */
export function ommlMathml(item: XEl): MNode | null {
  let display = false
  const out: MNode[] = []
  const take = (c: XEl) => {
    if (c.n === 'm') {
      for (const m of c.c) {
        if (m.n === 'oMath') out.push(...list(m))
        else if (m.n === 'oMathPara') {
          display = true
          const lines = kids(m, 'oMath').map(list)
          out.push(...(lines.length > 1 ? [table(lines.map((l) => [row(l)]))] : (lines[0] ?? [])))
        }
      }
    } else if (c.n === 'r' || c.n === 'fld') {
      const text = kid(c, 't')?.t
      if (text) out.push(tok('mtext', text.replace(/^ | $/g, '\u00a0')))
    }
  }
  if (item.n === 'm') take(item)
  else for (const c of item.c) take(c)
  return out.length ? el('math', out, display ? { displaystyle: 'true' } : undefined) : null
}
