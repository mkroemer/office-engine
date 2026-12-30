/** Recursive-descent parser with Excel precedence: `:` > unary +/- > % > ^ > * / > + - > & > comparisons. */
import { FormulaSyntaxError, tokenize, type Token } from './lexer'
import { normalizeRef, type RefAddr } from './refs'
import type { ErrorCode, Value } from './types'
import { FormulaError, MAX_COL, MAX_ROW } from './types'
import type { Val } from './values'

export type BinOp = '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<>' | '<' | '>' | '<=' | '>='

export type Ast =
  | { type: 'num'; value: number }
  | { type: 'str'; value: string }
  | { type: 'bool'; value: boolean }
  | { type: 'err'; code: ErrorCode }
  | { type: 'missing' }
  | { type: 'ref'; ref: RefAddr }
  | { type: 'name'; name: string; sheet?: string }
  | { type: 'array'; rows: Value[][] }
  | { type: 'unary'; op: '-' | '+'; arg: Ast }
  | { type: 'percent'; arg: Ast }
  | { type: 'binary'; op: BinOp; left: Ast; right: Ast }
  | { type: 'range'; left: Ast; right: Ast }
  | { type: 'union'; items: Ast[] }
  | { type: 'call'; name: string; args: Ast[] }
  /** what an expression gives, called as a function: LAMBDA(x, x + 1)(5) */
  | { type: 'invoke'; fn: Ast; args: Ast[] }
  /** a value already computed (never parsed: an argument handed to a function called through a function value) */
  | { type: 'value'; value: Val }

const CMP = new Set(['=', '<>', '<', '>', '<=', '>='])

/** the function a space between two references stands for: the cells both have (the intersection operator) */
export const INTERSECT = ' '

/** functions that give a reference: what a space after them may intersect */
const REF_FUNCTIONS = new Set(['OFFSET', 'INDEX', 'INDIRECT', 'ANCHORARRAY', INTERSECT])

/**
 * How deep the tree of a formula may be. The functions that walk it call themselves: a tree deeper than their stack
 * ends the reading of every formula of the workbook, not of this one. Excel nests 64 functions, and its 8192
 * characters hold 4096 operators.
 */
const MAX_NEST = 256
const MAX_OPS = 4096
/** what is said of a formula with more than `MAX_NEST` */
export const TOO_DEEP = 'nested too deep'

/** an operator a file writes as a function (`@x`: SINGLE(x), `x#`: ANCHORARRAY(x)), and what it applies to: [from, to) of the text */
export interface WrittenOut {
  op: '@' | '#'
  /** where the operator is */
  at: number
  from: number
  to: number
}

const refLike = (a: Ast) => a.type === 'ref' || a.type === 'range' || a.type === 'name' || a.type === 'union' || (a.type === 'call' && REF_FUNCTIONS.has(a.name))

class Parser {
  i = 0
  constructor(
    private readonly toks: Token[],
    /** whether white space came before each token */
    private readonly spaced: boolean[] = [],
    private readonly written?: WrittenOut[],
  ) {}

  /** expressions open inside one another */
  private nest = 0
  /** operators read: each puts what is before it one level down */
  private ops = 0
  private deeper(): void {
    if (++this.ops > MAX_OPS) this.fail('too many operators')
  }

  private peek(): Token | undefined {
    return this.toks[this.i]
  }
  private isOp(...ops: string[]): string | undefined {
    const t = this.toks[this.i]
    return t && t.t === 'op' && ops.includes(t.v) ? t.v : undefined
  }
  private isPunc(p: string): boolean {
    const t = this.toks[this.i]
    return !!t && t.t === 'punc' && t.v === p
  }
  private fail(msg: string): never {
    const t = this.toks[this.i]
    throw new FormulaSyntaxError(msg, t ? t.s : -1)
  }
  private expectPunc(p: string): void {
    if (!this.isPunc(p)) this.fail(`expected '${p}'`)
    this.i++
  }

  expr(): Ast {
    if (++this.nest > MAX_NEST) this.fail(TOO_DEEP)
    let l = this.concat()
    for (let op = this.cmpOp(); op; op = this.cmpOp()) {
      this.i++
      this.deeper()
      l = { type: 'binary', op: op as BinOp, left: l, right: this.concat() }
    }
    this.nest--
    return l
  }
  private cmpOp(): string | undefined {
    const t = this.peek()
    return t && t.t === 'op' && CMP.has(t.v) ? t.v : undefined
  }
  private concat(): Ast {
    let l = this.add()
    while (this.isOp('&')) {
      this.i++
      this.deeper()
      l = { type: 'binary', op: '&', left: l, right: this.add() }
    }
    return l
  }
  private add(): Ast {
    let l = this.mul()
    for (let op = this.isOp('+', '-'); op; op = this.isOp('+', '-')) {
      this.i++
      this.deeper()
      l = { type: 'binary', op: op as BinOp, left: l, right: this.mul() }
    }
    return l
  }
  private mul(): Ast {
    let l = this.pow()
    for (let op = this.isOp('*', '/'); op; op = this.isOp('*', '/')) {
      this.i++
      this.deeper()
      l = { type: 'binary', op: op as BinOp, left: l, right: this.pow() }
    }
    return l
  }
  private pow(): Ast {
    let l = this.postfix()
    while (this.isOp('^')) {
      this.i++
      this.deeper()
      l = { type: 'binary', op: '^', left: l, right: this.postfix() }
    }
    return l
  }
  private postfix(): Ast {
    let x = this.unary()
    while (this.isOp('%')) {
      this.i++
      this.deeper()
      x = { type: 'percent', arg: x }
    }
    return x
  }
  private unary(): Ast {
    const op = this.isOp('-', '+')
    if (op) {
      this.i++
      this.deeper()
      return { type: 'unary', op: op as '-' | '+', arg: this.unary() }
    }
    // @: the one value of a range / array that is the formula's own (a file writes it SINGLE)
    if (this.isOp('@')) {
      const at = this.toks[this.i++]
      this.deeper()
      const from = this.peek()?.s ?? at.e
      const arg = this.unary()
      this.written?.push({ op: '@', at: at.s, from, to: this.toks[this.i - 1].e })
      return { type: 'call', name: 'SINGLE', args: [arg] }
    }
    return this.intersect()
  }
  /** a space between two references: the cells both have (`B2:D4 C1:C9`, `North Q1`) */
  private intersect(): Ast {
    let l = this.range()
    for (;;) {
      const t = this.toks[this.i]
      if (!t || !this.spaced[this.i] || !refLike(l)) return l
      if (!(t.t === 'ref' || t.t === 'name' || t.t === 'func' || (t.t === 'punc' && t.v === '('))) return l
      this.deeper()
      l = { type: 'call', name: INTERSECT, args: [l, this.range()] }
    }
  }
  private range(): Ast {
    let l = this.spilled()
    while (this.isOp(':')) {
      this.i++
      this.deeper()
      l = { type: 'range', left: l, right: this.spilled() }
    }
    return l
  }
  /** x#: all the cells the dynamic array formula in x fills */
  private spilled(): Ast {
    const from = this.peek()?.s ?? 0
    let x = this.primary()
    while (this.isOp('#')) {
      this.written?.push({ op: '#', at: this.toks[this.i].s, from, to: this.toks[this.i - 1].e })
      this.i++
      this.deeper()
      x = { type: 'call', name: 'ANCHORARRAY', args: [x] }
    }
    return x
  }

  private primary(): Ast {
    const t = this.peek()
    if (!t) this.fail('unexpected end of formula')
    this.i++
    switch (t.t) {
      case 'num':
        return { type: 'num', value: t.v }
      case 'str':
        return { type: 'str', value: t.v }
      case 'bool':
        return { type: 'bool', value: t.v }
      case 'err':
        return { type: 'err', code: t.v }
      case 'ref':
        return { type: 'ref', ref: t.ref }
      case 'name':
        return t.sheet === undefined ? { type: 'name', name: t.v } : { type: 'name', name: t.v, sheet: t.sheet }
      case 'func': {
        this.expectPunc('(')
        return this.called({ type: 'call', name: t.v, args: this.args() })
      }
      case 'punc':
        if (t.v === '(') {
          const first = this.expr()
          if (!this.isPunc(',')) {
            this.expectPunc(')')
            return this.called(first)
          }
          const items = [first]
          while (this.isPunc(',')) {
            this.i++
            items.push(this.expr())
          }
          this.expectPunc(')')
          return { type: 'union', items }
        }
        if (t.v === '{') return this.array()
    }
    this.i--
    return this.fail('unexpected token')
  }

  /** `x` followed by arguments is `x` called with them: LAMBDA(…)(1, 2) */
  private called(x: Ast): Ast {
    while (this.isPunc('(')) {
      this.i++
      this.deeper()
      x = { type: 'invoke', fn: x, args: this.args() }
    }
    return x
  }

  private args(): Ast[] {
    const args: Ast[] = []
    if (this.isPunc(')')) {
      this.i++
      return args
    }
    for (;;) {
      args.push(this.isPunc(',') || this.isPunc(')') ? { type: 'missing' } : this.expr())
      if (this.isPunc(')')) {
        this.i++
        return args
      }
      this.expectPunc(',')
    }
  }

  private array(): Ast {
    const rows: Value[][] = [[]]
    for (;;) {
      rows[rows.length - 1].push(this.arrayItem())
      const t = this.peek()
      if (!t || t.t !== 'punc') this.fail('bad array constant')
      this.i++
      if (t.v === '}') break
      if (t.v === ';') rows.push([])
      else if (t.v !== ',') this.fail('bad array constant')
    }
    if (rows.some((r) => r.length !== rows[0].length)) this.fail('array rows differ in length')
    return { type: 'array', rows }
  }
  private arrayItem(): Value {
    const sign = this.isOp('-', '+')
    if (sign) this.i++
    const t = this.peek()
    if (!t) this.fail('bad array constant')
    this.i++
    if (t.t === 'num') return sign === '-' ? -t.v : t.v
    if (sign) this.fail('bad array constant')
    if (t.t === 'str' || t.t === 'bool') return t.v
    if (t.t === 'err') return new FormulaError(t.v)
    this.i--
    return this.fail('bad array constant')
  }
}

/**
 * Parse formula text (OOXML stored form, without '='; a leading '=' is tolerated). Throws FormulaSyntaxError.
 * `written`: gets the operators a file writes as functions, their places counted without the '='.
 */
export function parseFormula(text: string, written?: WrittenOut[]): Ast {
  const src = text.startsWith('=') ? text.slice(1) : text
  const toks: Token[] = []
  const spaced: boolean[] = []
  let space = false
  for (const t of tokenize(src)) {
    if (t.t === 'ws') space = true
    else {
      toks.push(t)
      spaced.push(space)
      space = false
    }
  }
  if (!toks.length) throw new FormulaSyntaxError('empty formula', 0)
  const p = new Parser(toks, spaced, written)
  const ast = p.expr()
  if (p.i < toks.length) throw new FormulaSyntaxError('unexpected token', toks[p.i].s)
  return ast
}

/**
 * `ast`, written for cell A1 (a defined name), as the cell `dr` rows down and `dc` columns right reads it: the relative
 * parts of its references move along, and go round the edge of the sheet, as in Excel. `ast` itself when none moves.
 */
export function movedBy(ast: Ast, dr: number, dc: number): Ast {
  const all = (list: Ast[]) => {
    const out = list.map((a) => movedBy(a, dr, dc))
    return out.some((a, i) => a !== list[i]) ? out : list
  }
  switch (ast.type) {
    case 'ref': {
      const a = ast.ref
      // (a whole column has no rows of its own to move, a whole row no columns)
      const row = (r: number, fixed: boolean) => (fixed || a.kind === 'cols' ? r : (r + dr) % (MAX_ROW + 1))
      const col = (c: number, fixed: boolean) => (fixed || a.kind === 'rows' ? c : (c + dc) % (MAX_COL + 1))
      const b = { ...a, r0: row(a.r0, a.ar0), c0: col(a.c0, a.ac0), r1: row(a.r1, a.ar1), c1: col(a.c1, a.ac1) }
      return b.r0 === a.r0 && b.c0 === a.c0 && b.r1 === a.r1 && b.c1 === a.c1 ? ast : { type: 'ref', ref: normalizeRef(b) }
    }
    case 'unary':
    case 'percent': {
      const arg = movedBy(ast.arg, dr, dc)
      return arg === ast.arg ? ast : { ...ast, arg }
    }
    case 'binary':
    case 'range': {
      const left = movedBy(ast.left, dr, dc)
      const right = movedBy(ast.right, dr, dc)
      return left === ast.left && right === ast.right ? ast : { ...ast, left, right }
    }
    case 'union': {
      const items = all(ast.items)
      return items === ast.items ? ast : { ...ast, items }
    }
    case 'call': {
      const args = all(ast.args)
      return args === ast.args ? ast : { ...ast, args }
    }
    case 'invoke': {
      const fn = movedBy(ast.fn, dr, dc)
      const args = all(ast.args)
      return fn === ast.fn && args === ast.args ? ast : { ...ast, fn, args }
    }
    default:
      return ast
  }
}
