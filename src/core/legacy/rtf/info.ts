/**
 * `\info` and `\*\userprops`: the document's title, author and other properties, and the user's own. Each is the
 * text of a group of its own, in the code page of the file, with `\u` characters. `{\upr{…}{\*\ud{…}}}`, at any
 * depth, stands for what its `\ud` holds: its first group and the braces of both are as if they were not there.
 */
import { type CustomValue, type DocProps, isoDate } from '../props'
import { isLeadByte } from './codepage'
import { BIN, CLOSE, END, HEX, Lexer, OPEN, SYMBOL, TEXT, WORD } from './lexer'
import { TextAcc } from './text'

const FIELDS: Record<string, Exclude<keyof DocProps, 'custom'>> = {
  title: 'title', subject: 'subject', author: 'creator', keywords: 'keywords', doccomm: 'description', category: 'category',
  operator: 'lastModifiedBy', manager: 'manager', company: 'company',
}
const CHARS: Record<string, string> = { par: '\n', line: '\n', tab: '\t', emdash: '—', endash: '–', lquote: '‘', rquote: '’', ldblquote: '“', rdblquote: '”', bullet: '•' }

/**
 * Calls `read` with the first word and the text of every group inside `group` (the rest of a group that has been
 * opened, up to and with its end).
 */
function groups(group: Uint8Array, ansi: number, read: (word: string, text: string, param: number) => void) {
  const lx = new Lexer(group)
  lx.isLead = (c) => isLeadByte(ansi, c)
  let depth = 1
  let uc = [1]
  let skip = 0
  let word = ''
  let param = 0
  let acc = new TextAcc()
  /** of each open brace: whether it is one of a `\upr` or `\ud` group, which counts for nothing */
  const through: boolean[] = [false]
  const opens = (words: string) => {
    let p = lx.pos
    while (p < group.length && (group[p] === 32 || group[p] === 13 || group[p] === 10)) p++
    if ([...words].some((ch, k) => group[p + k] !== ch.charCodeAt(0))) return false
    const after = group[p + words.length] | 32
    return !(after >= 0x61 && after <= 0x7a)
  }
  for (;;) {
    const t = lx.next()
    if (t === END) return
    if (t === OPEN) {
      const transparent = opens('\\upr') || opens('\\*\\ud')
      through.push(transparent)
      uc.push(uc[uc.length - 1])
      if (!transparent) depth++
      skip = 0
    } else if (t === CLOSE) {
      uc.pop()
      skip = 0
      if (through.pop()) continue
      if (depth === 2) {
        if (word) read(word, acc.text(), param)
        word = ''
        acc = new TextAcc()
      }
      if (--depth < 1) return
    } else if (t === WORD) {
      const w = lx.word
      if (w === 'upr') {
        // (the group after it says the same in the file's code page)
        if (lx.next() === OPEN) lx.skipGroup()
      } else if (w === 'ud') continue
      else if (skip) skip--
      else if (depth === 2 && !word) {
        word = w
        param = lx.param
      } else if (w === 'u') {
        acc.str(String.fromCharCode(lx.param & 0xffff))
        skip = uc[uc.length - 1]
      } else if (w === 'uc') uc[uc.length - 1] = Math.max(0, lx.param)
      else if (CHARS[w]) acc.str(CHARS[w])
    } else if (t === SYMBOL) {
      if (lx.word === '*') continue
      if (skip) skip--
      else if (lx.word === '\\' || lx.word === '{' || lx.word === '}') acc.str(lx.word)
      else if (lx.word === '~') acc.str('\u00a0')
    } else if (t === HEX) {
      if (skip) skip--
      else acc.byte(lx.param, ansi)
    } else if (t === TEXT) {
      let s = lx.start
      if (skip) {
        const k = Math.min(skip, lx.end - s)
        s += k
        skip -= k
      }
      for (; s < lx.end; s++) acc.byte(group[s], ansi)
    } else if (t === BIN && skip) skip--
  }
}

export function readInfo(group: Uint8Array, ansi: number): DocProps {
  const out: DocProps = {}
  groups(group, ansi, (word, text) => {
    const key = FIELDS[word]
    if (key) out[key] = text
  })
  // (the times are groups of numbers, `{\creatim\yr2026\mo1\dy15\hr10\min30}`)
  const raw = new TextDecoder('latin1').decode(group)
  for (const [word, key] of [['creatim', 'created'], ['revtim', 'modified']] as const) {
    const words = new RegExp(`\\\\${word}((?:\\s*\\\\[a-z]+\\d*)*)`).exec(raw)?.[1]
    const n = (w: string) => Number(new RegExp(`\\\\${w}(\\d+)`).exec(words ?? '')?.[1] ?? NaN)
    const [y, mo, d, h, min] = [n('yr'), n('mo'), n('dy'), n('hr') || 0, n('min') || 0]
    const two = (v: number) => String(v).padStart(2, '0')
    // ('' for one that is no date: the 31st of February)
    const date = isoDate(`${String(y).padStart(4, '0')}-${two(mo)}-${two(d)}T${two(h)}:${two(min)}:00`)
    if (date) out[key] = date
  }
  return out
}

/** `{\propname …}\proptype30{\staticval …}`, repeated */
export function readUserProps(group: Uint8Array, ansi: number): DocProps {
  const custom: [string, CustomValue][] = []
  let name: string | undefined
  // (the type stands between the two groups, outside both)
  const types = [...new TextDecoder('latin1').decode(group).matchAll(/\\proptype(\d+)/g)].map((m) => Number(m[1]))
  let k = 0
  groups(group, ansi, (word, text) => {
    if (word === 'propname') name = text
    else if (word === 'staticval' && name !== undefined) {
      const type = types[k++]
      const n = Number(text)
      custom.push([name, type === 11 ? n !== 0 : (type === 3 || type === 5) && text.trim() && Number.isFinite(n) ? n : text])
      name = undefined
    }
  })
  return { custom }
}
