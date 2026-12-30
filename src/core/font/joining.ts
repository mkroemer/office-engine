/**
 * Arabic, Syriac and N'Ko letters join: each takes the form (isolated, initial, medial, final) its neighbours ask for,
 * which a font gives by the features `isol`, `init`, `medi` and `fina` of its GSUB table. A shaping engine does this and
 * more (marks, contextual rules); without one these four and the font's ligatures give the letters their forms.
 */

export type JoinForm = 'isol' | 'init' | 'medi' | 'fina'

/** [first, last, …] of the letters that join on both sides, on the side before them only, and of those that make others join (Joining_Type D, R, C of ArabicShaping.txt, Unicode 15.1) */
const DUAL = [0x620, 0x620, 0x626, 0x626, 0x628, 0x628, 0x62a, 0x62e, 0x633, 0x63f, 0x641, 0x647, 0x649, 0x64a, 0x66e, 0x66f, 0x678, 0x687, 0x69a, 0x6bf, 0x6c1, 0x6c2, 0x6cc, 0x6cc, 0x6ce, 0x6ce, 0x6d0, 0x6d1, 0x6fa, 0x6fc, 0x6ff, 0x6ff, 0x712, 0x714, 0x71a, 0x71d, 0x71f, 0x727, 0x729, 0x729, 0x72b, 0x72b, 0x72d, 0x72e, 0x74e, 0x758, 0x75c, 0x76a, 0x76d, 0x770, 0x772, 0x772, 0x775, 0x777, 0x77a, 0x77f, 0x7ca, 0x7ea, 0x841, 0x845, 0x848, 0x848, 0x84a, 0x853, 0x855, 0x855, 0x860, 0x860, 0x862, 0x865, 0x868, 0x868, 0x886, 0x886, 0x889, 0x88d, 0x8a0, 0x8a9, 0x8af, 0x8b0, 0x8b3, 0x8b8, 0x8ba, 0x8c8]
const RIGHT = [0x622, 0x625, 0x627, 0x627, 0x629, 0x629, 0x62f, 0x632, 0x648, 0x648, 0x671, 0x673, 0x675, 0x677, 0x688, 0x699, 0x6c0, 0x6c0, 0x6c3, 0x6cb, 0x6cd, 0x6cd, 0x6cf, 0x6cf, 0x6d2, 0x6d3, 0x6d5, 0x6d5, 0x6ee, 0x6ef, 0x710, 0x710, 0x715, 0x719, 0x71e, 0x71e, 0x728, 0x728, 0x72a, 0x72a, 0x72c, 0x72c, 0x72f, 0x72f, 0x74d, 0x74d, 0x759, 0x75b, 0x76b, 0x76c, 0x771, 0x771, 0x773, 0x774, 0x778, 0x779, 0x840, 0x840, 0x846, 0x847, 0x849, 0x849, 0x854, 0x854, 0x856, 0x858, 0x867, 0x867, 0x869, 0x86a, 0x870, 0x882, 0x88e, 0x88e, 0x8aa, 0x8ac, 0x8ae, 0x8ae, 0x8b1, 0x8b2, 0x8b9, 0x8b9]
const CAUSING = [0x640, 0x640, 0x7fa, 0x7fa, 0x883, 0x885, 0x200d, 0x200d]

const inside = (list: number[], cp: number) => {
  for (let i = 0; i < list.length; i += 2) if (cp >= list[i] && cp <= list[i + 1]) return true
  return false
}

/** the type of a character: 'T' is passed over (marks and what is not drawn), 'U' joins nothing */
function typeOf(cp: number): 'D' | 'R' | 'C' | 'T' | 'U' {
  if (inside(CAUSING, cp)) return 'C'
  if (inside(DUAL, cp)) return 'D'
  if (inside(RIGHT, cp)) return 'R'
  return cp !== 0x200c && /[\p{Mn}\p{Me}\p{Cf}]/u.test(String.fromCodePoint(cp)) ? 'T' : 'U'
}

/** what stands next to a piece of text, before it and after it: the letters of another run its own letters join with */
export type Around = [before: string, after: string]

/**
 * What is around `text.slice(from, to)`: on each side the nearest character that is not passed over, with those that are.
 * `outer`: what is around `text` itself. Nothing where neither side has a letter that joins.
 */
export function around(text: string, from: number, to: number, outer?: Around): Around | undefined {
  let a = from
  let before = ''
  while (a > 0 && !before) if (typeOf(text.charCodeAt(--a)) !== 'T') before = text.slice(a, from)
  if (!before) before = (outer?.[0] ?? '') + text.slice(0, from)
  let b = to
  let after = ''
  while (b < text.length && !after) if (typeOf(text.charCodeAt(b++)) !== 'T') after = text.slice(to, b)
  if (!after) after = text.slice(to) + (outer?.[1] ?? '')
  const joins = (s: string) => /[\u0620-\u08ff\u200d]/.test(s)
  return joins(before) || joins(after) ? [before, after] : undefined
}

/** the form of each joining letter of `text`, by the index (UTF-16) it stands at; null where no letter of it joins */
export function joinForms(text: string, outer?: Around): Map<number, JoinForm> | null {
  if (!/[\u0620-\u08ff]/.test(text)) return null
  if (outer) {
    const whole = joinForms(outer[0] + text + outer[1])
    if (!whole) return null
    const own = new Map<number, JoinForm>()
    for (const [at, form] of whole) if (at >= outer[0].length && at < outer[0].length + text.length) own.set(at - outer[0].length, form)
    return own.size ? own : null
  }
  const out = new Map<number, JoinForm>()
  /** the letter before, passed over what is transparent: whether it joins to what follows it */
  let open = false
  let last = -1
  for (let i = 0; i < text.length; ) {
    const cp = text.codePointAt(i)!
    const t = typeOf(cp)
    if (t !== 'T') {
      const joins = open && (t === 'D' || t === 'R' || t === 'C')
      // (the one before is joined to this one: isolated becomes initial, final becomes medial)
      if (joins && last >= 0) out.set(last, out.get(last) === 'fina' ? 'medi' : 'init')
      if (t === 'D' || t === 'R') out.set(i, joins ? 'fina' : 'isol')
      last = t === 'D' || t === 'R' ? i : -1
      open = t === 'D' || t === 'C'
    }
    i += cp > 0xffff ? 2 : 1
  }
  return out.size ? out : null
}
