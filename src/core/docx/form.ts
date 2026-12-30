import { kid, kids, num, onOff, type XEl } from '../xml'

/** the fields of a form that have a value and no text of their own (Word's legacy form fields) */
export const FORM_FIELD = /^\s*FORM(CHECKBOX|DROPDOWN)\b/i

/**
 * What a check box or a drop-down list of a form shows, by the data of its field (`w:ffData`), and its size (pt) where
 * the box has one of its own. An entry that is empty, or a list of none, is as wide as Word draws it: five spaces.
 */
export function formShown(instr: string, ff: XEl | undefined): { text: string; sz?: number } | undefined {
  const box = kid(ff, 'checkBox')
  if (box && /^\s*FORMCHECKBOX\b/i.test(instr)) {
    const size = kid(box, 'sizeAuto') ? undefined : num(kid(box, 'size')?.a.val)
    return { text: onOff(kid(box, 'checked') ?? kid(box, 'default')) ? '\u2612' : '\u2610', ...(size && size > 0 && size <= 3276 ? { sz: size / 2 } : {}) }
  }
  const list = kid(ff, 'ddList')
  if (list && /^\s*FORMDROPDOWN\b/i.test(instr)) {
    const text = kids(list, 'listEntry')[num(kid(list, 'result')?.a.val) ?? num(kid(list, 'default')?.a.val) ?? 0]?.a.val
    return { text: text?.trim() ? text.slice(0, 255) : '\u2002'.repeat(5) }
  }
  return undefined
}

const CHANGES: ReadonlySet<string> = new Set(['ins', 'del', 'moveTo', 'moveFrom'])

/**
 * The check boxes and drop-down lists among the runs of the paragraph `p` that are one object of the model each: what
 * each shows, by the mark its result follows (`separate`, else `end`), and the runs they are made of. Not one with
 * text for its result (what another program or a converter wrote is shown), inside the instruction of another field,
 * sharing a run with the marks of another, partly in a tracked change, or with a run that is `hidden` (by whatever
 * makes it so: a style as well).
 */
export function formFields(p: XEl, runs: Iterable<XEl>, paged: (instr: string) => boolean, hidden: (run: XEl) => boolean): { shown: Map<XEl, { text: string; sz?: number }>; runs: Set<XEl> } {
  type Open = { instr: string; ff?: XEl; at?: XEl; marks: XEl[]; from: number; other: number; out: boolean }
  const out = { shown: new Map<XEl, { text: string; sz?: number }>(), runs: new Set<XEl>() }
  const all: XEl[] = []
  const open: Open[] = []
  /** how much was met so far that is no part of such a field */
  let other = 0
  let changes: Map<XEl, string> | undefined
  for (const r of runs) {
    all.push(r)
    if (r.n !== 'r') other++
    else
      for (const c of r.c) {
        const f = open[open.length - 1]
        if (c.n === 'fldChar') {
          if (c.a.fldCharType === 'begin') {
            other++
            open.push({ instr: '', ff: kid(c, 'ffData'), marks: [c], from: all.length - 1, other, out: !!f && (f.out || !f.at || paged(f.instr)) })
          } else if (f) {
            f.marks.push(c)
            if (c.a.fldCharType === 'separate') f.at ??= c
            if (c.a.fldCharType !== 'end') continue
            open.pop()
            const shown = f.out || f.other !== other || f.marks.length > 3 ? undefined : formShown(f.instr, f.ff)
            if (!shown) continue
            const own = all.slice(f.from)
            changes ??= changesOf(p)
            const alone = own.every((x) => changes!.get(x) === changes!.get(own[0]) && !hidden(x) && x.c.every((y) => y.n !== 'fldChar' || f.marks.includes(y)))
            // (what follows in this run is read later: another field that begins there is met then)
            if (!alone) continue
            out.shown.set(f.at ?? c, shown)
            for (const x of own) out.runs.add(x)
          }
        } else if (c.n === 'instrText' || c.n === 'delInstrText') {
          if (f) f.instr += c.t
        } else if (c.n !== 'rPr' && c.n !== 'lastRenderedPageBreak') other++
      }
  }
  return out
}

/** the tracked changes each run of a paragraph is in: what they are and whose */
function changesOf(p: XEl): Map<XEl, string> {
  const out = new Map<XEl, string>()
  const walk = (n: XEl, change: string) => {
    for (const c of n.c) {
      if (c.n === 'r') out.set(c, change)
      else walk(c, CHANGES.has(c.n) ? change + JSON.stringify([c.n, c.a.author]) : change)
    }
  }
  walk(p, '')
  return out
}
