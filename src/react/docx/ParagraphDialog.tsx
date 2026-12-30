import { useState } from 'react'
import { numberText, parseNumber } from '../../core/number-input'
import { useLocale } from '../common/locale'
import { formatNumber, useStrings } from '../strings'
import { DefaultDialog } from '../ui'
import type { ParaShape } from './DocxEditor'

const CM = 72 / 2.54
/** the most Word takes: 22 inches of indent, 1584 pt of space or line height, 132 lines */
const MOST_INDENT = 22 * 2.54
const MOST_PT = 1584
const MOST_LINES = 132

type Special = 'none' | 'first' | 'hanging'
/** what each of the two choices starts with: half an inch, and a line of the usual height */
const FIRST_BY = 36
const USUAL_LINE = { auto: 1, atLeast: 12, exact: 12 }

const specialOf = (first: number): Special => (first < 0 ? 'hanging' : first > 0 ? 'first' : 'none')

/**
 * Indents (cm) and spacing (pt) of the selected paragraphs. A value they do not share is not in `shape`: its field is
 * empty, and left so it stays with each paragraph. `onOk` gets only what was changed.
 */
export function ParagraphDialog({ shape, onOk, onClose }: { shape: Partial<ParaShape>; onOk: (set: Partial<ParaShape>) => void; onClose: () => void }) {
  const t = useStrings()
  const s = t.paragraph
  // (numbers are typed in the viewer's locale, as in the page setup)
  const locale = useLocale()
  const text = (n: number | undefined, unit = 1) => (n === undefined ? '' : numberText(+(n / unit).toFixed(2), locale))
  const [opened] = useState(() => ({
    left: text(shape.left, CM),
    right: text(shape.right, CM),
    special: shape.first === undefined ? '' : specialOf(shape.first),
    by: shape.first ? text(Math.abs(shape.first), CM) : '',
    before: text(shape.before),
    after: text(shape.after),
    rule: shape.rule ?? '',
    // (a number without its kind says nothing)
    line: shape.rule ? text(shape.line) : '',
  }))
  const [now, setNow] = useState(opened)
  const put = (v: Partial<typeof opened>) => setNow((x) => ({ ...x, ...v }))
  const changed = (...keys: (keyof typeof opened)[]) => keys.some((k) => now[k] !== opened[k])

  /** the number of a field when it is from `min` to `max`, else none */
  const read = (v: string, max: number, min = 0) => {
    const n = parseNumber(v, locale)
    return n !== null && n >= min && n <= max ? n : undefined
  }
  const set: Partial<ParaShape> = {}
  const wrong = new Set<keyof typeof opened>()
  const take = (k: 'left' | 'right' | 'before' | 'after', max: number, unit: number) => {
    if (!changed(k)) return
    const n = read(now[k], max)
    if (n === undefined) wrong.add(k)
    else set[k] = n * unit
  }
  take('left', MOST_INDENT, CM)
  take('right', MOST_INDENT, CM)
  take('before', MOST_PT, 1)
  take('after', MOST_PT, 1)
  if (changed('special', 'by')) {
    // (the length as it is, not as it is shown, where only its kind was changed)
    const n = now.special === 'none' ? 0 : now.by && !changed('by') ? Math.abs(shape.first!) : (read(now.by, MOST_INDENT) ?? NaN) * CM
    if (Number.isNaN(n) || !now.special) wrong.add('by')
    else set.first = now.special === 'hanging' ? -n : n
  }
  if (changed('rule', 'line')) {
    // (a line of no height is none)
    const n = now.line && !changed('line') ? shape.line : read(now.line, now.rule === 'auto' ? MOST_LINES : MOST_PT, now.rule === 'auto' ? 0.06 : 0.7)
    if (n === undefined || !now.rule) wrong.add('line')
    else Object.assign(set, { line: n, rule: now.rule })
  }

  const submit = () => {
    if (wrong.size) return
    onClose()
    if (Object.keys(set).length) onOk(set)
  }

  const field = (k: 'left' | 'right' | 'by' | 'before' | 'after' | 'line', label: string, unit: string, disabled = false) => (
    <label className="de-ps-field">
      <span>{label}</span>
      <input
        type={locale ? 'text' : 'number'}
        inputMode="decimal"
        step="any"
        min="0"
        aria-label={s.unit(k === 'line' ? s.lineValue : label, unit)}
        aria-invalid={wrong.has(k) || undefined}
        disabled={disabled}
        value={now[k]}
        onChange={(e) => put({ [k]: e.target.value })}
      />
      <em>{unit}</em>
    </label>
  )

  return (
    <DefaultDialog
      title={s.title}
      className="de-ps"
      onClose={onClose}
      onSubmit={submit}
      keepOnBackdrop={JSON.stringify(now) !== JSON.stringify(opened)}
      actions={[
        { label: t.common.cancel, onClick: onClose },
        { label: t.common.apply, primary: true, submit: true, disabled: wrong.size > 0 },
      ]}
    >
      <div className="de-ps-note">{s.note}</div>

      <div className="de-ps-head">{s.indents}</div>
      <div className="de-ps-grid">
        {field('left', s.left, 'cm')}
        {field('right', s.right, 'cm')}
        <label className="de-ps-field de-ps-wide">
          <span>{s.special}</span>
          <select
            aria-label={s.special}
            value={now.special}
            onChange={(e) => {
              const special = e.target.value as Special
              put({ special, by: special === 'none' ? '' : now.by || opened.by || text(FIRST_BY, CM) })
            }}
          >
            {!opened.special && <option value="" />}
            {(['none', 'first', 'hanging'] as const).map((k) => (
              <option key={k} value={k}>
                {s.specials[k]}
              </option>
            ))}
          </select>
        </label>
        {field('by', s.by, 'cm', !now.special || now.special === 'none')}
      </div>

      <div className="de-ps-head">{s.spacing}</div>
      <div className="de-ps-grid">
        {field('before', s.before, 'pt')}
        {field('after', s.after, 'pt')}
        <label className="de-ps-field de-ps-wide">
          <span>{s.lines}</span>
          <select
            aria-label={s.lines}
            value={now.rule}
            onChange={(e) => {
              const rule = e.target.value as ParaShape['rule']
              // (12 pt is not 12 lines: a number of the other kind is not kept)
              const same = !!now.rule && (now.rule === 'auto') === (rule === 'auto')
              put({ rule, line: same ? now.line : rule === opened.rule ? opened.line : text(rule ? USUAL_LINE[rule] : undefined) })
            }}
          >
            {!opened.rule && <option value="" />}
            {(['auto', 'atLeast', 'exact'] as const).map((k) => (
              <option key={k} value={k}>
                {s.rules[k]}
              </option>
            ))}
          </select>
        </label>
        {field('line', '', now.rule === 'auto' ? s.times : 'pt', !now.rule)}
      </div>

      {wrong.size > 0 && <div className="de-dialog-note de-ps-bad">{s.bad(formatNumber(t, +MOST_INDENT.toFixed(2)))}</div>}
    </DefaultDialog>
  )
}
