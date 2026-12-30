import { useEffect, useRef, useState } from 'react'
import { wholeLook } from '../../core/docx/scripts'
import type { Block, DocxMeta, HFKind, HFLine, HFSet, Inline } from '../../core/docx/types'
import { FIELD_TOKEN } from '../../core/docx/hf-lines'
import { useStrings, type Strings } from '../strings'
import { numberText, parseNumber } from '../../core/number-input'
import { useLocale } from '../common/locale'
import { DefaultDialog } from '../ui'

const KINDS: { k: HFKind }[] = [{ k: 'header' }, { k: 'footer' }, { k: 'firstHeader' }, { k: 'firstFooter' }]

/** quick page numbers: where, and how (the "Page 1 of 5" text in the UI's language) */
const numbers = (t: Strings): { label: string; k: HFKind; line: HFLine }[] => [
  { label: t.headerFooter.bottomCenter, k: 'footer', line: { text: '{PAGE}', align: 'center' } },
  { label: t.headerFooter.bottomRight, k: 'footer', line: { text: '{PAGE}', align: 'right' } },
  { label: t.headerFooter.bottomPageOf, k: 'footer', line: { text: t.headerFooter.pageOfText, align: 'center' } },
  // Vietnamese documents: "Trang" is "Page"
  { label: t.headerFooter.bottomVietnamese, k: 'footer', line: { text: 'Trang {PAGE}/{NUMPAGES}', align: 'center' } },
  { label: t.headerFooter.topRight, k: 'header', line: { text: '{PAGE}', align: 'right' } },
]

interface Part {
  text: string
  /** of the alignment, bold and size: undefined ('' for a size) where the lines differ, or have one that is not offered */
  align?: 'left' | 'center' | 'right'
  b?: boolean
  sz: string
  /** the alignment goes to every line, also where it is the one shown (a preset's) */
  aligned?: boolean
  /** holds pictures, tables, shapes or equations the dialog can't show: they stay */
  rich: boolean
  /** the fields of the part, as its text shows them */
  tokens: string[]
}

/**
 * The tokens typed in `text` that stand for no field of the part, so that they are written as text. `{PAGE}` and
 * `{NUMPAGES}` add a page number whatever the part had.
 */
export const strayTokens = (text: string, tokens: string[]): string[] =>
  [...new Set(text.match(new RegExp(FIELD_TOKEN, 'g')) ?? [])].filter((x) => x !== '{PAGE}' && x !== '{NUMPAGES}' && !tokens.includes(x))

/** what all of `xs` are, if they are the same */
const common = <T,>(xs: T[]): T | undefined => (xs.every((x) => x === xs[0]) ? xs[0] : undefined)

/** the editable form of a header / footer as converted for display; its size as typed in `locale` */
export function partOf(blocks: Block[] | undefined, locale?: string): Part {
  const paras = (blocks ?? []).filter((b) => b.t === 'p')
  const rich = (blocks ?? []).some((b) => b.t !== 'p' || b.runs.some((r) => r.t !== 'text' && r.t !== 'field' && !(r.t === 'ref' && r.ptab) && !r.fi))
  // (the text is what the part's reading found, a page break makes no line; each field is a token it gave: see `partLines`)
  const lines = paras.flatMap((p) => (p.line === undefined ? [] : [p.line]))
  const tokens = [...new Set(paras.flatMap((p) => p.runs.flatMap((r: Inline) => (r.fi?.[1] ? [r.fi[1]] : []))))]
  // the look is that of the lines with text, or of an empty part's first
  const looks = (p: (typeof paras)[number]) => p.runs.flatMap((r) => ((r.t === 'text' && r.text.trim()) || r.t === 'field' ? [wholeLook(r.s)] : []))
  const written = paras.filter((p) => looks(p).length)
  const all = written.flatMap(looks)
  const align = common(
    (written.length ? written : paras.slice(0, 1)).map((p) => {
      // (a right-to-left paragraph of no alignment of its own begins at the right)
      const side = p.ps.align ?? (p.ps.bidi ? 'right' : 'left')
      return side === 'left' || side === 'center' || side === 'right' ? side : undefined
    }),
  )
  const sz = common(all.map((s) => s.sz))
  // trailing empty lines carry nothing
  while (lines.length && !lines[lines.length - 1].trim()) lines.pop()
  return { text: lines.join('\n'), align: paras.length ? align : 'left', b: all.length ? common(all.map((s) => !!s.b)) : false, sz: sz ? numberText(sz, locale) : '', rich, tokens }
}

/**
 * The lines of a part, with what of their look was changed from `was`, and nothing of the rest. The size is read in
 * `locale`; an empty one takes the size away, one that is not a number from 4 up changes nothing
 */
const linesOf = (p: Part, was: Part, locale?: string): HFLine[] => {
  const n = parseNumber(p.sz, locale)
  const sz = p.sz === was.sz ? undefined : !p.sz.trim() ? 0 : n !== null && n >= 4 ? n : undefined
  const look = { ...(p.align && (p.aligned || p.align !== was.align) ? { align: p.align } : {}), ...(p.b !== was.b ? { b: !!p.b } : {}), ...(sz !== undefined ? { sz } : {}) }
  // (all of the text deleted empties the part, what the dialog does not show too: there is no other way to take that out)
  return p.text.trim() || !was.text.trim() ? p.text.split('\n').map((text) => ({ text, ...look })) : []
}

/**
 * Headers and footers of the document: text (a line per paragraph), alignment, bold, size, page number / page count,
 * a different first page. `onOk` gets only the parts that changed. `done`: nothing can be typed any more, what was is
 * applied.
 */
export function HeaderFooterDialog({ meta, focus, done, onOk, onClose }: { meta: DocxMeta; focus?: HFKind; done?: boolean; onOk: (set: HFSet) => void; onClose: () => void }) {
  const t = useStrings()
  const NUMBERS = numbers(t)
  const locale = useLocale()
  const init = useRef(Object.fromEntries(KINDS.map(({ k }) => [k, partOf(meta[k], locale)])) as Record<HFKind, Part>)
  const [parts, setParts] = useState(init.current)
  const [first, setFirst] = useState(!!meta.titlePg)
  const [active, setActive] = useState<HFKind>(focus && (first || !focus.startsWith('first')) ? focus : 'header')
  const area = useRef<HTMLTextAreaElement>(null)
  useEffect(() => area.current?.focus(), [active])

  const cur = parts[active]
  const put = (patch: Partial<Part>, k: HFKind = active) => setParts((p) => ({ ...p, [k]: { ...p[k], ...patch } }))
  const insert = (token: string) => {
    const el = area.current
    const at = el ? el.selectionStart : cur.text.length
    const end = el ? el.selectionEnd : at
    put({ text: cur.text.slice(0, at) + token + cur.text.slice(end) })
    requestAnimationFrame(() => {
      el?.focus()
      el?.setSelectionRange(at + token.length, at + token.length)
    })
  }

  /** what `onOk` would get */
  const changes = () => {
    const set: HFSet = {}
    for (const { k } of KINDS) {
      const a = parts[k]
      const b = init.current[k]
      const lines = linesOf(a, b, locale)
      // (a size that is no number changes nothing)
      if (a.text !== b.text || (a.align !== b.align && a.align) || a.b !== b.b || lines[0]?.sz !== undefined) (set.parts ??= {})[k] = lines
    }
    if (first !== !!meta.titlePg) set.titlePg = first
    return set.parts || set.titlePg !== undefined ? set : null
  }
  const submit = () => {
    const set = changes()
    onClose()
    if (set) onOk(set)
  }
  useEffect(() => {
    if (done) submit()
  }, [done])

  const shown = KINDS.filter(({ k }) => first || !k.startsWith('first'))
  return (
    <DefaultDialog
      title={t.headerFooter.title}
      label={t.headerFooter.label}
      className="de-hfd"
      onClose={onClose}
      onSubmit={submit}
      keepOnBackdrop={!!changes()}
      actions={[
        { label: t.common.cancel, onClick: onClose },
        { label: t.common.apply, primary: true, submit: true },
      ]}
    >
      <div className="de-hfd-tabs" role="tablist">
        {shown.map(({ k }) => (
          <button key={k} type="button" role="tab" aria-selected={active === k} className={active === k ? 'on' : undefined} onClick={() => setActive(k)}>
            {t.headerFooter.kinds[k]}
          </button>
        ))}
      </div>
      <textarea
        ref={area}
        lang=""
        rows={3}
        aria-label={t.headerFooter.text(t.headerFooter.kinds[active])}
        placeholder={t.headerFooter.placeholder}
        value={cur.text}
        style={{ textAlign: cur.align, fontWeight: cur.b ? 700 : undefined }}
        onChange={(e) => put({ text: e.target.value })}
      />
      {cur.rich && <div className="de-dialog-note de-ps-bad">{t.headerFooter.rich}</div>}
      {strayTokens(cur.text, cur.tokens).length > 0 && (
        <div className="de-dialog-note de-ps-bad" role="status">
          {t.headerFooter.stray(strayTokens(cur.text, cur.tokens).join(' '))}
        </div>
      )}
      <div className="de-ps-row">
        {(['left', 'center', 'right'] as const).map((a) => (
          <label key={a} className="de-ps-radio">
            <input type="radio" name="de-hfd-align" checked={cur.align === a} onChange={() => put({ align: a, aligned: false })} /> {t.headerFooter.aligns[a]}
          </label>
        ))}
        <label className="de-ps-radio">
          <input type="checkbox" checked={!!cur.b} ref={(el) => void (el && (el.indeterminate = cur.b === undefined))} onChange={(e) => put({ b: e.target.checked })} /> {t.headerFooter.bold}
        </label>
        <label className="de-ps-field">
          <span>{t.headerFooter.size}</span>
          <input type={locale ? 'text' : 'number'} inputMode="decimal" step="any" min="4" aria-label={t.headerFooter.sizeLabel} placeholder={t.headerFooter.sizeAuto} value={cur.sz} onChange={(e) => put({ sz: e.target.value })} />
        </label>
      </div>
      <div className="de-ps-row">
        <button type="button" className="de-btn" onClick={() => insert('{PAGE}')}>
          {t.headerFooter.pageNumber}
        </button>
        <button type="button" className="de-btn" onClick={() => insert('{NUMPAGES}')}>
          {t.headerFooter.pageCount}
        </button>
        <select
          className="de-ps-preset"
          aria-label={t.headerFooter.preset}
          value=""
          onChange={(e) => {
            const n = NUMBERS[Number(e.target.value)]
            if (!n) return
            put({ text: n.line.text, align: n.line.align, aligned: true }, n.k)
            setActive(n.k)
          }}
        >
          <option value="">{t.headerFooter.presets}</option>
          {NUMBERS.map((n, i) => (
            <option key={n.label} value={i}>
              {n.label}
            </option>
          ))}
        </select>
      </div>
      <label className="de-ps-radio">
        <input
          type="checkbox"
          checked={first}
          onChange={(e) => {
            setFirst(e.target.checked)
            if (!e.target.checked && active.startsWith('first')) setActive(active === 'firstFooter' ? 'footer' : 'header')
          }}
        />{' '}
        {t.headerFooter.firstPage}
      </label>
    </DefaultDialog>
  )
}
