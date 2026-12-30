import { useRef, useState, type CSSProperties, type ReactNode } from 'react'
import { formatText, formatValue, type ShownSigns } from '../../core/xlsx/numfmt'
import { RANGE_LINES, type BorderLine, type CellFormat, type FmtPatch, type RangeLine } from '../../core/xlsx/types'
import { useRoving } from '../common/roving'
import { useStrings } from '../strings'
import { DefaultDialog } from '../ui'

const TABS = ['number', 'alignment', 'font', 'border', 'fill', 'protection'] as const
type Tab = (typeof TABS)[number]
const CATEGORIES = ['general', 'number', 'currency', 'percent', 'fraction', 'scientific', 'date', 'time', 'text', 'custom'] as const
type Category = (typeof CATEGORIES)[number]
const DATES = ['yyyy-mm-dd', 'dd/mm/yyyy', 'm/d/yyyy', 'd-mmm-yy', 'd mmmm yyyy', 'yyyy-mm-dd h:mm']
const TIMES = ['h:mm', 'h:mm:ss', 'h:mm AM/PM', 'h:mm:ss AM/PM', '[h]:mm:ss']
const SYMBOLS = ['$', '€', '£', '¥', '₫']
const ACROSS = ['left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'] as const
const DOWN = ['top', 'center', 'bottom', 'justify', 'distributed'] as const
const STYLES = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair'] as const
const PATTERNS = ['gray125', 'lightGray', 'mediumGray', 'darkGray', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis'] as const
const FONTS = ['Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Helvetica', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Verdana']
/** how a border line of each style looks in the preview */
const DRAWN: Record<string, string> = { thin: '1px solid', medium: '2px solid', thick: '3px solid', dashed: '1px dashed', dotted: '1px dotted', double: '3px double', hair: '1px dotted' }

const categoryOf = (code: string): Category => {
  if (code === 'General') return 'general'
  if (code === '@') return 'text'
  if (DATES.includes(code)) return 'date'
  if (TIMES.includes(code)) return 'time'
  if (/^0(\.0+)?%$/.test(code)) return 'percent'
  if (/^0(\.0+)?E\+00$/.test(code)) return 'scientific'
  if (/^# \?+\/\?+$/.test(code)) return 'fraction'
  if (/^(#,##0|0)(\.0+)?(;\[Red\]-(#,##0|0)(\.0+)?)?$/.test(code)) return 'number'
  // (money only with a sign or code of a currency: `#,##0 "kg"` is no money, and would lose its unit)
  if (code.includes('#,##0') && CURRENCY.test(code)) return 'currency'
  return 'custom'
}

/** a currency in a format code: `[$€-407]` (not a locale alone, `[$-409]`), a quoted sign or code, a bare sign */
const CURRENCY = /\[\$[^\]-][^\]]*\]|"(\$|€|£|¥|₫|USD|EUR|GBP|JPY|CHF|CNY|VND)"|^\\?[$€£¥]|[$€£¥₫]$/

/** the parts of a number's code that the fields of its category set */
const partsOf = (code: string) => ({
  decimals: /\.(0+)/.exec(code)?.[1].length ?? 0,
  thousands: code.includes('#,##0'),
  red: code.includes('[Red]'),
  symbol: SYMBOLS.find((s) => code.includes(`"${s}"`) || code.includes(`[$${s}`) || code.startsWith(s) || code.endsWith(s)) ?? '$',
})

function codeOf(category: Category, p: ReturnType<typeof partsOf>): string {
  const places = p.decimals ? '.' + '0'.repeat(p.decimals) : ''
  if (category === 'percent') return `0${places}%`
  if (category === 'scientific') return `0${places}E+00`
  if (category === 'currency') return p.symbol === '₫' ? `#,##0${places} "₫"` : `"${p.symbol}"#,##0${places}`
  const plain = (p.thousands ? '#,##0' : '0') + places
  return p.red ? `${plain};[Red]-${plain}` : plain
}

/**
 * A whole number from `min` to `max`. What is typed stays as typed until the field is left ("-" on the way to -45, an
 * emptied field on the way to another number); `onChange` gets each number in range.
 */
function NumberField({ label, value, mixed, min, max, disabled, onChange }: { label: string; value: number | undefined; mixed: string; min: number; max: number; disabled: boolean; onChange: (v: number) => void }) {
  const [typed, setTyped] = useState<string>()
  return (
    <input
      type="number"
      aria-label={label}
      min={min}
      max={max}
      disabled={disabled}
      placeholder={value === undefined ? mixed : undefined}
      value={typed ?? value ?? ''}
      onChange={(e) => {
        // (a lone "-" reads as '': what the field shows is then left to it)
        setTyped(e.target.value)
        const n = e.target.value === '' ? NaN : Number(e.target.value)
        if (Number.isInteger(n) && n >= min && n <= max) onChange(n)
      }}
      onBlur={() => setTyped(undefined)}
    />
  )
}

/** a text box that keeps what is typed until it is left, an emptied one too */
function TextField({ label, list, value, mixed, onChange }: { label: string; list?: string; value: string | undefined; mixed: string; onChange: (v: string) => void }) {
  const [typed, setTyped] = useState<string>()
  return (
    <input
      aria-label={label}
      list={list}
      maxLength={255}
      spellCheck={false}
      placeholder={value === undefined ? mixed : undefined}
      value={typed ?? value ?? ''}
      onChange={(e) => {
        setTyped(e.target.value)
        onChange(e.target.value)
      }}
      onBlur={() => setTyped(undefined)}
    />
  )
}

/**
 * Format cells (Ctrl+1): the number format, alignment, font, border, fill and protection of the selected cells. What
 * they differ in shows as mixed and stays as it is in each cell; `onOk` gets only what was touched.
 */
export function FormatCellsDialog({
  format,
  rows,
  cols,
  sample,
  date1904,
  signs,
  onOk,
  onClose,
}: {
  format: CellFormat
  /** whether the selection has more than one row, and column: there are lines inside it */
  rows: boolean
  cols: boolean
  /** the value of the active cell, for the preview of a number format */
  sample: number | string
  date1904: boolean
  signs?: ShownSigns
  onOk: (patch: FmtPatch) => void
  onClose: () => void
}) {
  const t = useStrings()
  const s = t.formatCells
  const [tab, setTab] = useState<Tab>('number')
  const [set, setSet] = useState<FmtPatch>({})
  const [picked, setPicked] = useState<Category>()
  const [line, setLine] = useState<BorderLine>({ style: 'thin', color: '#000000' })
  const tabs = useRef<HTMLDivElement>(null)
  const tabKeys = useRoving(tabs)
  const put = (p: FmtPatch) => setSet((x) => ({ ...x, ...p }))
  /** a property left as it is in each cell again (a box emptied) */
  const drop = (k: keyof FmtPatch) => setSet(({ [k]: _, ...rest }) => rest)
  /** what a property is to be; undefined: the cells differ in it */
  const now = <K extends keyof FmtPatch & keyof CellFormat>(k: K) => (k in set ? set[k] : format[k]) as CellFormat[K] | undefined
  const touched = Object.keys(set).length > 0

  const submit = () => {
    onClose()
    if (touched) onOk(set)
  }

  const row = (label: string, control: ReactNode) => (
    <label className="de-fc-field">
      <span>{label}</span>
      {control}
    </label>
  )
  const check = (label: string, value: boolean | undefined, change: (v: boolean) => void, disabled = false) => (
    <label className="de-ps-radio">
      <input type="checkbox" checked={!!value} disabled={disabled} ref={(el) => void (el && (el.indeterminate = value === undefined))} onChange={(e) => change(e.target.checked)} /> {label}
    </label>
  )
  const select = <V extends string>(label: string, value: V | undefined, options: readonly (readonly [V, string])[], change: (v: V) => void) =>
    row(
      label,
      <select aria-label={label} value={value ?? '\u0000'} onChange={(e) => change(e.target.value as V)}>
        {value === undefined && <option value={'\u0000'}>{s.mixed}</option>}
        {options.map(([v, text]) => (
          <option key={v} value={v}>
            {text}
          </option>
        ))}
      </select>,
    )
  const number = (label: string, value: number | undefined, min: number, max: number, change: (v: number) => void, disabled = false) =>
    row(label, <NumberField key={label} label={label} value={value} mixed={s.mixed} min={min} max={max} disabled={disabled} onChange={change} />)
  /** a color, or none of its own */
  const color = (label: string, none: string, value: string | null | undefined, change: (v: string | null) => void) => (
    <div className="de-ps-row">
      {row(label, <input type="color" className="de-fc-color" aria-label={label} value={value || '#000000'} onChange={(e) => change(e.target.value)} />)}
      {check(none, value === undefined ? undefined : value === null, (on) => change(on ? null : value || '#000000'))}
    </div>
  )

  const numberPanel = () => {
    const code = now('numFmt')
    const category = picked ?? (code === undefined ? undefined : categoryOf(code))
    const parts = partsOf(code ?? '')
    const build = (p: Partial<typeof parts>) => {
      const next = { ...parts, ...p }
      // (other places in a money format of its own: its sign, locale and negative form stay)
      const kept = category === 'currency' && p.symbol === undefined && code !== undefined && code.includes('#,##0')
      put({ numFmt: kept ? code.replace(/#,##0(\.0+)?/g, '#,##0' + (next.decimals ? '.' + '0'.repeat(next.decimals) : '')) : codeOf(category!, next) })
    }
    const usual: Partial<Record<Category, string>> = { general: 'General', text: '@', date: DATES[0], time: TIMES[0], fraction: '# ?/?' }
    const shown = code === undefined ? '' : typeof sample === 'number' ? formatValue(sample, code, date1904, false, signs).text : formatText(sample, code)
    return (
      <>
        {select(s.category, category, CATEGORIES.map((c) => [c, s.categories[c]] as const), (c) => {
          setPicked(c)
          if (c !== 'custom') put({ numFmt: usual[c] ?? codeOf(c, { ...parts, decimals: parts.decimals || 2, thousands: c === 'number' ? parts.thousands : true }) })
        })}
        {(category === 'number' || category === 'currency' || category === 'percent' || category === 'scientific') && number(s.decimals, parts.decimals, 0, 30, (decimals) => build({ decimals }))}
        {category === 'number' && (
          <div className="de-ps-row">
            {check(s.thousands, parts.thousands, (thousands) => build({ thousands }))}
            {check(s.red, parts.red, (red) => build({ red }))}
          </div>
        )}
        {category === 'currency' && select(s.symbol, parts.symbol, SYMBOLS.map((x) => [x, x] as const), (symbol) => build({ symbol }))}
        {(category === 'date' || category === 'time') && select(s.type, code, (category === 'date' ? DATES : TIMES).map((c) => [c, formatValue(typeof sample === 'number' ? sample : 45000.6, c, date1904, false, signs).text] as const), (numFmt) => put({ numFmt }))}
        {category === 'custom' &&
          row(
            s.code,
            <TextField
              label={s.code}
              value={code}
              mixed={s.mixed}
              onChange={(numFmt) => {
                // (the field stays while a code is typed, whatever the category of what is typed so far)
                setPicked('custom')
                if (numFmt) put({ numFmt })
                else drop('numFmt')
              }}
            />,
          )}
        <div className="de-fc-field">
          <span>{s.sample}</span>
          <output>{shown}</output>
        </div>
      </>
    )
  }

  const alignmentPanel = () => {
    const align = now('align')
    const rotate = now('rotate')
    const wrap = now('wrap')
    return (
      <>
        {select(s.horizontal, align === null ? 'general' : align, [['general', s.general], ...ACROSS.map((a) => [a, s.across[a]] as const)], (a) => put({ align: a === 'general' ? null : a }))}
        {select(s.vertical, now('valign'), DOWN.map((a) => [a, s.down[a]] as const), (valign) => put({ valign }))}
        {number(s.indent, now('indent'), 0, 250, (indent) =>
          // (an indent is from a side: without one it is from the left, as in Excel)
          put({ indent, ...(indent && align !== 'left' && align !== 'right' && align !== 'distributed' ? { align: 'left' } : {}) }),
        )}
        <div className="de-ps-row">
          {check(s.wrap, wrap, (v) => put({ wrap: v }))}
          {check(s.shrink, now('shrink'), (shrink) => put({ shrink }), wrap === true)}
        </div>
        {number(s.degrees, rotate === undefined ? undefined : rotate === null || rotate === 255 ? 0 : rotate, -90, 90, (v) => put({ rotate: v || null }), rotate === 255)}
        {check(s.stacked, rotate === undefined ? undefined : rotate === 255, (on) => put({ rotate: on ? 255 : null }))}
        {select(s.direction, now('direction') === null ? 'context' : (now('direction') as 'ltr' | 'rtl' | undefined), [['context', s.byText], ['ltr', s.ltr], ['rtl', s.rtl]], (v) => put({ direction: v === 'context' ? null : v }))}
      </>
    )
  }

  const fontPanel = () => {
    const u = now('u')
    return (
      <>
        {row(
          s.font,
          <>
            <TextField label={s.font} list="de-fc-fonts" value={now('font')} mixed={s.mixed} onChange={(font) => (font ? put({ font }) : drop('font'))} />
            <datalist id="de-fc-fonts">
              {FONTS.map((f) => (
                <option key={f} value={f} />
              ))}
            </datalist>
          </>,
        )}
        {number(s.size, now('sz'), 1, 409, (sz) => put({ sz }))}
        <div className="de-ps-row">
          {check(t.edit.bold, now('b'), (b) => put({ b }))}
          {check(t.edit.italic, now('i'), (i) => put({ i }))}
          {check(t.edit.strike, now('strike'), (strike) => put({ strike }))}
        </div>
        {select(t.edit.underline, u === undefined ? undefined : u === 'double' ? 'double' : u ? 'single' : 'none', [['none', s.none], ['single', s.single], ['double', s.styles.double]], (v) => put({ u: v === 'double' ? 'double' : v === 'single' }))}
        {color(s.color, s.automatic, now('color'), (c) => put({ color: c }))}
      </>
    )
  }

  const lineNow = (k: RangeLine) => (set.lines && k in set.lines ? set.lines[k] : format.lines[k])
  const putLines = (lines: NonNullable<FmtPatch['lines']>) => setSet((x) => ({ ...x, lines: { ...x.lines, ...lines } }))
  const there = RANGE_LINES.filter((k) => (k !== 'insideH' || rows) && (k !== 'insideV' || cols))
  const drawn = (k: RangeLine) => {
    const l = lineNow(k)
    return l ? `${DRAWN[l.style] ?? '1px solid'} ${l.color ?? '#000000'}` : undefined
  }
  const borderPanel = () => (
    <>
      {select(s.lineStyle, line.style as (typeof STYLES)[number], STYLES.map((x) => [x, s.styles[x]] as const), (style) => setLine((l) => ({ ...l, style })))}
      {row(s.lineColor, <input type="color" className="de-fc-color" aria-label={s.lineColor} value={line.color} onChange={(e) => setLine((l) => ({ ...l, color: e.target.value }))} />)}
      <div className="de-ps-row">
        <button type="button" className="de-fc-line" onClick={() => putLines(Object.fromEntries(there.map((k) => [k, null])))}>
          {s.none}
        </button>
        <button type="button" className="de-fc-line" onClick={() => putLines({ top: line, bottom: line, left: line, right: line })}>
          {s.outline}
        </button>
        {(rows || cols) && (
          <button type="button" className="de-fc-line" onClick={() => putLines(Object.fromEntries(there.filter((k) => k.startsWith('inside')).map((k) => [k, line])))}>
            {s.inside}
          </button>
        )}
      </div>
      <div className="de-ps-row" role="group" aria-label={s.tabs.border}>
        {there.map((k) => {
          const l = lineNow(k)
          const same = !!l && l.style === line.style && l.color === line.color
          return (
            <button key={k} type="button" className="de-fc-line" aria-pressed={l === undefined ? 'mixed' : !!l} onClick={() => putLines({ [k]: same ? null : line })}>
              {s.lines[k]}
            </button>
          )
        })}
      </div>
      <div className="de-fc-preview" aria-hidden="true" style={{ gridTemplateColumns: cols ? '1fr 1fr' : '1fr' }}>
        {[...Array((rows ? 2 : 1) * (cols ? 2 : 1))].map((_, i) => {
          const c = cols ? i % 2 : 0
          const r = cols ? Math.floor(i / 2) : i
          const across = (to: string, l: BorderLine | null | undefined) => (l ? `linear-gradient(${to}, transparent calc(50% - 1px), ${l.color ?? '#000000'} 50%, transparent calc(50% + 1px))` : '')
          const style: CSSProperties = {
            borderTop: drawn(r === 0 ? 'top' : 'insideH'),
            borderBottom: !rows || r === 1 ? drawn('bottom') : undefined,
            borderLeft: drawn(c === 0 ? 'left' : 'insideV'),
            borderRight: !cols || c === 1 ? drawn('right') : undefined,
            backgroundImage: [across('to top right', lineNow('diagonalDown')), across('to bottom right', lineNow('diagonalUp'))].filter(Boolean).join(', ') || undefined,
          }
          return <span key={i} style={style} />
        })}
      </div>
    </>
  )

  const fillPanel = () => {
    const pattern = now('pattern')
    const listed: readonly string[] = PATTERNS
    return (
      <>
        {color(s.background, s.noColor, now('fill'), (fill) => put({ fill }))}
        {select(
          s.pattern,
          pattern === null ? 'none' : pattern,
          [['none', s.none], ...PATTERNS.map((p) => [p, s.patterns[p]] as const), ...(pattern && !listed.includes(pattern) ? [[pattern, pattern] as const] : [])],
          (p) => put({ pattern: p === 'none' ? null : (p as CellFormat['pattern']) }),
        )}
        {color(s.patternColor, s.automatic, now('patternColor'), (patternColor) => put({ patternColor }))}
      </>
    )
  }

  const protectionPanel = () => (
    <>
      {check(s.locked, now('locked'), (locked) => put({ locked }), format.sheetProtected)}
      {check(s.hidden, now('hidden'), (hidden) => put({ hidden }), format.sheetProtected)}
      <div className="de-dialog-note">{format.sheetProtected ? s.protectedNote : s.protectionNote}</div>
    </>
  )

  const panels: Record<Tab, () => ReactNode> = { number: numberPanel, alignment: alignmentPanel, font: fontPanel, border: borderPanel, fill: fillPanel, protection: protectionPanel }
  return (
    <DefaultDialog
      title={s.title}
      className="de-ps de-fc"
      onClose={onClose}
      onSubmit={submit}
      keepOnBackdrop={touched}
      actions={[
        { label: t.common.cancel, onClick: onClose },
        { label: t.common.ok, primary: true, submit: true },
      ]}
    >
      <div ref={tabs} className="de-hfd-tabs" role="tablist" aria-label={s.title} onKeyDown={tabKeys}>
        {TABS.map((k) => (
          <button key={k} type="button" role="tab" aria-selected={tab === k} className={tab === k ? 'on' : undefined} onClick={() => setTab(k)}>
            {s.tabs[k]}
          </button>
        ))}
      </div>
      <div className="de-fc-panel" role="tabpanel" aria-label={s.tabs[tab]}>
        {panels[tab]()}
      </div>
    </DefaultDialog>
  )
}
