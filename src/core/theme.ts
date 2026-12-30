import { fileHex } from './color'
import { dict } from './dict'
import { kid, kids, path, type XEl } from './xml'

export interface Theme {
  colors: Record<string, string>
  major: string
  minor: string
  /** its fonts for East Asian text and for complex scripts, when it names any */
  ea?: { major?: string; minor?: string }
  cs?: { major?: string; minor?: string }
  fillStyles: XEl[]
  bgFillStyles: XEl[]
  lineStyles: XEl[]
  /** the theme's effect styles (`effectStyle`), by the index a shape's `effectRef` gives less one */
  effectStyles?: XEl[]
}

export const DEFAULT_THEME: Theme = {
  colors: {
    dk1: '#000000', lt1: '#ffffff', dk2: '#44546a', lt2: '#e7e6e6',
    accent1: '#4472c4', accent2: '#ed7d31', accent3: '#a5a5a5', accent4: '#ffc000',
    accent5: '#5b9bd5', accent6: '#70ad47', hlink: '#0563c1', folHlink: '#954f72',
  },
  major: 'Calibri Light',
  minor: 'Calibri',
  fillStyles: [],
  bgFillStyles: [],
  lineStyles: [],
}

/** a theme with the schemes a theme override part (`a:themeOverride`, of a chart) gives in place of its own */
export function overrideTheme(base: Theme, root: XEl | undefined): Theme {
  if (!root) return base
  const own = parseTheme({ n: 'theme', a: {}, t: '', c: [{ n: 'themeElements', a: {}, t: '', c: root.c }] })
  return {
    ...base,
    ...(kid(root, 'clrScheme') ? { colors: own.colors } : {}),
    ...(kid(root, 'fontScheme') ? { major: own.major, minor: own.minor } : {}),
    ...(kid(root, 'fmtScheme') ? { fillStyles: own.fillStyles, bgFillStyles: own.bgFillStyles, lineStyles: own.lineStyles, effectStyles: own.effectStyles } : {}),
  }
}

/** the script tag (ISO 15924) a theme lists the fonts of a language by */
const SCRIPT_OF: Record<string, string> = dict({
  ja: 'Jpan', ko: 'Hang', ar: 'Arab', fa: 'Arab', ur: 'Arab', he: 'Hebr', yi: 'Hebr', th: 'Thai', hi: 'Deva', mr: 'Deva', ne: 'Deva', bn: 'Beng', gu: 'Gujr',
  pa: 'Guru', ta: 'Taml', te: 'Telu', kn: 'Knda', ml: 'Mlym', si: 'Sinh', km: 'Khmr', lo: 'Laoo', bo: 'Tibt', syr: 'Syrc', dv: 'Thaa', ug: 'Uigh',
})
const scriptOf = (lang: string | undefined) => {
  const l = lang?.toLowerCase() ?? ''
  return l.startsWith('zh') ? (/^zh(-(cn|sg|hans.*))?$/.test(l) ? 'Hans' : 'Hant') : SCRIPT_OF[l.split('-')[0]]
}

/** `langs`: the languages of the document, which pick the font of the theme's list where it names none for all of them */
export function parseTheme(root: XEl | undefined, langs?: { ea?: string; cs?: string }): Theme {
  if (!root) return DEFAULT_THEME
  const te = kid(root, 'themeElements')
  // keyed by the scheme's element names, read by names a file gives (schemeClr, clrMap): no inherited keys
  const colors: Record<string, string> = dict({ ...DEFAULT_THEME.colors })
  for (const c of kid(te, 'clrScheme')?.c ?? []) {
    const v = c.c[0]
    if (!v) continue
    // a color that is not hex digits keeps the default one (see `fileHex`)
    const hex = v.n === 'srgbClr' ? fileHex(v.a.val) : v.n === 'sysClr' ? fileHex(v.a.lastClr) ?? (v.a.val === 'window' ? '#ffffff' : '#000000') : undefined
    if (hex) colors[c.n] = hex
  }
  const fs = kid(te, 'fontScheme')
  const fmt = kid(te, 'fmtScheme')
  const other = (kind: 'ea' | 'cs', which: 'majorFont' | 'minorFont') => {
    const fonts = kid(fs, which)
    const script = scriptOf(langs?.[kind])
    return kid(fonts, kind)?.a.typeface || (script && kids(fonts, 'font').find((f) => f.a.script === script)?.a.typeface) || undefined
  }
  return {
    colors,
    major: path(fs, 'majorFont', 'latin')?.a.typeface || DEFAULT_THEME.major,
    minor: path(fs, 'minorFont', 'latin')?.a.typeface || DEFAULT_THEME.minor,
    ea: { major: other('ea', 'majorFont'), minor: other('ea', 'minorFont') },
    cs: { major: other('cs', 'majorFont'), minor: other('cs', 'minorFont') },
    fillStyles: kid(fmt, 'fillStyleLst')?.c ?? [],
    bgFillStyles: kid(fmt, 'bgFillStyleLst')?.c ?? [],
    lineStyles: kids(kid(fmt, 'lnStyleLst'), 'ln'),
    effectStyles: kids(kid(fmt, 'effectStyleLst'), 'effectStyle'),
  }
}
