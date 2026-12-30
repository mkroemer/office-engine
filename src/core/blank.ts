/** The blank files of File → New: on the paper and in the language of the person who makes them, with who made them and when. */
import { blankPptx, parasToDocx, sheetsToXlsx } from './convert'
import type { DocProps } from './legacy/props'
import { escAttr } from './raw'

export interface NewFileOptions {
  /** the paper of a new text document. Default: the one of the `language`'s country (Letter in the US, Canada, Mexico and some others, else A4) */
  paper?: 'a4' | 'letter'
  /** BCP 47 tag of the language its text is in, for spell checking ("de-DE"). Default: the viewer's `locale`, else the browser's language */
  language?: string
  /** who made it. Default: the user of `comments`, else of `collab` */
  author?: string
}

/** what a new document has of its maker */
export interface Fresh {
  /** width and height in twentieths of a point */
  page: [w: number, h: number]
  /** the attributes of its w:lang */
  lang: string
  props: DocProps
}

const PAPER = { a4: [11906, 16838], letter: [12240, 15840] } as const
/** the countries whose paper is Letter (CLDR, `paperSize`) */
const LETTER = new Set(['BZ', 'CA', 'CL', 'CO', 'CR', 'GT', 'MX', 'NI', 'PA', 'PH', 'PR', 'SV', 'US', 'VE'])
/** languages Office keeps beside the one of Latin text, by the attribute it has for them */
const EAST_ASIAN = new Set(['zh', 'ja', 'ko'])
const BIDI = new Set(['ar', 'he', 'fa', 'ur', 'ps', 'sd', 'ug', 'yi', 'dv', 'syr', 'ckb'])

/** a tag as Office writes one, language and country ("de" → de-DE), and its two parts; null: not a tag */
function language(tag: string | undefined): { tag: string; lang: string; region: string } | null {
  try {
    const own = new Intl.Locale(tag ?? '')
    const { language: lang, region } = own.maximize()
    // (a language nobody knows has no country)
    if (!region) return null
    // (the script where the tag names it, as sr-Latn-RS; that of Chinese is said by the country)
    return { tag: [lang, lang !== 'zh' && own.script, region].filter(Boolean).join('-'), lang, region }
  } catch {
    return null
  }
}

/** `locales`: what to take the language and the paper from where `o` does not say them, the first that is one */
export function newFile(kind: 'docx' | 'xlsx' | 'pptx', o: NewFileOptions = {}, locales: (string | undefined)[] = [], now = new Date()): Promise<Blob> {
  const l = [o.language, ...locales].reduce<ReturnType<typeof language>>((found, tag) => found ?? language(tag), null) ?? { tag: 'en-US', lang: 'en', region: 'US' }
  const props: DocProps = { creator: o.author, created: now.toISOString().replace(/\.\d+Z$/, 'Z') }
  if (kind === 'xlsx') return sheetsToXlsx([{ name: 'Sheet1', rows: [] }], false, props)
  if (kind === 'pptx') return blankPptx({ lang: l.tag, props })
  const beside = EAST_ASIAN.has(l.lang) ? 'eastAsia' : BIDI.has(l.lang) ? 'bidi' : ''
  return parasToDocx([], {
    fresh: {
      page: [...(PAPER[o.paper as keyof typeof PAPER] ?? PAPER[LETTER.has(l.region) ? 'letter' : 'a4'])],
      lang: beside ? `w:val="en-US" w:${beside}="${escAttr(l.tag)}"` : `w:val="${escAttr(l.tag)}"`,
      props,
    },
  })
}
