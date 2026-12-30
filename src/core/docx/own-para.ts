/**
 * What the clipboard of the editor says of a paragraph beside its HTML, for a paste into another document of ours
 * (`data-oe-p`): the style by its name, the alignment, the indent at the start. It may come from anyone: each is checked.
 */
export interface OwnPara {
  style?: string
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute'
  /** the indent at the paragraph's start; `rtl`: of a right-to-left one, whose start is its right side */
  indL?: number
  rtl?: true
}

const ALIGNS = ['left', 'center', 'right', 'justify', 'distribute']

export function readOwnPara(value: string | null | undefined): OwnPara | undefined {
  if (!value || value.length > 1000) return undefined
  let x: unknown
  try {
    x = JSON.parse(value)
  } catch {
    return undefined
  }
  if (!x || typeof x !== 'object') return undefined
  const { style, align, indL, rtl } = x as Record<string, unknown>
  const out: OwnPara = {}
  if (typeof style === 'string' && style && style.length <= 255) out.style = style
  if (ALIGNS.includes(align as string)) out.align = align as OwnPara['align']
  // (a page is at most 1584 pt wide)
  if (typeof indL === 'number' && indL >= -1584 && indL <= 1584 && indL) out.indL = indL
  if (rtl === true) out.rtl = true
  return out
}
