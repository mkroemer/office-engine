/**
 * A line of single spacing is as high as its font says (ascent, descent and line gap), as in the PDF: what a browser
 * makes of `line-height: normal`. Read once per font, as a ratio of the size, so that a multiple of it can be asked for
 * and no rounding adds up line after line (of `normal` itself, a browser rounds ascent and descent to whole px).
 */
import { onFonts } from '../common/fonts'

/** where nothing can be read (no DOM, a document with no body) */
const USUAL = 1.17
const ratios = new Map<string, number>()
let listening = false

/** a font that arrives, or goes, changes what its name stands for */
function listen() {
  if (listening) return
  listening = true
  document.fonts?.addEventListener('loadingdone', () => ratios.clear())
  onFonts(() => ratios.clear())
}

export function lineRatio(font: string, bold?: boolean, italic?: boolean): number {
  const key = `${bold ? 1 : 0}${italic ? 1 : 0}${font}`
  let r = ratios.get(key)
  if (r !== undefined) return r
  if (typeof document === 'undefined' || !document.body) return USUAL
  listen()
  // (an element of no kind a host's style sheet names)
  const probe = document.createElement('de-probe')
  probe.style.cssText = 'display:block;position:absolute;left:-9999px;top:0;visibility:hidden;white-space:pre;margin:0;padding:0;border:0;font-size:1000px;line-height:normal'
  probe.style.fontFamily = font
  if (bold) probe.style.fontWeight = '700'
  if (italic) probe.style.fontStyle = 'italic'
  probe.textContent = 'x'
  document.body.append(probe)
  const normal = probe.offsetHeight
  probe.style.lineHeight = '1'
  const one = probe.offsetHeight
  probe.remove()
  if (!normal || !one) return USUAL
  ratios.set(key, (r = Math.round((normal / one) * 1000) / 1000))
  return r
}
