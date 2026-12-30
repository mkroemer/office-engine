/**
 * A picture that is linked and not embedded (`a:blip r:link` alone): a frame of its size that says what belongs there,
 * made of a shape, so that every view and every export draws it. Nothing is requested: a server asked for a picture
 * learns who opened the file.
 */
import { awayLabel, cleanAddress, cleanAlt, webAddress } from '../docx/away'
import type { Box, SlideEl, TPara } from './types'

/** what of an address is shown: an address of the web whole; of a path on someone's machine, the file's name */
const shownAddress = (at: string) => webAddress(at) ?? awayLabel({ away: at })

export function linkedFrame(box: Box, address: string, alt?: string): Extract<SlideEl, { t: 'shape' }> {
  const linked = cleanAddress(address)
  const words = [cleanAlt(alt ?? ''), shownAddress(linked)].filter(Boolean)
  const paras = words.map((text): TPara => ({ algn: 'center', marL: 0, indent: 0, spcBef: 0, spcAft: 0, runs: [{ text, sz: 10, color: '#6a737d' }], endSz: 10 }))
  return {
    t: 'shape',
    box,
    geom: 'rect',
    fill: { t: 'solid', c: '#f6f7f9' },
    stroke: { c: '#b8bec6', w: 1, dash: 'dash' },
    text: { anchor: 'ctr', ins: [4, 4, 4, 4], wrap: true, paras },
    linked,
    alt: words.join(', '),
  }
}
