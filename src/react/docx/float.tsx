/**
 * A shape that floats over or behind the text of a page on screen: at the place the PDF layout gives it (`placeFloat`),
 * worked out from where its paragraph and column stand, and again whenever the page changes.
 */
import { useRef, type CSSProperties, type ReactNode } from 'react'
import { placeFloat } from '../../core/docx/layout/place'
import type { Float } from '../../core/docx/types'
import { useIsoLayoutEffect } from '../common/hooks'
import { isElement, sizeObserver } from '../common/dom'

const PX = 96 / 72

/** reads where one float stands and belongs, and hands back the writing of it */
type Place = () => () => void

/**
 * The floats of a page that are placed again when something of it changes: one watch for each page. All are read before
 * any is written: a read after a write lays the page out anew, once for each float.
 */
const watched = new WeakMap<Element, { all: Set<Place>; later: () => void; stop: () => void }>()

function watch(page: Element, place: Place): () => void {
  let w = watched.get(page)
  if (!w) {
    const all = new Set<Place>()
    let soon = false
    let due = 0
    const run = () => [...all].map((f) => f()).forEach((write) => write())
    // (after the floats of this render have all come, before the browser paints)
    const first = () => {
      if (!soon) queueMicrotask(() => ((soon = false), run()))
      soon = true
    }
    const later = () => (due ||= requestAnimationFrame(() => ((due = 0), run())))
    const changed = new MutationObserver((list) => {
      // (the places written here are no change of the page)
      if (list.some((m) => !(isElement(m.target) && m.target.closest('.de-float')))) later()
    })
    changed.observe(page, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ['style', 'data-setup'] })
    const sized = sizeObserver(page, later)
    for (const e of page.querySelectorAll('.de-page-body, .de-hf')) sized.observe(e)
    watched.set(page, (w = { all, later: first, stop: () => (changed.disconnect(), sized.disconnect(), cancelAnimationFrame(due)) }))
  }
  w.all.add(place)
  w.later()
  return () => {
    w.all.delete(place)
    if (!w.all.size) {
      w.stop()
      watched.delete(page)
    }
  }
}

export function FloatOnPage({ fl, w, h, obj, label, children }: { fl: Float; w: number; h: number; obj: Record<string, unknown>; label?: string; children: ReactNode }) {
  const host = useRef<HTMLSpanElement>(null)
  useIsoLayoutEffect(() => {
    const el = host.current
    const page = el?.closest<HTMLElement>('[data-setup]')
    const para = el?.closest<HTMLElement>('.de-p')
    if (!el || !page || !para) return
    const place = () => {
      const s = JSON.parse(page.dataset.setup!) as { w: number; h: number; ml: number; mr: number; mt: number; mb: number; even?: boolean }
      const column = el.closest<HTMLElement>('td, th, .de-tframe, .de-page-col, .de-page-body, .de-hf') ?? page
      const from = page.getBoundingClientRect()
      // (the page may be zoomed: what is measured is brought back to its own px)
      const z = from.width / (s.w * PX) || 1
      const cs = getComputedStyle(column)
      const box = column.getBoundingClientRect()
      const colX = (box.left - from.left) / z + parseFloat(cs.paddingLeft)
      const colW = box.width / z - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight)
      const at = placeFloat(fl, w * PX, h * PX, colX, colW, (para.getBoundingClientRect().top - from.top) / z, s, s.even)
      // (whatever it is positioned in: moved from where it is now by what is missing)
      const now = el.getBoundingClientRect()
      const left = (parseFloat(el.style.left) || 0) + at.x - (now.left - from.left) / z
      const top = (parseFloat(el.style.top) || 0) + at.y - (now.top - from.top) / z
      if (Math.abs(left - (parseFloat(el.style.left) || 0)) <= 0.5 && Math.abs(top - (parseFloat(el.style.top) || 0)) <= 0.5) return () => {}
      return () => {
        el.style.left = `${left}px`
        el.style.top = `${top}px`
      }
    }
    return watch(page, place)
  })
  const style: CSSProperties = { left: 0, top: 0, width: `${w}pt`, height: `${h}pt`, zIndex: fl.behind ? -1 : 1 }
  return (
    <span {...obj} ref={host} className="de-ddgm de-float" style={style} {...(label ? { role: 'img', 'aria-label': label } : {})}>
      {children}
    </span>
  )
}
