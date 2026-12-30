/** WordArt of a document on screen (a watermark, "DRAFT"): its text as wide and as high as its shape, as the PDF draws it. */
import { useRef, type CSSProperties } from 'react'
import { ART_COLOR, artLines } from '../../core/docx/wordart'
import type { WordArt } from '../../core/docx/types'
import { useIsoLayoutEffect } from '../common/hooks'
import { sizeObserver } from '../common/dom'

const PX = 96 / 72

/**
 * `w`, `h`: the shape's size in pt. The style sheet draws the text (`.de-art`): it is a picture to the reader, as any
 * other shape is, and a copy of the paragraph has neither its words nor a line break where it stands (SVG text that
 * cannot be selected still leaves one).
 */
export function WordArtView({ wm, w, h }: { wm: WordArt; w: number; h: number }) {
  const look: CSSProperties = { color: wm.color ?? ART_COLOR, opacity: wm.opacity, fontFamily: wm.font, fontWeight: wm.b ? 700 : 400, fontStyle: wm.i ? 'italic' : 'normal', transform: wm.rot ? `rotate(${wm.rot}deg)` : undefined }
  return (
    <span className="de-art" role="img" aria-label={wm.text} style={look}>
      {artLines(wm.text, h * PX).map((l, i) => (
        <Line key={i} text={l.text} w={w * PX} size={l.size} base={(h * PX) / 2 + l.base} />
      ))}
    </span>
  )
}

/** one line, set 100 px large, its baseline at the foot of its box, then stretched to `w` wide and `size` large */
function Line({ text, w, size, base }: { text: string; w: number; size: number; base: number }) {
  const ref = useRef<HTMLSpanElement>(null)
  useIsoLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const fit = () => void (el.style.transform = el.offsetWidth ? `translateY(${base - size}px) scale(${w / el.offsetWidth}, ${size / 100})` : 'scale(0)')
    fit()
    // (its own width changes when its font comes, and when it is shown)
    const sized = sizeObserver(el, fit)
    sized.observe(el)
    return () => sized.disconnect()
  }, [text, w, size, base])
  return <span ref={ref} data-art={text} />
}
