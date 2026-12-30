import { useCallback, useEffect, useRef, type FocusEvent as ReactFocusEvent, type MouseEvent as ReactMouseEvent, type RefObject } from 'react'
import { isTextEntry } from '../common/hooks'
import { focusWithSelection } from './input'
import { docOf, isElement, winOf } from '../common/dom'

/** Closes on outside mousedown; attach the returned capture handler to the popup's wrapper for React portals. */
export function useDismiss(ref: RefObject<HTMLElement | null>, open: boolean, close: () => void) {
  const cb = useRef(close)
  const insideEvents = useRef(new WeakSet<Event>())
  cb.current = close
  const onMouseDownCapture = useCallback((e: ReactMouseEvent) => {
    insideEvents.current.add(e.nativeEvent)
  }, [])
  useEffect(() => {
    if (!open) return
    let active = true
    const on = (e: MouseEvent) => {
      const el = ref.current
      if (!el || e.composedPath().includes(el)) return
      // React capture follows the logical tree through portals. Wait for it even if bubbling is stopped.
      setTimeout(() => {
        if (active && !insideEvents.current.has(e)) cb.current()
        insideEvents.current.delete(e)
      }, 0)
    }
    const win = winOf(ref.current)
    win.addEventListener('mousedown', on, true)
    return () => {
      active = false
      win.removeEventListener('mousedown', on, true)
    }
  }, [open, ref])
  return onMouseDownCapture
}

/**
 * A field with a use of its own for the arrows: Find, a comment, the formula bar, a name, a cell being edited, a field of
 * the host. Not the page of a document, the text of a slide or the grid (its hidden field): the popup is for what is
 * selected there.
 */
export const isOtherField = (el: Element) =>
  el.matches('input, textarea, select') ? !el.matches('.de-cell-sink') : (el as HTMLElement).isContentEditable && !el.closest('.de-pages, .de-txt-edit')

/** the open popups of the toolbars: opening one closes the others, but for those it is in; so does a field or a dialog that takes the focus */
const shown = new Set<{ ref: RefObject<HTMLElement | null>; close: () => void }>()

export function useOnlyPopup(ref: RefObject<HTMLElement | null>, open: boolean, close: () => void) {
  const cb = useRef(close)
  cb.current = close
  useEffect(() => {
    if (!open) return
    for (const o of [...shown]) if (!o.ref.current?.contains(ref.current)) o.close()
    const me = { ref, close: () => cb.current() }
    shown.add(me)
    // (Find or a dialog, opened with a shortcut over a popup that the mouse opened. Not the field that had the focus before)
    const had = (ref.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement
    const on = (e: FocusEvent) => {
      const to = e.composedPath()[0]
      if (!isElement(to) || to === had || ref.current?.contains(to) || !ref.current?.closest('.de-root')?.contains(to)) return
      if ((isOtherField(to) && !to.matches('.de-cell-edit')) || to.closest('dialog, [role="dialog"], [role="alertdialog"]')) cb.current()
    }
    const win = winOf(ref.current)
    win.addEventListener('focusin', on, true)
    return () => {
      shown.delete(me)
      win.removeEventListener('focusin', on, true)
    }
  }, [open, ref])
}

const POP = '.de-tb-pop'
/** a list that is open inside of a popup: the keys are its own */
const INNER = '[aria-expanded="true"], .de-size-pop'
const FOCUSABLE = 'button:not(:disabled), input:not(:disabled):not([type="color"]), [tabindex]:not([tabindex="-1"])'

const ARROWS = ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End']

/**
 * Where a key leads from one choice of a popup, by where they are drawn: to the one beside it (past the end of a row, to
 * the next row), to the nearest one of the row above or below, to the ends of the row.
 */
export function neighbor(all: { x: number; y: number; h: number }[], from: number, key: string, rtl = false): number {
  const me = all[from]
  const sameRow = (o: { y: number; h: number }) => Math.abs(o.y - me.y) < Math.max(o.h, me.h) / 2
  const row = all.map((o, i) => ({ ...o, i })).filter(sameRow).sort((a, b) => a.x - b.x)
  if (key === 'Home' || key === 'End') return row[(key === 'Home') !== rtl ? 0 : row.length - 1].i
  if (key === 'ArrowLeft' || key === 'ArrowRight') {
    const right = key === 'ArrowRight'
    const next = row[row.findIndex((o) => o.i === from) + (right ? 1 : -1)]
    if (next) return next.i
    const i = from + (right !== rtl ? 1 : -1)
    return i in all ? i : from
  }
  const d = key === 'ArrowDown' ? 1 : -1
  const beyond = all.map((o, i) => ({ i, dy: (o.y - me.y) * d, dx: Math.abs(o.x - me.x), h: o.h })).filter((o) => o.dy >= Math.max(o.h, me.h) / 2)
  if (!beyond.length) return from
  const near = Math.min(...beyond.map((o) => o.dy))
  const line = beyond.filter((o) => o.dy < near + me.h / 2)
  return line.reduce((a, b) => (b.dx < a.dx ? b : a)).i
}

/**
 * The keyboard of a popup under a toolbar button (the wrapper `ref` holds both), the same for all of them:
 * opened from its button it takes the focus, on the choice that is on; the arrows, Home and End move among the choices,
 * from the document too, which keeps the focus when the popup is opened with the mouse (another field keeps its arrows,
 * see `isOtherField`); Escape closes it, as does Tab
 * out of it, and the focus goes back to where it came from (its button, or the document with its selection).
 * `keepArrows`: with the focus outside of the popup the arrows stay where they are.
 */
export function usePopup(ref: RefObject<HTMLElement | null>, open: boolean, setClosed: () => void, opts: { disabled?: boolean; keepArrows?: boolean } = {}) {
  const cb = useRef(setClosed)
  cb.current = setClosed
  const back = useRef<HTMLElement | null>(null)
  const { disabled, keepArrows } = opts

  const pop = () => [...(ref.current?.children ?? [])].find((x) => x.matches(POP)) as HTMLElement | undefined
  const active = () => (ref.current?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement as HTMLElement | null | undefined
  /** closes it; the focus, when it is in the popup, goes back first */
  const close = useCallback(() => {
    const box = pop()
    if (box?.contains(active() ?? null)) {
      const to = back.current?.isConnected ? back.current : ref.current?.querySelector<HTMLElement>('button, [tabindex]')
      if (to) focusWithSelection(to)
    }
    cb.current()
  }, []) // eslint-disable-line react-hooks/exhaustive-deps

  const onMouseDownCapture = useDismiss(ref, open, () => cb.current())
  useOnlyPopup(ref, open, () => cb.current())

  // a button that is disabled has no popup, and does not show it again when it is not
  useEffect(() => {
    if (open && disabled) cb.current()
  }, [open, disabled])

  useEffect(() => {
    if (!open || disabled) return
    const choices = () => [...(pop()?.querySelectorAll<HTMLElement>(FOCUSABLE) ?? [])].filter((x) => x.getClientRects().length)
    const enter = () => {
      const all = choices()
      const to = all.find((x) => x.matches('.on')) ?? all[0]
      to?.focus({ preventScroll: true })
    }
    const now = active()
    if (now && ref.current?.contains(now) && !pop()?.contains(now)) enter()

    const on = (e: KeyboardEvent) => {
      const box = pop()
      if (!box || e.isComposing || e.ctrlKey || e.metaKey || e.altKey || (e.shiftKey && e.key !== 'Tab')) return
      const target = e.composedPath()[0] as HTMLElement
      // (the keys of the host page, and of a list that is open in the popup)
      const root = box.closest('.de-root')
      if ((root && target !== docOf(box).body && !root.contains(target)) || box.querySelector(INNER)) return
      const inside = box.contains(target)
      if (e.key === 'Tab') {
        // within the popup Tab is the browser's; past its last stop (Shift: its first) it closes it, and the focus is
        // back where it came from
        const beyond = e.shiftKey ? Node.DOCUMENT_POSITION_PRECEDING : Node.DOCUMENT_POSITION_FOLLOWING
        if (!inside || choices().some((x) => x !== target && x.tabIndex >= 0 && target.compareDocumentPosition(x) & beyond)) return
        close()
      } else if (e.key === 'Escape') close()
      else if (e.key === 'Enter' && e.repeat && inside && !isTextEntry(target)) {
        // (the Enter that opened it, held down: not a choice)
      } else if (ARROWS.includes(e.key)) {
        if (inside ? isTextEntry(target) || (e.key === 'ArrowDown' && target.matches('[aria-haspopup]')) : !ref.current?.contains(target) && (keepArrows || isOtherField(target))) return
        const all = choices()
        const at = all.indexOf(target)
        if (at < 0) enter()
        else {
          const to = all[
            neighbor(
              all.map((x) => {
                const r = x.getBoundingClientRect()
                return { x: r.left + r.width / 2, y: r.top + r.height / 2, h: r.height }
              }),
              at,
              e.key,
              getComputedStyle(box).direction === 'rtl',
            )
          ]
          to.focus({ preventScroll: true })
        }
      } else return
      e.preventDefault()
      e.stopPropagation()
    }
    const win = winOf(ref.current)
    win.addEventListener('keydown', on, true)
    return () => win.removeEventListener('keydown', on, true)
  }, [open, disabled]) // eslint-disable-line react-hooks/exhaustive-deps

  const wrap = {
    onMouseDownCapture,
    onFocus: (e: ReactFocusEvent) => {
      const box = pop()
      const from = e.relatedTarget as HTMLElement | null
      if (box?.contains(e.target) && !box.contains(from)) back.current = from
    },
    onBlur: (e: ReactFocusEvent) => {
      const to = e.relatedTarget as HTMLElement | null
      if (open && to && !ref.current?.contains(to) && ref.current?.closest('.de-root')?.contains(to)) cb.current()
    },
  }
  return { close, wrap }
}
