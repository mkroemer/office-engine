/**
 * One tab stop for a row of controls, a toolbar or a tab list (the ARIA practice): the arrows, Home and End move inside
 * it, Tab leaves it. Read from the DOM, so that it holds for whatever stands in the row: the viewer's buttons, a host's
 * own components, what is disabled, hidden or moved into the “more” menu.
 */
import { useEffect, useRef, type KeyboardEvent as ReactKeyboardEvent, type RefObject } from 'react'
import { activeIn, controlsIn } from './focus'
import { useIsoLayoutEffect } from './hooks'

/** what lies over the row from a control of it: its keys are its own */
const POPUPS = '.de-tb-pop, .de-dd-pop, [role="menu"], [role="listbox"], [role="dialog"]'
/** a field whose Left and Right move its caret first */
const TEXT = /^(text|search|email|url|tel|password|number|)$/

/** the controls of the row `row`: not those of a popup in it, nor a field that keeps its keys (a sheet's name being typed) */
function itemsOf(row: HTMLElement) {
  return controlsIn(row).filter((x) => {
    const popup = x.closest(POPUPS)
    return (!popup || popup === row || !row.contains(popup)) && !x.matches('.de-tab-input')
  })
}

export function useRoving(ref: RefObject<HTMLElement | null>) {
  /** the control the keyboard was last on, and whether it is on one now */
  const last = useRef<HTMLElement | null>(null)
  const inside = useRef(false)
  /** what each control was last given here, and those somebody else wrote back to: they are left as they are */
  const given = useRef(new WeakMap<HTMLElement, number>())
  const theirs = useRef(new WeakSet<HTMLElement>())
  const give = (x: HTMLElement, tab: number) => {
    if (theirs.current.has(x)) return
    const before = given.current.get(x)
    if (before !== undefined && x.tabIndex !== before) return void theirs.current.add(x)
    if (x.tabIndex !== tab || !x.hasAttribute('tabindex')) x.tabIndex = tab
    given.current.set(x, tab)
  }

  const sync = useRef(() => {})
  /** once before the next frame: the row is drawn again with every key typed, and reading it asks for the layout */
  const due = useRef(0)
  const later = useRef(() => {
    due.current ||= requestAnimationFrame(() => {
      due.current = 0
      sync.current()
    })
  })
  sync.current = () => {
    const row = ref.current
    if (!row) return
    const items = itemsOf(row)
    const focused = activeIn(row)
    const selected = items.find((x) => x.getAttribute('aria-selected') === 'true')
    const usable = (x: HTMLElement | null) => (x && items.includes(x) ? x : null)
    // (a tab list is entered on the tab that is shown)
    const current = usable(focused) ?? selected ?? usable(last.current) ?? items[0]
    for (const x of items) give(x, x === current ? 0 : -1)
    // the control under the keyboard was disabled, or went: the one beside it has it, not the page
    const had = last.current
    if (inside.current && had && !usable(had) && current && (!focused || focused === had || focused === row.ownerDocument.body)) {
      const near = had.isConnected ? items.find((x) => had.compareDocumentPosition(x) & Node.DOCUMENT_POSITION_FOLLOWING) ?? items[items.length - 1] : current
      give(near, 0)
      if (near !== current) give(current, -1)
      near.focus({ preventScroll: true })
    }
  }

  useIsoLayoutEffect(() => later.current())
  /** the row listened to (it may be drawn after the component that has this hook), and how to let it go */
  const held = useRef<{ row: HTMLElement; off: () => void } | null>(null)
  useEffect(() => {
    const row = ref.current
    if (row === held.current?.row) return
    held.current?.off()
    held.current = null
    if (!row) return
    // (a host's component draws itself again without this one doing so)
    const watch = new MutationObserver(() => later.current())
    watch.observe(row, { subtree: true, childList: true, attributes: true, attributeFilter: ['disabled', 'tabindex', 'hidden', 'style', 'class', 'aria-selected'] })
    const into = (e: FocusEvent) => {
      inside.current = true
      const to = e.target as HTMLElement
      // (in a popup of a control, or a field that keeps its keys: no control of the row has the keyboard)
      last.current = itemsOf(row).includes(to) ? to : null
      sync.current()
    }
    const out = (e: FocusEvent) => {
      const to = e.relatedTarget as Node | null
      if (to && !row.contains(to)) inside.current = false
    }
    const away = (e: Event) => {
      if (!e.composedPath().includes(row)) inside.current = false
    }
    row.addEventListener('focusin', into)
    row.addEventListener('focusout', out)
    row.ownerDocument.addEventListener('pointerdown', away, true)
    held.current = {
      row,
      off: () => {
        watch.disconnect()
        row.removeEventListener('focusin', into)
        row.removeEventListener('focusout', out)
        row.ownerDocument.removeEventListener('pointerdown', away, true)
      },
    }
  })
  useEffect(
    () => () => {
      held.current?.off()
      held.current = null
      cancelAnimationFrame(due.current)
      due.current = 0
    },
    [],
  )

  return (e: ReactKeyboardEvent) => {
    const row = ref.current
    if (!row || e.defaultPrevented || e.ctrlKey || e.metaKey || e.altKey || e.shiftKey) return
    if (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight' && e.key !== 'Home' && e.key !== 'End') return
    const items = itemsOf(row)
    const target = e.target as HTMLInputElement
    const i = items.indexOf(target)
    if (i < 0 || target.type === 'range' || target.type === 'radio') return
    if (target.matches('input, textarea') && TEXT.test(target.getAttribute('type') ?? '')) {
      if (e.key === 'Home' || e.key === 'End') return
      // the caret first: the row takes the arrow where the caret has nowhere to go
      const edge = e.key === 'ArrowLeft' ? 0 : target.value.length
      if (target.selectionStart !== null && (target.selectionStart !== edge || target.selectionEnd !== edge)) return
    }
    e.preventDefault()
    e.stopPropagation()
    const rtl = getComputedStyle(row).direction === 'rtl'
    const n = items.length
    const to = e.key === 'Home' ? 0 : e.key === 'End' ? n - 1 : (i + ((e.key === 'ArrowRight') !== rtl ? 1 : -1) + n) % n
    items[to].focus()
  }
}
