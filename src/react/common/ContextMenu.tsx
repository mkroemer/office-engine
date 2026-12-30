import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { focusWithSelection } from '../edit/input'
import { Icon, type IconName } from '../edit/Toolbar'
import { activeIn, byKeyboard, deepActive } from './focus'
import { langOf, useStrings } from '../strings'
import { docOf, winOf } from './dom'

export interface MenuItem {
  label: string
  /** the label is a name of the document's own (a style), not a text of the viewer */
  own?: boolean
  /** what picking the item does (an item with `items` opens them instead) */
  run?: () => void
  disabled?: boolean
  /** separator above this item */
  sep?: boolean
  /** shortcut / secondary text */
  hint?: string
  icon?: IconName
  /** small section title above this item */
  head?: string
  /** submenu: the item opens these beside it */
  items?: MenuItem[]
}

/** next enabled item from `from` in direction `d` (wraps); `from` itself when there is none */
function step(items: MenuItem[], from: number, d: number): number {
  const n = items.length
  let i = from
  for (let k = 0; k < n; k++) {
    i = (i + d + n) % n
    if (!items[i].disabled) return i
  }
  return from
}

/** `focus`: the highlighted row has the keyboard (a menu the keyboard opened) */
function Rows(props: { items: MenuItem[]; hi: number; open?: number; focus?: boolean; /** counts the keys that moved the highlight */ keys?: number; onHover: (i: number) => void; onPick: (i: number) => void; rowRef?: (i: number, el: HTMLButtonElement | null) => void }) {
  const { items, hi, open } = props
  const buttons = useRef<(HTMLButtonElement | null)[]>([])
  useEffect(() => {
    if (props.focus) buttons.current[hi]?.focus({ preventScroll: true })
  })
  // a menu higher than the window scrolls: the row the keys are at is in view (not the one under the pointer, which
  // would move from under it)
  useEffect(() => {
    const row = buttons.current[hi]
    const box = row?.closest<HTMLElement>('.de-ctx')
    if (!props.keys || !row || !box) return
    // (by the offsets, which no transform around the viewer changes, and not `scrollIntoView`, which moves the page too)
    const top = row.offsetTop
    if (top < box.scrollTop) box.scrollTop = top
    else if (top + row.offsetHeight > box.scrollTop + box.clientHeight) box.scrollTop = top + row.offsetHeight - box.clientHeight
  }, [hi, props.keys])
  return (
    <>
      {items.map((it, i) => (
        <div key={i} className="de-ctx-row">
          {it.sep && i > 0 && <div className="de-ctx-sep" role="separator" />}
          {it.head && <div className="de-ctx-head">{it.head}</div>}
          <button
            ref={(el) => {
              buttons.current[i] = el
              props.rowRef?.(i, el)
            }}
            type="button"
            tabIndex={-1}
            role="menuitem"
            aria-haspopup={it.items ? 'menu' : undefined}
            aria-expanded={it.items ? open === i : undefined}
            className={i === hi || i === open ? 'de-ctx-hi' : undefined}
            disabled={it.disabled}
            onMouseEnter={() => props.onHover(i)}
            onClick={() => props.onPick(i)}
          >
            <span className="de-ctx-icon">{it.icon && <Icon name={it.icon} size={16} />}</span>
            <span className="de-ctx-label" lang={it.own ? '' : undefined}>{it.label}</span>
            {it.hint && <span className="de-ctx-hint">{it.hint}</span>}
            {it.items && (
              <span className="de-ctx-more">
                <Icon name="chevron" size={14} />
              </span>
            )}
          </button>
        </div>
      ))}
    </>
  )
}

/**
 * Where a position:fixed box's containing block starts on screen, and how much it is scaled there. That is the
 * viewport unless an ancestor has a transform (or zoom), which then makes it the frame of the box: a box placed at
 * viewport coordinates lands off the pointer. Measured with the box at (0, 0) of its frame.
 */
function frame(el: HTMLElement) {
  const { left, top } = el.style
  el.style.left = '0px'
  el.style.top = '0px'
  const o = el.getBoundingClientRect()
  el.style.left = left
  el.style.top = top
  return {
    x: o.left,
    y: o.top,
    w: o.width,
    h: o.height,
    sx: o.width && el.offsetWidth ? o.width / el.offsetWidth : 1,
    sy: o.height && el.offsetHeight ? o.height / el.offsetHeight : 1,
  }
}

/** submenu panel beside its row, kept inside the viewport (opens to the left when there is no room) */
function Sub(props: { /** how far the menu is scrolled: the row beside which this stands moves with it */ scrolled: number; keys: number; anchor: HTMLElement; items: MenuItem[]; hi: number; focus: boolean; onHover: (i: number) => void; onPick: (i: number) => void; onEnter: () => void }) {
  const ref = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState<{ left: number; top: number } | null>(null)
  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const a = props.anchor.getBoundingClientRect()
    const f = frame(el)
    const vw = docOf(el).documentElement.clientWidth
    const vh = docOf(el).documentElement.clientHeight
    const left = a.right + f.w > vw - 4 ? Math.max(4, a.left - f.w) : a.right
    const top = Math.max(4, Math.min(a.top - 6, vh - f.h - 4))
    setPos({ left: (left - f.x) / f.sx, top: (top - f.y) / f.sy })
  }, [props.anchor, props.items.length, props.scrolled])
  return (
    <div ref={ref} className="de-ctx de-ctx-sub" style={pos ?? { left: 0, top: 0, visibility: 'hidden' }} role="menu" onMouseEnter={props.onEnter}>
      {/* (not before the panel is placed: what is not shown takes no focus) */}
      <Rows items={props.items} hi={props.hi} keys={props.keys} focus={props.focus && !!pos} onHover={props.onHover} onPick={props.onPick} />
    </div>
  )
}

/**
 * Right-click menu at viewport coordinates. Opened with the pointer it takes no focus from the editor; opened by the
 * keyboard it has the focus, on the item the keys are at, and gives it back, with the selection, before the item runs.
 */
export function ContextMenu({ x, y, items, onClose }: { x: number; y: number; items: MenuItem[]; onClose: () => void }) {
  const ref = useRef<HTMLDivElement>(null)
  const rows = useRef<(HTMLButtonElement | null)[]>([])
  const [pos, setPos] = useState({ left: x, top: y })
  const [keyed] = useState(byKeyboard)
  const [hi, setHi] = useState(() => (keyed ? step(items, -1, 1) : -1))
  /** the open submenu: its row, and the item highlighted in it */
  const [sub, setSub] = useState<{ at: number; hi: number } | null>(null)
  /** what had the keyboard as the menu opened */
  const opener = useRef<HTMLElement | null>(null)
  useLayoutEffect(() => {
    const now = keyed && ref.current ? activeIn(ref.current) : null
    // (run again, as React does in development, the focus is in the menu by then: that is not what opened it)
    if (now && !ref.current!.contains(now)) opener.current = now
  }, [keyed])
  /** the focus, when it is in the menu, back to where it was */
  const giveBack = () => {
    const menu = ref.current
    const to = opener.current
    if (menu && to?.isConnected && menu.contains(activeIn(menu))) focusWithSelection(to)
  }
  const close = useRef(onClose)
  close.current = () => {
    giveBack()
    onClose()
  }
  // closed from outside (read-only now, or what it was of is gone): the focus it had goes back. After the menu is
  // really gone: in development React takes effects down and puts them up again while the menu stays
  const mounted = useRef(false)
  useLayoutEffect(() => {
    mounted.current = true
    const menu = ref.current
    return () => {
      mounted.current = false
      if (!menu?.contains(activeIn(menu))) return
      queueMicrotask(() => {
        const to = opener.current
        if (mounted.current || !to?.isConnected) return
        const now = deepActive(to.ownerDocument)
        if (!now || now === to.ownerDocument.body || !now.isConnected) focusWithSelection(to)
      })
    }
  }, [])
  /** closes the submenu a moment after the pointer left its row (time to reach the panel across other rows) */
  const leave = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const stay = () => clearTimeout(leave.current)
  useEffect(() => stay, [])

  // keep inside the viewport (flip up / left when needed)
  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const f = frame(el)
    const vw = docOf(el).documentElement.clientWidth
    const vh = docOf(el).documentElement.clientHeight
    const left = x + f.w > vw - 4 ? Math.max(4, x - f.w) : x
    const top = y + f.h > vh - 4 ? Math.max(4, Math.min(y - f.h, vh - f.h - 4)) : y
    setPos({ left: (left - f.x) / f.sx, top: (top - f.y) / f.sy })
  }, [x, y])

  /** the keys that moved a highlight, and how far the menu is scrolled */
  const [moves, setMoves] = useState(0)
  const [scrolled, setScrolled] = useState(0)
  // the wheel over the menu is the menu's: not the document's under it, nor the page's at the menu's end
  useEffect(() => {
    const menu = ref.current
    if (!menu) return
    const wheel = (e: WheelEvent) => {
      // (with Ctrl or ⌘ it zooms)
      if (e.ctrlKey || e.metaKey) return
      const box = (e.target as Element).closest<HTMLElement>('.de-ctx') ?? menu
      e.stopPropagation()
      if (e.deltaY < 0 ? box.scrollTop <= 0 : box.scrollTop + box.clientHeight >= box.scrollHeight - 1) e.preventDefault()
    }
    menu.addEventListener('wheel', wheel, { passive: false })
    return () => menu.removeEventListener('wheel', wheel)
  }, [])

  const subItems = sub ? items[sub.at]?.items : undefined
  const openSub = (at: number, first = -1) => {
    stay()
    setSub((s) => (s?.at === at && first < 0 ? s : { at, hi: first }))
  }
  const pick = (list: MenuItem[], i: number, at?: number) => {
    const it = list[i]
    if (!it || it.disabled) return
    if (it.items && at === undefined) return openSub(i)
    close.current()
    it.run?.()
  }

  useEffect(() => {
    const down = (e: MouseEvent) => {
      if (ref.current && !e.composedPath().includes(ref.current)) close.current()
    }
    const key = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (subItems) setSub(null)
        else close.current()
      } else if (e.key === 'Tab') close.current()
      else if (subItems && sub) {
        if (e.key === 'ArrowDown') setSub({ at: sub.at, hi: step(subItems, sub.hi, 1) })
        else if (e.key === 'ArrowUp') setSub({ at: sub.at, hi: step(subItems, sub.hi < 0 ? 0 : sub.hi, -1) })
        else if (e.key === 'ArrowLeft') setSub(null)
        else if (e.key === 'Enter') pick(subItems, sub.hi, sub.at)
        else return
      } else if (e.key === 'ArrowDown') setHi((h) => step(items, h, 1))
      else if (e.key === 'ArrowUp') setHi((h) => step(items, h < 0 ? 0 : h, -1))
      else if (e.key === 'Home') setHi(step(items, -1, 1))
      else if (e.key === 'End') setHi(step(items, 0, -1))
      else if ((e.key === 'ArrowRight' || e.key === 'Enter') && items[hi]?.items && !items[hi].disabled) openSub(hi, step(items[hi].items!, -1, 1))
      else if (e.key === 'Enter') pick(items, hi)
      else return
      setMoves((n) => n + 1)
      e.preventDefault()
      e.stopPropagation()
    }
    const away = () => close.current()
    const win = winOf(ref.current)
    win.addEventListener('mousedown', down, true)
    win.addEventListener('keydown', key, true)
    win.addEventListener('blur', away)
    win.addEventListener('resize', away)
    return () => {
      win.removeEventListener('mousedown', down, true)
      win.removeEventListener('keydown', key, true)
      win.removeEventListener('blur', away)
      win.removeEventListener('resize', away)
    }
  })

  const lang = langOf(useStrings())
  const anchor = sub ? rows.current[sub.at] : null
  return (
    <div
      ref={ref}
      className="de-ctx"
      lang={lang}
      style={pos}
      role="menu"
      onMouseDown={(e) => e.preventDefault()}
      onContextMenu={(e) => e.preventDefault()}
      onScroll={(e) => e.target === e.currentTarget && setScrolled(e.currentTarget.scrollTop)}
      // the keyboard taken elsewhere (F6) closes the menu it was in
      onBlur={(e) => e.relatedTarget && !e.currentTarget.contains(e.relatedTarget) && onClose()}
    >
      <Rows
        items={items}
        hi={hi}
        keys={moves}
        open={sub?.at}
        focus={keyed && !(sub && sub.hi >= 0)}
        rowRef={(i, el) => (rows.current[i] = el)}
        onHover={(i) => {
          setHi(i)
          const it = items[i]
          if (it.items && !it.disabled) openSub(i)
          else if (sub) {
            stay()
            leave.current = setTimeout(() => setSub(null), 250)
          }
        }}
        onPick={(i) => pick(items, i)}
      />
      {sub && subItems && anchor && (
        <Sub scrolled={scrolled} keys={moves} anchor={anchor} items={subItems} hi={sub.hi} focus={keyed && sub.hi >= 0} onEnter={stay} onHover={(i) => setSub({ at: sub.at, hi: i })} onPick={(i) => pick(subItems, i, sub.at)} />
      )}
    </div>
  )
}
