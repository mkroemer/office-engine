import { useEffect, useRef, useState, type ReactNode } from 'react'
import { isTextEntry, useIsoLayoutEffect } from '../common/hooks'
import { cmd, keyOf } from '../common/keys'
import { Btn } from '../edit/Toolbar'
import { langOf, useStrings } from '../strings'

export interface Match {
  pa: string
  a: number
  b: number
  bi: number
}

export function FindBar(props: {
  query: string
  index: number
  count: number
  /** there are more matches than `count` */
  more?: boolean
  editable: boolean
  onQuery: (q: string) => void
  onNav: (d: 1 | -1) => void
  /** goes to the first match, which a new search shows but has not yet selected */
  onFirst: () => void
  onClose: () => void
  /** `back`: the matches were last gone through upward (the previous one asked for) */
  onReplace: (text: string, all: boolean, back: boolean) => void
  /** Ctrl/⌘+Z and its opposite after a replace: the document's, not a field's own */
  onUndo: (redo: boolean) => void
  placeholder?: string
  /** extra controls (match case…) under the search row */
  options?: ReactNode
  /** open with the replace row visible */
  replace?: boolean
  /** a new value puts the keyboard in the field again (Ctrl/⌘+F with the bar open); 0: the bar is put back, unasked */
  tick?: number
}) {
  const ref = useRef<HTMLInputElement>(null)
  /** nothing was typed in the bar since the last replace */
  const replaced = useRef(false)
  /** a new search: forward navigation starts at its first match (#287) */
  const pendingFirst = useRef(false)
  /** the way the matches were gone through last: Replace goes on that way */
  const back = useRef(false)
  const nav = (d: 1 | -1) => {
    back.current = d === -1
    if (pendingFirst.current && props.count > 0) {
      pendingFirst.current = false
      if (d === 1 && props.index === 0) return props.onFirst()
    }
    props.onNav(d)
  }
  const t = useStrings()
  const [rep, setRep] = useState('')
  const [showRep, setShowRep] = useState(!!props.replace)
  useEffect(() => {
    if (props.tick === 0) return
    ref.current?.focus()
    ref.current?.select()
    if (props.replace) setShowRep(true)
  }, [props.tick]) // eslint-disable-line react-hooks/exhaustive-deps
  // a button that has the keyboard and nothing left to do is disabled, and its keys would go nowhere: to the field
  useIsoLayoutEffect(() => {
    const bar = ref.current?.closest('.de-find')
    if (bar?.querySelector('button:disabled:focus')) ref.current?.focus()
  }, [props.count])
  const replace = (all: boolean) => {
    replaced.current = true
    pendingFirst.current = false
    props.onReplace(rep, all, back.current)
  }
  return (
    <div
      className="de-find"
      lang={langOf(t)}
      role="search"
      onInput={(e) => {
        if (isTextEntry(e.target)) replaced.current = false
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') return props.onClose()
        const k = keyOf(e)
        if (!props.editable || !replaced.current || !cmd(e) || e.altKey || (k !== 'z' && k !== 'y')) return
        e.preventDefault()
        props.onUndo(k === 'y' || e.shiftKey)
      }}
    >
      <div className="de-find-row">
        <input
          ref={ref}
          value={props.query}
          placeholder={props.placeholder ?? t.find.placeholder}
          aria-label={t.find.label}
          onChange={(e) => {
            pendingFirst.current = true
            back.current = false
            props.onQuery(e.target.value)
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault()
              nav(e.shiftKey ? -1 : 1)
            }
          }}
        />
        <span className="de-find-count" role="status">{props.query ? (props.count ? `${Math.min(props.index + 1, props.count)} / ${props.count}${props.more ? '+' : ''}` : props.more ? '0+' : '0 / 0') : ''}</span>
        <Btn icon="up" title={t.find.prev} onClick={() => nav(-1)} disabled={!props.count} />
        <Btn icon="down" title={t.find.next} onClick={() => nav(1)} disabled={!props.count} />
        {props.editable && <Btn icon="replace" title={t.find.replace} active={showRep} onClick={() => setShowRep((v) => !v)} />}
        <Btn icon="close" title={t.find.close} onClick={props.onClose} />
      </div>
      {props.options && <div className="de-find-row de-find-opts">{props.options}</div>}
      {props.editable && showRep && (
        <div className="de-find-row">
          <input value={rep} placeholder={t.find.replaceWith} aria-label={t.find.replaceWith} onChange={(e) => setRep(e.target.value)} />
          <button type="button" className="de-btn" disabled={!props.count} onClick={() => replace(false)}>
            {t.find.replace}
          </button>
          <button type="button" className="de-btn" disabled={!props.count && !props.more} onClick={() => replace(true)}>
            {t.find.replaceAll}
          </button>
        </div>
      )}
    </div>
  )
}
