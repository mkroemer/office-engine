import { memo, useCallback, useEffect, useLayoutEffect, useRef, useState, type ReactNode } from 'react'
import { initialsOf, timeText, type CommentUser, type DocComment } from '../../core/comments'
import { PEER_COLORS } from '../../collab/protocol'
import { deepActive, focusDocument, returnToDocument } from '../common/focus'
import { ContextMenu, type MenuItem } from '../common/ContextMenu'
import { ConfirmDialog } from '../common/Dialog'
import { Icon } from '../edit/Toolbar'
import { useCommentsState, type CommentsCtl, type PlacedThread, type Unsent } from './Comments'
import { langOf, useStrings, type Strings } from '../strings'
import { shortcut } from '../common/keys'

/** shortcut that starts a comment on the selection */
export const commentKeys = (t: Strings) => shortcut('mod+alt+m', t)

function colorOf(u: CommentUser): string {
  const key = u.id ?? u.name
  let h = 0
  for (let i = 0; i < key.length; i++) h = (h * 31 + key.charCodeAt(i)) >>> 0
  return PEER_COLORS[h % PEER_COLORS.length]
}

function ago(iso: string, now: number, str: Strings): string {
  const t = Date.parse(iso)
  if (!Number.isFinite(t)) return ''
  const s = Math.max(0, (now - t) / 1000)
  if (s < 45) return str.comments.justNow
  if (s < 3600) return str.comments.minutesAgo(Math.round(s / 60))
  if (s < 86400) return str.comments.hoursAgo(Math.round(s / 3600))
  if (s < 7 * 86400) return str.comments.daysAgo(Math.round(s / 86400))
  const d = new Date(t)
  return d.toLocaleDateString(str.locale, { month: 'short', day: 'numeric', ...(d.getFullYear() !== new Date(now).getFullYear() ? { year: 'numeric' } : {}) })
}

/** comment text with its mentions set apart */
function Text({ c }: { c: DocComment }) {
  const names = (c.mentions ?? []).map((m) => '@' + m.name).sort((a, b) => b.length - a.length)
  if (!names.length) return <div className="de-cm-text">{c.text}</div>
  const out: ReactNode[] = []
  let rest = c.text
  for (let k = 0; rest; k++) {
    let at = -1
    let name = ''
    for (const n of names) {
      const i = rest.indexOf(n)
      if (i >= 0 && (at < 0 || i < at)) {
        at = i
        name = n
      }
    }
    if (at < 0) {
      out.push(rest)
      break
    }
    if (at > 0) out.push(rest.slice(0, at))
    out.push(
      <span key={k} className="de-cm-at">
        {name}
      </span>,
    )
    rest = rest.slice(at + name.length)
  }
  return <div className="de-cm-text">{out}</div>
}

function Avatar({ u }: { u: CommentUser }) {
  return (
    <span className="de-cm-ava" style={{ background: colorOf(u) }} aria-hidden>
      {(u.initials || initialsOf(u.name)).slice(0, 2)}
    </span>
  )
}

/** text box for comments: Enter posts (Shift+Enter: new line), "@" suggests people */
export function Composer(props: {
  ctl: CommentsCtl
  placeholder: string
  submit: string
  /** where what is typed is kept: the box starts from it, and it outlives the box */
  keep: Unsent
  /** not 0: take the keyboard, again whenever it changes */
  autoFocus?: number
  onSubmit: (text: string, mentions: CommentUser[]) => Promise<boolean>
  onCancel?: () => void
  /** what is typed cannot be posted (it has no place): no button for it */
  noSubmit?: boolean
}) {
  const { ctl } = props
  const str = useStrings()
  const [text, setText] = useState(props.keep.text)
  const [mentions, setMentions] = useState<CommentUser[]>(props.keep.mentions)
  const [pop, setPop] = useState<{ at: number; end: number; list: CommentUser[]; hi: number } | null>(null)
  const [busy, setBusy] = useState(false)
  const ref = useRef<HTMLTextAreaElement>(null)
  const query = useRef(0)
  // another box in the place of the one that was (the text of the comment changed in the file): what it holds is shown
  const [from, setFrom] = useState(props.keep)
  if (from !== props.keep) {
    setFrom(props.keep)
    setText(props.keep.text)
    setMentions(props.keep.mentions)
  }
  /** caret to put back once a picked mention is in the text (before anything typed next lands) */
  const caretNext = useRef<number | null>(null)
  const canMention = !!ctl.opts.mentions

  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    el.style.height = 'auto'
    el.style.height = `${Math.min(el.scrollHeight, 200)}px`
    if (caretNext.current !== null) {
      el.focus()
      el.setSelectionRange(caretNext.current, caretNext.current)
      caretNext.current = null
    }
  }, [text])
  // in the commit itself: no key can come between the box appearing and it having the keyboard
  useLayoutEffect(() => {
    if (!props.autoFocus) return
    const el = ref.current
    el?.focus({ preventScroll: true })
    el?.setSelectionRange(el.value.length, el.value.length)
    // done: a box mounted again later (the panel reopened) leaves the keyboard where it is
    props.keep.focus = 0
  }, [props.autoFocus])

  const lookup = (value: string, caret: number) => {
    if (!canMention) return
    const m = /(^|[\s(])@([^\s@]{0,30}(?: [^\s@]{0,30})?)$/.exec(value.slice(0, caret))
    if (!m) return setPop(null)
    const at = caret - m[2].length - 1
    const n = ++query.current
    void ctl.people(m[2]).then((list) => {
      if (n !== query.current) return
      if (!list.length && m[2].includes(' ')) return setPop(null)
      setPop({ at, end: caret, list, hi: 0 })
    })
  }
  const type = (value: string) => {
    setText(value)
    props.keep.text = value
  }
  const pick = (u: CommentUser) => {
    if (!pop) return
    const ins = `@${u.name} `
    const next = text.slice(0, pop.at) + ins + text.slice(pop.end)
    type(next)
    const ms = mentions.some((m) => (m.id ?? m.name) === (u.id ?? u.name)) ? mentions : [...mentions, u]
    setMentions(ms)
    props.keep.mentions = ms
    setPop(null)
    query.current++
    caretNext.current = pop.at + ins.length
  }
  const send = async () => {
    if (busy || !text.trim()) return
    setBusy(true)
    const used = mentions.filter((m) => text.includes('@' + m.name))
    const ok = await props.onSubmit(text, used)
    setBusy(false)
    if (ok) {
      setText('')
      setMentions([])
    }
  }
  return (
    <div className="de-cm-compose" onClick={(e) => e.stopPropagation()}>
      <textarea
        ref={ref}
        rows={1}
        value={text}
        placeholder={props.placeholder}
        aria-label={props.placeholder}
        disabled={busy}
        onChange={(e) => {
          type(e.target.value)
          lookup(e.target.value, e.target.selectionStart)
        }}
        onKeyDown={(e) => {
          e.stopPropagation()
          if (e.nativeEvent.isComposing) return
          if (pop?.list.length) {
            if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
              e.preventDefault()
              const d = e.key === 'ArrowDown' ? 1 : -1
              setPop({ ...pop, hi: (pop.hi + d + pop.list.length) % pop.list.length })
              return
            }
            if (e.key === 'Enter' || e.key === 'Tab') {
              e.preventDefault()
              pick(pop.list[pop.hi])
              return
            }
          }
          if (e.key === 'Escape') {
            e.preventDefault()
            const root = e.currentTarget.closest('.de-root')
            if (pop) setPop(null)
            else if (props.onCancel) {
              // (the box goes with what it held: the keyboard is not left on the page)
              returnToDocument(e.currentTarget)
              props.onCancel()
            } else if (root) focusDocument(root)
            return
          }
          if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault()
            void send()
          }
        }}
        onBlur={() => setTimeout(() => setPop(null), 150)}
      />
      {pop && pop.list.length > 0 && (
        <div className="de-cm-pop" role="listbox">
          {pop.list.map((u, i) => (
            <button
              key={u.id ?? u.name}
              type="button"
              role="option"
              aria-selected={i === pop.hi}
              className={i === pop.hi ? 'on' : undefined}
              onMouseDown={(e) => {
                e.preventDefault()
                pick(u)
              }}
            >
              <Avatar u={u} />
              <span>{u.name}</span>
            </button>
          ))}
        </div>
      )}
      <div className="de-cm-actions" lang={langOf(str)}>
        {canMention && <span className="de-cm-tip">{str.comments.mentionTip}</span>}
        {props.onCancel && (
          <button type="button" className="de-btn" onClick={props.onCancel}>
            {str.common.cancel}
          </button>
        )}
        {!props.noSubmit && (
          <button type="button" className="de-btn de-btn-primary" disabled={busy || !text.trim()} onClick={() => void send()}>
            {props.submit}
          </button>
        )}
      </div>
    </div>
  )
}

function Item({ ctl, c, root, now, onMenu }: { ctl: CommentsCtl; c: DocComment; root?: boolean; now: number; onMenu: (c: DocComment, el: HTMLElement) => void }) {
  const editing = ctl.editBox(c.id)
  const str = useStrings()
  const mine = ctl.isMine(c)
  const can = ctl.canComment
  return (
    <div className="de-cm-item" data-comment={c.id}>
      <div className="de-cm-head">
        <Avatar u={c.author} />
        <div className="de-cm-who">
          <span className="de-cm-name">{c.author.name}</span>
          <time className="de-cm-time" lang={langOf(str)} dateTime={c.time} title={timeText(c.time, str.locale)}>
            {ago(c.time, now, str)}
          </time>
        </div>
        {root && can && (
          <button
            type="button"
            lang={langOf(str)}
            className="de-tb de-cm-icon"
            title={c.done ? str.comments.reopen : str.comments.resolve}
            aria-label={c.done ? str.comments.reopenThread : str.comments.resolveThread}
            onClick={(e) => {
              e.stopPropagation()
              void ctl.resolve(c.id, !c.done)
            }}
          >
            <Icon name={c.done ? 'rotateCcw' : 'check'} size={16} />
          </button>
        )}
        {can && mine && (
          <button
            type="button"
            lang={langOf(str)}
            className="de-tb de-cm-icon"
            title={str.comments.more}
            aria-label={str.comments.moreActions}
            aria-haspopup="menu"
            onClick={(e) => {
              e.stopPropagation()
              onMenu(c, e.currentTarget)
            }}
          >
            <Icon name="more" size={16} />
          </button>
        )}
      </div>
      {editing && can ? (
        <Composer
          ctl={ctl}
          placeholder={str.comments.editPlaceholder}
          submit={str.common.save}
          keep={editing}
          autoFocus={editing.focus}
          onSubmit={(t, m) => ctl.edit(c.id, t, m)}
          onCancel={() => ctl.cancelEdit(c.id)}
        />
      ) : (
        <Text c={c} />
      )}
    </div>
  )
}

interface ThreadProps {
  ctl: CommentsCtl
  t: PlacedThread
  active: boolean
  now: number
  onMenu: (c: DocComment, el: HTMLElement) => void
  /** what the card reads from the controller, which changes in place (`cardState`) */
  state: unknown[]
}

/**
 * Everything a card shows or holds that is not in its thread: it is drawn again when its thread or one of these
 * changes. The boxes are here as the objects they are: a box holds on to the one it was given, and writes what is typed
 * into it, so a card whose box was replaced (after a reply, after an edit) is drawn again even when the two look alike.
 */
function cardState(ctl: CommentsCtl, t: PlacedThread, active: boolean): unknown[] {
  const out: unknown[] = [ctl.canComment, !!ctl.opts.mentions]
  for (const c of [t.root, ...t.replies]) {
    const box = ctl.editBox(c.id)
    out.push(ctl.isMine(c), box, box?.focus)
  }
  if (active) {
    const box = ctl.replyBox(t.root.id)
    out.push(box, box.focus)
  } else out.push(ctl.hasUnsent(t))
  return out
}

/** the panel is drawn again after every change of the document; a card only when what it shows changed */
const Thread = memo(
  ThreadCard,
  (a, b) =>
    a.ctl === b.ctl &&
    a.active === b.active &&
    a.now === b.now &&
    a.onMenu === b.onMenu &&
    a.state.length === b.state.length &&
    a.state.every((x, i) => x === b.state[i]) &&
    a.t.quote === b.t.quote &&
    a.t.where === b.t.where &&
    a.t.fixed === b.t.fixed &&
    a.t.root === b.t.root &&
    a.t.replies.length === b.t.replies.length &&
    a.t.replies.every((r, i) => r === b.t.replies[i]),
)

/** the language of a comment's quote: of a slide it is the viewer's "Slide 2", else text (or a sheet's name) of the document */
const quoteLang = (ctl: CommentsCtl, t: Strings) => (ctl.host?.kind === 'pptx' ? langOf(t) : undefined)

function ThreadCard({ ctl, t, active, now, onMenu }: ThreadProps) {
  const { root, replies } = t
  const hidden = replies.length > 2 ? replies.length - 1 : 0
  const str = useStrings()
  return (
    <div
      className={'de-cm-card' + (active ? ' on' : '') + (root.done ? ' done' : '')}
      data-thread={root.id}
      role="button"
      tabIndex={0}
      aria-pressed={active}
      onClick={() => ctl.select(root.id)}
      onKeyDown={(e) => {
        if (e.target === e.currentTarget && (e.key === 'Enter' || e.key === ' ')) {
          e.preventDefault()
          ctl.select(root.id)
        }
      }}
    >
      {t.quote && <div className="de-cm-quote" lang={quoteLang(ctl, str)}>{t.quote}</div>}
      {t.where && <div className="de-cm-where" lang={langOf(str)}>{str.comments.where[t.where]}</div>}
      {root.done && <div className="de-cm-resolved" lang={langOf(str)}>{str.comments.resolved}</div>}
      <Item ctl={ctl} c={root} root now={now} onMenu={onMenu} />
      {/* a long thread not being read shows its last reply */}
      {!active && hidden > 0 && <div className="de-cm-count" lang={langOf(str)}>{str.comments.moreReplies(hidden)}</div>}
      {replies.slice(active ? 0 : hidden).map((r) => (
        <Item key={r.id} ctl={ctl} c={r} now={now} onMenu={onMenu} />
      ))}
      {!active && ctl.canComment && ctl.hasUnsent(t) && <div className="de-cm-unsent" lang={langOf(str)}>{str.comments.unsent}</div>}
      {active && ctl.canComment && t.fixed && <div className="de-cm-unplaced" lang={langOf(str)}>{str.comments.fixedPlace}</div>}
      {active && ctl.canComment && !t.fixed && <Composer ctl={ctl} keep={ctl.replyBox(root.id)} autoFocus={ctl.replyBox(root.id).focus} placeholder={root.done ? str.comments.replyReopen : str.comments.replyPlaceholder} submit={str.comments.reply} onSubmit={(text, m) => ctl.reply(root.id, text, m)} />}
    </div>
  )
}

export function CommentsPanel({ ctl }: { ctl: CommentsCtl }) {
  const st = useCommentsState(ctl)
  const str = useStrings()
  const [menu, setMenu] = useState<{ c: DocComment; x: number; y: number } | null>(null)
  const [confirm, setConfirm] = useState<DocComment | null>(null)
  const [now, setNow] = useState(() => Date.now())
  const listRef = useRef<HTMLDivElement>(null)
  // closed with the keyboard in it: back to the document
  const panelRef = useRef<HTMLElement>(null)
  useLayoutEffect(() => {
    const el = panelRef.current
    return () => {
      if (el?.contains(deepActive(el.ownerDocument))) returnToDocument(el)
    }
  }, [])
  useEffect(() => {
    const id = setInterval(() => setNow(Date.now()), 60_000)
    return () => clearInterval(id)
  }, [])
  // comments cannot be written any more: the menu and the question to delete one go
  useEffect(() => {
    if (ctl.canComment) return
    setMenu(null)
    setConfirm(null)
  }, [ctl.canComment])
  const all = ctl.threads()
  // (a resolved thread that holds unsent text stays in sight, whoever resolved it)
  const shown = st.showResolved ? all : all.filter((t) => !t.root.done || (ctl.canComment && ctl.holdsUnsent(t)))
  // unsent text stays kept while comments cannot be written (view mode), and no box for it is offered
  const draft = ctl.canComment ? st.draft : null
  const parked = ctl.canComment ? st.parked : []
  const open = all.filter((t) => !t.root.done).length
  const resolved = all.length - open
  // the current thread's card comes into view (a click in the document picks it)
  useEffect(() => {
    if (!st.active) return
    listRef.current?.querySelector(`[data-thread="${CSS.escape(st.active)}"]`)?.scrollIntoView({ block: 'nearest' })
  }, [st.active])
  const onMenu = useCallback((c: DocComment, el: HTMLElement) => {
    const r = el.getBoundingClientRect()
    setMenu({ c, x: r.left, y: r.bottom + 4 })
  }, [])
  const fixed = (c: DocComment) => !!all.find((t) => t.root.id === (c.parent ?? c.id))?.fixed
  const menuItems = (c: DocComment): MenuItem[] => [
    // (the comment as it is by now: it may have been changed, or deleted, since the menu opened)
    { label: str.common.edit, icon: 'edit', run: () => { const is = ctl.list.get(c.id); if (is) ctl.startEdit(is) } },
    ...(fixed(c) ? [] : [{ label: c.parent ? str.common.delete : str.comments.deleteThread, icon: 'trash' as const, run: () => setConfirm(c) }]),
  ]
  return (
    <aside ref={panelRef} className="de-cm-panel" aria-label={str.comments.panel} onKeyDown={(e) => e.key === 'Escape' && st.draft && !st.draft.text.trim() && ctl.cancelDraft()}>
      <div className="de-cm-bar" lang={langOf(str)}>
        <span className="de-cm-title">
          {str.comments.panel}
          {open > 0 && <span className="de-cm-badge">{open}</span>}
        </span>
        {resolved > 0 && (
          <button type="button" className={'de-btn de-cm-filter' + (st.showResolved ? ' on' : '')} aria-pressed={st.showResolved} onClick={() => ctl.setShowResolved(!st.showResolved)}>
            {st.showResolved ? str.comments.hideResolved : str.comments.showResolved(resolved)}
          </button>
        )}
        <button type="button" className="de-tb" title={str.comments.close} aria-label={str.comments.close} onClick={() => ctl.toggle(false)}>
          <Icon name="close" size={16} />
        </button>
      </div>
      <div className="de-cm-list" ref={listRef}>
        {ctl.canComment && (!st.draft || st.draft.unplaced) && (
          <button type="button" className="de-cm-new" lang={langOf(str)} onClick={() => ctl.start()} title={str.comments.newTitle(commentKeys(str))}>
            <Icon name="commentAdd" size={16} />
            {str.comments.new}
            <span className="de-cm-keys">{commentKeys(str)}</span>
          </button>
        )}
        {st.notice && (
          <div className="de-cm-notice" role="status" lang={langOf(str)}>
            <span>{st.notice}</span>
            <button type="button" className="de-tb" aria-label={str.comments.dismiss} onClick={() => ctl.dismiss()}>
              <Icon name="close" size={14} />
            </button>
          </div>
        )}
        {draft && (
          <div className="de-cm-card on de-cm-draft">
            {draft.quote && <div className="de-cm-quote" lang={quoteLang(ctl, str)}>{draft.quote}</div>}
            <div className="de-cm-head">
              <Avatar u={ctl.me} />
              <div className="de-cm-who">
                <span className="de-cm-name">{ctl.me.name}</span>
              </div>
            </div>
            {draft.unplaced && <div className="de-cm-unplaced" lang={langOf(str)}>{str.comments.unplaced}</div>}
            <Composer
              key={draft.key}
              noSubmit={draft.unplaced}
              ctl={ctl}
              keep={draft}
              autoFocus={draft.focus}
              placeholder={str.comments.newPlaceholder}
              submit={str.comments.post}
              onSubmit={(t, m) => ctl.post(t, m)}
              onCancel={() => ctl.cancelDraft()}
            />
          </div>
        )}
        {parked.map((d) => (
          <button key={d.key} type="button" className="de-cm-card de-cm-kept" aria-label={[str.comments.openDraft, d.quote, d.text].filter(Boolean).join(': ')} onClick={() => ctl.resume(d.key)}>
            {d.quote && <span className="de-cm-quote" lang={quoteLang(ctl, str)}>{d.quote}</span>}
            <span className="de-cm-text">{d.text}</span>
            <span lang={langOf(str)} className={d.unplaced ? 'de-cm-unplaced' : 'de-cm-unsent'}>{d.unplaced ? str.comments.unplaced : str.comments.unsent}</span>
          </button>
        ))}
        {shown.map((t) => {
          const active = st.active === t.root.id
          return <Thread key={t.root.id} ctl={ctl} t={t} active={active} now={now} onMenu={onMenu} state={cardState(ctl, t, active)} />
        })}
        {!shown.length && !draft && !parked.length && (
          <div className="de-cm-empty" lang={langOf(str)}>
            {all.length ? str.comments.allResolved : ctl.canComment ? str.comments.noneYet(ctl.host?.hint() ?? '') : str.comments.none}
          </div>
        )}
      </div>
      {ctl.canComment && menu && <ContextMenu x={menu.x} y={menu.y} items={menuItems(menu.c)} onClose={() => setMenu(null)} />}
      {ctl.canComment && confirm && (
        <ConfirmDialog
          title={confirm.parent ? str.comments.deleteCommentTitle : str.comments.deleteThreadTitle}
          message={confirm.parent ? str.comments.deleteCommentText : str.comments.deleteThreadText}
          ok={str.common.delete}
          onOk={() => void ctl.remove(confirm.id)}
          onClose={() => setConfirm(null)}
        />
      )}
    </aside>
  )
}
