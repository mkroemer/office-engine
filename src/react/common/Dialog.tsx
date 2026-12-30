import { useCallback, useEffect, useRef, useState, type ReactNode } from 'react'
import { langOf, useStrings } from '../strings'
import { DefaultDialog, DefaultToast, focusElsewhere, useHostUI, type DialogAction } from '../ui'

export interface PromptSpec {
  title: string
  label?: string
  initial?: string
  placeholder?: string
  ok?: string
  /** multi-line input */
  area?: boolean
  /** a password: typed unseen, never filled in by the browser */
  secret?: boolean
  /** the viewer asks on its own (the file needs it): a focus outside the viewer is not taken away */
  unasked?: boolean
  onOk: (value: string) => void
  /** closed without OK (Cancel, Escape, a click outside) */
  onCancel?: () => void
  /** extra button (e.g. "Remove link") */
  extra?: { label: string; run: () => void }
  note?: ReactNode
}

/** Small modal prompt (no window.prompt: works in sandboxed / embedded pages). */
export function PromptDialog({ spec, onClose }: { spec: PromptSpec; onClose: () => void }) {
  const t = useStrings()
  const Dialog = useHostUI().Dialog ?? DefaultDialog
  const [v, setV] = useState(spec.initial ?? '')
  const ref = useCallback(
    (el: HTMLInputElement | HTMLTextAreaElement | null) => {
      if (!el || (spec.unasked && focusElsewhere(el))) return
      el.focus()
      el.select()
    },
    [spec.unasked],
  )
  const done = () => {
    onClose()
    spec.onOk(v)
  }
  const cancel = () => {
    onClose()
    spec.onCancel?.()
  }
  const actions: DialogAction[] = [
    ...(spec.extra
      ? [
          {
            label: spec.extra.label,
            extra: true,
            onClick: () => {
              onClose()
              spec.extra!.run()
            },
          },
        ]
      : []),
    { label: t.common.cancel, onClick: cancel },
    { label: spec.ok ?? t.common.ok, primary: true, submit: true, onClick: done },
  ]
  return (
    <Dialog title={spec.title} onClose={cancel} onSubmit={done} actions={actions} {...(spec.unasked && Dialog === DefaultDialog ? { unasked: true } : {})}>
      {spec.label && <label className="de-dialog-label">{spec.label}</label>}
      {spec.area ? (
        <textarea ref={ref} rows={3} lang="" value={v} placeholder={spec.placeholder} onChange={(e) => setV(e.target.value)} />
      ) : (
        <input ref={ref} value={v} placeholder={spec.placeholder} onChange={(e) => setV(e.target.value)} {...(spec.secret ? { type: 'password', autoComplete: 'off' } : {})} />
      )}
      {spec.note && <div className="de-dialog-note">{spec.note}</div>}
    </Dialog>
  )
}

/** "Enter password", where a password dialog was closed without one: it takes the keyboard, unless the reader is typing in the host page */
export function PasswordButton({ onClick }: { onClick: () => void }) {
  const t = useStrings()
  const ref = useRef<HTMLButtonElement>(null)
  useEffect(() => {
    const el = ref.current
    if (el && !focusElsewhere(el)) el.focus({ preventScroll: true })
  }, [])
  return (
    <button ref={ref} type="button" className="de-btn" lang={langOf(t)} onClick={onClick}>
      {t.password.enter}
    </button>
  )
}

/** Yes / no question, or one with two answers (`other`) (no window.confirm: works in sandboxed / embedded pages). */
export function ConfirmDialog(props: { title: string; message: ReactNode; ok: string; onOk: () => void; onClose: () => void; other?: { label: string; run: () => void } }) {
  const t = useStrings()
  const Dialog = useHostUI().Dialog ?? DefaultDialog
  const actions: DialogAction[] = [
    { label: t.common.cancel, onClick: props.onClose },
    ...(props.other
      ? [
          {
            label: props.other.label,
            onClick: () => {
              props.onClose()
              props.other!.run()
            },
          },
        ]
      : []),
    {
      label: props.ok,
      primary: true,
      autoFocus: true,
      onClick: () => {
        props.onClose()
        props.onOk()
      },
    },
  ]
  return (
    <Dialog title={props.title} kind="alert" onClose={props.onClose} actions={actions}>
      <div className="de-dialog-note">{props.message}</div>
    </Dialog>
  )
}

/** Short-lived message at the bottom of the viewer. */
export function Toast({ text, onDone, ms = 3500 }: { text: string; onDone: () => void; ms?: number }) {
  const Shown = useHostUI().Toast ?? DefaultToast
  useEffect(() => {
    const id = setTimeout(onDone, ms)
    return () => clearTimeout(id)
  }, [text, onDone, ms])
  return <Shown text={text} />
}
