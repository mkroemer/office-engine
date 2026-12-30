import { createContext, useContext, useLayoutEffect, useMemo, useRef, type ComponentType, type FormEvent, type KeyboardEvent, type MouseEvent, type ReactNode, type RefObject } from 'react'
import type { DropOption, IconName, Icons } from './edit/Toolbar'
import { IconsProvider } from './edit/Toolbar'
import { isTextEntry } from './common/hooks'
import { langOf, StringsProvider, useStrings, type Locale, type StringsOverride } from './strings'
import { isElement, focused } from './common/dom'

/**
 * A toolbar button. `onMouseDown` must reach the rendered element: it prevents the default so the document keeps
 * the focus and its selection while the button is clicked.
 */
export interface ButtonProps {
  title: string
  /** the icon, already resolved through the host's `icons` */
  icon?: ReactNode
  /** the icon's name, for a host that draws its own */
  iconName?: IconName
  /** text instead of (or after) the icon */
  label?: ReactNode
  /** content after the icon and label: a color swatch, a chevron */
  children?: ReactNode
  active?: boolean
  /** a popup this button opens is open */
  expanded?: boolean
  disabled?: boolean
  /** sized to its label rather than square */
  wide?: boolean
  onClick: () => void
  onMouseDown: (e: MouseEvent) => void
  /** the engine's own class names, for a host that keeps the engine's CSS for some buttons */
  className: string
}

/**
 * A dropdown: a value picker (`value` set: the chosen option is checked) or a command menu (`value` undefined).
 * A host's version must not move the focus out of the document while it is open, or editing commands lose their
 * selection: open it on mouse down with the default prevented, and handle its keys without focusing it.
 */
export interface SelectProps<T extends string | number = string | number> {
  title: string
  options: DropOption<T>[]
  onChange: (v: T) => void
  value?: T | ''
  placeholder?: string
  /** fixed trigger content (menus); null = icon only */
  label?: ReactNode
  /** Icon name, rendered by the host with `<Icon name={icon} />` (unlike Button's resolved node). */
  icon?: IconName
  width?: number
  menuWidth?: number
  disabled?: boolean
  /** popup aligned to the trigger's right edge */
  alignRight?: boolean
  /** extra class of the trigger button */
  className?: string
}

export interface DialogAction {
  label: string
  onClick?: () => void
  /** an auxiliary action, placed at the start of the built-in dialog's action row */
  extra?: boolean
  /** the main action: styled as such; with `submit`, also what Enter does */
  primary?: boolean
  /** submits the dialog's form (`onSubmit`); hosts with an external footer can call `onClick` instead */
  submit?: boolean
  autoFocus?: boolean
}

/** A modal dialog. Escape and a click on the backdrop call `onClose`; with `onSubmit` the body is a form. */
export interface DialogProps {
  title: string
  /** 'alert' for a question that needs an answer (role alertdialog) */
  kind?: 'dialog' | 'alert'
  onClose: () => void
  onSubmit?: () => void
  children: ReactNode
  actions: DialogAction[]
}

export interface ToastProps {
  text: string
}

/** The UI components a host can replace; each one left out keeps the engine's own. */
export interface UIComponents {
  Button: ComponentType<ButtonProps>
  Select: ComponentType<SelectProps>
  Separator: ComponentType
  Dialog: ComponentType<DialogProps>
  Toast: ComponentType<ToastProps>
}

const UIContext = createContext<Partial<UIComponents>>({})

/** Replaces UI components for everything below it; an outer provider's components stay for those left out. */
export function UIComponentsProvider({ components, children }: { components?: Partial<UIComponents>; children?: ReactNode }) {
  const outer = useContext(UIContext)
  const value = useMemo(() => {
    if (!components) return outer
    const defined = Object.fromEntries(Object.entries(components).filter(([, component]) => component !== undefined))
    return { ...outer, ...defined }
  }, [outer, components])
  return <UIContext.Provider value={value}>{children}</UIContext.Provider>
}

/** The host's components; undefined where the engine's own apply. */
export const useHostUI = (): Partial<UIComponents> => useContext(UIContext)

/** Everything a host customizes besides the theme, in one provider: for views mounted without `DocViewer`. */
export function OfficeUIProvider(props: { icons?: Icons; components?: Partial<UIComponents>; locale?: Locale | string; strings?: StringsOverride; children?: ReactNode }) {
  return (
    <StringsProvider locale={props.locale} strings={props.strings}>
      <IconsProvider icons={props.icons}>
        <UIComponentsProvider components={props.components}>{props.children}</UIComponentsProvider>
      </IconsProvider>
    </StringsProvider>
  )
}

// ---------------------------------------------------------------- the engine's own dialog and toast

const FOCUSABLE = 'button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"]), [contenteditable="true"]'

/**
 * Whether a field outside the viewer around `el` has the focus: the user is typing in the host page. (A dialog nobody
 * asked for leaves the focus there. A button of the host that was only clicked, as the one that opened the file, gives
 * the keyboard up.)
 */
export function focusElsewhere(el: Element): boolean {
  const root = el.closest('.de-root')
  const doc = el.ownerDocument
  if (!root) return false
  // framed in a page that has the focus: what has it there cannot be seen from here
  if (doc.defaultView !== doc.defaultView?.top && !doc.hasFocus()) return true
  // down through shadow roots: the page only names the element that holds one
  let last: Element | null = null
  for (let at = doc.activeElement; at; at = at.shadowRoot?.activeElement ?? null) {
    if (root.contains(at)) return false
    last = at
  }
  return isTextEntry(last)
}

/**
 * A dialog keeps the keyboard while it is open and gives it back when it closes: the focus goes to its first field, Tab
 * goes round inside it (behind it Escape would no longer reach it), and the focus returns to where it was, else to the
 * document, so that the viewer's keys (Ctrl+S, Ctrl+F…) work again without a click. With `unasked`, a focus outside
 * the viewer stays where it is until the user clicks or tabs into the viewer.
 */
function useDialogFocus(back: RefObject<HTMLDivElement | null>, unasked?: boolean) {
  // what has the focus as the dialog is first drawn: before a field of it takes it
  const before = useRef<Element | null | undefined>(undefined)
  if (before.current === undefined) before.current = typeof document === 'undefined' ? null : focused()
  const activeIn = (el: Element) => (el.getRootNode() as Document | ShadowRoot).activeElement
  const enter = () => {
    const el = back.current
    const first = ['.de-dialog-body :is(input, select, textarea):not(:disabled)', '.de-btn-primary:not(:disabled)', FOCUSABLE, '.de-dialog']
    for (const q of first) {
      const to = el?.querySelector<HTMLElement>(q)
      if (to) return to.focus()
    }
  }
  useLayoutEffect(() => {
    const el = back.current
    if (!el) return
    const scope = el.getRootNode() as Document | ShadowRoot
    const root = el.closest<HTMLElement>('.de-root')
    const wait = !!unasked && focusElsewhere(el)
    // (a field or a button that took the focus itself keeps it)
    if (!wait && !el.contains(activeIn(el))) enter()
    const into = (e: Event) => {
      if (!el.contains(e.target as Node)) enter()
    }
    if (wait) root?.addEventListener('focusin', into)
    return () => {
      root?.removeEventListener('focusin', into)
      // once the dialog is gone: unless what closed it put the focus somewhere itself
      setTimeout(() => {
        const now = scope.activeElement
        if (now && now !== el.ownerDocument.body && now.isConnected) return
        // (a dialog that never took the focus leaves it in the host's field)
        if (!root?.isConnected || focusElsewhere(root)) return
        const was = before.current
        // (inside a shadow root the page only knows the host: the document is looked for instead)
        const opener = isElement(was) && was.isConnected && root.contains(was) ? (was as HTMLElement) : null
        const doc = (q: string) => root.querySelector<HTMLElement>(q)
        for (const to of [opener, doc('.de-pages[contenteditable="true"]'), doc('.de-grid'), doc('.de-scroll'), root]) {
          if (!to) continue
          // nothing of the document takes the focus (it is still loading): the viewer itself does, not <body>
          if (to === root) to.tabIndex = -1
          to.focus({ preventScroll: true })
          if (scope.activeElement === to) return
        }
      }, 0)
    }
    // once per dialog: what it is given as it opens is what counts
  }, [back]) // eslint-disable-line react-hooks/exhaustive-deps
  const onTab = (e: KeyboardEvent<HTMLElement>) => {
    const el = back.current
    if (e.key !== 'Tab' || !el) return
    const items = Array.from(el.querySelectorAll<HTMLElement>(FOCUSABLE)).filter((x) => x.getClientRects().length > 0)
    if (!items.length) return e.preventDefault()
    const active = activeIn(el)
    const edge = items[e.shiftKey ? 0 : items.length - 1]
    // (the box itself has the focus after a click on it: Shift+Tab from there would leave)
    if (active !== edge && active !== el.firstElementChild && el.contains(active)) return
    e.preventDefault()
    items[e.shiftKey ? items.length - 1 : 0].focus()
  }
  return { onTab, enter, inside: () => !!back.current?.contains(activeIn(back.current)) }
}

/** what a dialog is drawn over: closes it (a press beside it, Escape) and keeps the keyboard in it */
function DialogBack(props: { onClose: () => void; keepOnBackdrop?: boolean; unasked?: boolean; children: ReactNode }) {
  const back = useRef<HTMLDivElement>(null)
  const focus = useDialogFocus(back, props.unasked)
  // a press that started beside the dialog: one that only ends there (text selected in a field) does not close it
  const pressed = useRef(false)
  return (
    <div
      ref={back}
      className="de-dialog-back"
      onMouseDown={(e) => {
        const beside = e.target === e.currentTarget
        const inside = focus.inside()
        // the first press on a dialog that has not taken the focus gives it that, and nothing else
        pressed.current = inside && beside && e.button === 0
        // beside the dialog: the focus stays in it, and the document below gets no caret from the press
        if (beside) e.preventDefault()
        if (!inside && !(e.target as Element).closest(FOCUSABLE)) {
          e.preventDefault()
          focus.enter()
        }
      }}
      // (on release, not on press: the dialog is still there for the whole click, so none of it reaches what is below)
      onMouseUp={(e) => {
        const close = pressed.current && e.target === e.currentTarget && !props.keepOnBackdrop
        pressed.current = false
        if (close) props.onClose()
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.stopPropagation()
          props.onClose()
        } else focus.onTab(e)
      }}
    >
      {props.children}
    </div>
  )
}

/** what the viewer's own dialogs ask of the built-in one beyond what a host's `Dialog` is given */
export interface BuiltinDialogProps extends DialogProps {
  actions: (DialogAction & { disabled?: boolean })[]
  /** the accessible name where it is not the title */
  label?: string
  /** extra class of the box */
  className?: string
  /** a press beside it does not close it: there are changes it would drop */
  keepOnBackdrop?: boolean
  /** not opened by the user just now: a focus outside the viewer stays there (see `useDialogFocus`) */
  unasked?: boolean
}

export function DefaultDialog(props: BuiltinDialogProps) {
  const lang = langOf(useStrings())
  const body = (
    <>
      <div className="de-dialog-title">{props.title}</div>
      <div className="de-dialog-body">{props.children}</div>
      <div className="de-dialog-btns">
        {props.actions.map((a, i) => (
          <button
            key={i}
            type={a.submit ? 'submit' : 'button'}
            className={'de-btn' + (a.primary ? ' de-btn-primary' : '') + (a.extra ? ' de-dialog-extra' : '')}
            autoFocus={a.autoFocus}
            disabled={a.disabled}
            onClick={a.submit && props.onSubmit ? undefined : a.onClick}
          >
            {a.label}
          </button>
        ))}
      </div>
    </>
  )
  const submit = (e: FormEvent) => {
    e.preventDefault()
    props.onSubmit?.()
  }
  const box = {
    lang,
    className: props.className ? `de-dialog ${props.className}` : 'de-dialog',
    role: props.kind === 'alert' ? 'alertdialog' : 'dialog',
    'aria-modal': true,
    'aria-label': props.label ?? props.title,
    // a click on the box itself leaves the focus in the dialog, not on <body>
    tabIndex: -1,
  }
  return (
    <DialogBack onClose={props.onClose} keepOnBackdrop={props.keepOnBackdrop} unasked={props.unasked}>
      {props.onSubmit ? (
        <form {...box} noValidate onSubmit={submit}>
          {body}
        </form>
      ) : (
        <div {...box}>{body}</div>
      )}
    </DialogBack>
  )
}

export function DefaultToast({ text }: ToastProps) {
  const lang = langOf(useStrings())
  return (
    <div className="de-toast" role="status" lang={lang}>
      {text}
    </div>
  )
}
