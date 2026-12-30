import { Component, createRef, type ReactNode, type RefObject } from 'react'
import { langOf, useStrings } from '../strings'
import { focused as keyboardAt } from './dom'

export interface GuardProps {
  /** what is drawn: another value (another document, another mode) is drawn anew, though the one before failed */
  of?: unknown
  /** told of a fault once it is caught: what was drawn is gone by then */
  onFault: (error: Error) => void
  /** in place of what failed; nothing without it. `box`: what gets the keyboard, if what failed had it */
  fallback?: (error: Error, again: () => void, box: RefObject<HTMLDivElement | null>) => ReactNode
  children?: ReactNode
}

/** the element that has the keyboard, in a shadow root too */
function focused(): Element | null {
  let el = keyboardAt()
  while (el?.shadowRoot?.activeElement) el = el.shadowRoot.activeElement
  return el
}

/**
 * Keeps a fault in what it holds to its own place. React takes away everything up to the nearest boundary when
 * something throws as it is drawn: without one the viewer, what was not saved in it and the host's page around it.
 */
export class Guard extends Component<GuardProps, { error: Error | null; of: unknown }> {
  override state = { error: null as Error | null, of: this.props.of }

  static getDerivedStateFromError(e: unknown) {
    return { error: e instanceof Error ? e : new Error(String(e)) }
  }

  static getDerivedStateFromProps(props: GuardProps, state: { of: unknown }) {
    return Object.is(props.of, state.of) ? null : { of: props.of, error: null }
  }

  override componentDidCatch(e: unknown) {
    this.props.onFault(e instanceof Error ? e : new Error(String(e)))
  }

  private readonly box = createRef<HTMLDivElement>()

  override getSnapshotBeforeUpdate() {
    return this.state.error ? focused() : null
  }

  /** the keyboard goes from what is gone to what says so: Ctrl+S and Ctrl+R there are the viewer's still, not the browser's */
  override componentDidUpdate(_: GuardProps, __: unknown, had: Element | null) {
    if (had && !had.isConnected) this.box.current?.focus({ preventScroll: true })
  }

  private readonly again = () => this.setState({ error: null })

  override render() {
    const { error } = this.state
    return error ? (this.props.fallback?.(error, this.again, this.box) ?? null) : this.props.children
  }
}

/** calls what the host gave, out of React's sight: what that throws is its own fault, not another one of the view */
export function tellHost(call: () => void) {
  try {
    call()
  } catch (e) {
    setTimeout(() => {
      throw e
    })
  }
}

/** Says in the place of a view that it could not be shown. (Of plain elements: the host's own controls may be what failed.) */
export function DrawFault({ error, again, box, download, edited }: { error: Error; again: () => void; box: RefObject<HTMLDivElement | null>; download?: () => void; edited?: boolean }) {
  const t = useStrings()
  return (
    <div className="de-center">
      <div ref={box} className="de-error" role="alert" tabIndex={-1} lang={langOf(t)} data-testid="de-fault">
        <strong>{t.bar.cannotShow}</strong>
        <div>{error.message}</div>
        {edited && <div>{t.bar.changesKept}</div>}
        <button type="button" className="de-btn" onClick={again}>
          {t.bar.showAgain}
        </button>
        {download && (
          <button type="button" className="de-btn" onClick={download}>
            {t.bar.download}
          </button>
        )}
      </div>
    </div>
  )
}
