import { useCallback, useEffect, useRef, useState } from 'react'
import { passwordError, PasswordError } from '../core/filetype'
import { extOf, PLAIN_EXT, unpackedName } from '../core/plain'
import { CODE_EXT } from '../core/syntax'
import type { DocSource } from '../core/source'
import { DocumentClient, type OpenOptions } from '../core/worker/client'
import type { Events } from '../core/worker/protocol'

export interface DocumentState {
  client: DocumentClient | null
  error: Error | null
  loading: boolean
  progress: Events['progress'] | null
  /**
   * With `keep`: why the next document is not the one shown. It did not open (`error`), or has no picture (see
   * `OpenResult.undrawn`) where the one shown has: the one shown stays.
   */
  held?: { why: string; error?: Error; of: DocSource } | null
  /** opens the source again after an open that failed (a password dialog closed, a connection lost); else nothing */
  retry: () => void
}

/**
 * Asks for the password of a file: `wrong` after one that did not fit. Null when none is given (the dialog was
 * cancelled), and once `signal` aborts: the file is no longer the one being opened.
 */
export type AskPassword = (wrong: boolean, signal: AbortSignal) => Promise<string | null>

/** `DocumentClient.open`, asking for a password until it fits; not given one, it fails with 'password-required' */
export async function openAsking(src: DocSource, options: OpenOptions & { signal: AbortSignal }, ask: AskPassword): Promise<{ client: DocumentClient; password?: string }> {
  let password = options.password
  for (;;) {
    try {
      return { client: await DocumentClient.open(src, { ...options, password }), password }
    } catch (e) {
      if (!(e instanceof PasswordError) || options.signal.aborted) throw e
      const given = await ask(e.code === 'wrong-password', options.signal)
      if (given === null) throw passwordError('password-required')
      password = given
    }
  }
}

/** the source each client of `useDocument` was opened from */
export const openedFrom = new WeakMap<DocumentClient, DocSource>()

/**
 * Opens a document in a worker and closes it on unmount / source change.
 *
 * An open document is read again only for another `src` or `password`: reading it again drops what was edited in it.
 * `name` is its label (`client.name` follows it); the other options are taken as they are when the next one is opened.
 * A document that failed to open is opened again once `name`, `headers`, `credentials` or `language` differ from what
 * that attempt was given (a token refreshed, a name with the right extension), and one still opening when its name
 * gets another extension, which tells its format.
 * `reread`: an open text file would now be opened otherwise (another `language`, or a `name` that now says another
 * extension): true reads it again.
 * `keep`: on a source change, the document shown stays (and usable) until the next one is open — the live preview
 * of an edited source. A next one that cannot be opened, or has lost its picture, is then not shown (see `held`);
 * `keep` as 'all' shows one without its picture too.
 * `ask`: asked for the password of a protected file (the document is `loading` meanwhile). Without it the state's `error`
 * is a `PasswordError`; set `options.password` to open the file again with one.
 */
export function useDocument(src: DocSource | null | undefined, options: OpenOptions = {}, keep: boolean | 'all' = false, ask?: AskPassword, reread?: () => boolean): DocumentState {
  const [state, setState] = useState<Omit<DocumentState, 'retry'>>({ client: null, error: null, loading: !!src, progress: null })
  const { name, worker, credentials, language, password, nativeOdf } = options
  const headersKey = options.headers ? JSON.stringify(options.headers) : ''
  const mailKey = options.mail ? JSON.stringify(options.mail) : ''
  const shown = useRef<DocumentClient | null>(null)
  // what the next document is opened with is what these are by then: a new one opens nothing again
  const latest = useRef({ name, worker, credentials, language, headersKey })
  latest.current = { name, worker, credentials, language, headersKey }
  /** what of them a change of which may let a failed attempt succeed */
  const given = JSON.stringify([name ?? null, headersKey, credentials ?? null, language ?? null])
  /** the attempt under way or made last */
  const attempt = useRef<{ given: string; ext: string; language?: string; done: boolean; failed: boolean }>({ given, ext: '', language, done: true, failed: false })
  /** counts the times the same source was to be read again */
  const [again, setAgain] = useState(0)
  // the mail texts and locale: the latest are what a document is opened with; a change opens a mail message shown
  // again (in the new words; it holds no edits), never another document, whose edits would be lost
  const mailRef = useRef(mailKey)
  mailRef.current = mailKey
  const openedMail = useRef(mailKey)
  // how OpenDocument files are saved is settled when one is opened: a change opens nothing again (its edits would be lost)
  const odfRef = useRef(nativeOdf)
  odfRef.current = nativeOdf
  const keepRef = useRef(keep)
  keepRef.current = keep
  const askRef = useRef(ask)
  askRef.current = ask
  /** the client shown from now on; the one before it is closed */
  const show = (c: DocumentClient | null) => {
    if (shown.current && shown.current !== c) shown.current.destroy()
    shown.current = c
  }
  useEffect(() => () => show(null), [])
  useEffect(() => {
    if (!src) {
      show(null)
      setState({ client: null, error: null, loading: false, progress: null })
      return
    }
    let live = true
    const mail = (openedMail.current = mailRef.current)
    if (keepRef.current && shown.current) setState((s) => ({ ...s, error: null, loading: true }))
    else {
      show(null)
      setState({ client: null, error: null, loading: true, progress: null })
    }
    // a load given up (another source, the viewer gone) ends its worker: a large file is not downloaded and read to the end for nothing
    const giveUp = new AbortController()
    const { name, worker, credentials, language, headersKey } = latest.current
    const made = { given: JSON.stringify([name ?? null, headersKey, credentials ?? null, language ?? null]), ext: extOf(name ?? ''), language, done: false, failed: false }
    attempt.current = made
    const params = {
      name,
      worker,
      credentials,
      language,
      nativeOdf: odfRef.current,
      headers: headersKey ? JSON.parse(headersKey) : undefined,
      mail: mail ? JSON.parse(mail) : undefined,
      password,
      onProgress: (p: Events['progress']) => live && setState((s) => ({ ...s, progress: p })),
      signal: giveUp.signal,
    }
    const asking: AskPassword = (wrong, signal) => {
      setState((s) => ({ ...s, progress: null }))
      return askRef.current!(wrong, signal)
    }
    const opening = askRef.current ? openAsking(src, params, asking).then((o) => o.client) : DocumentClient.open(src, params)
    opening.then(
      (c) => {
        if (!live) return c.destroy()
        made.done = true
        // (the last picture that could be drawn stays)
        const good = keepRef.current === true && shown.current && !shown.current.info.undrawn
        if (good && c.info.undrawn) {
          c.destroy()
          return setState((s) => ({ ...s, loading: false, held: { why: c.info.undrawn!, of: src } }))
        }
        openedFrom.set(c, src)
        show(c)
        c.on('progress', (p) => live && shown.current === c && setState((s) => ({ ...s, progress: p })))
        setState((s) => ({ ...s, client: c, loading: false, held: null }))
      },
      (e: Error) => {
        if (!live) return
        made.done = made.failed = true
        // (what is being typed into the source is not to be lost behind an error page)
        if (keepRef.current && shown.current) return setState((s) => ({ ...s, loading: false, held: { why: e.message, error: e, of: src } }))
        show(null)
        setState({ client: null, error: e, loading: false, progress: null })
      },
    )
    return () => {
      live = false
      giveUp.abort()
    }
  }, [src, password, again])
  useEffect(() => {
    const a = attempt.current
    if (src && (a.failed ? a.given !== given : !a.done && a.ext !== extOf(name ?? ''))) setAgain((n) => n + 1)
  }, [given, state.error])
  // the label of the document shown (one opened without a name goes back to what it was opened as)
  useEffect(() => {
    if (state.client) state.client.name = name || state.client.info.name
  }, [name, state.client])
  // another language or extension for a text file that is open (both say what it is opened as; either may come after the
  // file): a source file's view takes a language as it is (its colors and its name); what would now be another kind of
  // document is read again only where the caller says nothing is lost
  useEffect(() => {
    const info = state.client?.info
    const a = attempt.current
    if (!info?.imported || state.client !== shown.current) return
    // (what the name says the file is: a name without an extension that opens anything says nothing)
    const ext = extOf(unpackedName(name ?? '') ?? name ?? '')
    const says = PLAIN_EXT[ext]
    const relabelled = !!says && extOf(name ?? '') !== a.ext && (says !== info.imported || (says === 'code' && !language?.trim() && CODE_EXT[ext] !== info.language))
    const respoken = a.language !== language && !(info.imported === 'code' && language?.trim())
    if ((relabelled || respoken) && reread?.()) setAgain((n) => n + 1)
  }, [name, language, state.client])
  // a mail message shown, opened in other words than the viewer's now (changed since, or while it was loading)
  useEffect(() => {
    if (state.client?.info?.mail && state.client === shown.current && openedMail.current !== mailKey) setAgain((n) => n + 1)
  }, [mailKey, state.client])
  // only after a failed one: a document that is open is not read again under its edits
  const retry = useCallback(() => {
    if (attempt.current.failed) setAgain((n) => n + 1)
  }, [])
  return { ...state, retry }
}
