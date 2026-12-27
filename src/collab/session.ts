/**
 * Client side of the collaboration protocol (format-agnostic).
 *
 * Model: the hub totally orders batches of operations. Every client applies
 * the log in that order, each batch first transformed (deterministically)
 * against the concurrent batches sequenced before it — so all clients reach
 * the same state. Local operations are applied optimistically; when a remote
 * batch arrives while local ones are still unconfirmed, the client rebases:
 * reverts its pending ops, applies the remote batch, then replays the pending
 * ops transformed against it. Convergence therefore only needs `transform` and
 * `apply` to be deterministic (not the classic OT TP1/TP2 properties).
 *
 * Operations an adapter flags as `pessimistic` (structural ones that are hard
 * to rebase, like deleting a sheet) are not applied locally until the hub has
 * sequenced them.
 */
import { cssColor } from '../core/color'
import { OPS_REV, PEER_COLORS, type Batch, type Entry, type HubMsg, type PeerInfo, type UserInfo } from './protocol'
import type { Transport } from './transport'

export interface ApplyResult {
  /** whatever `revert` needs to undo the op exactly (local ops only) */
  undo?: unknown
  /** returned to the caller of `submit` */
  result?: unknown
  /** a local op that follows from this one (of a kind that is not pessimistic): applied and shared right after it */
  next?: unknown
}

export type ApplyKind = 'local' | 'replay' | 'remote'

const FOREIGN = 'This shared document holds changes made while its file was opened as another kind of document, which cannot be shown now: save it with the version of the editor that made them, and share the saved file'

export interface Adapter<Op> {
  /**
   * whether `op` is an operation of this kind of document at all (not whether what it names is still there): see
   * `foreignHistory`. `revert` and `comment`, which the kinds share, are not asked about.
   */
  knows?(op: Op): boolean
  /** resolves when the document can take operations (e.g. fully loaded) */
  ready?(): Promise<void>
  /**
   * `op` adjusted to apply after `prior`, a concurrent op of another site that was sequenced first.
   * Must be deterministic; return `op` itself when unaffected, null to drop it. `seen`: it is the other way round, `op`
   * was sequenced before `prior` and is adjusted for the ops made after `prior` (where the last one wins, that is `prior`).
   */
  transform(op: Op, prior: Op, seen?: boolean): Op | null
  /**
   * `apply` writes on the op it is given what it did besides what was sent (the columns of tables it renamed), and
   * `transform` reads it off `prior`: the pending ops are moved past remote ones as they were applied (`conflicts` says
   * which of them that may matter to).
   */
  readonly amends?: boolean
  /** ops of another client as they were sent, now merged here: also those of which nothing was left to do */
  arrived?(sent: Op[]): void
  /**
   * Async work before ops get applied (fetching resources, waiting for IME composition to end…),
   * so that `revert` / `apply` during a rebase can run without yielding to user input.
   */
  prepare?(ops: Op[]): Promise<void> | void
  /** applies `op` to the local document */
  apply(op: Op, kind: ApplyKind): Promise<ApplyResult> | ApplyResult
  /** exactly undoes a pending local op (given its `undo` token) */
  revert(undo: unknown): Promise<void> | void
  /**
   * These local ops (their `undo` tokens) were sequenced by the hub: they are in the room's history and are never
   * reverted. What the adapter keeps only to revert them exactly may go (what an op marked to be saved becomes the
   * document's for good).
   */
  sequenced?(undo: unknown[]): Promise<void> | void
  /** op must be sequenced by the hub before it is applied */
  pessimistic?(op: Op): boolean
  /**
   * Refuses (throws) a pessimistic op before it is shared: it is applied only once the hub has ordered it, when the
   * others have it too, so it cannot be refused then.
   */
  vet?(op: Op): Promise<void>
  /**
   * A pessimistic op about to be sent, as it is by now; null: it came to nothing, its caller is answered with null.
   * Throws when it is refused by now (see `vet`): it is not sent, and its caller is told. `behind`: connected again,
   * and what was missed while away is not all applied yet; undefined: it is to be asked about again once it is.
   */
  due?(op: Op, behind: boolean): Promise<Op | null | undefined> | Op | null | undefined
  /** whether remote ops interact with pending local ones (default: true → rebase) */
  conflicts?(pending: Op[], remote: Op[]): boolean
  /**
   * `ops`, a batch of another client as it is about to be applied, were sent (`sent`) without having seen `prior`, the
   * ops of others sequenced before them (`ops` are transformed against them already; an op this left nothing of is in
   * neither)
   */
  merged?(ops: Op[], prior: Op[], sent: Op[]): void
  /** after a remote batch / rebase was applied (views refresh here) */
  settled?(): void
  /**
   * A fingerprint of the document (a short string), the same on every replica that holds the same document: called
   * only when no local op is pending, so it is that of the room's document after batch `rev`. The hub compares the
   * clients' fingerprints of one `rev`, and a client whose copy differs from the others' stops (`diverged`) instead
   * of going on with a document that is no longer the room's. It must leave out what may differ between replicas
   * without being a difference of the document (view state, ids allocated per replica…): a fingerprint that does not
   * would stop clients whose documents are the same. Without it, nothing is compared.
   */
  digest?(): Promise<string | undefined> | string | undefined
}

export type CollabStatus = 'connecting' | 'syncing' | 'live' | 'offline' | 'error'

export interface Item<Op> {
  op: Op | null
  applied: boolean
  undo?: unknown
  /** pending `submit` of a pessimistic op */
  done?: (v: unknown) => void
  /** … and what ends it when the session stops before the op was sequenced */
  fail?: (e: Error) => void
}

export interface SessionEvents {
  status: CollabStatus
  peers: PeerInfo[]
  /** remote changes were applied */
  change: void
  /** how many local ops wait to be confirmed by the hub (`pending`), as that changes */
  pending: number
  error: Error
  /** this copy of the document is not the one the other clients hold after batch `seq` (the session stops) */
  diverged: number
}

export interface SessionOptions {
  room: string
  user: UserInfo
  /** canonical batches kept to transform late batches (default 5000) */
  logWindow?: number
  /** sequence number the opened file already contains: a snapshot (default 0, the original upload) */
  base?: number
  /** the lowest revision of stored operations that apply to the document opened (see `MARKDOWN_REV`; 0: any) */
  needs?: number
  /**
   * What the session that had this document before handed over (see `handoff`): the batches it applied and its
   * changes not yet sequenced. The session goes on from there: started from `base`, it had the room's whole history
   * applied again to a document that held it already.
   */
  resume?: Promise<SessionState<unknown>> | SessionState<unknown>
  /** quiet time (ms) after a change before the document's fingerprint is reported (see `Adapter.digest`; default 1500) */
  digestDelay?: number
}

/** what a session hands to the one that takes over its document */
export interface SessionState<Op = unknown> {
  room: string
  base: number
  rev: number
  site: number
  /** the key the hub gave with `site` */
  key?: string
  joined: boolean
  counter: number
  log: Entry<Op>[]
  inflight: { id: string; base: number; items: Item<Op>[] } | null
  buffer: Item<Op>[]
  /** the session had stopped: the document is no longer the room's */
  error?: string
}

const notNull = <T>(x: T | null): x is T => x !== null

/**
 * A peer as the hub relays it. Its name and color are what another client chose: the color is used as a CSS
 * background by every view that shows the peer, so anything that is not a color (a url() would be requested by the
 * browsers of everyone in the room) is replaced by one of the palette.
 */
function checkedPeer(p: PeerInfo): PeerInfo {
  const site = Number.isFinite(p.site) ? p.site : 0
  return { ...p, name: typeof p.name === 'string' ? p.name.slice(0, 200) : '', color: cssColor(p.color) ?? PEER_COLORS[Math.abs(Math.trunc(site)) % PEER_COLORS.length] }
}

export class CollabSession<Op = unknown> {
  site = 0
  /** last applied sequence number */
  rev = 0
  /** the batch after it while it is applied, and how many of its ops are: an op may take its time, and local edits go on */
  private begun?: { seq: number; ops: Op[]; n: number }
  status: CollabStatus = 'connecting'
  error?: string
  readonly peers = new Map<number, PeerInfo>()
  private log: Entry<Op>[] = []
  private inflight: { id: string; base: number; items: Item<Op>[] } | null = null
  private buffer: Item<Op>[] = []
  private queue: Promise<void>
  private joined = false
  private online = false
  /** how many times the connection opened: a message belongs to the one it came by */
  private link = 0
  /** connected, and the batches missed while away are not all applied yet */
  private behind = false
  private counter = 0
  private listeners = new Map<keyof SessionEvents, Set<(d: never) => void>>()
  private presence: unknown
  private presenceTimer?: ReturnType<typeof setTimeout>
  private presenceAt = 0
  private closed = false
  /** what the hub gave with `site`: the site is ours again when we reconnect */
  private key?: string
  private digestTimer?: ReturnType<typeof setTimeout>
  /** the hub compares fingerprints (`welcome.digest`): one that does not is sent none */
  private hubDigests = false
  /** the last `rev` whose fingerprint was reported */
  private digested = -1
  /** the `pending` last told to the listeners */
  private told = 0

  constructor(
    private transport: Transport,
    private adapter: Adapter<Op>,
    private opts: SessionOptions,
  ) {
    this.rev = opts.base ?? 0
    this.queue = Promise.resolve(adapter.ready?.()).catch((e) => this.fail((e as Error).message))
    const resume = opts.resume
    if (resume) this.queue = this.queue.then(() => resume).then((st) => (this.adopt(st as SessionState<Op>) ? transport.connect() : undefined))
    transport.onMessage = (m) => {
      const link = this.link
      this.enqueue(() => this.onMessage(m, link))
    }
    transport.onStatus = (s) => {
      if (s === 'open') {
        this.online = true
        this.behind = true
        this.link++
        transport.send(
          this.joined
            ? { t: 'hello', room: opts.room, user: opts.user, have: this.rev, last: this.last(), site: this.site, key: this.key, rev: OPS_REV, ...this.needs() }
            : { t: 'hello', room: opts.room, user: opts.user, base: opts.base || undefined, init: true, rev: OPS_REV, ...this.needs() },
        )
      } else if (s === 'closed') {
        this.online = false
        this.peers.clear()
        this.emit('peers', [])
        if (this.status !== 'error') this.setStatus(this.joined ? 'offline' : 'connecting')
      }
    }
    if (!resume) transport.connect()
  }

  private needs(): { needs?: number } {
    return this.opts.needs ? { needs: this.opts.needs } : {}
  }

  /** takes over from the session before (see `SessionOptions.resume`); false when this one cannot go on */
  private adopt(st: SessionState<Op>): boolean {
    if (this.closed || this.status === 'error') return false
    const pending = !!st.inflight || st.buffer.length > 0
    if (!st.joined && !pending && !st.error) return true
    if (st.error) {
      this.fail(st.error)
      return false
    }
    if (st.room !== this.opts.room || st.base !== (this.opts.base ?? 0)) {
      this.fail('The document holds the changes of another shared document: reopen it to join this one')
      return false
    }
    this.rev = st.rev
    this.site = st.site
    this.key = st.key
    this.joined = st.joined
    this.counter = st.counter
    this.log = st.log
    this.inflight = st.inflight
    this.buffer = st.buffer
    return true
  }

  /**
   * What the next session on this document needs to go on from here: the batches applied, and the local changes not
   * yet sequenced (their callers were answered by `close`). Taken once what was queued was processed.
   */
  handoff(): SessionState<Op> {
    const copy = (it: Item<Op>): Item<Op> => ({ op: it.op, applied: it.applied, undo: it.undo, ...(it.done ? { done: () => {} } : {}) })
    return {
      room: this.opts.room,
      base: this.opts.base ?? 0,
      rev: this.rev,
      site: this.site,
      key: this.key,
      joined: this.joined,
      counter: this.counter,
      log: [...this.log],
      inflight: this.inflight && { ...this.inflight, items: this.inflight.items.map(copy) },
      buffer: this.buffer.map(copy),
      ...(this.status === 'error' ? { error: this.error ?? 'Collaboration stopped' } : {}),
    }
  }

  // ---------------------------------------------------------------- public API

  /** local ops not yet confirmed by the hub */
  get pending(): number {
    return (this.inflight?.items.length ?? 0) + this.buffer.length
  }

  /** a unique id for ops created by this client */
  nextId(): string {
    return `${this.site}.${++this.counter}.${Math.random().toString(36).slice(2, 6)}`
  }

  /** applies a local op (through the adapter) and shares it; resolves with the adapter's result */
  submit(op: Op): Promise<unknown> {
    return new Promise((resolve, reject) =>
      this.enqueue(async () => {
        if (this.status === 'error') return reject(new Error(this.error ?? 'Collaboration stopped'))
        if (this.closed) return reject(new Error('Collaboration closed'))
        if (this.adapter.pessimistic?.(op)) {
          try {
            await this.adapter.vet?.(op)
          } catch (e) {
            return reject(e)
          }
          this.buffer.push({ op, applied: false, done: resolve, fail: reject })
        } else {
          let res: ApplyResult
          try {
            res = await this.adapter.apply(op, 'local')
          } catch (e) {
            return reject(e)
          }
          this.buffer.push({ op, applied: true, undo: res.undo })
          // (what follows from it is applied before anything else asked of the session, and before its caller goes on)
          if (res.next) {
            try {
              const next = res.next as Op
              const more = await this.adapter.apply(next, 'local')
              this.buffer.push({ op: next, applied: true, undo: more.undo })
            } catch (e) {
              this.emit('error', e as Error)
            }
          }
          resolve(res.result)
        }
        await this.flush()
      }),
    )
  }

  /** registers a local op the caller already applied (synchronously); `undo` reverts it */
  push(op: Op, undo: unknown) {
    this.buffer.push({ op, applied: true, undo })
    this.tell()
    this.enqueue(async () => this.flush())
  }

  setPresence(data: unknown) {
    this.presence = data
    if (this.presenceTimer) return
    const wait = Math.max(0, 80 - (Date.now() - this.presenceAt))
    this.presenceTimer = setTimeout(() => {
      this.presenceTimer = undefined
      this.presenceAt = Date.now()
      if (this.online && this.joined) this.transport.send({ t: 'presence', data: this.presence })
    }, wait)
  }

  on<K extends keyof SessionEvents>(event: K, fn: (d: SessionEvents[K]) => void): () => void {
    let set = this.listeners.get(event)
    if (!set) this.listeners.set(event, (set = new Set()))
    set.add(fn as (d: never) => void)
    return () => set!.delete(fn as (d: never) => void)
  }

  /** the last `limit` batches as applied here (the context of a snapshot taken at `rev`) */
  context(limit = this.opts.logWindow ?? 5000): Entry<Op>[] {
    return limit > 0 ? this.log.slice(-limit) : []
  }

  /** what the document holds of the room: `rev`, and with a fraction what of the next batch is applied already */
  get seen(): number {
    return this.rev + (this.begun?.n ? this.begun.n / this.begun.ops.length : 0)
  }

  /** the ops of the log and of a batch half applied, each with what `seen` was once it was */
  applied(): { op: Op; seq: number }[] {
    return [...this.log, ...(this.begun ? [this.begun] : [])].flatMap((e) => e.ops.map((op, i) => ({ op, seq: e.seq - 1 + (i + 1) / e.ops.length }))).filter((x) => x.seq <= this.seen)
  }

  /** the local ops not sequenced yet, as they are by now */
  waiting(): Op[] {
    return [...(this.inflight?.items ?? []), ...this.buffer].flatMap((it) => (it.op ? [it.op] : []))
  }

  /** resolves once everything queued so far was processed */
  idle(): Promise<void> {
    return this.queue
  }

  close() {
    this.closed = true
    clearTimeout(this.presenceTimer)
    clearTimeout(this.digestTimer)
    this.transport.close()
    this.abandon('Collaboration closed')
    this.listeners.clear()
  }

  // ---------------------------------------------------------------- internals

  /** the id of the batch at `rev`, when known (from the log, or the context of the snapshot joined from) */
  private last(): string | undefined {
    const e = this.log[this.log.length - 1]
    return e && e.seq === this.rev ? e.id : undefined
  }

  /** after the document changed: its fingerprint is reported once things are quiet (see `Adapter.digest`) */
  private scheduleDigest() {
    if (!this.adapter.digest || !this.hubDigests || this.closed) return
    clearTimeout(this.digestTimer)
    this.digestTimer = setTimeout(() => this.enqueue(() => this.reportDigest()), this.opts.digestDelay ?? 1500)
  }

  private async reportDigest() {
    if (this.closed || this.status !== 'live' || !this.online || this.pending > 0 || this.rev === this.digested) return
    const rev = this.rev
    let d: string | undefined
    try {
      d = await this.adapter.digest!()
    } catch (e) {
      console.error('[office-engine collab] digest failed', e)
      return
    }
    // (a local op registered meanwhile, `push`, is in the document: the fingerprint is not the room's)
    if (!d || this.closed || this.rev !== rev || this.pending > 0) return
    this.digested = rev
    this.transport.send({ t: 'digest', seq: rev, d })
  }

  private emit<K extends keyof SessionEvents>(event: K, data: SessionEvents[K]) {
    for (const fn of this.listeners.get(event) ?? []) (fn as (d: SessionEvents[K]) => void)(data)
  }

  /** (read through a call: the status changes while the batches of a welcome are applied) */
  private statusNow(): CollabStatus {
    return this.status
  }

  private setStatus(s: CollabStatus) {
    if (this.status === s) return
    this.status = s
    this.emit('status', s)
  }

  /**
   * Stops the session. The document is left as it is: the local changes not in the room (`pending`) are still in it,
   * and the message says so, since reopening (what it asks) starts from the room's copy without them: saving this one
   * first keeps them (`save` is not a shared edit, it still works).
   */
  private fail(message: string) {
    const n = this.pending
    this.error = n ? `${message}. ${n === 1 ? 'One change' : `${n} changes`} of yours ${n === 1 ? 'is' : 'are'} not in the shared copy: save this copy first to keep ${n === 1 ? 'it' : 'them'}` : message
    this.setStatus('error')
    this.abandon(message)
    this.emit('error', new Error(this.error))
  }

  /**
   * The ops that wait for the hub before they are applied will not be: their callers are told (a row insert, a slide
   * added, a style made: the call that asked for it waited for an answer that never came).
   */
  private abandon(message: string) {
    for (const it of [...(this.inflight?.items ?? []), ...this.buffer]) {
      const fail = it.fail
      if (!fail) continue
      // (still an op that waits for the hub: it is applied when sequenced, with no one to answer)
      it.done = () => {}
      it.fail = undefined
      fail(new Error(message))
    }
  }

  private enqueue(fn: () => Promise<void> | void) {
    this.queue = this.queue
      .then(fn)
      .catch((e) => {
        console.error('[office-engine collab]', e)
        this.emit('error', e as Error)
      })
      // (whatever adds or settles a local op is queued)
      .then(() => this.tell())
  }

  private tell() {
    const n = this.pending
    if (n !== this.told) this.emit('pending', (this.told = n))
  }

  private async onMessage(m: HubMsg, link: number) {
    if (this.closed || this.status === 'error') return
    switch (m.t) {
      case 'welcome': {
        if (m.reset) return this.fail('The shared document history was reset; reopen the document')
        const first = !this.joined
        // (before anything is applied: a copy that went on would show the file without those changes, and say nothing)
        if (first && this.adapter.knows && this.foreignHistory(m)) return this.fail(FOREIGN)
        this.site = m.site
        this.key = m.key
        this.hubDigests = m.digest === true
        this.joined = true
        if (first) {
          this.log = (m.ctx ?? []) as Entry<Op>[]
          this.setStatus('syncing')
          if (Array.isArray(m.init) && !(await this.init(m.init as Op[], m.origin))) return
        }
        this.peers.clear()
        for (const p of m.peers) this.peers.set(p.site, checkedPeer(p))
        this.emit('peers', [...this.peers.values()])
        for (const b of m.log) {
          await this.onBatch(b)
          // a batch that cannot be merged stopped the session: it does not go live again with the rest unread (the
          // document stayed editable, and what was typed forked from the room's)
          if (this.statusNow() === 'error') return
        }
        // (the connection may have broken and opened again meanwhile: what was missed then is in the welcome to come)
        if (link === this.link) this.behind = false
        if (this.inflight) {
          // not sequenced before the connection dropped: its ops were rebased onto everything up to
          // `rev` meanwhile, so that is their base now (the hub ignores it if the first send arrived)
          this.inflight.base = this.rev
          this.transport.send({ t: 'ops', id: this.inflight.id, base: this.rev, ops: this.inflight.items.map((i) => i.op).filter(notNull) })
        }
        await this.flush()
        if (this.presence !== undefined) this.transport.send({ t: 'presence', data: this.presence })
        this.setStatus('live')
        this.scheduleDigest()
        return
      }
      case 'batch':
        return this.onBatch(m.b)
      case 'presence': {
        const p = this.peers.get(m.site)
        if (p) {
          this.peers.set(m.site, { ...p, presence: m.data })
          this.emit('peers', [...this.peers.values()])
        }
        return
      }
      case 'join':
        this.peers.set(m.peer.site, checkedPeer(m.peer))
        this.emit('peers', [...this.peers.values()])
        return
      case 'leave':
        this.peers.delete(m.site)
        this.emit('peers', [...this.peers.values()])
        return
      case 'error':
        return this.fail(m.message)
      case 'diverged':
        // edits made on it would be applied differently by the others: it stops here, to be opened again
        this.emit('diverged', m.seq)
        return this.fail('This copy of the shared document went out of step with the others; reopen the document')
    }
  }

  /**
   * Brings the file opened to the snapshot joined from (see `Snapshot.init`): the room's base file, which it must be.
   * Another (the snapshot's own document, opened by a host that took the wrong file) would have the operations applied
   * a second time: the session stops instead. False when it stopped.
   */
  private async init(ops: Op[], origin: string | undefined): Promise<boolean> {
    if (origin !== undefined) {
      let d: string | undefined
      try {
        d = await this.adapter.digest?.()
      } catch (e) {
        console.error('[office-engine collab] digest failed', e)
      }
      // (none: this copy cannot tell, and the fingerprints it reports later do)
      if (d !== undefined && d !== origin) {
        this.fail("The file opened is not the one this shared document starts from: open the room's base file")
        return false
      }
    }
    await this.remote(ops)
    this.adapter.settled?.()
    this.emit('change', undefined)
    return this.statusNow() !== 'error'
  }

  private async onBatch(b: Batch) {
    if (b.seq <= this.rev) return
    if (b.seq !== this.rev + 1) return this.fail(`Missed operations (${this.rev + 1}…${b.seq - 1})`)
    if (this.inflight && b.id === this.inflight.id) await this.ack(b)
    else {
      const ops = this.canonical(b)
      if (ops === null) return
      this.begun = { seq: b.seq, ops, n: 0 }
      await this.remote(ops)
      this.adapter.arrived?.(Array.isArray(b.ops) ? (b.ops as Op[]) : [])
      this.log.push({ seq: b.seq, site: b.site, ops, id: b.id })
    }
    this.rev = b.seq
    this.begun = undefined
    const max = this.opts.logWindow ?? 5000
    if (this.log.length > max) this.log.splice(0, this.log.length - max)
    await this.flush()
    this.adapter.settled?.()
    this.emit('change', undefined)
    this.scheduleDigest()
  }

  /**
   * Whether what a room holds was made with its file opened as another kind of document (a later release may open a
   * file as something else): all of what earlier revisions made, or all there is, is of another kind. One op that is
   * not of this kind among others that are locks nobody out: it is left to fail alone, as any op that cannot apply.
   */
  private foreignHistory(m: Extract<HubMsg, { t: 'welcome' }>): boolean {
    // a snapshot taken with the document open as this kind (what its context holds was applied to it) proves the kind:
    // what comes after it holds only what is new, and one unknown operation there would be all there is
    if (m.from > 0 && Array.isArray(m.ctx) && m.ctx.some((e) => Array.isArray(e.ops) && e.ops.some((o) => this.adapter.knows!(o as Op)))) return false
    // (what brings an upload to a snapshot was made of the history before it: of no newer a revision than that)
    const held: [op: unknown, older: boolean][] = (Array.isArray(m.init) ? (m.init as unknown[]) : []).map((o) => [o, true])
    for (const b of Array.isArray(m.log) ? m.log : []) for (const o of Array.isArray(b.ops) ? b.ops : []) held.push([o, (b.rev ?? 0) < OPS_REV])
    const told = held.filter(([o]) => {
      const t = (o as { t?: unknown } | null)?.t
      return typeof t === 'string' && t !== 'revert' && t !== 'comment'
    })
    const noneKnown = (list: typeof told) => !!list.length && !list.some(([o]) => this.adapter.knows!(o as Op))
    return noneKnown(told) || noneKnown(told.filter(([, older]) => older))
  }

  /** batch ops transformed against the concurrent batches sequenced before it */
  private canonical(b: Batch): Op[] | null {
    // (a batch of a hub that does not check what it relays: no list of ops is no ops)
    const sent = Array.isArray(b.ops) ? (b.ops as Op[]) : []
    let ops = sent.map((o) => o as Op | null)
    if (b.base < b.seq - 1 && (this.log[0]?.seq ?? Infinity) > b.base + 1 && this.rev > b.base) {
      this.fail('Operation is too old to merge; reopen the document')
      return null
    }
    const prior: Op[] = []
    for (const e of this.log) {
      if (e.seq <= b.base || e.site === b.site) continue
      ops = this.over(ops, e.ops)
      prior.push(...e.ops)
    }
    const out = ops.filter(notNull)
    if (prior.length) this.adapter.merged?.(out, prior, sent.filter((_, i) => ops[i] !== null))
    return out
  }

  /**
   * The ops of one batch (each made after the ones before it) adjusted to apply after `prior`, sequenced first. A
   * prior op goes through the ops of the batch one by one, as the later ones see it: two keys typed one after the
   * other, and another site's key typed between the two places, gave the second key after it. The sender (`remote`)
   * and every other client (`canonical`) compute the same: the room agrees.
   *
   * `waiting`: `ops` are our own not yet sequenced, of more than one batch. One that waits for the hub is not in the
   * document the ops after it were made on: `prior` goes on to them as it came to it, and `ack` moves them past it. (It
   * is the last of its batch: no other client meets the case.)
   */
  private over(ops: (Op | null)[], prior: Op[], waiting = false): (Op | null)[] {
    let out = ops
    for (const r of prior) {
      let seen: Op | null = r
      out = out.map((o) => {
        if (o === null || seen === null) return o
        const next = this.adapter.transform(o, seen)
        if (!waiting || !this.adapter.pessimistic?.(o)) seen = this.adapter.transform(seen, o, true)
        return next
      })
    }
    return out
  }

  private async revertAll(items: Item<Op>[]) {
    for (let i = items.length - 1; i >= 0; i--) {
      const it = items[i]
      if (!it.applied) continue
      try {
        await this.adapter.revert(it.undo)
      } catch (e) {
        console.error('[office-engine collab] revert failed', e)
      }
      it.applied = false
      it.undo = undefined
    }
  }

  /** `answers`: where the answer to the caller of a pessimistic op goes, for `ack` to give it at the right time */
  private async replay(it: Item<Op>, kind: ApplyKind, answers?: (() => void)[]) {
    if (!it.op) return
    try {
      const res = await this.adapter.apply(it.op, kind)
      it.undo = res.undo
      it.applied = true
      if (it.done) {
        const done = it.done
        it.done = undefined
        if (answers) answers.push(() => done(res.result))
        else done(res.result)
      }
    } catch (e) {
      // keep the op in the batch: other clients run it too and fail the same way
      console.error('[office-engine collab] replay failed', e)
    }
  }

  /**
   * The adapter's async work before `ops` are applied. A failure doesn't stop the session (a batch that can't be
   * processed would block the room for good: everyone replays it): `apply` then fails for the op concerned and only
   * that op is lost.
   */
  private async prepare(ops: Op[]) {
    try {
      await this.adapter.prepare?.(ops)
    } catch (e) {
      console.error('[office-engine collab] prepare failed', e)
    }
  }

  private async remote(ops: Op[]) {
    await this.prepare(ops)
    const pending = [...(this.inflight?.items ?? []), ...this.buffer]
    if (!pending.length) return this.applyAll(ops)
    const next = this.over(
      pending.map((it) => it.op),
      ops,
      true,
    )
    const applied = pending.filter((it) => it.applied && it.op).map((it) => it.op as Op)
    const made = pending.map((it) => it.op)
    const rebase = next.some((o, i) => o !== pending[i].op) || (applied.length > 0 && (this.adapter.conflicts?.(applied, ops) ?? true))
    if (rebase) await this.revertAll(pending)
    await this.applyAll(ops)
    pending.forEach((it, i) => (it.op = next[i]))
    if (!rebase) return
    // (once more, past what they turned out to do)
    if (this.adapter.amends) this.over(made, ops, true).forEach((op, i) => (pending[i].op = op))
    for (const it of pending) {
      if (!it.op || (this.adapter.pessimistic?.(it.op) && !it.applied && it.done)) continue
      await this.replay(it, 'replay')
    }
  }

  private async applyAll(ops: Op[]) {
    for (const [i, op] of ops.entries()) {
      await this.applyRemote(op)
      if (this.begun) this.begun.n = i + 1
    }
  }

  private async applyRemote(op: Op) {
    try {
      await this.adapter.apply(op, 'remote')
    } catch (e) {
      console.error('[office-engine collab] remote op failed', e, op)
      this.emit('error', e as Error)
    }
  }

  /** our in-flight batch was sequenced */
  private async ack(b: Batch) {
    const items = this.inflight!.items
    this.inflight = null
    const hole = items.findIndex((it) => it.op && !it.applied)
    const answers: (() => void)[] = []
    if (hole >= 0) {
      // the ops of the batch that were waiting for the hub: the local ops made since were made on a document without
      // them, and are moved past them before they are replayed and sent (a row typed in while a row insert above it
      // waited went to the row below it: the one the insert had pushed down to where it was typed)
      const waited = items.slice(hole).filter((it) => it.op && !it.applied).map((it) => it.op as Op)
      await this.prepare(waited)
      // pessimistic ops run now, in order: later local ops are replayed after them (those made while `prepare` waited too)
      const tail = [...items.slice(hole), ...this.buffer]
      await this.revertAll(tail)
      for (const it of tail) {
        const unsent = !items.includes(it)
        if (unsent) for (const w of waited) if (it.op) it.op = this.adapter.transform(it.op, w)
        const waiting = unsent && it.op && this.adapter.pessimistic?.(it.op) && it.done
        if (!waiting) await this.replay(it, it.done ? 'local' : 'replay', answers)
      }
    }
    const done = items.filter((it) => it.undo !== undefined && it.undo !== null).map((it) => it.undo)
    if (done.length) {
      try {
        await this.adapter.sequenced?.(done)
      } catch (e) {
        console.error('[office-engine collab] sequenced failed', e)
      }
    }
    // their callers go on only now, with the local ops made meanwhile back in place: what a caller does next (apply
    // the style the op added…) is ordered after those ops, so it must not be built on the document without them
    for (const answer of answers) answer()
    for (const it of items) if (it.done) it.done(null)
    this.log.push({ seq: b.seq, site: b.site, ops: items.map((i) => i.op).filter(notNull), id: b.id })
  }

  private get sendable(): boolean {
    return !this.inflight && !!this.buffer.length && this.online && this.joined && !this.closed && this.status !== 'error'
  }

  /** (called in the queue: nothing is applied while it waits for `due`) */
  private async flush() {
    const waits = (it: Item<Op>) => it.op !== null && !it.applied && !!this.adapter.pessimistic?.(it.op)
    if (this.adapter.due)
      for (let it: Item<Op> | undefined; this.sendable && (it = this.buffer.find(waits)); ) {
        try {
          const op = await this.adapter.due(it.op as Op, this.behind)
          // (the connection may have gone meanwhile: it is asked again when it is back)
          if (op === undefined || (op && !this.sendable)) return
          it.op = op
          if (op) break
          it.done?.(null)
        } catch (e) {
          it.op = null
          it.fail?.(e as Error)
        }
        it.done = it.fail = undefined
      }
    if (!this.sendable) return
    // a batch ends with its first op that waits for the hub: the ops after it are made on a document without it, and
    // are moved past it (`ack`) before they are sent — sent in its batch, they went to the room as made, wrong
    const cut = this.buffer.findIndex(waits)
    const items = cut >= 0 ? this.buffer.slice(0, cut + 1) : this.buffer
    this.buffer = cut >= 0 ? this.buffer.slice(cut + 1) : []
    const id = `${this.site}-${Date.now().toString(36)}-${++this.counter}`
    this.inflight = { id, base: this.rev, items }
    this.transport.send({ t: 'ops', id, base: this.rev, ops: items.map((i) => i.op).filter(notNull) })
  }
}
