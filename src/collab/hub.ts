/**
 * Runtime-agnostic collaboration hub: one sequencer + op log per room.
 * Wire it to any socket server (see scripts/collab-server.ts for Bun):
 *
 *   const conn = hub.connect((msg) => socket.send(encode(msg)))
 *   socket.onmessage = (e) => conn.receive(decode(e.data))
 *   socket.onclose = () => conn.close()
 *
 * Snapshots (see `compact`) bound the history: register one with `hub.snapshot()` and new clients
 * open its file and only replay the batches after it, while the hub drops older batches.
 */
import { cssColor } from '../core/color'
import { decode } from './codec'
import { ALREADY, checkClientMsg, MALFORMED, MAX_PARTS, PART_WAIT, PARTS_LOST, OPS_REV, PEER_COLORS, pieceOf, TOO_OLD, type Batch, type ClientMsg, type HubMsg, type OpsPart, type PeerInfo, type Snapshot } from './protocol'

export interface RoomState {
  id: string
  /** last batch sequenced */
  seq: number
  /**
   * last batch sent to the clients. A batch is sequenced when it arrives, and sent (to every client, its author
   * included, for whom that is the acknowledgement) once `onBatch` stored it: see `HubOptions.onBatch`
   */
  published: number
  /** batches sequenced and not yet sent, in order, with whether each is stored */
  unstored: { b: Batch; stored: boolean }[]
  /** every batch with seq > `start`, in order */
  log: Batch[]
  /** batches older than this were dropped (after a snapshot) */
  start: number
  ids: Set<string>
  /** `rev`: the revision the client speaks; `outdated`: tells it the room moved to a newer one, and takes it out */
  peers: Map<number, { info: PeerInfo; send: (m: HubMsg) => void; rev: number; outdated: () => void }>
  /**
   * The revision of the room (`OPS_REV`): the highest among its batches, its snapshots and the clients that joined.
   * Every copy speaks it: a client of a lower one is refused, and those connected when a newer one joins are told.
   */
  rev: number
  nextSite: number
  /** the key given with each site: a client that reconnects with its site and that key has the site again */
  keys: Map<number, string>
  /** snapshots clients can join from, by seq (their context, and what brings the base file to them: see `Snapshot`) */
  snaps: Map<number, Snapshot>
  /** reads one from storage that the room did not load with (see `RoomLog.snapshotAt`) */
  snapshotAt?: RoomLog['snapshotAt']
  /**
   * batches based below this are refused: a client that joins from the latest snapshot holds the batches of its
   * context only, and could not merge one based further back (nor could anyone who replays the log later)
   */
  floor: number
  /** fingerprints the clients reported (`digest`), by seq */
  digests: Map<number, Tally>
  /** the last question put to the arbiter: they are asked one after the other, each may have it build the whole document */
  asking?: Promise<unknown>
  /**
   * copies that could not apply an operation, with the last state each reported and the one it said so of (`at`), until
   * the arbiter has said whether they still hold the room's document: see `judge`
   */
  failed: Map<number, { seq: number; d: string; at: number }>
  judging?: boolean
  /** copies the arbiter found not to: their fingerprints speak for nobody */
  out: Set<number>
}

/** `d`: the fingerprint the arbiter gives (none: it cannot say) */
type Answer = { d?: string; took: number }

/** the fingerprints reported for one seq, and what was decided of them */
interface Tally {
  /** fingerprint → the sites that reported it */
  groups: Map<string, Set<number>>
  /** the fingerprint the copies must have (a majority's, or the arbiter's): a site that reports another is told */
  agreed?: string
  /** the copies differ with no majority: it is settled once, by the arbiter */
  asked?: boolean
  /** what the arbiter says, asked for once, and how long it took (ms) */
  said?: Promise<Answer>
  /** sites told `diverged` (once each) */
  told: Set<number>
}

/** A persisted room: its latest snapshot and the batches after it (and possibly some before). */
export interface RoomLog {
  log: Batch[]
  snapshot?: Snapshot & { sites?: number }
  /**
   * An earlier snapshot, when a client joins from one the room does not hold: a room that is loaded has the latest
   * only, and offered the `keep` latest before it left memory (a page may have opened the file of one of them since).
   * Asked for one the batches loaded reach back to; nothing when `seq` is not among the `keep` latest stored.
   */
  snapshotAt?: (seq: number, keep: number) => Promise<Snapshot | undefined>
}

type Loaded = Batch[] | RoomLog | undefined

export interface HubOptions {
  /**
   * Called for every sequenced batch, to store it (and rebuild the room after a restart). When it returns a promise,
   * the batch is sent to the clients, and acknowledged to its author, only once that promise resolved, in sequence
   * order: whatever a client holds as the room's was stored. A hub that stops then (a crash, a restart, storage that
   * fails for a while) loses nothing any client has: the author of a batch not stored still holds it and sends it
   * again. (Sent at once, a batch acknowledged and lost with the hub was gone, and a client that had it went on with
   * another history than the room's: the batches numbered in its place after the restart were skipped as applied.)
   * A promise that rejects means the batch cannot be stored: the room is reset. Returning anything else (nothing)
   * sends the batch at once.
   */
  onBatch?: (room: string, batch: Batch) => unknown
  /** rebuilds a room (e.g. from storage) the first time it is used */
  loadLog?: (room: string) => Loaded | Promise<Loaded>
  /** called when the last peer left a room */
  onIdle?: (room: string) => void
  /** batches kept below the latest snapshot for clients reconnecting from older states (default 1000) */
  retain?: number
  /** most recent snapshots clients can still join from (default 3) */
  keep?: number
  /**
   * How far behind the room a client's ops may be based (default 4000 batches). The other clients merge a batch
   * with what was sequenced since its base, which they keep for their last `logWindow` batches (5000): a batch
   * based further back stops every client that receives it, now and whenever the log is replayed.
   */
  maxBehind?: number
  /**
   * The fingerprint of the room's document after `seq` as the room's log builds it: a headless copy (`compact`, then
   * the engine's `collab.digest`), which no client's state can lead astray. Asked only when the copies that reported
   * at `seq` disagree and no fingerprint has a majority of the connected copies (two copies, one each): the copies that
   * differ from its answer are told `diverged`. Without one (or when it gives nothing), every copy of such a split is
   * told: none can be trusted over another, and each reopens from the room's log.
   * Asked too when a copy could not apply an operation (`digest` with `failed`): soon, without waiting for the others,
   * and also where it is the only one there. The answer is then about that copy alone. A room asks one question at a
   * time, and for such copies no more than takes a fifth of the time.
   */
  arbiter?: (room: string, seq: number) => Promise<string | undefined> | string | undefined
  /**
   * The highest revision of operations (`OPS_REV`) a client may bring to a room: this build's by default. A client
   * of a higher one is refused: a room moves to the revision of the newest client and takes the older copies out,
   * which is not for any hello to ask (a number out of nowhere would empty the room), and a server that takes
   * snapshots applies the operations with its own editor (`compact` refuses a history newer than it). Update the hub
   * before the clients; a hub that only relays may set it higher.
   */
  maxRev?: number
  /**
   * Takes a large change in parts (default true, see `OpsPart`). False: it offers no client to, and refuses the parts of
   * one that sends them all the same. Each change comes as one message then, and what the server takes for a message is
   * the largest there can be.
   */
  parts?: boolean
}

/** how long the arbiter has for one answer (ms): it may build a large document from a long log */
const PATIENCE = 5 * 60_000
const NEWER = 'This shared document needs a newer version of the editor'
const MOVED = 'This shared document is now edited with a newer version of the editor: load the page again to go on'
const EARLIER = 'This shared document holds changes made with an older version of the editor, which cannot be applied to this file as it is read now: save it with the older version and share the saved file'
const OLDER = 'The server of this shared document runs an older version than this editor'

/** `x`, or undefined when it takes longer than `ms` */
async function within<T>(ms: number, x: Promise<T> | T): Promise<T | undefined> {
  let none!: () => void
  const late = new Promise<undefined>((r) => (none = () => r(undefined)))
  const timer = setTimeout(none, ms)
  try {
    return await Promise.race([x, late])
  } finally {
    clearTimeout(timer)
  }
}

export interface ConnectOptions {
  /** this connection reads: its ops are refused (presence is relayed). Who may write is the server's to say */
  readOnly?: boolean
}

export interface HubConnection {
  receive(msg: ClientMsg): void
  close(): void
}

export class CollabHub {
  readonly rooms = new Map<string, RoomState>()
  private loading = new Map<string, Promise<RoomState>>()

  constructor(private opts: HubOptions = {}) {}

  /** the room, loaded through `loadLog` the first time */
  room(id: string): Promise<RoomState> {
    const r = this.rooms.get(id)
    if (r) return Promise.resolve(r)
    let p = this.loading.get(id)
    if (!p) {
      p = Promise.resolve(this.opts.loadLog?.(id)).then((loaded): RoomState | Promise<RoomState> => {
        // reset while loading: the loaded state is stale, load again
        if (this.loading.get(id) !== p) return this.room(id)
        const r = this.rooms.get(id) ?? createRoom(id, loaded)
        this.rooms.set(id, r)
        return r
      })
      p.finally(() => this.loading.get(id) === p && this.loading.delete(id)).catch(() => {})
      this.loading.set(id, p)
    }
    return p
  }

  /**
   * Gets the room the snapshot a client joins from, when it does not hold it and storage may (see `RoomLog.snapshotAt`);
   * undefined: there is nothing to wait for
   */
  private earlier(r: RoomState, msg: Extract<ClientMsg, { t: 'hello' }>): Promise<void> | undefined {
    const base = msg.base ?? 0
    if (!r.snapshotAt || msg.have !== undefined || base <= 0 || base < r.start || base > r.published || r.snaps.has(base)) return undefined
    return r.snapshotAt(base, this.opts.keep ?? 3).then((snap) => {
      if (snap?.seq === base) r.snaps.set(base, snap)
    })
  }

  /** forgets a room (its log and peers) — e.g. when a new base file is uploaded */
  reset(id: string, message = 'Room was reset') {
    const r = this.rooms.get(id)
    if (r) for (const p of r.peers.values()) p.send({ t: 'error', message })
    this.rooms.delete(id)
    this.loading.delete(id)
  }

  /** sends the stored batches at the front of the room's queue, in order */
  private publish(r: RoomState) {
    while (r.unstored.length && r.unstored[0].stored) {
      const { b } = r.unstored.shift()!
      r.published = b.seq
      for (const p of r.peers.values()) p.send({ t: 'batch', b })
    }
  }

  /** `b` was just sequenced in `r`: stored (through `onBatch`), then sent */
  private store(r: RoomState, b: Batch) {
    const entry = { b, stored: false }
    r.unstored.push(entry)
    let res: unknown
    try {
      res = this.opts.onBatch?.(r.id, b)
    } catch (e) {
      res = Promise.reject(e)
    }
    if (!res || typeof (res as { then?: unknown }).then !== 'function') {
      entry.stored = true
      return this.publish(r)
    }
    ;(res as Promise<unknown>).then(
      () => {
        entry.stored = true
        this.publish(r)
      },
      (e) => {
        if (this.rooms.get(r.id) === r) this.reset(r.id, `The room's changes cannot be stored (${(e as Error)?.message ?? e}); reopen the document`)
      },
    )
  }

  /**
   * A client's fingerprint of the document after `seq`. Copies that applied the same batches must have the same one;
   * a copy that differs went out of step and is told so (`diverged`), to stop before what it saves or sends spreads
   * it. Which one differs is decided on what is known, never on a first pair of reports: a fingerprint that a strict
   * majority of the connected copies reported is the room's; short of that, once every connected copy reported, the
   * arbiter's answer is (see `HubOptions.arbiter`), or else no copy's is and all of them are told. (A copy that is
   * busy reports a later state when it is quiet: a seq some never report stays undecided, and a copy out of step
   * shows at the next one.)
   * `failed`: the copy could not apply an operation. That may be one no copy can apply, so it is no answer by itself:
   * see `judge`.
   */
  private compare(r: RoomState, site: number, seq: number, d: string, failed = false) {
    if (r.out.has(site)) return
    let t = r.digests.get(seq)
    if (!t) {
      r.digests.set(seq, (t = { groups: new Map(), told: new Set() }))
      while (r.digests.size > 64) r.digests.delete(r.digests.keys().next().value!)
    }
    for (const [k, sites] of t.groups) if (sites.delete(site) && !sites.size) t.groups.delete(k)
    let group = t.groups.get(d)
    if (!group) t.groups.set(d, (group = new Set()))
    group.add(site)
    const was = r.failed.get(site)
    if (this.opts.arbiter && (failed || was)) {
      r.failed.set(site, { seq, d, at: failed ? seq : was!.at })
      void this.judge(r)
    }
    if (t.agreed !== undefined) return this.settle(r, seq, t, t.agreed)
    if (t.asked) return
    for (const [k, g] of t.groups) if (this.most(r, t, g)) return t.groups.size > 1 ? this.settle(r, seq, t, k) : undefined
    let reported = 0
    for (const g of t.groups.values()) for (const s of g) if (r.peers.has(s)) reported++
    if (t.groups.size < 2 || reported < r.peers.size - r.out.size) return
    t.asked = true
    if (!this.opts.arbiter) return this.settle(r, seq, t, null)
    const there = () => this.rooms.get(r.id) === r && r.digests.get(seq) === t
    void this.ask(r, seq, there).then(({ d }) => there() && this.settle(r, seq, t, d ?? null))
  }

  /** whether `g` is more than half of the copies: of those connected, and of those that said what they had and left */
  private most(r: RoomState, t: Tally, g: Set<number>): boolean {
    let n = r.peers.size - r.out.size
    for (const x of t.groups.values()) for (const s of x) if (!r.peers.has(s)) n++
    return g.size * 2 > n
  }

  /** the arbiter's fingerprint for `seq`; `wanted`: whether it still matters when its turn comes */
  private ask(r: RoomState, seq: number, wanted: () => boolean): Promise<Answer> {
    const t = r.digests.get(seq)
    if (t?.said) return t.said
    const said = (r.asking ?? Promise.resolve()).then(async (): Promise<Answer> => {
      if (!wanted()) return { took: 0 }
      const from = Date.now()
      let d: string | undefined
      try {
        // (one that never answers does not keep the room from asking again)
        d = await within(PATIENCE, this.opts.arbiter!(r.id, seq))
      } catch (e) {
        console.error(`[office-engine collab] the arbiter of room ${r.id} failed at ${seq}`, e)
      }
      // (it may know the next time)
      if (d === undefined && t) t.said = undefined
      return { d, took: Date.now() - from }
    })
    r.asking = said
    if (t) t.said = said
    return said
  }

  /**
   * Whether the copies that could not apply an operation still hold the room's document, from the arbiter: nobody else
   * would say in a room that is never quiet, and the copy went on with what it has. It is asked about the last state
   * such a copy reported, and only they are told: an arbiter can be unable to apply the very same operation (it reads a
   * large CSV as they do), so its answer is held against no copy that could, nor against one that has what most have.
   */
  private async judge(r: RoomState) {
    if (r.judging) return
    r.judging = true
    const there = () => this.rooms.get(r.id) === r
    try {
      while (there() && r.failed.size) {
        const [{ seq }] = r.failed.values()
        const asked = [...r.failed].filter(([, x]) => x.seq === seq).map(([site, x]) => ({ site, d: x.d, peer: r.peers.get(site) }))
        const { d: k, took } = await this.ask(r, seq, there)
        if (!there()) return
        const t = r.digests.get(seq)
        // (one alone in the room is no majority)
        const right = (d: string) => k === undefined || k === d || (!!t && (t.groups.get(d)?.size ?? 0) > 1 && this.most(r, t, t.groups.get(d)!))
        for (const { site, d, peer } of asked) {
          const now = r.failed.get(site)
          if (!now || !peer || r.peers.get(site) !== peer) continue
          r.failed.delete(site)
          if (right(d)) {
            // (it failed another since: its next turn is after the others')
            if (now.at > seq) r.failed.set(site, now)
            continue
          }
          r.out.add(site)
          for (const t of r.digests.values()) for (const [x, g] of t.groups) if (g.delete(site) && !g.size) t.groups.delete(x)
          peer.send({ t: 'diverged', seq })
        }
        // (what a copy says of itself does not keep the server busy)
        await new Promise((next) => setTimeout(next, 4 * took))
      }
    } catch (e) {
      console.error('[office-engine collab]', e)
    } finally {
      r.judging = false
    }
  }

  /** `site` is not in the room any more, or comes anew */
  private forget(r: RoomState, site: number) {
    r.peers.delete(site)
    r.failed.delete(site)
    r.out.delete(site)
  }

  /** `agreed`: the fingerprint copies must have at `seq` (null: none is known to be right); tells those that differ */
  private settle(r: RoomState, seq: number, t: Tally, agreed: string | null) {
    if (agreed !== null) t.agreed = agreed
    for (const [k, g] of t.groups) {
      if (k === agreed) continue
      for (const s of g) {
        if (t.told.has(s)) continue
        t.told.add(s)
        r.peers.get(s)?.send({ t: 'diverged', seq })
      }
    }
  }

  /** drops an idle room from memory (it is loaded again on the next join); false while peers are connected */
  unload(id: string): boolean {
    const r = this.rooms.get(id)
    if (r?.peers.size) return false
    this.rooms.delete(id)
    return true
  }

  /**
   * Registers a snapshot of a loaded room (`compact` output, its file stored where clients can open
   * it): clients may join from it (with its `init`, those that opened the base file: see `Snapshot.init`), and
   * batches older than `retain` below it are dropped.
   * Returns false when the snapshot doesn't fit the room (e.g. it was reset meanwhile).
   */
  snapshot(id: string, snap: Snapshot): boolean {
    const r = this.rooms.get(id)
    if (!r || snap.seq > r.published || snap.seq < r.start) return false
    r.snaps.set(snap.seq, snap)
    r.rev = Math.max(r.rev, snap.rev ?? 0)
    const seqs = [...r.snaps.keys()].sort((a, b) => a - b)
    const newest = seqs[seqs.length - 1]
    r.floor = Math.max(r.floor, mergeFloor(r.snaps.get(newest)!))
    for (const s of seqs.splice(0, Math.max(0, seqs.length - (this.opts.keep ?? 3)))) r.snaps.delete(s)
    const cut = Math.min(seqs[0], seqs[seqs.length - 1] - (this.opts.retain ?? 1000))
    if (cut > r.start) {
      let n = 0
      while (n < r.log.length && r.log[n].seq <= cut) r.ids.delete(r.log[n++].id)
      r.log.splice(0, n)
      r.start = cut
    }
    return true
  }

  connect(send: (m: HubMsg) => void, conn: ConnectOptions = {}): HubConnection {
    let room: RoomState | undefined
    let site = 0
    let rev = 0
    let closed = false
    /** the batch that comes in parts, and what is here of it */
    let coming: { id: string; of: number; got: string[]; size: number } | null = null
    /** the batch whose parts were let go: the rest of them, still on their way, are nothing */
    let lost: string | undefined
    let late: ReturnType<typeof setTimeout> | undefined
    /** messages received while the room loads */
    let queued: ClientMsg[] | null = null
    const broadcast = (m: HubMsg, except?: number) => {
      if (!room) return
      for (const [s, p] of room.peers) if (s !== except) p.send(m)
    }
    const join = (r: RoomState, msg: Extract<ClientMsg, { t: 'hello' }>) => {
      // a client of a revision before the room's cannot apply what the room holds, or would hold another document
      // after it (before anything else: it is given no site)
      rev = msg.rev ?? 0
      if (rev < r.rev) return send({ t: 'error', message: NEWER })
      if (rev > (this.opts.maxRev ?? OPS_REV)) return send({ t: 'error', message: OLDER })
      // (before the room moves to this client's revision: those who made what it holds go on editing it)
      const needs = msg.needs ?? 0
      if (needs && (r.log.some((b) => (b.rev ?? 0) < needs) || [...r.snaps.values()].some((s) => s.seq > 0 && (s.rev ?? 0) < needs))) return send({ t: 'error', message: EARLIER })
      let from: number
      let snap: Snapshot | undefined
      let reset: boolean
      if (msg.have !== undefined) {
        // reconnect: everything after `have` is needed, from the same history (the batch it applied last is ours)
        from = msg.have
        reset = from > r.published || from < r.start || !holds(r, from, msg.last)
      } else {
        // first join from the original upload (0) or a snapshot
        from = msg.base ?? 0
        snap = from === 0 ? undefined : r.snaps.get(from)
        reset = from > r.published || from < r.start || (from > 0 && !snap)
        // a snapshot joined by opening the base file: a client that cannot bring that file to it would edit the upload
        // as if it were the snapshot's document (see `Snapshot.init`)
        if (!reset && snap?.init && !msg.init) return send({ t: 'error', message: NEWER })
      }
      room = r
      // a site again only for the client it was given to: after a restart the hub does not know which client had
      // which site, and two clients with one site would skip each other's batches as their own
      const again = msg.site !== undefined && msg.key !== undefined && r.keys.get(msg.site) === msg.key && !r.peers.has(msg.site)
      site = again ? msg.site! : r.nextSite++
      if (!again) r.keys.set(site, randomKey())
      const used = new Set([...r.peers.values()].map((p) => p.info.color))
      // a color the client asks for is relayed to every peer, whose views use it as CSS: a color, or one of the palette
      const color = cssColor(msg.user.color) || PEER_COLORS.find((c) => !used.has(c)) || PEER_COLORS[site % PEER_COLORS.length]
      const info: PeerInfo = { ...msg.user, site, color }
      const joined = snap && !reset ? { ctx: snap.ctx, ...(snap.init ? { init: snap.init } : {}), ...(snap.origin !== undefined ? { origin: snap.origin } : {}) } : {}
      send({
        t: 'welcome', site, key: r.keys.get(site), digest: true, ...(this.opts.parts === false ? {} : { parts: MAX_PARTS }), seq: r.published, from, reset,
        log: reset ? [] : r.log.filter((b) => b.seq > from && b.seq <= r.published),
        peers: [...r.peers.values()].map((p) => p.info),
        ...joined,
      })
      r.peers.set(site, {
        info, send, rev,
        outdated: () => {
          send({ t: 'error', message: MOVED })
          this.forget(r, site)
          broadcast({ t: 'leave', site })
          room = undefined
        },
      })
      broadcast({ t: 'join', peer: info }, site)
      // The room moves to the revision of the newest client: the copies that speak an older one stop here, before an
      // operation they cannot apply reaches them (they load the editor again, and join with the newer one).
      if (rev > r.rev) {
        r.rev = rev
        for (const p of [...r.peers.values()]) if (p.rev < rev) p.outdated()
        // (the fingerprints the older copies reported are of their revision: nothing to hold a newer copy's against)
        r.digests.clear()
      }
    }
    /** puts a part of batch `id` with those before it: the operations, once all of them are here */
    const gather = (id: string, { at, of, s }: OpsPart): unknown[] | undefined => {
      if (at === 0) [coming, lost] = [{ id, of, got: [], size: 0 }, undefined]
      else if (id === lost) return
      clearTimeout(late)
      const c = coming
      coming = null
      if (c?.id === id && c.of === of && c.got.length === at && (c.size += s.length) <= MAX_PARTS) {
        c.got.push(s)
        if (c.got.length < of) {
          coming = c
          late = setTimeout(() => {
            ;[coming, lost] = [null, id]
            send({ t: 'error', message: PARTS_LOST })
          }, PART_WAIT)
          // (on a server: a process that is to end does not wait for it)
          ;(late as { unref?(): void }).unref?.()
          return
        }
        try {
          const ops = decode(c.got.join(''))
          if (Array.isArray(ops)) return ops
        } catch {
          // (not JSON)
        }
      }
      send({ t: 'error', message: MALFORMED })
    }
    const receive = (raw: ClientMsg) => {
      if (closed) return
      // (from the network: whatever was sent)
      const msg = checkClientMsg(raw)
      if (!msg) return send({ t: 'error', message: MALFORMED })
      if (queued) return void queued.push(msg)
      if (msg.t === 'hello') {
        if (room) return
        queued = []
        const enter = (r: RoomState) => {
          const rest = queued!
          queued = null
          if (closed) return
          join(r, msg)
          rest.forEach(receive)
        }
        const failed = (e: unknown) => {
          queued = null
          send({ t: 'error', message: `Room failed to load: ${(e as Error).message}` })
        }
        const open = (): void =>
          void this.room(msg.room).then((r) => {
            const reading = closed ? undefined : this.earlier(r, msg)
            if (!reading) return enter(r)
            // (reset or unloaded while the snapshot was read: join the room there is now)
            reading.then(() => (this.rooms.get(r.id) === r ? enter(r) : open()), failed)
          }, failed)
        open()
        return
      }
      if (!room) return send({ t: 'error', message: 'Not joined' })
      if (msg.t === 'ops') {
        // (a batch cut in two since its page sent it whole: that one is here, and tells its sender)
        const { root } = pieceOf(msg.id)
        const had = room.ids.has(msg.id) ? msg.id : room.ids.has(root) ? root : undefined
        if (had !== undefined) {
          // (its sender has seen it and did not know it for its own: left without a word, it would wait for ever)
          if (room.log.some((b) => b.id === had && b.seq <= msg.base)) send({ t: 'error', message: ALREADY })
          return
        }
        // a room that was reset is gone: what is sent to it would be numbered after the old history and stored with the new
        if (this.rooms.get(room.id) !== room) return send({ t: 'error', message: 'Room was reset' })
        if (conn.readOnly) return send({ t: 'error', message: 'This connection cannot edit the document' })
        // too old for the others to merge: only the sender stops (sequenced, it would stop everyone, for good)
        if (msg.base < room.start || msg.base < room.floor || room.seq - msg.base > (this.opts.maxBehind ?? 4000)) {
          return send({ t: 'error', message: TOO_OLD })
        }
        // (all that is asked of a batch above is asked of its first part: nothing is kept of one that would be refused)
        const whole = Array.isArray(msg.ops)
        if (!whole && this.opts.parts === false) return send({ t: 'error', message: MALFORMED })
        const ops = whole ? (msg.ops as unknown[]) : gather(msg.id, msg.ops as OpsPart)
        if (!ops) return
        const p = room.peers.get(site)
        const b: Batch = {
          seq: ++room.seq, site, base: Math.min(msg.base, room.seq - 1), id: msg.id, ops,
          time: Date.now(), user: p?.info.id ?? p?.info.name,
          ...(rev ? { rev } : {}),
        }
        room.log.push(b)
        room.ids.add(b.id)
        this.store(room, b)
      } else if (msg.t === 'digest') {
        // (of a state the room sent: a later one, or one dropped, is nothing to compare)
        if (msg.seq <= room.published && msg.seq >= room.start) this.compare(room, site, msg.seq, msg.d, msg.failed)
      } else if (msg.t === 'presence') {
        const p = room.peers.get(site)
        if (p) p.info.presence = msg.data
        broadcast({ t: 'presence', site, data: msg.data }, site)
      }
    }
    return {
      receive,
      close: () => {
        closed = true
        clearTimeout(late)
        coming = null
        if (!room || !room.peers.has(site)) return
        this.forget(room, site)
        broadcast({ t: 'leave', site })
        if (!room.peers.size) this.opts.onIdle?.(room.id)
      },
    }
  }
}

function createRoom(id: string, loaded: Loaded): RoomState {
  const rl: RoomLog = Array.isArray(loaded) ? { log: loaded } : loaded ?? { log: [] }
  const snap = rl.snapshot
  let log = [...rl.log].sort((a, b) => a.seq - b.seq)
  // keep the consecutive run that reaches the end
  for (let i = log.length - 1; i > 0; i--) {
    if (log[i - 1].seq !== log[i].seq - 1) {
      log = log.slice(i)
      break
    }
  }
  let seq = log.length ? log[log.length - 1].seq : 0
  let start = log.length ? log[0].seq - 1 : 0
  if (snap && (snap.seq > seq || snap.seq < start)) {
    // batches after the snapshot were lost (or don't connect to it): continue from the snapshot
    seq = start = snap.seq
    log = []
  }
  // (what the room holds was made by clients of these revisions: one of a lower revision cannot join)
  let rev = snap?.rev ?? 0
  for (const b of rl.log) rev = Math.max(rev, b.rev ?? 0)
  let nextSite = Math.max(1, snap?.sites ?? 1)
  for (const b of log) nextSite = Math.max(nextSite, b.site + 1)
  for (const e of snap?.ctx ?? []) nextSite = Math.max(nextSite, e.site + 1)
  return {
    id, seq, log, start, nextSite, rev,
    // (what is loaded was stored)
    published: seq,
    unstored: [],
    ids: new Set(log.map((b) => b.id)),
    peers: new Map(),
    keys: new Map(),
    snaps: new Map(snap ? [[snap.seq, snap]] : []),
    // (a host's own may be a method, and may throw before it gives a promise)
    snapshotAt: rl.snapshotAt && (async (at, keep) => rl.snapshotAt!(at, keep)),
    floor: snap ? mergeFloor(snap) : 0,
    digests: new Map(),
    failed: new Map(),
    out: new Set(),
  }
}

/** the oldest base a client that joined from the snapshot can merge a batch from */
function mergeFloor({ seq, ctx }: Snapshot): number {
  if (!seq) return 0
  // (a context that does not reach the snapshot is not one to merge with)
  return ctx.length && ctx[ctx.length - 1].seq === seq ? ctx[0].seq - 1 : seq
}

/**
 * Whether the room's history holds the batch `last` at `have`. A client that does not say (an older one) is believed;
 * so is one whose batch the room dropped and whose snapshot does not record ids (stored before they were kept).
 */
function holds(r: RoomState, have: number, last: string | undefined): boolean {
  if (last === undefined || have === 0) return true
  if (have > r.start) {
    const b = r.log[have - r.start - 1]
    return b?.seq === have && b.id === last
  }
  const e = r.snaps.get(have)?.ctx.at(-1)
  return !e || e.seq !== have || e.id === undefined || e.id === last
}

function randomKey(): string {
  const b = crypto.getRandomValues(new Uint8Array(12))
  return Array.from(b, (x) => x.toString(16).padStart(2, '0')).join('')
}
