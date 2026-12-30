/**
 * A room's changes that the room does not have yet, kept on the device: typed while the connection was down, they went
 * with the page. Each live session has one record: its operations not sequenced yet, as they are after batch `rev`.
 * The next page of the same person in the same room takes a dead page's record up (see `CollabSession`): the
 * operations are moved past what was sequenced since, applied, and sent as any others.
 *
 * A record belongs to a dead page when nobody holds its lock. Its operations are one row each, so that a key typed
 * with thousands of others waiting writes one row, not all of them.
 */
import { pieceId, pieceOf, type Entry } from './protocol'

/** why a record could not be put back into the document (it is set aside, and tried again only when the user asks) */
export type UnsentReason =
  /** made with another revision of the operations (`OPS_REV`) */
  | 'version'
  /** made longer ago than the room's history reaches back */
  | 'old'
  /** the room holds another history: it was reset, or lost batches */
  | 'reset'
  /** the file is opened as another kind of document now */
  | 'kind'
  /** the server refused it, could not be given it three times, or it could not be applied */
  | 'failed'
  /** too large to reach the server */
  | 'large'

export interface UnsentHead {
  id: string
  room: string
  /** whose: the user's id, else the name (see `userKey`) */
  user: string
  /** `OPS_REV` of the operations */
  ops: number
  kind: string
  /** the last batch the operations come after, and its id when known */
  rev: number
  last?: string
  /** at `rev` 0, which no batch id vouches for: the fingerprint of the file opened */
  file?: string
  /** when the first of them was made (ms since epoch) */
  time: number
  /**
   * The batches the operations go out in, in order: the next `n` of them each, under `id`. The first may have been sent,
   * and so may all of them by the time the record is read, if it was not written again: the ids say which, also where
   * one was cut since (see `pieceOf`). `at`: which operations of the batch they are, where they are not the first `n`.
   */
  batches: { id: string; n: number; at?: number[] }[]
  /** how often it was taken up and the page did not come through (a page that dies of it must not die of it for ever) */
  tries: number
  /** how often its changes stopped a session, the server not having refused them for what they are */
  denied?: number
  refused?: UnsentReason
  /** refused, and the person has asked for another try: listed as before, and taken up like the others */
  again?: boolean
  /** how often the connection closed on it, a large batch */
  drops?: number
  /** refused when the room's history no longer said which of its batches arrived */
  maybe?: boolean
  /** the rows of the operations: `count` of them from number `first` */
  first: number
  count: number
}

export interface UnsentItem {
  op: unknown
  /** it waits for the hub's order: not in the document yet */
  wait?: true
}

export interface UnsentRecord {
  head: UnsentHead
  items: UnsentItem[]
}

/** where records are kept; `indexedUnsent()` in a browser */
export interface UnsentStore {
  list(room: string, user: string): Promise<UnsentHead[]>
  read(id: string): Promise<UnsentRecord | undefined>
  /**
   * In one transaction: the head, its rows below `head.first` (`clear`: all its rows) taken out, the rows `put` written,
   * and the record `remove` taken out (its operations are this one's now).
   */
  write(head: UnsentHead, rows?: { clear?: boolean; put?: [n: number, item: UnsentItem][] }, remove?: string): Promise<void>
  remove(id: string): Promise<void>
  /** holds the record's lock until the answer is called (it says when it is free); undefined: a live page holds it */
  lock(id: string): Promise<(() => unknown) | undefined>
}

/** as many times a record is taken up without an answer before it is set aside */
export const UNSENT_TRIES = 3

export const userKey = (u: { id?: string; name: string }) => (u.id ? `id:${u.id}` : `name:${u.name}`)

// ---------------------------------------------------------------- one session's record

/** the store may hang (a browser's IndexedDB can): nothing waits for it longer than this */
const PATIENCE = 3000

class NoAnswer extends Error {
  constructor() {
    super('The store of unsent changes does not answer')
  }
}

export function patient<T>(p: Promise<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    const t = setTimeout(() => reject(new NoAnswer()), PATIENCE)
    p.then(
      (v) => (clearTimeout(t), resolve(v)),
      (e) => (clearTimeout(t), reject(e)),
    )
  })
}

export interface UnsentState {
  head: Omit<UnsentHead, 'id' | 'first' | 'count'>
  items: UnsentItem[]
}

const same = (a: UnsentState | undefined, b: UnsentState | undefined) => {
  if (!a || !b) return a === b
  const [x, y] = [a.head, b.head]
  return (
    x.rev === y.rev && x.user === y.user && x.denied === y.denied && x.drops === y.drops && x.refused === y.refused &&
    x.batches.length === y.batches.length && x.batches.every((b, i) => b.id === y.batches[i].id && b.n === y.batches[i].n) &&
    a.items.length === b.items.length && a.items.every((it, i) => it.op === b.items[i].op)
  )
}

/** writes a session's record, one write at a time, the state last asked for */
export class Keeper {
  readonly id = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`
  /** the operations of the rows written, in order: the first is row `first` */
  private rows: unknown[] = []
  private first = 0
  /** the `rev` of the rows written (-1: they are to be written again, all of them) */
  private rev = -1
  /** a write of the record went through: from then on, a record that is missing was taken */
  private stored = false
  /** a write was tried */
  private tried = false
  private want: UnsentState | undefined
  private queued = false
  private chain: Promise<boolean> = Promise.resolve(true)
  private changes = 0
  private saved = 0
  private locked?: Promise<(() => unknown) | undefined>
  /** the record the next write takes over (see `take`) */
  private from?: string
  /**
   * The store is given up: it does not answer, or a `take` failed (whether it did is not known, so nothing more is
   * written over what it may have written).
   */
  private off = false
  /** the last access failed: what is pending is not in the store */
  failed = false
  /** told when `current` may have changed */
  onChange?: () => void

  constructor(readonly store: UnsentStore) {}

  /** whether all that was asked for is written */
  get current(): boolean {
    return !this.failed && this.saved === this.changes
  }

  /** something was made that is not written yet (nor asked for) */
  touch() {
    this.changes++
    this.onChange?.()
  }

  /** keeps `state` (undefined: nothing to keep); false once that (or what was asked for since) could not be written */
  keep(state: UnsentState | undefined): Promise<boolean> {
    if (this.off) return Promise.resolve(false)
    if (same(state, this.want) && this.saved === this.changes && !this.failed) return this.chain
    this.want = state
    this.changes++
    this.onChange?.()
    if (!this.queued) {
      this.queued = true
      this.chain = this.chain.then(() => this.write())
    }
    return this.chain
  }

  private async write(): Promise<boolean> {
    this.queued = false
    if (this.off) return false
    const state = this.want
    const changes = this.changes
    const remove = this.from
    this.from = undefined
    try {
      if (!state || !state.items.length) {
        if (remove !== undefined) await patient(this.store.remove(remove))
        if (this.stored) await patient(this.store.remove(this.id))
        this.stored = false
        this.rows = []
        this.rev = -1
      } else {
        this.locked ??= patient(this.store.lock(this.id))
        // (a record no lock says is alive would be taken up by another page while this one still holds its changes)
        if (!(await this.locked)) {
          this.locked = undefined
          throw new Error('The record of unsent changes is held by another page')
        }
        const { head, items } = state
        const at = this.rows.indexOf(items[0].op)
        const had = this.rows.length - at
        // only the front gone and more at the end (typing, a batch acknowledged): the rest stays as written
        const grown = head.rev === this.rev && at >= 0 && had <= items.length && this.rows.slice(at).every((op, i) => op === items[i].op)
        const first = grown ? this.first + at : 0
        const from = grown ? had : 0
        this.tried = true
        await patient(this.store.write({ ...head, id: this.id, first, count: items.length }, { clear: !grown, put: items.slice(from).map((it, i) => [first + from + i, it]) }, remove))
        this.stored = true
        this.first = first
        this.rows = items.map((it) => it.op)
        this.rev = head.rev
      }
      this.saved = changes
      this.failed = false
    } catch (e) {
      console.warn('[office-engine collab] unsent changes are not kept', e)
      this.failed = true
      // (what the store holds is not known now: written whole the next time)
      this.rev = -1
      this.rows = []
      // (a lock that could not be asked for is asked for again; one that does not answer is not waited for)
      if (!(e instanceof NoAnswer)) void this.locked?.catch(() => (this.locked = undefined))
      if (remove !== undefined) this.off = true
      else if (e instanceof NoAnswer) {
        this.off = true
        // (should it come through after all, what it wrote is older than what is sent: taken out behind it)
        if (this.tried) void this.store.remove(this.id).catch(() => {})
      }
    }
    this.onChange?.()
    return !this.failed
  }

  /** writes `state` as this record and takes out the record `from`, in one transaction */
  take(state: UnsentState, from: string): Promise<boolean> {
    this.from = from
    return this.keep(state)
  }

  /** takes the record out: the next session on the document keeps nothing */
  drop(): Promise<void> {
    const dropped = this.chain.then(async (ok) => {
      // (it may hold what a failed `take` moved there)
      if (this.off) return ok
      try {
        if (this.stored) await patient(this.store.remove(this.id))
        this.stored = false
        this.rows = []
        this.rev = -1
      } catch (e) {
        console.warn('[office-engine collab] unsent changes are not kept', e)
      }
      return ok
    })
    this.chain = dropped
    return dropped.then(() => {})
  }

  /** whether all that was asked for is in the store, once what is being written is */
  async holds(): Promise<boolean> {
    await this.chain
    return this.stored && this.current
  }

  /** the session is over: the record, when one is left, is for the next page to take up */
  close() {
    this.chain = this.chain.then(async (ok) => {
      const release = await this.locked?.catch(() => undefined)
      this.locked = undefined
      await release?.()
      return ok
    })
  }

  /** the next session on the same document goes on with the record; false: another page took it meanwhile */
  async resume(pending: boolean): Promise<boolean> {
    await this.chain
    // (a store that is given up says nothing of it: the session goes on without)
    if (this.off || !this.stored) return true
    try {
      this.locked = patient(this.store.lock(this.id))
      if (!(await this.locked)) return false
      return !pending || !!(await patient(this.store.read(this.id)))
    } catch (e) {
      console.warn('[office-engine collab] unsent changes are not kept', e)
      this.failed = true
      return true
    }
  }
}

// ---------------------------------------------------------------- taking a record up

/** what of the session a record is held against */
export interface Against {
  ops: number
  kind: string
  /** the last batch applied, its id when known, and the fingerprint of the file at batch 0 */
  rev: number
  last?: string
  file?: string
  /** the last batches applied, consecutive, the last at `rev` */
  log: Entry[]
}

/** why `head` cannot be put back into the document of the session, if it cannot */
export function refusal(head: UnsentHead, at: Against): UnsentReason | undefined {
  if (head.ops !== at.ops) return 'version'
  if (head.kind !== at.kind) return 'kind'
  if (head.rev > at.rev) return 'reset'
  // (no batch at 0: the file says whether the room is the one the changes were made in, or their batch among its own)
  if (head.rev === 0 && head.file !== at.file && !at.log.some((e) => strike([...head.batches], e.id).n)) return 'reset'
  const from = at.log[0]?.seq ?? Infinity
  if (head.rev < at.rev && from > head.rev + 1) return 'old'
  const id = at.log[head.rev - from]?.id ?? (head.rev === at.rev ? at.last : undefined)
  if (head.last !== undefined && id !== undefined && id !== head.last) return 'reset'
  return head.tries >= UNSENT_TRIES ? 'failed' : undefined
}

/** which operations of the batch it was cut from, if it was, those of a batch of a record are */
export function placesOf({ id, n, at }: UnsentHead['batches'][number]): number[] {
  return at ?? Array.from({ length: n }, (_, i) => pieceOf(id).from + i)
}

/** takes out of `batches` the operations that went under `id`, `n` of them from number `at`; what is left of a batch has the id its page gave it */
function strike(batches: UnsentHead['batches'], id: string | undefined): { at: number; n: number } {
  const out = { at: 0, n: 0 }
  if (id === undefined) return out
  const sent = pieceOf(id)
  let before = 0
  for (const b of batches.splice(0)) {
    const own = pieceOf(b.id)
    const places = own.root === sent.root ? placesOf(b) : []
    const left = places.filter((p) => p < sent.from || p >= sent.to)
    if (left.length === places.length) batches.push(b)
    else {
      if (!out.n) out.at = before + places.findIndex((p) => !left.includes(p))
      out.n += places.length - left.length
      if (left.length) batches.push({ id: left[0] < sent.from ? b.id : pieceId({ ...own, from: sent.to }), n: left.length, at: left })
    }
    before += b.n
  }
  return out
}

/** of the record's first operations, those among `log`: how many, and the batches left */
export function arrived(head: UnsentHead, log: Entry[]): { n: number; rest: UnsentHead['batches'] } {
  const rest = [...head.batches]
  let n = 0
  for (const e of log) n += strike(rest, e.id).n
  return { n, rest }
}

export interface Moved<Op> {
  /** the operations whose batches are not among those sequenced, and the batches they go out in */
  items: { op: Op | null; wait?: true }[]
  batches: UnsentHead['batches']
}

/**
 * The record's operations after the batches of `log` (all that were sequenced since `head.rev`, and some before): what
 * `CollabSession` does as batches arrive, without the document. A batch of the record, or a part of one, is among them
 * when it arrived: its operations are the room's then, and those made after one of them that waited for the hub are
 * moved past it. (Also where a batch before it is not there: sent once more, the hub would not take it, nor say so.)
 * Undefined: a batch does not say which it is, and whether that one arrived cannot be told.
 */
export function moveUp<Op>(
  record: UnsentRecord,
  log: Entry<Op>[],
  over: (ops: (Op | null)[], prior: Op[]) => (Op | null)[],
  transform: (op: Op, prior: Op) => Op | null,
  nothing: (op: Op) => Op | null,
): Moved<Op> | undefined {
  const items = record.items.map((it) => ({ ...(it as { op: Op | null; wait?: true }) }))
  const batches = [...record.head.batches]
  for (const e of log) {
    const since = e.seq > record.head.rev
    if (since && batches.length && e.id === undefined) return undefined
    const { at, n } = strike(batches, e.id)
    const waited = items.splice(at, n).filter((it) => it.wait && it.op)
    for (const w of waited) for (const it of items.slice(at)) if (it.op && w.op) it.op = transform(it.op, w.op)
    if (!since) continue
    const others = n ? items.slice(0, at) : items
    if (!others.length) continue
    const next = over(
      others.map((it) => it.op),
      e.ops,
    )
    others.forEach((it, i) => (it.op = next[i] ?? (it.op && nothing(it.op))))
  }
  return { items, batches }
}

// ---------------------------------------------------------------- the text a record holds

type Obj = Record<string, unknown>
const obj = (x: unknown): x is Obj => !!x && typeof x === 'object' && !Array.isArray(x)

/** the text of a list of runs, paragraphs or blocks, a line per paragraph */
function lines(x: unknown): string[] {
  if (!Array.isArray(x)) return []
  if (x.some((r) => obj(r) && r.t === 'text')) return [x.map((r) => (obj(r) && typeof r.text === 'string' ? r.text : '')).join('')]
  return x.flatMap((b) => {
    if (!obj(b)) return []
    if (Array.isArray(b.runs)) return lines(b.runs)
    if (Array.isArray(b.rows)) return b.rows.flatMap((r) => (obj(r) && Array.isArray(r.cells) ? r.cells.flatMap((c) => (obj(c) ? lines(c.blocks) : [])) : []))
    return []
  })
}

const XML_ENTITIES: Record<string, string> = { '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'", '&amp;': '&' }
const xmlText = (xml: string) => [...xml.matchAll(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)].map((m) => m[1].replace(/&(lt|gt|quot|apos|amp);/g, (e) => XML_ENTITIES[e])).join('')

/** the text the operations hold, for a person to copy: what was typed, a paragraph, cell or shape on a line */
export function unsentText(items: UnsentItem[]): string {
  const out: string[] = []
  // (a later value of one place takes the earlier's: a cell typed in twice, a shape's text written at every pause)
  const places = new Map<string, number>()
  const at = (place: string | undefined, text: string) => {
    if (!text) return
    const i = place === undefined ? undefined : places.get(place)
    if (i !== undefined) out[i] = text
    else {
      if (place !== undefined) places.set(place, out.length)
      out.push(text)
    }
  }
  // (keys typed one after the other are an operation each: put together as they were typed)
  let run: { pid: unknown; at: number; text: string; line: number } | undefined
  for (const { op } of items) {
    if (!obj(op)) continue
    if (op.t === 'text' && 'pid' in op) {
      const ins = lines(op.ins).join('')
      const x = Number(op.at)
      const del = Number(op.del)
      if (run && run.pid === op.pid && x >= run.at && x <= run.at + run.text.length) {
        run.text = run.text.slice(0, x - run.at) + ins + run.text.slice(x - run.at + del)
        out[run.line] = run.text
      } else if (run && run.pid === op.pid && !ins && x + del === run.at) run.at = x
      else if (ins) run = { pid: op.pid, at: x, text: ins, line: out.push(ins) - 1 }
      continue
    }
    run = undefined
    if (op.t === 'paras' || op.t === 'blocks') for (const line of lines(op.next)) at(undefined, line)
    else if (op.t === 'comment') at(`c${op.cid}`, obj(op.c) ? String(op.c.text ?? '') : '')
    else if (op.t === 'set' && Array.isArray(op.cells)) for (const c of op.cells) at(obj(c) ? `${op.sheet}!${c.r},${c.c}` : undefined, obj(c) ? String(c.input ?? '') : '')
    else if (op.t === 'replace') at(undefined, String(op.by ?? ''))
    else if (op.t === 'text' && Array.isArray(op.xml)) at(`s${op.slide}/${op.sid}/${String(op.cell)}`, op.xml.map((x) => xmlText(String(x))).join('\n'))
    else if (op.t === 'shapes' && Array.isArray(op.ops)) for (const o of op.ops) at(undefined, obj(o) && typeof o.text === 'string' ? o.text : '')
    else if (op.t === 'book' && obj(op.op)) at(undefined, typeof op.op.name === 'string' ? op.op.name : '')
    else if (op.t === 'link') at(undefined, String(op.url ?? ''))
    else if (op.t === 'sheet' && obj(op.op) && Array.isArray(op.op.cells))
      for (const row of op.op.cells) at(undefined, Array.isArray(row) ? row.map((c) => (obj(c) ? String(c.f ?? c.v ?? '') : '')).join('\t').trim() : '')
  }
  return out.join('\n')
}

// ---------------------------------------------------------------- IndexedDB

const DB = 'office-engine-unsent'
/** the page's one connection to it */
let db: Promise<IDBDatabase> | undefined

const done = <T>(r: IDBRequest<T>) =>
  new Promise<T>((resolve, reject) => {
    r.onsuccess = () => resolve(r.result)
    r.onerror = () => reject(r.error)
  })

const committed = (t: IDBTransaction) =>
  new Promise<void>((resolve, reject) => {
    t.oncomplete = () => resolve()
    t.onabort = () => reject(t.error)
    t.onerror = () => reject(t.error)
  })

/** every row of a record (a number sorts before an array) */
const allRows = (id: string) => IDBKeyRange.bound([id], [id, []])

/**
 * The records of this origin in IndexedDB, their locks by the Web Locks of the browser. Undefined where there is one of
 * the two missing (an insecure page, a server): nothing is kept there. One that is there and refuses (private mode, a
 * full disk) fails its calls, and nothing is kept either.
 */
export function indexedUnsent(): UnsentStore | undefined {
  const locks = typeof navigator === 'undefined' ? undefined : navigator.locks
  if (typeof indexedDB === 'undefined' || !locks) return undefined
  const open = () =>
    (db ??= new Promise<IDBDatabase>((resolve, reject) => {
      const r = indexedDB.open(DB, 1)
      r.onupgradeneeded = () => {
        r.result.createObjectStore('heads', { keyPath: 'id' }).createIndex('owner', ['room', 'user'])
        r.result.createObjectStore('rows')
      }
      r.onsuccess = () => {
        r.result.onversionchange = () => r.result.close()
        r.result.onclose = () => (db = undefined)
        resolve(r.result)
      }
      r.onerror = () => reject(r.error)
    }).catch((e) => {
      db = undefined
      throw e
    }))
  const begin = async (mode: IDBTransactionMode) => {
    const t = (await open()).transaction(['heads', 'rows'], mode)
    return { t, heads: t.objectStore('heads'), rows: t.objectStore('rows') }
  }
  return {
    async list(room, user) {
      const { heads } = await begin('readonly')
      return done(heads.index('owner').getAll([room, user]) as IDBRequest<UnsentHead[]>)
    },
    async read(id) {
      const { heads, rows } = await begin('readonly')
      const [head, items] = await Promise.all([done(heads.get(id) as IDBRequest<UnsentHead | undefined>), done(rows.getAll(allRows(id)) as IDBRequest<UnsentItem[]>)])
      return head && items.length === head.count ? { head, items } : undefined
    },
    async write(head, change, remove) {
      const { t, heads, rows } = await begin('readwrite')
      const end = committed(t)
      try {
        if (change?.clear) rows.delete(allRows(head.id))
        else if (head.first > 0) rows.delete(IDBKeyRange.bound([head.id, 0], [head.id, head.first], false, true))
        for (const [n, item] of change?.put ?? []) rows.put(item, [head.id, n])
        heads.put(head)
        if (remove !== undefined) {
          heads.delete(remove)
          rows.delete(allRows(remove))
        }
      } catch (e) {
        // (a value that cannot be stored: nothing of the transaction is)
        end.catch(() => {})
        t.abort()
        throw e
      }
      await end
    },
    async remove(id) {
      const { t, heads, rows } = await begin('readwrite')
      heads.delete(id)
      rows.delete(allRows(id))
      await committed(t)
    },
    lock(id) {
      return new Promise((resolve, reject) => {
        const freed: Promise<unknown> = locks.request(`${DB}.${id}`, { ifAvailable: true }, (lock) => {
          if (!lock) return resolve(undefined)
          return new Promise<void>((release) => resolve(() => (release(), freed)))
        })
        freed.catch(reject)
      })
    },
  }
}
