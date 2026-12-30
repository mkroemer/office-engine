import { describe, expect, jest, test } from 'bun:test'
import { CollabHub } from '../src/collab/hub'
import { CollabSession, type Adapter } from '../src/collab/session'
import { MemoryTransport, WebSocketTransport, type Transport } from '../src/collab/transport'
import { ALREADY, MALFORMED, MAX_PARTS, OPS_REV, PART, PART_WAIT, PARTS_LOST, PEER_COLORS, type Batch, type ClientMsg, type HubMsg } from '../src/collab/protocol'
import { decode, encode } from '../src/collab/codec'

type TOp = { t: 'ins'; at: number; s: string } | { t: 'del'; at: number; n: number } | { t: 'set'; k: string; v: number } | { t: 'clear' }

/** toy document: a string + registers; `clear` is pessimistic */
class TextAdapter implements Adapter<TOp> {
  text = ''
  regs: Record<string, number> = {}
  transform(op: TOp, p: TOp): TOp | null {
    // (text typed at the same moment as a clear is kept, at the start of what is left: a toy rule, but one that keeps
    // what a user typed while their own clear was on its way to the hub)
    if (p.t === 'clear') return op.t === 'set' ? op : op.t === 'ins' ? { ...op, at: 0 } : null
    if (op.t === 'set' || op.t === 'clear') return op
    if (p.t === 'ins') {
      if (op.t === 'ins') return op.at >= p.at ? { ...op, at: op.at + p.s.length } : op
      if (op.at >= p.at) return { ...op, at: op.at + p.s.length }
      if (op.at + op.n <= p.at) return op
      return { ...op, n: op.n + p.s.length }
    }
    if (p.t === 'del') {
      const pe = p.at + p.n
      if (op.t === 'ins') return op.at <= p.at ? op : op.at >= pe ? { ...op, at: op.at - p.n } : { ...op, at: p.at }
      const s = op.at
      const e = op.at + op.n
      const ns = s <= p.at ? s : s >= pe ? s - p.n : p.at
      const ne = e <= p.at ? e : e >= pe ? e - p.n : p.at
      return ne > ns ? { ...op, at: ns, n: ne - ns } : null
    }
    return op
  }
  apply(op: TOp) {
    const undo = { text: this.text, regs: { ...this.regs } }
    if (op.t === 'ins') this.text = this.text.slice(0, op.at) + op.s + this.text.slice(op.at)
    else if (op.t === 'del') this.text = this.text.slice(0, op.at) + this.text.slice(op.at + op.n)
    else if (op.t === 'set') this.regs[op.k] = op.v
    else this.text = ''
    return { undo, result: this.text.length }
  }
  revert(u: unknown) {
    const s = u as { text: string; regs: Record<string, number> }
    this.text = s.text
    this.regs = s.regs
  }
  pessimistic(op: TOp): boolean {
    return op.t === 'clear'
  }
}

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) % 4294967296
    return seed / 4294967296
  }
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function settle(sessions: CollabSession<TOp>[]) {
  for (let i = 0; i < 200; i++) {
    await sleep(15)
    await Promise.all(sessions.map((s) => s.idle()))
    if (sessions.every((s) => s.pending === 0 && s.status === 'live') && new Set(sessions.map((s) => s.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

describe('collab', () => {
  test('codec keeps binary payloads', () => {
    const v = decode<{ a: Uint8Array; b: string }>(encode({ a: new Uint8Array([0, 255, 7]), b: 'x' }))
    expect([...v.a]).toEqual([0, 255, 7])
    expect(v.b).toBe('x')
  })

  for (const seed of [1, 2, 3, 4, 5]) {
    test(`random concurrent edits converge (seed ${seed})`, async () => {
      // (the edits and the latencies from a stream each: a latency drawn when a message happens to be sent does not
      // change the edits that follow, so a seed is always the same script)
      const rand = rng(seed)
      const delay = rng(seed + 1000)
      const hub = new CollabHub()
      const clients = [0, 1, 2].map((i) => {
        const adapter = new TextAdapter()
        const transport = new MemoryTransport(hub, () => Math.floor(delay() * 8))
        const session = new CollabSession<TOp>(transport, adapter, { room: 'r', user: { name: `u${i}` } })
        return { adapter, transport, session }
      })
      await settle(clients.map((c) => c.session))
      for (let step = 0; step < 300; step++) {
        const c = clients[Math.floor(rand() * clients.length)]
        const len = c.adapter.text.length
        const x = rand()
        let op: TOp
        if (x < 0.5 || len === 0) op = { t: 'ins', at: Math.floor(rand() * (len + 1)), s: String.fromCharCode(97 + Math.floor(rand() * 26)) }
        else if (x < 0.8) {
          const at = Math.floor(rand() * len)
          op = { t: 'del', at, n: 1 + Math.floor(rand() * Math.min(3, len - at)) }
        } else if (x < 0.98) op = { t: 'set', k: 'k' + Math.floor(rand() * 3), v: step }
        else op = { t: 'clear' }
        void c.session.submit(op)
        if (rand() < 0.02) {
          // connection drop + automatic reconnect
          c.transport.drop()
          setTimeout(() => c.transport.connect(), 5)
        }
        if (rand() < 0.3) await sleep(Math.floor(rand() * 4))
      }
      await settle(clients.map((c) => c.session))
      const texts = clients.map((c) => c.adapter.text)
      expect(new Set(texts).size).toBe(1)
      expect(clients[0].session.rev).toBeGreaterThan(10)
      expect(new Set(clients.map((c) => JSON.stringify(c.adapter.regs))).size).toBe(1)

      // a late joiner replays the log and reaches the same state
      const late = new TextAdapter()
      const ls = new CollabSession<TOp>(new MemoryTransport(hub), late, { room: 'r', user: { name: 'late' } })
      await settle([ls, ...clients.map((c) => c.session)])
      expect(late.text).toBe(texts[0])
      for (const c of clients) c.session.close()
      ls.close()
    })
  }

  test('two keys typed one after the other, and a key of another site between the two places: each where it was typed', async () => {
    const hub = new CollabHub()
    // Ann's ops reach the hub later than Bob's
    const mk = (name: string, latency: number) => {
      const adapter = new TextAdapter()
      return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, latency), adapter, { room: 'r', user: { name } }) }
    }
    const ann = mk('Ann', 20)
    const bob = mk('Bob', 0)
    await settle([ann.session, bob.session])
    void ann.session.submit({ t: 'ins', at: 0, s: 'abcdefgh' })
    await settle([ann.session, bob.session])
    // Ann: X after e, then Y after X; Bob, at the same time: Q after f (sequenced first)
    void bob.session.submit({ t: 'ins', at: 6, s: 'Q' })
    void ann.session.submit({ t: 'ins', at: 5, s: 'X' })
    void ann.session.submit({ t: 'ins', at: 6, s: 'Y' })
    await settle([ann.session, bob.session])
    // (Y went after f: abcdeXfYQgh)
    expect(ann.adapter.text).toBe('abcdeXYfQgh')
    expect(bob.adapter.text).toBe('abcdeXYfQgh')
    // a late joiner replays the same
    const late = mk('late', 0)
    await settle([late.session, ann.session, bob.session])
    expect(late.adapter.text).toBe('abcdeXYfQgh')
    for (const c of [ann, bob, late]) c.session.close()
  })

  test('an operation that cannot be prepared is skipped: the room goes on, late joiners included', async () => {
    /** `set bad` (once shared) and `clear` (pessimistic) can be neither prepared nor applied */
    class Flaky extends TextAdapter {
      private bad = (op: TOp) => (op.t === 'set' && op.k === 'bad') || op.t === 'clear'
      prepare(ops: TOp[]) {
        if (ops.some(this.bad)) throw new Error('cannot prepare')
      }
      override apply(op: TOp, kind = 'local') {
        if (this.bad(op) && (kind !== 'local' || op.t === 'clear')) throw new Error('cannot apply')
        return super.apply(op)
      }
    }
    const error = console.error
    console.error = () => {}
    try {
      const hub = new CollabHub()
      const open = (name: string) => {
        const adapter = new Flaky()
        return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, () => 1), adapter, { room: 'f', user: { name } }) }
      }
      const a = open('Ann')
      const b = open('Bob')
      await settle([a.session, b.session])
      // fails where it arrives as a remote operation…
      await a.session.submit({ t: 'set', k: 'bad', v: 1 })
      await a.session.submit({ t: 'ins', at: 0, s: 'one' })
      await settle([a.session, b.session])
      // …and for its author, once the hub has ordered it
      expect(await a.session.submit({ t: 'clear' })).toBeNull()
      await settle([a.session, b.session])
      await b.session.submit({ t: 'ins', at: 3, s: ' two' })
      await settle([a.session, b.session])
      const c = open('Cid')
      await settle([a.session, b.session, c.session])
      for (const x of [a, b, c]) expect(x.adapter.text).toBe('one two')
      expect(a.session.rev).toBe(4)
      for (const x of [a, b, c]) x.session.close()
    } finally {
      console.error = error
    }
  })

  test('a message that is not of the protocol is refused: the hub does not throw, the room goes on', async () => {
    const hub = new CollabHub()
    const got: HubMsg[] = []
    const raw = hub.connect((m) => got.push(m))
    const send = (m: unknown) => raw.receive(m as ClientMsg)
    // before joining, and a hello that names no user or no room
    for (const bad of [null, 'text', 42, [], {}, { t: 'nope' }, { t: 'hello' }, { t: 'hello', room: 'w' }, { t: 'hello', room: '', user: { name: 'x' } }, { t: 'hello', room: 'w', user: null }, { t: 'hello', room: 'w', user: { name: 'x' }, site: 'one' }]) {
      got.length = 0
      expect(() => send(bad)).not.toThrow()
      expect(got).toEqual([{ t: 'error', message: 'Malformed message' }])
    }
    send({ t: 'hello', room: 'w', user: { name: 42, color: 'url(https://example.com/x)' }, rev: OPS_REV })
    await sleep(5)
    const welcome = got.find((m) => m.t === 'welcome')
    expect(welcome).toBeDefined()
    // batches that are no batches reach nobody
    const adapter = new TextAdapter()
    const peer = new CollabSession<TOp>(new MemoryTransport(hub), adapter, { room: 'w', user: { name: 'Bob' } })
    await settle([peer])
    expect([...peer.peers.values()].map((p) => [p.name, PEER_COLORS.includes(p.color)])).toEqual([['', true]])
    for (const bad of [{ t: 'ops', id: 'a', base: 0, ops: 'not-a-list' }, { t: 'ops', id: 'b', base: 0 }, { t: 'ops', base: 0, ops: [] }, { t: 'ops', id: 'c', base: -1, ops: [] }, { t: 'ops', id: 'd', base: '0', ops: [] }]) send(bad)
    await sleep(5)
    expect(peer.rev).toBe(0)
    expect(peer.status).toBe('live')
    // and the room still works
    send({ t: 'ops', id: 'ok', base: 0, ops: [{ t: 'ins', at: 0, s: 'hi' }] })
    await settle([peer])
    expect(adapter.text).toBe('hi')
    expect(peer.status).toBe('live')
    peer.close()
    raw.close()
  })

  test('a batch without a list of ops (from a hub that does not check) is applied as an empty one', async () => {
    const adapter = new TextAdapter()
    const transport: Transport = { connect: () => transport.onStatus?.('open'), send: () => {}, close: () => {} }
    const session = new CollabSession<TOp>(transport, adapter, { room: 'w', user: { name: 'Ann' } })
    const deliver = (m: HubMsg) => transport.onMessage!(m)
    await sleep(5)
    deliver({ t: 'welcome', site: 1, seq: 0, from: 0, log: [], peers: [] })
    await sleep(5)
    deliver({ t: 'batch', b: { seq: 1, site: 2, base: 0, id: 'x', ops: 'not-a-list' as unknown as unknown[] } })
    deliver({ t: 'batch', b: { seq: 2, site: 2, base: 1, id: 'y', ops: [{ t: 'ins', at: 0, s: 'ok' }] } })
    await sleep(10)
    expect(session.status).toBe('live')
    expect(session.rev).toBe(2)
    expect(adapter.text).toBe('ok')
    session.close()
  })

  test('the caller of a pessimistic op goes on with the local ops made meanwhile back in place', async () => {
    const hub = new CollabHub()
    const open = (name: string) => {
      const adapter = new TextAdapter()
      return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, () => 5), adapter, { room: 'w', user: { name } }) }
    }
    const a = open('Ann')
    const b = open('Bob')
    await settle([a.session, b.session])
    await a.session.submit({ t: 'ins', at: 0, s: 'abc' })
    await settle([a.session, b.session])
    // `clear` waits for the hub; like an editor adding a style, then applying it once the style is there
    const cleared = a.session.submit({ t: 'clear' }).then(() => {
      // a local op built on the document as it is now (applied by the caller, as editors do)
      const op: TOp = { t: 'ins', at: a.adapter.text.length, s: '!' }
      a.session.push(op, a.adapter.apply(op).undo)
    })
    await a.session.idle()
    // typed while `clear` is on its way
    await a.session.submit({ t: 'ins', at: 0, s: 'X' })
    expect(a.adapter.text).toBe('Xabc')
    await cleared
    await settle([a.session, b.session])
    expect(a.adapter.text).toBe('X!')
    expect(b.adapter.text).toBe('X!')
    a.session.close()
    b.session.close()
  })

  test('local ops made while a pessimistic op waits for the hub are moved past it before they are sent', async () => {
    // a pessimistic insert at the start (like a row inserted above): text typed meanwhile was typed on the document
    // without it, and must land where it was typed — after it, not as many characters too early
    class Inserts extends TextAdapter {
      override pessimistic(op: TOp): boolean {
        return op.t === 'clear' || (op.t === 'ins' && op.s.startsWith('#'))
      }
    }
    const hub = new CollabHub()
    const open = (name: string, delay: number) => {
      const adapter = new Inserts()
      return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, () => delay), adapter, { room: 'p', user: { name } }) }
    }
    const a = open('Ann', 6)
    const b = open('Bob', 0)
    await settle([a.session, b.session])
    await a.session.submit({ t: 'ins', at: 0, s: 'abcdef' })
    await settle([a.session, b.session])
    // a batch on its way, then the insert behind it, then typing: the insert must not be sent with the typing after it
    void a.session.submit({ t: 'ins', at: 6, s: '.' })
    const inserted = a.session.submit({ t: 'ins', at: 0, s: '##' })
    await a.session.submit({ t: 'ins', at: 3, s: 'X' })
    expect(a.adapter.text).toBe('abcXdef.')
    await inserted
    await settle([a.session, b.session])
    expect(a.adapter.text).toBe('##abcXdef.')
    expect(b.adapter.text).toBe('##abcXdef.')
    a.session.close()
    b.session.close()
  })

  test('local ops made while a pessimistic op was being prepared are replayed after it', async () => {
    /** getting ready takes a while (a resource to fetch…): the user goes on typing */
    class Slow extends TextAdapter {
      meanwhile?: () => void
      async prepare() {
        await sleep(2)
        this.meanwhile?.()
        this.meanwhile = undefined
        await sleep(2)
      }
    }
    const hub = new CollabHub()
    const open = (name: string) => {
      const adapter = new Slow()
      return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, () => 2), adapter, { room: 's', user: { name } }) }
    }
    const a = open('Ann')
    const b = open('Bob')
    await settle([a.session, b.session])
    await a.session.submit({ t: 'ins', at: 0, s: 'abc' })
    await settle([a.session, b.session])
    a.adapter.meanwhile = () => {
      const op: TOp = { t: 'ins', at: 0, s: 'X' }
      a.session.push(op, a.adapter.apply(op).undo)
    }
    await a.session.submit({ t: 'clear' })
    await settle([a.session, b.session])
    expect(a.adapter.meanwhile).toBeUndefined()
    expect(a.adapter.text).toBe('X')
    expect(b.adapter.text).toBe('X')
    a.session.close()
    b.session.close()
  })

  test('an operation that fails to be prepared while another is being made is told once, not as a rejection nobody handled', async () => {
    /** the resource of `Bob`’s change cannot be had, and this is known while a change asked meanwhile is still being made */
    class Failing extends TextAdapter {
      fails = false
      asked?: () => void
      prepare() {
        if (!this.fails) return Promise.resolve()
        this.fails = false
        return new Promise<void>((_, no) => {
          this.asked?.()
          setTimeout(() => no(new Error('cannot fetch it')), 2)
        })
      }
    }
    const hub = new CollabHub()
    const a = new Failing()
    const b = new TextAdapter()
    const ann = new CollabSession<TOp>(new MemoryTransport(hub), a, { room: 'f', user: { name: 'Ann' } })
    const bob = new CollabSession<TOp>(new MemoryTransport(hub), b, { room: 'f', user: { name: 'Bob' } })
    await settle([ann, bob])
    const rejected: unknown[] = []
    const hear = (e: unknown) => rejected.push(e)
    process.on('unhandledRejection', hear)
    a.fails = true
    let mine: Promise<unknown> | undefined
    a.asked = () => {
      const apply = a.apply.bind(a)
      a.apply = ((op: TOp) => new Promise((r) => setTimeout(() => r(apply(op)), 20))) as never
      mine = ann.submit({ t: 'ins', at: 0, s: 'A' })
    }
    await bob.submit({ t: 'ins', at: 0, s: 'B' })
    await settle([ann, bob])
    await mine
    await settle([ann, bob])
    process.off('unhandledRejection', hear)
    expect(rejected).toEqual([])
    expect(a.text).toBe(b.text)
    expect([...a.text].sort().join('')).toBe('AB')
    ann.close()
    bob.close()
  })

  test('presence and peers', async () => {
    const hub = new CollabHub()
    const a = new CollabSession<TOp>(new MemoryTransport(hub), new TextAdapter(), { room: 'p', user: { name: 'Ann' } })
    const b = new CollabSession<TOp>(new MemoryTransport(hub), new TextAdapter(), { room: 'p', user: { name: 'Bob' } })
    await settle([a, b])
    a.setPresence({ at: 3 })
    await sleep(120)
    const ann = [...b.peers.values()].find((p) => p.name === 'Ann')
    expect(ann?.presence).toEqual({ at: 3 })
    expect(ann?.color).toBeTruthy()
    a.close()
    await sleep(20)
    expect([...b.peers.values()].some((p) => p.name === 'Ann')).toBe(false)
    b.close()
  })
})

describe('a session or a room that stops', () => {
  /** a transport the test speaks for the hub on */
  class Scripted implements Transport {
    onMessage?: (msg: HubMsg) => void
    onStatus?: (s: 'connecting' | 'open' | 'closed') => void
    sent: ClientMsg[] = []
    connect() {
      queueMicrotask(() => this.onStatus?.('open'))
    }
    send(m: ClientMsg) {
      this.sent.push(m)
    }
    close() {}
  }
  const start = async () => {
    const t = new Scripted()
    const s = new CollabSession<TOp>(t, new TextAdapter(), { room: 'r', user: { name: 'x' } })
    const seen: string[] = []
    s.on('status', (st) => seen.push(st))
    s.on('error', () => {})
    await sleep(1)
    return { t, s, seen }
  }
  const batch = (seq: number, base = seq - 1): HubMsg & { t: 'batch' } => ({ t: 'batch', b: { seq, site: 9, base, id: `b${seq}`, ops: [{ t: 'ins', at: 0, s: 'x' }], time: 0 } })

  test('a welcome whose batches cannot be applied leaves the session stopped: it is not live again', async () => {
    const { t, s, seen } = await start()
    // batch 3 without 1 and 2: some were missed
    t.onMessage!({ t: 'welcome', site: 1, seq: 3, from: 0, log: [batch(3).b], peers: [] })
    await s.idle()
    expect(s.status).toBe('error')
    expect(s.error).toContain('Missed operations')
    // (it went on to 'live': the document stayed editable, and what was typed was no longer the room's)
    expect(seen).not.toContain('live')
    expect(t.sent.filter((m) => m.t === 'ops')).toEqual([])
  })

  test('a call that waits for the hub is answered when the session stops or closes', async () => {
    const quiet = console.error
    console.error = () => {}
    try {
      const a = await start()
      a.t.onMessage!({ t: 'welcome', site: 1, seq: 0, from: 0, log: [], peers: [] })
      await a.s.idle()
      expect(a.s.status).toBe('live')
      // `clear` is applied once the hub has sequenced it
      const stopped = a.s.submit({ t: 'clear' }).then(() => 'answered', (e: Error) => e.message)
      await a.s.idle()
      a.t.onMessage!({ t: 'error', message: 'Room was reset' })
      expect(await stopped).toBe('Room was reset')

      const b = await start()
      b.t.onMessage!({ t: 'welcome', site: 1, seq: 0, from: 0, log: [], peers: [] })
      await b.s.idle()
      const closed = b.s.submit({ t: 'clear' }).then(() => 'answered', (e: Error) => e.message)
      await b.s.idle()
      b.s.close()
      expect(await closed).toBe('Collaboration closed')
      // and one made after that
      expect(await b.s.submit({ t: 'clear' }).then(() => 'answered', (e: Error) => e.message)).toBe('Collaboration closed')
    } finally {
      console.error = quiet
    }
  })

  const joined = async (hub: CollabHub, opts?: { readOnly?: boolean }) => {
    const got: HubMsg[] = []
    const conn = hub.connect((m) => got.push(m), opts)
    conn.receive({ t: 'hello', room: 'r', user: { name: 'x' } })
    await sleep(1)
    return { conn, got, last: () => got.at(-1) }
  }
  const ops = (id: string, base: number): ClientMsg => ({ t: 'ops', id, base, ops: [{ t: 'ins', at: 0, s: id }] })

  test('the hub refuses ops based further back than the others can merge: the sender stops, not the room', async () => {
    const stored: string[] = []
    const hub = new CollabHub({ maxBehind: 3, onBatch: (_room, b) => stored.push(b.id) })
    const a = await joined(hub)
    const b = await joined(hub)
    for (let i = 1; i <= 5; i++) a.conn.receive(ops(`a${i}`, i - 1))
    b.conn.receive(ops('old', 0))
    expect(b.last()).toEqual({ t: 'error', message: 'Operation is too old to merge; reopen the document' })
    expect(hub.rooms.get('r')!.seq).toBe(5)
    expect(a.got.some((m) => m.t === 'batch' && m.b.id === 'old')).toBe(false)
    // within reach: sequenced
    b.conn.receive(ops('near', 3))
    expect(stored).toEqual(['a1', 'a2', 'a3', 'a4', 'a5', 'near'])
    // below what the room still has, after a snapshot dropped the batches before it
    const room = hub.rooms.get('r')!
    room.start = 5
    room.log = room.log.filter((x) => x.seq > 5)
    b.conn.receive(ops('gone', 4))
    expect(b.last()).toEqual({ t: 'error', message: 'Operation is too old to merge; reopen the document' })
    expect(room.seq).toBe(6)
  })

  /** the message `id` cut into `of` parts, the last one the longest */
  const cut = (id: string, list: unknown, of: number) => {
    const text = encode(list)
    const n = Math.floor(text.length / of)
    return Array.from({ length: of }, (_, at) => ({ t: 'ops' as const, id, base: 0, ops: { at, of, s: text.slice(at * n, at === of - 1 ? undefined : (at + 1) * n) } }))
  }

  test('a message in parts is one message, whatever is said between them', async () => {
    const stored: Batch[] = []
    const hub = new CollabHub({ onBatch: (_room, b) => stored.push(b) })
    const a = await joined(hub)
    const b = await joined(hub)
    expect(a.got[0]).toMatchObject({ t: 'welcome', parts: MAX_PARTS })
    // (cut inside a character of two units, and inside bytes)
    const op = { t: 'ins', at: 0, s: '😀"\\é'.repeat(40), bytes: new Uint8Array([1, 2, 3, 255]) }
    const parts = cut('p1', [op], 90)
    for (const [i, p] of parts.entries()) {
      a.conn.receive(p)
      if (i === 40) a.conn.receive({ t: 'presence', data: 'here' })
      if (i === 50) b.conn.receive(ops('b1', 0))
    }
    expect(b.got.slice(1).map((m) => m.t)).toEqual(['presence', 'batch', 'batch'])
    expect(stored.map((x) => [x.id, x.site, x.base])).toEqual([['b1', 2, 0], ['p1', 1, 0]])
    expect(stored[1].ops).toEqual([op])
    // sent again after a connection that broke: once in the room
    parts.forEach((p) => a.conn.receive(p))
    expect(stored.length).toBe(2)
  })

  test('parts that do not make a message are refused, and none of them stays', async () => {
    const stored: Batch[] = []
    const hub = new CollabHub({ onBatch: (_room, b) => stored.push(b) })
    const a = await joined(hub)
    const bad: HubMsg = { t: 'error', message: 'Malformed message' }
    const op = { t: 'ins', at: 0, s: 'x' }
    const parts = cut('x', [op], 4)
    const part = (ops: unknown, id = 'x') => ({ t: 'ops', id, base: 0, ops })
    const said = (msgs: unknown[]) => {
      const from = a.got.length
      for (const m of msgs) a.conn.receive(m as ClientMsg)
      return a.got.slice(from)
    }
    // one missing; one that comes twice; the end of one never begun; that of another; none in it; more than there can be
    expect(said([parts[0], parts[2]])).toEqual([bad])
    expect(said([parts[0], parts[1], parts[1]])).toEqual([bad])
    expect(said([parts[3]])).toEqual([bad])
    expect(said([parts[0], { ...parts[1], id: 'y' }])).toEqual([bad])
    expect(said([part({ at: 0, of: 4, s: '' }), part({ at: 0, of: 1e9, s: 'x' }), part({ at: 4, of: 4, s: 'x' }), part(null), part({ length: 1 })])).toEqual([bad, bad, bad, bad, bad])
    // not a list, not JSON
    expect(said(cut('x', { at: 0, of: 1, s: '[]' }, 2))).toEqual([bad])
    expect(said([part({ at: 0, of: 1, s: '[{"t":"ins"' })])).toEqual([bad])
    // more than it takes: refused when it is passed, and what was here is let go
    const s = 'x'.repeat(PART)
    const of = MAX_PARTS / PART + 2
    expect(said(Array.from({ length: of - 1 }, (_, at) => part({ at, of, s })))).toEqual([bad])
    expect(stored).toEqual([])
    // begun again, as after one that was broken off, it is read
    expect(said([parts[0], parts[1], ...parts]).map((m) => m.t)).toEqual(['batch'])
    // what is refused of a batch is refused of its first part: who may not edit, a base too far back
    const reader = await joined(hub, { readOnly: true })
    reader.conn.receive(cut('r', [op], 3)[0])
    expect(reader.last()).toEqual({ t: 'error', message: 'This connection cannot edit the document' })
    hub.rooms.get('r')!.floor = 1
    expect(said([cut('z', [op], 3)[0]])).toEqual([{ t: 'error', message: 'Operation is too old to merge; reopen the document' }])
    expect(stored.length).toBe(1)
  })

  test('parts whose rest does not come are let go, and their sender sends them again', async () => {
    const stored: Batch[] = []
    const hub = new CollabHub({ onBatch: (_room, b) => stored.push(b) })
    const a = await joined(hub)
    const gone = await joined(hub)
    const op = { t: 'ins', at: 0, s: 'x' }
    const parts = cut('x', [op], 4)
    jest.useFakeTimers()
    try {
      a.conn.receive(parts[0])
      jest.advanceTimersByTime(PART_WAIT - 1)
      a.conn.receive(parts[1])
      gone.conn.receive(cut('g', [op], 4)[0])
      gone.conn.close()
      jest.advanceTimersByTime(PART_WAIT - 1)
      expect(a.last()).not.toMatchObject({ t: 'error' })
      jest.advanceTimersByTime(1)
      expect(a.last()).toEqual({ t: 'error', message: PARTS_LOST })
      const said = a.got.length
      // (the rest was on its way: said once, and read from the start again)
      for (const p of [parts[2], parts[3], ...parts]) a.conn.receive(p)
      expect(a.got.slice(said).map((m) => m.t)).toEqual(['batch'])
      jest.advanceTimersByTime(PART_WAIT * 2)
      expect([a.got.length, stored.length, gone.got.some((m) => m.t === 'error')]).toEqual([said + 1, 1, false])
    } finally {
      jest.useRealTimers()
    }
  })

  test('a session told so sends its batch again, and goes on', async () => {
    const hub = new CollabHub()
    const t = new MemoryTransport(hub)
    const mine = new TextAdapter()
    const s = new CollabSession<TOp>(t, mine, { room: 'r', user: { name: 'a' } })
    while (s.status !== 'live') await sleep(1)
    const send = t.send.bind(t)
    await s.submit({ t: 'ins', at: 0, s: 'abcdefghijklmnop' })
    while (s.pending) await sleep(1)
    let held = 0
    t.send = (m) => (m.t === 'ops' && held++ < 2 ? undefined : send(m))
    await s.submit({ t: 'ins', at: 3, s: 'y'.repeat(PART + 5) })
    // (another writes before it meanwhile: what is sent again is where that put it)
    const doc = new TextAdapter()
    const b = new CollabSession<TOp>(new MemoryTransport(hub), doc, { room: 'r', user: { name: 'b' } })
    while (b.status !== 'live') await sleep(1)
    await b.submit({ t: 'ins', at: 0, s: 'first ' })
    await b.submit({ t: 'del', at: 0, n: 2 })
    for (let i = 0; i < 200 && (b.pending || s.rev < b.rev); i++) await sleep(5)
    t.onMessage!({ t: 'error', message: PARTS_LOST })
    for (let i = 0; i < 200 && (s.pending || b.rev < s.rev); i++) await sleep(5)
    expect([s.status, s.pending, held]).toEqual(['live', 0, 4])
    expect([doc.text === mine.text, doc.text.slice(0, 9)]).toEqual([true, 'rst abcyy'])
    s.close()
    b.close()
  })

  test('a hub told to take none offers none, and refuses those sent all the same', async () => {
    const stored: Batch[] = []
    const hub = new CollabHub({ parts: false, onBatch: (_room, b) => stored.push(b) })
    const a = await joined(hub)
    expect(a.got[0]).not.toHaveProperty('parts')
    for (const p of cut('x', [{ t: 'ins', at: 0, s: 'x' }], 2)) a.conn.receive(p)
    expect(a.got.slice(-2)).toEqual([{ t: 'error', message: MALFORMED }, { t: 'error', message: MALFORMED }])
    expect(stored).toEqual([])
    // each change comes whole, however large
    const t = new MemoryTransport(hub)
    const s = new CollabSession<TOp>(t, new TextAdapter(), { room: 'r', user: { name: 'b' } })
    while (s.status !== 'live') await sleep(1)
    await s.submit({ t: 'ins', at: 0, s: 'y'.repeat(PART * 2) })
    await settle([s])
    expect(stored.length).toBe(1)
    s.close()
  })

  test('a part that says another number of parts than those before it is refused, with them', async () => {
    const got: HubMsg[] = []
    const hub = new CollabHub()
    const c = hub.connect((m) => got.push(m))
    c.receive({ t: 'hello', room: 'r', user: { name: 'a' }, rev: OPS_REV })
    await sleep(5)
    c.receive({ t: 'ops', id: 'x', base: 0, ops: { at: 0, of: 3, s: '["' } })
    c.receive({ t: 'ops', id: 'x', base: 0, ops: { at: 1, of: 2, s: 'a"]' } })
    await sleep(5)
    expect([got.at(-1), hub.rooms.get('r')!.log.length]).toEqual([{ t: 'error', message: MALFORMED }, 0])
  })

  test('a batch that is there already is not taken again, whole or a part of it; one who had seen it is told', async () => {
    const got: HubMsg[] = []
    const hub = new CollabHub()
    const c = hub.connect((m) => got.push(m))
    c.receive({ t: 'hello', room: 'r', user: { name: 'a' }, rev: OPS_REV })
    await sleep(5)
    const ids = () => hub.rooms.get('r')!.log.map((b) => b.id)
    c.receive({ t: 'ops', id: 'x', base: 0, ops: ['one', 'two'] })
    for (const id of ['x', 'x/0+1', 'x/1']) c.receive({ t: 'ops', id, base: 0, ops: ['one'] })
    await sleep(5)
    // (sent again before it heard of it: the batch itself is the answer)
    expect([ids(), got.filter((m) => m.t === 'error')]).toEqual([['x'], []])
    for (const id of ['x', 'x/1']) c.receive({ t: 'ops', id, base: 1, ops: ['one'] })
    await sleep(5)
    expect([ids(), got.filter((m) => m.t === 'error')]).toEqual([['x'], [{ t: 'error', message: ALREADY }, { t: 'error', message: ALREADY }]])
  })

  test('a batch left unfinished keeps no process alive', async () => {
    const at = (p: string) => JSON.stringify(`${import.meta.dir}/../src/collab/${p}`)
    const code = `import { CollabHub } from ${at('hub.ts')}; import { OPS_REV } from ${at('protocol.ts')}
      const c = new CollabHub().connect((m) => console.log(m.t)); c.receive({ t: 'hello', room: 'r', user: { name: 'x' }, rev: OPS_REV }); await Bun.sleep(5)
      c.receive({ t: 'ops', id: 'a', base: 0, ops: { at: 0, of: 2, s: '[' } })`
    const p = Bun.spawn(['bun', '-e', code], { stdout: 'pipe' })
    const over = setTimeout(() => p.kill(9), 20_000)
    expect([await new Response(p.stdout).text(), await p.exited]).toEqual(['welcome\n', 0])
    clearTimeout(over)
  }, 30_000)

  test('a line that closes on the same changes again and again: they are sent in smaller parts, the person is told, and nothing is given up', async () => {
    const hub = new CollabHub()
    const t = new MemoryTransport(hub)
    const tries: number[] = []
    ;(t as Transport).tries = (n) => tries.push(n)
    const s = new CollabSession<TOp>(t, new TextAdapter(), { room: 'r', user: { name: 'a' } })
    const seen: unknown[] = []
    s.on('status', (x) => seen.push(x))
    s.on('stuck', (x) => seen.push(['stuck', x]))
    while (s.status !== 'live') await sleep(1)
    seen.length = 0
    const send = t.send.bind(t)
    const sizes: number[] = []
    let shut = true
    t.send = (m) => {
      if (m.t !== 'ops' || !shut) return send(m)
      if (Array.isArray(m.ops) || m.ops.at === 0) sizes.push(Array.isArray(m.ops) ? -1 : m.ops.s.length)
      if (Array.isArray(m.ops) || m.ops.at === m.ops.of - 1) queueMicrotask(() => t.drop())
    }
    await s.submit({ t: 'ins', at: 0, s: 'y'.repeat(PART + 5) })
    for (let i = 1; i <= 7; i++) {
      while (tries.length < i) await sleep(1)
      await s.idle()
      // (made meanwhile: it waits)
      await s.submit({ t: 'ins', at: 0, s: `${i}` })
      expect([s.stuck, s.pending]).toEqual([i >= 5, i + 1])
      if (i === 7) shut = false
      t.connect()
    }
    await settle([s])
    expect(sizes).toEqual([PART, PART / 2, PART / 4, PART / 8, PART / 16, PART / 32, PART / 32])
    expect(tries).toEqual([1, 2, 3, 4, 5, 6, 7, 0])
    // (never said to be live until all is through)
    expect(seen).toEqual(['offline', ['stuck', true], ['stuck', false], 'live'])
    expect(hub.rooms.get('r')!.log.length).toBe(2)
    s.close()
  })

  test('a welcome gone through after the connection closed again does not say live', async () => {
    const { t, s, seen } = await start()
    t.onMessage!({ t: 'welcome', site: 1, seq: 1, from: 0, log: [batch(1).b], peers: [] })
    t.onStatus!('closed')
    await s.idle()
    expect([s.rev, s.status, seen.includes('live')]).toEqual([1, 'offline', false])
    s.close()
  })

  test('a large batch made while the welcome is on its way is sent once, by that', async () => {
    const { t, s } = await start()
    const welcome = (seq: number): HubMsg => ({ t: 'welcome', site: 1, seq, from: seq, log: [], peers: [], parts: MAX_PARTS })
    t.onMessage!(welcome(0))
    await s.idle()
    t.onStatus!('closed')
    t.onStatus!('open')
    await s.submit({ t: 'ins', at: 0, s: 'y'.repeat(PART + 5) })
    await s.idle()
    const parts = () => t.sent.flatMap((m) => (m.t === 'ops' ? [Array.isArray(m.ops) ? -1 : m.ops.at] : []))
    expect(parts()).toEqual([])
    t.onMessage!(welcome(0))
    await s.idle()
    expect(parts()).toEqual([0, 1])
    s.close()
  })

  test('the wait before a new connection grows while each closes on what is sent, to a minute, and starts again once that is through', async () => {
    const real = { WebSocket: globalThis.WebSocket, setTimeout: globalThis.setTimeout, random: Math.random }
    const waits: number[] = []
    let last!: { onopen(): void; onclose(e: unknown): void }
    let again = () => {}
    try {
      globalThis.WebSocket = class {
        constructor() {
          last = this as never
        }
        close() {}
      } as never
      Math.random = () => 0.5
      globalThis.setTimeout = ((fn: () => void, ms: number) => ((again = fn), waits.push(ms))) as never
      const t = new WebSocketTransport('ws://nowhere')
      t.connect()
      const close = (tries?: number) => {
        if (tries !== undefined) {
          last.onopen()
          t.tries(tries)
        }
        last.onclose({})
        again()
      }
      for (let n = 1; n <= 11; n++) close(n)
      expect(waits.splice(0)).toEqual([300, 600, 1200, 2400, 4800, 9600, 10_000, 10_000, 10_000, 60_000, 60_000])
      close(0)
      // (a server that is down)
      for (let n = 0; n < 7; n++) close()
      expect(waits).toEqual([300, 600, 1200, 2400, 4800, 9600, 10_000, 10_000])
    } finally {
      globalThis.WebSocket = real.WebSocket
      globalThis.setTimeout = real.setTimeout
      Math.random = real.random
    }
  })

  test("a server's own check of operations holds for those in parts", async () => {
    const isIns = (o: unknown) => (o as TOp).t === 'ins'
    const checks: Record<string, (m: { t: string; ops?: any }) => boolean> = {
      'by the type': (m) => m.t === 'ops',
      'each operation': (m) => m.t === 'ops' && !m.ops.every((o: unknown) => !isIns(o)),
      'if there are any': (m) => m.t === 'ops' && m.ops?.some(isIns),
      'in a loop': (m) => {
        if (m.t === 'ops') for (const o of m.ops) if (isIns(o)) return true
        return false
      },
    }
    for (const [name, refuses] of Object.entries(checks)) {
      const hub = new CollabHub()
      const t = new MemoryTransport(hub)
      const conn = hub.connect.bind(hub)
      let refused = 0
      hub.connect = (to) => {
        const c = conn(to)
        return {
          ...c,
          receive: (m) => {
            // (one that throws: its server hands nothing on)
            try {
              if (!refuses(m)) return c.receive(m)
            } catch {}
            refused++
          },
        }
      }
      const s = new CollabSession<TOp>(t, new TextAdapter(), { room: 'r', user: { name: 'reader' } })
      while (s.status !== 'live') await sleep(1)
      await s.submit({ t: 'ins', at: 0, s: 'y'.repeat(PART + 5) })
      await sleep(20)
      expect([name, refused, hub.rooms.get('r')!.seq]).toEqual([name, 2, 0])
      s.close()
    }
  })

  test('a connection that reads sends no ops; a room that was reset takes none from those who were in it', async () => {
    const stored: string[] = []
    const hub = new CollabHub({ onBatch: (_room, b) => stored.push(b.id) })
    const writer = await joined(hub)
    const reader = await joined(hub, { readOnly: true })
    reader.conn.receive(ops('r1', 0))
    expect(reader.last()).toEqual({ t: 'error', message: 'This connection cannot edit the document' })
    expect(stored).toEqual([])
    // where it is, is still told to the others
    reader.conn.receive({ t: 'presence', data: { at: 1 } })
    expect(writer.last()).toMatchObject({ t: 'presence', data: { at: 1 } })
    writer.conn.receive(ops('w1', 0))
    expect(stored).toEqual(['w1'])
    // a new base file: the room starts again, and what its old connections send is not numbered into the new one
    hub.reset('r')
    const next = await joined(hub)
    writer.conn.receive(ops('w2', 1))
    expect(writer.last()).toEqual({ t: 'error', message: 'Room was reset' })
    expect(stored).toEqual(['w1'])
    expect(hub.rooms.get('r')!.seq).toBe(0)
    next.conn.receive(ops('n1', 0))
    expect(stored).toEqual(['w1', 'n1'])
  })
})
