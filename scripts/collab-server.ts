/**
 * Reference collaboration server (Bun, zero dependencies).
 *
 *   bun scripts/collab-server.ts                        # port 8787, in memory
 *   DATA=./collab-data bun scripts/collab-server.ts     # persisted to a directory
 *   S3_BUCKET=my-bucket bun scripts/collab-server.ts    # persisted to S3 (S3_REGION, S3_ENDPOINT, S3_ACCESS_KEY_ID… see Bun.S3Client)
 *
 *   PREFIX=collab/        key prefix in the store
 *   SNAPSHOT_EVERY=500    batches between snapshots (also taken when a room goes idle)
 *   KEEP=0                snapshots kept per room (0: all — the version history)
 *   STOP_TIMEOUT=30       seconds given to the snapshots taken when the server is told to stop
 *
 * Stopped with SIGINT or SIGTERM, it takes no more edits, takes a snapshot of every room that has batches past its
 * last one (loaded or not by then), and exits, within STOP_TIMEOUT: with 1 when some room still has, or when edits
 * could not be stored (the rooms are named, and which of the two). A second signal exits at once. This is what an
 * upgrade relies on: see "Upgrading" in docs/collaboration.md.
 *
 * Edits are saved as small append-only op segments; the document itself is rewritten (a snapshot,
 * on a worker thread) only every SNAPSHOT_EVERY batches and when the last editor leaves.
 *
 * WebSocket   ws://host/collab                      hub protocol (src/collab/protocol.ts)
 * PUT         /rooms/:room/file  (body = file)      sets the room's document (starts a new history)
 * GET         /rooms/:room                          { name, size, seq, snapshot, peers }: open `file?base=<snapshot>`, join with base = snapshot
 * GET / HEAD  /rooms/:room/file?base=S             the file to open to join from snapshot S, header X-Collab-Base: S. A DOCX
 *                                                   room's is its upload, which the hub's welcome brings to S (`Snapshot.init`)
 * GET / HEAD  /rooms/:room/file?seq=N              the document at N, header X-Collab-Seq, Range support. N between snapshots
 *                                                   is materialized on demand (version history). Without `seq` or `base`: the
 *                                                   uploaded file (seq 0), for clients that don't pass `base`.
 *                                                   A deck asked for by `seq` (past 0) holds nothing of what was deleted
 *                                                   (`downloadCopy`); one to join from (`base`) does
 * GET         /rooms/:room/history[?after=N]        { seq, snapshots: [{ seq, size, time }], edits: [{ seq, time, user }] }
 */
import { join } from 'node:path'
import type { ServerWebSocket } from 'bun'
import { decode, encode } from '../src/collab/codec'
import { compact, downloadCopy } from '../src/collab/compact'
import { CollabHub, type HubConnection, type RoomLog } from '../src/collab/hub'
import { checkClientMsg, OPS_REV, type Batch, type ClientMsg, type HubMsg, type Snapshot } from '../src/collab/protocol'
import { MemoryBlobStore, olderBatches, RoomStore, type RoomHead } from '../src/collab/store'
import { DocumentClient } from '../src/core/worker/client'
import { crc32, undated } from '../src/core/zipwrite'
import { dirStore, s3Store } from './room-storage'

const PORT = Number(process.env.PORT ?? 8787)
const DATA = process.env.DATA
const BUCKET = process.env.S3_BUCKET ?? process.env.AWS_BUCKET
const SNAPSHOT_EVERY = Number(process.env.SNAPSHOT_EVERY ?? 500)
const KEEP = Number(process.env.KEEP ?? 0)
const STOP_TIMEOUT = Number(process.env.STOP_TIMEOUT ?? 30)

// ---------------------------------------------------------------- storage

const store = new RoomStore(BUCKET ? s3Store(BUCKET) : DATA ? dirStore(DATA) : new MemoryBlobStore(), {
  prefix: process.env.PREFIX,
  flushMs: BUCKET ? 250 : 0,
  keep: KEEP || undefined,
  onError: (e, room) => console.error(`[store] ${room}: ${e.message} (retrying)`),
})

// ---------------------------------------------------------------- snapshots

/** documents are rebuilt on a worker thread: big sheets don't stall the sockets */
const worker = () => new Worker(join(import.meta.dir, '../src/core/worker/worker.ts'), { type: 'module' })

/** the file to open to join from (or replay onto) snapshot `seq`: its own, or the upload for one that has `init` */
async function baseFile(room: string, seq: number, epoch: string): Promise<{ meta: Snapshot; bytes: Uint8Array } | null> {
  const meta = await store.snapshot(room, seq, epoch)
  const bytes = meta && (await store.file(room, meta.init ? 0 : seq, epoch))
  return meta && bytes ? { meta, bytes } : null
}

/**
 * The document built headlessly from the stored snapshot `from` + the batches after it, handed to `use`. `asBase`: it
 * is to be a snapshot clients join from (a DOCX one's `init` is checked on another copy of the upload: see `compact`).
 */
async function replay<T>(room: string, epoch: string, from: number, batches: Batch[], use: (client: DocumentClient, snap: Snapshot) => Promise<T>, asBase = false): Promise<T> {
  const base = await baseFile(room, from, epoch)
  if (!base) throw new Error(`snapshot ${from} of ${room} is missing`)
  // (the upload keeps its name and type, which say what it is: a Markdown file is no plain text)
  const upload = base.meta.init || base.meta.seq === 0 ? await store.head(room) : null
  const open = () => DocumentClient.open(upload ? new File([base.bytes as BlobPart], upload.name, { type: upload.type }) : new Blob([base.bytes as BlobPart]), { worker })
  const client = await open()
  try {
    return await use(client, await compact(client, { from: base.meta, batches, ...(asBase ? { fresh: open } : {}) }))
  } finally {
    client.destroy()
  }
}

/** the document at `upTo`: the stored snapshot `from` + the batches after it (`asBase`: see `replay`) */
function materialize(room: string, epoch: string, from: number, batches: Batch[], asBase = false) {
  return replay(room, epoch, from, batches, async (client, snap) => ({ snap, file: new Uint8Array(await (await client.call('save')).arrayBuffer()) }), asBase)
}

/**
 * The fingerprint of the room's document after `seq` as its stored log builds it, for the hub to settle copies that
 * disagree with no majority (see `HubOptions.arbiter`): the nearest snapshot at or below `seq` + the stored batches.
 * Nothing when that cannot be built (a log cut above `seq`): the hub then tells every copy of the split.
 */
async function arbiter(room: string, seq: number): Promise<string | undefined> {
  const head = await store.head(room)
  if (!head) return undefined
  await store.flush(room)
  const base = (await store.versions(room, head.epoch)).filter((v) => v.seq <= seq).pop()
  if (!base) return undefined
  const batches = await store.batches(room, base.seq, seq, head.epoch)
  if (batches.length !== seq - base.seq) return undefined
  try {
    const d = await replay(room, head.epoch, base.seq, batches, (client) => client.direct('collab.digest'))
    console.log(`[arbiter] ${room} @${seq}: ${d ?? 'no fingerprint'}`)
    return d ?? undefined
  } catch (e) {
    console.error(`[arbiter] ${room} @${seq}:`, e)
    return undefined
  }
}

/**
 * Rooms that have batches no stored snapshot holds: the last batch sequenced (or loaded) in each. What a stop owes a
 * snapshot is read here, not off what is loaded: a room can leave memory with its last batch still being written.
 */
const owed = new Map<string, number>()
const owe = (room: string, seq: number) => void owed.set(room, Math.max(seq, owed.get(room) ?? 0))
/** a stored snapshot reaches `seq` */
function settle(room: string, seq: number) {
  if ((owed.get(room) ?? Infinity) <= seq) owed.delete(room)
}

const running = new Map<string, Promise<void>>()
const wanted = new Set<string>()
let stopping = false

/**
 * Takes a snapshot of a loaded room, one at a time per room. Asked while one is being taken (which may not hold what
 * there is now), another follows: the promise is done when that one is, too.
 */
function snapshot(room: string): Promise<void> {
  wanted.add(room)
  let p = running.get(room)
  if (!p) {
    p = (async () => {
      try {
        while (wanted.delete(room)) await take(room).catch((e) => console.error(`[snapshot] ${room}:`, e))
      } finally {
        running.delete(room)
      }
    })()
    running.set(room, p)
  }
  return p
}

async function take(room: string) {
  const head = await store.head(room)
  // (a room that was never given a file: nothing of it is stored)
  if (!head) return void owed.delete(room)
  const r = hub.rooms.get(room)
  if (!r) return
  if (r.published <= head.seq) return settle(room, head.seq)
  if (r.start > head.seq) return
  const t0 = performance.now()
  // the batches the clients have, which are stored: not those still waiting to be
  const { snap, file } = await materialize(room, head.epoch, head.seq, r.log.filter((b) => b.seq > head.seq && b.seq <= r.published), true)
  const next = await store.save(room, head, { ...snap, sites: r.nextSite }, file)
  if (!next) return
  if (hub.rooms.get(room) === r) hub.snapshot(room, snap)
  settle(room, next.seq)
  console.log(`[snapshot] ${room} @${snap.seq} (${(file.length / 1024).toFixed(0)} KB, ${Math.round(performance.now() - t0)} ms)`)
}

/** the last editor left: the room's snapshot, then out of memory, unless somebody came back meanwhile */
async function retire(room: string) {
  for (;;) {
    // (batches still on their way to the store are not part of a snapshot yet: waited for, however long it takes)
    await store.flush(room)
    // (a batch is published a turn after it is stored)
    await Bun.sleep(0)
    const r = hub.rooms.get(room)
    // (stopping: the rooms stay loaded until the stop has been through them)
    if (stopping || !r || r.peers.size) return
    if (r.unstored.length) {
      await Bun.sleep(500)
      continue
    }
    const seq = r.seq
    await snapshot(room)
    // (more came and whoever sent it left again while this one was taken: round again, for them)
    if (stopping || hub.rooms.get(room) !== r || r.peers.size) return
    if (r.seq === seq) return void hub.unload(room)
  }
}

const latest = (room: string) => Math.max(0, ...(hub.rooms.get(room)?.snaps.keys() ?? []))

/** what `[upgrade]` was last said about, by room: once for the same */
const warned = new Map<string, string>()

/** says so when this build is to apply batches that an older one made and no snapshot holds (see "Upgrading") */
function warnOlder(room: string, loaded: RoomLog) {
  const older = olderBatches(loaded)
  if (!older || warned.get(room) === older.revs.join(', ')) return
  warned.set(room, older.revs.join(', '))
  console.warn(`[upgrade] ${room}: ${older.batches} batches past its snapshot were made by an older version (revision ${older.revs.join(', ')}) and are replayed by this one: see "Upgrading" in docs/collaboration.md`)
}

/** the same when the first client of a newer revision joins: older editors may have sent more since the room was loaded */
function beforeJoin(raw: ClientMsg) {
  const msg = checkClientMsg(raw)
  if (msg?.t !== 'hello' || !msg.rev || msg.rev > OPS_REV) return
  // (asked for first, so this runs before the hub lets the client in and moves the room to its revision)
  void hub.room(msg.room).then(
    (r) => {
      if (msg.rev! > r.rev) warnOlder(r.id, { log: r.log, snapshot: { seq: latest(r.id), ctx: [] } })
    },
    () => {},
  )
}

const hub = new CollabHub({
  // sent to the clients once stored (see HubOptions.onBatch)
  onBatch: (room, b) => {
    // (before the store is asked: owed from the moment there is such a batch)
    owe(room, b.seq)
    const stored = store.append(room, b)
    if (SNAPSHOT_EVERY > 0 && b.seq - latest(room) >= SNAPSHOT_EVERY) void stored.then(() => snapshot(room))
    return stored
  },
  loadLog: async (room) => {
    const log = await store.load(room)
    if (log) {
      warnOlder(room, log)
      // (batches a server that was killed left past the snapshot are owed one, edited again or not)
      const last = log.log.at(-1)?.seq ?? 0
      if (last > (log.snapshot?.seq ?? 0)) owe(room, last)
    }
    return log
  },
  // copies that disagree with no majority (two, one each) are settled by the room's own log, not by either of them
  arbiter,
  onIdle: (room) => {
    if (!stopping) void retire(room).catch((e) => console.error(`[snapshot] ${room}:`, e))
  },
})

// ---------------------------------------------------------------- files

/** recently served documents (immutable per epoch + seq) */
const files = new Map<string, Uint8Array>()

async function documentAt(room: string, head: RoomHead, seq: number): Promise<Uint8Array | null> {
  const key = `${room}|${head.epoch}|${seq}`
  let bytes = files.get(key)
  if (!bytes) {
    bytes = (await store.file(room, seq, head.epoch)) ?? undefined
    if (!bytes) {
      // between snapshots: the nearest older snapshot + stored batches
      await store.flush(room)
      const base = (await store.versions(room, head.epoch)).filter((v) => v.seq <= seq).pop()
      if (!base) return null
      const batches = await store.batches(room, base.seq, seq, head.epoch)
      if (batches.length !== seq - base.seq) return null
      bytes = (await materialize(room, head.epoch, base.seq, batches)).file
    }
    if (!bytes) return null
    files.set(key, bytes)
    while (files.size > 8) files.delete(files.keys().next().value!)
  }
  return bytes
}

/**
 * The same for a person to keep: without what a deck's snapshot keeps of deletions (see `downloadCopy`), and the same
 * bytes each time it is made, so that a download broken off can be resumed after this one has been forgotten.
 */
const downloads = new Map<string, { bytes: Uint8Array; tag: string }>()

async function downloadAt(room: string, head: RoomHead, seq: number): Promise<{ bytes: Uint8Array; tag: string } | null> {
  const key = `${room}|${head.epoch}|${seq}`
  let made = downloads.get(key)
  if (!made) {
    const file = await documentAt(room, head, seq)
    if (!file) return null
    // (a version built on demand is dated when it was built, and so is the snapshot stored for it later)
    const bytes = await undated(await downloadCopy(file, (blob) => DocumentClient.open(blob, { worker })))
    // (the tag names these bytes: a version built from another snapshot may lay its parts out otherwise)
    made = { bytes, tag: `-d${crc32(bytes).toString(16)}` }
    downloads.set(key, made)
    while (downloads.size > 8) downloads.delete(downloads.keys().next().value!)
  }
  return made
}

// ---------------------------------------------------------------- http

/** uploads being stored */
const uploads = new Set<Promise<unknown>>()

const CORS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, HEAD, PUT, OPTIONS',
  'Access-Control-Allow-Headers': 'Range, If-Range, Content-Type, X-File-Name',
  'Access-Control-Expose-Headers': 'Content-Range, Content-Length, Accept-Ranges, X-File-Name, X-Collab-Seq, X-Collab-Base, ETag',
}

type WsData = { conn?: HubConnection; waiting: HubMsg[] }
const sockets = new Set<ServerWebSocket<WsData>>()

/** bytes on their way to one client before the next message waits for them */
const BACKLOG = 4 << 20

/**
 * Sends what the line of `ws` has room for; the rest waits here for `drain`. A socket drops what it is given past its
 * own limit (16 MB), and a client that misses a batch is out of the session.
 */
function flush(ws: ServerWebSocket<WsData>) {
  const { waiting } = ws.data
  let n = 0
  while (n < waiting.length && ws.readyState === WebSocket.OPEN && ws.getBufferedAmount() < BACKLOG) ws.send(encode(waiting[n++]))
  waiting.splice(0, n)
}

function post(ws: ServerWebSocket<WsData>, msg: HubMsg) {
  ws.data.waiting.push(msg)
  flush(ws)
}

Bun.serve<WsData>({
  port: PORT,
  async fetch(req, server) {
    if (stopping) return new Response('The server is stopping', { status: 503, headers: { 'Access-Control-Allow-Origin': '*' } })
    const url = new URL(req.url)
    if (url.pathname === '/collab') {
      if (server.upgrade(req, { data: { waiting: [] } })) return
      return new Response('WebSocket expected', { status: 426 })
    }
    if (req.method === 'OPTIONS') return new Response(null, { headers: CORS })
    const m = /^\/rooms\/([^/]+)(?:\/(file|history))?$/.exec(url.pathname)
    if (!m) return new Response('office-engine collab server', { headers: CORS })
    const room = decodeURIComponent(m[1])
    const what = m[2]

    if (what === 'file' && req.method === 'PUT') {
      const bytes = new Uint8Array(await req.arrayBuffer())
      let name: string
      try {
        name = decodeURIComponent(req.headers.get('x-file-name') ?? 'document')
      } catch {
        return new Response('X-File-Name has to be percent-encoded (encodeURIComponent)', { status: 400, headers: CORS })
      }
      const type = req.headers.get('content-type') ?? 'application/octet-stream'
      hub.reset(room)
      // (a stop waits for this: cut off, it would leave the old history as it is, without what it is owed)
      const made = store.create(room, bytes, { name, type }).then((head) => {
        // the old history is gone, and with it what was owed to it
        owed.delete(room)
        warned.delete(room)
        return head
      })
      uploads.add(made)
      const head = await made.finally(() => uploads.delete(made))
      return Response.json({ room, size: head.size, seq: 0 }, { headers: CORS })
    }

    const head = await store.head(room)
    if (!head) return new Response('No file for this room', { status: 404, headers: CORS })
    const r = hub.rooms.get(room)
    const seq = r?.published ?? (await store.batches(room, head.seq)).at(-1)?.seq ?? head.seq

    if (!what) return Response.json({ name: head.name, size: head.size, seq, snapshot: head.seq, peers: r?.peers.size ?? 0 }, { headers: CORS })

    if (what === 'history') {
      await store.flush(room)
      const after = Number(url.searchParams.get('after') ?? 0)
      const edits = (await store.batches(room, after)).map((b) => ({ seq: b.seq, time: b.time, user: b.user }))
      return Response.json({ seq, snapshots: await store.versions(room), edits }, { headers: CORS })
    }

    // `base`: the file to open to join from that snapshot (a DOCX room's: the upload, see `Snapshot.init`); `seq`: the
    // document at that point; neither: the original upload, which is what a client joining without `base` expects
    const joining = url.searchParams.has('base')
    const n = Number(url.searchParams.get(joining ? 'base' : 'seq') ?? 0)
    if (!Number.isInteger(n) || n < 0 || n > seq) return new Response('No such version', { status: 404, headers: CORS })
    const at = joining ? await store.opens(room, n, head.epoch) : n
    if (at === null) return new Response('No snapshot to join from at this point', { status: 404, headers: CORS })
    // (a version asked for by `seq` is for a person; without it, or by `base`, the file is one to join from. Version 0
    // is the upload, which no snapshot wrote: as it came)
    const download = !joining && url.searchParams.has('seq') && at > 0
    const made = download ? await downloadAt(room, head, at) : await documentAt(room, head, at).then((bytes) => bytes && { bytes, tag: '' })
    if (!made) return new Response('Version no longer available', { status: 410, headers: CORS })
    const { bytes } = made
    const etag = `"${head.epoch}-${at}${made.tag}"`
    const headers: Record<string, string> = {
      ...CORS,
      'Accept-Ranges': 'bytes',
      'Content-Type': head.type,
      'X-File-Name': encodeURIComponent(head.name),
      ...(joining ? { 'X-Collab-Base': String(n) } : { 'X-Collab-Seq': String(at) }),
      ETag: etag,
      'Cache-Control': 'no-store',
    }
    // (a range of other bytes than the ones the client has the start of would make a broken file: the whole one then)
    const kept = req.headers.get('if-range')
    const range = kept && kept !== etag ? null : /^bytes=(\d*)-(\d*)$/.exec(req.headers.get('range') ?? '')
    if (range) {
      const size = bytes.length
      let start = range[1] ? Number(range[1]) : size - Number(range[2])
      let end = range[1] && range[2] ? Number(range[2]) : size - 1
      start = Math.max(0, start)
      end = Math.min(size - 1, end)
      if (start > end) return new Response(null, { status: 416, headers: { ...headers, 'Content-Range': `bytes */${size}` } })
      return new Response(req.method === 'HEAD' ? null : bytes.slice(start, end + 1), {
        status: 206,
        headers: { ...headers, 'Content-Range': `bytes ${start}-${end}/${size}`, 'Content-Length': String(end - start + 1) },
      })
    }
    return new Response(req.method === 'HEAD' ? null : (bytes as Uint8Array<ArrayBuffer>), { headers: { ...headers, 'Content-Length': String(bytes.length) } })
  },
  websocket: {
    open(ws) {
      if (stopping) return ws.close(1012, 'The server is stopping')
      sockets.add(ws)
      ws.data.conn = hub.connect((msg) => post(ws, msg))
    },
    message(ws, data) {
      if (typeof data !== 'string' || stopping) return
      // one connection's bad frame is that connection's: it must not end the process, and the rooms of everyone with it
      try {
        const msg = decode<ClientMsg>(data)
        beforeJoin(msg)
        ws.data.conn?.receive(msg)
      } catch {
        post(ws, { t: 'error', message: 'Malformed message' })
      }
    },
    drain: flush,
    close(ws) {
      sockets.delete(ws)
      ws.data.waiting = []
      ws.data.conn?.close()
    },
  },
})

// ---------------------------------------------------------------- stopping

async function stop() {
  stopping = true
  // (rooms kept in memory end with the process: no snapshot of them is of use to anyone)
  if (!DATA && !BUCKET) return 0
  // no more edits: what was not sequenced by now stays with its author, who sends it again
  for (const ws of sockets) {
    ws.data.conn?.close()
    ws.close(1012, 'The server is stopping')
  }
  const deadline = Date.now() + STOP_TIMEOUT * 1000
  // (a few at a time: each opens its document on a worker)
  let free = 4
  const waiting: (() => void)[] = []
  const work = async () => {
    await Promise.allSettled(uploads)
    await Promise.all(
      [...owed.keys()].map(async (room) => {
        try {
          // (loaded again if its last editor had left and it was unloaded)
          await hub.room(room)
          // each room by itself: one the store does not answer for holds up no other. A write that failed is tried
          // again for as long as there is time.
          for (;;) {
            await store.flush(room)
            // (a batch is published, and so part of a snapshot, a turn after it is stored)
            await Bun.sleep(0)
            if (!hub.rooms.get(room)?.unstored.length || Date.now() >= deadline) break
            await Bun.sleep(1000)
          }
          if (free) free--
          else await new Promise<void>((next) => waiting.push(next))
          try {
            await snapshot(room)
          } finally {
            const next = waiting.shift()
            if (next) next()
            else free++
          }
        } catch (e) {
          console.error(`[stop] ${room}:`, e)
        }
      }),
    )
  }
  // STOP_TIMEOUT bounds all of it, and nothing after it asks the store: one that does not answer cannot hold the exit
  await Promise.race([work(), Bun.sleep(STOP_TIMEOUT * 1000)])
  let code = 0
  for (const room of owed.keys()) {
    const r = hub.rooms.get(room)
    const unstored = r?.unstored.length ?? 0
    // (not sent to anyone: its authors still hold it and send it again)
    if (unstored) console.error(`[stop] ${room}: ${unstored} batches were not stored. Nobody was sent them: their authors still have them`)
    // (a room out of memory had all of it stored)
    if (!unstored || r!.published > latest(room)) console.error(`[stop] ${room}: no snapshot of its last batches, which stay in its log: see "Upgrading" in docs/collaboration.md`)
    code = 1
  }
  if (uploads.size) {
    console.error(`[stop] ${uploads.size} uploads were still being stored: their rooms have the file they had before`)
    code = 1
  }
  return code
}

for (const sig of ['SIGINT', 'SIGTERM'] as const) {
  process.on(sig, () => {
    if (stopping) process.exit(1)
    void stop().then(
      (code) => process.exit(code),
      (e) => {
        console.error('[stop]', e)
        process.exit(1)
      },
    )
  })
}

const where = BUCKET ? `s3://${BUCKET}/${process.env.PREFIX ?? ''}` : DATA ? DATA : 'memory'
console.log(`office-engine collab server on http://localhost:${PORT} (ws: /collab), storage: ${where}, snapshot every ${SNAPSHOT_EVERY} batches`)
