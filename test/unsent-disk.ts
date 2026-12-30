/** the store of unsent changes in memory: one disk, a `page()` of it for each page load */
import type { UnsentHead, UnsentItem, UnsentStore } from '../src/collab/unsent'

export class Disk {
  readonly heads = new Map<string, UnsentHead>()
  readonly rows = new Map<string, Map<number, UnsentItem>>()
  readonly locks = new Map<string, Page>()
  writes = 0
  rowsWritten = 0
  page() {
    return new Page(this)
  }
  /** the records as text, for assertions */
  list() {
    return [...this.heads.values()]
  }
}

export type Call = 'list' | 'read' | 'write' | 'remove' | 'lock'

export class Page implements UnsentStore {
  dead = false
  /** says which writes fail */
  fail?: (head: UnsentHead) => boolean
  /** says which calls fail, of any kind */
  refuses?: (call: Call) => boolean

  private check(call: Call) {
    if (this.refuses?.(call)) throw new Error(`refused: ${call}`)
  }

  constructor(readonly disk: Disk) {}

  /** the page goes: nothing more of it is written, and its locks are free */
  die() {
    this.dead = true
    for (const [id, p] of this.disk.locks) if (p === this) this.disk.locks.delete(id)
  }

  async list(room: string, user: string) {
    this.check('list')
    return structuredClone(this.disk.list().filter((h) => h.room === room && h.user === user))
  }

  async read(id: string) {
    this.check('read')
    const head = this.disk.heads.get(id)
    if (!head) return undefined
    const items = [...(this.disk.rows.get(id) ?? [])].sort((a, b) => a[0] - b[0]).map(([, it]) => it)
    return items.length === head.count ? structuredClone({ head, items }) : undefined
  }

  async write(head: UnsentHead, change?: { clear?: boolean; put?: [number, UnsentItem][] }, remove?: string) {
    if (this.dead) return
    this.check('write')
    if (this.fail?.(head)) throw new Error('QuotaExceededError')
    const put = structuredClone(change?.put ?? [])
    this.disk.writes++
    this.disk.rowsWritten += put.length
    let rows = this.disk.rows.get(head.id)
    if (!rows || change?.clear) this.disk.rows.set(head.id, (rows = new Map()))
    if (head.first) for (const n of rows.keys()) if (n < head.first) rows.delete(n)
    for (const [n, item] of put) rows.set(n, item)
    this.disk.heads.set(head.id, structuredClone(head))
    if (remove !== undefined) this.drop(remove)
  }

  async remove(id: string) {
    this.check('remove')
    if (!this.dead) this.drop(id)
  }

  private drop(id: string) {
    this.disk.heads.delete(id)
    this.disk.rows.delete(id)
  }

  async lock(id: string) {
    this.check('lock')
    if (this.disk.locks.has(id)) return undefined
    this.disk.locks.set(id, this)
    return () => {
      if (this.disk.locks.get(id) === this) this.disk.locks.delete(id)
    }
  }
}
