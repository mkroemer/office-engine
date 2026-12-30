/**
 * Embedded objects (OLE) of a Word binary document: the object's storage goes into the package as it is (or the Office
 * file it holds), and `w:object` shows it by its preview picture. The bytes are copied, never read into or run.
 */
import { escAttr } from '../../raw'
import type { Part } from '../../ooxml'
import type { Cfb, CfbEntry } from '../cfb'
import { writeCfb, type CfbStorage } from '../cfb-write'

export interface Embedding {
  path: string
  contentType: string
  bytes: Uint8Array
}

const OFFICE = 'application/vnd.openxmlformats-officedocument.'
/** programs whose storage holds the Office file itself (its `Package` stream) → that file's extension and type */
const PACKAGES: Record<string, [string, string]> = {
  'excel.sheet.12': ['xlsx', `${OFFICE}spreadsheetml.sheet`],
  'excel.sheetmacroenabled.12': ['xlsm', 'application/vnd.ms-excel.sheet.macroEnabled.12'],
  'excel.sheetbinarymacroenabled.12': ['xlsb', 'application/vnd.ms-excel.sheet.binary.macroEnabled.12'],
  'word.document.12': ['docx', `${OFFICE}wordprocessingml.document`],
  'word.documentmacroenabled.12': ['docm', 'application/vnd.ms-word.document.macroEnabled.12'],
  'powerpoint.show.12': ['pptx', `${OFFICE}presentationml.presentation`],
  'powerpoint.showmacroenabled.12': ['pptm', 'application/vnd.ms-powerpoint.presentation.macroEnabled.12'],
  'powerpoint.slide.12': ['sldx', `${OFFICE}presentationml.slide`],
}

const MAX_DEPTH = 8

export class Embeddings {
  readonly files: Embedding[] = []
  private made = new Map<number, Embedding | null>()
  /** the entries of each object's storage in the ObjectPool */
  private pool?: Map<string, CfbEntry[]>
  /** what may still be copied: streams that share their sectors cannot make more than the file holds */
  private budget: number
  private n = 0

  constructor(private cfb: Cfb) {
    this.budget = cfb.bytes.length
  }

  /**
   * The run content for the object `id` of an `EMBED` field, shown as `drawing` (the DrawingML of its preview picture);
   * undefined when there is nothing to carry, and the picture stands for itself.
   */
  wrap(id: number, instr: string, drawing: string, part: Part): string | undefined {
    const progId = /^\s*EMBED\s+"?([A-Za-z][\w.-]{0,38})(?![\w.-])/i.exec(instr)?.[1]
    const rid = /r:embed="(\w+)"/.exec(drawing)?.[1]
    const size = /<wp:extent cx="(\d+)" cy="(\d+)"\/>/.exec(drawing)
    if (!progId || !rid || !size) return undefined
    const file = this.file(id, progId)
    if (!file) return undefined
    const pkg = !file.path.endsWith('.bin')
    const target = part.rel(pkg ? 'package' : 'oleObject', file.path.slice('word/'.length))
    const [cx, cy] = [Number(size[1]), Number(size[2])]
    const crop = /<a:srcRect l="(-?\d+)" t="(-?\d+)" r="(-?\d+)" b="(-?\d+)"\/>/.exec(drawing)
    const cut = crop ? ['left', 'top', 'right', 'bottom'].map((s, k) => ` crop${s}="${Number(crop[k + 1]) / 100000}"`).join('') : ''
    // (the alternative text of the drawing, already escaped)
    const descr = /<wp:docPr [^>]*?\sdescr="([^"]*)"/.exec(drawing)?.[1]
    const n = ++this.n
    const shape = `_x0000_i${1024 + n}`
    return (
      `<w:object w:dxaOrig="${Math.round(cx / 635)}" w:dyaOrig="${Math.round(cy / 635)}">` +
      `<v:shape id="${shape}" style="width:${cx / 12700}pt;height:${cy / 12700}pt" o:ole=""${descr ? ` alt="${descr}"` : ''}><v:imagedata r:id="${rid}" o:title=""${cut}/></v:shape>` +
      `<o:OLEObject Type="Embed" ProgID="${escAttr(progId)}" ShapeID="${shape}" DrawAspect="Content" ObjectID="_${1_000_000_000 + n}" r:id="${target}"/>` +
      '</w:object>'
    )
  }

  private file(id: number, progId: string): Embedding | undefined {
    let file = this.made.get(id)
    if (file === undefined) {
      try {
        file = this.copy(id, progId) ?? null
      } catch {
        // (a damaged storage: the picture stays)
        file = null
      }
      this.made.set(id, file)
      if (file) this.files.push(file)
    }
    return file ?? undefined
  }

  private copy(id: number, progId: string): Embedding | undefined {
    if (!this.pool) {
      this.pool = new Map()
      for (const e of this.cfb.list()) {
        const m = /^objectpool\/(_\d+)(\/|$)/i.exec(e.path)
        if (!m) continue
        const key = m[1]
        const list = this.pool.get(key)
        if (list) list.push(e)
        else this.pool.set(key, [e])
      }
    }
    const entries = this.pool.get(`_${id}`)
    if (!entries) return undefined
    // (the preview's own streams are Word's, not the object's)
    const own = entries.map((e) => ({ e, at: e.path.split('/').slice(2) })).filter(({ at }) => at.length && at.length <= MAX_DEPTH && !/^\u0003(PIC|META)$/i.test(at[0]))
    if (!own.some(({ e }) => e.type === 'stream')) return undefined
    const bytes = own.reduce((n, { e }) => n + e.size, 0)
    if (bytes > this.budget) return undefined
    this.budget -= bytes

    const k = this.files.length + 1
    const office = PACKAGES[progId.toLowerCase()]
    const pkg = office && own.find(({ e, at }) => at.length === 1 && e.type === 'stream' && e.name.toLowerCase() === 'package')
    if (pkg) {
      const data = this.cfb.stream(pkg.e.path)!
      if (data[0] === 0x50 && data[1] === 0x4b) return { path: `word/embeddings/object${k}.${office[0]}`, contentType: office[1], bytes: data }
    }
    const root: CfbStorage = { clsid: entries.find((e) => e.path.split('/').length === 2)?.clsid, kids: new Map() }
    for (const { e, at } of own) {
      let dir = root
      for (const name of at.slice(0, -1)) {
        const next = dir.kids.get(name)
        if (next && 'kids' in next) dir = next
        else {
          const made: CfbStorage = { kids: new Map() }
          dir.kids.set(name, made)
          dir = made
        }
      }
      const name = at[at.length - 1]
      // (a storage comes before what is in it)
      if (e.type === 'storage') dir.kids.set(name, { clsid: e.clsid, kids: new Map() })
      else dir.kids.set(name, { data: this.cfb.stream(e.path)! })
    }
    return { path: `word/embeddings/oleObject${k}.bin`, contentType: `${OFFICE}oleObject`, bytes: writeCfb(root) }
  }
}
