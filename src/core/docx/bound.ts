/**
 * Content controls bound to a value kept elsewhere in the file (`w:dataBinding`): a document property, or an element or
 * attribute of a custom XML part. The text in the body is a copy, and the value is what counts: a control shows it when
 * the file is opened, and a text changed in one is written there when the file is saved. Plain text controls (`w:text`)
 * only: a date, a list or rich text says its value in another form than it shows.
 */
import { relOfType, relsOfType, type OpcPackage, type Rels } from '../opc'
import { clone, el, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, textContent, type RNode } from '../raw'
import { plainXml } from '../xmlform'
import { textContentXml } from './run-text'

/** the ids Word gives the parts of the properties */
const CORE_ID = '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}'
const APP_ID = '{6668398D-A668-4E3E-A5EB-62B293D839F1}'
/** the parts beside the body whose controls show their values */
const PARTS = /\/(?:header|footer|footnotes|endnotes)$/
/** what is read for values at most, in characters: of one part and of all */
const PART_MAX = 4_000_000
const ALL_MAX = 16_000_000
/**
 * What is put in controls at most, in characters, in the body and in the other parts: a small file can name one large
 * value any number of times. The controls after that keep the text the file has.
 */
const FILLED_MAX = 4_000_000

interface Store {
  path: string
  id?: string
  /** a part of properties: one the file does not have yet can be added */
  props?: true
  text: string
  root?: RNode
}
/** a place a control is bound to */
interface Place {
  key: string
  store: Store
  /** the way from the root of the part to the element, as places among the children; undefined: the property is not there yet */
  at?: number[]
  attr?: string
  add?: { ns?: string; name: string }
  value: string
}

const xmlns = (n: RNode, prefix: string) => getAttr(n, prefix ? `xmlns:${prefix}` : 'xmlns')
const STEP = /^(?:([^:@[\]()*]+):)?([^:@[\]()]+)(?:\[(\d{1,6})\])?$/

/** the text of an element that holds nothing but text */
function textOf(n: RNode): string | undefined {
  if (n.c.some(isNode)) return undefined
  return n.c.map((c) => (typeof c === 'string' && c.startsWith('<![CDATA[') ? c.slice(9, -3) : textContent(c))).join('')
}

/** the children of the elements passed through, by namespace and name: many controls name places side by side */
const children = new WeakMap<RNode, Map<string, number[]>>()

/**
 * Follows an XPath of the kind Word writes, `/ns0:data[1]/ns0:client[1]`, with an attribute or `text()` at its end; no
 * other is followed.
 */
function follow(store: Store, xpath: string, mappings: string): Place | undefined {
  const root = (store.root ??= rootEl(parseRaw(store.text)))
  if (!root) return undefined
  const spaces = new Map([...mappings.matchAll(/xmlns:([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => [m[1], m[2] ?? m[3]]))
  const steps = xpath.trim().replace(/\/text\(\)(?:\[1\])?$/, '').split('/')
  if (steps.shift() !== '' || !steps.length || steps.length > 64) return undefined
  const attr = steps[steps.length - 1].startsWith('@') ? steps.pop()!.slice(1) : undefined
  /** the elements around the ones looked at */
  const scope: RNode[] = []
  const nsOf = (n: RNode) => {
    const p = prefixOf(n.q).slice(0, -1)
    for (let i = scope.length; i >= 0; i--) {
      const v = xmlns(i === scope.length ? n : scope[i], p)
      if (v !== undefined) return v
    }
    return ''
  }
  const at: number[] = []
  let node: RNode | undefined
  for (const [i, step] of steps.entries()) {
    const m = STEP.exec(step)
    if (!m) return undefined
    const [, prefix, name, nth] = m
    // (a prefix nothing says the namespace of: the name alone)
    const ns = prefix === undefined ? '' : spaces.get(prefix)
    if (node) scope.push(node)
    const list = node ? node.c : [root]
    let by = node && children.get(node)
    if (!by) {
      by = new Map()
      for (const [k, c] of list.entries()) {
        if (!isNode(c)) continue
        for (const key of ['*', `*\n${local(c.q)}`, `${nsOf(c)}\n${local(c.q)}`]) {
          const same = by.get(key)
          if (same) same.push(k)
          else by.set(key, [k])
        }
      }
      if (node) children.set(node, by)
    }
    const k = by.get(name === '*' ? '*' : `${ns ?? '*'}\n${name}`)?.[Number(nth ?? 1) - 1]
    if (k === undefined) {
      if (!store.props || i !== 1 || i !== steps.length - 1 || attr || (nth && nth !== '1')) return undefined
      return { key: `${store.path}+${ns ?? ''}:${name}`, store, add: { ns, name }, value: '' }
    }
    node = list[k] as RNode
    if (i) at.push(k)
  }
  if (!node) return undefined
  const key = `${store.path}#${at.join('.')}`
  if (attr !== undefined) {
    const own = getAttr(node, attr) ?? (attr.includes(':') ? getAttr(node, attr.slice(attr.indexOf(':') + 1), true) : undefined)
    return own === undefined ? undefined : { key: `${key}@${attr}`, store, at, attr, value: own }
  }
  const value = textOf(node)
  return value === undefined ? undefined : { key, store, at, value: store.props ? value.replace(/_x000[dD]_\n?/g, '\n') : value }
}

/** the way to a node of the tree `root` */
const nodeAt = (root: RNode, at: number[]) => at.reduce((n, k) => n.c[k] as RNode, root)

const TAG = /<!--[^]*?-->|<!\[CDATA\[[^]*?\]\]>|<(\/?)((?:[\w.-]+:)?)sdt(?=[\s>])(?:"[^"]*"|'[^']*'|[^"'>])*>/g

/** the controls of `xml` that are bound and of plain text, in document order; none inside another */
function controls(xml: string): { from: number; to: number; node: RNode }[] {
  if (!xml.includes('dataBinding')) return []
  const spans: { from: number; to: number }[] = []
  const open: { from: number; to: number }[] = []
  for (const m of xml.matchAll(TAG)) {
    if (m[2] === undefined) continue
    if (m[1]) {
      const s = open.pop()
      if (s) s.to = m.index + m[0].length
    } else {
      const s = { from: m.index, to: 0 }
      spans.push(s)
      open.push(s)
    }
  }
  const out: { from: number; to: number; node: RNode }[] = []
  let done = 0
  for (const { from, to } of spans) {
    if (!to || from < done) continue
    const own = xml.slice(from, to)
    // (looked for in the control itself: one without a content would have all the rest gone through)
    const pr = own.slice(0, Math.max(0, own.indexOf('sdtContent')))
    if (!pr.includes('dataBinding') || !/<(?:[\w.-]+:)?text(?=[\s/>])/.test(pr)) continue
    const node = rootEl(parseRaw(own))
    const props = kidOf(node, 'sdtPr')
    if (!node || !kidOf(props, 'dataBinding') || !kidOf(props, 'text')) continue
    out.push({ from, to, node })
    done = to
  }
  return out
}

const GONE = new Set(['del', 'moveFrom'])
const CHARS: Record<string, string> = { tab: '\t', ptab: '\t', br: '\n', cr: '\n', noBreakHyphen: '\u2011', softHyphen: '\u00AD' }
/** what a control of plain text does not hold: its text is not one value then */
const MORE = new Set(['drawing', 'pict', 'object', 'fldChar', 'fldSimple', 'tbl', 'sdt', 'oMath', 'oMathPara', 'AlternateContent', 'ruby', 'footnoteReference', 'endnoteReference', 'sym'])

/** the text a control shows; undefined: it holds more than text */
function shownIn(control: RNode): string | undefined {
  let text = ''
  let paras = 0
  const walk = (n: RNode): boolean =>
    kidsOf(n).every((c) => {
      const name = local(c.q)
      if (MORE.has(name)) return false
      if (GONE.has(name) || name === 'rPr' || name === 'pPr') return true
      if (name === 't') text += textContent(c)
      else if (local(n.q) === 'r' && CHARS[name]) text += CHARS[name]
      else {
        if (name === 'p' && paras++) text += '\n'
        return walk(c)
      }
      return true
    })
  const content = kidOf(control, 'sdtContent')
  return !content || !walk(content) ? undefined : isPrompt(control) ? '' : text
}

/** the control has come with a tracked insertion: nothing in it was there before (one that was, and is typed over, keeps its text as deleted) */
const inserted = (control: RNode) => {
  const texts = collect(control, 't')
  return texts.length > 0 && !collect(control, 'delText').length && texts.length === collect(control, 'ins').reduce((n, x) => n + collect(x, 't').length, 0)
}

/** the control shows its prompt, not a value */
const isPrompt = (control: RNode) => {
  const mark = kidOf(kidOf(control, 'sdtPr'), 'showingPlcHdr')
  return !!mark && !/^(0|false|off)$/.test(getAttr(mark, 'val', true) ?? '')
}

/** what a link, an insertion or a tag is: the text of a control can stand inside one */
const AROUND = new Set(['hyperlink', 'ins', 'moveTo', 'smartTag', 'customXml'])

const collect = (n: RNode, name: string, out: RNode[] = []): RNode[] => {
  for (const c of kidsOf(n)) {
    if (local(c.q) === name) out.push(c)
    else collect(c, name, out)
  }
  return out
}
const parentOf = (n: RNode, of: RNode): RNode | undefined => {
  if (n.c.includes(of)) return n
  for (const c of kidsOf(n)) {
    const found = parentOf(c, of)
    if (found) return found
  }
  return undefined
}

/** puts `text` in the place of what the control holds, in the look of its first run; false: it has no place for it */
function show(control: RNode, text: string): boolean {
  const content = kidOf(control, 'sdtContent')!
  const pr = kidOf(control, 'sdtPr')!
  const paras = collect(content, 'p')
  if (!paras.length && kidsOf(content).some((c) => local(c.q) === 'tc' || local(c.q) === 'tr')) return false
  // (a control around a cell or a row has its paragraphs in the cell; around several cells it is no single value)
  const home = paras.length ? parentOf(content, paras[0])! : content
  if (paras.some((p) => !home.c.includes(p))) return false
  let holder = paras[0] ?? content
  const prompt = isPrompt(control)
  const look = prompt ? kidOf(pr, 'rPr') : kidOf(collect(holder, 'r').find((r) => kidOf(r, 't')) ?? kidsOf(holder, 'r')[0], 'rPr')
  if (prompt) removeKids(pr, 'showingPlcHdr')
  const W = prefixOf(content.q)
  const run = el(`${W}r`, {}, [...(look ? [clone(look)] : []), ...parseRaw(textContentXml(text, W))])
  const kept = (n: RNode['c'][number]) => isNode(n) && (local(n.q) === 'pPr' || /Range(Start|End)$|^bookmark(Start|End)$/.test(local(n.q)))
  // (all of it in one link: the link stays around it)
  for (;;) {
    const inner = holder.c.filter((c) => !kept(c) && (isNode(c) || !!textContent(c).trim()))
    const only = inner.length === 1 ? inner[0] : undefined
    if (prompt || !isNode(only) || !AROUND.has(local(only.q))) break
    holder = only
  }
  const first = holder.c.findIndex((c) => !kept(c))
  const before = first < 0 ? holder.c : holder.c.slice(0, first)
  holder.c = [...before, run, ...holder.c.slice(before.length).filter(kept)]
  holder.self = false
  content.self = false
  const others = new Set(paras.slice(1))
  home.c = home.c.filter((c) => !others.has(c as RNode))
  return true
}

const isOneLine = (control: RNode) => !/^(1|true|on)$/.test(getAttr(kidOf(kidOf(control, 'sdtPr'), 'text')!, 'multiLine', true) ?? '')
/** `text` as a control shows it: one of one line has a line break as a space */
const asShown = (control: RNode, text: string) => (isOneLine(control) ? text.replace(/\n/g, ' ') : text)
const same = (control: RNode, a: string, b: string) => a === b || asShown(control, a) === asShown(control, b)

/** How much is put in controls: a file, a part or an item read again counts once. */
class Room {
  private used = new Map<string | number, number>()
  private all = 0
  begin(key: string | number) {
    this.all -= this.used.get(key) ?? 0
    this.used.delete(key)
  }
  take(key: string | number, text: string): boolean {
    // (a line break and a tab are elements)
    const n = text.length + 30 * (text.match(/[\n\t]/g)?.length ?? 0)
    if (this.all + n > FILLED_MAX) return false
    this.all += n
    this.used.set(key, (this.used.get(key) ?? 0) + n)
    return true
  }
}

/** says of a control the save writes which one of the file it is: `BoundText.save` tells by it that one was split, and takes it out */
export const markBound = (binding: RNode, name: string) => void (binding.a = ` oe-of="${name}"${binding.a}`)
const MARK = /(<(?:[\w.-]+:)?dataBinding) oe-of="[\d.]+"/g

type Texts = Map<string, Set<string>>
const put = (texts: Texts, key: string, text: string) => {
  const has = texts.get(key)
  if (has) has.add(text)
  else texts.set(key, new Set([text]))
}

export class BoundText {
  /** the texts the controls of the body showed as opened, by their places: another one was typed */
  private opened: Texts = new Map()
  /** the same of the parts beside it that were edited, as the file has them */
  private had = new Map<string, Texts>()

  /** the places found so far, by what the controls say of them (each save asks for them again) */
  private places = new Map<string, Place | undefined>()

  private body = new Room()
  private parts = new Room()

  private constructor(private stores: Store[]) {}

  /** the parts of a document that hold such values */
  static async read(pkg: OpcPackage, rels: Rels): Promise<BoundText | undefined> {
    const stores: Store[] = []
    let left = ALL_MAX
    const add = async (path: string, more: Omit<Store, 'path' | 'text'>) => {
      const text = pkg.has(path) ? await pkg.text(path).catch(() => '') : ''
      if (!text || text.length > PART_MAX || (left -= text.length) < 0) return
      stores.push({ path, text, ...more })
    }
    try {
      const top = await pkg.rels('')
      const core = relOfType(top, 'core-properties')
      const app = relOfType(top, 'extended-properties')
      if (core && !core.external) await add(core.target, { id: CORE_ID, props: true })
      if (app && !app.external) await add(app.target, { id: APP_ID, props: true })
      for (const r of relsOfType(rels, 'customXml')) {
        if (r.external || left < 0) continue
        const about = relOfType(await pkg.rels(r.target), 'customXmlProps')
        const said = about && !about.external && pkg.has(about.target) ? rootEl(parseRaw(await pkg.text(about.target))) : undefined
        await add(r.target, { id: said && getAttr(said, 'itemID', true)?.toUpperCase() })
      }
    } catch (e) {
      console.warn('[office-engine] bound values not read:', (e as Error).message)
    }
    return stores.length ? new BoundText(stores) : undefined
  }

  private placeOf(control: RNode): Place | undefined {
    const b = kidOf(kidOf(control, 'sdtPr'), 'dataBinding')!
    const xpath = getAttr(b, 'xpath', true)
    if (!xpath) return undefined
    const id = getAttr(b, 'storeItemID', true)?.toUpperCase()
    const mappings = getAttr(b, 'prefixMappings', true) ?? ''
    const key = JSON.stringify([id, xpath, mappings])
    if (this.places.has(key)) return this.places.get(key)
    let place: Place | undefined
    for (const s of this.stores) if ((!id || s.id === id) && (place = follow(s, xpath, mappings))) break
    this.places.set(key, place)
    return place
  }

  /** goes through the bound controls of `xml`, `was`: what one shows (undefined: more than text); `fn`: whether it changed the control */
  private each(xml: string, fn: (control: RNode, place: Place, was: string | undefined) => boolean): string {
    let out = ''
    let done = 0
    for (const { from, to, node } of controls(xml)) {
      const place = this.placeOf(node)
      if (!place || !fn(node, place, shownIn(node))) continue
      out += xml.slice(done, from) + serialize(node)
      done = to
    }
    return done ? out + xml.slice(done) : xml
  }

  /** shows `value` in a control that shows another text; an empty value leaves the text there is */
  private set(control: RNode, value: string, was: string, room: Room, key: string | number): string | undefined {
    const text = asShown(control, value.replace(/\r\n?/g, '\n'))
    return text && !same(control, text, was) && room.take(key, text) && show(control, text) ? text : undefined
  }

  /** Item `index` of the body with each bound control showing its value. */
  item(xml: string, index: number): string {
    this.body.begin(index)
    return this.each(xml, (control, place, was) => {
      if (was === undefined) return false
      const now = this.set(control, place.value, was, this.body, index)
      put(this.opened, place.key, now ?? was)
      return now !== undefined
    })
  }

  /**
   * A header, a footer or the notes with each bound control showing its value; undefined: as they are. In one that was
   * edited, a control with another text than the file has there shows what was typed.
   */
  async part(pkg: OpcPackage, path: string): Promise<string | undefined> {
    if (!pkg.has(path)) return undefined
    const xml = await pkg.text(path)
    const had = await this.textsOf(pkg, path)
    this.parts.begin(path)
    const now = this.each(xml, (control, place, was) => was !== undefined && (!had || !!had.get(place.key)?.has(was)) && this.set(control, place.value, was, this.parts, path) !== undefined)
    return now === xml ? undefined : now
  }

  /** the texts the file has in the bound controls of a part that was edited; undefined: it was not */
  private async textsOf(pkg: OpcPackage, path: string): Promise<Texts | undefined> {
    if (pkg.changed(path) === undefined || !pkg.zip.has(path)) return undefined
    let had = this.had.get(path)
    if (!had) {
      const texts: Texts = (had = new Map())
      this.each(plainXml(await pkg.zip.text(path)), (_, place, was) => (was !== undefined && put(texts, place.key, was), false))
      this.had.set(path, had)
    }
    return had
  }

  /**
   * Writes what was typed in the controls to their places, and shows it in the others bound to them. A control that
   * holds another text of its own keeps it and is bound no more: the second half of one split by Enter, or one that got
   * another text than the first. Else that text would be gone, here or where the file is opened next. `tracked`: the
   * document takes tracked changes only. One split there is bound no more in both halves, nor is a copy of a part of one:
   * nothing was typed, and the other controls would show half of the value when the split or the copy is rejected.
   */
  async save(pkg: OpcPackage, mainPath: string, tracked = false): Promise<void> {
    const marked = await pkg.text(mainPath)
    const body = marked.replace(MARK, '$1')
    if (body !== marked) pkg.setPart(mainPath, body)
    const typed = new Map<string, Place>()
    /** by part, the controls to be bound no more: the how manieth they are */
    const loose = new Map<string, Set<number>>()
    const look = (path: string, xml: string, own: (place: Place, text: string) => boolean) => {
      const firsts = new Map<string, string | undefined>()
      const split = new Set(tracked ? [...xml.matchAll(/ oe-of="([\d.]+)"/g)].map((m) => m[1]).filter((m, i, all) => all.indexOf(m) !== i) : [])
      let i = -1
      this.each(xml, (control, place, text) => {
        i++
        const of = getAttr(kidOf(kidOf(control, 'sdtPr'), 'dataBinding')!, 'oe-of')
        const again = of !== undefined && firsts.has(of)
        if (of !== undefined && !again) firsts.set(of, text)
        if ((of !== undefined && split.has(of)) || (tracked && text !== undefined && place.value && own(place, text) && inserted(control))) {
          if (!loose.has(path)) loose.set(path, new Set())
          loose.get(path)!.add(i)
          return false
        }
        if (text === undefined) return false
        const first = again ? firsts.get(of) : undefined
        const known = typed.get(place.key)
        const mine = own(place, text)
        if (again ? first === undefined || !same(control, first, text) : mine && known && !same(control, known.value, text)) {
          if (!loose.has(path)) loose.set(path, new Set())
          loose.get(path)!.add(i)
        } else if (mine && !known) typed.set(place.key, { ...place, value: asShown(control, text) })
        return false
      })
    }
    look(mainPath, marked, (place, text) => !(this.opened.get(place.key)?.has(text) ?? true))
    const others = [...new Set([...(await pkg.rels(mainPath)).values()].flatMap((r) => (!r.external && PARTS.test(r.type) && pkg.has(r.target) ? [r.target] : [])))]
    for (const path of others) {
      const had = await this.textsOf(pkg, path)
      if (had) look(path, await pkg.text(path), (place, text) => text !== place.value && !(had.get(place.key)?.has(text) ?? true))
    }
    if (!typed.size && !loose.size) return
    const roots = new Map<Store, { nodes: ReturnType<typeof parseRaw>; root: RNode }>()
    // (those added go behind the rest: the ways to the others stay)
    for (const p of typed.values()) {
      let x = roots.get(p.store)
      if (!x) {
        const nodes = parseRaw(p.store.text)
        roots.set(p.store, (x = { nodes, root: rootEl(nodes)! }))
      }
      if (p.add) {
        const { ns, name } = p.add
        const prefix = [...x.root.a.matchAll(/xmlns:([^\s=]+)\s*=\s*["']([^"']*)["']/g)].find((m) => m[2] === ns)?.[1]
        const plain = !ns || xmlns(x.root, '') === ns
        x.root.c.push(el(plain ? name : `${prefix ?? 'v'}:${name}`, plain || prefix ? {} : { 'xmlns:v': ns }, [escText(p.value)]))
        x.root.self = false
        continue
      }
      const node = nodeAt(x.root, p.at!)
      if (p.attr !== undefined) setAttr(node, getAttr(node, p.attr) !== undefined ? p.attr : p.attr.slice(p.attr.indexOf(':') + 1), p.value)
      else {
        node.c = p.value ? [escText(p.value)] : []
        node.a = node.a.replace(/\s+[\w.-]+:nil\s*=\s*(?:"[^"]*"|'[^']*')/, '')
        node.self = !p.value
      }
    }
    for (const [store, { nodes }] of roots) pkg.setPart(store.path, serialize(nodes))
    const room = new Room()
    for (const path of [mainPath, ...others]) {
      const xml = await pkg.text(path)
      let i = -1
      const now = this.each(xml, (control, place, was) => {
        if (loose.get(path)?.has(++i)) {
          removeKids(kidOf(control, 'sdtPr')!, 'dataBinding')
          return true
        }
        const value = typed.get(place.key)?.value
        return value !== undefined && was !== undefined && this.set(control, value, was, room, path) !== undefined
      })
      if (now !== xml) pkg.setPart(path, now)
    }
  }
}
