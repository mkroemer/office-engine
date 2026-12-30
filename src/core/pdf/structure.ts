/**
 * The structure tree of a tagged PDF (ISO 32000-1, 14.7 and 14.8): the marked content of each page as its items name
 * their nodes (`DrawItem.tag`), the annotations of links, and the tree written from them. A node with no content on the
 * pages written is left out; a table with content keeps all its rows and cells, the empty ones too.
 */
import type { TagNode } from '../draw/types'

type Kid = TagNode | { page: number; ref: number; mcid: number } | { page: number; ref: number; annot: number }

/** the marked content of one page: what is open in its content stream */
export interface Marks {
  /**
   * What is drawn next is content of `node` (null: an artifact). `close`: only ends what is open, before an operator
   * that a marked sequence must not cross
   */
  mark(ops: string[], node: TagNode | null, close?: boolean): void
}

export class Structure {
  /** of each node with content of its own, that content in reading order */
  private content = new Map<TagNode, Kid[]>()
  /** of each page, the node of each of its marked sequences */
  private pages: TagNode[][] = []
  /** the node of each link annotation */
  private links: TagNode[] = []
  private attached = new Set<TagNode>()
  /** of figures that draw nothing, their box in the page's space */
  private boxes = new Map<TagNode, string>()

  page(index: number, ref: number): Marks {
    const nodes: TagNode[] = (this.pages[index] = [])
    let open: TagNode | null | undefined
    return {
      mark: (ops, node, close) => {
        if (!close && open === node) return
        if (open !== undefined) ops.push('EMC')
        open = undefined
        if (close) return
        open = node
        if (!node) return void ops.push('/Artifact BMC')
        const mcid = nodes.push(node) - 1
        this.kids(node).push({ page: index, ref, mcid })
        ops.push(`/${node.role} <</MCID ${mcid}>> BDC`)
      },
    }
  }

  box(node: TagNode, box: string) {
    this.boxes.set(node, box)
  }

  /** puts a link annotation into its node: its number among the annotations */
  link(node: TagNode, annot: number, page: number, ref: number): number {
    this.kids(node).push({ page, ref, annot })
    return this.links.push(node) - 1
  }

  /** the content of `node`, which takes its place in its parent's when this is its first */
  private kids(node: TagNode): Kid[] {
    let kids = this.content.get(node)
    if (!kids) this.content.set(node, (kids = []))
    for (let n: TagNode = node; n.inline && n.in && !this.attached.has(n); n = n.in) {
      this.attached.add(n)
      let up = this.content.get(n.in)
      if (!up) this.content.set(n.in, (up = []))
      up.push(n)
    }
    return kids
  }

  /** writes the tree; `pages`: how many pages the file has. The number of the root object */
  write(pages: number, alloc: () => number, set: (ref: number, body: string) => void, text: (s: string) => string): number {
    let root: TagNode | undefined = this.pages.find((p) => p?.length)?.[0]
    while (root?.in) root = root.in
    const full = new Map<TagNode, boolean>()
    const has = (n: TagNode): boolean => {
      let v = full.get(n)
      if (v === undefined) full.set(n, (v = !!this.content.get(n)?.length || !!n.kids?.map(has).includes(true)))
      return v
    }
    const top = alloc()
    const tree = alloc()
    const refs = new Map<TagNode, number>()
    const refOf = (n: TagNode) => {
      let r = refs.get(n)
      if (r === undefined) refs.set(n, (r = alloc()))
      return r
    }
    const todo: { node: TagNode; parent: number; table: boolean }[] = root && has(root) ? [{ node: root, parent: top, table: false }] : []
    for (let i = 0; i < todo.length; i++) {
      const { node, parent, table } = todo[i]
      const ref = refOf(node)
      const own = this.content.get(node)
      // (a table's rows and cells stay, empty or not: the cells' places are what its columns are read by)
      const inTable = table || node.role === 'Table'
      const kids: Kid[] = own ?? (node.kids ?? []).filter((k) => has(k) || (inTable && (k.role === 'TR' || k.role === 'TH' || k.role === 'TD')))
      const first = kids.find((k): k is Exclude<Kid, TagNode> => 'page' in k)
      const K = kids.map((k) => {
        if ('role' in k) {
          todo.push({ node: k, parent: ref, table: inTable })
          return `${refOf(k)} 0 R`
        }
        if ('annot' in k) return `<</Type/OBJR/Obj ${k.annot} 0 R/Pg ${k.ref} 0 R>>`
        return k.page === first!.page ? String(k.mcid) : `<</Type/MCR/Pg ${k.ref} 0 R/MCID ${k.mcid}>>`
      })
      const [cols, rows] = node.span ?? [1, 1]
      const cell = node.role === 'TH' || (node.role === 'TD' && node.span)
      const box = this.boxes.get(node)
      const attrs = cell ? `/A<</O/Table${node.role === 'TH' ? '/Scope/Column' : ''}${cols > 1 ? `/ColSpan ${cols}` : ''}${rows > 1 ? `/RowSpan ${rows}` : ''}>>` : box ? `/A<</O/Layout/BBox[${box}]>>` : ''
      set(ref, `<</S/${node.role}/P ${parent} 0 R${first ? `/Pg ${first.ref} 0 R` : ''}/K[${K.join(' ')}]${attrs}${node.alt ? `/Alt ${text(node.alt)}` : ''}${node.lang ? `/Lang ${text(node.lang)}` : ''}>>`)
    }
    const nums: string[] = []
    for (let p = 0; p < pages; p++) nums.push(`${p}[${(this.pages[p] ?? []).map((n) => `${refOf(n)} 0 R`).join(' ')}]`)
    this.links.forEach((n, i) => nums.push(`${pages + i} ${refOf(n)} 0 R`))
    set(tree, `<</Nums[${nums.join(' ')}]>>`)
    set(top, `<</Type/StructTreeRoot${root && refs.has(root) ? `/K ${refs.get(root)} 0 R` : ''}/ParentTree ${tree} 0 R/ParentTreeNextKey ${pages + this.links.length}>>`)
    return top
  }
}
