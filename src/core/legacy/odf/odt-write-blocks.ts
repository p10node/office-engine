/**
 * A flow of blocks (the body, a table cell) of the edited document → the content of the source element it was read
 * from. Every paragraph and table of the source is a leaf with the elements around it (sections, indexes, lists and
 * their items); the blocks of the edited document are matched to the leaves by their marks, given such a path, and
 * written one after the other. Between two blocks that follow each other as they did, the source is copied as it is.
 */
import { escAttr, getAttr, parseRaw, rootEl, serialize, setAttr, type RNode } from '../../raw'
import { isEl, type ONode } from './common'

/** a paragraph or table of the edited document */
export interface Block {
  node: RNode
  table: boolean
  /** the element it is marked with (undefined: none, 0: not one of the file) */
  id?: number
  /** numbered or bulleted (not a heading of the outline) */
  num?: Num
  /** nothing in it */
  empty: boolean
  /** what it holds is elsewhere in the file (a drawing beside the paragraphs) */
  beside?: boolean
  /** the last one of a section: what follows is in the next one */
  ends?: boolean
}

/** the list a paragraph stands in */
export interface ListAt {
  style?: string
  level: number
}

export interface Num {
  id: string
  level: number
}

/** what the flow writer needs of the document writer */
export interface BlockHost {
  /** the id a paragraph or table was marked with */
  known(n: ONode): number | undefined
  tag(n: ONode): string
  /** the source from one place to another (offsets as `span` gives them) */
  text(from: number, to: number): string
  span(n: ONode): { s: number; open: number; close: number; e: number }
  copied(xml: string): string
  /** the list a paragraph of the source was numbered in */
  numOf(id: number): Num | undefined
  /** whether a block is the element it is marked with (else it is a copy of it, or the other half of a split one) */
  owns(b: Block): boolean
  /** writes a block; `master`: the page style it starts, which stood on a block before it that is gone ('': none, a block before it starts it now); `list`: the list it is put into */
  write(b: Block, master: string | undefined, list: ListAt | undefined): string
  /** the page style a block of the source starts */
  masterOf(n: ONode): string | undefined
  /** what stands beside the blocks of the flow (`blocks`: those there now), as it is now (undefined: a drawing that was deleted) */
  aside(n: ONode, blocks: Block[]): string | undefined
  /** the drawings the blocks show that stood beside those of another cell (cells that were merged) */
  strays(root: ONode, blocks: Block[]): string
  /** which of the blocks shows something that stands beside them */
  showing(blocks: Block[]): (n: ONode) => number | undefined
  /** the text:style-name of the lists with a numbering id (undefined: none) */
  listStyle(num: string): string | undefined
  /** where a numbering starts at a level; undefined when that is where its list style does, unless `always` */
  startOf(num: Num, always: boolean): number | undefined
  /** the xml:id of a list element, when it has one */
  listId(tag: string): string | undefined
  /** whether the flow being written is a cell's */
  readonly inCell: boolean
  newId(): string
  /** the list elements numbered with an id so far, latest last: numbering goes on from there */
  readonly numbered: Map<string, Cont>
}

/** an element around blocks: one of the source, or a new one */
export interface Cont {
  node?: ONode
  kind: 'list' | 'item' | 'box'
  tag: string
  /** a list: its style, and the numberings its own items show */
  style?: string
  nums?: Set<string>
  /** how often it was opened */
  opened: number
  /** its tag is not the source's any more */
  changed: boolean
  /** items with a number so far (a list) */
  count: number
  /** its flow is written: its tag is not changed any more */
  done?: boolean
}

interface Leaf {
  node: ONode
  path: ONode[]
  /** a paragraph or table; else something that is kept as it is */
  id?: number
}

const LISTS = new Set(['text:list', 'text:numbered-paragraph'])
const ITEMS = new Set(['text:list-item', 'text:list-header'])
/** what a document's text begins with: no paragraph goes before it (ODF 1.3 part 3, 3.4) */
const PRELUDE = new Set([
  'office:forms',
  'text:tracked-changes',
  'text:variable-decls',
  'text:sequence-decls',
  'text:user-field-decls',
  'text:dde-connection-decls',
  'text:alphabetical-index-auto-mark-file',
  'table:calculation-settings',
  'table:content-validations',
  'table:label-ranges',
])
/** the same for a cell */
const CELL_PRELUDE = new Set(['table:cell-range-source', 'office:annotation', 'table:detective'])

function leavesOf(host: BlockHost, root: ONode): Leaf[] {
  const out: Leaf[] = []
  /** whether there is a block in an element that was read from it */
  const holds = (n: ONode): boolean => n.kids.some((k) => isEl(k) && (isBlock(k) ? host.known(k) !== undefined : holds(k)))
  const walk = (n: ONode, path: ONode[]) => {
    for (const k of n.kids) {
      if (!isEl(k)) continue
      if (isBlock(k)) out.push({ node: k, path, id: host.known(k) })
      else if (holds(k)) walk(k, [...path, k])
      else out.push({ node: k, path })
    }
  }
  walk(root, [])
  return out
}

const isBlock = (n: ONode) => n.name === 'text:p' || n.name === 'text:h' || n.name === 'table:table'

/** the longest run of `at` (positions, -1: none) that goes up: the indexes of its members */
function rising(at: number[]): Set<number> {
  const tails: number[] = []
  const prev = new Array<number>(at.length).fill(-1)
  at.forEach((v, i) => {
    if (v < 0) return
    let lo = 0
    let hi = tails.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (at[tails[mid]] < v) lo = mid + 1
      else hi = mid
    }
    if (lo) prev[i] = tails[lo - 1]
    tails[lo] = i
  })
  const out = new Set<number>()
  for (let i = tails.length ? tails[tails.length - 1] : -1; i >= 0; i = prev[i]) out.add(i)
  return out
}

/** a start tag with some attributes set (undefined: removed) */
export const patched = (tag: string, attrs: Record<string, string | undefined>): string => {
  const n = rootEl(parseRaw(tag.replace(/>$/, '/>')))!
  for (const [k, v] of Object.entries(attrs)) setAttr(n, k, v)
  return serialize(n).replace(/\/>$/, '>')
}
const attrOf = (tag: string, name: string): string | undefined => getAttr(rootEl(parseRaw(tag.replace(/>$/, '/>')))!, name)
const nameOf = (tag: string) => /^<([^\s/>]+)/.exec(tag)![1]

/** a paragraph that is numbered by itself, with others of its text:list-id */
const isSingle = (c: Cont) => nameOf(c.tag) === 'text:numbered-paragraph'
const lastOf = (path: Cont[], kind: Cont['kind']): Cont | undefined => path.filter((c) => c.kind === kind).pop()

/** the blocks without the paragraphs the file does not have (between tables, at the end of a cell), while they are as they were made */
export const ofFile = (blocks: Block[]): Block[] =>
  blocks.filter((b, i) => {
    if (b.id !== 0) return true
    let from = i
    while (from > 0 && blocks[from - 1].id === 0) from--
    let to = i
    while (to + 1 < blocks.length && blocks[to + 1].id === 0) to++
    const run = blocks.slice(from, to + 1)
    return run.some((x) => !x.empty) || run.length > Math.max(1, run.filter((x) => x.beside).length)
  })

/** the content of `root` with the blocks it holds now; `copy`: for a cell that is one more of it (a row that repeats) */
export function writeFlow(host: BlockHost, root: ONode, all: Block[], copy = false): string {
  const blocks = ofFile(all)
  const copied = (xml: string) => (copy ? host.copied(xml) : xml)
  const leaves = leavesOf(host, root)
  const leafAt = new Map<number, number>()
  leaves.forEach((l, i) => l.id !== undefined && leafAt.set(l.id, i))

  // the leaf each block is now (cells that repeat are one in the file: the block that is a paragraph's may be in another)
  const holder = new Map<number, Block>()
  for (const b of blocks) if (b.id && (host.owns(b) || (host.inCell && !holder.has(b.id)))) holder.set(b.id, b)
  const at = blocks.map((b) => (b.id && holder.get(b.id) === b ? (leafAt.get(b.id) ?? -1) : -1))
  const alive = new Set(at)
  const inPlace = rising(at)
  const matched = blocks.map((_, j) => (inPlace.has(j) ? at[j] : -1))

  // ---- the elements around each block
  const conts = new Map<ONode, Cont>()
  const contOf = (n: ONode, parent?: Cont): Cont => {
    let c = conts.get(n)
    if (!c) {
      const kind = LISTS.has(n.name) ? 'list' : ITEMS.has(n.name) ? 'item' : 'box'
      c = { node: n, kind, tag: copied(host.tag(n)), opened: 0, changed: false, count: 0 }
      if (kind === 'list') {
        c.style = n.attrs['text:style-name'] ?? parent?.style
        c.nums = new Set()
      }
      conts.set(n, c)
    }
    return c
  }
  const pathOf = (l: Leaf): Cont[] => {
    const out: Cont[] = []
    for (const n of l.path) out.push(contOf(n, lastOf(out, 'list')))
    return out
  }
  const paths = leaves.map(pathOf)
  leaves.forEach((l, i) => {
    const num = l.id === undefined ? undefined : host.numOf(l.id)
    if (num) lastOf(paths[i], 'list')?.nums!.add(num.id)
  })
  const outer = (p: Cont[]) => {
    const k = p.findIndex((c) => c.kind === 'list')
    return k < 0 ? p : p.slice(0, k)
  }
  const starts = (a: Cont[], b: Cont[]) => b.every((c, i) => a[i] === c)
  const newItem = (): Cont => ({ kind: 'item', tag: '<text:list-item>', opened: 0, changed: true, count: 0 })
  const newList = (num: Num, inside: Cont | undefined): Cont => {
    const style = host.listStyle(num.id)
    return { kind: 'list', tag: style !== undefined && style !== inside?.style ? `<text:list text:style-name="${escAttr(style)}">` : '<text:list>', style: style ?? inside?.style, nums: new Set([num.id]), opened: 0, changed: true, count: 0 }
  }
  /** the text:list-id of the paragraphs that are numbered by themselves, by their numbering */
  const singles = new Map<string, string>()
  for (const c of conts.values()) {
    const id = isSingle(c) ? c.node!.attrs['text:list-id'] : undefined
    if (id !== undefined) for (const n of c.nums!) singles.set(n, id)
  }
  const newSingle = (num: Num, id: string): Cont => {
    const style = host.listStyle(num.id)
    const tag = `<text:numbered-paragraph text:list-id="${escAttr(id)}" text:level="${num.level + 1}"${style === undefined ? '' : ` text:style-name="${escAttr(style)}"`}>`
    return { kind: 'list', tag, style, nums: new Set([num.id]), opened: 0, changed: true, count: 0 }
  }
  /** the place of a numbered paragraph next to a block with the path `p`, `ahead` of it or after it (undefined: not in its list) */
  const beside = (num: Num, p: Cont[], ahead = false): Cont[] | undefined => {
    const lists = p.map((c, i) => (c.kind === 'list' ? i : -1)).filter((i) => i >= 0)
    if (!lists.length || !lists.some((i) => p[i].nums!.has(num.id)) || p.some(isSingle)) return undefined
    const l = num.level
    if (l < lists.length && p[lists[l]].nums!.has(num.id)) return [...p.slice(0, lists[l] + 1), newItem()]
    if (l === 0) return undefined
    // (not in the item of a block after it: that one would not be the first in its item any more, and show no number)
    const out = l < lists.length ? p.slice(0, lists[l]) : ahead ? [...p.slice(0, lists[lists.length - 1] + 1), newItem()] : [...p]
    // (a list's last element is an item: without one, the level above has none to go into)
    for (let k = Math.min(l, lists.length); k <= l; k++) out.push(newList(num, lastOf(out, 'list')), newItem())
    return out
  }

  /** whether a block of the source is numbered as it was: it stays in its list */
  const stays = (j: number): boolean => {
    const was = blocks[j].id ? host.numOf(blocks[j].id!) : undefined
    return matched[j] >= 0 && was?.id === blocks[j].num?.id && was?.level === blocks[j].num?.level
  }
  /**
   * from each block on: the next one that stays, and the lowest level and the numbering of those before it (null: not
   * all of one)
   */
  const runs: { to: number; level: number; id?: string | null }[] = new Array(blocks.length + 1)
  runs[blocks.length] = { to: -1, level: Infinity }
  for (let j = blocks.length - 1; j >= 0; j--) {
    const { num } = blocks[j]
    const r = runs[j + 1]
    runs[j] = stays(j) ? { to: j, level: Infinity } : { to: r.to, level: Math.min(r.level, num?.level ?? 0), id: num && (r.id === undefined || r.id === num.id) ? num.id : null }
  }
  /**
   * `p`, the new place of the numbered block `j`, in the lists the next block that stays is in, where they are of its
   * numbering: in a list of its own beside such a one, each of the two would be numbered from its start.
   */
  const joined = (j: number, p: Cont[]): Cont[] => {
    const num = blocks[j].num!
    // (down to the level the blocks between them leave open)
    const { to, id, level: low } = runs[j + 1]
    if (to < 0 || (id !== undefined && id !== num.id)) return p
    const level = Math.min(num.level, low)
    const next = paths[matched[to]]
    const own = p.findIndex((c) => !c.node)
    const from = own < 0 ? p.length : own
    if (!p.slice(0, from).every((c, i) => next[i] === c)) return p
    let at = p.slice(0, from).filter((c) => c.kind === 'list').length - 1
    let end = -1
    for (let i = from; i < next.length && at < level; i++) {
      const c = next[i]
      if (c.kind === 'box' || isSingle(c)) break
      if (c.kind !== 'list') continue
      if (!c.nums!.has(num.id)) break
      at++
      end = i
    }
    if (end < 0) return p
    const out = [...next.slice(0, end + 1), newItem()]
    for (; at < num.level; at++) out.push(newList(num, lastOf(out, 'list')), newItem())
    return out
  }

  const place: Cont[][] = []
  const master: (string | undefined)[] = []
  let before = -1
  for (let j = 0; j < blocks.length; j++) {
    const b = blocks[j]
    const prev = j ? place[j - 1] : undefined
    let next = j
    while (next < blocks.length && matched[next] < 0) next++
    const nextPath = next < blocks.length ? paths[matched[next]] : undefined
    const home = b.id ? leafAt.get(b.id) : undefined
    const leaf = matched[j]
    // around what is new: as around the block it was made from, else the one before it
    const prevOuter = prev && outer(prev)
    const nextOuter = nextPath && outer(nextPath)
    const ended = j > 0 && !!blocks[j - 1].ends
    // (a block put after the end of a section is where the next one is)
    const section = ended && leaf < 0 ? (nextOuter ?? []).slice(0, (nextOuter ?? []).map((c) => c.node?.name).lastIndexOf('text:section') + 1) : undefined
    const base = leaf >= 0 ? outer(paths[leaf]) : home !== undefined && home === matched[next] && next !== j && nextOuter ? nextOuter : (section ?? prevOuter ?? nextOuter ?? [])
    const was = b.id ? host.numOf(b.id) : undefined
    let p: Cont[] | undefined
    if (stays(j)) p = paths[leaf]
    else if (b.num && singles.has(b.num.id)) p = [...base, newSingle(b.num, singles.get(b.num.id)!)]
    else if (b.num) {
      if (prev && starts(prev, base)) p = beside(b.num, prev)
      if (!p && nextPath && starts(nextPath, base) && !prev?.includes(nextPath[base.length])) p = beside(b.num, nextPath, next > j)
      if (!p) {
        p = [...base]
        for (let l = 0; l <= b.num.level; l++) p.push(newList(b.num, lastOf(p, 'list')), newItem())
      }
      p = joined(j, p)
    } else if (home !== undefined && !was && paths[home].length > base.length) {
      // a paragraph of a list item without a number of its own goes on in the item
      const item = lastOf(paths[home], 'item')
      p = item && [prev, nextPath].some((x) => x?.includes(item)) ? paths[home] : base
    } else p = base
    if (b.num) lastOf(p, 'list')?.nums!.add(b.num.id)
    place.push(p)

    // the page style of blocks deleted before this one goes to it
    let carried: string | undefined
    if (leaf >= 0 || next < blocks.length) {
      const upto = leaf >= 0 ? leaf : matched[next]
      for (let i = before + 1; i < upto; i++) if (leaves[i].id !== undefined && !alive.has(i)) carried = host.masterOf(leaves[i].node) || carried
      if (leaf >= 0 && host.masterOf(leaves[leaf].node) !== undefined) carried = undefined
      before = Math.max(before, leaf >= 0 ? leaf : upto - 1)
    }
    if (section && next < blocks.length && carried === undefined && master[next] === undefined) {
      // the page the next block starts, it starts now
      const starts = host.masterOf(leaves[matched[next]].node)
      if (starts) {
        carried = starts
        master[next] = ''
      }
    }
    master[j] ??= carried
  }

  // ---- what is written, in order: the blocks, and between them what the source has there besides
  type Entry = { path: Cont[]; leaf: number; block?: number }
  const used = new Set<Cont>()
  for (const p of place) for (const c of p) used.add(c)
  const entries: Entry[] = []
  let done = 0
  const asides = new Map<number, string>()
  const aside = (i: number, path = paths[i]) => {
    const xml = path.every((c) => used.has(c)) ? host.aside(leaves[i].node, all) : undefined
    if (xml === undefined) return
    asides.set(i, copied(xml))
    entries.push({ path, leaf: i })
  }
  // (a drawing goes before the paragraph that shows it)
  const showing = host.showing(blocks)
  const drawn = new Map<number, number[]>()
  leaves.forEach((l, i) => {
    const j = l.id === undefined ? showing(l.node) : undefined
    if (j !== undefined) drawn.set(j, [...(drawn.get(j) ?? []), i])
  })
  const later = new Set([...drawn.values()].flat())
  const keep = (upto: number) => {
    for (; done < upto; done++) if (leaves[done].id === undefined && !later.has(done)) aside(done)
  }
  const first = host.inCell ? CELL_PRELUDE : PRELUDE
  while (done < leaves.length && !leaves[done].path.length && first.has(leaves[done].node.name)) keep(done + 1)
  blocks.forEach((_, j) => {
    if (matched[j] >= 0) {
      keep(matched[j])
      done = matched[j] + 1
    } else {
      // (put at the start of an element of the source: what that one has before its blocks stays first)
      let next = j
      while (next < blocks.length && matched[next] < 0) next++
      const after = next < blocks.length ? paths[matched[next]] : []
      if (place[j].some((c) => c.kind === 'box' && after.includes(c) && !place[j - 1]?.includes(c))) keep(matched[next])
    }
    for (const i of drawn.get(j) ?? []) aside(i, starts(place[j], paths[i]) ? paths[i] : outer(place[j]))
    entries.push({ path: place[j], leaf: matched[j], block: j })
  })
  keep(leaves.length)
  const strays = host.strays(root, all)
  if (strays) asides.set(-1, strays), entries.push({ path: [], leaf: -1 })

  /** the lists around this table cell: they are not written yet */
  const around = new Set(host.numbered.values())
  // ---- numbers: where a list goes on from another one, and where it starts again
  const seen = new Set<string>()
  /** the list before, unless a table with lists came after it */
  let topBefore: Cont | undefined
  const says = (tag: string, attr: string) => new RegExp(`\\stext:${attr}\\s*=`).test(tag)
  /** the lists that are gone, by their ids: what went on from one goes on from the one that did */
  const gone = new Map<string, string | undefined>()
  for (const c of conts.values()) {
    const id = c.kind === 'list' && !used.has(c) ? host.listId(c.tag) : undefined
    if (id !== undefined) gone.set(id, attrOf(c.tag, 'text:continue-list'))
  }
  const lost = [...conts.values()].some((c) => c.kind === 'list' && !used.has(c))
  if (gone.size)
    for (const c of used) {
      const id = c.kind === 'list' && says(c.tag, 'continue-list') ? attrOf(c.tag, 'text:continue-list') : undefined
      let to = id
      for (let n = gone.size; to !== undefined && gone.has(to); n--) to = n ? gone.get(to) : undefined
      if (to === id) continue
      c.tag = patched(c.tag, { 'text:continue-list': to })
      c.changed = true
    }
  /** the tables, written here: the lists in their cells count too */
  const tables = new Map<number, string>()
  for (const e of entries) {
    if (e.block !== undefined && blocks[e.block].table) {
      const xml = host.write(blocks[e.block], master[e.block], undefined)
      tables.set(e.block, xml)
      if (topBefore && !e.path.includes(topBefore) && xml.includes('<text:list')) topBefore = undefined
    }
    const num = e.block === undefined ? undefined : blocks[e.block].num
    const k = e.path.map((c) => c.kind).lastIndexOf('list')
    if (!num || k < 0) continue
    const top = e.path[e.path.findIndex((c) => c.kind === 'list')]
    const item = e.path[k + 1]
    const from = host.numbered.get(num.id)
    // (these are numbered by an id of their own: text:list-id)
    const single = isSingle(top)
    /** the id of the list to go on from; one of the file is given one only when another list stands between */
    const idOf = (c: Cont): string | undefined => {
      if (host.listId(c.tag) === undefined && !c.done && (!c.node || c !== topBefore)) {
        c.tag = patched(c.tag, { 'xml:id': host.newId() })
        c.changed = true
      }
      return host.listId(c.tag)
    }
    // (a list that is opened again after another one says which it goes on from: `enter`)
    if (from && from === top && topBefore !== top) idOf(top)
    // (one of the file that goes on from the list before it, where a new list is that now)
    const other = says(top.tag, 'continue-numbering') && !!topBefore && topBefore !== from && !topBefore.node
    if (from && from !== top && !single && !isSingle(from) && !top.count && !says(top.tag, 'continue-list') && (other || !says(top.tag, 'continue-numbering'))) {
      const id = idOf(from)
      top.tag = patched(top.tag, id === undefined ? { 'text:continue-numbering': 'true' } : { 'text:continue-list': id, 'text:continue-numbering': undefined })
      top.changed = true
    } else if (!from && !seen.has(num.id) && item && !says(item.tag, 'start-value') && item.tag.startsWith('<text:list-item')) {
      const again = [...host.numbered].some(([n, c]) => c === top && host.listStyle(n) === host.listStyle(num.id))
      const start = host.startOf(num, again)
      if (start !== undefined) {
        item.tag = patched(item.tag, { 'text:start-value': String(start) })
        item.changed = true
      }
    }
    // (what it went on from is gone, and it would go on from one before that)
    if (lost && !from && !single && !top.count && says(top.tag, 'continue-numbering') && !(item && says(item.tag, 'start-value')) && [...host.numbered].some(([n, c]) => !isSingle(c) && host.listStyle(n) === host.listStyle(num.id))) {
      top.tag = patched(top.tag, { 'text:continue-numbering': undefined })
      top.changed = true
    }
    // (a list in a cell is written before what goes on from it)
    if (host.inCell && !single && !top.node && !top.opened && host.listId(top.tag) === undefined) top.tag = patched(top.tag, { 'xml:id': host.newId() })
    seen.add(num.id)
    if (!single) topBefore = top
    top.count++
    host.numbered.set(num.id, top)
  }

  // ---- writing
  const span = host.span(root)
  let out = ''
  let open: Cont[] = []
  let last: Entry | undefined
  const asIs = (e: Entry) => e.leaf >= 0 && e.path.length === paths[e.leaf].length && e.path.every((c, i) => c === paths[e.leaf][i])
  const enter = (c: Cont, top: boolean, bare: boolean): string => {
    c.opened++
    // (an item that begins with a paragraph without a number now shows none)
    if (bare && c.kind === 'item') return '<text:list-header>'
    if (c.opened === 1) return c.tag
    if (c.kind === 'item') return '<text:list-header>'
    // opened again: the list goes on after what came between
    const id = host.listId(c.tag)
    if (c.kind !== 'list' || !top) return host.copied(c.tag)
    return patched(host.copied(c.tag), { 'text:continue-list': id, 'text:continue-numbering': id === undefined ? 'true' : undefined })
  }
  const closing: string[] = []
  const leave = () => {
    open.pop()
    out += closing.pop()!
  }
  /** whether the elements open from the `from`th on are ended by what the source ends them with */
  const asOpened = (from: number) => closing.every((x, i) => i < from || x === `</${nameOf(open[i].tag)}>`)
  for (const e of entries) {
    const next = [...e.path]
    const from = last ? last.leaf : -1
    const bare = e.block !== undefined && !blocks[e.block].num
    // an item that was closed: what follows is in the item open now. So is what would be written as a header (it can only
    // stand before all items of its list), and all that a header of the source holds, but where the source has it so
    const follows = asIs(e) && last && asIs(last) && e.leaf === from + 1
    const header = (c: Cont) => !follows && ((bare && c === next[next.length - 1]) || c.node?.name === 'text:list-header')
    for (let i = 0; i < next.length; i++) {
      if (next[i] === open[i]) continue
      if (next[i].kind === 'item' && open[i]?.kind === 'item' && (next[i].opened || header(next[i]))) {
        next[i] = open[i]
        continue
      }
      break
    }
    let k = 0
    while (k < open.length && k < next.length && open[k] === next[k]) k++
    const straight = asIs(e) && next.every((c, i) => c === e.path[i]) && (last ? asIs(last) && open.every((c, i) => c === last!.path[i]) : true) && e.leaf === from + 1 && next.slice(k).every((c) => !c.changed && !c.opened) && asOpened(k)
    if (straight) {
      const a = last ? host.span(leaves[from].node).e : span.open
      out += copied(host.text(a, host.span(leaves[e.leaf].node).s))
      closing.length = k
      open = next
      for (const c of next.slice(k)) {
        c.opened++
        closing.push(`</${nameOf(c.tag)}>`)
      }
    } else {
      while (open.length > k) leave()
      for (const c of next.slice(k)) {
        const tag = enter(c, !open.some((x) => x.kind === 'list'), bare && c === next[next.length - 1])
        out += tag
        open.push(c)
        closing.push(`</${nameOf(tag)}>`)
      }
    }
    if (e.block === undefined) out += asides.get(e.leaf)
    else if (tables.has(e.block)) out += tables.get(e.block)!
    else {
      const list = lastOf(next, 'list')
      const level = list && isSingle(list) ? Number(attrOf(list.tag, 'text:level') ?? 1) : next.filter((c) => c.kind === 'list').length
      out += host.write(blocks[e.block], master[e.block], list && { style: list.style, level: level - 1 })
    }
    last = { ...e, path: next }
  }
  if (last ? last.leaf === leaves.length - 1 && asIs(last) && asOpened(0) : !leaves.length) out += copied(host.text(last ? host.span(leaves[last.leaf].node).e : span.open, span.close))
  else while (open.length) leave()
  for (const c of host.numbered.values()) if (!around.has(c)) c.done = true
  return out
}
