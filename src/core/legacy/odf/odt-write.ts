/**
 * The DOCX an OpenDocument text document is edited as → the .odt it was opened from, with what was changed.
 *
 * Nothing is noted while the document is edited: the file is converted once more, the DOCX that gives is what the
 * document was, and it is compared with the one it is now (so undo, redo and any number of steps come out right). A
 * paragraph or table that says what it said is copied from content.xml as it stands there; what changed is written
 * again, from the source elements the marks of the converter name (see `OdtRecord`): `odt-write-blocks.ts` puts the
 * blocks into the source's lists and sections, `odt-write-inline.ts` writes the content of a paragraph,
 * `odt-write-table.ts` tables, `odt-write-styles.ts` styles. Every other part of the package is copied. What cannot
 * be written fails with `CannotSave` or is told as a warning, and what was written is looked at again
 * (`odt-check.ts`).
 */
import { readDocxComments, type DocxComments } from '../../docx/comments'
import { hash128Bytes, hexOf } from '../../hash'
import { mimeOf, OpcPackage, type Rels, sameBytes } from '../../opc'
import { escAttr, escText, getAttr, kidOf, kidsOf, local, parseRaw, rootEl, serialize, type RNode } from '../../raw'
import { BlobSource } from '../../source'
import { utf8Declaration } from '../../xml'
import { ZipArchive } from '../../zip'
import { type PartData, rebuildZip, writeZip } from '../../zipwrite'
import { child, children, isEl, OdfPackage, type ONode, parseOdfXml, SourceMap, type Span } from './common'
import { differsAt, unsound } from './odt-check'
import { OdtConverter } from './odt'
import { sniffImage } from './odt-draw'
import { displayName } from './odt-props'
import { OdtRecord } from './odt-record'
import type { OdtStyles, RunCtx } from './odt-styles'
import { type Block, type BlockHost, type Cont, type ListAt, type Num, ofFile, patched, writeFlow } from './odt-write-blocks'
import { around, type Atom, atomKey, atomsOf, CannotSave, drawingId, drawingOf, imageXml, type InlineHost, type Link, redrawn, uncase, writeInline } from './odt-write-inline'
import { attrsOf, markOf, type Patch, paraPatch, type Props, propsKey, propsOf, pts, sameProp, StyleWriter, textPatch } from './odt-write-styles'
import { gridOf, isMade, lookKey, type TableWriteHost, writeTable } from './odt-write-table'

export { CannotSave } from './odt-write-inline'

export const ODT_MIME = 'application/vnd.oasis.opendocument.text'

/** changes the DOCX has in marks of its own: made in the editor (the converter shows the file's as they stand) */
const TRACKED = /<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange|tblPrChange|trPrChange|tcPrChange|sectPrChange|cellIns|cellDel)\b/

/** the elements of a paragraph the start of one name for the end of */
const PAIR = /^(?:text|field):(.+)-(start|end)$/

/** sections and indexes: each has a name of its own */
const SECTION = /^<text:(?:section|index-title|table-of-content|bibliography|(?:illustration|table|object|user|alphabetical)-index)\s/

const NO_PROPS: Props = new Map()

const NS_URI: [prefix: string, uri: string][] = [
  ['style', 'urn:oasis:names:tc:opendocument:xmlns:style:1.0'],
  ['text', 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'],
  ['table', 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'],
  ['draw', 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0'],
  ['fo', 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0'],
  ['svg', 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0'],
  ['xlink', 'http://www.w3.org/1999/xlink'],
  ['dc', 'http://purl.org/dc/elements/1.1/'],
  ['meta', 'urn:oasis:names:tc:opendocument:xmlns:meta:1.0'],
  ['loext', 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0'],
]

/** a place of a source text and what is put there */
interface Splice {
  s: number
  e: number
  text: string
}

const spliced = (xml: string, list: Splice[]): string => {
  let out = ''
  let pos = 0
  for (const x of [...list].sort((a, b) => a.s - b.s || a.e - b.e)) {
    out += xml.slice(pos, x.s) + x.text
    pos = x.e
  }
  return out + xml.slice(pos)
}

const prefixesIn = (tag: string) => [...tag.replace(/"[^"]*"|'[^']*'/g, '""').matchAll(/\sxmlns:([^\s=]+)\s*=/g)].map((m) => m[1])

/** the namespace prefixes the XML uses where nothing declares them (`map`: what the file says they are): declared on its root */
function declared(xml: string, root: string, map?: SourceMap): string {
  const said = new Set(prefixesIn(root))
  const uris = new Map([...NS_URI, ...(map?.prefixes ?? [])].filter(([p]) => !said.has(p) && xml.includes(`${p}:`)))
  if (!uris.size) return xml
  const missing = new Set<string>()
  const scopes: Set<string>[] = [said]
  for (const m of xml.matchAll(/<!--.*?-->|<!\[CDATA\[.*?\]\]>|<[?!][^>]*>|<(\/?)((?:[^<>"']|"[^"]*"|'[^']*')*)>/gs)) {
    if (m[2] === undefined) continue
    if (m[1]) {
      scopes.pop()
      continue
    }
    let scope = scopes[scopes.length - 1]
    if (m[2].includes('xmlns:')) scope = new Set([...scope, ...prefixesIn(m[2])])
    for (const [, p] of m[2].replace(/"[^"]*"|'[^']*'/g, '').matchAll(/(?:^|\s)([^\s:=]+):/g)) if (uris.has(p) && !scope.has(p)) missing.add(p)
    if (!m[2].endsWith('/')) scopes.push(scope)
  }
  if (!missing.size) return xml
  const add = [...missing].map((p) => ` xmlns:${p}="${escAttr(uris.get(p)!)}"`).join('')
  return xml.replace(root, () => root.replace(/\s*>$/, () => `${add}>`))
}

const bodyOf = (xml: string) => kidOf(rootEl(parseRaw(xml)), 'body')

/** what the comparison of two documents needs of one */
interface Sayer {
  ranged(num: number): boolean
  widowed(id: number): boolean
  commentKey(num: number): string
}

/** a paragraph of either document */
interface Para {
  atoms: Atom[]
  props: Props
  mark: Props
  num?: Num
  key: string
}

const only = (p: Props | undefined, l: string): Props => new Map(p?.has(l) ? [[l, p.get(l)!]] : [])

/** the outline level of a heading */
const outlineOf = (n: ONode) => (n.name === 'text:h' ? Math.max(1, Math.min(10, Number(n.attrs['text:outline-level'] ?? 1) || 1)) : undefined)
const inCell = (n: ONode) => n.name === 'table:table-cell' || n.name === 'table:covered-table-cell'

class OdtWriter implements InlineHost, BlockHost, TableWriteHost {
  readonly styles: StyleWriter
  readonly written = new Set<number>()
  readonly numbered = new Map<string, Cont>()
  /** pictures added: path → bytes */
  readonly pictures = new Map<string, Uint8Array>()

  private basePars = new Map<number, Para>()
  private baseTables = new Map<number, RNode>()
  private originals = new Map<number, Atom[]>()
  /** the paragraphs read, by their element */
  private paras = new Map<RNode, Para>()
  /** the looks of the empty paragraphs the converter made */
  private synths = new Set([''])
  private blockOf = new Map<RNode, Block[]>()
  /** the paragraph or table that is an element of the source, where several are marked as it */
  private owner = new Map<number, RNode>()
  private present = new Set<number>()
  private baseSays: Sayer
  private says: Sayer
  private numAbs = new Map<string, { abs?: RNode; ls?: ONode; starts: Map<number, number> }>()
  private listNames = new Map<string, string | undefined>()
  private defs = new Map<string, RNode>()
  private tableNames = new Set<string>()
  private sectionNames = new Set<string>()
  private ids = new Set<string>()
  private commentNames = new Set<string>()
  private parents = new Map<ONode, ONode>()
  private looseWas = new Map<number, RNode[]>()
  private looseNow = new Map<number, RNode[]>()
  private cells = 0

  constructor(
    private pkg: OdfPackage,
    private conv: OdtConverter,
    readonly rec: OdtRecord,
    private was: { document: string; numbering?: string; styles: string; comments: DocxComments },
    private now: { document: string; numbering?: string; styles: string; comments: DocxComments; rels: Rels },
    /** the pictures the document shows that are not the source's, by relationship id: their bytes and where they go */
    private media: Map<string, { path: string; bytes: Uint8Array }>,
    readonly warn: (text: string) => void,
  ) {
    this.styles = new StyleWriter(pkg, conv.sty, (n) => this.sliceAny(n))
    const walk = (n: ONode) => {
      const id = n.attrs['xml:id']
      if (id) this.ids.add(id)
      if (n.name === 'office:annotation' && n.attrs['office:name']) this.commentNames.add(n.attrs['office:name'])
      if (SECTION.test(`<${n.name} `) && n.attrs['text:name']) this.sectionNames.add(n.attrs['text:name'])
      if (n.name === 'table:table' && n.attrs['table:name']) this.tableNames.add(n.attrs['table:name'])
      for (const k of n.kids) {
        if (!isEl(k)) continue
        this.parents.set(k, n)
        walk(k)
      }
    }
    walk(pkg.content)
    this.readNumbering(was.numbering, now.numbering)
    for (const s of kidsOf(rootEl(parseRaw(now.styles)), 'style')) this.defs.set(getAttr(s, 'w:styleId') ?? '', s)
    this.baseSays = { ranged: rangesOf(was.document), widowed: () => false, commentKey: () => '' }
    const ranged = rangesOf(now.document)
    this.says = { ranged: (num) => ranged(num) && !this.isPoint(num), widowed: (id) => this.widowed(id), commentKey: (n) => this.commentKey(n) }
  }

  get sty(): OdtStyles {
    return this.conv.sty
  }

  get nodes() {
    return this.rec.nodes
  }

  // ------------------------------------------------------------ the source

  private get source() {
    return this.pkg.source!
  }

  private sliceAny(n: ONode): string {
    return this.source.content.slice(n) ?? this.source.styles?.slice(n) ?? ''
  }

  slice(n: ONode): string {
    return this.source.content.slice(n) ?? ''
  }

  tag(n: ONode): string {
    return this.source.content.tag(n) ?? ''
  }

  span(n: ONode): Span {
    return this.source.content.spans.get(n)!
  }

  text(from: number, to: number): string {
    return this.source.content.xml.slice(from, to)
  }

  retag(tag: string, attrs: Patch): string {
    return patched(tag, attrs)
  }

  known(n: ONode): number | undefined {
    return this.rec.known(n)
  }

  /** a piece of the source written once more: the ids and names only one element may have go, so do the points only one place may be */
  copied(xml: string): string {
    const attrs = `(?:[^<>"']|"[^"]*"|'[^']*')*`
    return xml
      .replace(new RegExp(`<office:annotation-end(?:\\s${attrs})?/>`, 'g'), '')
      .replace(new RegExp(`<text:(?:(?:bookmark|reference-mark|change)(?:-start|-end)?|(?:toc|user-index|alphabetical-index)-mark-(?:start|end))\\s${attrs}/>`, 'g'), '')
      .replace(new RegExp(`<[\\w:.-]+\\s${attrs}>`, 'g'), (tag) => {
        const out = tag.replace(/\s(?:xml:id|text:id|draw:id)\s*=\s*(?:"[^"]*"|'[^']*')/g, '')
        // (a comment about a range is one about a place: the end of it is the other's)
        if (tag.startsWith('<office:annotation ')) return out.replace(/\soffice:name\s*=\s*(?:"[^"]*"|'[^']*')/, '')
        if (tag.startsWith('<table:table ')) return out.replace(/\stable:name\s*=\s*(?:"[^"]*"|'[^']*')/, () => ` table:name="${escAttr(this.tableName())}"`)
        return SECTION.test(tag) ? out.replace(/\stext:name\s*=\s*(?:"[^"]*"|'[^']*')/, () => ` text:name="${escAttr(this.freeName('Section', this.sectionNames))}"`) : out
      })
  }

  get inCell(): boolean {
    return this.cells > 0
  }

  /** a name none of `taken` is, one of them from now on */
  private freeName(prefix: string, taken: Set<string>): string {
    let n = 1
    while (taken.has(prefix + n)) n++
    taken.add(prefix + n)
    return prefix + n
  }

  tableName(): string {
    return this.freeName('Table', this.tableNames)
  }

  newId(): string {
    return this.freeName('list', this.ids)
  }

  listId(tag: string): string | undefined {
    const n = rootEl(parseRaw(tag.replace(/>$/, '/>')))
    return n && (getAttr(n, 'xml:id') ?? getAttr(n, 'text:id'))
  }

  // ------------------------------------------------------------ reading both documents

  /** the blocks of the body or a cell */
  blocksOf(parent: RNode): Block[] {
    let out = this.blockOf.get(parent)
    if (!out) this.blockOf.set(parent, (out = this.readBlocks(parent)))
    return out
  }

  private readBlocks(parent: RNode): Block[] {
    const out: Block[] = []
    for (const n of kidsOf(parent)) {
      switch (local(n.q)) {
        case 'p': {
          const para = this.paraOf(n)
          let id = markOf(kidOf(n, 'pPr'))
          let empty = para.atoms.every((a) => this.silent(a))
          // (a cell ends with a paragraph: the one after its last table is not the file's)
          if (id === undefined && empty && !kidOf(n, 'pPr') && local(parent.q) === 'tc' && out[out.length - 1]?.table) id = 0
          // (one the converter made that was given a look or a number is wanted: one of a drawing shows no look)
          if (id === 0 && (!para.atoms.length || para.num) && !(this.synths.has(propsKey(para.props)) && !para.mark.size)) empty = false
          out.push({ node: n, table: false, id, num: para.num, empty, beside: para.atoms.length > 0, ends: !!kidOf(kidOf(n, 'pPr'), 'sectPr') })
          break
        }
        case 'tbl':
          out.push({ node: n, table: true, id: markOf(kidOf(n, 'tblPr')), empty: false })
          break
        case 'tcPr':
        case 'sectPr':
        case 'bookmarkStart':
        case 'bookmarkEnd':
        case 'permStart':
        case 'permEnd':
        case 'proofErr':
          break
        default:
          throw new CannotSave(`The document has content that cannot be written to an OpenDocument file (${local(n.q)})`)
      }
    }
    return out
  }

  /** an atom that puts nothing in the file by itself: a drawing that stands beside the paragraphs, the end of a comment the file does not end */
  private silent(a: Atom): boolean {
    if (a.t === 'obj') return a.id > 0 && this.rec.loose.has(a.id)
    if (a.t === 'comment') return a.at !== 'start' && this.rec.comments[a.num] !== undefined && this.rec.comments[a.num].end === undefined && this.says.ranged(a.num)
    return a.t === 'styled' || (a.t === 'bookmark' && !a.id && a.end)
  }

  private numOfPr(pr: Props): Num | undefined {
    const n = pr.get('numPr')
    const id = attrsOf(kidOf(n, 'numId')).val
    if (!n || id === undefined || id === '0') return undefined
    // a heading of the outline: numbered by its level
    if (this.sty.outlineStyle && this.numAbs.get(id)?.ls === this.sty.outlineStyle) return undefined
    return { id, level: Math.max(0, Math.min(8, Number(attrsOf(kidOf(n, 'ilvl')).val) || 0)) }
  }

  /** a comment of the file about a place, not a range: the DOCX gives it one when its paragraph is written again */
  private isPoint(num: number): boolean {
    return this.rec.comments[num] !== undefined && !this.baseSays.ranged(num)
  }

  private read(p: RNode, says: Sayer): Para {
    const pPr = kidOf(p, 'pPr')
    const atoms = this.relinked(atomsOf(p).filter((a) => a.t !== 'comment' || a.at === 'ref' || !this.isPoint(a.num)))
    const props = propsOf(pPr)
    const mark = propsOf(kidOf(pPr, 'rPr'))
    const style = attrsOf(props.get('pStyle')).val ?? 'Normal'
    const own = new Map([...props].filter(([l]) => l !== 'pStyle'))
    const keys = atoms.filter((a) => a.t !== 'comment' || !says.ranged(a.num) || a.at !== 'ref').map((a) => atomKey(a, says))
    // (the look of a paragraph's mark says something where there is no text)
    const bare = atoms.some((a) => a.t !== 'point' && a.t !== 'bookmark') ? '' : propsKey(mark)
    return { atoms, props, mark, num: this.numOfPr(props), key: [style, propsKey(own), bare, ...keys].join('\n') }
  }

  /** page numbers in the link they are in: the editor does not tell it of them (none: what else was in it is not now) */
  private relinked(atoms: Atom[]): Atom[] {
    const within = (a: Atom) => around(this.rec, a).chain.find((id) => this.rec.links.has(id))
    return atoms.map((a) => {
      const id = a.t === 'field' && a.in && !a.link ? within(a) : undefined
      if (id === undefined) return a
      const others = atoms.filter((b) => (b.t === 'text' || b.t === 'obj') && within(b) === id)
      return !others.length || others.some((b) => b.link?.id === id) ? { ...a, link: { id } } : a
    })
  }

  private paraOf(p: RNode): Para {
    let x = this.paras.get(p)
    if (!x) this.paras.set(p, (x = this.read(p, this.says)))
    return x
  }

  private readBase(parent: RNode) {
    for (const n of kidsOf(parent)) {
      const l = local(n.q)
      if (l === 'p') {
        const id = markOf(kidOf(n, 'pPr'))
        const x = this.read(n, this.baseSays)
        this.paras.set(n, x)
        if (id === 0) this.synths.add(propsKey(x.props))
        if (!id) continue
        const again = this.basePars.has(id)
        if (!again) this.basePars.set(id, x)
        this.noteOriginals(x.atoms, again)
      } else if (l === 'tbl') {
        const id = markOf(kidOf(n, 'tblPr'))
        if (id && !this.baseTables.has(id)) this.baseTables.set(id, n)
        for (const tr of kidsOf(n, 'tr')) for (const tc of kidsOf(tr, 'tc')) this.readBase(tc)
      }
    }
  }

  /** `again`: of a paragraph shown before (rows that repeat): its drawings are others each time, what else it holds is not */
  private noteOriginals(atoms: Atom[], again: boolean) {
    for (const a of atoms) {
      const { whole } = around(this.rec, a)
      const id = whole ?? (a.t === 'obj' && a.id ? a.id : undefined)
      if (id === undefined || (again && whole !== undefined)) continue
      const list = this.originals.get(id)
      if (list) list.push(a)
      else this.originals.set(id, [a])
    }
  }

  original(id: number): Atom[] {
    return this.originals.get(id) ?? []
  }

  /** every paragraph and table of the edited document, those of cells too */
  private *allBlocks(parent: RNode): Generator<Block> {
    for (const b of this.blocksOf(parent)) {
      yield b
      if (b.table) for (const tr of kidsOf(b.node, 'tr')) for (const tc of kidsOf(tr, 'tc')) {
        for (const x of this.allBlocks(tc)) {
          if (isMade(tc)) this.made.add(x.node)
          yield x
        }
      }
    }
  }
  /** the blocks in cells made in the editor */
  private made = new Set<RNode>()

  // ------------------------------------------------------------ which block is which element

  private settle(body: RNode) {
    // what is still there: halves of pairs are written with their other half only (this first: keys tell of them)
    const see = (n: RNode) => {
      for (const c of kidsOf(n)) {
        const id = getAttr(c, 'oeo:n')
        if (id) this.present.add(Number(id))
        see(c)
      }
    }
    see(body)
    const groups = new Map<number, Block[]>()
    for (const b of this.allBlocks(body)) {
      if (!b.id || !this.rec.nodes[b.id]) continue
      const g = groups.get(b.id)
      if (g) g.push(b)
      else groups.set(b.id, [b])
    }
    const weight = (n: RNode): number => (local(n.q) === 't' ? n.c.join('').length + 1 : kidsOf(n).reduce((a, k) => a + weight(k), /^(drawing|bookmarkStart|commentRangeStart|footnoteReference|endnoteReference)$/.test(local(n.q)) ? 5 : 0))
    for (const [id, all] of groups) {
      // (a new cell has a paragraph like the one of the cell it was made like)
      const old = all.filter((b) => !this.made.has(b.node))
      const g = old.length ? old : all
      let best = g[0]
      if (g.length > 1) {
        const src = this.rec.nodes[id]!
        const same = g.find((b) => this.asWas(b))
        // (of the parts of a paragraph that starts a page style or a numbering, the first one does)
        if (src.name !== 'table:table' && (this.startsPage(src) || this.startsNumber(src)) && this.together(body, g)) best = g[0]
        else if (same) best = same
        else {
          let most = -1
          for (const b of g) {
            const w = weight(b.node)
            if (w > most) (most = w), (best = b)
          }
        }
      }
      this.owner.set(id, best.node)
    }
    this.uncased(body)
    // what is copied with a paragraph that is written as it was is not written a second time elsewhere
    for (const [id, node] of this.owner) {
      const b = this.basePars.get(id)
      if (!b || this.paraOf(node).key !== b.key) continue
      for (const a of b.atoms) this.claim(a)
    }
    if (this.rec.loose.size) {
      this.looseWas = this.looseRuns([bodyOf(this.was.document)!])
      this.looseNow = this.looseRuns([body])
    }
  }

  /** gives the letters the file shows in another case the case they have in it */
  private uncased(body: RNode) {
    if (!this.rec.cased.length) return
    type Text = Atom & { t: 'text' }
    /** the letters that are in pieces now, over several paragraphs or with something between them */
    const loose = new Map<number, { list: Text[]; first: boolean }>()
    for (const b of this.allBlocks(body)) {
      if (b.table) continue
      const { atoms } = this.paraOf(b.node)
      const here = new Map<number, Text[]>()
      for (const a of atoms) if (a.t === 'text' && a.cased !== undefined) here.set(a.cased, [...(here.get(a.cased) ?? []), a])
      for (const [n, list] of here) {
        const first = atoms.find((a) => a.t !== 'point') === list[0]
        const cased = this.rec.cased[n]
        const more = loose.get(n)
        if (list.map((a) => a.s).join('') === cased.shown) uncase(cased, list, first)
        else if (more) more.list.push(...list)
        else loose.set(n, { list, first })
      }
    }
    for (const [n, { list, first }] of loose) uncase(this.rec.cased[n], list, first)
  }

  /** whether blocks of the body follow each other */
  private together(body: RNode, g: Block[]): boolean {
    const list = this.blocksOf(body)
    const at = list.indexOf(g[0])
    return at >= 0 && g.every((b, i) => list[at + i] === b)
  }

  private claim(a: Atom) {
    const { chain, whole } = around(this.rec, a)
    for (const id of chain) this.written.add(-id)
    if (whole !== undefined) this.written.add(whole)
    if ('id' in a && a.id) this.written.add(a.id)
    if (a.link?.id) this.written.add(-a.link.id)
  }

  /** the runs of the drawings that stand beside the paragraphs */
  private looseRuns(within: RNode[]): Map<number, RNode[]> {
    const out = new Map<number, RNode[]>()
    const walk = (n: RNode) => {
      for (const c of kidsOf(n)) {
        const id = Number(getAttr(c, 'oeo:n') ?? 0)
        if (local(c.q) === 'r' && this.rec.loose.has(id)) {
          const list = out.get(id)
          if (!list) out.set(id, [c])
          // (the same one again, in a copy of its paragraph, is not the file's)
          else if (!list.some((r) => drawingId(r) === drawingId(c))) list.push(c)
        }
        else walk(c)
      }
    }
    within.forEach(walk)
    return out
  }

  private asWas(b: Block): boolean {
    if (b.table) return this.tableKey(b.node) === this.tableKeyOf(b.id!)
    return this.basePars.get(b.id!)?.key === this.paraOf(b.node).key
  }

  owns(b: Block): boolean {
    return !!b.id && this.owner.get(b.id) === b.node
  }

  private pairs?: Map<number, number>
  /** the other half of the marks that come in two: a bookmark's, a reference mark's, a tracked insertion's */
  private pairOf(id: number): number | undefined {
    if (!this.pairs) {
      this.pairs = new Map()
      const open = new Map<string, number[]>()
      this.rec.nodes.forEach((n, i) => {
        const m = n && PAIR.exec(n.name)
        if (!m) return
        const key = `${m[1]}/${n.attrs['text:change-id'] ?? n.attrs['text:id'] ?? n.attrs['text:name'] ?? ''}`
        // (the start of a fillable field has a name, its end none)
        const at = m[1] === 'fieldmark' ? 'fieldmark/' : key
        if (m[2] === 'start') open.set(at, [...(open.get(at) ?? []), i])
        else {
          const start = open.get(at)?.pop()
          if (start === undefined) return
          this.pairs!.set(start, i)
          this.pairs!.set(i, start)
        }
      })
    }
    return this.pairs.get(id)
  }

  widowed(id: number): boolean {
    const other = this.pairOf(id)
    return other !== undefined && !this.present.has(other)
  }

  ranged(num: number): boolean {
    return this.says.ranged(num)
  }

  numOf(id: number): Num | undefined {
    return this.basePars.get(id)?.num
  }

  aside(n: ONode, blocks: Block[]): string | undefined {
    const id = this.rec.known(n)
    if (id === undefined || !this.rec.loose.has(id)) return this.slice(n)
    const was = this.looseWas.get(id)!
    const parts = this.rec.parts.get(id)?.length ?? 1
    const runs = this.showings(id, this.cells ? this.looseRuns(blocks.filter((b) => !b.table).map((b) => b.node)).get(id) : this.looseNow.get(id))[0]
    if (!runs) return undefined
    const at = Math.max(0, was.findIndex((r) => drawingId(r) === drawingId(runs[0])))
    const say = (list: RNode[]) => list.map(serialize).join('\n')
    const from = at - (at % parts)
    return say(runs) === say(was.slice(from, from + parts)) ? this.slice(n) : this.redraw(id, runs, was)
  }

  /** the runs of a drawing beside the paragraphs, those of each time it is shown (rows that repeat) for themselves */
  private showings(id: number, runs: RNode[] = []): RNode[][] {
    const was = this.looseWas.get(id)!
    const parts = this.rec.parts.get(id)?.length ?? 1
    const out = new Map<number, RNode[]>()
    for (const r of runs) {
      const n = Math.floor(was.findIndex((x) => drawingId(x) === drawingId(r)) / parts)
      out.set(n, [...(out.get(n) ?? []), r])
    }
    return [...out.values()]
  }

  strays(root: ONode, blocks: Block[]): string {
    if (!this.rec.loose.size) return ''
    let out = ''
    for (const [id, runs] of this.looseRuns(blocks.filter((b) => !b.table).map((b) => b.node))) {
      let cell: ONode | undefined = this.rec.nodes[id]
      while (cell && !inCell(cell)) cell = this.parents.get(cell)
      if (cell) for (const x of this.showings(id, runs).slice(cell === root ? 1 : 0)) out += this.copied(this.redraw(id, x, this.looseWas.get(id)))
    }
    return out
  }

  showing(blocks: Block[]): (n: ONode) => number | undefined {
    const at = new Map<number, number>()
    if (this.rec.loose.size) blocks.forEach((b, i) => !b.table && [...this.looseRuns([b.node]).keys()].forEach((id) => at.has(id) || at.set(id, i)))
    return (n) => at.get(this.rec.known(n) ?? 0)
  }

  masterOf(n: ONode): string | undefined {
    if (this.cells) return undefined
    const id = this.rec.known(n)
    const table = n.name === 'table:table'
    const chain = this.sty.chain(table ? 'table' : 'paragraph', n.attrs[table ? 'table:style-name' : 'text:style-name'])
    const master = chain.find((s) => s.attrs['style:master-page-name'] !== undefined)?.attrs['style:master-page-name']
    if (!master || !this.pkg.styles.masterPages.has(master)) return undefined
    // (the page style it was in already: a page break, which goes with the paragraph)
    if (id !== undefined && this.basePars.get(id)?.props.has('pageBreakBefore')) return undefined
    return master
  }

  // ------------------------------------------------------------ lists

  private readNumbering(was: string | undefined, now: string | undefined) {
    const abstracts = (xml: string | undefined) => new Map(kidsOf(xml ? rootEl(parseRaw(xml)) : undefined, 'abstractNum').map((a) => [attrsOf(a).abstractNumId, a]))
    const before = abstracts(was)
    const after = abstracts(now)
    for (const n of kidsOf(now ? rootEl(parseRaw(now)) : undefined, 'num')) {
      const id = attrsOf(n).numId
      const absId = attrsOf(kidOf(n, 'abstractNumId')).val
      const abs = after.get(absId)
      const old = before.get(absId)
      const starts = new Map<number, number>()
      for (const o of kidsOf(n, 'lvlOverride')) {
        const v = Number(attrsOf(kidOf(o, 'startOverride')).val)
        if (Number.isInteger(v)) starts.set(Number(attrsOf(o).ilvl), v)
      }
      this.numAbs.set(id, { abs, ls: abs && old && serialize(abs) === serialize(old) ? this.conv.num.styleOf(absId) : undefined, starts })
    }
  }

  listStyle(num: string): string | undefined {
    if (this.listNames.has(num)) return this.listNames.get(num)
    const n = this.numAbs.get(num)
    const name = n?.ls ? n.ls.attrs['style:name'] : n?.abs ? this.styles.add('list', (name) => listStyleXml(name, n.abs!)) : undefined
    this.listNames.set(num, name)
    return name
  }

  startOf(num: Num, always: boolean): number | undefined {
    const n = this.numAbs.get(num.id)
    const lvl = kidsOf(n?.abs, 'lvl').find((l) => Number(attrsOf(l).ilvl) === num.level)
    if (!lvl || attrsOf(kidOf(lvl, 'numFmt')).val === 'bullet') return undefined
    const own = Number(attrsOf(kidOf(lvl, 'start')).val ?? 1)
    const start = n!.starts.get(num.level) ?? own
    return always || start !== own ? start : undefined
  }

  /** the list a paragraph of the source stands in */
  private listOf(src: ONode | undefined): ListAt | undefined {
    let level = -1
    let style: string | undefined
    for (let n = src && this.parents.get(src); n && !inCell(n); n = this.parents.get(n)) {
      if (n.name === 'text:numbered-paragraph') return { style: n.attrs['text:style-name'], level: Math.max(0, Number(n.attrs['text:level'] ?? 1) - 1) }
      if (n.name !== 'text:list') continue
      level++
      style ??= n.attrs['text:style-name']
    }
    return level < 0 ? undefined : { style, level }
  }

  /** the indents a list gives a paragraph in it, points; `relative`: they are added to the paragraph's own */
  private listIndent(num: Num | undefined, at: ListAt | undefined): { left: number; first: number; relative: boolean } | undefined {
    const n = num && this.numAbs.get(num.id)
    const ls = num ? n?.ls : at && this.sty.lists(at.style)
    if (ls) {
      const l = this.conv.num.levels(ls)[Math.min(8, (num ?? at)!.level)]
      return { left: l.left, first: -l.hanging, relative: l.relative }
    }
    const lvl = num && kidsOf(n?.abs, 'lvl').find((l) => Number(attrsOf(l).ilvl) === num.level)
    const ind = attrsOf(kidOf(kidOf(lvl, 'pPr'), 'ind'))
    return lvl && { left: (Number(ind.left ?? ind.start) || 0) / 20, first: (ind.hanging !== undefined ? -Number(ind.hanging) : Number(ind.firstLine) || 0) / 20, relative: false }
  }

  /**
   * The indents of a paragraph. In OpenDocument those of its list are added to its own, or are its own where it (or
   * its named style) says none; in the DOCX a paragraph says them all. `named`: the paragraph style it has now.
   */
  private indents(src: ONode | undefined, base: Para | undefined, now: Para, at: ListAt | undefined, named: string | undefined): { pp: Patch; tabs?: number } {
    const [was, is] = [base && this.listIndent(base.num, this.listOf(src)), this.listIndent(now.num, at)]
    const info = src ? this.sty.para(src.attrs['text:style-name'] ?? src.attrs['text:cond-style-name']) : undefined
    const style = this.sty.para(this.sty.chain('paragraph', named).find((s) => this.sty.common.has(s))?.attrs['style:name'])
    const ind = now.props.get('ind')
    const left = (p: Props | undefined) => {
      const a = attrsOf(p?.get('ind'))
      const v = a.left ?? a.start
      return v === undefined ? undefined : Number(v) / 20
    }
    const add = is?.relative ? is.left : 0
    const outline = (p: Props | undefined): number | undefined => {
      const n = p?.get('numPr')
      const id = attrsOf(kidOf(n, 'numId')).val
      return n && id && id !== '0' && this.sty.outlineStyle && this.numAbs.get(id)?.ls === this.sty.outlineStyle ? Math.min(8, Number(attrsOf(kidOf(n, 'ilvl')).val) || 0) : undefined
    }
    const deep = outline(now.props)
    const bare = deep !== undefined && deep !== outline(base?.props) && !this.conv.num.numbered(this.sty.outlineStyle!, deep)
    let pp: Patch = {}
    const same = was?.left === is?.left && was?.first === is?.first && was?.relative === is?.relative && !base?.num === !now.num
    if (!same && ind) {
      // (what the paragraph leaves out is its list's, else its style's)
      const or = now.num && is ? { left: is.left - add, first: is.first } : style
      pp = { 'fo:margin-left': pts(or.left * 20), 'fo:text-indent': pts(or.first * 20), ...paraPatch(NO_PROPS, new Map([['ind', ind]]), { listLeft: add }) }
    }
    else if (!same && is && now.num) {
      if (is.relative) pp = style.left || style.first ? { 'fo:margin-left': '0pt', 'fo:text-indent': '0pt' } : {}
      else if (style.styleIndent) pp = { 'fo:margin-left': pts(is.left * 20), 'fo:text-indent': pts(is.first * 20) }
    } else if (bare && !ind) {
      // a heading put on another level, where the file's outline has no number: as far in as it is shown
      const l = this.conv.num.levels(this.sty.outlineStyle!)[deep]
      pp = { 'fo:margin-left': pts(l.left * 20), 'fo:text-indent': pts(-l.hanging * 20) }
    } else if (ind || base?.props.has('ind')) pp = paraPatch(only(base?.props, 'ind'), only(now.props, 'ind'), { listLeft: add })
    // tab stops are counted from the indent, in the DOCX from the margin
    let tabs: number | undefined
    if (this.sty.tabsRelative && now.props.has('tabs') && base?.props.has('tabs') && info) {
      const before = was ? (left(base.props) ?? was.left + (was.relative ? info.left : 0)) : info.left
      const after = left(now.props) ?? (is ? is.left : style.left)
      if (Math.abs(before - after) > 0.05) tabs = before - after
    }
    return { pp, tabs }
  }

  // ------------------------------------------------------------ writing blocks

  write(b: Block, master: string | undefined, list: ListAt | undefined): string {
    if (b.table) return this.table(b, master)
    const src = b.id ? this.rec.nodes[b.id] : undefined
    const base = b.id ? this.basePars.get(b.id) : undefined
    if (!src || !base || base.key !== this.paraOf(b.node).key || this.moved(src, base, list) || (!this.owns(b) && this.commented([b]))) return this.paragraph(b, src, base, master, list)
    const page = this.breaks.get(b)
    if (!page && master === undefined && (this.owns(b) || !this.startsPage(src))) return this.owns(b) ? this.slice(src) : this.copied(this.slice(src))
    // only the page it starts is another
    const own = master === undefined && this.owns(b) ? {} : { 'style:master-page-name': master }
    const style = this.styles.like('paragraph', src.attrs['text:style-name'], { own, groups: { 'style:paragraph-properties': page ?? {} } })
    const xml = this.slice(src)
    const tag = /^<[^>"']*(?:"[^"]*"[^>"']*|'[^']*'[^>"']*)*>/.exec(xml)![0]
    const self = tag.endsWith('/>')
    const open = patched(tag.replace(/\s*\/>$/, '>'), { 'text:style-name': style })
    const out = (self ? open.replace(/>$/, '/>') : open) + xml.slice(tag.length)
    return this.owns(b) ? out : this.copied(out)
  }

  /** what blocks say now of the page breaks before and after them, where that is another thing than their XML says */
  private breaks = new Map<Block, Patch>()

  /**
   * A break after a paragraph (fo:break-after) is shown as one before the next block, and one before a table in its
   * first paragraph: it goes, comes or stays with that one.
   */
  private breakPages(blocks: Block[]) {
    /** whether a block starts and ends a page by what the file says of it */
    const says = (b: Block): { before: boolean; after: boolean } | undefined => {
      const src = b.id ? this.rec.nodes[b.id] : undefined
      if (!src) return undefined
      if (!b.table) {
        const { pp, master } = this.sty.para(src.attrs['text:style-name'] ?? src.attrs['text:cond-style-name'], outlineOf(src))
        return { before: !!pp.pbb || !!master, after: pp.breakAfter === 'page' }
      }
      const style = src.attrs['table:style-name']
      return { before: this.sty.props('table', style, 'style:table-properties')['fo:break-before'] === 'page' || this.sty.chain('table', style).some((s) => !!s.attrs['style:master-page-name']), after: false }
    }
    const breaks = (n: RNode): boolean => (local(n.q) === 'p' ? this.paraOf(n).props.has('pageBreakBefore') : kidsOf(n).some(breaks))
    let prev: Block | undefined
    for (const b of ofFile(blocks)) {
      const pending = !!prev && !!says(prev)?.after
      const own = says(b)
      if (pending && !breaks(b.node)) this.breaks.set(prev!, { ...this.breaks.get(prev!), 'fo:break-after': 'auto' })
      else if (!pending && own && !own.before && breaks(b.node)) this.breaks.set(b, { 'fo:break-before': 'page' })
      if (b.table && own?.before && !breaks(b.node)) this.breaks.set(b, { 'fo:break-before': 'auto' })
      prev = b
    }
  }

  /** whether there are comments in blocks: a copy of the XML would have none of their ranges */
  commented(blocks: Block[]): boolean {
    const has = (n: RNode): boolean => local(n.q) === 'commentReference' || kidsOf(n).some(has)
    return this.now.comments.map.size > 0 && blocks.some((b) => has(b.node))
  }

  /** whether a paragraph without a number stands in another list than it did, or in none: it takes other indents */
  private moved(src: ONode, base: Para, list: ListAt | undefined): boolean {
    if (base.num) return false
    const [a, b] = [this.listIndent(undefined, this.listOf(src)), this.listIndent(undefined, list)]
    return a?.left !== b?.left || a?.relative !== b?.relative
  }

  /** whether the automatic style of a paragraph says that it starts a page style */
  private startsPage(src: ONode): boolean {
    return this.sty.chain('paragraph', src.attrs['text:style-name']).some((s) => !this.sty.common.has(s) && !!s.attrs['style:master-page-name'])
  }

  /** whether a paragraph of a list or a heading has a number of its own to start from */
  private startsNumber(src: ONode): boolean {
    const p = this.parents.get(src)
    const first = p?.kids.find((k) => isEl(k)) === src
    return [src, ...(first && p ? [p] : [])].some((n) => n.attrs['text:start-value'] !== undefined || n.attrs['text:restart-numbering'] === 'true')
  }

  private lost = (l: string) => this.warn(`Some formatting (${l}) has no counterpart in an OpenDocument file and was not saved`)

  /** the outline level (1-9) paragraphs of a style have */
  private levelOf(style: string | undefined): number | undefined {
    for (let id = style, n = 0; id !== undefined && n < 32; n++) {
      const def = this.defs.get(id)
      const lvl = attrsOf(kidOf(kidOf(def, 'pPr'), 'outlineLvl')).val
      if (lvl !== undefined) return Number(lvl) < 9 ? Number(lvl) + 1 : undefined
      id = attrsOf(kidOf(def, 'basedOn')).val as string | undefined
    }
    return undefined
  }

  /** the run context text of a paragraph of the source starts from */
  private runsOf(src: ONode | undefined): RunCtx {
    if (!src) return { rp: {}, sz: 12 }
    const { rc } = this.sty.para(src.attrs['text:style-name'] ?? src.attrs['text:cond-style-name'], outlineOf(src))
    return children(src, 'text:hidden-paragraph').some((k) => k.attrs['text:is-hidden'] === 'true') ? { ...rc, rp: { ...rc.rp, vanish: true }, x: undefined } : rc
  }

  contextOf(id: number): RunCtx {
    let n = this.rec.nodes[id]
    while (n && n.name !== 'text:p' && n.name !== 'text:h') n = this.parents.get(n)
    return this.runsOf(n)
  }

  private paragraph(b: Block, src: ONode | undefined, base: Para | undefined, master: string | undefined, at: ListAt | undefined): string {
    const now = this.paraOf(b.node)
    const was = base?.props ?? NO_PROPS
    const owns = this.owns(b)
    const srcStyle = src?.attrs['text:style-name'] ?? src?.attrs['text:cond-style-name']
    const srcLevel = src && outlineOf(src)
    const info = src ? this.sty.para(srcStyle, srcLevel) : undefined

    // ---- the element: a paragraph or a heading
    const styleId = (p: Props) => attrsOf(p.get('pStyle')).val ?? 'Normal'
    const restyled = !base || styleId(was) !== styleId(now.props)
    const lvl = now.props.get('outlineLvl')
    let level = srcLevel
    if (restyled || !sameProp('outlineLvl', was.get('outlineLvl'), lvl)) {
      const own = lvl && !sameProp('outlineLvl', was.get('outlineLvl'), lvl) ? Number(attrsOf(lvl).val) + 1 : undefined
      level = own === undefined ? this.levelOf(styleId(now.props)) : own <= 9 ? own : undefined
    }
    // (the number a heading shows is the one of its level)
    const ilvl = (p: Props) => attrsOf(kidOf(p.get('numPr'), 'ilvl')).val
    if (level !== undefined && !now.num && now.props.has('numPr') && ilvl(now.props) !== ilvl(was)) level = Number(ilvl(now.props)) + 1 || level
    const numbered = (p: Props | undefined) => {
      const id = attrsOf(kidOf(p?.get('numPr'), 'numId')).val
      return id !== undefined && id !== '0'
    }

    // ---- its style
    const parent = restyled ? (this.styles.paragraphStyle(styleId(now.props), this.defs, this.lost) ?? null) : undefined
    const named = typeof parent === 'string' ? parent : parent === null ? undefined : srcStyle
    const rest = (p: Props): Props => new Map([...p].filter(([l]) => l !== 'ind'))
    const indents = this.indents(src, base, now, at, named)
    const pp = { ...paraPatch(rest(was), rest(now.props), { listLeft: 0 }, this.lost), ...indents.pp }
    const own: Patch = {}
    const autos = this.sty.chain('paragraph', srcStyle)
    const auto = (a: string) => autos.some((s) => !this.sty.common.has(s) && s.attrs[a] !== undefined)
    if (master !== undefined) own['style:master-page-name'] = master
    else if (!owns && auto('style:master-page-name')) own['style:master-page-name'] = undefined
    if (was.has('pageBreakBefore') && !now.props.has('pageBreakBefore') && info) {
      if (info.master && master === undefined) own['style:master-page-name'] = auto('style:master-page-name') ? undefined : ''
    }
    Object.assign(pp, this.breaks.get(b))
    if (!owns) {
      const page = autos.filter((s) => !this.sty.common.has(s)).some((s) => child(s, 'style:paragraph-properties')?.attrs['style:page-number'] !== undefined)
      if (page) pp['style:page-number'] = undefined
    }
    if (base?.atoms.some((a) => a.t === 'styled') && !now.atoms.some((a) => a.t === 'styled')) {
      if (info?.pp.breakBefore === 'column') pp['fo:break-before'] = undefined
      else this.warn('A column break that comes from the paragraph before it was kept')
    }
    const list = (p: Num | undefined) => p && `${p.id}`
    if (list(base?.num) !== list(now.num)) {
      if (auto('style:list-style-name')) own['style:list-style-name'] = undefined
      if (!now.num && info?.listStyle && !auto('style:list-style-name')) own['style:list-style-name'] = ''
    }
    // (text no text is in: how it looks when some is typed)
    const bare = !now.atoms.some((a) => a.t === 'text')
    const under = this.styles.under(named, undefined)
    const mark = bare ? textPatch(base?.mark ?? NO_PROPS, now.mark, under, this.styles.fonts, this.lost) : {}
    const name = this.styles.like('paragraph', srcStyle, { own, groups: { 'style:paragraph-properties': pp, 'style:text-properties': mark }, tabs: indents.tabs }, parent)

    // ---- its tag
    const q = level === undefined ? 'text:p' : 'text:h'
    const attrs: Patch = {}
    if (name !== src?.attrs['text:style-name']) {
      attrs['text:style-name'] = name
      if (src?.attrs['text:cond-style-name'] !== undefined) attrs['text:cond-style-name'] = undefined
    }
    if (level !== undefined && level !== srcLevel) attrs['text:outline-level'] = String(level)
    if (q === 'text:p' && src?.name === 'text:h') for (const a of ['text:outline-level', 'text:is-list-header', 'text:restart-numbering', 'text:start-value']) attrs[a] = undefined
    if (q === 'text:p' && !now.num && numbered(now.props)) this.warn('The number of a heading that is not one any more was not saved')
    if (q === 'text:h' && !now.num) {
      // shown without a number where headings of its level have one
      const outline = this.sty.outlineStyle
      const counts = !!outline && this.conv.num.numbered(outline, Math.min(8, level! - 1))
      const shows = numbered(now.props)
      if (counts && !shows && src?.attrs['text:is-list-header'] !== 'true' && (!base || numbered(was) || restyled)) attrs['text:is-list-header'] = 'true'
      else if (shows && src?.attrs['text:is-list-header'] !== undefined) attrs['text:is-list-header'] = undefined
    }
    if (!owns && src?.name === 'text:h') attrs['text:restart-numbering'] = attrs['text:start-value'] = undefined
    let tag = src ? this.tag(src) : '<text:p>'
    if (!owns) tag = this.copied(tag)
    tag = tag.replace(/^<text:[ph]/, '<' + q)
    if (Object.keys(attrs).length) tag = patched(tag, attrs)

    // ---- its content
    let rc = this.runsOf(src)
    // (the style it has now may have another size)
    if (rc.rp.sz === undefined) rc = { ...rc, sz: this.styles.sizeUnder(named), x: undefined }
    // (it may show words in another case than the one it had)
    const cased = autos.filter((s) => !this.sty.common.has(s)).map((s) => child(s, 'style:text-properties')?.attrs['fo:text-transform'])
    const transform = cased.find(Boolean) ?? this.sty.props('paragraph', named, 'style:text-properties')['fo:text-transform']
    if (transform !== rc.transform) rc = { ...rc, transform }
    let pieces = writeInline(this, now.atoms, { rc, style: named })
    // (a break at the start: the paragraph starts the page itself)
    if (pieces.length > 1 && !pieces[0].xml) pieces = pieces.slice(1)
    return pieces
      .map((x, i) => {
        let open = tag
        if (i) open = this.copied(open)
        if (x.break) {
          const style = this.styles.like('paragraph', name, { own: i && auto('style:master-page-name') ? { 'style:master-page-name': undefined } : {}, groups: { 'style:paragraph-properties': { 'fo:break-before': x.break } } })
          open = patched(open, { 'text:style-name': style })
        }
        return x.xml ? `${open}${x.xml}</${q}>` : open.replace(/>$/, '/>')
      })
      .join('')
  }

  // ------------------------------------------------------------ tables

  tableOf(id: number): RNode | undefined {
    return this.baseTables.get(id)
  }

  keyOf(blocks: Block[]): string {
    const said = ofFile(blocks)
    return blocks
      .filter((b) => b.beside || said.includes(b))
      .map((b) => (b.table ? `[${this.tableKey(b.node)}]` : `${b.id ?? ''}:${this.paraOf(b.node).key}`))
      .join('\n\n')
  }

  private keys = new Map<RNode, string>()
  private tableKey(t: RNode): string {
    let key = this.keys.get(t)
    if (key === undefined) {
      const g = gridOf(this, t)
      const pr = (n: RNode | undefined, skip: RegExp) => propsKey(new Map([...propsOf(n)].filter(([l]) => !skip.test(l))))
      const rows = g.rows.map((r) => `${pr(r.pr, /^$/)}#${r.id ?? ''}{${r.cells.map((c) => `${c.span}${c.merge ?? ''}#${c.id ?? ''} ${lookKey(c.pr)} ${c.merge === 'continue' ? '' : this.keyOf(c.blocks)}`).join('|')}}`)
      key = `${pr(kidOf(t, 'tblPr'), /^tblW$/)} ${rows.join('\n')}`
      this.keys.set(t, key)
    }
    return key
  }

  private tableKeyOf(id: number): string | undefined {
    const t = this.baseTables.get(id)
    return t && this.tableKey(t)
  }

  private table(b: Block, master: string | undefined): string {
    const src = b.id ? this.rec.nodes[b.id] : undefined
    const base = b.id ? this.baseTables.get(b.id) : undefined
    const cols = (t: RNode) => kidsOf(kidOf(t, 'tblGrid'), 'gridCol').map((c) => Number(attrsOf(c).w) || 0)
    let xml: string | undefined
    if (src && base && this.asWas(b)) {
      const [w0, w1] = [cols(base), cols(b.node)]
      // (none of its paragraphs went elsewhere; those of repeated rows are one in the file)
      const inside = [...this.allBlocks({ q: '', a: '', c: [b.node], self: false })]
      const nodes = new Set(inside.map((x) => x.node))
      const kept = inside.every((x) => !x.id || !this.owner.has(x.id) || nodes.has(this.owner.get(x.id)!))
      if (w0.length === w1.length && w0.every((w, i) => Math.abs(w - w1[i]) <= 3) && (this.owns(b) ? kept : !this.commented([b]))) xml = this.owns(b) ? this.slice(src) : this.copied(this.slice(src))
    }
    if (xml === undefined) {
      this.cells++
      try {
        xml = writeTable(this, b)
      } finally {
        this.cells--
      }
    }
    const page = this.breaks.get(b)
    if (page || master !== undefined || (!this.owns(b) && src && this.sty.chain('table', src.attrs['table:style-name']).some((s) => s.attrs['style:master-page-name'] !== undefined))) {
      const at = xml.indexOf('>') + 1
      const tag = /^<table:table(?:[^<>"']|"[^"]*"|'[^']*')*>/.exec(xml)?.[0] ?? xml.slice(0, at)
      const style = getAttr(rootEl(parseRaw(tag.replace(/>$/, '/>')))!, 'table:style-name')
      xml = patched(tag, { 'table:style-name': this.styles.like('table', style, { own: master === undefined && this.owns(b) ? {} : { 'style:master-page-name': master }, groups: { 'style:table-properties': page ?? {} } }) }) + xml.slice(tag.length)
    }
    return xml
  }

  flow(cell: ONode | undefined, blocks: Block[], copy: boolean): string {
    if (cell) return writeFlow(this, cell, blocks, copy)
    const none: ONode = { name: 'table:table-cell', attrs: {}, kids: [] }
    this.source.content.spans.set(none, { s: 0, open: 0, close: 0, e: 0 })
    return writeFlow(this, none, blocks)
  }

  // ------------------------------------------------------------ links, pictures, comments

  hyperlink(link: Link): string | undefined {
    let href: string | undefined
    if (link.anchor !== undefined) {
      let name = link.anchor
      for (const [odf, word] of this.conv.bmNames) if (word === link.anchor) name = odf
      href = '#' + name
    } else if (link.rid !== undefined) href = this.now.rels.get(link.rid)?.target
    return href === undefined ? undefined : `<text:a xlink:type="simple" xlink:href="${escAttr(href)}">`
  }

  /** the path of a picture in the package, put there when it is new */
  private pictureOf(rid: string | undefined): string | undefined {
    const m = rid === undefined ? undefined : this.media.get(rid)
    if (m) this.pictures.set(m.path, m.bytes)
    return m?.path
  }

  private frames = 0
  picture(run: RNode): string {
    const d = drawingOf(run)
    const href = this.pictureOf(d?.rid)
    if (!d || !href) throw new CannotSave('The document has a drawing that cannot be written to an OpenDocument file')
    const parent = this.pkg.styles.get('graphic', 'Graphics') ? ' style:parent-style-name="Graphics"' : ''
    const style = this.styles.add(
      'graphic',
      (n) => `<style:style style:name="${n}" style:family="graphic"${parent}><style:graphic-properties style:vertical-pos="top" style:vertical-rel="baseline" fo:padding="0pt" fo:border="none"/></style:style>`,
    )
    let name: string
    do name = `Image${++this.frames}`
    while (this.source.content.xml.includes(`"${name}"`))
    return (
      `<draw:frame draw:style-name="${escAttr(style)}" draw:name="${name}" text:anchor-type="as-char" svg:width="${d.w}" svg:height="${d.h}">` +
      `${imageXml(href)}${d.descr ? `<svg:desc>${escText(d.descr)}</svg:desc>` : ''}</draw:frame>`
    )
  }

  /** the drawings of a group written so far, by the group and which showing of it (rows that repeat) */
  private drawn = new Map<string, Set<number>>()
  redraw(id: number, runs: RNode[], was = this.original(id).flatMap((a) => (a.t === 'obj' ? [a.node] : []))): string {
    const n = this.rec.nodes[id]!
    const again = this.written.has(id)
    const parts = this.rec.parts.get(id)
    let kept = true
    const one = (el: ONode, run: RNode, old: RNode | undefined): string => {
      const xml = this.source.content.slice(el) ?? ''
      if (old && serialize(old) === serialize(run)) return xml
      const rid = drawingOf(run)?.rid
      const out = old && redrawn(xml, old, run, rid !== drawingOf(old)?.rid ? this.pictureOf(rid) : undefined)
      if (out === undefined) kept = false
      return out ?? xml
    }
    let out: string
    if (parts) {
      const left = new Map<ONode, string>()
      const ats: number[] = []
      for (const run of runs) {
        const at = was.findIndex((r) => drawingId(r) === drawingId(run))
        const el = at < 0 ? undefined : parts[at % parts.length]
        if (el) left.set(el, one(el, run, was[at])), ats.push(at)
        else kept = false
      }
      // (the rest of a group whose drawings stand apart now: what is not shown here is in the part written before)
      const key = `${id}.${Math.floor((ats[0] ?? 0) / parts.length)}`
      const done = this.drawn.get(key)
      const rest = !!done && !ats.some((at) => done.has(at))
      // (one of them again: a copy starts)
      this.drawn.set(key, new Set([...(rest ? done : []), ...ats]))
      out = (left.size && this.regrouped(n, new Set(parts), left, rest)) || (this.source.content.slice(n) ?? '')
    } else out = one(n, runs[0], was.find((r) => drawingId(r) === drawingId(runs[0])) ?? was[0])
    if (!kept) this.warn('A change to a drawing could not be written to the OpenDocument file: it was saved as it was')
    return again ? this.copied(out) : out
  }

  /** a group with those of its drawings that are `left`; what of it is not shown here (lines, connectors) stays, but for `rest` */
  private regrouped(n: ONode, shown: Set<ONode>, left: Map<ONode, string>, rest: boolean): string {
    if (shown.has(n)) return left.get(n) ?? ''
    const drawing = SHAPE.test(n.name)
    if (n.name !== 'draw:g' && n.name !== 'draw:a') return drawing && rest ? '' : (this.source.content.slice(n) ?? '')
    const at = this.span(n)
    let out = this.text(at.s, at.open)
    let pos = at.open
    let [had, has] = [false, false]
    for (const k of children(n)) {
      const xml = this.regrouped(k, shown, left, rest)
      if (SHAPE.test(k.name)) {
        had = true
        if (xml) has = true
      }
      const p = this.span(k)
      out += this.text(pos, p.s) + xml
      pos = p.e
    }
    return had && !has ? '' : out + this.text(pos, at.e)
  }

  private commentOf(num: number, of: DocxComments) {
    const id = of.byNum.get(num)
    return id === undefined ? undefined : of.map.get(id)
  }

  /** '' for a comment of the file that says what it said */
  private commentKey(num: number): string {
    const [a, b] = [this.commentOf(num, this.was.comments), this.commentOf(num, this.now.comments)]
    if (!a || !this.rec.comments[num]) return '+'
    return b && a.text === b.text && a.author.name === b.author.name && !!a.done === !!b.done && a.parent === b.parent ? '' : '*'
  }

  /** whether a comment is one more of one of the file (in a row that repeats) */
  private repeated(num: number): boolean {
    const start = this.rec.comments[num]?.start
    return start !== undefined && this.rec.comments.findIndex((c) => c?.start === start) !== num
  }

  /** the office:name of a comment: the file's, unless another one has it (a new comment, one in a row that repeats) */
  private commentName(num: number): string {
    const start = this.rec.comments[num]?.start
    const own = start === undefined ? undefined : this.rec.nodes[start]!.attrs['office:name']
    if (own !== undefined && !this.repeated(num)) return own
    let name = `__Annotation__oe_${num}`
    while (this.commentNames.has(name)) name += '_'
    return name
  }

  private commentsDone = new Set<string>()
  comment(num: number, end: boolean): string {
    const at = `${num}${end ? 'e' : 's'}`
    if (this.commentsDone.has(at)) return ''
    this.commentsDone.add(at)
    const src = this.rec.comments[num]
    const ranged = this.says.ranged(num)
    const start = src && this.rec.nodes[src.start]
    const name = this.commentName(num)
    if (end) {
      if (src && src.end === undefined) return ''
      if (src && name === start!.attrs['office:name']) return this.slice(this.rec.nodes[src.end!]!)
      return `<office:annotation-end office:name="${escAttr(name)}"/>`
    }
    const own = (xml: string) => (this.repeated(num) ? this.copied(xml) : xml)
    let tag = start ? own(this.tag(start)) : `<office:annotation${ranged ? ` office:name="${escAttr(name)}"` : ''}>`
    if (start && start.attrs['office:name'] !== undefined && name !== start.attrs['office:name']) tag = patched(tag, { 'office:name': name })
    // (one without an end is about the text up to the end of the document when it has a name)
    if (start && !ranged && src.end !== undefined) tag = patched(tag, { 'office:name': undefined })
    const inner = start ? own(this.text(this.span(start).open, this.span(start).close)) : ''
    if (start && !this.commentKey(num)) return `${tag}${inner}</office:annotation>`
    const [a, b] = [this.commentOf(num, this.was.comments), this.commentOf(num, this.now.comments)]
    if (!b) throw new CannotSave('A comment of the document could not be read')
    if (b.parent && !(start && a?.parent === b.parent)) this.warn('Replies to comments are saved in the OpenDocument file as comments of their own')
    if (!!a?.done !== !!b.done) tag = patched(tag, { 'loext:resolved': b.done ? 'true' : undefined })
    if (start && a && a.text === b.text && a.author.name === b.author.name) return `${tag}${inner}</office:annotation>`
    const old = start && children(start).find((k) => k.name === 'text:p')
    const open = old?.attrs['text:style-name'] ? `<text:p text:style-name="${escAttr(old.attrs['text:style-name'])}">` : '<text:p>'
    const date = /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d/.exec(b.time)?.[0]
    const text = (s: string) => escText(s).replace(/\t/g, '<text:tab/>').replace(/^ | $| (?= )/g, '<text:s/>')
    return (
      `${tag}<dc:creator>${escText(b.author.name)}</dc:creator>${date ? `<dc:date>${date}</dc:date>` : ''}` +
      (b.author.initials ? `<meta:creator-initials>${escText(b.author.initials)}</meta:creator-initials>` : '') +
      b.text.split('\n').map((l) => `${open}${text(l)}</text:p>`).join('') +
      '</office:annotation>'
    )
  }

  // ------------------------------------------------------------ the parts

  /** content.xml and styles.xml with the changes */
  run(): { content: string; styles?: string } {
    const wasBody = bodyOf(this.was.document)
    const body = bodyOf(this.now.document)
    if (!wasBody || !body) throw new CannotSave('The document cannot be read')
    this.checkSections(wasBody, body)
    this.readBase(wasBody)
    this.settle(body)
    const root = this.pkg.body('text')!
    const { content } = this.source
    const at = this.span(root)
    // (first: what text looks like under its style depends on it)
    const { inContent, inStyles } = this.restyled()
    const blocks = this.blocksOf(body)
    this.breakPages(blocks)
    const flow = writeFlow(this, root, blocks)
    const list = inContent
    if (at.open === at.close && at.close === at.e) {
      if (flow) list.push({ s: at.s, e: at.e, text: `${this.tag(root)}${flow}</office:text>` })
    } else if (flow !== content.xml.slice(at.open, at.close)) list.push({ s: at.open, e: at.close, text: flow })
    if (this.styles.made.length) list.push(this.append(this.pkg.content, 'office:automatic-styles', this.styles.made.join(''), content.spans))
    let styles: string | undefined
    if (this.styles.named.length || inStyles.length) {
      const map = this.source.styles
      const sroot = this.pkg.stylesRoot
      if (map && sroot) {
        const at = map.spans.get(sroot)!
        const add = this.styles.named.length ? [this.append(sroot, 'office:styles', this.styles.named.join(''), map.spans)] : []
        if (add.length && at.close === at.e) add[0] = { s: at.s, e: at.e, text: `${map.tag(sroot)}${add[0].text}</office:document-styles>` }
        styles = declared(spliced(map.xml, [...inStyles, ...add]), map.tag(sroot)!, map)
      } else {
        const version = this.pkg.content.attrs['office:version'] ?? '1.2'
        const tag = `<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="${escAttr(version)}">`
        styles = declared(`<?xml version="1.0" encoding="UTF-8"?>\n${tag}<office:styles>${this.styles.named.join('')}</office:styles></office:document-styles>`, tag)
      }
    }
    return { content: list.length ? declared(spliced(content.xml, list), this.tag(this.pkg.content), content) : content.xml, styles }
  }

  /** puts XML at the end of a container of the root (made when it is not there) */
  private append(root: ONode, name: string, xml: string, spans: Map<ONode, Span>): Splice {
    const n = child(root, name)
    if (n) {
      const p = spans.get(n)!
      if (p.close === p.e) return { s: p.s, e: p.e, text: `<${name}>${xml}</${name}>` }
      return { s: p.close, e: p.close, text: xml }
    }
    // (both come before the body, the master pages and the automatic styles, after the fonts)
    const next = children(root).find((k) => /^office:(automatic-styles|master-styles|body)$/.test(k.name))
    const at = next ? spans.get(next)!.s : spans.get(root)!.close
    return { s: at, e: at, text: `<${name}>${xml}</${name}>` }
  }

  /** the styles whose look was changed: in content.xml, in styles.xml */
  private restyled(): { inContent: Splice[]; inStyles: Splice[] } {
    const before = new Map(kidsOf(rootEl(parseRaw(this.was.styles)), 'style').map((s) => [getAttr(s, 'w:styleId') ?? '', s]))
    for (const [id, now] of this.defs) {
      const was = before.get(id)
      if (!was || serialize(was) === serialize(now)) continue
      const node = this.styles.styleOf(getAttr(now, 'w:type') === 'character' ? 'text' : 'paragraph', id)
      const at = node && this.source.styles?.spans.get(node)
      if (!node || !at) {
        this.warn(`The changed look of the style “${attrsOf(kidOf(now, 'name')).val ?? id}” was not saved: the OpenDocument file does not define the style`)
        continue
      }
      this.styles.relook(node, was, now, (l) => this.warn(`A change to the style “${displayName(node)}” (${l}) has no counterpart in an OpenDocument file and was not saved`))
    }
    this.styles.keepSizes()
    const within = (spans: Map<ONode, Span> | undefined) => [...this.styles.looks].flatMap(([s, { xml }]) => (spans?.has(s) ? [{ s: spans.get(s)!.s, e: spans.get(s)!.e, text: xml }] : []))
    return { inContent: within(this.source.content.spans), inStyles: within(this.source.styles?.spans) }
  }

  /** page setups are the file's page styles: not written */
  private checkSections(was: RNode, now: RNode) {
    const read = (n: RNode, out: string[] = []): string[] => {
      for (const c of kidsOf(n)) {
        if (local(c.q) === 'sectPr') out.push(serialize(c))
        else if (/^(p|pPr)$/.test(local(c.q))) read(c, out)
      }
      return out
    }
    const [a, b] = [read(was), read(now)]
    if (b.some((s) => !a.includes(s))) throw new CannotSave('Changes to the page setup cannot be saved in an OpenDocument file: undo them, or save the document as DOCX')
    if (b.length < a.length) this.warn('A section that was joined with another one keeps its page style in the OpenDocument file')
  }
}

/** the comments with a start and an end in the body */
function rangesOf(xml: string): (num: number) => boolean {
  const ids = (tag: string) => new Set([...xml.matchAll(new RegExp(`<w:${tag}\\b[^>]*?\\sw:id="(\\d+)"`, 'g'))].map((m) => Number(m[1])))
  const [s, e] = [ids('commentRangeStart'), ids('commentRangeEnd')]
  return (num) => s.has(num) && e.has(num)
}

const NUM_FORMAT = new Map([['decimal', '1'], ['decimalZero', '01'], ['lowerLetter', 'a'], ['upperLetter', 'A'], ['lowerRoman', 'i'], ['upperRoman', 'I'], ['none', '']])

/** a list made in the editor as a list style */
function listStyleXml(name: string, abs: RNode): string {
  const pt = (v: string | undefined) => `${(Number(v) || 0) / 20}pt`
  const levels = kidsOf(abs, 'lvl').map((l) => {
    const at = Number(attrsOf(l).ilvl) + 1
    const text = attrsOf(kidOf(l, 'lvlText')).val ?? ''
    const fmt = attrsOf(kidOf(l, 'numFmt')).val ?? 'decimal'
    const ind = attrsOf(kidOf(kidOf(l, 'pPr'), 'ind'))
    const left = ind.left ?? ind.start
    const first = ind.hanging !== undefined ? -Number(ind.hanging) : Number(ind.firstLine) || 0
    const suff = attrsOf(kidOf(l, 'suff')).val
    const align = attrsOf(kidOf(l, 'lvlJc')).val
    const props =
      `<style:list-level-properties text:list-level-position-and-space-mode="label-alignment"${align === 'right' || align === 'end' ? ' fo:text-align="end"' : align === 'center' ? ' fo:text-align="center"' : ''}>` +
      `<style:list-level-label-alignment text:label-followed-by="${suff === 'space' ? 'space' : suff === 'nothing' ? 'nothing' : 'listtab'}"${suff ? '' : ` text:list-tab-stop-position="${pt(left)}"`} fo:text-indent="${pt(String(first))}" fo:margin-left="${pt(left)}"/></style:list-level-properties>`
    if (fmt === 'bullet') {
      const ch = [...text][0] ?? '•'
      const code = ch.codePointAt(0)!
      return `<text:list-level-style-bullet text:level="${at}" text:bullet-char="${escAttr(code >= 0xe000 && code <= 0xf8ff ? '•' : ch)}">${props}</text:list-level-style-bullet>`
    }
    const m = /^([^%]*)((?:%\d[^%]*)*%\d)([^%]*)$/.exec(text)
    const shown = m ? m[2].split('%').length - 1 : 0
    const start = attrsOf(kidOf(l, 'start')).val
    return (
      `<text:list-level-style-number text:level="${at}"${m?.[1] ? ` style:num-prefix="${escAttr(m[1])}"` : ''}${m?.[3] ? ` style:num-suffix="${escAttr(m[3])}"` : ''} style:num-format="${m ? (NUM_FORMAT.get(fmt) ?? '1') : ''}"` +
      `${start && start !== '1' ? ` text:start-value="${escAttr(start)}"` : ''}${shown > 1 ? ` text:display-levels="${Math.min(shown, at)}"` : ''}>${props}</text:list-level-style-number>`
    )
  })
  return `<text:list-style style:name="${name}">${levels.join('')}</text:list-style>`
}

// ---------------------------------------------------------------- the package

/** a drawing in a group */
const SHAPE = /^(draw:(?!glue-point$)|dr3d:)/

/** what holds a file of its own in the package: a picture, an embedded object */
const HOLDS = new Set(['draw:image', 'draw:object', 'draw:object-ole'])
/** what a package is made of: never taken out with a drawing, whatever the drawing says it shows */
const STRUCTURE = /^(?:mimetype|manifest\.rdf|(?:content|styles|meta|settings)\.xml|(?:META-INF|Configurations2|Basic|Dialogs|Thumbnails)(?:\/.*)?)$/i

/** the file or folder of the package an address in a part of the folder `base` is, in small letters as entries are looked up (undefined: none) */
function inPackage(href: string, base = ''): string | undefined {
  if (/^([a-z][a-z0-9+.-]*:|#|\/\/)/i.test(href)) return undefined
  let path = href.replace(/[?#].*$/s, '')
  try {
    path = decodeURIComponent(path)
  } catch {
    // (as it is written)
  }
  const out = path.startsWith('/') ? [] : base.split('/').filter(Boolean)
  for (const p of path.split('/')) {
    // (above the package: a file beside it)
    if (p === '..' && !out.length) return undefined
    if (p === '..') out.pop()
    else if (p && p !== '.') out.push(p)
  }
  return out.length ? out.join('/').toLowerCase() : undefined
}

/** the addresses in the package that elements of a part in the folder `base` have; `held`: only of the files a drawing holds */
function hrefsOf(root: ONode | undefined, held: boolean, out = new Set<string>(), base = ''): Set<string> {
  for (const k of children(root)) {
    if (!held || HOLDS.has(k.name)) {
      const href = k.attrs['xlink:href'] ?? ''
      const path = inPackage(href, base)
      // (one from the root of a file system is no file of the package: not one a drawing holds)
      if (path && !(held && href.startsWith('/'))) out.add(path)
    }
    hrefsOf(k, held, out, base)
  }
  return out
}

/** the manifest without the files `removed` and with those `added` that it does not list */
function manifestWith(xml: string, added: string[], removed: (path: string) => boolean): string {
  const map = new SourceMap(xml)
  let root: ONode | undefined
  try {
    root = parseOdfXml(xml, map)
  } catch {
    // (told below)
  }
  const at = root && map.spans.get(root)
  const tag = root && map.tag(root)
  if (!root || !at || !tag || map.odd?.includes('damaged')) throw new CannotSave('The list of files in the OpenDocument file (META-INF/manifest.xml) is damaged: pictures cannot be added to it or taken out. Save the document as DOCX')
  const list: Splice[] = []
  const listed = new Set<string>()
  for (const e of children(root)) {
    if (e.name.replace(/^.*:/, '') !== 'file-entry') continue
    const path = Object.entries(e.attrs).find(([k]) => k.replace(/^.*:/, '') === 'full-path')?.[1]
    if (path === undefined) continue
    if (!removed(path)) {
      listed.add(path)
      continue
    }
    const p = map.spans.get(e)!
    let s = p.s
    while (s > at.open && /\s/.test(xml[s - 1])) s--
    list.push({ s, e: p.e, text: '' })
  }
  const p = /^<((?:[\w.-]+:)?)/.exec(tag)![1]
  // (attributes do not take the namespace of a list without a prefix: one is said with them)
  const a = p || 'manifest:'
  const said = p ? '' : ' xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"'
  const entries = added.filter((path) => !listed.has(path)).map((path) => ` <${p}file-entry${said} ${a}full-path="${escAttr(path)}" ${a}media-type="${path.endsWith('.xml') ? 'text/xml' : escAttr(mimeOf(path))}"/>\n`)
  if (entries.length) list.push(at.close === at.e ? { s: at.s, e: at.e, text: `${tag}${entries.join('')}</${p}manifest>` } : { s: at.close, e: at.close, text: entries.join('') })
  return spliced(xml, list)
}

const PARTS = /^word\/(?:footnotes|endnotes|header\d*|footer\d*)\.xml$/

/**
 * The .odt a document was opened from (`file`) with the changes made to the DOCX it is edited as (`docx`, as saved).
 * Fails with `CannotSave` on a change the file has no place for; `warn` is told of what is saved in another way.
 */
export async function docxToOdt(file: Blob, docx: Blob, warn: (text: string) => void): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(file))
  const pkg = await OdfPackage.open(zip, true)
  const rec = new OdtRecord()
  const conv = new OdtConverter(pkg, rec)
  const files = await conv.convert()
  const base = (path: string) => files.get(path) as string | undefined
  const doc = new OpcPackage(await ZipArchive.open(new BlobSource(docx)))
  const part = async (path: string) => (doc.has(path) ? doc.text(path) : undefined)
  const main = 'word/document.xml'
  const document = (await part(main)) ?? ''
  if (TRACKED.test(document)) throw new CannotSave('Changes tracked in the editor cannot be saved in an OpenDocument file: accept or reject them first')
  const names = new Set([...files.keys(), ...doc.zip.list().map((e) => e.name)].filter((n) => PARTS.test(n)))
  for (const n of names) {
    if (base(n) === (await part(n))) continue
    throw new CannotSave(
      /header|footer/.test(n)
        ? 'Changes to headers and footers cannot be saved in an OpenDocument file: undo them, or save the document as DOCX'
        : 'Changes to footnotes cannot be saved in an OpenDocument file: undo them, or save the document as DOCX',
    )
  }

  const rels = await doc.rels(main)
  const comments = await readDocxComments(doc, main, rels)
  const plain = new Map<string, PartData>([...files].filter(([n]) => !n.startsWith('word/media/')))
  const before = new OpcPackage(await ZipArchive.open(new BlobSource(await writeZip(plain))))
  const beforeRels = await before.rels(main)
  const media = new Map<string, { path: string; bytes: Uint8Array }>()
  for (const m of new Set([...document.matchAll(/\sr:embed="([^"]+)"/g)].map((x) => x[1]))) {
    const r = rels.get(m)
    if (r && !r.external && beforeRels.get(m)?.target !== r.target && doc.has(r.target)) {
      const bytes = new Uint8Array(await (await doc.blob(r.target)).arrayBuffer())
      const ext = (sniffImage(bytes) ?? r.target.split('.').pop()!.toLowerCase()).replace(/[^a-z0-9]/g, '') || 'png'
      const name = `Pictures/${hexOf(hash128Bytes(bytes), 32).toUpperCase()}`
      let path = `${name}.${ext}`
      // (a file may have another picture under that name)
      for (let n = 1; zip.has(path) && !sameBytes(await zip.bytes(path), bytes); n++) path = `${name}_${n}.${ext}`
      // (the name as the file has it: entries are looked up in any case)
      media.set(m, { path: zip.get(path)?.name ?? path, bytes })
    }
  }
  const writer = new OdtWriter(
    pkg,
    conv,
    rec,
    { document: base(main)!, numbering: base('word/numbering.xml'), styles: base('word/styles.xml')!, comments: await readDocxComments(before, main, beforeRels) },
    { document, numbering: await part('word/numbering.xml'), styles: (await part('word/styles.xml')) ?? '', comments, rels },
    media,
    warn,
  )
  const { content, styles } = writer.run()

  const changes = new Map<string, PartData | null>()
  if (content !== pkg.source!.content.xml) changes.set('content.xml', utf8Declaration(content))
  if (styles !== undefined && styles !== pkg.source!.styles?.xml) changes.set('styles.xml', utf8Declaration(styles))
  // (what was written is not taken to be right: neither that nothing had to be)
  const checked = async (out: Blob) => {
    const at = await differsAt(out, docx).catch(() => {
      throw new CannotSave('The OpenDocument file that was written cannot be read again: save the document as DOCX')
    })
    if (at !== undefined) warn(`The saved OpenDocument file may not show everything as it is here${at.trim() ? `, first at “${at.trim().slice(0, 40)}”` : ''}: save the document as DOCX too`)
    return out
  }
  if (!changes.size) return checked(new Blob([file], { type: ODT_MIME }))
  for (const [now, was] of [[content, pkg.source!.content.xml], [styles, pkg.source!.styles?.xml]])
    if (now !== undefined && now !== was && unsound(now) && !unsound(was ?? '<x/>')) throw new CannotSave(`The changes cannot be written into the OpenDocument file (${unsound(now)}): save the document as DOCX`)

  // ---- pictures that came and went
  const added = [...writer.pictures.keys()].filter((p) => content.includes(p))
  for (const p of added) if (!zip.has(p)) changes.set(p, writer.pictures.get(p)!)
  // (what anything still points to stays: a background, a link)
  const kept = hrefsOf(parseOdfXml(content), false)
  hrefsOf(styles === undefined ? pkg.stylesRoot : parseOdfXml(styles), false, kept)
  const used = (path: string) => [...kept].some((k) => k === path || k.startsWith(path + '/') || path.startsWith(k + '/'))
  const free = (path: string) => !STRUCTURE.test(path) && !used(path)
  let gone = [...hrefsOf(pkg.content, true)].filter(free)
  const under = (entry: string) => {
    const path = entry.toLowerCase().replace(/\/$/, '')
    // (a folder goes with what is in it when it is a document of its own: an object)
    return gone.some((g) => path === g || (path.startsWith(g + '/') && zip.has(`${g}/content.xml`)))
  }
  // (the documents in the document that stay have pictures too, and one that stays may keep another)
  const inner = gone.length ? zip.list().filter((e) => /.\/(?:content|styles)\.xml$/i.test(e.name)) : []
  for (let e = inner.find((x) => !under(x.name)); e; e = inner.find((x) => !under(x.name))) {
    inner.splice(inner.indexOf(e), 1)
    let root: ONode | undefined
    let whole = false
    try {
      const xml = await zip.text(e.name)
      const map = new SourceMap(xml)
      root = parseOdfXml(xml, map)
      whole = !map.odd
    } catch {
      // (as one that is damaged)
    }
    hrefsOf(root, false, kept, e.name.replace(/\/[^/]*$/, ''))
    // (not all of it to be read: what it needs is not known)
    gone = whole ? gone.filter(free) : []
  }
  for (const e of zip.list()) if (under(e.name)) changes.set(e.name, null)
  if (changes.has('styles.xml') && !zip.has('styles.xml')) added.push('styles.xml')
  // (a signature is of the file as it was)
  const signature = 'META-INF/documentsignatures.xml'
  const signed = zip.has(signature)
  if (signed) {
    changes.set(signature, null)
    warn('The digital signature of the document was removed: it was for the file as it was before the changes')
  }
  if (zip.has('META-INF/manifest.xml') && (added.length || gone.length || signed)) {
    const xml = await zip.text('META-INF/manifest.xml')
    const out = manifestWith(xml, added, (p) => under(p) || p === signature)
    if (out !== xml) changes.set('META-INF/manifest.xml', utf8Declaration(out))
  }
  return checked(await rebuildZip(zip, changes, ODT_MIME, { folders: true }))
}
