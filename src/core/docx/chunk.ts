/**
 * Embedded files of a Word document (`w:altChunk`): a page of HTML, a Word document, RTF or text that report tools put
 * whole into the package, for Word to take over when it opens the file. The same is done here before the document is
 * read: what the embedded file says is written where it stands, as paragraphs and tables of the document itself, so it
 * is shown, edited, printed and saved like any other text. (Word saves such a file without the embedded one as well.)
 *
 * The embedded file is read by the readers that open such a file by itself. Nothing in it is loaded or run: of a page
 * only its text, its look and the pictures it carries are taken.
 */
import { parasToDocx, textToParas } from '../convert'
import { isZip } from '../filetype'
import { htmlToParas } from '../html'
import { importParas } from '../htmlimport'
import { isRtf } from '../legacy'
import { rtfToDocx } from '../legacy/rtf'
import { CHUNK_LIMITS, LimitError } from '../limits'
import { mhtmlToHtml } from '../mhtml'
import { REL_NS, WML_CT, WML_NS, XML_HEAD, wmlNotesXml } from '../ooxml'
import { dirOf, OpcPackage, relativeTarget, relOfType, relsPathFor, resolvePath, type Rel, type Rels } from '../opc'
import { isMhtml } from '../plain'
import { clone, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, setOrdered, type RChild, type RNode } from '../raw'
import { BlobSource, BufferSource } from '../source'
import { readText } from '../textfile'
import { ZipArchive } from '../zip'
import { inside, moved, PPR_ORDER, uriOf, type Scope } from './writer'

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
/** what an embedded file may stand in: where a paragraph may */
const HOLDS = new Set(['body', 'tc', 'sdtContent', 'txbxContent', 'customXml', 'hdr', 'ftr', 'footnote', 'endnote', 'ins', 'del', 'moveFrom', 'moveTo'])
/** what is left out of an embedded document: its pages (they are this document's), its comments, a file in the file */
const LEFT_OUT = new Set(['sectPr', 'altChunk', 'subDoc', 'commentRangeStart', 'commentRangeEnd', 'commentReference'])
const NOTES = { footnoteReference: 'footnote', endnoteReference: 'endnote' } as const
/** Letter less its margins, px: the text area of a document that says none */
const AREA = { w: 624, h: 840 }

/** the parts of the document's text with a relationship to an embedded file */
async function chunkOwners(pkg: OpcPackage, mainPath: string): Promise<string[]> {
  const parts = [...(await pkg.rels(mainPath)).values()].filter((r) => !r.external && /\/(?:header|footer|footnotes|endnotes)$/.test(r.type) && pkg.has(r.target)).map((r) => r.target)
  const out: string[] = []
  for (const part of new Set([mainPath, ...parts])) if ([...(await pkg.rels(part)).values()].some((r) => /\/aFChunk$/i.test(r.type))) out.push(part)
  return out
}

/** whether files are embedded in the document's text (nearly no document has any: nothing of it is read twice) */
export const hasChunks = async (pkg: OpcPackage, mainPath: string) => (await chunkOwners(pkg, mainPath)).length > 0

/** An embedded file that is not shown, in words for the user. */
class NotShown extends Error {}

/** A part of the document that is written to: read once, written once (`flush`). */
class Dest {
  changed = false
  readonly root: RNode
  scope: Scope
  private constructor(readonly pkg: OpcPackage, readonly path: string, readonly nodes: RChild[]) {
    this.root = rootEl(nodes)!
    this.scope = inside(new Map(), this.root.a)
  }

  static async of(pkg: OpcPackage, path: string): Promise<Dest> {
    return new Dest(pkg, path, parseRaw(await pkg.text(path)))
  }

  /** the prefix of the format's own elements */
  get w() {
    return prefixOf(this.root.q)
  }

  /** declares what is declared in `from` and not here, and says of the same prefixes that a reader may ignore them */
  declare(from: Scope, ignorable: string[]) {
    for (const [name, decl] of from) if (name !== 'xmlns' && !this.scope.has(name)) this.root.a += ` ${decl}`
    this.scope = inside(new Map(), this.root.a)
    const mc = [...this.scope].find(([, d]) => /\/markup-compatibility\/2006["']$/.test(d))?.[0].slice(6)
    const add = ignorable.filter((p) => uriOf(this.scope.get(`xmlns:${p}`)) === uriOf(from.get(`xmlns:${p}`)))
    if (!mc || !add.length) return
    const had = (getAttr(this.root, `${mc}:Ignorable`) ?? '').split(/\s+/).filter(Boolean)
    setAttr(this.root, `${mc}:Ignorable`, [...new Set([...had, ...add])].join(' '))
  }

  flush() {
    if (this.changed) this.pkg.setPart(this.path, serialize(this.nodes))
  }
}

/** An embedded file as the Word document it was read as. */
interface Chunk {
  pkg: OpcPackage
  path: string
  rels: Rels
  /** made of a page or a text */
  plain: boolean
  /** its bytes, unpacked: what showing it once more costs */
  size: number
  /** the styles and parts of it that are in the document by now */
  styles: Map<string, string>
  parts: Map<string, string>
  nums?: Map<string, string>
  /** by the part of the document and the part of the file: the document's relationships for those of the file */
  links: Map<string, Map<string, string | undefined>>
  /** its styles, numbering and notes, each read once */
  roots: Map<string, Promise<Root | undefined>>
}

/** A part of an embedded file whose elements are asked for by their ids. */
interface Root {
  path: string
  root: RNode
  scope: Scope
  /** the first element `tag` with this id in its attribute `attr` */
  find(tag: string, attr: string, id: string | undefined): RNode | undefined
}

/** what tracks a change, and has a number for it; the two ends of a range have the same */
const CHANGES = /^(?:ins|del|moveFrom|moveTo|(?:rPr|pPr|tblPr|tblPrEx|tblGrid|trPr|tcPr|numbering)Change|cell(?:Ins|Del|Merge)|((?:move(?:From|To)|customXml(?:Ins|Del|MoveFrom|MoveTo))Range)(?:Start|End))$/

const attrVal = (n: RNode | undefined) => (n ? getAttr(n, 'val', true) : undefined)
const setVal = (n: RNode, name: string, value: string) => {
  // (by its local name: the prefix is the file's)
  const q = [...n.a.matchAll(/([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)].map((m) => m[1]).find((k) => local(k) === name)
  if (q) setAttr(n, q, value)
}
const numeric = (v: string | undefined) => (/^-?\d{1,9}$/.test(v ?? '') ? Number(v) : undefined)
const walk = (list: RChild[], visit: (n: RNode) => void) => {
  for (const n of list) if (isNode(n)) visit(n), walk(n.c, visit)
}

/** a page of HTML as a document; `area`: the room there is for its tables and pictures, px; `anew`: see `Read.anew` */
function pageDocx(html: string, area: { w: number; h: number }, anew: () => void): Promise<Blob> {
  return parasToDocx(importParas(htmlToParas(html, false, { tables: true, anew }), { levels: true }), { area, page: {} })
}

class Taker {
  private left = CHUNK_LIMITS.bytes
  private read = new Map<string, Promise<Chunk>>()
  private owned = new Map<string, Promise<Dest>>()
  private dests = new Map<string, Promise<Dest>>()
  private max = new Map<string, number>()
  private names?: Set<string>
  /** the document's styles by type and name, and their ids */
  private styles?: { named: Map<string, string>; ids: Set<string | undefined> }
  readonly notes = new Set<string>()
  /** a page among them was read otherwise before (see `OpenResult.misnested`) */
  misnested = false
  /** the document has no text beside the embedded files */
  bare = false
  private apart?: boolean

  constructor(private pkg: OpcPackage, private mainPath: string) {}

  private pay(size: number) {
    // (one that holds next to nothing costs something too: a file may name it any number of times)
    size = Math.max(size, 16 * 1024)
    if (size > this.left) throw new NotShown('too large')
    this.left -= size
  }

  /** a part of the document that is written to */
  dest(path: string): Promise<Dest> {
    let d = this.dests.get(path)
    if (!d) this.dests.set(path, (d = Dest.of(this.pkg, path)))
    return d
  }

  /** the document's own part of a type (`styles`, `numbering`, `footnotes`), made when it has none */
  private own(kind: string, empty: string): Promise<Dest> {
    let d = this.owned.get(kind)
    if (!d) {
      this.owned.set(kind, (d = (async () => {
        const rel = relOfType(await this.pkg.rels(this.mainPath), kind)
        if (rel && !rel.external && this.pkg.has(rel.target)) return this.dest(rel.target)
        const dir = dirOf(this.mainPath)
        const path = `${dir ? `${dir}/` : ''}${kind}.xml`
        const free = this.pkg.has(path) ? this.pkg.freeName(dir, kind, 'xml') : path
        this.pkg.setPart(free, empty)
        const dest = await this.dest(free)
        await this.pkg.addRel(this.mainPath, `${REL_NS}/${kind}`, free)
        await this.pkg.setContentType(free, `${WML_CT}.${kind}+xml`)
        dest.changed = true
        return dest
      })()))
    }
    return d
  }

  /** the next free number of its kind, after those in `nodes` */
  private next(kind: string, nodes: () => (string | undefined)[]): number {
    let n = this.max.get(kind) ?? nodes().reduce((m, v) => Math.max(m, numeric(v) ?? 0), 0)
    this.max.set(kind, ++n)
    return n
  }

  /** the embedded file of a relationship, read */
  private chunk(rel: Rel | undefined, area: { w: number; h: number }): Promise<Chunk> {
    if (!rel || rel.external || !this.pkg.has(rel.target)) return Promise.reject(new NotShown(rel?.external ? 'outside the file' : 'missing'))
    // (one made of a page is made for the room there is)
    const key = `${rel.target.toLowerCase()} ${area.w} ${area.h}`
    let c = this.read.get(key)
    if (!c) this.read.set(key, (c = this.load(rel.target, area)))
    return c
  }

  private async load(part: string, area: { w: number; h: number }): Promise<Chunk> {
    const size = this.pkg.zip.get(part)?.size ?? 0
    this.pay(size)
    const bytes = new Uint8Array(await new Response((await this.pkg.stream(part, undefined, Math.max(size, 1))) as BodyInit).arrayBuffer())
    const type = ((await this.pkg.contentType(part)) ?? '').toLowerCase()
    const ext = /\.([^./]+)$/.exec(part)?.[1].toLowerCase() ?? ''
    const own = isZip(bytes)
    let docx: Blob
    if (own) docx = new Blob([bytes as BlobPart])
    else if (isRtf(bytes)) docx = await rtfToDocx(bytes)
    else {
      const head = new TextDecoder('windows-1252').decode(bytes.subarray(0, 4096))
      const packed = isMhtml(head)
      const page = packed || /html|multipart\/related|message\/rfc822/.test(type) || /^(?:x?html?|mht|mhtml)$/.test(ext) || /^[^<]{0,3}\s*(?:<!doctype\s+html|<html)[\s>]/i.test(head)
      if (!page && !/^text\/plain/.test(type) && ext !== 'txt') throw new NotShown('of a type that is not known')
      // (a page says its encoding itself; each part of one saved as one file says its own, and has its pictures there)
      const text = packed ? '' : readText(bytes, type, undefined, undefined, page).text
      const saved = packed ? bytes : page && isMhtml(text) ? new TextEncoder().encode(text) : undefined
      const html = page ? (saved ? mhtmlToHtml(saved, { decoded: !packed }) : text) : ''
      docx = await (page ? pageDocx(html, area, () => void (this.misnested = true)) : parasToDocx(textToParas(text), { area }))
    }
    const zip = await ZipArchive.open(own ? new BufferSource(bytes) : new BlobSource(docx))
    this.pay(zip.list().reduce((n, e) => n + e.size, 0))
    // (a file says how large its parts are: whether that is so is seen before any of it is read whole)
    if (own) for (const e of zip.list()) if (e.method) for (const r = (await zip.stream(e.name, undefined, Math.max(e.size, 1))).getReader(); !(await r.read()).done; );
    const pkg = new OpcPackage(zip)
    const main = await pkg.mainPart()
    if (main.kind !== 'docx') throw new NotShown('no text document')
    return { pkg, path: main.path, rels: await pkg.rels(main.path), plain: !own && !isRtf(bytes), size: pkg.zip.get(main.path)?.size ?? 0, styles: new Map(), parts: new Map(), links: new Map(), roots: new Map() }
  }

  /** the content of the embedded file `rel` names, to stand in `dest` where `to` holds */
  async take(rel: Rel | undefined, dest: Dest, to: () => Scope, area: { w: number; h: number }): Promise<RChild[]> {
    const chunk = await this.chunk(rel, area)
    this.pay(chunk.size)
    const root = rootEl(parseRaw(await chunk.pkg.text(chunk.path)))
    const body = root && kidOf(root, 'body')
    if (!root || !body) throw new NotShown('damaged')
    const nums = chunk.nums ? new Map<string, string>() : (chunk.nums = new Map<string, string>())
    // (a file that is nothing but the embedded one, as report tools write them: it looks as that one says)
    if (this.bare && !relOfType(await this.pkg.rels(this.mainPath), 'styles')) await this.wholeStyles(chunk)
    const from = inside(inside(new Map(), root.a), body.a)
    dest.declare(from, ignorableOf(root))
    const out = kidsOf(body).filter((n) => local(n.q) !== 'sectPr')
    if (chunk.plain && !(await this.spaced())) {
      // (the paragraphs of a page are apart, as when it is opened by itself, also where those of the document are not)
      for (const p of out) {
        const pPr = local(p.q) === 'p' ? (kidOf(p, 'pPr') ?? { q: 'w:pPr', a: '', c: [], self: false }) : undefined
        if (!pPr || kidOf(pPr, 'pStyle') || kidOf(pPr, 'spacing')) continue
        setOrdered(pPr, { q: 'w:spacing', a: ' w:after="160"', c: [], self: true }, 'spacing', PPR_ORDER)
        if (!kidOf(p, 'pPr')) p.c.unshift(pPr)
        p.self = false
      }
    }
    await this.adopt(chunk, await this.links(chunk, chunk.path, chunk.rels, out, from, dest), out, from, dest, nums)
    dest.changed = true
    return out.map((n) => moved(n, from, to()))
  }

  /** the styles of the embedded file as the document's, with the lists they are in and the theme their fonts are of */
  private async wholeStyles(chunk: Chunk) {
    const its = await this.root(chunk, 'styles')
    if (!its) return
    const dest = await this.own('styles', XML_HEAD + serialize([its.root]))
    const all = kidsOf(dest.root, 'style')
    for (const s of all) {
      const id = getAttr(s, 'styleId', true)
      if (id !== undefined) chunk.styles.set(id, id)
    }
    for (const s of all) await this.numbered(chunk, s)
    const theme = relOfType(chunk.rels, 'theme')
    if (theme && !theme.external && chunk.pkg.has(theme.target) && !relOfType(await this.pkg.rels(this.mainPath), 'theme')) await this.pkg.addRel(this.mainPath, theme.type, await this.part(chunk, theme.target))
  }

  /** the list a style of the embedded file is in is the document's for it */
  private async numbered(chunk: Chunk, style: RNode) {
    const ids: RNode[] = []
    walk(style.c, (n) => void (local(n.q) === 'numId' && ids.push(n)))
    for (const n of ids) setVal(n, 'val', await this.num(chunk, attrVal(n) ?? '0', (chunk.nums ??= new Map())))
  }

  /** the part of the embedded file of a type, if it has one */
  private root(chunk: Chunk, type: string): Promise<Root | undefined> {
    let r = chunk.roots.get(type)
    if (!r) {
      chunk.roots.set(type, (r = (async () => {
        const rel = relOfType(chunk.rels, type)
        const root = rel && chunk.pkg.has(rel.target) ? rootEl(parseRaw(await chunk.pkg.text(rel.target))) : undefined
        if (!rel || !root) return undefined
        const by = new Map<string, Map<string | undefined, RNode>>()
        const find: Root['find'] = (tag, attr, id) => {
          let m = by.get(tag)
          if (!m) {
            by.set(tag, (m = new Map()))
            for (const n of kidsOf(root, tag)) if (!m.has(getAttr(n, attr, true))) m.set(getAttr(n, attr, true), n)
          }
          return m.get(id)
        }
        return { path: rel.target, root, scope: inside(new Map(), root.a), find }
      })()))
    }
    return r
  }

  /** whether the document says there is room between its paragraphs */
  private async spaced(): Promise<boolean> {
    if (this.apart === undefined) {
      const rel = relOfType(await this.pkg.rels(this.mainPath), 'styles')
      const root = rel && !rel.external && this.pkg.has(rel.target) ? rootEl(parseRaw(await this.pkg.text(rel.target))) : undefined
      const normal = kidsOf(root, 'style').find((s) => getAttr(s, 'type', true) === 'paragraph' && /^(?:1|true|on)$/.test(getAttr(s, 'default', true) ?? ''))
      const around = [kidOf(kidOf(kidOf(root, 'docDefaults'), 'pPrDefault'), 'pPr'), kidOf(normal, 'pPr')].map((p) => kidOf(p, 'spacing'))
      this.apart = around.some((n) => n && ['before', 'after', 'beforeAutospacing', 'afterAutospacing'].some((k) => !/^(?:0|false|off)?$/.test(getAttr(n, k, true) ?? '')))
    }
    return this.apart
  }

  /** makes elements of a part of the embedded document elements of `dest`: what they name is what it is called there (`links`: its relationships) */
  private async adopt(chunk: Chunk, links: Map<string, string | undefined>, list: RChild[], from: Scope, dest: Dest, nums: Map<string, string>) {
    const marks = new Map<string, string>()
    const goneMarks = new Set<string>()
    const changes = new Map<string, string>()
    const main = dest.path === this.mainPath
    const rec = async (nodes: RChild[], scope: Scope) => {
      for (let i = nodes.length - 1; i >= 0; i--) {
        const n = nodes[i]
        const l = isNode(n) && local(n.q)
        if (l && (LEFT_OUT.has(l) || (l in NOTES && !main))) {
          if (l === 'commentReference') this.notes.add('The comments of an embedded document are not kept')
          if (l === 'altChunk') this.notes.add('A file embedded in an embedded document is not shown')
          nodes.splice(i, 1)
        }
      }
      for (let i = 0; i < nodes.length; i++) {
        const n = nodes[i]
        if (!isNode(n)) continue
        const here = inside(scope, n.a)
        const l = local(n.q)
        if (l === 'pStyle' || l === 'rStyle' || l === 'tblStyle') {
          const id = await this.style(chunk, attrVal(n) ?? '')
          if (id) setVal(n, 'val', id)
          else nodes.splice(i--, 1)
          continue
        }
        if (l === 'numId') setVal(n, 'val', await this.num(chunk, attrVal(n) ?? '0', nums))
        else if (l === 'docPr') setVal(n, 'id', String(this.next(`docPr ${dest.path}`, () => idsOf(dest.nodes, 'docPr'))))
        else if (l === 'bookmarkStart' || l === 'bookmarkEnd') {
          const id = getAttr(n, 'id', true) ?? ''
          if (l === 'bookmarkStart') {
            this.names ??= new Set(namesOf(dest.nodes))
            const name = (getAttr(n, 'name', true) ?? '').toLowerCase()
            // (a name is given once: Word leaves out the later one as well)
            if (this.names.has(name)) goneMarks.add(id)
            else this.names.add(name)
          }
          if (goneMarks.has(id)) {
            nodes.splice(i--, 1)
            continue
          }
          if (!marks.has(id)) marks.set(id, String(this.next(`bookmark ${dest.path}`, () => idsOf(dest.nodes, 'bookmarkStart'))))
          setVal(n, 'id', marks.get(id)!)
        } else if (l === 'footnoteReference' || l === 'endnoteReference') {
          const id = await this.note(chunk, NOTES[l], getAttr(n, 'id', true) ?? '', nums)
          if (id === undefined) {
            nodes.splice(i--, 1)
            continue
          }
          setVal(n, 'id', id)
        } else if (l === 'sdtPr') removeKids(n, (k) => k === 'id' || k === 'dataBinding')
        const change = CHANGES.exec(l)
        if (change && getAttr(n, 'id', true) !== undefined) {
          const key = change[1] && `${change[1]} ${getAttr(n, 'id', true)}`
          const id = (key && changes.get(key)) || String(this.next(`change ${dest.path}`, () => idsOf(dest.nodes, CHANGES)))
          if (key) changes.set(key, id)
          setVal(n, 'id', id)
        }
        if (n.a) relate(n, here, links)
        if (n.c.length) {
          await rec(n.c, here)
          if (!n.c.length) n.self = true
        }
      }
    }
    await rec(list, from)
  }

  /**
   * The document's relationships for those that elements of a part of the embedded file name (a part comes with what it
   * needs). All that are new are put in at once: each time, the document's relationships are read and written whole.
   */
  private async links(chunk: Chunk, part: string, rels: Rels, list: RChild[], from: Scope, dest: Dest): Promise<Map<string, string | undefined>> {
    const key = `${dest.path}\n${part}`
    let known = chunk.links.get(key)
    if (!known) chunk.links.set(key, (known = new Map()))
    const add = new Map<string, { type: string; external: boolean; ids: Map<string, string> }>()
    const seen = new Set(known.keys())
    const rec = async (nodes: RChild[], scope: Scope) => {
      for (const n of nodes) {
        if (!isNode(n) || LEFT_OUT.has(local(n.q))) continue
        const here = inside(scope, n.a)
        for (const [, id] of relNames(n, here)) {
          if (seen.has(id)) continue
          seen.add(id)
          const rel = rels.get(id)
          if (!rel || (!rel.external && !chunk.pkg.has(rel.target))) continue
          const kind = `${rel.type} ${!!rel.external}`
          if (!add.has(kind)) add.set(kind, { type: rel.type, external: !!rel.external, ids: new Map() })
          add.get(kind)!.ids.set(id, rel.external ? rel.target : await this.part(chunk, rel.target))
        }
        if (n.c.length) await rec(n.c, here)
      }
    }
    await rec(list, from)
    for (const { type, external, ids } of add.values()) {
      const made = await this.pkg.addRels(dest.path, type, ids.values(), external)
      for (const [id, target] of ids) known.set(id, made.get(target))
    }
    return known
  }

  private async part(chunk: Chunk, path: string): Promise<string> {
    const key = path.toLowerCase()
    const have = chunk.parts.get(key)
    if (have) return have
    const bytes = new Uint8Array(await (await chunk.pkg.blob(path)).arrayBuffer())
    const [, base, , ext] = /^(.*?)(\d*)\.([^.]+)$/.exec(path.slice(path.lastIndexOf('/') + 1)) ?? [, 'part', '', 'bin']
    const dir = dirOf(path)
    const name = /(?:^|\/)media$/i.test(dir) ? this.pkg.contentName('word/media', 'image', bytes, ext!) : this.pkg.freeName(dir, base || 'part', ext!)
    chunk.parts.set(key, name)
    this.pkg.setPart(name, bytes)
    const type = await chunk.pkg.contentType(path)
    if (type) {
      if (!/^(?:xml|rels)$/i.test(ext!)) await this.pkg.ensureDefaultType(ext!, type)
      if ((await this.pkg.contentType(name)) !== type) await this.pkg.setContentType(name, type)
    }
    const rp = relsPathFor(path)
    if (chunk.pkg.has(rp)) {
      const nodes = parseRaw(await chunk.pkg.text(rp))
      const root = rootEl(nodes)!
      for (const r of kidsOf(root, 'Relationship')) {
        if (getAttr(r, 'TargetMode') === 'External') continue
        const to = resolvePath(dir, getAttr(r, 'Target') ?? '')
        if (chunk.pkg.has(to)) setAttr(r, 'Target', relativeTarget(dirOf(name), await this.part(chunk, to)))
        else root.c = root.c.filter((c) => c !== r)
      }
      this.pkg.setPart(relsPathFor(name), serialize(nodes))
    }
    return name
  }

  /**
   * The document's style for one of the embedded file: the one of the same name (as in Word: the text then looks like the
   * document it is in), else the file's own, put with the others. Undefined: the file has none of that id either.
   */
  private async style(chunk: Chunk, id: string): Promise<string | undefined> {
    const have = chunk.styles.get(id)
    if (have !== undefined) return have
    const part = await this.root(chunk, 'styles')
    const node = part?.find('style', 'styleId', id)
    if (!node || !part) return undefined
    const { root, scope: from } = part
    const dest = await this.own('styles', `${XML_HEAD}<w:styles ${WML_NS}></w:styles>`)
    const nameOf = (s: RNode) => `${getAttr(s, 'type', true) ?? 'paragraph'} ${(attrVal(kidOf(s, 'name')) ?? '').toLowerCase()}`
    if (!this.styles) {
      this.styles = { named: new Map(), ids: new Set() }
      for (const s of kidsOf(dest.root, 'style')) {
        const its = getAttr(s, 'styleId', true)
        this.styles.ids.add(its)
        if (!this.styles.named.has(nameOf(s))) this.styles.named.set(nameOf(s), its ?? id)
      }
    }
    const { named, ids } = this.styles
    const same = named.get(nameOf(node))
    if (same !== undefined) {
      chunk.styles.set(id, same)
      return same
    }
    let its = id
    for (let k = 2; ids.has(its); k++) its = `${id}${k}`
    chunk.styles.set(id, its)
    named.set(nameOf(node), its)
    ids.add(its)
    const copy = clone(node)
    setVal(copy, 'styleId', its)
    setVal(copy, 'default', '0')
    dest.declare(from, ignorableOf(root))
    // (placed before what it names is looked for: styles may name each other)
    dest.root.c.push(copy)
    dest.root.self = false
    for (const l of ['basedOn', 'link', 'next']) {
      const ref = kidOf(copy, l)
      const other = ref && (await this.style(chunk, attrVal(ref) ?? ''))
      if (other) setVal(ref!, 'val', other)
      else if (ref) removeKids(copy, l)
    }
    await this.numbered(chunk, copy)
    dest.root.c[dest.root.c.indexOf(copy)] = moved(copy, from, dest.scope)
    dest.changed = true
    return its
  }

  /** the document's list for one of the embedded file: its definition is put with the document's */
  private async num(chunk: Chunk, id: string, nums: Map<string, string>): Promise<string> {
    if (id === '0') return id
    const have = nums.get(id)
    if (have !== undefined) return have
    const part = await this.root(chunk, 'numbering')
    const node = part?.find('num', 'numId', id)
    let abs = part?.find('abstractNum', 'abstractNumId', attrVal(kidOf(node, 'abstractNumId')))
    // (a list that is of a list style: the definition is the style's)
    const styled = attrVal(kidOf(abs, 'numStyleLink'))
    if (styled) abs = kidsOf(part?.root, 'abstractNum').find((n) => attrVal(kidOf(n, 'styleLink')) === styled) ?? abs
    // (no such list: the paragraph is in none)
    if (!part || !node || !abs) return '0'
    const { root, scope: from } = part
    const dest = await this.own('numbering', `${XML_HEAD}<w:numbering ${WML_NS}></w:numbering>`)
    dest.declare(from, ignorableOf(root))
    const absId = this.next('abstractNum', () => kidsOf(dest.root, 'abstractNum').map((n) => getAttr(n, 'abstractNumId', true)))
    const numId = this.next('num', () => kidsOf(dest.root, 'num').map((n) => getAttr(n, 'numId', true)))
    nums.set(id, String(numId))
    const absCopy = clone(abs)
    const numCopy = clone(node)
    setVal(absCopy, 'abstractNumId', String(absId))
    setVal(numCopy, 'numId', String(numId))
    setVal(kidOf(numCopy, 'abstractNumId')!, 'val', String(absId))
    removeKids(absCopy, (l) => ['nsid', 'tmpl', 'styleLink', 'numStyleLink'].includes(l))
    for (const lvl of [...kidsOf(absCopy, 'lvl'), ...kidsOf(numCopy, 'lvlOverride').flatMap((o) => kidsOf(o, 'lvl'))]) {
      removeKids(lvl, 'lvlPicBulletId')
      const styleRef = kidOf(lvl, 'pStyle')
      const its = styleRef && chunk.styles.get(attrVal(styleRef) ?? '')
      if (its) setVal(styleRef, 'val', its)
      else removeKids(lvl, 'pStyle')
    }
    const at = (l: string) => dest.root.c.findIndex((c) => isNode(c) && local(c.q) === l)
    const end = at('numIdMacAtCleanup')
    dest.root.c.splice(end < 0 ? dest.root.c.length : end, 0, moved(numCopy, from, dest.scope))
    dest.root.c.splice(at('num'), 0, moved(absCopy, from, dest.scope))
    dest.root.self = false
    dest.changed = true
    return String(numId)
  }

  /** a note of the embedded file, put with the document's; its id there */
  private async note(chunk: Chunk, kind: 'footnote' | 'endnote', id: string, nums: Map<string, string>): Promise<string | undefined> {
    const part = await this.root(chunk, `${kind}s`)
    const node = part?.find(kind, 'id', id)
    if (!part || !node) return undefined
    const { root, scope: from } = part
    const dest = await this.own(`${kind}s`, wmlNotesXml(kind, ''))
    const its = String(this.next(kind, () => kidsOf(dest.root, kind).map((n) => getAttr(n, 'id', true))))
    dest.declare(from, ignorableOf(root))
    const copy = clone(node)
    setVal(copy, 'id', its)
    // (the links of all the notes together, with the first)
    const links = chunk.links.get(`${dest.path}\n${part.path}`) ?? (await this.links(chunk, part.path, await chunk.pkg.rels(part.path), root.c, from, dest))
    await this.adopt(chunk, links, copy.c, inside(from, copy.a), dest, nums)
    dest.root.c.push(moved(copy, from, dest.scope))
    dest.root.self = false
    dest.changed = true
    return its
  }

  async flush() {
    for (const d of this.dests.values()) (await d).flush()
  }
}

const idsOf = (nodes: RChild[], tag: string | RegExp) => {
  const out: (string | undefined)[] = []
  walk(nodes, (n) => void ((typeof tag === 'string' ? local(n.q) === tag : tag.test(local(n.q))) && out.push(getAttr(n, 'id', true))))
  return out
}
const namesOf = (nodes: RChild[]) => {
  const out: string[] = []
  walk(nodes, (n) => void (local(n.q) === 'bookmarkStart' && out.push((getAttr(n, 'name', true) ?? '').toLowerCase())))
  return out
}
const hasRuns = (nodes: RChild[]) => {
  let some = false
  walk(nodes, (n) => void (some ||= local(n.q) === 'r'))
  return some
}
const ignorableOf = (root: RNode) => (getAttr(root, 'Ignorable', true) ?? '').split(/\s+/).filter(Boolean)

/** the attributes of an element that name a relationship, and which */
function relNames(n: RNode, scope: Scope): [name: string, id: string][] {
  const out: [string, string][] = []
  for (const [, name, a, b] of n.a.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    const at = name.indexOf(':')
    if (at > 0 && !name.startsWith('xmlns') && /\/relationships["']$/.test(scope.get(`xmlns:${name.slice(0, at)}`) ?? '')) out.push([name, a ?? b])
  }
  return out
}

/** the relationships an element names are the document's; ids that must be one of a kind are left out */
function relate(n: RNode, scope: Scope, links: Map<string, string | undefined>) {
  for (const [, name] of [...n.a.matchAll(/([^\s=]+:(?:paraId|textId))\s*=/g)]) setAttr(n, name, undefined)
  for (const [name, id] of relNames(n, scope)) setAttr(n, name, links.get(id))
}

/** the text area of the section block `at` of the body stands in, px */
function areaAt(body: RNode | undefined, at: number): { w: number; h: number } {
  let sect: RNode | undefined
  for (let i = at; body && i < body.c.length && !sect; i++) {
    const c = body.c[i]
    if (isNode(c)) sect = local(c.q) === 'sectPr' ? c : kidOf(kidOf(c, 'pPr'), 'sectPr')
  }
  const of = (el: string, name: string, or: number) => {
    const n = kidOf(sect, el)
    return numeric(n && getAttr(n, name, true)) ?? or
  }
  if (!kidOf(sect, 'pgSz')) return AREA
  const cols = Math.max(1, Math.min(45, of('cols', 'num', 1)))
  const w = (of('pgSz', 'w', 12240) - of('pgMar', 'left', 1440) - of('pgMar', 'right', 1440) - (cols - 1) * of('cols', 'space', 720)) / cols
  const h = of('pgSz', 'h', 15840) - Math.abs(of('pgMar', 'top', 1440)) - Math.abs(of('pgMar', 'bottom', 1440))
  return w > 720 && h > 720 ? { w: Math.round(w / 15), h: Math.round(h / 15) } : AREA
}

const isBlock = (n: RChild | undefined, tag: string) => isNode(n) && local(n.q) === tag

/**
 * The package with the files embedded in its text (`w:altChunk`) written into it, and what of them is not shown, in
 * words for the user. One that cannot be read stays as it is, and is saved as it is. `misnested`: see `OpenResult`.
 */
export async function withChunks(pkg: OpcPackage, mainPath: string): Promise<{ pkg: OpcPackage; notes: string[]; misnested: boolean }> {
  const taker = new Taker(pkg, mainPath)
  let taken = false
  for (const owner of await chunkOwners(pkg, mainPath)) {
    const rels = await pkg.rels(owner)
    const dest = await taker.dest(owner)
    if (owner === mainPath) taker.bare = !hasRuns(dest.nodes)
    const left = new Set<string>()
    const done = new Set<string>()
    const body = kidOf(dest.root, 'body')
    const rec = async (n: RNode, around: () => Scope, area: () => { w: number; h: number }) => {
      const here = () => inside(around(), n.a)
      for (let i = 0; i < n.c.length; i++) {
        const c = n.c[i]
        if (!isNode(c)) continue
        const room = () => (n === body ? areaAt(body, i) : local(n.q) === 'tc' ? cellArea(n, area()) : area())
        if (local(c.q) !== 'altChunk') {
          await rec(c, here, room)
          continue
        }
        const id = getAttr(c, 'id', true) ?? ''
        try {
          if (!HOLDS.has(local(n.q))) throw new NotShown('where no text can be')
          const got = await taker.take(rels.get(id), dest, here, room())
          // (two tables that meet would be one)
          const before = n.c.slice(0, i).filter(isNode).at(-1)
          const after = n.c.slice(i + 1).find(isNode)
          const apart = (): RNode => ({ q: `${dest.w}p`, a: '', c: [], self: true })
          if (isBlock(got[0], 'tbl') && isBlock(before, 'tbl')) got.unshift(apart())
          if (!got.length || (isBlock(got.at(-1), 'tbl') && (!after || !isBlock(after, 'p')))) got.push(apart())
          n.c.splice(i, 1, ...got)
          i += got.length - 1
          done.add(id)
          taken = true
        } catch (e) {
          left.add(id)
          const why = e instanceof LimitError ? 'too large' : e instanceof NotShown ? e.message : ''
          const what = rels.get(id)?.target.replace(/^.*\//, '') ?? id
          taker.notes.add(`A part of this document is an embedded file that cannot be shown here (${what}${why && `: ${why}`})`)
          if (!why) console.warn('[office-engine] embedded file not read:', (e as Error).message)
        }
      }
    }
    await rec(dest.root, () => new Map(), () => AREA)
    const gone = [...done].filter((id) => !left.has(id))
    if (gone.length) await pkg.dropOrphaned(() => pkg.removeRels(owner, gone))
  }
  await taker.flush()
  const said = { notes: [...taker.notes], misnested: taker.misnested }
  if (!taken) return { pkg, ...said }
  return { pkg: new OpcPackage(await ZipArchive.open(new BlobSource(await pkg.save(DOCX_MIME)))), ...said }
}

/** the text area of a table cell that says how wide it is */
function cellArea(tc: RNode, around: { w: number; h: number }): { w: number; h: number } {
  const tcW = kidOf(kidOf(tc, 'tcPr'), 'tcW')
  const w = tcW && getAttr(tcW, 'type', true) === 'dxa' ? numeric(getAttr(tcW, 'w', true)) : undefined
  return w && w > 360 ? { w: Math.min(around.w, Math.round((w - 216) / 15)), h: around.h } : around
}
