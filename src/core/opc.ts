import { el, getAttr, isNode, kidsOf, local, parseRaw, rootEl, serialize, setAttr, type RChild, type RNode } from './raw'
import { hash128, hash128Bytes, hexOf } from './hash'
import { normalize, ZipArchive } from './zip'
import { crc32, rebuildZip, type PartData, type Dated } from './zipwrite'
import { decodeXml, kid, kids, parseXml, SLIDE_UNDERSTOOD, textOf, utf8Declaration, type XEl } from './xml'
import { declareNamespaces, plainStream, plainXml } from './xmlform'
import { dict } from './dict'

export type DocKind = 'docx' | 'xlsx' | 'pptx'

export interface Rel {
  id: string
  type: string
  target: string
  external: boolean
}

export type Rels = Map<string, Rel>

/** what removing parts takes with it (see `OpcPackage.planRemoval`) */
export interface RemovalPlan {
  /** the parts that go: the ones asked for and the ones only they held up */
  dropped: string[]
  /** the parts that stay and had relationships to a removed part: the ids of those relationships, now gone */
  referrers: { part: string; ids: string[] }[]
}

const MIME: Record<string, string> = dict({
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  jpe: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  ico: 'image/x-icon',
  emf: 'image/emf',
  wmf: 'image/wmf',
  mp4: 'video/mp4',
  m4v: 'video/mp4',
  mov: 'video/quicktime',
  mp3: 'audio/mpeg',
  wav: 'audio/wav',
  m4a: 'audio/mp4',
})

export function mimeOf(path: string): string {
  const ext = path.split('.').pop()?.toLowerCase() ?? ''
  return MIME[ext] ?? 'application/octet-stream'
}

/** Browser-renderable image? (EMF/WMF/TIFF are not.) */
export function isWebImage(path: string): boolean {
  return /\.(png|jpe?g|jpe|gif|bmp|svg|webp|ico)$/i.test(path)
}

export function dirOf(part: string): string {
  const i = part.lastIndexOf('/')
  return i < 0 ? '' : part.slice(0, i)
}

export function resolvePath(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const out = baseDir ? baseDir.split('/') : []
  for (const seg of target.split('/')) {
    if (seg === '..') out.pop()
    else if (seg && seg !== '.') out.push(seg)
  }
  return out.join('/')
}

/** Inverse of resolvePath: target of `abs` relative to directory `fromDir`. */
export function relativeTarget(fromDir: string, abs: string): string {
  const a = fromDir ? fromDir.split('/') : []
  const b = abs.split('/')
  let i = 0
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++
  return [...a.slice(i).map(() => '..'), ...b.slice(i)].join('/')
}

export function relsPathFor(part: string): string {
  const d = dirOf(part)
  const f = part.slice(d.length ? d.length + 1 : 0)
  return (d ? d + '/' : '') + '_rels/' + f + '.rels'
}

/**
 * A part's text as a save writes it: declared as UTF-8, and with every namespace declared that is used in it. A file
 * declares what it used itself, and what was put into it may use more (`r:` of a new link or picture).
 */
const written = (path: string, text: string) => utf8Declaration(/\.xml$/i.test(path) ? declareNamespaces(text) : text)

/** a key compared without case (part names, extensions are; relationship ids compare the same either way here) */
const keyOf = (k: string) => k.toLowerCase()

/** the id of a new relationship: made from its type, target and mode (`k`: the next one, when that one is taken) */
function relId(type: string, target: string, external: boolean, k: number): string {
  // 'R' and 16 hex digits, as the Open XML SDK names the relationships it adds (an xsd:ID: it starts with a letter)
  return 'R' + hexOf(hash128(`${type}\n${target}\n${external ? 'External' : 'Internal'}${k ? `\n${k}` : ''}`), 16)
}

/** whether a relationship id is one made here (`relId`), from what the relationship is */
export const madeId = (id: string) => /^R[0-9a-f]{16}$/.test(id)

const cmpKey = (a: string, b: string) => (keyOf(a) < keyOf(b) ? -1 : keyOf(a) > keyOf(b) ? 1 : a < b ? -1 : a > b ? 1 : 0)

/**
 * Puts `node` among the `tag` children of `root` where the list as it stands says: before the first of them whose key
 * is greater, after the last when none is (`at`: where, when there is none at all). The ones there are keep their
 * places, so taking it out again leaves the list as it was; and two that are put in stand the same whichever went
 * first. Nothing here looks at the file that was opened (see `OpcPackage.ownOrder`).
 */
function placeByKey(root: RNode, tag: string, node: RNode, key: (n: RNode) => string, at: number) {
  let last = -1
  for (let i = 0; i < root.c.length; i++) {
    const c = root.c[i]
    if (!isNode(c) || local(c.q) !== tag) continue
    if (cmpKey(key(c), key(node)) > 0) {
      root.c.splice(i, 0, node)
      return
    }
    last = i
  }
  root.c.splice(last < 0 ? at : last + 1, 0, node)
}

/**
 * Puts the `tag` children of `root` in an order made of which there are, not of the order they were added in: those
 * the file has (`orig`: their keys and places in it) where the file has them, those added after them (`before`: in
 * front of them), by key. The other children (white space between elements) keep their places.
 *
 * `own` (`made`): the order says nothing of the file that was opened (see `OpcPackage.ownOrder`): the children whose
 * key was made here (`madeId`) by key, after the others, which keep the order they stand in (nothing adds one of
 * those to a part that is there, so it is the same wherever they were read from).
 */
function settleOrder(root: RNode, tag: string, key: (n: RNode) => string, orig: Map<string, number>, added: 'before' | 'after', own?: 'made') {
  const slots: number[] = []
  const nodes: RNode[] = []
  root.c.forEach((c, i) => {
    if (isNode(c) && local(c.q) === tag) {
      slots.push(i)
      nodes.push(c)
    }
  })
  const byKey = (a: RNode, b: RNode) => cmpKey(key(a), key(b))
  let order: RNode[]
  if (own === 'made') order = [...nodes.filter((n) => !madeId(key(n))), ...nodes.filter((n) => madeId(key(n))).sort(byKey)]
  else {
    const filed = nodes.filter((n) => orig.has(keyOf(key(n)))).sort((a, b) => orig.get(keyOf(key(a)))! - orig.get(keyOf(key(b)))!)
    const fresh = nodes.filter((n) => !orig.has(keyOf(key(n)))).sort((a, b) => (key(a) < key(b) ? -1 : key(a) > key(b) ? 1 : 0))
    order = added === 'after' ? [...filed, ...fresh] : [...fresh, ...filed]
  }
  slots.forEach((at, i) => (root.c[at] = order[i]))
}

export function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false
  return true
}

/** a part that is a list many edits add to: relationships, content types */
export const isSharedList = (path: string) => /(^|\/)_rels\/[^/]*\.rels$|^\[content_types\]\.xml$/i.test(path)

/** the programs of Office as their files name them, those for Mac too: by these very names Office knows a file of its own */
const OFFICE_NAMES = new Set(['Microsoft Excel', 'Microsoft Macintosh Excel', 'Microsoft Office Word', 'Microsoft Macintosh Word', 'Microsoft Office PowerPoint', 'Microsoft Macintosh PowerPoint', 'Microsoft PowerPoint'])

/**
 * A shared list `current`, with what an edit changed in it (`from` before, `to` after) made in it: the entries the edit
 * added or took away, and no other, since other edits write the same part. Null: no part.
 */
export function patchList(current: string | null, from: string | null, to: string | null): string | null {
  // (nothing else was written since: the part as it was, byte for byte)
  if (current === from) return to
  if (from === to) return current
  const read = (xml: string | null) => {
    const nodes = xml === null ? undefined : parseRaw(xml)
    const root = nodes && rootEl(nodes)
    const entries = new Map<string, RNode>()
    for (const c of root ? kidsOf(root) : []) entries.set(getAttr(c, 'Id') ?? `${local(c.q)} ${(getAttr(c, 'Extension') ?? getAttr(c, 'PartName') ?? '').toLowerCase()}`, c)
    return { nodes, root, entries }
  }
  const now = read(current)
  const was = read(from)
  const next = read(to)
  const out = new Map(now.entries)
  for (const k of was.entries.keys()) if (!next.entries.has(k)) out.delete(k)
  const order = [...out.keys()]
  let after = -1
  for (const [k, n] of next.entries) {
    const old = was.entries.get(k)
    if (!old || serialize([old]) !== serialize([n])) {
      if (!out.has(k)) order.splice(after + 1, 0, k)
      out.set(k, n)
    }
    if (out.has(k)) after = order.indexOf(k)
  }
  if (!out.size && to === null) return null
  const doc = now.root ? now : next.root ? next : was
  if (!doc.root) return null
  doc.root.c = order.flatMap((k) => out.get(k) ?? [])
  doc.root.self = !doc.root.c.length
  return serialize(doc.nodes!)
}

export class OpcPackage {
  private relsCache = new Map<string, Promise<Rels>>()
  private xmlCache = new Map<string, Promise<XEl | undefined>>()
  private contentTypes?: Promise<Map<string, string>>
  /** see `originalKeys` */
  private origKeys = new Map<string, Promise<Map<string, number>>>()
  /** edited parts: normalized path → { path, data } (data null = deleted) */
  private changes = new Map<string, { path: string; data: PartData | null }>()

  constructor(readonly zip: ZipArchive) {}

  /**
   * The order of what is added to the package's lists (the relationships of a part, the content types) says nothing of
   * the file that was opened: it is made of what the lists hold. Set for the documents whose copies do not all open
   * the same file (XLSX, PPTX: a copy that joins a room opens a snapshot of it, in which what the others added since the
   * upload is "of the file"): by the rule that keeps the file's entries first, a part they add next would stand in
   * one place in that copy and in another in theirs. (A DOCX room keeps its upload as the file every copy opens: its
   * packages keep that rule, and their saved bytes.)
   */
  ownOrder = false

  has(path: string) {
    const ch = this.changes.get(normalize(path))
    if (ch) return ch.data !== null
    return this.zip.has(path)
  }

  /**
   * A copy of the package as it is now, sharing its archive: what is changed in one is not in the other. For what a
   * save would write, worked out without writing it (a document's fingerprint).
   */
  fork(): OpcPackage {
    const f = new OpcPackage(this.zip)
    for (const [k, v] of this.changes) f.changes.set(k, v)
    // (the keys of the parts as the file has them: the same archive)
    f.origKeys = this.origKeys
    f.ownOrder = this.ownOrder
    f.onUnsigned = this.onUnsigned
    return f
  }

  /** told by a save that took the digital signatures out */
  onUnsigned?: () => void
  private unsigned = false

  /** the parts of the digital signatures of the package */
  private async signatures(): Promise<string[]> {
    const origins = [...(await this.rels('').catch(() => new Map() as Rels)).values()].filter((r) => !r.external && r.type.endsWith('/digital-signature/origin') && this.has(r.target)).map((r) => r.target)
    return [...new Set([...origins, ...this.paths().filter((p) => /^_xmlsignatures\/(?!_rels\/)/i.test(p))])]
  }

  async signed(): Promise<boolean> {
    return (await this.signatures()).length > 0
  }

  /** Takes the digital signatures out of a package that was changed: they were for the parts as they were. `always`: of any */
  async unsign(always = false): Promise<void> {
    if (!always && !this.dirty) return
    const parts = await this.signatures()
    if (!parts.length) return
    await this.removeParts(parts)
    this.unsigned = true
  }

  /**
   * Every part of the package, by path, with a key of what it holds as a save writes it: CRC-32 and size (of a part
   * as read, the archive's; nothing is read). Two packages with the same keys hold the same parts, as far as a
   * fingerprint tells.
   */
  async partKeys(): Promise<Map<string, string>> {
    const out = new Map<string, string>()
    for (const p of this.paths()) {
      const ch = this.changes.get(normalize(p))
      if (!ch?.data) {
        const e = this.zip.get(p)
        if (e) out.set(p, `${e.crc.toString(16)}.${e.size}`)
        continue
      }
      const d = ch.data
      // (as the save writes it: text with its declaration, in UTF-8)
      const bytes = typeof d === 'string' ? new TextEncoder().encode(written(p, d)) : d instanceof Uint8Array ? d : new Uint8Array(await new Response(d()).arrayBuffer())
      out.set(p, `${crc32(bytes).toString(16)}.${bytes.length}`)
    }
    return out
  }

  get dirty(): boolean {
    return this.changes.size > 0
  }

  /** paths of the parts the package holds now (those added in this session with them, those deleted without) */
  paths(): string[] {
    const out = new Map<string, string>()
    for (const e of this.zip.list()) out.set(normalize(e.name), e.name)
    for (const [k, ch] of this.changes) {
      if (ch.data === null) out.delete(k)
      else out.set(k, ch.path)
    }
    return [...out.values()]
  }

  /** Current text of a part (edited version if any); an XML part in the form the writers rely on (`plainXml`). */
  async text(path: string): Promise<string> {
    const s = await this.asWritten(path)
    return /\.(xml|rels)$/i.test(path) ? plainXml(s) : s
  }

  private async asWritten(path: string): Promise<string> {
    const ch = this.changes.get(normalize(path))
    if (ch) {
      if (ch.data === null) throw new Error(`Missing part: ${path}`)
      if (typeof ch.data === 'string') return ch.data
      if (ch.data instanceof Uint8Array) return decodeXml(ch.data)
      throw new Error(`Part ${path} is a stream`)
    }
    return this.zip.text(path)
  }

  /** Decompressed stream of the current version of a part (edited parts included). */
  async stream(path: string, onRaw?: (consumed: number, total: number) => void, limit?: number): Promise<ReadableStream<Uint8Array>> {
    const ch = this.changes.get(normalize(path))
    if (!ch) return this.zip.stream(path, onRaw, limit)
    if (ch.data === null) throw new Error(`Missing part: ${path}`)
    if (typeof ch.data === 'function') return ch.data()
    const bytes = typeof ch.data === 'string' ? new TextEncoder().encode(ch.data) : ch.data
    return new ReadableStream({
      start(c) {
        c.enqueue(bytes)
        c.close()
      },
    })
  }

  /** the beginning of a part, as `ZipArchive.head` reads it (an edited part is here already: all of it) */
  async head(path: string, enough: (bytes: Uint8Array) => boolean): Promise<Uint8Array> {
    const ch = this.changes.get(normalize(path))
    if (!ch) return this.zip.head(path, enough)
    if (ch.data === null) throw new Error(`Missing part: ${path}`)
    if (typeof ch.data === 'function') return new Uint8Array(await new Response(ch.data()).arrayBuffer())
    return typeof ch.data === 'string' ? new TextEncoder().encode(ch.data) : ch.data
  }

  /** `stream` of an XML part that is going to be changed as text: UTF-8, in the form the writers rely on */
  async plainStream(path: string, onRaw?: (consumed: number, total: number) => void): Promise<ReadableStream<Uint8Array>> {
    return plainStream(await this.stream(path, onRaw))
  }

  /** what a part was set to in this session (null: deleted); undefined when it is as read */
  changed(path: string): PartData | null | undefined {
    return this.changes.get(normalize(path))?.data
  }

  /** whether a part says what the file says: it was not set, or to that again (a change taken back) */
  async asRead(path: string): Promise<boolean> {
    if (this.changed(path) === undefined) return true
    return this.has(path) && this.zip.has(path) && (await this.text(path)) === plainXml(await this.zip.text(path))
  }

  /** whether the file has the relationship `id` of `part` (not one made since, as that to a table cut from another sheet) */
  async hadRel(part: string, id: string): Promise<boolean> {
    const path = relsPathFor(normalize(part))
    return this.zip.has(path) && (await this.zip.text(path)).includes(`"${id}"`)
  }

  private writes = new Map<string, number>()

  /**
   * How often the part was written or taken out: what is kept of a part is kept under this with its name, as a name
   * that was freed is given to another part.
   */
  writesOf(path: string): number {
    return this.writes.get(normalize(path.replace(/^\/+/, ''))) ?? 0
  }

  setPart(path: string, data: PartData | null): void {
    path = path.replace(/^\/+/, '')
    this.writes.set(normalize(path), this.writesOf(path) + 1)
    this.changes.set(normalize(path), { path, data })
    this.xmlCache.delete(path)
    this.forgetRels(path)
    if (/\[content_types\]\.xml$/i.test(path)) this.contentTypes = undefined
  }

  /**
   * What was read of a part's relationships is as good as the part that holds them. (Forgotten with every change of any
   * part, taking 40 pictures out of a deck of 300 slides read the relationships of all slides 40 times.)
   */
  private forgetRels(path: string) {
    const owner = this.ownerOf(path)
    if (owner === undefined) return
    const key = normalize(owner)
    for (const p of this.relsCache.keys()) if (normalize(p) === key) this.relsCache.delete(p)
  }

  /** Takes a change of a part back: it is what the archive has, byte for byte (or no part, where that has none). */
  restore(path: string): void {
    this.changes.delete(normalize(path.replace(/^\/+/, '')))
    this.xmlCache.delete(path)
    this.forgetRels(path)
    if (/\[content_types\]\.xml$/i.test(path)) this.contentTypes = undefined
  }

  /**
   * Refuses a main part that is not XML: a tool that wrote something else there leaves a blank document, and the
   * garbage would be saved back as the document. Refuses one announced larger than `limit` too, before anything is shown.
   */
  async assertXml(path: string, limit?: number): Promise<void> {
    const reader = (await this.stream(path, undefined, limit)).getReader()
    const first = await reader.read()
    await reader.cancel().catch(() => {})
    const b = first.value ?? new Uint8Array(0)
    let i = b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf ? 3 : 0
    // UTF-16 (a byte order mark) is read by the parts' reader
    if ((b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xfe && b[1] === 0xff)) return
    // (UTF-16 without a mark has a zero byte beside every character)
    while (i < b.length && (b[i] === 0x20 || b[i] === 0x09 || b[i] === 0x0a || b[i] === 0x0d || b[i] === 0)) i++
    if (b[i] !== 0x3c) throw new Error(`The file is damaged: its main part “${path}” is ${b.length ? 'not XML' : 'empty'}`)
  }

  /**
   * The format of the package as its main part declares it: a workbook with macros is an .xlsm, a template an .xltx…
   * A file named or typed otherwise is one Excel / Word / PowerPoint refuse to open. Undefined for a plain document.
   */
  async flavor(): Promise<{ ext: string; mime: string } | undefined> {
    const main = await this.mainPart().catch(() => undefined)
    const f = main && FLAVORS[(await this.contentType(main.path)) ?? '']
    return f ? { ext: f[0], mime: f[1] } : undefined
  }

  /** Builds the edited package; unchanged entries are copied without recompression. `type`: of a plain document of its kind. */
  async save(type: string, dated?: Dated): Promise<Blob> {
    type = (await this.flavor())?.mime ?? type
    await this.unsign()
    if (this.unsigned) this.onUnsigned?.()
    await this.ensureContentTypes()
    const m = new Map<string, PartData | null>()
    for (const { path, data } of this.changes.values()) m.set(path, typeof data === 'string' ? written(path, data) : data)
    return rebuildZip(this.zip, m, type, { dated })
  }

  /**
   * The relationship from `part` to `target` (absolute part path, or a URL when `external`): the one it has (the same
   * type, target and mode), or a new one; returns its id. A new relationship's id is made from what it is (`relId`),
   * and the relationships of the part stand in an order that does not depend on the order they were added in (see
   * `settleOrder`): two copies of a document that got the same relationships in another order (collaborators each
   * adding a link, a picture) write the same part.
   */
  async addRel(part: string, type: string, target: string, external = false): Promise<string> {
    return (await this.addRels(part, type, [target], external)).get(target)!
  }

  /**
   * `addRel` for many targets of one type: the relationships part is read and written once. Returns the id of each.
   * `own`: one the part has is taken only when its id is made from what it is, never one of the file: copies of which
   * one was opened from a save that dropped an unused relationship of the file then give a link the same id.
   */
  async addRels(part: string, type: string, targets: Iterable<string>, external = false, own = false): Promise<Map<string, string>> {
    const out = new Map<string, string>()
    const rp = relsPathFor(part)
    let nodes: RChild[] | undefined
    let root: RNode | undefined
    let rels: RNode[] = []
    const ids = new Set<string | undefined>()
    const have = new Map<string, string>()
    let added = false
    for (const target of targets) {
      if (!nodes) {
        nodes = this.has(rp)
          ? parseRaw(await this.text(rp))
          : parseRaw('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
        root = rootEl(nodes)!
        rels = kidsOf(root, 'Relationship')
        for (const r of rels) {
          ids.add(getAttr(r, 'Id'))
          if (getAttr(r, 'Type') !== type || (getAttr(r, 'TargetMode') === 'External') !== external) continue
          const to = getAttr(r, 'Target') ?? ''
          const id = getAttr(r, 'Id')!
          if (!have.has(to) && (!own || madeId(id))) have.set(to, id)
        }
      }
      const to = external ? target : relativeTarget(dirOf(part), target)
      let id = have.get(to)
      if (id === undefined) {
        id = relId(type, to, external, 0)
        // (another relationship with this id: never met, 64 bits; the next id made from it)
        for (let k = 1; ids.has(id); k++) id = relId(type, to, external, k)
        root!.c.push(el('Relationship', external ? { Id: id, Type: type, Target: to, TargetMode: 'External' } : { Id: id, Type: type, Target: to }))
        ids.add(id)
        have.set(to, id)
        added = true
      }
      out.set(target, id)
    }
    if (added) {
      root!.self = false
      settleOrder(root!, 'Relationship', (r) => getAttr(r, 'Id') ?? '', await this.originalKeys(rp, 'Relationship', 'Id'), 'after', this.ownOrder ? 'made' : undefined)
      this.setPart(rp, serialize(nodes!))
    }
    return out
  }

  /**
   * The keys (attribute `attr` of the `tag` elements) of a part as the file has it, by their place in it: those of an
   * XML part the editing added to stand after them (see `settleOrder`). Empty for a part the file does not have.
   */
  private async originalKeys(path: string, tag: string, attr: string): Promise<Map<string, number>> {
    const key = `${normalize(path)}\n${tag}`
    let known = this.origKeys.get(key)
    if (!known) {
      known = (async () => {
        const out = new Map<string, number>()
        if (!this.zip.has(path)) return out
        const root = rootEl(parseRaw(await this.zip.text(path)))
        kidsOf(root, tag).forEach((n, i) => {
          const k = keyOf(getAttr(n, attr) ?? '')
          if (!out.has(k)) out.set(k, i)
        })
        return out
      })()
      this.origKeys.set(key, known)
    }
    return known
  }

  /** removes the relationships of `part` with the ids `ids` */
  async removeRels(part: string, ids: Iterable<string>): Promise<void> {
    const rp = relsPathFor(part)
    const gone = new Set(ids)
    if (!gone.size || !this.has(rp)) return
    const nodes = parseRaw(await this.text(rp))
    const root = rootEl(nodes)!
    root.c = root.c.filter((c) => !(isNode(c) && gone.has(getAttr(c, 'Id') ?? '')))
    this.setRels(rp, nodes)
  }

  /**
   * Writes a relationships part. With `ownOrder`, one that holds no relationship any more is no part: the package is
   * what its parts point at, whether the file that was opened had relationships there or not.
   */
  private setRels(rp: string, nodes: RChild[]) {
    this.setPart(rp, this.ownOrder && !kidsOf(rootEl(nodes), 'Relationship').length ? null : serialize(nodes))
  }

  /** whether a relationship of some part (or of the package) still leads to `part` */
  async referenced(part: string): Promise<boolean> {
    const key = normalize(part)
    for (const p of this.paths()) {
      const owner = this.ownerOf(p)
      if (owner === undefined || (owner && !this.has(owner))) continue
      for (const r of (await this.rels(owner)).values()) if (!r.external && normalize(r.target) === key) return true
    }
    return false
  }

  async removeRelsTo(part: string, target: string): Promise<void> {
    const rp = relsPathFor(part)
    if (!this.has(rp)) return
    const nodes = parseRaw(await this.text(rp))
    const root = rootEl(nodes)!
    const base = dirOf(part)
    root.c = root.c.filter((c) => !(isNode(c) && resolvePath(base, getAttr(c, 'Target') ?? '').toLowerCase() === target.toLowerCase()))
    this.setRels(rp, nodes)
  }

  /** the part a relationships part belongs to (`ppt/slides/_rels/slide1.xml.rels` -> `ppt/slides/slide1.xml`; `_rels/.rels` -> '', the package itself), undefined for any other part */
  private ownerOf(rels: string): string | undefined {
    const m = /^(?:(.*)\/)?_rels\/(.*)\.rels$/i.exec(rels)
    if (!m) return undefined
    return (m[1] ? m[1] + '/' : '') + m[2]
  }

  /** the internal targets of the relationships of `part` ('' is the package itself) that are parts of the package */
  private async linksOf(part: string): Promise<string[]> {
    const out: string[] = []
    for (const r of (await this.rels(part)).values()) if (!r.external && this.has(r.target)) out.push(r.target)
    return out
  }

  /** every part reachable by relationships from `seeds`, never entering `skip` (normalized names); keyed by normalized name */
  private async reach(seeds: string[], skip: Set<string>): Promise<Set<string>> {
    const seen = new Set<string>()
    const queue = [...seeds]
    while (queue.length) {
      const part = queue.pop()!
      for (const t of await this.linksOf(part)) {
        const k = normalize(t)
        if (seen.has(k) || skip.has(k)) continue
        seen.add(k)
        queue.push(t)
      }
    }
    return seen
  }

  /**
   * What removing `roots` (part names) takes with it, without doing it: the parts that go (the roots, and the parts that
   * only the roots held up: reachable from the package root before, not after), and the parts whose relationships
   * point at a root, with the ids of those relationships (the XML that uses them has to let go of them: they
   * would name a part that is not there).
   *
   * Parts that were out of reach before (a file a tool left in the package with nothing pointing at it, and what it
   * points at) are not ours: they stay. So does a part another part still leads to: a picture two slides show.
   */
  async planRemoval(roots: string[]): Promise<RemovalPlan> {
    const rootKeys = new Set(roots.map(normalize))
    const byKey = new Map(this.paths().map((p) => [normalize(p), p]))
    // what the package reaches now; the rest was out of reach already, and stays with what it points at
    const before = await this.reach([''], new Set())
    const seeds = ['']
    for (const [k, p] of byKey) if (!before.has(k) && !rootKeys.has(k) && !/(^|\/)_rels\/.*\.rels$/i.test(k) && k !== '[content_types].xml') seeds.push(p)
    const after = await this.reach(seeds, rootKeys)
    for (const s of seeds) after.add(normalize(s))
    const dropped = new Map<string, string>()
    for (const r of roots) if (this.has(r)) dropped.set(normalize(r), byKey.get(normalize(r)) ?? r)
    // below the roots: what they lead to, and nothing that stays leads to
    const queue = [...dropped.values()]
    while (queue.length) {
      for (const t of await this.linksOf(queue.pop()!)) {
        const k = normalize(t)
        if (dropped.has(k) || after.has(k)) continue
        dropped.set(k, byKey.get(k) ?? t)
        queue.push(t)
      }
    }
    const referrers: RemovalPlan['referrers'] = []
    for (const p of byKey.values()) {
      const owner = this.ownerOf(p)
      if (owner === undefined || dropped.has(normalize(owner))) continue
      const ids = [...(await this.rels(owner)).values()].filter((r) => !r.external && rootKeys.has(normalize(r.target))).map((r) => r.id)
      if (ids.length) referrers.push({ part: owner, ids })
    }
    return { dropped: [...dropped.values()], referrers }
  }

  /**
   * Removes `roots` from the package, with the parts that only they held up (their relationships parts, their
   * content types) and every relationship that pointed at a root. The package stays closed under its relationships:
   * a deleted slide leaves no chart or embedded workbook behind, and no relationship to nothing.
   * Returns the plan, for the caller to take the ids out of the XML that used them (`referrers`).
   */
  async removeParts(roots: string[]): Promise<RemovalPlan> {
    const plan = await this.planRemoval(roots)
    const rootKeys = new Set(roots.map(normalize))
    for (const { part, ids } of plan.referrers) {
      const rp = relsPathFor(part)
      const nodes = parseRaw(await this.text(rp))
      const root = rootEl(nodes)!
      const gone = new Set(ids)
      root.c = root.c.filter((c) => !(isNode(c) && gone.has(getAttr(c, 'Id') ?? '') && rootKeys.has(normalize(resolvePath(dirOf(part), getAttr(c, 'Target') ?? '')))))
      this.setRels(rp, nodes)
    }
    const goneKeys = new Set(plan.dropped.map(normalize))
    for (const p of plan.dropped) {
      this.setPart(p, null)
      if (this.has(relsPathFor(p))) this.setPart(relsPathFor(p), null)
    }
    if (goneKeys.size && this.has('[Content_Types].xml')) {
      const ct = '[Content_Types].xml'
      const nodes = parseRaw(await this.text(ct))
      const root = rootEl(nodes)!
      root.c = root.c.filter((c) => !(isNode(c) && goneKeys.has(normalize(getAttr(c, 'PartName') ?? ''))))
      if (this.ownOrder) {
        // a default type no part needs any more goes with the last part of its extension (the drawing of a sheet's
        // notes, the picture of a slide): the types are what the parts are, whatever the file that was opened listed
        const ext = (p: string) => /\.([^./]+)$/.exec(p)?.[1].toLowerCase()
        const left = new Set(this.paths().map(ext))
        const lost = new Set(plan.dropped.map(ext).filter((e): e is string => !!e && e !== 'xml' && e !== 'rels' && !left.has(e)))
        if (lost.size) root.c = root.c.filter((c) => !(isNode(c) && local(c.q) === 'Default' && lost.has((getAttr(c, 'Extension') ?? '').toLowerCase())))
      }
      this.setPart(ct, serialize(nodes))
    }
    return plan
  }

  /**
   * How many relationships of the package's parts lead to each part: one walk of them all, asked as often as wanted
   * (of the package as it is now).
   */
  async holders(): Promise<(part: string) => number> {
    const n = new Map<string, number>()
    for (const p of this.paths()) {
      const owner = this.ownerOf(p)
      if (owner === undefined) continue
      for (const r of (await this.rels(owner)).values()) if (!r.external) n.set(normalize(r.target), (n.get(normalize(r.target)) ?? 0) + 1)
    }
    return (part) => n.get(normalize(part)) ?? 0
  }

  /**
   * Does `cut`, which takes relationships away, and removes the parts that no relationship leads to any more
   * because of it. What was out of reach before stays, and so does what such a part leads to.
   */
  async dropOrphaned(cut: () => Promise<void>): Promise<void> {
    const before = await this.reach([''], new Set())
    const orphans = this.paths().filter((p) => !before.has(normalize(p)) && !/(^|\/)_rels\/.*\.rels$/i.test(p))
    await cut()
    const after = await this.reach([''], new Set())
    const held = await this.reach(orphans, new Set())
    const lost = this.paths().filter((p) => before.has(normalize(p)) && !after.has(normalize(p)) && !held.has(normalize(p)))
    if (lost.length) await this.removeParts(lost)
  }

  /**
   * Copies `part` under a new name (next to the original), and with it the parts below it that `own` says belong to
   * their holder (`own(type)` of the relationship); the others stay shared, pointed at by the copy as by the original.
   * A duplicated slide's chart is the case: the copy has a chart, a style, colors and an embedded workbook of its own,
   * where editing the chart of one slide would otherwise change the other. Returns the name of the copy.
   */
  async clonePart(part: string, own: (relType: string) => boolean, made = new Map<string, string>()): Promise<string> {
    const key = normalize(part)
    const have = made.get(key)
    if (have) return have
    const file = part.slice(part.lastIndexOf('/') + 1)
    const m = /^(.*?)\d*(\.[^./]+)?$/.exec(file)!
    const dir = dirOf(part)
    let name = ''
    for (let i = 1; ; i++) {
      name = `${dir ? dir + '/' : ''}${m[1]}${i}${m[2] ?? ''}`
      if (!this.has(name) && ![...made.values()].some((v) => normalize(v) === normalize(name))) break
    }
    made.set(key, name)
    this.setPart(name, new Uint8Array(await (await this.blob(part)).arrayBuffer()))
    const ct = await this.contentType(part)
    // an Override only where the extension alone does not give the type
    if (ct && (await this.contentType('x' + (m[2] ?? ''))) !== ct) await this.setContentType(name, ct)
    const rp = relsPathFor(part)
    if (this.has(rp)) {
      const nodes = parseRaw(await this.text(rp))
      const root = rootEl(nodes)!
      for (const c of root.c) {
        if (!isNode(c) || getAttr(c, 'TargetMode') === 'External') continue
        const abs = resolvePath(dirOf(part), getAttr(c, 'Target') ?? '')
        if (!own(getAttr(c, 'Type') ?? '') || !this.has(abs)) continue
        setAttr(c, 'Target', relativeTarget(dirOf(name), await this.clonePart(abs, own, made)))
      }
      this.setPart(relsPathFor(name), serialize(nodes))
    }
    return name
  }

  /**
   * A package without `[Content_Types].xml` (some tools leave it out) opens, but is not one Office opens: the part is
   * written from what the relationships say each part is, when the package is edited or saved.
   */
  private async ensureContentTypes(): Promise<void> {
    if (this.has('[Content_Types].xml')) return
    const kind = (await this.mainPart()).kind
    const types = new Map<string, string>()
    const seen = new Set<string>([''])
    const queue = ['']
    while (queue.length) {
      const part = queue.pop()!
      for (const r of (await this.rels(part)).values()) {
        if (r.external || seen.has(r.target) || !this.has(r.target)) continue
        seen.add(r.target)
        queue.push(r.target)
        const t = r.type.endsWith('/officeDocument') ? MAIN_TYPE[kind] : (REL_TYPE[kind + ':' + r.type.split('/').pop()] ?? REL_TYPE[r.type.split('/').pop()!])
        if (t) types.set(r.target, t)
      }
    }
    const esc = (v: string) => v.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
    const exts = new Map<string, string>([['rels', 'application/vnd.openxmlformats-package.relationships+xml'], ['xml', 'application/xml']])
    for (const p of this.paths()) {
      const ext = (p.split('.').pop() ?? '').toLowerCase()
      if (!exts.has(ext) && mimeOf(p) !== 'application/octet-stream') exts.set(ext, mimeOf(p))
      else if (!exts.has(ext) && ext === 'vml') exts.set(ext, 'application/vnd.openxmlformats-officedocument.vmlDrawing')
    }
    const xml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      [...exts].map(([e, t]) => `<Default Extension="${esc(e)}" ContentType="${esc(t)}"/>`).join('') +
      [...types].map(([p, t]) => `<Override PartName="/${esc(p)}" ContentType="${esc(t)}"/>`).join('') +
      '</Types>'
    this.setPart('[Content_Types].xml', xml)
  }

  /** Ensures a <Default Extension=…> entry exists (for new media types). */
  async ensureDefaultType(ext: string, contentType: string): Promise<void> {
    await this.ensureContentTypes()
    const ct = '[Content_Types].xml'
    const nodes = parseRaw(await this.text(ct))
    const root = rootEl(nodes)!
    if (kidsOf(root, 'Default').some((d) => getAttr(d, 'Extension')?.toLowerCase() === ext.toLowerCase())) return
    const node = el('Default', { Extension: ext, ContentType: contentType })
    if (this.ownOrder) placeByKey(root, 'Default', node, (d) => getAttr(d, 'Extension') ?? '', 0)
    else {
      root.c.unshift(node)
      settleOrder(root, 'Default', (d) => getAttr(d, 'Extension') ?? '', await this.originalKeys(ct, 'Default', 'Extension'), 'before')
    }
    this.setPart(ct, serialize(nodes))
  }

  /**
   * The name of a part holding `bytes`, made from them: `word/media/image-1f0c….png`. The same picture gets the same
   * name on every copy of the document, whatever the order pictures were added in, and one part however many times
   * it is added. (A part of that name holding other bytes: never met, 64 bits; the next name made from it.)
   */
  contentName(dir: string, base: string, bytes: Uint8Array, ext: string): string {
    const h = hash128Bytes(bytes)
    let crc: number | undefined
    for (let k = 0; ; k++) {
      const p = `${dir}/${base}-${hexOf(k ? hash128(`${hexOf(h, 32)}#${k}`) : h, 16)}.${ext}`
      if (!this.has(p)) return p
      const had = this.changed(p)
      if (had !== undefined) {
        if (had instanceof Uint8Array && sameBytes(had, bytes)) return p
        continue
      }
      // A part of the file: the same content when its size and CRC-32 say so (with the 64 bits in its name; nothing is
      // read). Told from the parts changed here only, a picture the file had was stored again under the next name by a
      // copy that opened the saved file, and once by the copy that had added it.
      const e = this.zip.get(p)
      if (e && e.size === bytes.length && e.crc >>> 0 === (crc ??= crc32(bytes))) return p
    }
  }

  /** Free part name like `word/media/image7.png`. */
  freeName(dir: string, base: string, ext: string): string {
    for (let i = 1; ; i++) {
      const p = `${dir}/${base}${i}.${ext}`
      if (!this.has(p)) return p
    }
  }

  async setContentType(partName: string, contentType: string | null): Promise<void> {
    await this.ensureContentTypes()
    const ct = '[Content_Types].xml'
    const nodes = parseRaw(await this.text(ct))
    const root = rootEl(nodes)!
    const pn = '/' + partName.replace(/^\/+/, '')
    root.c = root.c.filter((c) => !(isNode(c) && getAttr(c, 'PartName')?.toLowerCase() === pn.toLowerCase()))
    if (this.ownOrder) {
      if (contentType) placeByKey(root, 'Override', el('Override', { PartName: pn, ContentType: contentType }), (o) => getAttr(o, 'PartName') ?? '', root.c.length)
    } else {
      if (contentType) root.c.push(el('Override', { PartName: pn, ContentType: contentType }))
      settleOrder(root, 'Override', (o) => getAttr(o, 'PartName') ?? '', await this.originalKeys(ct, 'Override', 'PartName'), 'after')
    }
    this.setPart(ct, serialize(nodes))
  }

  /** Parsed XML part (cached). Missing parts resolve to undefined. */
  xml(path: string, cache = true, skip: Set<string> | null = SKIP_EXT): Promise<XEl | undefined> {
    const load = async () => (this.has(path) ? parseXml(await this.text(path), skip ?? undefined) : undefined)
    if (!cache) return load()
    let p = this.xmlCache.get(path)
    if (!p) this.xmlCache.set(path, (p = load()))
    return p
  }

  /** A chart part (cached), with the extensions other parts are read without: the texts of its labels taken from cells are in one. */
  chartXml(path: string): Promise<XEl | undefined> {
    return this.xml(path, true, null)
  }

  private of2007?: Promise<boolean>

  /**
   * Whether the file says it was written by Office 2007 or earlier: a program of Office by name, and an `AppVersion`
   * below 13 (other programs write both: "Microsoft Excel" and 12.0000, or 3.1). Office reads such a file by the rules
   * of 2007 where an element is left out, and one of any other program, or of no name, by those of later versions.
   */
  ofOffice2007(): Promise<boolean> {
    return (this.of2007 ??= (async () => {
      const rel = relOfType(await this.rels(''), 'extended-properties')
      const app = rel && !rel.external ? await this.xml(rel.target, false) : undefined
      return OFFICE_NAMES.has(textOf(kid(app, 'Application'))) && Number.parseInt(textOf(kid(app, 'AppVersion')), 10) < 13
    })().catch(() => false))
  }

  /** A part parsed anew for a reader that understands `understood` of what `mc:AlternateContent` offers. */
  async xmlFor(path: string, understood: ReadonlySet<string>, undrawn?: (held: XEl[]) => boolean): Promise<XEl | undefined> {
    return this.has(path) ? parseXml(await this.text(path), SKIP_EXT, understood, false, undrawn) : undefined
  }

  /** A slide, or a part like one (a layout, a master, notes), parsed anew: see `TreeBuilderOptions.items`. */
  async slideXml(path: string): Promise<XEl | undefined> {
    return this.has(path) ? parseXml(await this.text(path), SKIP_EXT, SLIDE_UNDERSTOOD, true) : undefined
  }

  rels(part: string): Promise<Rels> {
    let p = this.relsCache.get(part)
    if (!p) {
      p = (async () => {
        const map: Rels = new Map()
        const rp = relsPathFor(part)
        if (!this.has(rp)) return map
        const root = parseXml(await this.text(rp))
        const base = dirOf(part)
        for (const r of kids(root, 'Relationship')) {
          const external = r.a.TargetMode === 'External'
          const target = r.a.Target ?? ''
          map.set(r.a.Id, {
            id: r.a.Id,
            type: r.a.Type ?? '',
            external,
            target: external ? target : resolvePath(base, target),
          })
        }
        return map
      })()
      this.relsCache.set(part, p)
    }
    return p
  }

  async contentType(path: string): Promise<string | undefined> {
    if (!this.contentTypes) {
      this.contentTypes = (async () => {
        const m = new Map<string, string>()
        if (!this.has('[Content_Types].xml')) return m
        const root = parseXml(await this.text('[Content_Types].xml'))
        for (const d of kids(root, 'Default')) m.set('ext:' + (d.a.Extension ?? '').toLowerCase(), d.a.ContentType)
        for (const o of kids(root, 'Override')) m.set((o.a.PartName ?? '').replace(/^\//, '').toLowerCase(), o.a.ContentType)
        return m
      })()
    }
    const m = await this.contentTypes
    const key = path.toLowerCase()
    return m.get(key) ?? m.get('ext:' + (key.split('.').pop() ?? ''))
  }

  async blob(path: string): Promise<Blob> {
    const ch = this.changes.get(normalize(path))
    const bytes = ch && ch.data !== null && typeof ch.data !== 'function' ? (typeof ch.data === 'string' ? new TextEncoder().encode(ch.data) : ch.data) : await this.zip.bytes(path)
    return new Blob([bytes as BlobPart], { type: mimeOf(path) })
  }

  async mainPart(): Promise<{ path: string; kind: DocKind }> {
    const rels = await this.rels('')
    let path: string | undefined
    for (const r of rels.values()) if (r.type.endsWith('/officeDocument')) path = r.target
    const candidates: [string, DocKind][] = [
      ['word/document.xml', 'docx'],
      ['xl/workbook.xml', 'xlsx'],
      ['ppt/presentation.xml', 'pptx'],
    ]
    if (!path) path = candidates.find(([p]) => this.zip.has(p))?.[0]
    if (!path || !this.has(path)) throw new Error('The file is a ZIP archive but not an Office document: it has no Word, Excel or PowerPoint main part (a damaged file, or another kind of archive)')
    const ct = (await this.contentType(path)) ?? ''
    if (/ms-excel\.sheet\.binary/i.test(ct) || /(?:^|\/)xl\/workbook\.bin$/i.test(path)) throw new Error('This is an Excel binary workbook (.xlsb), which cannot be opened here: open it in Excel and save it as .xlsx')
    let kind: DocKind | undefined
    if (ct.includes('wordprocessingml')) kind = 'docx'
    else if (ct.includes('spreadsheetml')) kind = 'xlsx'
    else if (ct.includes('presentationml')) kind = 'pptx'
    else kind = candidates.find(([p]) => path!.toLowerCase().startsWith(p.split('/')[0] + '/'))?.[1]
    if (!kind) throw new Error(`Unsupported document type (${ct || path})`)
    return { path, kind }
  }
}

const OOXML = 'application/vnd.openxmlformats-officedocument.'
const MAIN_TYPE: Record<DocKind, string> = {
  docx: OOXML + 'wordprocessingml.document.main+xml',
  xlsx: OOXML + 'spreadsheetml.sheet.main+xml',
  pptx: OOXML + 'presentationml.presentation.main+xml',
}
/** the content type of a part by the type of the relationship to it (`kind:` first, for a type the formats share) */
const REL_TYPE: Record<string, string> = {
  theme: OOXML + 'theme+xml',
  'core-properties': 'application/vnd.openxmlformats-package.core-properties+xml',
  'extended-properties': OOXML + 'extended-properties+xml',
  'custom-properties': OOXML + 'custom-properties+xml',
  drawing: OOXML + 'drawing+xml',
  chart: OOXML + 'drawingml.chart+xml',
  'docx:styles': OOXML + 'wordprocessingml.styles+xml',
  'docx:settings': OOXML + 'wordprocessingml.settings+xml',
  'docx:numbering': OOXML + 'wordprocessingml.numbering+xml',
  'docx:fontTable': OOXML + 'wordprocessingml.fontTable+xml',
  'docx:webSettings': OOXML + 'wordprocessingml.webSettings+xml',
  'docx:footnotes': OOXML + 'wordprocessingml.footnotes+xml',
  'docx:endnotes': OOXML + 'wordprocessingml.endnotes+xml',
  'docx:comments': OOXML + 'wordprocessingml.comments+xml',
  'docx:header': OOXML + 'wordprocessingml.header+xml',
  'docx:footer': OOXML + 'wordprocessingml.footer+xml',
  'xlsx:styles': OOXML + 'spreadsheetml.styles+xml',
  'xlsx:worksheet': OOXML + 'spreadsheetml.worksheet+xml',
  'xlsx:sharedStrings': OOXML + 'spreadsheetml.sharedStrings+xml',
  'xlsx:calcChain': OOXML + 'spreadsheetml.calcChain+xml',
  'xlsx:table': OOXML + 'spreadsheetml.table+xml',
  'xlsx:comments': OOXML + 'spreadsheetml.comments+xml',
  'xlsx:externalLink': OOXML + 'spreadsheetml.externalLink+xml',
  'pptx:slide': OOXML + 'presentationml.slide+xml',
  'pptx:slideMaster': OOXML + 'presentationml.slideMaster+xml',
  'pptx:slideLayout': OOXML + 'presentationml.slideLayout+xml',
  'pptx:notesSlide': OOXML + 'presentationml.notesSlide+xml',
  'pptx:notesMaster': OOXML + 'presentationml.notesMaster+xml',
  'pptx:handoutMaster': OOXML + 'presentationml.handoutMaster+xml',
  'pptx:presProps': OOXML + 'presentationml.presProps+xml',
  'pptx:viewProps': OOXML + 'presentationml.viewProps+xml',
  'pptx:tableStyles': OOXML + 'presentationml.tableStyles+xml',
  'pptx:commentAuthors': OOXML + 'presentationml.commentAuthors+xml',
  'pptx:comments': OOXML + 'presentationml.comments+xml',
}

/** the formats other than the plain document (docx, xlsx, pptx), by the content type of the main part: extension, media type */
const FLAVORS: Record<string, [string, string]> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml': ['dotx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.template'],
  'application/vnd.ms-word.document.macroEnabled.main+xml': ['docm', 'application/vnd.ms-word.document.macroEnabled.12'],
  'application/vnd.ms-word.template.macroEnabledTemplate.main+xml': ['dotm', 'application/vnd.ms-word.template.macroEnabled.12'],
  'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml': ['xltx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.template'],
  'application/vnd.ms-excel.sheet.macroEnabled.main+xml': ['xlsm', 'application/vnd.ms-excel.sheet.macroEnabled.12'],
  'application/vnd.ms-excel.template.macroEnabled.main+xml': ['xltm', 'application/vnd.ms-excel.template.macroEnabled.12'],
  'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml': ['potx', 'application/vnd.openxmlformats-officedocument.presentationml.template'],
  'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml': ['ppsx', 'application/vnd.openxmlformats-officedocument.presentationml.slideshow'],
  'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml': ['pptm', 'application/vnd.ms-powerpoint.presentation.macroEnabled.12'],
  'application/vnd.ms-powerpoint.template.macroEnabled.main+xml': ['potm', 'application/vnd.ms-powerpoint.template.macroEnabled.12'],
  'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml': ['ppsm', 'application/vnd.ms-powerpoint.slideshow.macroEnabled.12'],
}

export function relOfType(rels: Rels, suffix: string): Rel | undefined {
  for (const r of rels.values()) if (r.type.endsWith('/' + suffix)) return r
  return undefined
}

export function relsOfType(rels: Rels, suffix: string): Rel[] {
  return [...rels.values()].filter((r) => r.type.endsWith('/' + suffix))
}

export const SKIP_EXT = new Set(['extLst'])
