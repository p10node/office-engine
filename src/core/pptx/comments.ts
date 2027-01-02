/**
 * PPTX comments: modern comments (`ppt/comments/modernComment_*.xml` per slide, authors in `ppt/authors.xml`) with
 * replies and resolved state; legacy comments (`ppt/comments/comment*.xml`, `ppt/commentAuthors.xml`), of which one may
 * name another it answers (PowerPoint 2013 to 2019). A slide's comments are written back as modern comments only
 * (PowerPoint repairs a file that has both for the same slide).
 *
 * A thread points at a point of its slide, in slide pixels (96 per inch, as the slide model). One made on a shape goes
 * with it: what is kept is the shape's id and the way from its corner, as the file has it, and where that is on the slide
 * is worked out for the views (`said`). A shape that moves so changes no comment, and one that goes and comes back
 * (an undo) has its comments again, in every copy of a room. While it is gone they are shown where they were last, and
 * a file saved then has them there, on the slide. (Not one a room is joined from: it goes on naming the shape, which may
 * come back, and says beside that where it was, see `gone`.)
 */
import { CommentStore, fileText, guidFrom, mentionsIn, type CommentUser, type DocComment, type ShapePoint, asDateTime, hasZone, isDateTime, isoOf } from '../comments'
import { relsOfType, type OpcPackage, type Rels } from '../opc'
import { el, escAttr, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, rootEl, serialize, setAttr, walkOoxml, type RChild, type RNode } from '../raw'
import { EMU_PER_PX } from '../units'
import { kid, kids, num, parseXml, textOf, type XEl } from '../xml'

const P188 = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main'
const PC = 'http://schemas.microsoft.com/office/powerpoint/2013/main/command'
const AC = 'http://schemas.microsoft.com/office/drawing/2013/main/command'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const REL_MODERN = 'http://schemas.microsoft.com/office/2018/10/relationships/comments'
const REL_AUTHORS = 'http://schemas.microsoft.com/office/2018/10/relationships/authors'
const REL_LEGACY = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
const CT_MODERN = 'application/vnd.ms-powerpoint.comments+xml'
const CT_AUTHORS = 'application/vnd.ms-powerpoint.authors+xml'
const EXT_URI = '{6950BFC3-D8DA-4A85-94F7-54DA5524770B}'
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

interface Author {
  id: string
  name: string
  initials?: string
  userId?: string
  providerId?: string
}

/** the author `a` of the file's list, as a comment says one (none: unknown) */
function saidBy(a: Author | undefined): CommentUser {
  if (!a) return { name: 'Unknown' }
  const u: CommentUser = { name: a.name }
  if (a.initials) u.initials = a.initials
  if (a.userId && a.providerId === 'None' && a.userId !== a.name) u.id = a.userId
  return u
}

/** what a modern comment was read from */
interface PptxOrig {
  /** the author the file named for it, by who they are (`userKey`) */
  people?: Map<string, string>
}

/** who an author is, as a comment says it: the same name, id and initials are the same author */
const userKey = (u: CommentUser) => `${u.name}\n${u.id ?? ''}\n${u.initials ?? ''}`

/** an author as a comment can say one in this format: a name, initials, and an id when it is not the name */
function userOf(u: CommentUser): CommentUser {
  const out: CommentUser = { name: fileText(u.name) }
  const [initials, id] = [u.initials && fileText(u.initials), u.id && fileText(u.id)]
  if (initials) out.initials = initials
  if (id && id !== out.name) out.id = id
  return out
}

/** where the top left corners of the shapes of slide `slide` are on it (px), by the shapes' ids */
type Corners = (slide: string) => Promise<Map<number, { x: number; y: number }>>
type On = { slide: string; x: number; y: number; on: ShapePoint }
/** a thread that goes with a shape */
type Tied = DocComment & { at: On }
/** a shape that is gone, which threads go with, and where its top left corner was on its slide (px) */
export type Gone = [slide: string, shape: number, x: number, y: number]

export class PptxComments extends CommentStore<PptxOrig> {
  constructor(private readonly corners: Corners = async () => new Map()) {
    super()
  }
  /** `corners` of the slides that have a thread on a shape, as last read */
  private known = new Map<string, Awaited<ReturnType<Corners>>>()
  /** and where each of those shapes was seen last: one that is gone leaves its threads there */
  private last = new Map<string, { x: number; y: number }>()

  /** the threads of slide `slide` (undefined: of all) that go with a shape */
  private tied(slide?: string): Tied[] {
    return this.list().filter((c): c is Tied => !!c.at && 'slide' in c.at && !!c.at.on && (slide === undefined || c.at.slide === slide))
  }

  /** the ids of the shapes the threads of `slide` go with, also of those that are gone: no other shape is to get one */
  tiedTo(slide: string): number[] {
    return this.tied(slide).map((c) => c.at.on.shape)
  }

  /** a thread goes with a shape of a slide of which it was not read yet where the shapes are */
  get unsettled(): boolean {
    return this.tied().some((c) => !this.known.has(c.at.slide))
  }

  /** the corner thread place `at` is told from: undefined for that of the slide, or where that of its shape is not known */
  private corner({ slide, on }: { slide: string; on?: ShapePoint }) {
    return on && (this.known.get(slide)?.get(on.shape) ?? this.last.get(`${slide} ${on.shape}`))
  }

  /** Notes where the shapes of `slide` are, before a change that may take one away: a comment made on it elsewhere may still come */
  async look(slide: string) {
    for (const [shape, p] of await this.corners(slide)) this.last.set(`${slide} ${shape}`, p)
  }

  /** a thread is made at `at`: where its shape is by that, when it is gone and was never seen here */
  seen({ slide, x, y, on }: On) {
    const key = `${slide} ${on.shape}`
    if (!this.last.has(key)) this.last.set(key, { x: x - on.x, y: y - on.y })
  }

  /**
   * Reads where the shapes are now that threads go with, and tells the views of the threads that are elsewhere for it
   * (and of those on slide `also`, which just got one, where that was not known before).
   */
  async settle(also?: string) {
    const slides = new Set(this.tied().map((c) => c.at.slide))
    for (const s of slides) {
      const known = this.known.has(s)
      const now = await this.corners(s)
      const all = this.tied(s)
      const were = all.map((c) => this.corner(c.at))
      this.known.set(s, now)
      all.forEach((c, i) => {
        const [was, is] = [were[i], this.corner(c.at)]
        if (is) this.last.set(`${s} ${c.at.on.shape}`, is)
        if ((known || s === also) && (was?.x !== is?.x || was?.y !== is?.y)) this.onChange?.(c.id, c)
      })
    }
  }

  override said(c: DocComment): DocComment {
    if (!c.at || !('slide' in c.at) || !c.at.on) return c
    const { slide, on } = c.at
    const from = this.corner(c.at)
    return from ? { ...c, at: { slide, ...this.point(from.x + on.x, from.y + on.y), on } } : c
  }

  /** the shapes that threads go with and that are gone, with the place each had */
  get gone(): Gone[] {
    const all = this.tied().filter(({ at }) => !this.known.get(at.slide)?.has(at.on.shape))
    return all.flatMap(({ at }) => (((p) => (p ? [[at.slide, at.on.shape, p.x, p.y] as Gone] : []))(this.corner(at))))
  }
  set gone(all: Gone[]) {
    for (const [slide, shape, x, y] of all) this.last.set(`${slide} ${shape}`, { x, y })
  }

  /** the threads as a file saved now has them: on the slide where their shape is gone, see above */
  saved() {
    const gone = new Set(this.gone.map(([slide, shape]) => `${slide} ${shape}`))
    return this.threads().map((t) => {
      const at = t.root.at as Tied['at'] | undefined
      if (!at?.on || !gone.has(`${at.slide} ${at.on.shape}`)) return t
      const { x, y } = this.said(t.root).at as Tied['at']
      return { ...t, root: { ...t.root, at: { slide: at.slide, x, y } } }
    })
  }

  readonly authors = new Map<string, Author>()
  authorsPath?: string
  /** the slide's size (px): a thread points inside it */
  size = { w: Infinity, h: Infinity }
  // (a copy that joins a room opens a snapshot of it: see `CommentStore.ranked`, `CommentStore.whole`)
  protected override ranked = false
  protected override whole = true

  /** a point of the slide as the file holds one: in EMU, inside the slide */
  point(x: number, y: number): { x: number; y: number } {
    const on = (v: number, max: number) => Math.max(0, Math.min(max - 1, Math.round(v * EMU_PER_PX) / EMU_PER_PX))
    return { x: on(x, this.size.w), y: on(y, this.size.h) }
  }

  /** the time of a comment that says none (see `NO_TIME`) */
  undated = ''

  protected override canon(c: DocComment): DocComment {
    const text = fileText(c.text)
    const out: DocComment = { id: c.id, author: userOf(c.author), time: readTime(writeTime(fileText(c.time))) || this.undated, text }
    if (c.parent) out.parent = c.parent
    else if (c.at && 'slide' in c.at) {
      const { slide, on } = c.at
      const emu = (v: number) => Math.round(v * EMU_PER_PX) / EMU_PER_PX
      // (on a shape: only the way from its corner is kept, see above)
      out.at = on ? { slide, ...this.point(on.x, on.y), on: { shape: on.shape, x: emu(on.x), y: emu(on.y) } } : { slide, ...this.point(c.at.x, c.at.y) }
    }
    // The file holds no mention: when it is read they are found again in the text, among the people it lists (a name
    // and an id, the longest name first). Kept the same way here, among the people the comment was given.
    const mentions = mentionsIn(text, (c.mentions ?? []).map(userOf))
    if (mentions) out.mentions = mentions
    if (c.done && !c.parent) out.done = true
    return out
  }
}

const isModern = (type: string) => type === REL_MODERN
const isLegacy = (type: string) => type === REL_LEGACY

/** plain text of a DrawingML text body: paragraphs joined by new lines */
const bodyText = (tx: XEl | undefined) =>
  kids(tx, 'p')
    .map((p) => p.c.map((r) => (r.n === 'r' || r.n === 'fld' ? textOf(kid(r, 't')) : r.n === 'br' ? '\n' : '')).join(''))
    .join('\n')

const readTime = (v: string | undefined) => {
  const t = v ? asDateTime(v) : ''
  return !t || /[zZ]|[+-]\d\d:?\d\d$/.test(t) ? t : t.replace(/(\.\d+)?$/, 'Z')
}
const writeTime = (v: string) => asDateTime(v).replace(/(\.\d+)?Z$/, '.000')
/**
 * A modern comment has to say when it was made (`created` is required). One that does not is read as of when the
 * presentation was last saved (`PptxComments.undated`, the same for every copy of it); where the file does not say
 * that either, this stands for "not known" in the file, and is read as no time.
 */
const NO_TIME = '1970-01-01T00:00:00.000'
const createdOf = (c: DocComment) => writeTime(c.time) || NO_TIME
/**
 * The time of a legacy comment: that of its author's clock, which `timeZoneBias` tells from UTC (PowerPoint 2013 and
 * later; [MS-PPTX] 2.4.3.2). A file that does not say it is read as UTC: a modern comment, as which it is saved, has
 * no other time.
 */
function legacyTime(cm: XEl): string | undefined {
  const t = asDateTime(cm.a.dt ?? '')
  const bias = kids(kid(cm, 'extLst'), 'ext').map((x) => kid(x, 'threadingInfo')?.a.timeZoneBias).find((v) => v !== undefined)
  return t && !hasZone(t) && bias && /^-?\d{1,3}$/.test(bias) ? isoOf(Date.parse(`${t}Z`) + Number(bias) * 60_000) : cm.a.dt
}
const timeOf = (v: string | undefined, undated: string) => (v !== NO_TIME && readTime(v)) || undated

/** when the presentation was last saved, as `docProps/core.xml` says it ('' where it does not) */
async function savedTime(pkg: OpcPackage): Promise<string> {
  if (!pkg.has('docProps/core.xml')) return ''
  const v = /<(?:[\w.-]+:)?modified\b[^>]*>\s*([^<]*?)\s*</.exec(await pkg.text('docProps/core.xml'))?.[1] ?? ''
  return isDateTime(v) ? readTime(writeTime(readTime(v))) : ''
}

/** the comment a legacy one answers, as `author:index` (`p15:parentCm` in its extension list; undefined: none) */
function legacyParent(cm: XEl): string | undefined {
  const up = kids(kid(cm, 'extLst'), 'ext').map((x) => kid(kid(x, 'threadingInfo'), 'parentCm')).find((x) => x)
  return up && `${up.a.authorId}:${up.a.idx}`
}

/** a GUID for a legacy comment: the same every time the file is read */
function legacyId(slide: string, key: string): string {
  let h1 = 0x811c9dc5
  let h2 = 0x01000193
  for (const ch of `${slide}#${key}`) {
    const c = ch.codePointAt(0)!
    h1 = Math.imul(h1 ^ c, 0x01000193) >>> 0
    h2 = Math.imul(h2 ^ c, 0x5bd1e995) >>> 0
  }
  const x = (h1.toString(16).padStart(8, '0') + h2.toString(16).padStart(8, '0') + (h1 ^ h2).toString(16).padStart(8, '0')).toUpperCase()
  return `{${x.slice(0, 8)}-${x.slice(8, 12)}-4${x.slice(13, 16)}-9${x.slice(17, 20)}-${x.slice(20, 24)}00000000}`
}

/** the shape an anchor names (the `id` of its cNvPr): none for one that names the slide only */
function shapeNamed(anchor: string | undefined): number | undefined {
  const m = /<(?:\w+:)?(?:sp|pic|grpSp|graphicFrame|cxnSp)Mk\b[^>]*\sid="(\d+)"/.exec(anchor ?? '')
  return m ? Number(m[1]) : undefined
}

/** where a thread is that the file has at `pos` (px) from the corner of shape `shape`, or of slide `slide` */
const placeAt = (store: PptxComments, slide: string, shape: number | undefined, pos: { x: number; y: number }) => ({
  slide,
  ...store.point(pos.x, pos.y),
  ...(shape ? { on: { shape, x: pos.x, y: pos.y } } : {}),
})

export async function readPptxComments(pkg: OpcPackage, presRels: Rels, slides: { path: string }[], size: { w: number; h: number }, corners?: Corners): Promise<PptxComments> {
  const store = new PptxComments(corners)
  store.size = { w: size.w, h: size.h }
  store.undated = await savedTime(pkg)
  const ar = relsOfType(presRels, 'authors').find((r) => r.type === REL_AUTHORS && !r.external && pkg.has(r.target))
  if (ar) {
    store.authorsPath = ar.target
    for (const a of kids(await pkg.xml(ar.target), 'author')) if (a.a.id) store.authors.set(a.a.id, { id: a.a.id, name: a.a.name ?? '', initials: a.a.initials, userId: a.a.userId, providerId: a.a.providerId })
  }
  const legacyAuthors = new Map<string, { name: string; initials?: string }>()
  const la = relsOfType(presRels, 'commentAuthors').find((r) => !r.external && pkg.has(r.target))
  if (la) for (const a of kids(await pkg.xml(la.target), 'cmAuthor')) legacyAuthors.set(a.a.id ?? '', { name: a.a.name ?? '', initials: a.a.initials })
  const author = (id: string | undefined) => saidBy(id ? store.authors.get(id) : undefined)
  /** the author the file names (by GUID), for the comment that names them */
  const named = (id: string | undefined, u: CommentUser): Map<string, string> | undefined => (id && store.authors.has(id) ? new Map([[userKey(u), id]]) : undefined)
  for (const s of slides) {
    const rels = [...(await pkg.rels(s.path)).values()].filter((r) => !r.external && pkg.has(r.target))
    for (const r of rels.filter((x) => isModern(x.type))) {
      const text = await pkg.text(r.target)
      for (const cm of kids(await pkg.xml(r.target), 'cm')) {
        const id = cm.a.id
        if (!id || store.map.has(id)) continue
        const raw = new RegExp(`<(\\w+:)?cm\\b[^>]*\\sid="${id.replace(/[{}]/g, '\\$&')}"[\\s\\S]*?<\\/\\1cm>`).exec(text)?.[0] ?? ''
        const anchor = /<(\w+:)?(sldMkLst|deMkLst|txMkLst|unknownAnchor)\b(?:[^>]*\/>|[\s\S]*?<\/\1\2>)/.exec(raw)?.[0]
        const pos = kid(cm, 'pos')
        const at = placeAt(store, s.path, shapeNamed(anchor), { x: num(pos?.a.x, 0)! / EMU_PER_PX, y: num(pos?.a.y, 0)! / EMU_PER_PX })
        const root: DocComment = { id, author: author(cm.a.authorId), time: timeOf(cm.a.created, store.undated), text: bodyText(kid(cm, 'txBody')), at }
        if (cm.a.status === 'resolved' || cm.a.status === 'closed') root.done = true
        store.map.set(id, root)
        store.orig.set(id, { people: named(cm.a.authorId, root.author) })
        for (const rp of kids(kid(cm, 'replyLst'), 'reply')) {
          if (!rp.a.id || store.map.has(rp.a.id)) continue
          const reply: DocComment = { id: rp.a.id, parent: id, author: author(rp.a.authorId), time: timeOf(rp.a.created, store.undated), text: bodyText(kid(rp, 'txBody')) }
          store.map.set(rp.a.id, reply)
          store.orig.set(rp.a.id, { people: named(rp.a.authorId, reply.author) })
        }
      }
    }
    const parents = new Map<string, string>()
    for (const r of rels.filter((x) => isLegacy(x.type))) {
      // (with its extension lists: `legacyTime`, `legacyParent`)
      for (const cm of kids(parseXml(await pkg.text(r.target)), 'cm')) {
        const id = legacyId(s.path, `${cm.a.authorId}:${cm.a.idx}`)
        if (store.map.has(id)) continue
        const pos = kid(cm, 'pos')
        const a = legacyAuthors.get(cm.a.authorId ?? '')
        const u: DocComment['author'] = { name: a?.name || 'Unknown' }
        if (a?.initials) u.initials = a.initials
        // legacy positions are in master units (576 per inch)
        const { x, y } = store.point((num(pos?.a.x, 0)! * 96) / 576, (num(pos?.a.y, 0)! * 96) / 576)
        store.map.set(id, { id, author: u, time: timeOf(legacyTime(cm), store.undated), text: textOf(kid(cm, 'text')), at: { slide: s.path, x, y } })
        store.orig.set(id, {})
        const up = legacyParent(cm)
        if (up) parents.set(id, legacyId(s.path, up))
      }
    }
    // A reply may stand before what it answers; one that answers a reply is in the thread of that (threads are one level
    // deep). One that answers no comment of the slide, or itself in the end, stays a thread of its own.
    for (const [id, up] of parents) if (!store.map.has(up)) parents.delete(id)
    for (const id of parents.keys()) {
      const seen = new Set<string>()
      let root = id
      for (let up = parents.get(root); up && !seen.has(root); up = parents.get(root)) {
        seen.add(root)
        root = store.map.get(up)!.parent ?? up
      }
      if (parents.has(root)) continue
      const c = store.map.get(id)!
      c.parent = root
      delete c.at
    }
  }
  // the people mentioned are listed with the authors
  const people = [...store.authors.values()].map((a) => author(a.id))
  for (const c of store.map.values()) {
    const m = mentionsIn(c.text, people)
    if (m) c.mentions = m
  }
  return store
}

// ---------------------------------------------------------------- writing

const txBody = (text: string) =>
  `<p188:txBody><a:bodyPr/><a:lstStyle/>${text
    .split('\n')
    .map((l) => (l ? `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escText(l)}</a:t></a:r></a:p>` : '<a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p>'))
    .join('')}</p188:txBody>`

const ANCHOR = /^(sldMkLst|sldMasterMkLst|deMkLst|txMkLst|unknownAnchor)$/

/** the namespaces and other attributes of a list's root, put together from those of the parts it is written from */
class Root {
  private attrs = new Map<string, string>([
    ['xmlns:a', A],
    ['xmlns:r', R],
    ['xmlns:p188', P188],
  ])
  /**
   * Takes the attributes of `root`; returns what gives an element taken from under it the declarations that cannot
   * stand on the new root (a prefix that means something else there)
   */
  take(root: RNode): (n: RNode) => RNode {
    const own: [string, string][] = []
    for (const [, name, value] of root.a.matchAll(/([\w.:-]+)\s*=\s*"([^"]*)"/g)) {
      const had = this.attrs.get(name)
      if (had === undefined) this.attrs.set(name, value)
      else if (had !== value && name.startsWith('xmlns')) own.push([name, value])
      else if (had !== value && /:Ignorable$/.test(name)) this.attrs.set(name, [...new Set(`${had} ${value}`.split(/\s+/))].join(' '))
    }
    return (n) => {
      for (const [name, value] of own) if (getAttr(n, name) === undefined) setAttr(n, name, value)
      return n
    }
  }
  xml(q: string, body: string): string {
    return `${XML_HEAD}<${q}${[...this.attrs].map(([k, v]) => ` ${k}="${v}"`).join('')}>${body}</${q}>`
  }
}

/** puts `child` into `n` in the place the schema has for it: before the first of the elements named in `before` */
function putBefore(n: RNode, child: RNode, before: string[]) {
  const at = n.c.findIndex((c) => isNode(c) && before.includes(local(c.q)))
  n.c.splice(at < 0 ? n.c.length : at, 0, child)
  n.self = false
}

/** the elements the comments parts `paths` hold, by comment id: what a comment that is written again starts from */
async function keptComments(pkg: OpcPackage, paths: string[], root: Root) {
  const cms = new Map<string, RNode>()
  const replies = new Map<string, RNode>()
  const exts: RNode[] = []
  for (const path of paths) {
    if (!pkg.has(path)) continue
    const top = rootEl(parseRaw(await pkg.text(path)))
    if (!top) continue
    const taken = root.take(top)
    for (const cm of kidsOf(top, 'cm')) {
      cms.set(getAttr(cm, 'id') ?? '', taken(cm))
      for (const reply of kidsOf(kidOf(cm, 'replyLst'), 'reply')) replies.set(getAttr(reply, 'id') ?? '', taken(reply))
    }
    if (!exts.length) exts.push(...kidsOf(top, 'extLst').map(taken))
  }
  return { cms, replies, exts }
}

/** slide id (presentation.xml) and creation id (slide extension) PowerPoint names a slide by */
async function slideMonikers(pkg: OpcPackage, presPath: string, slide: string): Promise<{ sldId: string; cId: string }> {
  const pres = await pkg.text(presPath)
  const rels = await pkg.rels(presPath)
  let sldId = '256'
  for (const m of pres.matchAll(/<(?:\w+:)?sldId\b[^>]*>/g)) {
    const rid = /\s(?:\w+:)?id="(rId[^"]*)"/.exec(m[0])?.[1] ?? /\sr:id="([^"]*)"/.exec(m[0])?.[1]
    if (rid && rels.get(rid)?.target === slide) sldId = /\sid="(\d+)"/.exec(m[0])?.[1] ?? sldId
  }
  const cId = /creationId\b[^>]*\sval="(\d+)"/.exec(await pkg.text(slide))?.[1]
  let h = 0
  for (const ch of slide) h = (Math.imul(h, 31) + ch.charCodeAt(0)) >>> 0
  return { sldId, cId: cId ?? String(h % 4_000_000_000) }
}

/** how a comment names shape `id` of the slide `nodes`: by its kind, its id and the id it was made with, where it has one */
function shapeMoniker(nodes: RChild[], id: number): string {
  let kind = 'sp'
  let made = '{00000000-0000-0000-0000-000000000000}'
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      const own = /^(sp|pic|grpSp|graphicFrame|cxnSp)$/.test(local(c.q)) ? kidOf(kidsOf(c)[0], 'cNvPr') : undefined
      if (!own || Number(getAttr(own, 'id')) !== id) return
      kind = local(c.q)
      for (const x of kidsOf(kidOf(own, 'extLst'), 'ext')) made = getAttr(kidOf(x, 'creationId') ?? x, 'id') ?? made
      return true
    })
  }
  return `<ac:${kind}Mk id="${id}" creationId="${made}"/>`
}

/** the slide's extension list pointing at its comments part `rid` (null: at none) */
function linkSlide(xml: string, rid: string | null): string {
  const ext = new RegExp(`<(\\w+:)?ext\\b[^>]*uri="${EXT_URI.replace(/[{}]/g, '\\$&')}"[\\s\\S]*?<\\/\\1ext>`)
  const root = /<(\w+:)?sld\b[^>]*>/.exec(xml)
  if (!root) return xml
  const P = root[1] ?? ''
  // (the relationships' namespace is declared on the element when the slide does not declare it: the slide's root
  // stays as it is, and the slide without the link is the slide as it was)
  const mine = (P: string) => `<${P}ext uri="${EXT_URI}"><p188:commentRel xmlns:p188="${P188}"${/\sxmlns:r="/.test(root[0]) ? '' : ` xmlns:r="${R}"`} r:id="${rid}"/></${P}ext>`
  if (ext.test(xml)) return xml.replace(ext, rid ? mine(P) : '').replace(new RegExp(`<${P}extLst>\\s*</${P}extLst>`), '')
  if (!rid) return xml
  const out = xml
  const close = out.lastIndexOf(`</${P}sld>`)
  const before = out.slice(0, close).trimEnd()
  const lst = `</${P}extLst>`
  if (before.endsWith(lst)) {
    const at = before.length - lst.length
    return out.slice(0, at) + mine(P) + out.slice(at)
  }
  return out.slice(0, close) + `<${P}extLst>${mine(P)}</${P}extLst>` + out.slice(close)
}

/**
 * Writes into `pkg` (a copy of the presentation's package, made for one save) the comments of every slide that has
 * (or had) some, as modern comments. A comment the file holds as a modern one is its element as it is there
 * (reactions, formatting, tasks, extensions), with what the document says differently now written into it. Nothing
 * is kept from one save to the next. `keep`: the file is one a room is joined from.
 */
export async function writePptxComments(pkg: OpcPackage, presPath: string, store: PptxComments, slides: { path: string }[], keep = false): Promise<void> {
  const threads = keep ? store.threads() : store.saved()
  // The authors this save names: those of the comments there are and the people they mention, and no other (the list
  // is what the comments are, made again at every save). A comment keeps the author the file named for it while it
  // says the same of them; any other is an author made from who they are (the same on every replica and at every save).
  const authors = new Map<string, Author>()
  const authorOf = (c: DocComment | undefined, u: CommentUser): string => {
    const read = c && store.orig.get(c.id)?.people?.get(userKey(u))
    const known = read !== undefined ? store.authors.get(read) : undefined
    if (known) {
      authors.set(known.id, known)
      return known.id
    }
    const uid = u.id ?? u.name
    const id = guidFrom(`pptx author\n${u.name}\n${uid}${u.initials ? `\n${u.initials}` : ''}`)
    if (!authors.has(id)) authors.set(id, { id, name: u.name, initials: u.initials, userId: uid, providerId: 'None' })
    return id
  }
  const mentioned: CommentUser[] = []
  /** `c` as an element of the list: the one the file has for it, with what `c` says differently, else a new one */
  const element = (name: 'cm' | 'reply', c: DocComment, kept: RNode | undefined): RNode => {
    const n = kept ?? el(`p188:${name}`, { id: c.id })
    const was = getAttr(n, 'authorId')
    const known = was === undefined ? undefined : store.authors.get(was)
    if (known && userKey(userOf(saidBy(known))) === userKey(userOf(c.author))) authors.set(known.id, known)
    else setAttr(n, 'authorId', authorOf(c, c.author))
    const created = getAttr(n, 'created')
    if (created === undefined || createdOf({ ...c, time: timeOf(created, store.undated) }) !== createdOf(c)) setAttr(n, 'created', createdOf(c))
    const text = kidOf(n, 'txBody')
    if (!text || fileText(bodyText(parseXml(serialize(text)))) !== fileText(c.text)) {
      const now = parseRaw(txBody(c.text))[0] as RNode
      if (text) n.c[n.c.indexOf(text)] = now
      else putBefore(n, now, ['extLst'])
    }
    for (const u of c.mentions ?? []) mentioned.push(u)
    return n
  }
  for (const s of slides) {
    const list = threads.filter((t) => t.root.at && 'slide' in t.root.at && t.root.at.slide === s.path)
    const rels = [...(await pkg.rels(s.path)).values()].filter((r) => !r.external)
    const modern = rels.filter((r) => isModern(r.type))
    const legacy = rels.filter((r) => isLegacy(r.type))
    if (!list.length && !modern.length && !legacy.length) continue
    const root = new Root()
    const kept = await keptComments(pkg, modern.map((r) => r.target), root)
    // legacy parts go: the slide's comments are written as modern ones
    for (const r of [...legacy, ...(list.length ? modern.slice(1) : modern)]) {
      pkg.setPart(r.target, null)
      await pkg.removeRelsTo(s.path, r.target)
      await pkg.setContentType(r.target, null)
    }
    if (!list.length) {
      pkg.setPart(s.path, linkSlide(await pkg.text(s.path), null))
      continue
    }
    const { sldId, cId } = await slideMonikers(pkg, presPath, s.path)
    const nodes = list.some((t) => t.root.at && 'slide' in t.root.at && t.root.at.on) ? parseRaw(await pkg.text(s.path)) : []
    let body = ''
    for (const t of list) {
      const c = t.root
      const at = c.at as { x: number; y: number; on?: ShapePoint }
      const n = element('cm', c, kept.cms.get(c.id))
      const status = getAttr(n, 'status')
      if ((status === 'resolved' || status === 'closed') !== !!c.done) setAttr(n, 'status', c.done ? 'resolved' : undefined)
      // The anchor read stays while it says where the document has the thread (it may say more: which words of a shape).
      const anchor = n.c.filter(isNode).find((x) => ANCHOR.test(local(x.q)))
      const pos = kidOf(n, 'pos')
      const says = anchor && placeAt(store, s.path, shapeNamed(serialize(anchor)), { x: (Number(pos && getAttr(pos, 'x')) || 0) / EMU_PER_PX, y: (Number(pos && getAttr(pos, 'y')) || 0) / EMU_PER_PX })
      if (!says || says.x !== at.x || says.y !== at.y || says.on?.shape !== at.on?.shape || says.on?.x !== at.on?.x || says.on?.y !== at.on?.y) {
        n.c = n.c.filter((x) => x !== anchor && x !== pos)
        const slide = `<pc:docMk xmlns:pc="${PC}"/><pc:sldMk xmlns:pc="${PC}" cId="${cId}" sldId="${sldId}"/>`
        const list = at.on ? `<ac:deMkLst xmlns:ac="${AC}">${slide}${shapeMoniker(nodes, at.on.shape)}</ac:deMkLst>` : `<pc:sldMkLst xmlns:pc="${PC}">${slide.replaceAll(` xmlns:pc="${PC}"`, '')}</pc:sldMkLst>`
        const to = at.on ?? at
        n.c.unshift(...(parseRaw(`${list}<p188:pos x="${Math.round(to.x * EMU_PER_PX)}" y="${Math.round(to.y * EMU_PER_PX)}"/>`) as RNode[]))
        n.self = false
      }
      const replies = t.replies.map((r) => element('reply', r, kept.replies.get(r.id)))
      const had = kidOf(n, 'replyLst')
      n.c = n.c.filter((x) => x !== had)
      if (replies.length) putBefore(n, { ...(had ?? el('p188:replyLst')), self: false, c: replies }, ['txBody', 'extLst'])
      body += serialize(n)
    }
    // (the people the elements kept name besides their authors: who reacted, who a task is for)
    for (const a of store.authors.values()) if (body.includes(a.id)) authors.set(a.id, a)
    const xml = root.xml('p188:cmLst', body + serialize(kept.exts))
    let path = modern[0]?.target
    let rid = modern[0]?.id
    if (!path) {
      path = `ppt/comments/modernComment_${sldId}_${Number(cId).toString(16).toUpperCase().padStart(8, '0')}.xml`
      if (pkg.has(path)) path = pkg.freeName('ppt/comments', `modernComment_${sldId}_`, 'xml')
      rid = await pkg.addRel(s.path, REL_MODERN, path)
      await pkg.setContentType(path, CT_MODERN)
    }
    pkg.setPart(path, xml)
    pkg.setPart(s.path, linkSlide(await pkg.text(s.path), rid!))
  }
  // People mentioned join the list (their mentions are found again in the text when the file is read), unless one of
  // the authors is who they are: the same name and id, or the same name for a mention that says no id. A copy that
  // read its mentions from a file (found among the authors) and one that was given them then list the same people.
  for (const u of mentioned) {
    const uid = u.id ?? u.name
    if (![...authors.values()].some((a) => a.name === u.name && (u.id === undefined || (a.userId ?? a.name) === uid))) authorOf(undefined, { name: u.name, ...(u.id !== undefined ? { id: u.id } : {}) })
  }
  // (and those the tasks of the presentation name)
  for (const path of pkg.paths().filter((p) => /tasks?\d*\.xml$/i.test(p))) {
    const tasks = await pkg.text(path)
    for (const a of store.authors.values()) if (tasks.includes(a.id)) authors.set(a.id, a)
  }
  if (authors.size) {
    const root = new Root()
    const kept = new Map<string, RNode>()
    const top = store.authorsPath && pkg.has(store.authorsPath) ? rootEl(parseRaw(await pkg.text(store.authorsPath))) : undefined
    if (top) {
      const taken = root.take(top)
      for (const a of kidsOf(top, 'author')) kept.set(getAttr(a, 'id') ?? '', taken(a))
    }
    // (in the order of their ids: the list is the same whatever order the comments were made in)
    const list = [...authors.values()]
      .sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
      .map((a) => {
        const own = kept.get(a.id)
        if (own) return serialize(own)
        return `<p188:author id="${a.id}" name="${escAttr(a.name)}" initials="${escAttr(a.initials ?? '')}" userId="${escAttr(a.userId ?? a.name)}" providerId="${escAttr(a.providerId ?? 'None')}"/>`
      })
      .join('')
    const xml = root.xml('p188:authorLst', list)
    // (the part the file has for them, or one made in `pkg`, the copy of the package this save writes)
    let path = store.authorsPath
    if (!path) {
      path = pkg.has('ppt/authors.xml') ? pkg.freeName('ppt', 'authors', 'xml') : 'ppt/authors.xml'
      await pkg.addRel(presPath, REL_AUTHORS, path)
      await pkg.setContentType(path, CT_AUTHORS)
    }
    pkg.setPart(path, xml)
  } else if (store.authorsPath && pkg.has(store.authorsPath)) {
    // no comment left: the list of the people who wrote them goes too (nothing names them)
    await pkg.removeParts([store.authorsPath])
  }
}

/**
 * A slide without the link to its comments (the link is written when the file is saved: a copy that saved has it, one
 * that did not has none, and they hold the same slide)
 */
export const unlinkedSlide = (xml: string) => linkSlide(xml, null)

/** the comment parts of a slide (left out of a copy of it, removed with it) */
export function isCommentRel(type: string): boolean {
  return isModern(type) || isLegacy(type)
}

