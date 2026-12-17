/**
 * PPTX comments: modern comments (`ppt/comments/modernComment_*.xml` per slide, authors in `ppt/authors.xml`) with
 * replies and resolved state; legacy comments (`ppt/comments/comment*.xml`, `ppt/commentAuthors.xml`) are read as
 * one-comment threads. A slide's comments are written back as modern comments only (PowerPoint repairs a file that has
 * both for the same slide).
 *
 * A thread points at a point of its slide, in slide pixels (96 per inch, as the slide model).
 */
import { CommentStore, fileText, guidFrom, mentionsIn, type CommentUser, type DocComment } from '../comments'
import { relsOfType, type OpcPackage, type Rels } from '../opc'
import { escAttr, escText } from '../raw'
import { EMU_PER_PX } from '../units'
import { kid, kids, num, textOf, type XEl } from '../xml'

const P188 = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main'
const PC = 'http://schemas.microsoft.com/office/powerpoint/2013/main/command'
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

/** what a modern comment was read from: its anchor and position as written (they may point at a shape) */
interface PptxOrig {
  slide: string
  anchor?: string
  pos?: string
  /** the position read, in slide px (the anchor is written back while the thread stays there) */
  x?: number
  y?: number
  /** the position as the file counts it: from the corner of the shape the anchor names, when it names one (slide px) */
  rel?: { x: number; y: number }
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

export class PptxComments extends CommentStore<PptxOrig> {
  readonly authors = new Map<string, Author>()
  authorsPath?: string
  /** the slide's size (px): a thread points inside it */
  size = { w: Infinity, h: Infinity }
  // (a copy that joins a room opens a snapshot of it: see `CommentStore.ranked`, `CommentStore.whole`)
  protected override ranked = false
  protected override whole = true
  /** the slides of the presentation, as it lists them now (a thread is on one of them) */
  slides?: () => { path: string }[]

  protected override placed(c: DocComment): boolean {
    const at = c.at
    return !!at && 'slide' in at && (!this.slides || this.slides().some((s) => s.path === at.slide))
  }

  /** a point of the slide as the file holds one: in EMU, inside the slide */
  point(x: number, y: number): { x: number; y: number } {
    const on = (v: number, max: number) => Math.max(0, Math.min(max - 1, Math.round(v * EMU_PER_PX) / EMU_PER_PX))
    return { x: on(x, this.size.w), y: on(y, this.size.h) }
  }

  protected override canon(c: DocComment): DocComment {
    const text = fileText(c.text)
    const out: DocComment = { id: c.id, author: userOf(c.author), time: readTime(writeTime(fileText(c.time))), text }
    if (c.parent) out.parent = c.parent
    else if (c.at && 'slide' in c.at) {
      const p = this.point(c.at.x, c.at.y)
      // (where the file had the thread, when it has not moved by half a pixel: its anchor is written back as it was)
      const o = this.orig.get(c.id)
      const there = o?.anchor && o.x !== undefined && o.slide === c.at.slide && Math.abs(o.x - p.x) < 0.5 && Math.abs(o.y! - p.y) < 0.5
      out.at = { slide: c.at.slide, x: there ? o!.x! : p.x, y: there ? o!.y! : p.y }
    }
    // The file holds no mention: when it is read they are found again in the text, among the people it lists (a name
    // and an id, the longest name first). Kept the same way here, among the people the comment was given.
    const mentions = mentionsIn(text, (c.mentions ?? []).map(userOf))
    if (mentions) out.mentions = mentions
    if (c.done && !c.parent) out.done = true
    return out
  }
}

/** where the anchor a thread was read with puts it now (slide px): the shape it names may have moved, or gone */
function anchored(store: PptxComments, o: PptxOrig, slideXml: string): { x: number; y: number } | undefined {
  if (!o.anchor || !o.rel) return undefined
  const from = /sldMkLst/.test(o.anchor.slice(0, 20)) ? null : shapeOrigin(slideXml, o.anchor)
  return store.point(o.rel.x + (from?.x ?? 0), o.rel.y + (from?.y ?? 0))
}

/**
 * Whether a thread read with an anchor that names a shape is no longer where that anchor says (the shape was moved or
 * deleted, the thread was not): the file as it is would give it back elsewhere, so the comments are written again,
 * the thread anchored to its slide where the document has it.
 */
export async function staleAnchors(pkg: OpcPackage, store: PptxComments, slides: { path: string }[]): Promise<boolean> {
  const xml = new Map<string, string>()
  const has = new Set(slides.map((s) => s.path))
  for (const c of store.map.values()) {
    const o = store.orig.get(c.id)
    if (c.parent || !o?.anchor || !o.rel || /sldMkLst/.test(o.anchor.slice(0, 20)) || !c.at || !('slide' in c.at) || !has.has(c.at.slide) || !pkg.has(c.at.slide)) continue
    if (!xml.has(c.at.slide)) xml.set(c.at.slide, await pkg.text(c.at.slide))
    const p = anchored(store, o, xml.get(c.at.slide)!)
    if (!p || p.x !== c.at.x || p.y !== c.at.y) return true
  }
  return false
}

const isModern = (type: string) => type === REL_MODERN
const isLegacy = (type: string) => type === REL_LEGACY

/** plain text of a DrawingML text body: paragraphs joined by new lines */
const bodyText = (tx: XEl | undefined) =>
  kids(tx, 'p')
    .map((p) => p.c.map((r) => (r.n === 'r' || r.n === 'fld' ? textOf(kid(r, 't')) : r.n === 'br' ? '\n' : '')).join(''))
    .join('\n')

const readTime = (v: string | undefined) => (v ? (/[zZ]|[+-]\d\d:?\d\d$/.test(v) ? v : v.replace(/(\.\d+)?$/, 'Z')) : '')
const writeTime = (v: string) => (v ? v.replace(/(\.\d+)?Z$/, '.000') : '')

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

/** the top left corner (px) of the shape a moniker list names (`id` of its cNvPr), if the slide has it */
function shapeOrigin(slideXml: string, anchor: string): { x: number; y: number } | null {
  const m = /<(?:\w+:)?(?:sp|pic|grpSp|graphicFrame|cxnSp)Mk\b[^>]*\sid="(\d+)"/.exec(anchor)
  if (!m) return null
  const at = new RegExp(`<(?:\\w+:)?cNvPr\\b[^>]*\\sid="${m[1]}"`).exec(slideXml)
  if (!at) return null
  const off = /<(?:\w+:)?off\b[^>]*\sx="(-?\d+)"[^>]*\sy="(-?\d+)"/.exec(slideXml.slice(at.index))
  return off ? { x: Number(off[1]) / EMU_PER_PX, y: Number(off[2]) / EMU_PER_PX } : null
}

export async function readPptxComments(pkg: OpcPackage, presRels: Rels, slides: { path: string }[], size: { w: number; h: number }): Promise<PptxComments> {
  const store = new PptxComments()
  store.size = { w: size.w, h: size.h }
  const ar = relsOfType(presRels, 'authors').find((r) => r.type === REL_AUTHORS && !r.external && pkg.has(r.target))
  if (ar) {
    store.authorsPath = ar.target
    for (const a of kids(await pkg.xml(ar.target), 'author')) if (a.a.id) store.authors.set(a.a.id, { id: a.a.id, name: a.a.name ?? '', initials: a.a.initials, userId: a.a.userId, providerId: a.a.providerId })
  }
  const legacyAuthors = new Map<string, { name: string; initials?: string }>()
  const la = relsOfType(presRels, 'commentAuthors').find((r) => !r.external && pkg.has(r.target))
  if (la) for (const a of kids(await pkg.xml(la.target), 'cmAuthor')) legacyAuthors.set(a.a.id ?? '', { name: a.a.name ?? '', initials: a.a.initials })
  const author = (id: string | undefined) => {
    const a = id ? store.authors.get(id) : undefined
    if (!a) return { name: 'Unknown' }
    const u: DocComment['author'] = { name: a.name }
    if (a.initials) u.initials = a.initials
    if (a.userId && a.providerId === 'None' && a.userId !== a.name) u.id = a.userId
    return u
  }
  /** the author the file names (by GUID), for the comment that names them */
  const named = (id: string | undefined, u: CommentUser): Map<string, string> | undefined => (id && store.authors.has(id) ? new Map([[userKey(u), id]]) : undefined)
  for (const s of slides) {
    const rels = [...(await pkg.rels(s.path)).values()].filter((r) => !r.external && pkg.has(r.target))
    let slideXml: string | undefined
    for (const r of rels.filter((x) => isModern(x.type))) {
      const text = await pkg.text(r.target)
      for (const cm of kids(await pkg.xml(r.target), 'cm')) {
        const id = cm.a.id
        if (!id || store.map.has(id)) continue
        const raw = new RegExp(`<(\\w+:)?cm\\b[^>]*\\sid="${id.replace(/[{}]/g, '\\$&')}"[\\s\\S]*?<\\/\\1cm>`).exec(text)?.[0] ?? ''
        const anchor = /<(\w+:)?(sldMkLst|deMkLst|txMkLst|unknownAnchor)\b(?:[^>]*\/>|[\s\S]*?<\/\1\2>)/.exec(raw)?.[0]
        const posRaw = /<(\w+:)?pos\b[^>]*\/>/.exec(raw.replace(/<(\w+:)?replyLst\b[\s\S]*?<\/\1replyLst>/, ''))?.[0]
        const pos = kid(cm, 'pos')
        const rel = { x: num(pos?.a.x, 0)! / EMU_PER_PX, y: num(pos?.a.y, 0)! / EMU_PER_PX }
        // (the position is relative to the shape the comment points at, when it points at one)
        if (anchor && !/sldMkLst/.test(anchor.slice(0, 20))) slideXml ??= await pkg.text(s.path)
        const o: PptxOrig = { slide: s.path, anchor, pos: posRaw, rel }
        const { x, y } = anchor ? anchored(store, o, slideXml ?? '')! : store.point(rel.x, rel.y)
        const root: DocComment = { id, author: author(cm.a.authorId), time: readTime(cm.a.created), text: bodyText(kid(cm, 'txBody')), at: { slide: s.path, x, y } }
        if (cm.a.status === 'resolved' || cm.a.status === 'closed') root.done = true
        store.map.set(id, root)
        store.orig.set(id, { ...o, x, y, people: named(cm.a.authorId, root.author) })
        for (const rp of kids(kid(cm, 'replyLst'), 'reply')) {
          if (!rp.a.id || store.map.has(rp.a.id)) continue
          const reply: DocComment = { id: rp.a.id, parent: id, author: author(rp.a.authorId), time: readTime(rp.a.created), text: bodyText(kid(rp, 'txBody')) }
          store.map.set(rp.a.id, reply)
          store.orig.set(rp.a.id, { slide: s.path, people: named(rp.a.authorId, reply.author) })
        }
      }
    }
    for (const r of rels.filter((x) => isLegacy(x.type))) {
      for (const cm of kids(await pkg.xml(r.target), 'cm')) {
        const id = legacyId(s.path, `${cm.a.authorId}:${cm.a.idx}`)
        if (store.map.has(id)) continue
        const pos = kid(cm, 'pos')
        const a = legacyAuthors.get(cm.a.authorId ?? '')
        const u: DocComment['author'] = { name: a?.name || 'Unknown' }
        if (a?.initials) u.initials = a.initials
        // legacy positions are in master units (576 per inch)
        const { x, y } = store.point((num(pos?.a.x, 0)! * 96) / 576, (num(pos?.a.y, 0)! * 96) / 576)
        store.map.set(id, { id, author: u, time: readTime(cm.a.dt), text: textOf(kid(cm, 'text')), at: { slide: s.path, x, y } })
        store.orig.set(id, { slide: s.path })
      }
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
 * (or had) some, as modern comments. Nothing is kept from one save to the next.
 */
export async function writePptxComments(pkg: OpcPackage, presPath: string, store: PptxComments, slides: { path: string }[]): Promise<void> {
  const threads = store.threads()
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
  for (const s of slides) {
    const list = threads.filter((t) => t.root.at && 'slide' in t.root.at && t.root.at.slide === s.path)
    const rels = [...(await pkg.rels(s.path)).values()].filter((r) => !r.external)
    const modern = rels.filter((r) => isModern(r.type))
    const legacy = rels.filter((r) => isLegacy(r.type))
    if (!list.length && !modern.length && !legacy.length) continue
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
    const slideXml = await pkg.text(s.path)
    let body = ''
    for (const t of list) {
      const root = t.root
      const at = root.at as { x: number; y: number }
      const o = store.orig.get(root.id)
      // The anchor read stays while it still puts the thread where the document has it (it may point at a shape: one
      // that moved, or went, would take the thread along when the file is read again). Else the thread is anchored to
      // its slide, where it is.
      const says = o && o.slide === s.path ? anchored(store, o, slideXml) : undefined
      const same = !!says && says.x === at.x && says.y === at.y
      const anchor = same
        ? o!.anchor! + (o!.pos ?? '')
        : `<pc:sldMkLst xmlns:pc="${PC}"><pc:docMk/><pc:sldMk cId="${cId}" sldId="${sldId}"/></pc:sldMkLst><p188:pos x="${Math.round(at.x * EMU_PER_PX)}" y="${Math.round(at.y * EMU_PER_PX)}"/>`
      const replies = t.replies.length
        ? `<p188:replyLst>${t.replies.map((r) => `<p188:reply id="${r.id}" authorId="${authorOf(r, r.author)}" created="${escAttr(writeTime(r.time))}">${txBody(r.text)}</p188:reply>`).join('')}</p188:replyLst>`
        : ''
      for (const c of [root, ...t.replies]) for (const u of c.mentions ?? []) mentioned.push(u)
      body += `<p188:cm id="${root.id}" authorId="${authorOf(root, root.author)}"${root.done ? ' status="resolved"' : ''} created="${escAttr(writeTime(root.time))}">${anchor}${replies}${txBody(root.text)}</p188:cm>`
    }
    const xml = `${XML_HEAD}<p188:cmLst xmlns:a="${A}" xmlns:r="${R}" xmlns:p188="${P188}">${body}</p188:cmLst>`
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
  if (authors.size) {
    // (in the order of their ids: the list is the same whatever order the comments were made in)
    const xml = `${XML_HEAD}<p188:authorLst xmlns:a="${A}" xmlns:r="${R}" xmlns:p188="${P188}">${[...authors.values()]
      .sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
      .map(
        (a) =>
          `<p188:author id="${a.id}" name="${escAttr(a.name)}" initials="${escAttr(a.initials ?? '')}" userId="${escAttr(a.userId ?? a.name)}" providerId="${escAttr(a.providerId ?? 'None')}"/>`,
      )
      .join('')}</p188:authorLst>`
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

