/**
 * DOCX comments: `word/comments.xml` (the comments), `commentsExtended.xml` (threads: reply → parent, resolved),
 * `commentsIds.xml` (durable ids), `commentsExtensible.xml` (UTC dates) and `people.xml` (authors).
 *
 * In the body a comment covers the text between `commentRangeStart` and `commentRangeEnd` of its id, followed by a run
 * holding its `commentReference`. Paragraph models carry that as `cm` (thread root ids) on the runs it covers, so it
 * follows the text through every edit. Generated paragraphs mark their own part of each range (with the root id as
 * `cm:<id>`); `fixCommentMarks` then turns the marks of the whole body into one range per thread when the document is
 * saved, with the replies' ranges at the same place, as Word writes them.
 */
import { asDateTime, CommentStore, hasZone, initialsOf, mentionsIn, momentOf, paraIdFrom, wallTime, type CommentUser, type DocComment } from '../comments'
import { relOfType, type OpcPackage, type Rels } from '../opc'
import { vMergeOf } from './changes'
import { declareIgnorable, escAttr, escText, getAttr, isNode, kidOf, local, parseRaw, prefixOf, serialize, walkOoxml, type RChild, type RNode } from '../raw'
import { isSymbolFont, symbolChar } from '../symbol'
import { DOCX_UNDERSTOOD, kid, kids, parseXml, type XEl } from '../xml'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
const REL_EX = 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended'
const REL_IDS = 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds'
const REL_EXT = 'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible'
const REL_PEOPLE = 'http://schemas.microsoft.com/office/2011/relationships/people'
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'

const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
}
/** WordprocessingML of a file saved as Strict Open XML */
const STRICT_W = 'http://purl.oclc.org/ooxml/wordprocessingml/main'
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'

/** what a comment was read from */
export interface DocxCommentOrig {
  /** w:id in the file */
  num: number
  /** its <w:comment> element, as read */
  xml: string
  text: string
  /** its time as read, and the w:date it was read from */
  time: string
  date?: string
  /** w14:paraId of its last paragraph */
  paraId?: string
  /** the root of the thread it is a reply in */
  root?: string
}

export class DocxComments extends CommentStore<DocxCommentOrig> {
  /** w:id in the file → comment id */
  readonly byNum = new Map<number, string>()
  /** thread roots whose range was found in the body when it was read */
  readonly inBody = new Set<string>()
  /** start tag of the comments part as read (its namespace declarations) */
  rootTag?: string
  /** the parts were found in the package (paths) */
  paths: { comments?: string; ex?: string; ids?: string; ext?: string; people?: string } = {}
  /** the time in UTC where its zone is known, with that zone; as the file can say it */
  protected override canon(c: DocComment): DocComment {
    // (the w:date of the file as an older version took it, `Z` and all, from a room's history or a host that kept it: no moment)
    const o = this.orig.get(c.id)
    const time = o && c.time === o.date && !hasZone(o.time) ? o.time : asDateTime(c.time)
    if (!hasZone(time) || time.endsWith('Z')) return time === c.time ? c : { ...c, time }
    const [, sign, h, m] = /([+-])(\d\d):(\d\d)$/.exec(time)!
    return { zone: (sign === '-' ? -1 : 1) * (Number(h) * 60 + Number(m)), ...c, time: momentOf(undefined, time) }
  }
  /**
   * w:id of a comment in the body as read → its thread root (replies mark nothing themselves). As the file has it, also
   * for a reply deleted since: a paragraph written from its model as read is kept, and must not say what was deleted then.
   */
  rootOfNum(num: string | undefined): string | undefined {
    const id = num === undefined ? undefined : this.byNum.get(Number(num))
    if (id === undefined) return undefined
    return this.orig.get(id)?.root ?? id
  }
}

/** what a w:sym shows as (as the body reads one): '' for a code that is no character */
function symText(font: string | undefined, char: string | undefined): string {
  const code = parseInt(char ?? '', 16)
  const c = isSymbolFont(font) || !(code >= 0xf000 && code <= 0xf0ff) ? code : code - 0xf000
  // (a control character, half of a pair, a number past the last character)
  if (!(c >= 0x20 && c <= 0x10ffff) || (c >= 0xd800 && c <= 0xdfff)) return ''
  return isSymbolFont(font) && c <= 0xffff ? symbolChar(font!, c) : String.fromCodePoint(c)
}

const paraText = (p: XEl): string => {
  let s = ''
  const rec = (n: XEl) => {
    for (const c of n.c) {
      if (c.n === 't') s += c.t
      else if (c.n === 'tab' || c.n === 'ptab') s += '\t'
      else if (c.n === 'br' || c.n === 'cr') s += '\n'
      else if (c.n === 'noBreakHyphen') s += '\u2011'
      else if (c.n === 'softHyphen') s += '\u00AD'
      else if (c.n === 'sym') s += symText(c.a.font, c.a.char)
      else if (c.n !== 'rPr' && c.n !== 'pPr' && c.n !== 'del' && c.n !== 'instrText') rec(c)
    }
  }
  rec(p)
  return s
}
/** the text of a w:comment as the list of comments shows it */
export const commentText = (c: XEl): string => kids(c, 'p').map(paraText).join('\n')

/** a durable id for a comment the file gives none (the same every time the file is read) */
const synthId = (num: number) => (0x10000000 + (num % 0x60000000)).toString(16).toUpperCase()

/** the <w:comment> elements of comments.xml as source text, by w:id */
function rawComments(xml: string): Map<number, string> {
  const out = new Map<number, string>()
  const re = /<(\w+:)?comment\b[^>]*?(\/>|>[\s\S]*?<\/\1comment>)/g
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    const id = /\s(?:\w+:)?id\s*=\s*["'](-?\d+)["']/.exec(m[0].slice(0, m[0].indexOf('>') + 1))
    if (id) out.set(Number(id[1]), m[0])
  }
  return out
}

export async function readDocxComments(pkg: OpcPackage, mainPath: string, rels: Rels): Promise<DocxComments> {
  const store = new DocxComments()
  const part = (suffix: string) => {
    const r = relOfType(rels, suffix)
    return r && !r.external && pkg.has(r.target) ? r.target : undefined
  }
  const paths = (store.paths = { comments: part('comments'), ex: part('commentsExtended'), ids: part('commentsIds'), ext: part('commentsExtensible'), people: part('people') })
  void mainPath
  if (!paths.comments) return store
  const xml = await pkg.text(paths.comments)
  store.rootTag = /<(\w+:)?comments\b(?:[^>"']|"[^"]*"|'[^']*')*>/.exec(xml)?.[0]
  const raw = rawComments(xml)
  const root = parseXml(xml)
  // paraId → durable id / date (UTC) / parent paraId / done
  const durable = new Map<string, string>()
  const ext = new Map<string, string>()
  const parentOf = new Map<string, string>()
  const done = new Set<string>()
  if (paths.ids) for (const c of kids(await pkg.xml(paths.ids), 'commentId')) if (c.a.paraId && c.a.durableId) durable.set(c.a.paraId.toUpperCase(), c.a.durableId.toUpperCase())
  if (paths.ext) for (const c of kids(await pkg.xml(paths.ext), 'commentExtensible')) if (c.a.durableId && c.a.dateUtc) ext.set(c.a.durableId.toUpperCase(), c.a.dateUtc)
  if (paths.ex)
    for (const c of kids(await pkg.xml(paths.ex), 'commentEx')) {
      const pid = c.a.paraId?.toUpperCase()
      if (!pid) continue
      if (c.a.paraIdParent) parentOf.set(pid, c.a.paraIdParent.toUpperCase())
      if (c.a.done === '1' || c.a.done === 'true') done.add(pid)
    }
  const people = new Map<string, string>()
  const persons: CommentUser[] = []
  if (paths.people)
    for (const p of kids(await pkg.xml(paths.people), 'person')) {
      const info = kid(p, 'presenceInfo')
      const uid = info?.a.userId
      if (!p.a.author) continue
      const own = uid && info?.a.providerId === 'None' && uid !== p.a.author ? uid : undefined
      if (own) people.set(p.a.author, own)
      persons.push(own ? { name: p.a.author, id: own } : { name: p.a.author })
    }
  const byPara = new Map<string, string>()
  for (const c of kids(root, 'comment')) {
    const num = Number(c.a.id)
    if (!Number.isFinite(num) || store.byNum.has(num)) continue
    const paras = kids(c, 'p')
    const paraId = paras.length ? paras[paras.length - 1].a.paraId?.toUpperCase() : undefined
    const id = (paraId && durable.get(paraId)) || synthId(num)
    if (store.map.has(id)) continue
    const text = commentText(c)
    const name = c.a.author || 'Unknown'
    const author: DocComment['author'] = { name }
    if (c.a.initials) author.initials = c.a.initials
    const uid = people.get(name)
    if (uid) author.id = uid
    const time = momentOf(c.a.date, ext.get(id) ?? c.a.dateUtc)
    const mentions = mentionsIn(text, persons)
    store.map.set(id, { id, author, time, text, ...(mentions ? { mentions } : {}) })
    store.orig.set(id, { num, xml: raw.get(num) ?? '', text, time, date: c.a.date, paraId })
    store.byNum.set(num, id)
    if (paraId) byPara.set(paraId, id)
  }
  // threads: a reply points at the paragraph of the comment it answers; Word keeps them one level deep
  for (const [id, c] of store.map) {
    const pid = store.orig.get(id)?.paraId
    let parent = pid ? parentOf.get(pid) : undefined
    let root: string | undefined
    for (let guard = 0; parent && guard < 50; guard++) {
      root = byPara.get(parent)
      const up = root ? store.orig.get(root)?.paraId : undefined
      parent = up ? parentOf.get(up) : undefined
    }
    if (root && root !== id) c.parent = store.orig.get(id)!.root = root
    else if (pid && done.has(pid)) c.done = true
  }
  return store
}

// ---------------------------------------------------------------- body marks

/** the start / end marks and reference runs of comments in body XML */
const MARK_RE = /<(\w+:)?(commentRangeStart|commentRangeEnd)\b([^>]*?)\/?>(?:<\/\1\2>)?|<(\w+:)?r(?:\s[^>]*)?>(?:(?!<\/?\4r[\s>])[\s\S])*?<\4commentReference\b([^>]*?)\/?>(?:(?!<\/?\4r[\s>])[\s\S])*?<\/\4r>/g
const ID_RE = /\s(?:\w+:)?id\s*=\s*["']([^"']*)["']/

/** what the save of the body found: thread roots with a range in it */
export interface FixResult {
  xml: string
  found: Set<string>
}

/**
 * One range per thread in body XML: the first start and the last end of each root's marks stay (the replies' marks
 * join them there), every other mark goes, so do the marks of comments that are no longer there. `num` gives each
 * comment its w:id in the saved file. A thread whose marks are those already (one start, one end and one reference
 * for each of its comments, or a reference alone, with the file's ids: as the file has them) keeps them as they are:
 * the body is then written the same whether it was edited and set back or never touched, and the references keep
 * their look.
 *
 * A thread with no reference anywhere gets one after its last end; `placeRefs` sees to those this puts between blocks
 * (`fileRefs`: see there).
 */
export function fixCommentMarks(xml: string, store: DocxComments, num: (id: string) => number, fileRefs: () => Set<number>): FixResult {
  /** `root`: the thread of a root's own mark; `ns`: the namespaces declared on a range mark; `own`: the comment a mark is of (a reply's too), `thread` its thread */
  type Tok = { at: number; end: number; kind: 's' | 'e' | 'r'; root?: string; W: string; ns: string; rest?: string; own?: string; thread?: string }
  const toks: Tok[] = []
  /** a reference run without its reference, when it holds anything else (text, a tab, a picture): that stays */
  const restOf = (run: string, W: string): string | undefined => {
    const rest = run.replace(new RegExp(`<${W}commentReference\\b[^>]*?(?:/>|>\\s*</${W}commentReference>)`, 'g'), '')
    const inner = rest.slice(rest.indexOf('>') + 1, rest.lastIndexOf('<')).replace(new RegExp(`^\\s*<${W}rPr(?:\\s[^>]*)?(?:/>|>[\\s\\S]*?</${W}rPr>)`), '')
    return inner.trim() ? rest : undefined
  }
  const rootOf = (v: string | undefined): string | undefined => {
    if (v === undefined) return undefined
    if (v.startsWith('cm:')) {
      const id = v.slice(3)
      const c = store.get(id)
      return c && !c.parent ? id : undefined
    }
    const id = store.byNum.get(Number(v))
    const c = id !== undefined ? store.get(id) : undefined
    // replies' own marks: they are written again next to their root's
    return c && !c.parent ? id : undefined
  }
  MARK_RE.lastIndex = 0
  for (let m = MARK_RE.exec(xml); m; m = MARK_RE.exec(xml)) {
    const v = ID_RE.exec(m[2] ? m[3] : m[5])?.[1]
    // (as the file numbers it: a number, the comment's own w:id there)
    const own = v !== undefined && /^\d+$/.test(v) ? store.byNum.get(Number(v)) : undefined
    const c = own !== undefined ? store.get(own) : undefined
    const mark = { at: m.index, end: m.index + m[0].length, root: rootOf(v), own: c ? own : undefined, thread: c ? (c.parent ?? own) : undefined }
    if (m[2]) toks.push({ ...mark, kind: m[2] === 'commentRangeStart' ? 's' : 'e', W: m[1] ?? '', ns: (m[3].match(/\sxmlns(?::[^\s=]+)?\s*=\s*(?:"[^"]*"|'[^']*')/g) ?? []).join('') })
    else toks.push({ ...mark, kind: 'r', W: m[4] ?? '', ns: '', rest: restOf(m[0], m[4] ?? '') })
  }
  if (!toks.length) return { xml, found: new Set() }
  const first = new Map<string, Tok>()
  const lastE = new Map<string, Tok>()
  const lastR = new Map<string, Tok>()
  for (const t of toks) {
    if (!t.root) continue
    if (t.kind === 's' && !first.has(t.root)) first.set(t.root, t)
    if (t.kind === 'e') lastE.set(t.root, t)
    if (t.kind === 'r') lastR.set(t.root, t)
  }
  const found = new Set<string>()
  for (const root of [...first.keys(), ...lastE.keys(), ...lastR.keys()]) found.add(root)
  // replies after their root, oldest first
  const thread = new Map<string, string[]>()
  for (const t of store.threads()) if (found.has(t.root.id)) thread.set(t.root.id, [t.root.id, ...t.replies.map((r) => r.id)])
  // the threads whose marks are already one range (see above): kept as they are
  const asWritten = new Set<string>()
  const byRoot = new Map<string, Tok[]>()
  for (const t of toks) if (t.thread) (byRoot.get(t.thread) ?? byRoot.set(t.thread, []).get(t.thread)!).push(t)
  for (const [root, ts] of byRoot) {
    const ids = thread.get(root)
    if (!ids) continue
    const one = (kind: Tok['kind']) => {
      const of = ts.filter((t) => t.kind === kind).map((t) => t.own)
      return of.length === ids.length && ids.every((id) => of.includes(id))
    }
    const starts = ts.filter((t) => t.kind === 's')
    const ends = ts.filter((t) => t.kind === 'e')
    // (a range, starts before ends; or none: a comment on a point, its reference alone)
    const range = (one('s') && one('e') && Math.max(...starts.map((t) => t.at)) < Math.min(...ends.map((t) => t.at))) || (!starts.length && !ends.length)
    if (range && one('r') && ids.every((id) => store.orig.get(id)?.num === num(id))) asWritten.add(root)
  }
  const out: string[] = []
  let pos = 0
  for (const t of toks) {
    out.push(xml.slice(pos, t.at))
    pos = t.end
    if (t.thread && asWritten.has(t.thread)) {
      out.push(xml.slice(t.at, t.end))
      continue
    }
    if (t.rest) out.push(t.rest)
    const ids = t.root ? thread.get(t.root) : undefined
    if (!ids || !t.root) continue
    const { W, ns } = t
    if (t.kind === 's' && first.get(t.root) === t) out.push(ids.map((id) => `<${W}commentRangeStart${ns} ${W}id="${num(id)}"/>`).join(''))
    if (t.kind === 'e' && lastE.get(t.root) === t) {
      out.push(ids.map((id) => `<${W}commentRangeEnd${ns} ${W}id="${num(id)}"/>`).join(''))
      // no reference anywhere: it follows the end
      if (!lastR.has(t.root)) out.push(ids.map((id) => refRun(W, num(id), ns)).join(''))
    }
    if (t.kind === 'r' && lastR.get(t.root) === t) out.push(ids.map((id) => refRun(W, num(id))).join(''))
  }
  out.push(xml.slice(pos))
  const lost = [...thread].filter(([root]) => !lastR.has(root)).map(([root, ids]): Lost => ({ root, nums: ids.map(num), cut: !lastE.has(root), bare: [], marks: [] }))
  return { xml: lost.length ? placeRefs(out.join(''), found, lost, store, fileRefs) : out.join(''), found }
}

/** a thread with no reference that the text of the body shows; `cut`: with no end mark either */
interface Lost {
  root: string
  nums: number[]
  cut: boolean
  /** take out of the tree: the references put between blocks, the marks */
  bare: (() => void)[]
  marks: (() => void)[]
  /** it has a reference after all, wherever that is; else how many paragraphs had ended at its start, and the last one of its range */
  ref?: boolean
  from?: number
  para?: RNode
}

/** every element of raw XML, with its place (`inPara`: in a paragraph; a text box holds blocks again) */
function each(list: RChild[], see: (n: RNode, l: string, list: RChild[], i: number, inPara: boolean) => void, inPara = false): void {
  list.forEach((n, i) => {
    if (!isNode(n)) return
    const l = local(n.q)
    see(n, l, list, i, inPara)
    each(n.c, see, l === 'p' || (inPara && l !== 'txbxContent'))
  })
}
const idOf = (n: RNode) => Number(getAttr(n, 'id', true) ?? NaN)

/** the w:id of every comment reference in the XML of body items */
export function refsIn(items: string[]): Set<number> {
  const out = new Set<number>()
  for (const x of items) if (x.includes('commentReference')) each(parseRaw(x), (n, l) => void (l === 'commentReference' && out.add(idOf(n))))
  return out
}

/** the elements the reader finds blocks in (not a w:del around them: see `Converter.blocks`) */
const BLOCKS_IN = new Set(['document', 'body', 'sdt', 'sdtContent', 'customXml', 'ins', 'smartTag', 'tbl', 'tr', 'tc'])

/**
 * A reference is a run: it stands in a paragraph. The one a thread of `lost` got after its last end, when that is
 * between blocks (its own was in a table since deleted), goes to the end of the last paragraph of the range that the
 * reader takes; with none left there, the thread goes with its marks, as one whose text is deleted does. (`fileRefs`:
 * the references of the file as read. A thread that never had one, or that the reader never met, loses nothing by an
 * edit elsewhere.)
 */
function placeRefs(xml: string, found: Set<string>, lost: Lost[], store: DocxComments, fileRefs: () => Set<number>): string {
  const nodes = parseRaw(xml)
  const of = new Map(lost.flatMap((t) => t.nums.map((n) => [n, t] as const)))
  each(nodes, (n, l, list, i, inPara) => {
    const ref = l === 'r' && !inPara ? kidOf(n, 'commentReference') : undefined
    if (ref) of.get(idOf(ref))?.bare.push(() => (list[i] = ''))
    if (!l.startsWith('comment')) return
    const t = of.get(idOf(n))
    if (l !== 'commentReference') t?.marks.push(() => (list[i] = ''))
    else if (t && inPara) t.ref = true
  })
  const moved = lost.filter((t) => t.bare.length || t.cut)
  if (!moved.length) return xml
  let ended = 0
  let last: RNode | undefined
  const visit = (inPara: boolean) => (n: RNode): boolean => {
    const l = local(n.q)
    const t = l.startsWith('commentRange') ? of.get(idOf(n)) : undefined
    if (t && l === 'commentRangeStart') t.from ??= ended
    else if (t) t.para = t.from !== undefined && ended > t.from ? last : undefined
    if (l === 'p' || l === 'txbxContent') walkOoxml(n, visit(l === 'p'), DOCX_UNDERSTOOD)
    if (l === 'p') {
      ended++
      last = n
    }
    if (inPara) return l === 'txbxContent'
    // (a cell merged into the one above it is not shown)
    return !BLOCKS_IN.has(l) || (l === 'tc' && vMergeOf(kidOf(n, 'tcPr')) === 'continue')
  }
  for (const n of nodes) if (isNode(n)) walkOoxml(n, visit(false), DOCX_UNDERSTOOD)
  let had: Set<number> | undefined
  for (const t of moved) {
    for (const out of t.bare) out()
    const { ref, para } = t
    const read = store.orig.get(t.root)
    if (ref) continue
    if (para) para.c.push(t.nums.map((n) => refRun(prefixOf(para.q), n)).join(''))
    else if (!read || (store.inBody.has(t.root) && (had ??= fileRefs()).has(read.num))) {
      for (const out of t.marks) out()
      found.delete(t.root)
    }
  }
  return serialize(nodes)
}

const refRun = (W: string, n: number, ns = '') => `<${W}r${ns}><${W}commentReference ${W}id="${n}"/></${W}r>`

/** the start / end marks and reference run a generated paragraph puts around its part of a thread's range */
export const markStart = (W: string, id: string) => `<${W}commentRangeStart ${W}id="cm:${id}"/>`
export const markEnd = (W: string, id: string) => `<${W}commentRangeEnd ${W}id="cm:${id}"/><${W}r><${W}commentReference ${W}id="cm:${id}"/></${W}r>`

// ---------------------------------------------------------------- writing

/** the paraId of line `k` of comment `id` that has none: made from them, the same at every save (see `paraIdFrom`) */
const paraIdOf = (id: string, k: number | 'last') => paraIdFrom(`docx comment\n${id}\n${k}`)

/**
 * w:id of every comment in one save of the file: those read keep theirs, new ones come after, in the order the save
 * asks for them (the body's marks in document order, then the comments part). Worked out anew at every save, from
 * the document as it is then: two copies holding the same document number it the same, whatever they saved before.
 */
export function numbering(store: DocxComments): (id: string) => number {
  const given = new Map<string, number>()
  let next = [...store.byNum.keys()].reduce((n, x) => Math.max(n, x), -1) + 1
  return (id) => {
    const o = store.orig.get(id)
    if (o) return o.num
    let n = given.get(id)
    if (n === undefined) given.set(id, (n = next++))
    return n
  }
}

/** the w:date of a comment: the file's, or the time its author's clock said (see `momentOf`; in UTC where nobody knows its zone) */
function dateOf(c: DocComment, o: DocxCommentOrig | undefined): string | undefined {
  if (o && o.time === c.time) return o.date
  if (!hasZone(c.time)) return c.time && `${c.time}Z`
  return c.zone === undefined ? c.time : wallTime(Date.parse(c.time), c.zone)
}

/** the fonts of the symbols in a comment as read that only their font has a picture for (U+F0xx in its text), by that character */
function symFonts(xml: string | undefined): Map<string, string> {
  const out = new Map<string, string>()
  if (xml?.includes('sym'))
    each(parseRaw(xml), (n, l) => {
      const font = l === 'sym' ? getAttr(n, 'font', true) : undefined
      const c = font && symText(font, getAttr(n, 'char', true))
      if (c && /^[\uF000-\uF0FF]$/.test(c) && !out.has(c)) out.set(c, font)
    })
  return out
}

/** the runs of a line of a comment: what Word has an element for is written as that, a symbol of `syms` with its font */
const lineRuns = (line: string, syms: Map<string, string>): string =>
  line
    .split(/([\t\u2011\u00AD\uF000-\uF0FF])/)
    .map((s, k) => {
      if (!s) return ''
      const font = k % 2 ? syms.get(s) : undefined
      const el = s === '\t' ? '<w:tab/>' : s === '\u2011' ? '<w:noBreakHyphen/>' : s === '\u00AD' ? '<w:softHyphen/>' : font && `<w:sym w:font="${escAttr(font)}" w:char="${s.charCodeAt(0).toString(16).toUpperCase()}"/>`
      return `<w:r>${el || `<w:t xml:space="preserve">${escText(s)}</w:t>`}</w:r>`
    })
    .join('')

/** `w`: its w:date; `was`: the comment as read, when it is one the file had */
function commentXml(c: DocComment, n: number, paraIds: string[], w: string | undefined, was?: string): string {
  const lines = c.text.split('\n')
  const ini = c.author.initials ?? initialsOf(c.author.name)
  const date = w ? ` w:date="${escAttr(w)}"` : ''
  const syms = symFonts(was)
  let body = ''
  lines.forEach((line, i) => {
    body += `<w:p w14:paraId="${paraIds[i]}" w14:textId="77777777">${i === 0 ? '<w:r><w:annotationRef/></w:r>' : ''}${lineRuns(line, syms)}</w:p>`
  })
  return `<w:comment w:id="${n}" w:author="${escAttr(c.author.name)}"${date} w:initials="${escAttr(ini)}">${body}</w:comment>`
}

/** a comment element read from the file, with its id set to `n` and its last paragraph given `paraId` when it had none */
function keepXml(xml: string, n: number, paraId: string, had: boolean): string {
  let out = xml.replace(/^(<(?:\w+:)?comment\b[^>]*?\s(?:\w+:)?id\s*=\s*)(["'])-?\d+\2/, `$1$2${n}$2`)
  if (!had) {
    let at = -1
    const re = /<w:p(?=[\s>/])/g
    for (let m = re.exec(out); m; m = re.exec(out)) at = m.index
    if (at >= 0) out = out.slice(0, at) + `<w:p w14:paraId="${paraId}"` + out.slice(at + 4)
  }
  return out
}

/**
 * The comments part's start tag: with all that the one read declared (the comments kept from the file may use any of
 * it), in the Strict namespaces where it was; `w` and `w14`, which we write, are declared where it did not.
 */
function commentsRoot(tag: string | undefined): string {
  const attrs = tag?.match(/\s[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*')/g) ?? []
  const uriOf = (name: string) => attrs.map((a) => /^\s([^\s=]+)\s*=\s*["'](.*)["']$/s.exec(a)!).find((m) => m[1] === name)?.[2]
  const w = uriOf('xmlns:w')
  // (a `w` that is something else than WordprocessingML: nothing of that root is of use)
  const kept = w === undefined || w === NS.w || w === STRICT_W ? attrs : []
  const strict = kept.some((a) => a.includes(STRICT_W))
  const own = kept.length && w !== undefined ? '' : ` xmlns:w="${strict ? STRICT_W : NS.w}"`
  return declareIgnorable(`<w:comments${own}${kept.join('')}>`, 'w14', NS.w14)
}

/** the comments of the thread roots `keep` (and of what the body never had), written into the package */
/** a comment part of the file, as a save writes it */
export interface DocxCommentFile {
  key: 'comments' | 'ex' | 'ids' | 'ext' | 'people'
  name: string
  rel: string
  ct: string
  xml: string
}

/**
 * The comment parts of the file (`found`: the threads whose range the body holds), worked out from the comments:
 * nothing is written. `writeDocxComments` puts them in the package.
 */
export function docxCommentFiles(store: DocxComments, num: (id: string) => number, found: Set<string>): DocxCommentFile[] {
  // threads that were in the body and are no longer there go; those that never were (headers, footnotes) stay
  const live = store.threads().filter((t) => found.has(t.root.id) || (store.orig.has(t.root.id) && !store.inBody.has(t.root.id)))
  const list: DocComment[] = live.flatMap((t) => [t.root, ...t.replies])
  const paraOf = new Map<string, string>()
  let comments = ''
  for (const c of list) {
    const o = store.orig.get(c.id)
    const n = num(c.id)
    if (o && o.xml && o.text === c.text && o.xml.includes('<w:')) {
      const pid = o.paraId ?? paraIdOf(c.id, 'last')
      paraOf.set(c.id, pid)
      comments += keepXml(o.xml, n, pid, !!o.paraId)
    } else {
      const ids = c.text.split('\n').map((_, k) => paraIdOf(c.id, k))
      paraOf.set(c.id, ids[ids.length - 1])
      comments += commentXml(c, n, ids, dateOf(c, o), o?.xml)
    }
  }
  const decl = (keys: (keyof typeof NS)[]) => keys.map((k) => ` xmlns:${k}="${NS[k]}"`).join('')
  const ignorable = (keys: string[]) => ` mc:Ignorable="${keys.join(' ')}"`
  const files: DocxCommentFile[] = [
    { key: 'comments', name: 'comments', rel: REL, ct: CT + 'comments+xml', xml: `${XML_HEAD}${commentsRoot(store.rootTag)}${comments}</w:comments>` },
    {
      key: 'ex', name: 'commentsExtended', rel: REL_EX, ct: CT + 'commentsExtended+xml',
      xml: `${XML_HEAD}<w15:commentsEx${decl(['w15', 'mc'])}${ignorable(['w15'])}>${list
        .map((c) => `<w15:commentEx w15:paraId="${paraOf.get(c.id)}"${c.parent && paraOf.has(c.parent) ? ` w15:paraIdParent="${paraOf.get(c.parent)}"` : ''} w15:done="${c.done ? 1 : 0}"/>`)
        .join('')}</w15:commentsEx>`,
    },
    {
      key: 'ids', name: 'commentsIds', rel: REL_IDS, ct: CT + 'commentsIds+xml',
      xml: `${XML_HEAD}<w16cid:commentsIds${decl(['w16cid', 'mc'])}${ignorable(['w16cid'])}>${list
        .map((c) => `<w16cid:commentId w16cid:paraId="${paraOf.get(c.id)}" w16cid:durableId="${c.id}"/>`)
        .join('')}</w16cid:commentsIds>`,
    },
    {
      key: 'ext', name: 'commentsExtensible', rel: REL_EXT, ct: CT + 'commentsExtensible+xml',
      xml: `${XML_HEAD}<w16cex:commentsExtensible${decl(['w16cex', 'mc'])}${ignorable(['w16cex'])}>${list
        .filter((c) => /Z$/.test(c.time))
        .map((c) => `<w16cex:commentExtensible w16cex:durableId="${c.id}" w16cex:dateUtc="${escAttr(c.time)}"/>`)
        .join('')}</w16cex:commentsExtensible>`,
    },
  ]
  // authors, and the people mentioned (their mentions are found again in the text when the file is read)
  const authors = new Map<string, string | undefined>()
  for (const u of list.flatMap((c) => [c.author, ...(c.mentions ?? [])])) if (!authors.has(u.name) || u.id) authors.set(u.name, u.id)
  files.push({
    key: 'people', name: 'people', rel: REL_PEOPLE, ct: CT + 'people+xml',
    xml: `${XML_HEAD}<w15:people${decl(['w15', 'mc'])}${ignorable(['w15'])}>${[...authors]
      .map(([name, id]) => `<w15:person w15:author="${escAttr(name)}"><w15:presenceInfo w15:providerId="None" w15:userId="${escAttr(id ?? name)}"/></w15:person>`)
      .join('')}</w15:people>`,
  })
  return files
}

/** puts the comment parts `files` (see `docxCommentFiles`) in the package, with their relationships the first time */
export async function writeDocxComments(pkg: OpcPackage, mainPath: string, store: DocxComments, files: DocxCommentFile[]): Promise<void> {
  const rels = [...(await pkg.rels(mainPath)).values()]
  for (const f of files) {
    // the file's part, or the one a save before made (the package says where: nothing is kept of it elsewhere, so a
    // trial save on a copy of the package, see `OpcPackage.fork`, leaves the next save its work to do)
    let path = store.paths[f.key] ?? rels.find((r) => !r.external && r.type === f.rel)?.target
    if (!path) {
      path = pkg.has(`word/${f.name}.xml`) ? pkg.freeName('word', f.name, 'xml') : `word/${f.name}.xml`
      await pkg.addRel(mainPath, f.rel, path)
      await pkg.setContentType(path, f.ct)
    }
    pkg.setPart(path, f.xml)
  }
}

/** the comment ids a block list marks (roots), in document order */
export function markedIds(runs: { cm?: string[] }[], into: string[] = []): string[] {
  for (const r of runs) for (const id of r.cm ?? []) if (!into.includes(id)) into.push(id)
  return into
}
