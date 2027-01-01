/**
 * Accept / reject all, for the tracked changes the editor's model does not hold (see `changes.ts`): done to the XML the
 * document was read from, as if the file had always been so, in the body and in the parts beside it. The editor does the
 * others itself, on top of it. What it was is kept under the name the editor gives, to undo it.
 */
import { clone, isNode, kidOf, local, parseRaw, rootEl, serialize, walkOoxml, type RChild, type RNode } from '../raw'
import { DOCX_UNDERSTOOD, parseXml } from '../xml'
import { ChangeSettler, countChanges, holdsMark, MAY_CHANGE, POINTS, RUNS } from './changes'
import { commentText } from './comments'
import { hasMoves, moveGroups } from './moves'
import { pageSetup, type DocxDocument } from './parser'
import type { DocComment } from '../comments'
import type { Block, ChangesLeft, DocxSettled, Table } from './types'
import { collectParasRaw, collectRunsRaw, editResult, forgetItems, RUN_LIKE, RUN_STOP, savedParts, sectionSetups } from './writer'

/** what something was, and what it is since */
type Turn = [was: string, now: string]

interface Step {
  accept: boolean
  count: number
  items: Map<number, Turn>
  parts: Map<string, Turn>
  comments: Map<string, Turn>
  /** the paragraphs whose XML in the file changed (deleted ones too), and those that hold runs of such a one */
  pids: number[]
  drop: number[]
  /** it was taken back: kept to be done again exactly */
  off?: boolean
  /** the runs a change of format is decided of, or that stand after a mark a change may take away (see `DocxDocument.decided`) */
  looks: string[]
  /** what the editor had written then: paragraphs and new tables, tables of the file */
  wrote: { paras: Map<number, string>; items: Map<number, string> }
}

const stepsOf = new WeakMap<DocxDocument, Map<string, Step>>()

/** the changes of a paragraph written by the editor that are not of its text: they came with the runs of the file */
const CARRIED = /<(?:[\w.-]+:)?(?:\w+Change|(?:moveFrom|moveTo)Range\w+|txbxContent|oMath|ruby|fldSimple)[\s/>]|<(?:[\w.-]+:)?numPr>(?:(?!numPr>)[^])*?<(?:[\w.-]+:)?ins[\s/]/
/** the parts beside the body that hold text */
const TEXT_PART = /\/(header|footer|footnotes|endnotes|comments)$/

const holder = (c: RChild[]): RNode => ({ q: '', a: '', c, self: false })
const partsOf = (doc: DocxDocument) => new Set([...doc.rels.values()].filter((r) => !r.external && TEXT_PART.test(r.type) && doc.pkg.has(r.target)).map((r) => r.target))

/** the runs of paragraph `p` that come next after a change with a bookmark or a comment in it: it may go with the change */
function afterMarks(p: RNode): number[] {
  const out: number[] = []
  let run = 0
  const walk = (n: RNode, change: boolean): void =>
    walkOoxml(n, (c) => {
      const l = local(c.q)
      if (RUN_LIKE.has(l)) run++
      if (change && POINTS.has(l)) out.push(run)
      if (change || !RUNS.has(l)) return RUN_STOP.has(l)
      walk(c, true)
      return true
    }, DOCX_UNDERSTOOD)
  walk(p, false)
  return [...new Set(out)]
}

async function planned(doc: DocxDocument, accept: boolean): Promise<Step> {
  const step: Step = { accept, count: 0, items: new Map(), parts: new Map(), comments: new Map(), pids: [], drop: [], looks: [], wrote: { paras: new Map(), items: new Map() } }
  /** `xml` settled as a whole; undefined: nothing in it is */
  const settled = (xml: string): { now: string; n: number } | undefined => {
    if (!MAY_CHANGE.test(xml)) return undefined
    const all = holder(parseRaw(xml))
    const n = countChanges(all)
    const settler = new ChangeSettler(accept)
    for (const c of all.c) if (isNode(c)) settler.deep(c)
    return settler.changed ? { now: serialize(all.c), n: n - countChanges(all) } : undefined
  }
  for (const part of partsOf(doc)) {
    const was = await doc.pkg.text(part)
    const x = settled(was)
    if (!x) continue
    step.parts.set(part, [was, x.now])
    step.count += x.n
  }
  for (const [id, o] of doc.comments.orig) {
    const x = settled(o.xml)
    if (x) step.comments.set(id, [o.xml, x.now])
  }

  const moves = doc.items.some(hasMoves) ? moveGroups(doc.items.join(''))?.moves : undefined
  /** the moves with a half in the items worked on, before and after */
  const [had, has] = [new Set<string>(), new Set<string>()]
  const nodes = new Map<number, { list: RChild[]; n: number }>()
  const pidOf = new Map<RNode, number>()
  const held = new Set<RNode>()
  const was = new Map<number, string>()
  const present = new Set(doc.order())
  const read = (i: number): RChild[] => {
    let x = nodes.get(i)
    if (!x) {
      const list = parseRaw(doc.items[i])
      const pids = collectParasRaw(list).flatMap(({ node }, ord) => {
        const pid = doc.ordPid.get(`${i}:${ord}`)
        if (pid === undefined) return []
        pidOf.set(node, pid)
        const xml = serialize(node)
        was.set(pid, xml)
        const pPr = kidOf(node, 'pPr')
        if (kidOf(pPr, 'pPrChange')) doc.changedPPr.set(pid, clone(pPr!))
        const own = doc.origLoc.get(pid)?.read.held
        if (own) for (const [k, r] of collectRunsRaw(node).entries()) if (own.includes(k)) held.add(r)
        for (const k of afterMarks(node)) step.looks.push(`${pid}:${k}`)
        if (/rPrChange[\s>]/.test(xml)) collectRunsRaw(node).forEach((r, k) => kidOf(kidOf(r, 'rPr'), 'rPrChange') && step.looks.push(`${pid}:${k}`))
        return [pid]
      })
      // (what the editor took out of the document is no change anyone sees)
      x = { list, n: !pids.length || pids.some((pid) => present.has(pid)) ? countChanges(holder(list), moves, had) : NaN }
      nodes.set(i, x)
    }
    return x.list
  }
  const readOnly = (p: RNode) => !!doc.origLoc.get(pidOf.get(p) ?? -1)?.read.ro
  const settler = new ChangeSettler(accept, { places: true, readOnly, emptied: (p) => step.drop.push(pidOf.get(p)!), held: (r) => held.has(r) })
  const may = doc.items.flatMap((xml, i) => (MAY_CHANGE.test(xml) ? [i] : []))
  for (const i of may) {
    const all = holder(read(i))
    settler.shallow(all)
    nodes.get(i)!.list = all.c
  }
  // the marks of read-only paragraphs of the body itself: the next one may be in the next item
  const own = may.filter((i) => read(i).some((n) => isNode(n) && local(n.q) === 'p' && readOnly(n) && holdsMark(n)))
  if (own.length) {
    const blocks: RNode[] = []
    for (let i = own[0]; i < doc.items.length; i++) {
      const list = read(i).filter(isNode)
      blocks.push(...list)
      if (i > own[own.length - 1] && list.some((n) => !(local(n.q) === 'p' && readOnly(n)))) break
    }
    settler.shownMarks(blocks)
  }
  for (const [i, { list, n }] of nodes) {
    const now = serialize(list)
    if (now === doc.items[i]) continue
    step.items.set(i, [doc.items[i], now])
    step.count += (n || 0) - (n ? countChanges(holder(list), moves, has) : 0)
  }
  step.count += [...had].filter((name) => !has.has(name)).length
  for (const [node, pid] of pidOf) if (serialize(node) !== was.get(pid)) step.pids.push(pid)
  if (step.items.size) {
    const again = new Set(step.pids)
    // (the mark of a paragraph emptied here may look as a run of the file did, which has its own look now)
    const looks = [...step.items.values()].some(([was]) => /rPrChange[\s>]/.test(was))
    for (const [id, xml] of doc.genXml) {
      // (one written as a new table may have tables of the file in its cells)
      const table = doc.newTables.get(id)
      if ((table ? MAY_CHANGE : CARRIED).test(xml) || (looks && /pPr>[^]*?rPr>/.test(xml))) again.add(table ? anyIn(doc, table) : id)
    }
    // (a row, or a table in a cell, is written with its table: by a paragraph of that)
    for (const [id, xml] of doc.itemXml) if (MAY_CHANGE.test(xml)) again.add(anyIn(doc, doc.itemTables.get(id)))
    step.pids = [...again]
  }
  return step
}

/** a paragraph the editor has, of those of a table */
const anyIn = (doc: DocxDocument, pids: number[] | undefined): number => pids?.find((pid) => !doc.within.has(pid)) ?? -1

/** what the editor wrote since `step` was made, with what it left (nothing in that says it was a change): a paragraph of each */
function writtenSince(doc: DocxDocument, step: Step): number[] {
  if (!step.items.size) return []
  const since = (now: Map<number, string>, was: Map<number, string>) => [...now].flatMap(([id, xml]) => (was.get(id) === xml ? [] : [id]))
  const own = since(doc.itemXml, step.wrote.items).map((id) => anyIn(doc, doc.itemTables.get(id)))
  const paras = since(doc.genXml, step.wrote.paras).map((id) => (doc.newTables.has(id) ? anyIn(doc, doc.newTables.get(id)) : id))
  return [...own, ...paras]
}

const isEmpty = (s: Step) => !s.items.size && !s.parts.size && !s.comments.size

/**
 * Accepts (or rejects) all the changes the editor's model does not have, under the name `key`; null takes back what was
 * done under it. Every copy of a shared document does it, in the same order: the answer is made from the document alone.
 * `same`: what was taken back is done again as it was, whatever else could be decided now. Null: there was nothing to do.
 */
export async function settleChanges(doc: DocxDocument, key: string, accept: boolean | null, same = false): Promise<DocxSettled | null> {
  if (!doc.ready) throw new Error('Document is still loading')
  let steps = stepsOf.get(doc)
  if (!steps) stepsOf.set(doc, (steps = new Map()))
  const known = steps.get(key)
  const back = !!known && !known.off
  if (accept === null ? !back : back || (same && !known)) return null
  const step = back || same ? known! : await planned(doc, accept!)
  if (isEmpty(step)) {
    // (made again after another's, with nothing left to do: what it did the first time is not to be done under its name later)
    steps.delete(key)
    return null
  }
  const [from, to] = back ? [1, 0] : [0, 1]
  const items: number[] = []
  for (const [i, x] of step.items) if (doc.items[i] === x[from]) (doc.items[i] = x[to]), items.push(i)
  forgetItems(doc, items)
  for (const run of step.looks) doc.decided.add(run)
  const parts: string[] = []
  // (a header written since stays as it was written)
  for (const [part, x] of step.parts) if ((await doc.pkg.text(part)) === x[from]) doc.pkg.setPart(part, x[to]), parts.push(part)
  const comments: DocComment[] = []
  const texts: NonNullable<DocxSettled['texts']> = []
  for (const [id, x] of step.comments) {
    const o = doc.comments.orig.get(id)!
    if (o.xml !== x[from]) continue
    o.xml = x[to]
    const text = commentText(parseXml(o.xml, undefined, DOCX_UNDERSTOOD))
    const c = doc.comments.map.get(id)
    // (one written since keeps what was written; who listens to the comments is told as for one written)
    if (c?.text === o.text && c.text !== text) {
      const now = { ...c, text }
      doc.comments.map.set(id, now)
      doc.comments.onChange?.(id, now)
      comments.push(now)
    }
    if (o.text !== text) texts.push([id, o.text, text])
    o.text = text
  }
  step.off = back
  if (!back) step.wrote = { paras: new Map(doc.genXml), items: new Map(doc.itemXml) }
  steps.set(key, step)
  doc.settled = [...steps.values()].some((s) => !s.off)
  doc.markEdited()
  // (one deleted when it was decided may be there again when that is taken back)
  const present = new Set(doc.order())
  const pids = [...new Set([...step.pids, ...(back ? writtenSince(doc, step) : [])])].filter((pid) => present.has(pid))
  return { ...(await shown(doc, step, items, parts)), ...(comments.length ? { comments } : {}), ...(texts.length ? { texts } : {}), count: step.count, pids, drop: back ? [] : step.drop }
}

/** what the editor has to show anew: tables with what is in their cells, headers, the page */
async function shown(doc: DocxDocument, step: Step, items: number[], parts: string[]): Promise<Pick<DocxSettled, 'tables' | 'markers' | 'notes' | 'hf' | 'page' | 'noteText'>> {
  const tables: Table[] = []
  for (const i of items) {
    if (!doc.tables.get(i)?.length) continue
    const met = new Set<number>()
    const blocks = doc.reread(i, (pid, rec) => {
      met.add(pid)
      const prev = doc.info.get(pid)
      if (rec.ro && prev && doc.origLoc.get(pid)?.inner) doc.info.set(pid, { ...prev, ...rec, notes: rec.notes, num: rec.num, marker: prev.marker, lst: prev.lst })
    })
    tables.push(...blocks.filter((b): b is Table => b.t === 'tbl'))
    // (nothing counts a list item that is gone)
    for (const pid of doc.itemParas.get(i) ?? []) {
      const inf = pid !== undefined && !met.has(pid) && doc.origLoc.get(pid)?.inner ? doc.info.get(pid) : undefined
      if (inf) doc.info.set(pid, { ...inf, num: undefined, notes: undefined })
    }
  }
  const { markers } = editResult(doc, {}, true)
  const notes = Object.fromEntries(doc.recountNotes())
  const mark = (list: Block[]) => {
    for (const b of list) {
      if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) mark(c.blocks)
      if (b.t !== 'p' || b.pid === undefined) continue
      const { marker, lst } = doc.info.get(b.pid) ?? {}
      delete b.marker
      delete b.lst
      if (marker) Object.assign(b, { marker, lst })
    }
  }
  mark(tables)
  const out: Awaited<ReturnType<typeof shown>> = { tables, markers, ...(Object.keys(notes).length ? { notes } : {}) }
  const sects = items.some((i) => /sectPrChange[\s>]/.test(step.items.get(i)!.join('')))
  if (sects) {
    const last = rootEl(parseRaw(doc.items[doc.items.length - 1] ?? ''))
    if (last && local(last.q) === 'sectPr') doc.page = pageSetup(parseXml(serialize(clone(last)), undefined, DOCX_UNDERSTOOD))
    out.page = { page: { ...doc.page, ...doc.pageSet }, sects: sectionSetups(doc) }
  }
  const touched = (type: RegExp) => [...doc.rels.values()].some((r) => parts.includes(r.target) && type.test(r.type))
  if (touched(/\/(footnotes|endnotes)$/)) out.noteText = true
  if (touched(/\/(header|footer)$/))
    out.hf = { headers: (await doc.headers()) ?? {}, titlePg: doc.titlePgSet ?? doc.titlePg, sects: sectionSetups(doc) }
  return out
}

/** How many tracked changes a save of the document as it is would write, in all its parts; `rest`: some are for `settleChanges` (`accept`). */
export async function changesLeft(doc: DocxDocument, accept: boolean): Promise<ChangesLeft> {
  if (!doc.ready) throw new Error('Document is still loading')
  const { body } = await savedParts(doc)
  let all = 0
  const seen = new Set<string>()
  const count = (xml: string, moves?: Record<string, string>) => {
    if (MAY_CHANGE.test(xml)) all += countChanges(holder(parseRaw(xml)), moves, seen)
  }
  const xml = body ?? doc.items.join('')
  count(xml, hasMoves(xml) ? moveGroups(xml)?.moves : undefined)
  for (const part of partsOf(doc)) count(await doc.pkg.text(part))
  return { all: all + seen.size, rest: !isEmpty(await planned(doc, accept)), ...(seen.size ? { moves: [...seen] } : {}) }
}
