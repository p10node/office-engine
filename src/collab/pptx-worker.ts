/**
 * Worker side of PPTX collaboration: each operation is recorded as what it changed on its slide (the shapes it touched,
 * their order, the background), for an exact rollback (rebase) and for shared undo. What this copy says of the runs of
 * a text (its templates, its run maps) is its own, made again from the slide when an operation changed the text.
 */
import { addImagePart, idOf, layoutsOf, setLayoutRel, shapeOps, slideImageRel, slideOp, spTreeOf } from '../core/pptx/edit'
import type { ParaMoves } from '../core/pptx/parser'
import type { PptxPresentation } from '../core/pptx/parser'
import type { PresentationMeta, ShapeOp, SlideModel, SlideOp } from '../core/pptx/types'
import { relOfType } from '../core/opc'
import { idleLinks } from '../core/pptx/prune'
import { isCommentRel, unlinkedSlide } from '../core/pptx/comments'
import { crc32 } from '../core/zipwrite'
import { isNode, kidOf, kidsOf, local, parseRaw, rootEl, serialize, walkOoxml, type RChild, type RNode } from '../core/raw'
import { jumps, packWas, readableRec, unpackWas, type POp, type PRec, type TextWas } from './pptx-ops'
import { mergeText } from './pptx-text'
import { idsIn } from '../core/pptx/joins'
import { addAnimations, aims, animationsOf, effectParagraphs, movedTo, paragraphsOf, placeTiming, removeAnimations, retime, timingOf } from '../core/pptx/timing'

/** a slide taken apart into what operations change one by one */
interface Frame {
  /** the shapes of the shape tree by key (their id), as XML */
  shapes: Map<string, string>
  /** the keys in drawing order */
  order: string[]
  /** `p:bg` as XML (null: the slide has none) */
  bg: string | null
  /** the part of the slide's layout */
  layout: string | null
  /** `p:timing` as XML (null: the slide has none) */
  timing: string | null
}

interface Pair<T> {
  before: T
  after: T
}

interface CellDiff {
  key: string
  r: number
  c: number
  before: string
  after: string
}

/**
 * What one operation changed, and nothing else: so undoing it (or rolling it back during a rebase) touches only that,
 * and leaves what others changed in the same slide meanwhile as they left it.
 */
interface Rec {
  id: number
  path: string
  op: string
  /** of a part of another step (`fit`), or of what took one back: it is not counted among its site's (see `MAX_RECS`) */
  part?: boolean
  /** shapes whose XML changed, appeared (before: null) or went (after: null) */
  shapes: Map<string, Pair<string | null>>
  /** individual table cells (`a:tc`) changed when the rest of their graphic frame stayed the same */
  cells?: CellDiff[]
  /** the drawing order, when the operation changed it (an insert, a delete, a reorder) */
  order?: Pair<string[]>
  bg?: Pair<string | null>
  layout?: Pair<string | null>
  timing?: Pair<string | null>
  /** how many slide list operations there were when it was made (see `epoch`) */
  epoch?: number
  /** what it noted as deleted from the slide (see `core/pptx/prune`): a rollback forgets it, an undo does not */
  noted?: string[]
  /** the relationships it made for parts it copied (a duplicated chart): a rollback takes them and the parts away */
  made?: string[]
}

export interface PptxCollabResult {
  /** slide index + its new model */
  slide?: number
  model?: SlideModel
  /** slide list changed */
  meta?: PresentationMeta
  /** image relationship id (image ops) */
  rid?: string
  /** the part that holds the image (image ops) */
  media?: string
  /** operations a shared undo can take nothing of back any more: what they changed was on a slide now deleted */
  gone?: string[]
}

/** what `apply` hands back for the operation that is shared: what it did here, as content (see `POp`) */
export interface PCarried {
  /** a text edit: the paragraphs it wrote, and those it was made of */
  xml?: string[]
  was?: TextWas
  /** and where the text's paragraphs went, when the words alone do not say it (see `ParaMoves`) */
  lines?: ParaMoves
  /** an operation taken back or made again: what that operation changed */
  rec?: PRec
}

/** one element as XML, or none (null): what a record says a shape or a background was */
const element = (x: string | null) => {
  if (x === null) return true
  const nodes = parseRaw(x).filter((n) => isNode(n) || n.trim())
  return nodes.length === 1 && isNode(nodes[0])
}

/** what one operation changed, as an operation carries it; undefined when `x` (it comes from the room) is not that */
function recOf(x: PRec, id: number, op: string): Rec | undefined {
  if (!readableRec(x)) return undefined
  const shapes = new Map<string, Pair<string | null>>()
  for (const [key, before, after] of x.shapes) {
    if (!element(before) || !element(after)) return undefined
    shapes.set(key, { before, after })
  }
  const rec: Rec = { id, path: x.path, op, shapes }
  if (x.cells) {
    const cells: CellDiff[] = []
    for (const [key, r, c, before, after] of x.cells) {
      if (!element(before) || !element(after)) return undefined
      cells.push({ key, r, c, before, after })
    }
    if (cells.length) rec.cells = cells
  }
  if (x.order) rec.order = { before: x.order.before, after: x.order.after }
  if (x.bg) {
    if (!element(x.bg.before) || !element(x.bg.after)) return undefined
    rec.bg = { before: x.bg.before, after: x.bg.after }
  }
  if (x.layout) rec.layout = { before: x.layout.before, after: x.layout.after }
  if (x.timing) {
    if (!element(x.timing.before) || !element(x.timing.after)) return undefined
    rec.timing = { before: x.timing.before, after: x.timing.after }
  }
  return rec
}

/** whether a shape that is under one element of the slide on side `from` of the record is under another on side `to` */
function movesShapes(rec: Rec, from: 'before' | 'after', to: 'before' | 'after'): boolean {
  const ids = (xml: string | null) => (xml ? [...xml.matchAll(/<(?:[\w.-]+:)?cNvPr\s[^>]*?\bid="(\d+)"/g)].map((m) => m[1]) : [])
  const was = new Map<string, string>()
  for (const [k, s] of rec.shapes) for (const id of ids(s[from])) was.set(id, k)
  return [...rec.shapes].some(([k, s]) => ids(s[to]).some((id) => was.has(id) && was.get(id) !== k))
}

const wireOf = (r: Rec): PRec => ({
  path: r.path,
  shapes: [...r.shapes].map(([k, s]) => [k, s.before, s.after]),
  ...(r.cells?.length ? { cells: r.cells.map((c) => [c.key, c.r, c.c, c.before, c.after]) } : {}),
  ...(r.order ? { order: r.order } : {}),
  ...(r.bg ? { bg: r.bg } : {}),
  ...(r.layout ? { layout: r.layout } : {}),
  ...(r.timing ? { timing: r.timing } : {}),
})

/** the `a:tbl` element inside a `graphicFrame` shape, if it holds a table */
function tableOf(frame: RNode): RNode | undefined {
  if (local(frame.q) !== 'graphicFrame') return undefined
  let tbl: RNode | undefined
  walkOoxml(frame, (c) => {
    if (tbl) return true
    if (local(c.q) === 'tbl') tbl = c
    return !!tbl
  })
  return tbl
}

/**
 * If `beforeXml` and `afterXml` are the same table graphic frame differing only in individual `a:tc` elements,
 * returns those cell diffs so undoing a cell edit does not conflict with edits in other cells.
 */
function diffTableCells(key: string, beforeXml: string, afterXml: string): CellDiff[] | undefined {
  const aRoot = parseRaw(beforeXml).find(isNode)
  const bRoot = parseRaw(afterXml).find(isNode)
  if (!aRoot || !bRoot) return undefined
  const aTbl = tableOf(aRoot)
  const bTbl = tableOf(bRoot)
  if (!aTbl || !bTbl) return undefined
  const aRows = kidsOf(aTbl, 'tr')
  const bRows = kidsOf(bTbl, 'tr')
  if (aRows.length !== bRows.length) return undefined
  const diffs: CellDiff[] = []
  for (let r = 0; r < aRows.length; r++) {
    const aCells = kidsOf(aRows[r], 'tc')
    const bCells = kidsOf(bRows[r], 'tc')
    if (aCells.length !== bCells.length) return undefined
    for (let c = 0; c < aCells.length; c++) {
      const ax = serialize(aCells[c])
      const bx = serialize(bCells[c])
      if (ax === bx) continue
      diffs.push({ key, r, c, before: ax, after: bx })
      const idx = aRows[r].c.indexOf(aCells[c])
      if (idx < 0) return undefined
      aRows[r].c[idx] = bCells[c]
    }
  }
  return diffs.length && serialize(aRoot) === afterXml ? diffs : undefined
}

/**
 * The animations go back with the shapes: all of them, when they and the shapes are as the operation left them.
 * Changed by others since, they stay: what is said of a shape the operation brought goes and comes with it, and the
 * paragraph numbers follow the texts that are put back (a line that comes back has its effect again only so).
 */
function restoreTiming(nodes: RChild[], rec: Rec, from: 'before' | 'after', to: 'before' | 'after', done: Set<string>) {
  const timing = timingOf(nodes)
  // (a shape left as someone else made it keeps what is said of it)
  if (rec.timing && [...rec.shapes.keys()].every((k) => done.has(k)) && (timing ? serialize([timing]) : null) === rec.timing[from]) {
    const root = rootEl(nodes)!
    const back = rec.timing[to]
    const node = back === null ? undefined : (parseRaw(back)[0] as RNode)
    if (!timing) return node && placeTiming(nodes, node)
    const swap = (n: RNode) => {
      const i = n.c.indexOf(timing)
      if (i >= 0) n.c.splice(i, 1, ...(node ? [node] : []))
      else for (const c of n.c) if (isNode(c)) swap(c)
    }
    return swap(root)
  }
  const recorded = (side: 'before' | 'after') => {
    const xml = rec.timing?.[side]
    return xml ? (parseRaw(xml).find(isNode) as RNode) : undefined
  }
  const came = new Set<number>()
  const went = new Set<number>()
  for (const key of done) {
    const s = rec.shapes.get(key)
    if (!s) continue
    // (the shape, and those it holds when it is a group)
    const held = new Set<number>()
    for (const n of parseRaw((s[from] ?? s[to])!)) if (isNode(n)) idsIn(n, held)
    for (const sid of held) {
      if (s[from] === null) came.add(sid)
      // (only what the operation brought with animations: a shape that goes keeps what was said of it before, for it to
      // come back to)
      else if (s[to] === null && rec.timing && !aims(recorded(to)).has(sid)) went.add(sid)
    }
    if (s[from] === null || s[to] === null) continue
    const texts = textsOf(s[to]!)
    for (const [sid, was] of textsOf(s[from]!)) {
      const now = texts.get(sid)
      if (!now) continue
      // (which line is which: as the effects the record has on both sides tell, else as the words do)
      const before = effectParagraphs(recorded(from), sid)
      const same = new Map<number, number>()
      for (const [id, p] of effectParagraphs(recorded(to), sid)) {
        const q = before.get(id)
        if (q !== undefined) same.set(p, q)
      }
      const lines = movedTo(was.map((text, i) => ({ text, k: i })), now.map((text, i) => ({ text, k: same.get(i) ?? -1 - i })))
      retime(nodes, sid, lines, now.length, false)
    }
  }
  if (went.size) removeAnimations(nodes, went)
  bringBack(nodes, came, recorded(to))
  // (a shape put back may have fewer lines than what is said of it names: kept while it was gone, or brought from a
  // record made before others added lines)
  for (const key of done) {
    const xml = rec.shapes.get(key)?.[to]
    if (xml) for (const [sid, texts] of textsOf(xml)) clip(nodes, sid, texts.length)
  }
}

/** takes out what the slide's animations say of the paragraphs of shape `sid` past its `count` */
function clip(nodes: RChild[], sid: number, count: number) {
  const timing = timingOf(nodes)
  let length = count
  for (const m of (timing ? serialize([timing]) : '').matchAll(/\bend="(\d+)"/g)) length = Math.max(length, Math.min(Number(m[1]) + 1, 100_000))
  if (length > count) retime(nodes, sid, Array.from({ length }, (_, i) => (i < count ? i : -1)), count, false)
}

/** puts back what `then` says of the shapes `came` */
function bringBack(nodes: RChild[], came: Set<number>, then: RNode | undefined) {
  if (!came.size || !then) return
  // (what the slide still says of one of them is not said twice)
  const said = aims(timingOf(nodes))
  for (const id of said) came.delete(id)
  const there = new Set<number>()
  for (const n of nodes) if (isNode(n)) idsIn(n, there)
  const carried = animationsOf(then, came, there).timing
  if (carried) addAnimations(nodes, carried)
}

/** an image part of the presentation, as an operation may name one (and nothing else of the package) */
const MEDIA_RE = /^ppt\/media\/[^/]+$/

/**
 * Records kept per site (the author of an operation, from its id): what a participant can still take back is bounded
 * by their own undo history (200 steps), so only their last `MAX_RECS` operations are looked up (and twice as many are
 * kept, for a rollback during a rebase). The bound is on each site's own operations, counted by the counter in the
 * operation's id: the same set on every replica, whatever order the operations were applied in (the order
 * differs: a local operation is applied before the hub places it among the others). A bound on all of them in the order
 * they were applied let a replica forget an operation another still had, and undo it there alone. The size a text takes
 * (`fit`) goes with the step before it and is not counted; so that these do not pile up, no more than four times as many
 * are kept in all.
 */
export const MAX_RECS = 300

/** the site and counter of an operation id (`site.counter.random`, see `Session.nextId`) */
function idParts(id: string): { site: string; n: number } | null {
  const m = /^([^.]+)\.(\d+)\./.exec(id)
  return m ? { site: m[1], n: Number(m[2]) } : null
}

/** how many of a site's records count: not those of parts of a step */
const counted = (list: { rec: Rec }[]) => list.filter((x) => !x.rec.part).length

/** the shapes of a slide shape tree: the top level of `p:spTree` that has an id; key = the id (a repeated one gets a suffix) */
function frameOf(xml: string, layout: string | null): Frame {
  const nodes = parseRaw(xml)
  const shapes = new Map<string, string>()
  const order: string[] = []
  const tree = spTreeOf(nodes)
  for (const c of tree.c) {
    if (!isNode(c)) continue
    const id = idOf(c)
    if (id === undefined) continue
    let key = String(id)
    for (let k = 2; shapes.has(key); k++) key = `${id}~${k}`
    shapes.set(key, serialize(c))
    order.push(key)
  }
  const bg = kidOf(kidOf(rootEl(nodes), 'cSld'), 'bg')
  const timing = timingOf(nodes)
  return { shapes, order, bg: bg ? serialize(bg) : null, layout, timing: timing ? serialize([timing]) : null }
}

const sameList = (a: string[], b: string[]) => a.length === b.length && a.every((x, i) => x === b[i])

/** whether a change gave the text of one of the shapes `named` other paragraphs */
function relined({ before, after }: { before: string | null; after: string | null }, named: Set<number>): boolean {
  if (before === null || after === null) return false
  const was = textsOf(before)
  return [...textsOf(after)].some(([sid, now]) => named.has(sid) && JSON.stringify(was.get(sid)) !== JSON.stringify(now))
}

/** by the id of each shape in `xml` that has a text (the element itself, or one a group holds), its paragraphs */
function textsOf(xml: string): Map<number, string[]> {
  const out = new Map<number, string[]>()
  const walk = (n: RNode) => {
    const id = kidOf(n, 'txBody') ? idOf(n) : undefined
    if (id !== undefined) out.set(id, paragraphsOf(n))
    for (const c of n.c) if (isNode(c)) walk(c)
  }
  for (const n of parseRaw(xml)) if (isNode(n)) walk(n)
  return out
}

const parasOf = (xml: string[]) => xml.map((x) => parseRaw(x).find(isNode)).filter((n): n is RNode => !!n && local(n.q) === 'p')

/** the texts in `el` (a shape, a table cell, or a group of shapes), by the ids of their shapes (a cell: 0) */
function bodiesOf(el: RNode | undefined): Map<number, RNode> {
  const out = new Map<number, RNode>()
  const walk = (n: RNode) => {
    const body = kidOf(n, 'txBody')
    const id = idOf(n) ?? 0
    if (body && !out.has(id)) out.set(id, body)
    if (local(n.q) === 'grpSp') for (const c of n.c) if (isNode(c)) walk(c)
  }
  if (el) walk(el)
  return out
}

/**
 * The element `now` (a shape, a table cell, or a group) with the change of the paragraphs of `from` to those of `to` made
 * in its own, which others changed since, or changed otherwise (moved the shape). `back`: it is an Undo. Undefined: the
 * two differ in no paragraph of a text of its own, or it cannot be done.
 */
function textBack(now: string, from: string | null, to: string | null, back: boolean): RNode | undefined {
  if (from === null || to === null) return undefined
  const [cur, was, then] = [now, from, to].map((x) => parseRaw(x).find(isNode))
  const [bodies, before, after] = [cur, was, then].map(bodiesOf)
  let any = false
  for (const [id, body] of bodies) {
    const [a, b, c] = [before.get(id), after.get(id), body].map((n) => kidsOf(n, 'p'))
    const [x, y, z] = [a, b, c].map((n) => serialize(n))
    if (!a.length || !b.length || x === y) continue
    const paras = x === z ? b : mergeText(a, b, c, { apart: true, back })?.paras
    if (!paras) return undefined
    body.c = [...body.c.filter((n) => !(isNode(n) && local(n.q) === 'p')), ...paras]
    any = true
  }
  return any ? cur : undefined
}

/** `Rec` of what changed from `a` to `b` (the slide) */
function diffFrames(a: Frame, b: Frame, base: Pick<Rec, 'id' | 'path' | 'op'>): Rec {
  const rec: Rec = { ...base, shapes: new Map() }
  const cells: CellDiff[] = []
  for (const k of new Set([...a.shapes.keys(), ...b.shapes.keys()])) {
    const x = a.shapes.get(k) ?? null
    const y = b.shapes.get(k) ?? null
    if (x === y) continue
    const cellDiffs = x !== null && y !== null ? diffTableCells(k, x, y) : undefined
    if (cellDiffs) cells.push(...cellDiffs)
    else rec.shapes.set(k, { before: x, after: y })
  }
  if (cells.length) rec.cells = cells
  if (!sameList(a.order, b.order)) rec.order = { before: a.order, after: b.order }
  if (a.bg !== b.bg) rec.bg = { before: a.bg, after: b.bg }
  if (a.layout !== b.layout) rec.layout = { before: a.layout, after: b.layout }
  // (also as they were when the lines of a text they name are changed: a rollback takes exactly those back, which the
  // words would not always say)
  // (the shapes whose paragraphs they name)
  const named = new Set([...(a.timing ?? '').matchAll(/\bspid="(\d+)"[^>]*>\s*<(?:[\w.-]+:)?txEl/g)].map((m) => Number(m[1])))
  if (a.timing !== b.timing || (named.size && [...rec.shapes.values()].some((s) => relined(s, named)))) rec.timing = { before: a.timing, after: b.timing }
  return rec
}

export class PptxCollabWorker {
  /** by the id handed out for a rollback */
  private recs = new Map<number, Rec>()
  private byOp = new Map<string, Rec>()
  /** the records of each site, in the order of the counters in their operations' ids */
  private sites = new Map<string, { n: number; rec: Rec }[]>()
  private seq = 0
  /** how many slide list operations were applied: an operation from before revision 12 takes back nothing made before one */
  private epoch = 0
  /**
   * image key → its media part. Not a relationship id: that names a relationship of one slide, and a picture inserted
   * on a slide refers to its image through a relationship of that slide (looked up, or made, when it is inserted).
   */
  private images = new Map<string, string>()

  constructor(
    private pres: PptxPresentation,
    private maxRecs = MAX_RECS,
  ) {}

  /** text templates of every slide, taken before any op (and right after slide-list changes): what the model's run references point into, in this copy */
  private async originals() {
    for (const s of this.pres.meta.slides) await this.pres.keepOriginal(s.path)
  }

  private ready?: Promise<void>

  private index(path: string): number {
    return this.pres.meta.slides.findIndex((s) => s.path === path)
  }

  private async capture(path: string): Promise<Frame> {
    return frameOf(await this.pres.pkg.text(path), relOfType(await this.pres.pkg.rels(path), 'slideLayout')?.target ?? null)
  }

  /**
   * Puts the slide back to the `to` side of `rec` (`before`: undo / rollback, `after`: redo), what it changed and only
   * that. Something that is not as the operation left it (`from` side), because someone else changed it since, is left
   * as it is: a shape someone moved is not put back where it was, the rest of this operation still is. During a
   * rebase everything after the operation is rolled back first, so everything is as it left it.
   */
  private async restore(rec: Rec, to: 'before' | 'after') {
    const from = to === 'before' ? 'after' : 'before'
    const pres = this.pres
    const nodes = parseRaw(await pres.pkg.text(rec.path))
    const tree = spTreeOf(nodes)
    const keyed = () => {
      const m = new Map<string, number>()
      const seen = new Map<string, number>()
      tree.c.forEach((c, i) => {
        const id = isNode(c) ? idOf(c) : undefined
        if (id === undefined) return
        const n = (seen.get(String(id)) ?? 0) + 1
        seen.set(String(id), n)
        m.set(n === 1 ? String(id) : `${id}~${n}`, i)
      })
      return m
    }
    const at = keyed()
    const current = (k: string) => (at.has(k) ? serialize(tree.c[at.get(k)!]) : null)
    const curOrder = [...at.keys()]
    const done = new Set<string>()
    const added = new Map<string, RNode>()
    const gone = new Set<number>()
    // A record that moved shapes from one element of the slide into another (a group made or taken apart) goes back
    // whole or not at all: a part of it would leave a shape on the slide twice, or bring back one that was deleted
    if (movesShapes(rec, from, to) && [...rec.shapes].some(([k, s]) => current(k) !== s[from])) return
    // and so with a change of layout: its placeholders and the layout they are matched with go together
    if (rec.layout && ((await this.capture(rec.path)).layout !== rec.layout[from] || [...rec.shapes].some(([k, s]) => current(k) !== s[from]))) return
    for (const [k, s] of rec.shapes) {
      if (current(k) !== s[from]) {
        // (someone else changed it since: of a text it is this operation's part that is taken back, theirs stays)
        const i = at.get(k)
        const both = i !== undefined && textBack(current(k)!, s[from], s[to], to === 'before')
        if (both) (tree.c[i!] = both), done.add(k)
        continue
      }
      done.add(k)
      const i = at.get(k)
      if (s[to] === null) {
        if (i !== undefined) gone.add(i)
      } else if (i !== undefined) tree.c[i] = parseRaw(s[to]!)[0] as RNode
      else added.set(k, parseRaw(s[to]!)[0] as RNode)
    }
    for (const cell of rec.cells ?? []) {
      const i = at.get(cell.key)
      if (i === undefined || gone.has(i)) continue
      const frame = tree.c[i]
      if (!isNode(frame)) continue
      const tbl = tableOf(frame)
      const tr = tbl ? kidsOf(tbl, 'tr')[cell.r] : undefined
      const tc = tr ? kidsOf(tr, 'tc')[cell.c] : undefined
      if (!tc) continue
      const back = serialize(tc) === cell[from] ? (parseRaw(cell[to])[0] as RNode) : textBack(serialize(tc), cell[from], cell[to], to === 'before')
      if (!back) continue
      const idx = tr!.c.indexOf(tc)
      if (idx < 0) continue
      tr!.c[idx] = back
      done.add(cell.key)
    }
    if (gone.size) tree.c = tree.c.filter((_, i) => !gone.has(i))
    // the shapes that are there now, in their order, then what comes back, then the order the operation had when it is
    // the one they have now (nobody has moved anything since): otherwise a shape that comes back goes after the one
    // that was before it
    const now = keyed()
    const base = [...now.keys()]
    let final = base
    const order = rec.order
    if (order) {
      const wanted = order[to]
      const exact = sameList(curOrder, order[from])
      const pos = (k: string) => wanted.indexOf(k)
      if (exact) {
        const present = new Set([...base, ...added.keys()])
        final = wanted.filter((k) => present.has(k))
        // shapes that stayed (their change was someone else's): after the one that was before them
        base.forEach((k, i) => {
          if (final.includes(k)) return
          const prev = [...base.slice(0, i)].reverse().find((x) => final.includes(x))
          final.splice(prev === undefined ? 0 : final.indexOf(prev) + 1, 0, k)
        })
      } else {
        final = [...base]
        for (const k of added.keys()) {
          let before: string | undefined
          for (let j = pos(k) - 1; j >= 0 && before === undefined; j--) if (final.includes(wanted[j])) before = wanted[j]
          final.splice(before === undefined ? 0 : final.indexOf(before) + 1, 0, k)
        }
      }
    } else final = [...base, ...added.keys()]
    // laid into the places the shapes took in the tree (the other children of the tree keep theirs)
    const nodeOf = (k: string) => added.get(k) ?? (tree.c[now.get(k)!] as RNode)
    const slots = [...now.values()].sort((a, b) => a - b)
    const placed = final.map(nodeOf)
    const out: RChild[] = []
    let n = 0
    tree.c.forEach((c, i) => {
      out.push(slots.includes(i) ? placed[n++] : c)
      // (more shapes than places: the rest go after the last one)
      if (i === slots[slots.length - 1]) while (n < placed.length) out.push(placed[n++])
    })
    if (!slots.length) {
      const ext = out.findIndex((c) => isNode(c) && local(c.q) === 'extLst')
      out.splice(ext < 0 ? out.length : ext, 0, ...placed)
    }
    tree.c = out
    if (rec.bg) {
      const cSld = kidOf(rootEl(nodes), 'cSld')
      const bg = kidOf(cSld, 'bg')
      if (cSld && (bg ? serialize(bg) : null) === rec.bg[from]) {
        cSld.c = cSld.c.filter((c) => c !== bg)
        if (rec.bg[to] !== null) cSld.c.unshift(parseRaw(rec.bg[to]!)[0])
        cSld.self = false
      }
    }
    restoreTiming(nodes, rec, from, to, done)
    pres.pkg.setPart(rec.path, serialize(nodes))
    const layout = rec.layout?.[to]
    // (only to a layout of the deck: the record may come from the room)
    if (layout && (await layoutsOf(pres, rec.path)).layouts.some((l) => l.path === layout)) await setLayoutRel(pres, rec.path, layout)
    // the texts of the shapes put back are what they were: what this copy says of their runs is made again from them
    if (done.size) await pres.syncText(rec.path, new Set([...done].map((k) => Number(k.split('~')[0]))))
    pres.touched = true
  }

  /** by part, the animations last recorded: a text is typed letter by letter, and they are held once, not once each */
  private lastTiming = new Map<string, string>()

  private once(path: string, timing: string | null): string | null {
    if (timing === null) return null
    const last = this.lastTiming.get(path)
    if (last === timing) return last
    this.lastTiming.set(path, timing)
    return timing
  }

  private add(rec: Rec) {
    if (rec.timing) rec.timing = { before: this.once(rec.path, rec.timing.before), after: this.once(rec.path, rec.timing.after) }
    this.recs.set(rec.id, rec)
    this.byOp.set(rec.op, rec)
    const p = idParts(rec.op)
    const site = p?.site ?? ''
    const n = p?.n ?? rec.id
    const list = this.sites.get(site) ?? []
    this.sites.set(site, list)
    let i = list.length
    while (i > 0 && list[i - 1].n > n) i--
    list.splice(i, 0, { n, rec })
    // (kept twice as many as are looked up: a rollback during a rebase only ever needs the last ones)
    while (list.length > this.maxRecs * 2 && (list.length > this.maxRecs * 4 || counted(list) > this.maxRecs * 2)) this.drop(list.shift()!.rec)
  }

  private drop(rec: Rec) {
    this.recs.delete(rec.id)
    if (this.byOp.get(rec.op) === rec) this.byOp.delete(rec.op)
  }

  /** drops a record altogether: it no longer counts among its site's last ones either */
  private forget(r: Rec) {
    const list = this.sites.get(idParts(r.op)?.site ?? '')
    const k = list ? list.findIndex((x) => x.rec === r) : -1
    if (k >= 0) list!.splice(k, 1)
    this.drop(r)
  }

  /** the record of the operation `op`, when it is among the last `maxRecs` of its site's (a rule on the records there are, not on when they were made) */
  private find(op: string): Rec | undefined {
    const rec = this.byOp.get(op)
    if (!rec) return undefined
    const list = this.sites.get(idParts(op)?.site ?? '')
    const i = list ? list.findIndex((x) => x.rec === rec) : -1
    // (a part of a step is there as long as that)
    return i >= 0 && counted(list!.slice(i)) + (rec.part ? 1 : 0) <= this.maxRecs ? rec : undefined
  }

  private async model(path: string): Promise<PptxCollabResult> {
    const i = this.index(path)
    return i < 0 ? {} : { slide: i, model: await this.pres.slide(i) }
  }

  async apply(op: POp): Promise<{ res: PptxCollabResult; rec: number | null; carried?: PCarried }> {
    const pres = this.pres
    await (this.ready ??= this.originals())
    if (op.t === 'image') {
      const i = this.index(op.slide)
      if (i < 0) return { res: {}, rec: null }
      let media = this.images.get(op.key)
      if (!media || !pres.pkg.has(media)) {
        media = await addImagePart(pres, op.bytes, op.ext, op.svg)
        this.images.set(op.key, media)
      }
      return { res: { rid: await slideImageRel(pres, op.slide, media), media }, rec: null }
    }
    if (op.t === 'slides') {
      const o = op.op
      const at = (p: string) => this.index(p)
      let s: SlideOp | null = null
      if (o.op === 'add') s = { op: 'add', after: o.after ? at(o.after) : -1, layout: o.layout }
      else if (at(o.path) >= 0) {
        // (the slide to go after, when it is gone: the copy goes beside the one copied)
        if (o.op === 'duplicate') s = { op: 'duplicate', index: at(o.path), ...(o.after === null ? { after: -1 } : o.after && at(o.after) >= 0 ? { after: at(o.after) } : {}) }
        else if (o.op === 'delete') s = pres.meta.slides.length > 1 ? { op: 'delete', index: at(o.path) } : null
        else if (o.op === 'move') s = { op: 'move', from: at(o.path), to: Math.max(0, Math.min(o.to, pres.meta.slides.length - 1)) }
        else s = { op: 'hide', index: at(o.path), hidden: o.hidden }
      }
      if (!s) return { res: {}, rec: null }
      const meta = await slideOp(pres, s)
      // shared undo covers slide edits through records, not the view's own history
      pres.undoStack = []
      pres.redoStack = []
      await this.originals()
      // Records name their slides by part and their shapes by id: a slide added, moved, hidden or duplicated changes
      // nothing in them. A slide deleted takes its own with it (the next slide added may get its file name), and those
      // that could put a jump to it back.
      this.epoch++
      const gone: string[] = []
      if (o.op === 'delete') {
        for (const rec of [...this.byOp.values()]) {
          if (rec.path !== o.path && !jumps(wireOf(rec))) continue
          this.forget(rec)
          gone.push(rec.op)
        }
      }
      return { res: { meta: { ...meta, slides: meta.slides.map((x) => ({ ...x })) }, ...(gone.length ? { gone } : {}) }, rec: null }
    }
    // comments are set through the engine (main-thread adapter)
    if (op.t === 'comment') return { res: {}, rec: null }
    let path: string
    let target: Rec | undefined
    let carried: PCarried | undefined
    let merged: true | undefined
    let left: number[] | undefined
    if (op.t === 'revert') {
      // What the operation changed comes with this one: a copy that joined after it (from a snapshot) holds no record
      // of it. The copy that takes it back says it, from its own record; an operation from before that names one only.
      if (op.rec === undefined) {
        const own = this.find(op.target)
        if (own && (op.follows || own.epoch === this.epoch)) carried = { rec: wireOf(own) }
      }
      const said = op.rec ?? carried?.rec
      target = said ? recOf(said, 0, op.target) : undefined
      if (!target) return { res: {}, rec: null }
      path = target.path
    } else path = op.slide
    const i = this.index(path)
    if (i < 0) return { res: {}, rec: null }
    const before = await this.capture(path)
    // (it may take a shape away, on which another makes a comment meanwhile)
    if (op.t !== 'text') await pres.comments.look(path)
    const had = pres.deleted.get(path)?.size ?? 0
    const made: string[] = []
    if (op.t === 'text') {
      // (an edit that did nothing where it was made)
      if (op.xml && !op.xml.length) return { res: {}, rec: null }
      try {
        // The paragraphs are made once, by the copy that edits (from its templates, which are its own), and written
        // as they are by every copy, this one too.
        const made = op.xml ? undefined : await pres.textXml(i, op.sid, op.paras ?? [], op.cell)
        const lines = op.xml ? op.lines : made!.lines
        if (made) {
          const was = op.base && packWas((await pres.textXml(i, op.sid, op.base, op.cell)).xml, made.xml)
          carried = { xml: made.xml, ...(was ? { was } : {}), ...(lines ? { lines } : {}) }
        }
        const xml = op.xml ?? made!.xml
        const was = unpackWas(made ? carried!.was : op.was, xml)
        const combine = was && ((cur: RNode[], nodes: RNode[]) => mergeText(parasOf(was), nodes, cur, { back: !!op.back }))
        const model = await pres.setTextXml(i, op.sid, xml, op.cell, made?.map, false, op.size, lines, combine)
        merged = model.merged
      } catch {
        // shape deleted by a collaborator (or paragraphs that are none): skipped everywhere alike
        return { res: {}, rec: null }
      }
    } else if (op.t === 'shapes') {
      const ops: ShapeOp[] = []
      for (const o of op.ops) {
        if (o.op !== 'insert' || !o.key) {
          ops.push(o as ShapeOp)
          continue
        }
        const { key, media: named, ...rest } = o
        // (the part the image is in: known here by its key, or named by the operation for a copy that joined since)
        const media = this.images.get(key) ?? (named && MEDIA_RE.test(named) ? named : undefined)
        ops.push({ ...rest, rid: media && pres.pkg.has(media) ? await slideImageRel(pres, path, media) : undefined } as ShapeOp)
      }
      left = (await shapeOps(pres, i, ops, made)).left
    } else if (target) await this.restore(target, op.which === 'prev' ? 'before' : 'after')
    // shared undo replaces the view's own shape history
    pres.undoStack = []
    pres.redoStack = []
    const rec = diffFrames(before, await this.capture(path), { id: ++this.seq, path, op: op.id })
    rec.epoch = this.epoch
    if (op.t === 'shapes' ? op.ops.every((o) => o.op === 'fit') : op.t === 'revert' && this.byOp.get(op.target)?.part) rec.part = true
    const noted = pres.deleted.get(path)
    if (noted && noted.size > had) rec.noted = [...noted].slice(had)
    if (made.length) rec.made = made
    this.add(rec)
    const res = await this.model(path)
    if (merged && res.model) res.model.merged = merged
    if (left && res.model) res.model.left = left
    return { res, rec: rec.id, ...(carried ? { carried } : {}) }
  }

  /** exactly undoes an applied operation (rebase) */
  async revert(id: number): Promise<PptxCollabResult> {
    const r = this.recs.get(id)
    if (!r) return {}
    this.forget(r)
    for (const k of r.noted ?? []) this.pres.deleted.get(r.path)?.delete(k)
    await this.restore(r, 'before')
    // applied again, it copies to the same names, as on a copy that never rolled it back
    if (r.made) await this.pres.pkg.dropOrphaned(() => this.pres.pkg.removeRels(r.path, r.made!))
    return this.model(r.path)
  }
}

// ---------------------------------------------------------------- digest

/** two independent 32-bit hashes of a stream of text: CRC-32 and a multiplicative one (FNV-1a with a different prime) */
class Fingerprint {
  private crc = 0
  private fnv = 0x811c9dc5
  put(bytes: Uint8Array) {
    this.crc = crc32(bytes, this.crc)
    let h = this.fnv
    for (let i = 0; i < bytes.length; i++) h = Math.imul(h ^ bytes[i], 0x01000193)
    this.fnv = h >>> 0
  }
  /** a labelled field: its length goes first, so `ab` + `c` is not `a` + `bc` */
  field(tag: string, text: string) {
    this.put(new TextEncoder().encode(`${tag}:${text.length}:${text}\n`))
  }
  get hex(): string {
    return this.crc.toString(16).padStart(8, '0') + this.fnv.toString(16).padStart(8, '0')
  }
}

/** an attribute that names a relationship (`r:embed`, `r:id`, `r:link`…) */
const REL_ATTR = /(\s[\w-]+:(?:embed|link|id|pict|dm|lo|qs|cs))="([^"]*)"/g

/**
 * A fingerprint (16 hex digits) of the presentation as a replica holds it: the same on every replica and in a
 * headless `compact` that reached the same state, whatever order they got there in. For a divergence detector: replicas
 * compare digests where they should be equal.
 *
 * Covers the slide list (order, paths, hidden), each slide's XML, its notes, and the comments. What is legitimately
 * different between replicas is left out or normalized: relationship ids (an image added on each replica gets the next
 * free one there) are replaced by what they point to (a part: the CRC of its bytes; an external link: its address),
 * the comments' extension of a slide (written when the file is saved), threads on slides that are gone or on none and
 * replies whose thread is gone (never written, never shown), the people a comment mentions (found again in its text).
 */
export async function pptxDigest(pres: PptxPresentation): Promise<string> {
  const fp = new Fingerprint()
  const pkg = pres.pkg
  const bytes = async (path: string) => (pkg.has(path) ? new Uint8Array(await new Response(await pkg.stream(path)).arrayBuffer()) : null)
  fp.field('slides', JSON.stringify(pres.meta.slides.map((s) => [s.path, s.hidden])))
  for (const s of pres.meta.slides) {
    const rels = await pkg.rels(s.path)
    const what = new Map<string, string>()
    const idle = await idleLinks(pkg, s.path)
    for (const r of rels.values()) {
      if (isCommentRel(r.type) || idle.has(r.id)) continue
      let to = r.target
      if (!r.external) {
        const b = await bytes(r.target)
        to = b ? `${b.length}.${crc32(b)}` : 'missing'
      }
      what.set(r.id, `${r.type.slice(r.type.lastIndexOf('/') + 1)}=${r.external ? 'ext:' : ''}${to}`)
    }
    const xml = unlinkedSlide(await pkg.text(s.path)).replace(REL_ATTR, (m, a, v) => (what.has(v) ? `${a}="@${what.get(v)}"` : m))
    fp.field(`slide ${s.path}`, xml)
    fp.field('rels', [...what.values()].sort().join('|'))
    const notes = relOfType(rels, 'notesSlide')
    if (notes && pkg.has(notes.target)) fp.field('notes', await pkg.text(notes.target))
  }
  const slides = new Set(pres.meta.slides.map((s) => s.path))
  const all = pres.comments.list()
  const roots = new Set(all.filter((c) => !c.parent && !!c.at && 'slide' in c.at && slides.has(c.at.slide)).map((c) => c.id))
  // (the people a comment mentions are not in the file: they are found again in its text, among the authors)
  const shown = all
    .filter((c) => (c.parent ? roots.has(c.parent) : !!c.at && 'slide' in c.at && slides.has(c.at.slide)))
    .sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
  fp.field('comments', JSON.stringify(shown.map((c) => [c.id, c.parent ?? null, c.author.name, c.author.id ?? null, c.author.initials ?? null, c.time, c.text, c.done ?? false, c.at ?? null])))
  return fp.hex
}
