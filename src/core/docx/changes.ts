/**
 * The tracked changes of WordprocessingML accepted or rejected in the XML itself: what the editor's model does not hold.
 * The model has the changes of the text, the paragraph marks, the rows and the cells one can edit (see `resolveRuns`,
 * `resolveMarks`, `resolveTable`): `shallow` leaves those alone, and takes what is inside them that the model does not
 * have: changes of format, text boxes, equations, ruby, changes with nothing to see in them. `deep` takes everything: headers,
 * notes, comments, a table in a cell, a paragraph inside a field over several.
 */
import { clone, el, getAttr, isNode, kidOf, kidsOf, local, prefixOf, removeKids, setAttr, setOrdered, walkOoxml, type RChild, type RNode } from '../raw'
import { DOCX_UNDERSTOOD } from '../xml'
import { moveKey } from './moves'

/** whether there can be a change in a part, or a body item, at all */
export const MAY_CHANGE = /<(?:[\w.-]+:)?(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|numberingChange|(?:r|p|sect|tbl|tblPrEx|tr|tc)Pr(?:Ex)?Change|tblGridChange|(?:moveFrom|moveTo|customXml\w+)Range(?:Start|End))[\s/>]/

export const RUNS = new Set(['ins', 'del', 'moveFrom', 'moveTo'])
/** what a change of format is of → what of it stays as it is now, where the format before is put back */
const FORMATS: Record<string, ((l: string) => boolean) | undefined> = {
  rPr: (l) => RUNS.has(l),
  pPr: (l) => l === 'rPr' || l === 'sectPr',
  sectPr: (l) => l === 'headerReference' || l === 'footerReference',
  tblPr: () => false,
  tblPrEx: () => false,
  // (what cells a row has, and how they are merged, is no format)
  trPr: (l) => l === 'ins' || l === 'del' || /^(grid|w)(Before|After)$/.test(l),
  tcPr: (l) => /^(gridSpan|[hv]Merge|cell(Ins|Del|Merge))$/.test(l),
}
/** those that stand after the others in their element */
const LAST = new Set(['rPr', 'sectPr', 'ins', 'del'])
export const TCPR_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark', 'headers', 'cellIns', 'cellDel', 'cellMerge', 'tcPrChange']
/** the ends of moved text, and of changes of custom XML: they say nothing once the change is decided */
const MOVE_RANGE = /^(moveFrom|moveTo|customXml(Ins|Del|MoveFrom|MoveTo))Range(Start|End)$/
/** marks between runs that are of no change: they stay where text they stand in goes */
export const POINTS = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'permStart', 'permEnd'])
/** what shows nothing: a run of these alone leaves a paragraph empty */
const UNSEEN = new Set(['rPr', 'fldChar', 'instrText', 'delInstrText', 'lastRenderedPageBreak'])
/** what a run may hold for the model to have nothing of it */
const SILENT = new Set(['rPr', 'lastRenderedPageBreak', 'commentReference', 'annotationRef', 'footnoteRef', 'endnoteRef', 'separator', 'continuationSeparator', 'contentPart'])
/** what the model has something of, whatever is in it */
const HELD = new Set(['p', 'tbl', 'tr', 'tc', 'fldSimple', 'oMath', 'oMathPara', 'AlternateContent'])
/** what is around blocks, or around runs, and shows nothing of its own */
const WRAPS = new Set(['sdt', 'sdtContent', 'customXml', 'smartTag'])
const HOLDERS = new Set([...WRAPS, 'r', 'hyperlink', 'fldSimple', 'ins', 'del', 'moveFrom', 'moveTo'])

/**
 * An element that stands in the place of paragraphs taken out of a body item: the paragraphs of the file are told by
 * their number in it, those after it must keep theirs. It holds one empty paragraph for each. The converter knows no such
 * element, and a save leaves it out (`withoutGone`).
 */
const GONE = 'oeGone'
/** `xml` as it is saved; a table with no row left is one of those and nothing else */
export const withoutGone = (xml: string): string =>
  xml.includes(`<${GONE}>`) ? xml.replace(/<((?:[\w.-]+:)?tbl)><oeGone>[^]*?<\/oeGone><\/\1>/g, '').replace(/<oeGone>[^]*?<\/oeGone>/g, '') : xml

const parasIn = (n: RNode): number => {
  let k = local(n.q) === 'p' ? 1 : 0
  walkOoxml(n, (c) => void (local(c.q) === 'p' && k++), DOCX_UNDERSTOOD)
  return k
}
const isPara = (n: RNode | undefined): n is RNode => !!n && local(n.q) === 'p'
/** whether `c`, in what holds paragraphs, is one or stands as one */
const isBlock = (c: RChild | undefined): c is RNode => isNode(c) && !POINTS.has(local(c.q)) && !MOVE_RANGE.test(local(c.q)) && c.q !== GONE && !/(?:Pr|sectPr)$/.test(c.q)
/** what a paragraph holds beside its properties */
const inPara = (p: RNode): RChild[] => p.c.filter((c) => !(isNode(c) && local(c.q) === 'pPr'))
/** whether anything of `n` shows on a page */
const shows = (n: RChild): boolean => {
  if (!isNode(n)) return false
  const l = local(n.q)
  if (POINTS.has(l) || UNSEEN.has(l) || /Pr$/.test(l)) return false
  return HOLDERS.has(l) ? n.c.some(shows) : l !== 't' || n.c.length > 0
}

/**
 * Whether only a part of what field `f` shows is a change: the editor has such a field as a whole, a page number apart
 * (`Inline.other`), and a change of all of it as its own.
 */
const partlyChanged = (f: RNode): boolean => {
  const inner = f.c.filter((c) => isNode(c) && local(c.q) !== 'proofErr') as RNode[]
  if (inner.length === 1 && RUNS.has(local(inner[0].q))) return false
  let drawn = false
  walkOoxml(f, (c) => void (drawn ||= local(c.q) === 'drawing' || local(c.q) === 'pict'), DOCX_UNDERSTOOD)
  return !drawn && !/^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.test(getAttr(f, 'instr', true) ?? '')
}

/** the rows of a table, or the cells of a row, in the content controls around some of them too, each with the list it is in */
function members(n: RNode, l: 'tr' | 'tc', out: { node: RNode; list: RNode }[] = []) {
  for (const c of kidsOf(n)) {
    if (local(c.q) === l) out.push({ node: c, list: n })
    else if (WRAPS.has(local(c.q))) members(c, l, out)
  }
  return out
}

const DELETED_NAME: Record<string, string> = { t: 'delText', instrText: 'delInstrText' }
const KEPT_NAME: Record<string, string> = { delText: 't', delInstrText: 'instrText' }
/** elements that hold no text of the runs around them: what is in a drawing has its own changes, and math its own text (m:t) */
export const APART = new Set(['rPr', 'pPr', 'sdtPr', 'sdtEndPr', 'drawing', 'pict', 'object', 'AlternateContent', 'oMath', 'oMathPara'])

/**
 * `n` with its text in the elements the file wants where it is written: `w:delText` and `w:delInstrText` in a deletion
 * (`deleted`, or one inside `n`), `w:t` and `w:instrText` outside. Which it is follows from where it is written now,
 * never from the element it is copied from. `n` itself when every element is as it must be.
 */
export function textFor(n: RNode, deleted: boolean): RNode {
  if (APART.has(local(n.q))) return n
  let changed = false
  const c = n.c.map((x): RChild => {
    if (!isNode(x)) return x
    const l = local(x.q)
    if (APART.has(l)) return x
    const name = (deleted ? DELETED_NAME : KEPT_NAME)[l]
    const out = name ? { ...x, q: prefixOf(x.q) + name } : textFor(x, deleted || l === 'del')
    changed ||= out !== x
    return out
  })
  return changed ? { ...n, c } : n
}

/** how a cell is merged down: a tracked merge says so itself, and is shown made (`was`: what it was before) */
export function vMergeOf(tcPr: RNode | undefined, was = false): 'restart' | 'continue' | undefined {
  const own = kidOf(tcPr, 'vMerge')
  if (own && !was) return getAttr(own, 'val', true) === 'restart' ? 'restart' : 'continue'
  const said = getAttr(kidOf(tcPr, 'cellMerge') ?? el(''), was ? 'vMergeOrig' : 'vMerge', true)
  return said === 'rest' ? 'restart' : said === 'cont' ? 'continue' : undefined
}

/** the tracked change of a paragraph's mark, of a row or of a cell */
const markIn = (pr: RNode | undefined) => kidsOf(pr).filter((c) => RUNS.has(local(c.q)) || local(c.q) === 'cellIns' || local(c.q) === 'cellDel')
const markPr = (p: RNode) => kidOf(kidOf(p, 'pPr'), 'rPr')
/** whether the mark of paragraph `p` is a tracked change */
export const holdsMark = (p: RNode) => markIn(markPr(p)).length > 0

/** what says the same of two changes that stand one after the other: one change to who reads them */
const sayer = (c: RNode) => `${local(c.q)}\n${getAttr(c, 'author', true) ?? ''}`

/**
 * How many tracked changes `n` holds, as they are told to the user: what one author did to neighbouring text is one, so
 * is a format given to runs side by side. A tracked move is one change however many places it has: `moves` names the
 * halves (see `moveGroups`), which are not counted here; the names met are put in `seen`. The look a paragraph got from
 * the one a deleted mark joins it to (`ParaDirty.was`) is one change with that mark.
 */
export function countChanges(n: RNode, moves?: Record<string, string>, seen?: Set<string>): number {
  let count = 0
  const by = (c: RNode | undefined) => c && `${getAttr(c, 'author', true) ?? ''}\n${getAttr(c, 'date', true) ?? ''}`
  /** whose the deletion of the paragraph mark before is */
  let joined: string | undefined
  const rec = (x: RNode) => {
    const l = local(x.q)
    if (l === 'p') {
      const look = by(kidOf(kidOf(x, 'pPr'), 'pPrChange'))
      if (look !== undefined && look === joined) count--
    }
    const props = l in FORMATS
    /** the change the element before was in, and the format change of the run before */
    let [last, format] = ['', '']
    for (const c of kidsOf(x)) {
      const k = local(c.q)
      // (the same drawing written a second time for older readers)
      if (k === 'Fallback' && kidOf(x, 'Choice')) continue
      if (POINTS.has(k) || MOVE_RANGE.test(k) || k === 'proofErr') continue
      if (/Change$/.test(k)) {
        if (l !== 'rPr') count++
        continue
      }
      const looks = kidOf(k === 'r' ? kidOf(c, 'rPr') : k === 'rPr' && l !== 'r' ? c : undefined, 'rPrChange')
      const said = looks ? sayer(looks) : ''
      if (looks && said !== format) count++
      format = said
      const change = RUNS.has(k) || k === 'cellIns' || k === 'cellDel' || k === 'cellMerge'
      const half = moves && (k === 'moveFrom' || k === 'moveTo') ? moves[moveKey(k === 'moveTo' ? 'ins' : 'del', getAttr(c, 'id', true))] : undefined
      if (half !== undefined) seen?.add(half)
      else if (change && (props || sayer(c) !== last)) count++
      last = change ? sayer(c) : ''
      rec(c)
    }
    if (l === 'p') joined = by(kidOf(markPr(x), 'del'))
  }
  rec(n)
  return count
}

export interface SettleOpts {
  /** the paragraphs of what is worked on are told by their number (see `GONE`) */
  places?: boolean
  /** of the paragraphs the editor shows: those it does not edit, whose text has to be settled here */
  readOnly?: (p: RNode) => boolean
  /** one of those of which nothing is left (it stays, empty: the editor takes it out) */
  emptied?: (p: RNode) => void
  /** a run with nothing to see in it that the model has all the same (see `ParaRecord.held`) */
  held?: (r: RNode) => boolean
}

export class ChangeSettler {
  /** something was changed since this was last set */
  changed = false

  constructor(
    private accept: boolean,
    private o: SettleOpts = {},
  ) {}

  private goes(change: RNode): boolean {
    const l = local(change.q)
    return this.accept ? l === 'del' || l === 'moveFrom' || l === 'cellDel' : l === 'ins' || l === 'moveTo' || l === 'cellIns'
  }

  /** all the changes in a part's content, or in what it holds */
  deep(n: RNode): void {
    this.walk(n, true)
  }

  /** the changes in `n`, a body item, that the editor's model does not have */
  shallow(n: RNode): void {
    this.walk(n, false)
  }

  /** the changes of format of the element `n` itself, a section's too */
  format(n: RNode): void {
    const l = local(n.q)
    if (l === 'numPr') {
      // (that a paragraph was made an item of a list)
      const ins = kidOf(n, 'ins')
      if (!ins && !kidOf(n, 'numberingChange')) return
      this.changed = true
      // (nothing is left of it then: see `walk`)
      if (ins && !this.accept) n.c = []
      else removeKids(n, (k) => k === 'ins' || k === 'numberingChange')
      return
    }
    if (l === 'tblGrid') {
      const change = kidOf(n, 'tblGridChange')
      if (!change) return
      this.changed = true
      const [now, was] = [kidsOf(n, 'gridCol'), kidsOf(kidOf(change, 'tblGrid'), 'gridCol')]
      // (the cells are as they are: only widths come back)
      n.c = !this.accept && now.length === was.length ? was.map(clone) : now
      return
    }
    if (l === 'tcPr' && kidOf(n, 'cellMerge')) {
      this.changed = true
      const vm = vMergeOf(n, !this.accept)
      const W = prefixOf(n.q)
      setOrdered(n, vm && el(`${W}vMerge`, vm === 'restart' ? { [`${W}val`]: vm } : {}), 'vMerge', TCPR_ORDER)
      removeKids(n, 'cellMerge')
    }
    const stays = FORMATS[l]
    const change = stays && kidOf(n, `${l}Change`)
    if (!change) return
    this.changed = true
    if (this.accept) {
      removeKids(n, `${l}Change`)
      return
    }
    const mine = kidsOf(n).filter((c) => stays(local(c.q)))
    const was = kidsOf(kidOf(change, l)).filter((c) => !stays(local(c.q)))
    n.c = [...mine.filter((c) => !LAST.has(local(c.q)) || l === 'rPr'), ...was.map(clone), ...mine.filter((c) => LAST.has(local(c.q)) && l !== 'rPr')]
    if (l === 'tcPr') for (const c of n.c.splice(0)) setOrdered(n, c as RNode, local((c as RNode).q), TCPR_ORDER)
    n.self = !n.c.length
  }

  /** what stays of `n` when it goes: the marks in it that are of something else, and its paragraphs' places */
  private left(n: RNode): RChild[] {
    this.changed = true
    const points: RNode[] = []
    walkOoxml(n, (c) => {
      if (POINTS.has(local(c.q))) points.push(c)
      return local(c.q) === 'txbxContent'
    }, DOCX_UNDERSTOOD)
    return [...points, ...this.placesOf(n)]
  }

  /** whether `n`, in a change, has nothing the model knows of: no text and no object, only marks and empty runs */
  private bare(n: RNode): boolean {
    return kidsOf(n).every((c) => (local(c.q) === 'r' ? kidsOf(c).every((x) => SILENT.has(local(x.q))) && !this.o.held?.(c) : !HELD.has(local(c.q)) && this.bare(c)))
  }

  /**
   * What stays of the change `n` when it goes and is `bare`: it is then a change of the marks in it. A bookmark or a
   * comment that is in it whole goes with it. One with an end outside stays: half of it would be left. `runs`: the runs
   * of the paragraph are told by their number, so one that goes leaves an empty one in its place, which is not saved.
   */
  private leftOfBare(n: RNode, runs: boolean): RChild[] {
    this.changed = true
    const said = (l: string, c: RNode) => `${l} ${getAttr(c, 'id', true)}`
    const inside = new Set<string>()
    const each = (visit: (c: RNode, l: string) => void) => walkOoxml(n, (c) => visit(c, local(c.q)), DOCX_UNDERSTOOD)
    const isMark = (l: string) => POINTS.has(l) || l === 'commentReference'
    each((c, l) => void (isMark(l) && inside.add(said(l, c))))
    const whole = (c: RNode, l: string) => (l.startsWith('comment') ? ['commentRangeStart', 'commentRangeEnd', 'commentReference'] : ['Start', 'End'].map((end) => l.replace(/Start$|End$/, end))).every((x) => inside.has(said(x, c)))
    const out: RChild[] = []
    each((c, l) => {
      if (POINTS.has(l) && !whole(c, l)) out.push(c)
      if (l !== 'r') return
      if (kidsOf(c, 'commentReference').some((x) => !whole(x, 'commentReference'))) out.push(c)
      else if (runs) out.push(el(GONE, {}, [el(c.q)]))
    })
    return out
  }

  private placesOf(n: RNode): RChild[] {
    const k = this.o.places ? parasIn(n) : 0
    const W = prefixOf(n.q)
    return k ? [el(GONE, {}, Array.from({ length: k }, () => el(`${W}p`)))] : []
  }

  /** `cell`: in a cell of a table the editor shows */
  private walk(n: RNode, deep: boolean, cell = false): void {
    this.format(n)
    const l = local(n.q)
    cell ||= l === 'tc'
    // (their w:ins and w:del say what the element is of, they hold nothing: see `marks`, `table`)
    if (l === 'rPr' || l === 'trPr' || l === 'tcPr' || l === 'numPr') return
    const out: RChild[] = []
    let moved = false
    for (const c of n.c) {
      if (!isNode(c)) {
        out.push(c)
        continue
      }
      const k = local(c.q)
      // (those of a move stay where the editor decides its halves: a save takes out what is left empty, see `fixMoves`)
      if (MOVE_RANGE.test(k) && (deep || !/^move(From|To)Range/.test(k))) {
        moved = this.changed = true
        continue
      }
      const bare = RUNS.has(k) && this.bare(c)
      if (RUNS.has(k) && (deep || bare)) {
        moved = this.changed = true
        if (this.goes(c)) out.push(...(bare ? this.leftOfBare(c, !deep) : this.left(c)))
        else {
          this.walk(c, deep)
          out.push(...textFor(c, false).c)
        }
        continue
      }
      if (k === 'tbl' && (deep || cell)) {
        const table = this.table(c)
        moved ||= table !== c
        if (table) out.push(table)
        continue
      }
      // (text in a box is not edited, nor what an equation or a ruby holds, or a field that is one thing to the editor)
      const item = k === 'numPr' && !!kidOf(c, 'ins')
      this.walk(c, deep || k === 'txbxContent' || k === 'oMath' || k === 'oMathPara' || k === 'ruby' || (k === 'fldSimple' && partlyChanged(c)) || (k === 'p' && !!this.o.readOnly?.(c)), cell)
      if (item && !c.c.length) moved = true
      else out.push(c)
    }
    if (moved) n.c = out
    if (l && n.c.some((c) => isNode(c) && isPara(c))) deep ? this.marks(n) : this.shownMarks(n.c)
  }

  /**
   * The changes of the marks of the paragraphs in `blocks` that the editor shows and does not edit. As `marks`, but the
   * paragraph that goes stays, empty (`emptied`), and one that would join a paragraph the editor edits is left undecided.
   */
  shownMarks(blocks: RChild[]): void {
    let after: RNode | undefined
    for (let i = blocks.length - 1; i >= 0; i--) {
      const p = blocks[i]
      if (!isBlock(p)) continue
      if (!isPara(p) || !this.o.readOnly?.(p)) {
        after = p
        continue
      }
      const joins = isPara(after) && this.o.readOnly(after) && !holdsMark(after)
      // (nor does the last one of a cell go: see `marks`)
      if (!after || !markIn(markPr(p)).some((c) => this.goes(c))) this.decide(p)
      else {
        const kept = joins ? this.join(p, after!) : undefined
        const gone = kept ? (kept === p ? after! : p) : !inPara(p).length && !kidOf(kidOf(p, 'pPr'), 'sectPr') ? p : undefined
        if (kept) this.decide(kept)
        if (gone) {
          this.changed = true
          gone.a = ''
          gone.c = []
          this.o.emptied?.(gone)
          if (kept) after = kept
          continue
        }
      }
      after = p
    }
  }

  /**
   * The changes of the marks of the paragraphs in `n`. One that goes joins its paragraph to the next, which keeps its look:
   * that of the mark which stays. With no paragraph after it the mark stays, and loses the change: a cell, a note or a box
   * ends with one. (Before a table, one with nothing left in it goes, where that joins no two tables.)
   */
  private marks(n: RNode): void {
    const list = n.c
    let next: number | undefined
    for (let i = list.length - 1; i >= 0; i--) {
      const p = list[i]
      if (!isBlock(p)) continue
      const change = isPara(p) ? this.decide(p) : false
      const after = next === undefined ? undefined : (list[next] as RNode)
      if (change && isPara(after)) {
        const kept = this.join(p, after)
        if (kept) {
          const gone = kept === p ? next! : i
          const places = this.placesOf(kept === p ? after : p)
          list.splice(gone, 1, ...places)
          next = kept === p ? i : i + places.length
          continue
        }
      } else if (change && after && !inPara(p).length && !kidOf(kidOf(p, 'pPr'), 'sectPr')) {
        const before = list.slice(0, i).filter(isBlock).pop()
        if (!(before && local(before.q) === 'tbl' && local(after.q) === 'tbl')) {
          const places = this.placesOf(p)
          list.splice(i, 1, ...places)
          next = i + places.length
          continue
        }
      }
      next = i
    }
  }

  /** takes the change of the mark of paragraph `p` out of it: whether the mark goes */
  decide(p: RNode): boolean {
    const rPr = markPr(p)
    const changes = markIn(rPr)
    if (!changes.length) return false
    this.changed = true
    removeKids(rPr!, (l) => RUNS.has(l))
    if (!rPr!.c.length) removeKids(kidOf(p, 'pPr')!, 'rPr')
    return changes.some((c) => this.goes(c))
  }

  /**
   * `a` and `b`, one after the other, as one paragraph that looks as `b` does: the one of the two that is it now;
   * undefined: they stay two
   */
  join(a: RNode, b: RNode): RNode | undefined {
    const sect = (p: RNode) => kidOf(kidOf(p, 'pPr'), 'sectPr')
    // (a section ends in one: its break stays with it)
    if (sect(a)) return undefined
    const holds = (p: RNode) => !!this.o.places && inPara(p).some((c) => isNode(c) && parasIn(c) > 0)
    // (a box in one that moves would change its number: what is in the other moves then, and the look with it)
    const [from, to] = holds(a) ? [b, a] : [a, b]
    if (holds(from) || (to === a && sect(b))) return undefined
    const what = inPara(from)
    from.c = from.c.filter((c) => !what.includes(c))
    if (to === b) to.c.splice(to.c.findIndex((c) => isNode(c) && local(c.q) === 'pPr') + 1, 0, ...what)
    else {
      const look = kidOf(b, 'pPr')
      to.c = [...(look ? [clone(look)] : []), ...inPara(a), ...what]
    }
    to.self = false
    return to
  }

  /** a table that is not edited, with its rows and cells: as it is now, or nothing when none of its rows is left */
  private table(t: RNode): RNode | undefined {
    for (const c of kidsOf(t)) if (/^tbl(Pr|Grid)$/.test(local(c.q))) this.format(c)
    const rows = members(t, 'tr')
    const gone = new Set<RNode>()
    const cellsOf = rows.map(({ node }) => {
      // (where each cell stands in the grid, before any goes)
      let g = Number(getAttr(kidOf(kidOf(node, 'trPr'), 'gridBefore') ?? node, 'val', true)) || 0
      return members(node, 'tc').map((c) => {
        const pr = kidOf(c.node, 'tcPr')
        if (pr) this.format(pr)
        const at = { ...c, g, vm: kidOf(pr, 'vMerge') }
        g += Math.max(1, Number(getAttr(kidOf(pr, 'gridSpan') ?? pr ?? c.node, 'val', true)) || 1)
        return at
      })
    })
    rows.forEach(({ node }, ri) => {
      const [trPr, ex] = [kidOf(node, 'trPr'), kidOf(node, 'tblPrEx')]
      if (ex) this.format(ex)
      if (trPr) this.format(trPr)
      const change = markIn(trPr)
      if (change.length) {
        this.changed = true
        removeKids(trPr!, (l) => l === 'ins' || l === 'del')
      }
      if (change.some((c) => this.goes(c))) return void gone.add(node)
      let left = cellsOf[ri].length
      for (const { node: tc, list } of cellsOf[ri]) {
        const pr = kidOf(tc, 'tcPr')
        const own = markIn(pr)
        if (own.length) {
          this.changed = true
          removeKids(pr!, (l) => l === 'cellIns' || l === 'cellDel')
        }
        if (own.some((c) => this.goes(c))) {
          list.c.splice(list.c.indexOf(tc), 1, ...this.placesOf(tc))
          if (!--left) gone.add(node)
          continue
        }
        this.walk(tc, true)
      }
    })
    // a merged cell that began in a row that goes begins in the next one it covers
    rows.forEach(({ node }, ri) => {
      if (!gone.has(node)) return
      for (const { g, vm } of cellsOf[ri]) {
        if (!vm || getAttr(vm, 'val', true) !== 'restart') continue
        for (let r = ri + 1; r < rows.length; r++) {
          const down = cellsOf[r].find((c) => c.g === g)?.vm
          if (!down || getAttr(down, 'val', true) === 'restart') break
          if (gone.has(rows[r].node)) continue
          setAttr(down, `${prefixOf(down.q)}val`, 'restart')
          break
        }
      }
    })
    if (gone.size) {
      this.changed = true
      if (gone.size === rows.length) {
        const places = this.placesOf(t)
        return places.length ? { q: t.q, a: '', c: places, self: false } : undefined
      }
      for (const { node, list } of rows) if (gone.has(node)) list.c.splice(list.c.indexOf(node), 1, ...this.placesOf(node))
    }
    return t
  }
}
