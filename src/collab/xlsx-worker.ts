/**
 * Worker side of XLSX collaboration: runs operations on the XlsxEditor without its undo
 * history, keeping one exact record per applied operation (for rebasing and shared undo).
 */
import { standingCells, type Change, type HeaderRename, type XfSpec, type XlsxEditor, type XRec } from '../core/xlsx/editor'
import type { MarkOwner } from '../core/xlsx/marks'
import type { BookOp, CellInput, ClipCell, FmtBlock, Range, SheetOp, SheetProgress, SkipRows, XlsxEditResult } from '../core/xlsx/types'
import { MAX_TEXT_ROWS } from '../core/xlsx/limits'
import { isRuns } from '../core/xlsx/filtered'
import { canonCols, rowKey } from '../core/xlsx/layout'
import { withFunctionPrefixes } from '../core/xlsx/formula'
import { expandShared } from '../core/xlsx/structure'
import { MAX_COL, T_EMPTY, T_SST, T_STR, type XlsxWorkbook } from '../core/xlsx/workbook'
import { crc32 } from '../core/zipwrite'
import { checkedComment } from '../core/comments'
import { changeOf, footprints, isStructural, MAX_RECS, overlap, readOptions, setOptions, STRUCTURAL, writesCells, type Did, type Move, type Peer, type XOp } from './xlsx-ops'
import { followAll, lives, readableRecord, type SheetChange, type Why } from './xlsx-record'
import type { ApplyKind } from './session'

interface Rec {
  ch?: Change
  /** the sheets' parts as `ch` numbers them */
  paths: readonly string[]
  /** how many of the structural changes (`changes`) the record has followed, and how many structural operations there were */
  since: number
  epoch: number
  /** the record as content, once a structural change was made after it (null: nothing of it can be taken back) */
  x?: XRec | null
  /** it could not be followed: its step is taken back whole or not at all (see `whole`) */
  stuck?: boolean
  /** style table sizes before the op, when the op derived new styles (dropped again when it is undone) */
  styles?: Record<string, number>
  /**
   * The save marks the op set, while it may still be taken back (a local op the hub has not sequenced): they go with
   * it, and a replica that took it back saves what one that never had it saves (see `MarkTracker`).
   */
  marks?: MarkOwner
  op: string
  /** who made the op (the site its id names) */
  site: string
}

/** the site of an op id (`site.counter.nonce`, see `CollabSession.nextId`; any other id is a site of its own) */
const siteOf = (id: string) => {
  const i = id.indexOf('.')
  return i > 0 ? id.slice(0, i) : id
}

/** what `apply` hands back besides the result: what the op carries as content, for the main thread to put in the op it shares */
export interface Carried {
  /** the format a paint-format op points at, as content (a style index is this workbook's alone) */
  style?: XfSpec
  /** the block of a paint format with its formats as content */
  block?: FmtBlock
  /** the formats of the cells a paste writes, as content, by their index in the op's cells (see `SheetOp` paste) */
  styles?: Record<number, XfSpec>
  /** the range a filter was put on, cut to the cells the sheet had here (null: taken off; see `SheetOp` filter `exact`) */
  filter?: Range | null
  /** the cells of a set op with what each was read as here (see `CellInput.read`) */
  cells?: CellInput[]
  /** what the operation a revert takes back had changed, as content (see `XOp` revert) */
  rec?: XRec
  /** the columns of tables the operation renamed (see `XOp`) */
  renamed?: HeaderRename[]
  /** the rows an edit of a selection leaves as they are (see `SkipRows`), whether or not it changed anything here */
  skip?: SkipRows
  /** the tables a cut's clear takes whole where it was made (see `SheetOp` clear) */
  keeps?: string[]
  /** what a change of rows, columns or sheets found (see `Did`) */
  did?: Did
  /** the growth of a table that a cell edit made here asks for, to be applied and shared after it */
  grows?: SheetOp
  /** it was over cells a formula fills (see `XlsxCollabWorker.results`) */
  results?: boolean
}

export class XlsxCollabWorker {
  private recs = new Map<number, Rec>()
  /** site → its records, in the order its ops were applied */
  private bySite = new Map<string, number[]>()
  /** op id → record of its latest application */
  private byOp = new Map<string, number>()
  private seq = 0
  /** the changes of rows, columns and sheets made, in order: what a record made before one follows, when it is asked for */
  private changes: SheetChange[] = []
  /** how many structural operations were applied (also those that move nothing: a sheet added) */
  private epoch = 0
  private paths?: readonly string[]
  /** the operations of this copy that said they took the cells past the number formats Excel reads */
  private toldFormats = new Set<string>()
  /** of the operations that take back one step of cells cut and pasted: what the first of them found, for the others */
  private stands = new Map<string, boolean>()

  constructor(
    private ed: XlsxEditor,
    private wb: XlsxWorkbook,
    private emit: (p: SheetProgress) => void,
  ) {
    // every copy of a room must reach the same values, however often each computed them (see `Calc.shared`)
    wb.calc.shared = true
  }

  private index(path: string): number {
    const i = this.wb.sheets.findIndex((s) => s.path === path)
    if (i < 0) throw new SkipOp()
    return i
  }

  private async sheet(path: string): Promise<number> {
    const i = this.index(path)
    await this.wb.loadSheet(i, this.emit)
    return i
  }

  /**
   * Whether one of `ops` writes among the cells that a formula fills (an array formula over a range, or a dynamic one).
   * What it leaves of them there, or fills from them, is what they show at that moment, a constant from then on: any
   * edit of the workbook made before it, and not after it, may give another one. So neither goes past the other (see
   * `XlsxCollab.conflicts`).
   */
  async results(ops: XOp[]): Promise<boolean> {
    for (const op of ops) {
      if (!writesCells(op)) continue
      for (const { sheet, range } of footprints(op)) {
        const at = this.wb.sheets.findIndex((s) => s.path === sheet)
        if (at < 0) continue
        await this.sheet(sheet)
        const d = this.wb.sheetsData.get(at)
        for (const [key, g] of d?.arrays ?? []) if ((g.r1 > g.r0 || g.c1 > g.c0) && d!.formulas.has(key) && overlap(g, range)) return true
      }
    }
    return false
  }

  /** refuses, before it goes to the room, an operation that is applied only once the hub has ordered it */
  async vet(op: XOp): Promise<void> {
    if (op.t === 'sheet') await this.ed.vet(await this.sheet(op.sheet), [op.op])
    // (where the sheet is gone by now, applying it finds that out)
    else if (op.t === 'book' && op.op.op === 'duplicate') {
      const path = op.op.path
      const at = this.wb.sheets.findIndex((s) => s.path === path)
      if (at >= 0) await this.ed.vetCopy(at)
    }
  }

  /** whether the rows / columns `op` deletes hold something put in them (see `XlsxEditor.holds`) */
  async holds(op: XOp): Promise<boolean> {
    if (op.t !== 'sheet' || (op.op.op !== 'deleteRows' && op.op.op !== 'deleteCols')) return false
    const sheet = this.wb.sheets.some((s) => s.path === op.sheet) ? await this.sheet(op.sheet) : -1
    return sheet >= 0 && this.ed.holds(sheet, op.op.op === 'deleteRows' ? 'row' : 'col', op.op.at, op.op.n)
  }

  private forget(id: number, r: Rec) {
    // (no longer to be taken back: what it marked stays)
    if (r.marks) this.ed.markKeep(r.marks)
    r.marks = undefined
    this.recs.delete(id)
    if (this.byOp.get(r.op) === id) this.byOp.delete(r.op)
    const list = this.bySite.get(r.site)
    const at = list ? list.lastIndexOf(id) : -1
    if (list && at >= 0) list.splice(at, 1)
  }

  /**
   * `kind`: a local op (or one replayed) may be taken back, a remote one never is (see `ApplyKind`). `before`: it was
   * made before revision `WHOLE_REV`
   */
  async apply(op: XOp, kind: ApplyKind = 'local', before = false): Promise<{ res: XlsxEditResult | null; rec: number | null; carried?: Carried }> {
    // a pasted text that would reach what is below a filtered list: refused where it is made, before anything changes and
    // in the one call that makes it, so that what is sent after it comes after it
    if (kind === 'local' && op.t === 'set' && op.around) {
      const no = await this.ed.refused(await this.sheet(op.sheet), op.cells, { around: true })
      if (no) throw new Error(no.message)
    }
    const styles = await this.ed.styleMark()
    // (before the op is marked: resolving reads, it marks nothing)
    // (read once, on the machine it was typed on: the others and a replay take what it says)
    const inputs = op.t === 'set' && kind === 'local' && op.cells.some((c) => c.read === undefined) ? await this.ed.readInputs(await this.sheet(op.sheet), op.cells, readOptions(op)) : undefined
    // (before the edit: a table grows into cells that are empty by now)
    const grows =
      kind !== 'local' ? undefined
        : op.t === 'set' && op.grow ? await this.ed.growthOfInputs(await this.sheet(op.sheet), inputs ?? op.cells)
          : op.t === 'sheet' && op.op.op === 'paste' && op.op.grow ? await this.ed.growthOfPaste(await this.sheet(op.sheet), op.op)
            : undefined
    // (asked of an op that may still be taken back only: one from the room is asked about before it is applied)
    const results = kind !== 'remote' && !isStructural(op) && (await this.results([op]))
    const marks: MarkOwner | null = kind === 'remote' ? null : { touched: [] }
    await this.ed.markFor(marks)
    this.ed.asBefore = before
    try {
      const out = await this.applyMarked(op, styles, marks, kind, inputs)
      return grows || results ? { ...out, carried: { ...out.carried, ...(grows ? { grows } : {}), ...(results ? { results } : {}) } } : out
    } finally {
      this.ed.asBefore = false
      this.ed.markEnd()
    }
  }

  /** the rows `op` leaves as they are by this copy's filter (undefined: it is no edit that leaves any out) */
  private async skipOf(op: XOp): Promise<SkipRows | undefined> {
    const rows = (r0: number, r1: number): SheetOp => ({ op: 'clear', range: { r0, c0: 0, r1, c1: 0 } })
    const of = op.t === 'fmt' ? (isRuns(op.patch.skip, MAX_TEXT_ROWS) ? undefined : rows(Math.max(0, op.range.r0 - 1), op.range.r1 + 1)) : op.t === 'replace' ? (isRuns(op.skip, MAX_TEXT_ROWS) ? undefined : rows(0, Infinity)) : op.t === 'sheet' ? op.op : undefined
    // (an edit of a sheet that is gone does nothing: see `run`)
    const sheet = of && 'sheet' in op ? this.wb.sheets.findIndex((s) => s.path === op.sheet) : -1
    return of && sheet >= 0 ? this.ed.skipOf(sheet, of) : undefined
  }

  /** a block of formats with each of them as content */
  private async blockContent(block: FmtBlock): Promise<FmtBlock> {
    const styles: Record<number, XfSpec> = {}
    for (const st of [...block.xfs.flat(), ...(block.cols ?? []), ...(block.rows ?? [])]) styles[st] ??= await this.ed.xfSpec(st)
    return { ...block, styles }
  }

  private async applyMarked(op: XOp, styles: Record<string, number>, marks: MarkOwner | null, kind: ApplyKind, inputs?: CellInput[]): Promise<{ res: XlsxEditResult | null; rec: number | null; carried?: Carried }> {
    // an op without a record is never taken back: what it marked stays
    const keep = () => marks && this.ed.markKeep(marks)
    // (a style index means this workbook's table: what goes to the others is the format as content)
    let carried: Carried | undefined =
      op.t === 'fmt' && op.patch.xf !== undefined && !op.patch.style
        ? { style: await this.ed.xfSpec(op.patch.xf) }
        : op.t === 'fmt' && op.patch.block && !op.patch.block.styles
          ? { block: await this.blockContent(op.patch.block) }
        : op.t === 'sheet' && op.op.op === 'paste' && !op.op.styles
          ? { styles: await this.pasteStyles(op.op.cells) }
          : inputs
            ? { cells: inputs }
            : undefined
    // Applied here as the others apply it: with its formats as content, adopted into this table (the local copy too,
    // and a replay: one path everywhere, so a format the table holds twice is the same entry on every replica)
    // an edit of a selection says the rows the filter hides here, before it is applied: one that then finds nothing to
    // do here must find nothing in those rows elsewhere either
    const skip = kind === 'local' ? await this.skipOf(op) : undefined
    if (skip) carried = { ...carried, skip }
    // and a cut the tables it takes whole, as they lie here
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'clear' && op.op.cut && !op.op.keeps) carried = { ...carried, keeps: this.ed.wholeIn(this.wb.sheets.findIndex((s) => s.path === op.sheet), op.op.cut) }
    // an operation taken back: what it changed, from this copy's record of it, when the operation does not say it
    if (op.t === 'revert' && op.rec === undefined) {
      const r = this.own(op.target)
      const rec = !r ? undefined : op.follows ? await this.record(r) : r.epoch === this.epoch && r.ch ? await this.ed.portable(r.ch) : undefined
      if (rec) carried = { rec }
    }
    let run: XOp =
      carried?.style && op.t === 'fmt'
        ? { ...op, patch: { ...op.patch, style: carried.style } }
        : carried?.block && op.t === 'fmt'
          ? { ...op, patch: { ...op.patch, block: carried.block } }
        : carried?.styles && op.t === 'sheet' && op.op.op === 'paste'
          ? { ...op, op: { ...op.op, styles: carried.styles } }
          : carried?.cells && op.t === 'set'
            ? { ...op, cells: carried.cells }
            : carried?.rec && op.t === 'revert'
              ? { ...op, rec: carried.rec }
              : op
    if (skip) run = leaving(run, skip)
    if (carried?.keeps && run.t === 'sheet' && run.op.op === 'clear') run = { ...run, op: { ...run.op, keeps: carried.keeps } }
    // What the editor recorded before is not this operation's (edits made before the room was joined; an operation
    // that changes nothing records nothing): reverting it would undo those instead.
    this.ed.takeRecord()
    // (what a change of rows, columns or sheets finds: gone once it is made)
    const found = isStructural(op) ? this.found(op) : undefined
    let res: XlsxEditResult | null
    /** (a sheet read by pages until now: a view treats it as any other from here on, and reads its rows again) */
    const nowWhole = (): number[] => {
      const whole = this.ed.tookWhole()
      for (const sheet of whole?.sheets ?? []) this.emit({ ...this.ed.layout(sheet), recalc: true })
      return whole?.recalc ?? []
    }
    // An edit that cuts through an array, a table or a pivot table is refused where it is made, before it is shared.
    // What is replayed or comes from the room was let through there and is applied alike by every copy; so are rows and
    // columns inserted or deleted, which are asked about before they are sent (`vet`) and applied here when the hub has
    // ordered them, after what others did meanwhile. The parts of a file imported (`ordered`) wait for the hub too.
    this.ed.unchecked = kind !== 'local' || isStructural(op) || (op.t === 'set' && !!op.ordered)
    try {
      res = await this.run(run)
    } catch (e) {
      keep()
      nowWhole()
      this.ed.tellFormats(true)
      if (e instanceof SkipOp) return { res: null, rec: null }
      throw e
    } finally {
      this.ed.unchecked = false
    }
    const again = nowWhole()
    if (again.length && res) res.recalc = [...new Set([...(res.recalc ?? []), ...again])]
    // a filter goes to the others with the range it was put on here: their sheets may reach further or less far now
    if (op.t === 'sheet' && op.op.op === 'filter' && !op.op.exact) {
      const f = this.wb.sheetsData.get(this.index(op.sheet))?.filter
      carried = { ...carried, filter: f ? { r0: f.r0, c0: f.c0, r1: f.r1, c1: f.c1 } : null }
    }
    this.ed.tellCircles(res)
    // (once for each operation of this copy: it is made again after those of the others that came before it)
    if (this.ed.tellFormats(kind === 'remote' || this.toldFormats.has(op.id))) this.toldFormats.add(op.id)
    const ch = this.ed.takeRecord()
    if (ch?.renamed) carried = { ...carried, renamed: ch.renamed }
    const after = await this.ed.styleMark()
    // only an op that grew the style table may shrink it back: styles derived later by others must stay
    const grew = Object.keys(after).some((k) => after[k] !== styles[k])
    // the sheet list, rows or columns: nothing takes that back here, and what was recorded before follows it
    if (op.t === 'book' || (op.t === 'sheet' && STRUCTURAL.has(op.op.op))) {
      keep()
      this.epoch++
      this.paths = undefined
      // (the name the sheet was given, as it came out)
      if (found?.to !== undefined && op.t === 'book' && op.op.op === 'rename') found.to = this.wb.sheets[this.index(op.op.path)].name
      // (where the sheet's rows end now, for what was recorded to follow them: not said of one that ends where Excel's do)
      const rows = found && op.t === 'sheet' ? this.wb.sheetsData.get(this.index(op.sheet))?.rowLimit : undefined
      if (rows === MAX_TEXT_ROWS) found!.rows = rows
      if (found && res?.keptRow) found.kept = true
      if (found && res?.grows) found.grows = res.grows
      if (found) carried = { ...carried, did: found }
      const change = changeOf({ ...op, did: found, renamed: ch?.renamed })
      if (change) this.changes.push(change)
      return { res, rec: null, carried }
    }
    // nothing changed: nothing to revert
    if (!ch && !grew) {
      keep()
      return { res, rec: null, carried }
    }
    const id = ++this.seq
    const site = siteOf(op.id)
    const paths = (this.paths ??= this.wb.sheets.map((s) => s.path))
    this.recs.set(id, { ch, paths, since: this.changes.length, epoch: this.epoch, styles: grew ? styles : undefined, marks: marks ?? undefined, op: op.id, site })
    this.byOp.set(op.id, id)
    let list = this.bySite.get(site)
    if (!list) this.bySite.set(site, (list = []))
    list.push(id)
    // (twice the window is kept: what is dropped is far past the last `MAX_RECS`, which `revert` of an op reads)
    if (list.length > MAX_RECS * 2) {
      const old = list[0]
      this.forget(old, this.recs.get(old)!)
    }
    return { res, rec: id, carried }
  }

  /** what a structural operation finds where it is about to be applied (see `Did`) */
  private found(op: XOp): Did | undefined {
    const path = op.t === 'sheet' ? op.sheet : op.t === 'book' && (op.op.op === 'rename' || op.op.op === 'delete') ? op.op.path : undefined
    const name = this.wb.sheets.find((s) => s.path === path)?.name
    if (name === undefined) return undefined
    if (op.t !== 'book') return { name }
    if (op.op.op === 'rename') return { name, to: op.op.name }
    return { name, order: this.wb.sheets.map((s) => s.name), tables: this.wb.tables.filter((t) => t.sheet === name).map((t) => t.name) }
  }

  private async run(op: XOp): Promise<XlsxEditResult | null> {
    const ed = this.ed
    switch (op.t) {
      case 'comment': {
        const c = op.c === null ? null : checkedComment(op.c)
        const key = (id: string) => this.wb.comments.key(id)
        if (op.c !== null && (!c || key(c.id) !== key(op.cid))) throw new Error('Invalid comment')
        const was = this.wb.comments.get(key(op.cid)) ?? null
        const res = ed.setComment(op.cid, c, op.kept)
        return res && { ...res, was }
      }
      case 'set': {
        const at = await this.sheet(op.sheet)
        // (rows inserted meanwhile can push a cell past the end of the sheet: dropped, as they drop what is there)
        const end = this.wb.sheetsData.get(at)?.rowLimit ?? Infinity
        const cells = op.cells.some((c) => c.r >= end) ? op.cells.filter((c) => c.r < end) : op.cells
        if (!cells.length && op.cells.length) throw new SkipOp()
        return ed.setCells(at, cells, setOptions(op))
      }
      case 'fmt':
        return ed.format(await this.sheet(op.sheet), op.range, op.patch)
      case 'sheet':
        return ed.sheetOp(await this.sheet(op.sheet), op.op)
      case 'replace':
        return ed.replace(await this.sheet(op.sheet), op.query, op.by, { ...op.opts, skip: op.skip }, op.at)
      case 'book': {
        const o = op.op
        let b: BookOp
        if (o.op === 'add') b = { op: 'add', name: o.name, after: o.after ? this.index(o.after) : undefined }
        else if (o.op === 'rename') b = { op: 'rename', index: this.index(o.path), name: o.name }
        else if (o.op === 'delete') b = { op: 'delete', index: this.index(o.path) }
        else if (o.op === 'duplicate') b = { op: 'duplicate', index: this.index(o.path) }
        else if (o.op === 'hide') b = { op: 'hide', index: this.index(o.path), hidden: o.hidden }
        else b = { op: 'move', from: this.index(o.path), to: Math.max(0, Math.min(o.to, this.wb.sheets.length - 1)) }
        try {
          return await ed.bookOp(b)
        } catch {
          // e.g. a concurrent rename to the same name: skipped everywhere alike
          throw new SkipOp()
        }
      }
      case 'revert': {
        // What the operation changed, as the operation that takes it back says it: one path for every copy, the one
        // that made it too (its formats are entries of this table, found or added alike everywhere).
        if (op.rec === null) throw new SkipOp()
        if (op.rec !== undefined) {
          if (!readableRecord(op.rec)) throw new SkipOp()
          await this.sheet(op.rec.sheet)
          if (!(await this.cutStands(op))) return { sheet: this.index(op.rec.sheet), range: op.rec.range, stale: true, left: true }
          const said = await ed.adopted(op.rec, op.which)
          if (!said) throw new SkipOp()
          const res = { ...(await ed.restoreRecord(said.ch, op.which)), undone: op.which === 'prev' }
          if (said.styles) res.styles = [...(res.styles ?? []), ...said.styles]
          return res
        }
        // (an operation from before that was sent: each copy's own record of it)
        const r = this.own(op.target)
        const ch = r && r.epoch === this.epoch ? r.ch : undefined
        if (!ch) throw new SkipOp()
        return { ...(await ed.restoreRecord(ch, op.which)), undone: op.which === 'prev' }
      }
    }
  }

  /**
   * Whether the step of cells cut and pasted that `op` is of can be taken back as things are now (see
   * `XlsxEditor.cutStands`): somebody may have typed, sorted or deleted since it was asked for. The first of its
   * operations to be applied tells, and the others, which come right after it, do as it did.
   */
  private async cutStands(op: Extract<XOp, { t: 'revert' }>): Promise<boolean> {
    const told = this.stands.get(op.id)
    if (told !== undefined) {
      this.stands.delete(op.id)
      return told
    }
    if (!Array.isArray(op.peers)) return true
    const of = (move: Move) => (op.move === move ? op.rec : op.peers!.find((p) => p?.move === move && readableRecord(p.rec))?.rec)
    const [cut, paste] = [of('cut'), of('paste')]
    if (!cut || !paste) return true
    for (const r of [cut, paste]) if (this.wb.sheets.some((s) => s.path === r.sheet)) await this.sheet(r.sheet)
    // (and the tables it took can go back: somebody may have merged cells where they were since it was asked for)
    const stands = this.tablesFree([...(cut.tables ?? []), ...(paste.tables ?? [])], op.which) && (await this.ed.cutStands(cut, paste, op.which))
    for (const p of op.peers) if (typeof p?.op === 'string') this.stands.set(p.op, stands)
    return stands
  }

  /** whether the tables `moves` took are still where they were left, and the place each goes back to is free */
  private tablesFree(moves: NonNullable<XRec['tables']>, which: 'prev' | 'next'): boolean {
    const { tables, sheets, sheetsData } = this.wb
    for (const m of moves) {
      const [now, then] = which === 'prev' ? [{ path: m.to, at: m.is }, { path: m.from, at: m.was }] : [{ path: m.from, at: m.was }, { path: m.to, at: m.is }]
      const t = tables.find((t) => t.part === m.part)
      // (a table that went since is left out; one that is elsewhere is somebody's)
      if (!t || !now.at || !then.at) continue
      const on = sheets.findIndex((s) => s.path === then.path)
      // (moved on, or with columns somebody typed beside it: the part has a list of them)
      if (t.sheet !== sheets.find((s) => s.path === now.path)?.name || t.r0 !== now.at.r0 || t.c0 !== now.at.c0 || t.c1 - t.c0 !== then.at.c1 - then.at.c0 || on < 0) return false
      const g = then.at
      const over = (o: Range) => o.r0 <= g.r1 && o.r1 >= g.r0 && o.c0 <= g.c1 && o.c1 >= g.c0
      if (tables.some((o) => o.sheet === sheets[on]!.name && !moves.some((x) => x.part === o.part) && over(o))) return false
      const d = sheetsData.get(on)
      // (nor over the filter of the sheet: a table pasted there is refused)
      if (d && (d.merges.some(over) || (d.filter && over(d.filter)))) return false
    }
    return true
  }

  /**
   * This copy's record of what op `target` changed. Past the last `MAX_RECS` records of its site the op is out of
   * reach of a shared undo, whether this replica still holds its record or not: all replicas decide alike (see
   * `MAX_RECS`).
   */
  private own(target: string): Rec | undefined {
    const id = this.byOp.get(target)
    const r = id !== undefined ? this.recs.get(id) : undefined
    if (!r || (!r.ch && r.x === undefined)) return undefined
    const list = this.bySite.get(r.site)!
    return list.length - list.lastIndexOf(id!) > MAX_RECS ? undefined : r
  }

  /**
   * The record `r` as content, where the structural changes made since have put it (null: nothing of it is left to take
   * back). Followed only when asked for, from where it was followed to last. (A record a structural change was made
   * after is of an operation the hub sequenced: it is never rolled back, and only the content is kept.)
   */
  private async record(r: Rec): Promise<XRec | null> {
    if (r.x === undefined && r.since === this.changes.length) return (await this.ed.portable(r.ch!, r.paths)) ?? null
    let x = r.x !== undefined ? r.x : ((await this.ed.portable(r.ch!, r.paths)) ?? null)
    if (x && r.since < this.changes.length) {
      const why: Why = {}
      x = followAll(x, this.changes.slice(r.since), why)
      if (why.stuck) r.stuck = true
    }
    r.since = this.changes.length
    r.ch = undefined
    return (r.x = x)
  }

  /** what the operations `ops` changed, as a `revert` of each says it */
  records(ops: string[]): Promise<(XRec | null)[]> {
    return Promise.all(ops.map((op) => this.own(op)).map((r) => (r ? this.record(r) : null)))
  }

  /**
   * Whether the step the operations `ops` make can be taken back (`which` 'prev') or made again as a whole: none of
   * them stuck, nor out of reach; where it moved cells (`cut`, the operation that cleared them), not without that one;
   * the cells still
   * where it moved them and their place free (`cutStands`), and the tables it took still where it left them, their place
   * free. Null: it cannot, and nothing of it is to be
   * taken. Else what the others are to know of each when a change of rows or columns gets to the room first (`Peer`).
   */
  async whole(ops: string[], which: 'prev' | 'next', cut?: string, paste?: string): Promise<(Peer | null)[] | null> {
    // (`undefined`: no record of it here, so nothing is known against taking it)
    const recs: (XRec | null | undefined)[] = []
    for (const op of ops) {
      const r = this.own(op)
      recs.push(r && (await this.record(r)))
      if (r?.stuck) return null
    }
    if (cut !== undefined && recs[ops.indexOf(cut)] === null && recs.some((x) => x)) return null
    const [cleared, pasted] = [cut, paste].map((op) => (op === undefined ? undefined : recs[ops.indexOf(op)]))
    if (cleared && pasted !== undefined) {
      for (const r of [cleared, pasted]) if (r && this.wb.sheets.some((s) => s.path === r.sheet)) await this.sheet(r.sheet)
      // (nothing left of the paste: all it brought was deleted)
      if (!(await this.ed.cutStands(cleared, pasted ?? { ...cleared, cells: [] }, which))) return null
    }
    if (!this.tablesFree(recs.flatMap((x) => x?.tables ?? []), which)) return null
    return recs.map((x, i): Peer | null => {
      if (!x) return null
      const move: Move | undefined = cleared && pasted ? (ops[i] === cut ? 'cut' : ops[i] === paste ? 'paste' : undefined) : undefined
      // (of cells cut and pasted, the others are told what stands in them, to see whether the step still does: no formats)
      const cells = move ? standingCells(x.cells) : []
      return { rec: { sheet: x.sheet, range: x.range, cells, styles: {}, tables: x.tables, parts: x.parts, tails: x.tails, sort: x.sort, ...(move ? { columns: x.columns } : {}) }, ...(cut === ops[i] ? { need: true as const } : {}), ...(move ? { move } : {}) }
    })
  }

  /** of the operations `ops`, those a shared undo can take nothing of back any more: what they changed is gone */
  async lost(ops: string[]): Promise<string[]> {
    const out: string[] = []
    for (const op of ops) {
      const r = this.own(op)
      // (no record of it here: it waits to be applied again, after what the hub ordered before it; one that no
      // structural change came after is whole)
      if (!r || (r.x === undefined && r.since === this.changes.length)) continue
      // most often one cell tells, and the record is followed when it is taken back
      if (r.since < this.changes.length) {
        r.x = r.x !== undefined ? r.x : ((await this.ed.portable(r.ch!, r.paths)) ?? null)
        r.ch = undefined
        if (r.x && lives(r.x, this.changes.slice(r.since))) continue
      }
      if (!(await this.record(r))) out.push(op)
    }
    return out
  }

  /** the formats of pasted cells as content, by the index they have here */
  private async pasteStyles(cells: ClipCell[][]): Promise<Record<number, XfSpec>> {
    const out: Record<number, XfSpec> = {}
    for (const row of cells) for (const c of row) if (c && Number.isInteger(c[2]) && !(c[2] in out)) out[c[2]] = await this.ed.xfSpec(c[2])
    return out
  }

  /** the fingerprint of the workbook as it is (see `xlsxDigest`) */
  digest(): Promise<string> {
    return xlsxDigest(this.ed)
  }

  /**
   * Ops the hub sequenced (by record): they are never taken back, what they marked is the workbook's for good. Their
   * records stay, for a shared undo to name them.
   */
  sequenced(ids: number[]) {
    for (const id of ids) {
      const r = this.recs.get(id)
      if (r?.marks) this.ed.markKeep(r.marks)
      if (r) r.marks = undefined
      if (r?.ch) r.ch.circles = undefined
    }
  }

  /** exactly undoes an applied operation (rebase) */
  async revert(id: number): Promise<XlsxEditResult | null> {
    const r = this.recs.get(id)
    if (!r) return null
    const marks = r.marks
    r.marks = undefined
    this.forget(id, r)
    const res = await this.ed.recompute(this.ed.revertRecord(r.ch, marks))
    // (what a rebase takes back is no action of anyone's: nothing is to be said of it)
    this.wb.calc.forgetCircles()
    if (r.styles) await this.ed.styleTruncate(r.styles)
    return res
  }
}

class SkipOp extends Error {}

// ---------------------------------------------------------------- digest

/**
 * A 64-bit fingerprint of what two replicas must agree on: two independent 32-bit hashes (the CRC-32 of ZIP, and FNV-1a
 * with a final mix) of the same bytes, fed in chunks so that a large sheet is never built as one string.
 */
class Hasher {
  private buf = new Uint8Array(1 << 16)
  private n = 0
  private crc = 0
  private fnv = 0x811c9dc5
  private enc = new TextEncoder()
  private view = new DataView(new ArrayBuffer(8))

  private flush() {
    const chunk = this.buf.subarray(0, this.n)
    this.crc = crc32(chunk, this.crc)
    let h = this.fnv
    for (let i = 0; i < chunk.length; i++) h = Math.imul(h ^ chunk[i], 0x01000193)
    this.fnv = h
    this.n = 0
  }

  private byte(b: number) {
    if (this.n === this.buf.length) this.flush()
    this.buf[this.n++] = b
  }

  /** a marker that tells one kind of item from the next */
  tag(c: string) {
    this.byte(c.charCodeAt(0))
  }

  num(x: number) {
    this.view.setFloat64(0, x === 0 ? 0 : x)
    this.byte(0x23)
    for (let i = 0; i < 8; i++) this.byte(this.view.getUint8(i))
  }

  str(s: string) {
    this.byte(0x22)
    this.num(s.length)
    let at = 0
    while (at < s.length) {
      if (this.buf.length - this.n < 8) this.flush()
      const { read, written } = this.enc.encodeInto(at ? s.slice(at) : s, this.buf.subarray(this.n))
      this.n += written
      at += read
    }
  }

  /** any plain value, its object keys in order, so that two replicas that built an object in another order agree */
  json(x: unknown) {
    if (x === null || x === undefined) return this.tag('n')
    if (typeof x === 'number') return this.num(x)
    if (typeof x === 'string') return this.str(x)
    if (typeof x === 'boolean') return this.tag(x ? 't' : 'f')
    if (Array.isArray(x)) {
      this.tag('[')
      for (const v of x) this.json(v)
      return this.tag(']')
    }
    this.tag('{')
    for (const k of Object.keys(x as object).sort()) {
      const v = (x as Record<string, unknown>)[k]
      if (v === undefined) continue
      this.str(k)
      this.json(v)
    }
    this.tag('}')
  }

  hex(): string {
    this.flush()
    let h = this.fnv ^ (this.fnv >>> 15)
    h = Math.imul(h, 0x2c1b3c6d)
    h ^= h >>> 12
    h = Math.imul(h, 0x297a2d39)
    h ^= h >>> 15
    return (this.crc >>> 0).toString(16).padStart(8, '0') + (h >>> 0).toString(16).padStart(8, '0')
  }
}

/** the rectangles a rule covers, in one canonical form whichever way they were cut (a rule split in two pieces is the rule) */
function canonRanges(ranges: Range[]): [number, number, number, number][] {
  const rows = [...new Set(ranges.flatMap((g) => [g.r0, g.r1 + 1]))].sort((a, b) => a - b)
  const slabs: { r0: number; r1: number; cols: string; spans: [number, number][] }[] = []
  for (let i = 0; i + 1 < rows.length; i++) {
    const spans = ranges
      .filter((g) => g.r0 <= rows[i] && g.r1 >= rows[i + 1] - 1)
      .map((g): [number, number] => [g.c0, g.c1])
      .sort((a, b) => a[0] - b[0] || a[1] - b[1])
    const merged: [number, number][] = []
    for (const s of spans) {
      const last = merged[merged.length - 1]
      if (last && s[0] <= last[1] + 1) last[1] = Math.max(last[1], s[1])
      else merged.push([s[0], s[1]])
    }
    if (!merged.length) continue
    const cols = JSON.stringify(merged)
    const prev = slabs[slabs.length - 1]
    if (prev && prev.cols === cols && prev.r1 + 1 === rows[i]) prev.r1 = rows[i + 1] - 1
    else slabs.push({ r0: rows[i], r1: rows[i + 1] - 1, cols, spans: merged })
  }
  return slabs.flatMap((s) => s.spans.map((c): [number, number, number, number] => [s.r0, c[0], s.r1, c[1]]))
}

/**
 * A fingerprint of the workbook as the collaboration shares it: sheet names and order, the value of every cell, its
 * formula (a formula's value is computed here, a clock or a random number differs between replicas, so it is left
 * out) and its format as content (a style index means another format in another table), comments, merges, column
 * widths, row heights and hidden rows, panes, filters and data validations, and the order of dates in formulas. Not the view (selection, scroll, zoom, the
 * rows measured to fit) nor how the file spells it (merges and columns listed in another order or cut in other pieces,
 * shared strings). Two replicas that took the same operations in the same order give the same string, and so does a
 * headless `compact` of them; one cell that differs gives another. 16 hex digits (64 bits): to find a fork, not to
 * authenticate anything.
 */
export async function xlsxDigest(ed: XlsxEditor): Promise<string> {
  const wb = ed.workbook
  const h = new Hasher()
  await Promise.all(wb.sheets.map((s) => wb.loadSheet(s.index, () => {})))
  await wb.settled()
  // the formats as content, by index (cached: a sheet uses few)
  const styleKey = new Map<number, [number, number]>()
  const styleOf = (i: number): [number, number] => {
    let k = styleKey.get(i)
    if (!k) {
      const x = wb.styles.xfs[i]
      const g = new Hasher()
      g.json(x ? { numFmt: x.numFmt, fontPt: x.fontPt, css: x.css, hAlign: x.hAlign, wrap: x.wrap, locked: x.locked, ...(x.quote ? { quote: true } : {}) } : null)
      const hex = g.hex()
      styleKey.set(i, (k = [parseInt(hex.slice(0, 8), 16), parseInt(hex.slice(8), 16)]))
    }
    return k
  }
  const plain = styleOf(0)
  const names = wb.formulaBook().names
  h.tag('B')
  h.num(wb.sheets.length)
  if (wb.dayFirst) h.tag('D')
  for (const s of wb.sheets) {
    const d = wb.sheetsData.get(s.index)!
    expandShared(d)
    h.tag('S')
    h.str(s.name)
    h.str(s.path)
    h.tag(s.hidden ? 'h' : 'v')
    // ---- cells
    const cells = (r: number, row: unknown[] | undefined) => {
      if (!row) return
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        const key = r * MAX_COL + c
        const f = d.formulas.get(key)
        const t = row[k + 1] as number
        const st = styleOf(row[k + 3] as number)
        // (a value a dynamic array formula spilled is not the cell's own: the cell counts as the empty one it is for a
        // copy that could not fill it, one reading the sheet by pages that did not have the rows at hand)
        const empty = t === T_EMPTY || row[k + 2] === '' || (f === undefined && !!d.dynamic.size && wb.calc.spilledAt(s.index, key))
        if (f === undefined && empty && st[0] === plain[0] && st[1] === plain[1]) continue
        h.tag('c')
        h.num(r)
        h.num(c)
        h.num(st[0])
        h.num(st[1])
        if (f !== undefined) {
          h.tag('=')
          // (a mark that a name of the workbook made it keep: one held before that name went is the same formula)
          h.str(/_xleta\.|\[\]/i.test(f) ? withFunctionPrefixes(f, undefined, names) : f)
          h.tag(d.dynamic.has(key) ? 'd' : 's')
        } else if (empty) h.tag('e')
        else {
          const v = row[k + 2]
          // (a shared string by its text: its number means something in this workbook only)
          h.num(t === T_SST ? T_STR : t)
          if (t === T_SST) h.str(wb.sst[v as number] ?? '')
          else if (typeof v === 'number') h.num(v)
          else h.str(String(v))
        }
      }
    }
    if (d.pages) {
      const size = d.pages.size
      for (let r = 0; r <= d.maxRow; r += size) {
        await wb.ensure(d, r, Math.min(r + size - 1, d.maxRow))
        for (let i = r; i < Math.min(r + size, d.maxRow + 1); i++) cells(i, d.rows[i])
      }
    } else for (let r = 0; r < d.rows.length; r++) cells(r, d.rows[r])
    // ---- layout
    h.tag('M')
    for (const m of d.merges.map((x) => [x.r0, x.c0, x.r1, x.c1]).sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2] || a[3] - b[3])) h.json(m)
    h.tag('C')
    for (const c of canonCols(d.colInfo)) h.json([c.min, c.max, c.p])
    h.tag('R')
    for (const r of [...d.rowAttrs.keys()].sort((a, b) => a - b)) {
      const a = d.rowAttrs.get(r)!
      // (a row that says nothing is no row)
      if (rowKey(a) === rowKey({})) continue
      h.num(r)
      h.json([a.ht, a.auto, a.hidden, a.x, ...(a.shown ? [true] : [])])
    }
    h.tag('P')
    h.json([d.frozen.rows, d.frozen.cols, d.gridLines, ...(d.frozen.top || d.frozen.left ? [d.frozen.top ?? 0, d.frozen.left ?? 0] : []), ...(d.zeroHeight ? ['zero'] : [])])
    h.tag('F')
    // (a criterion kept as the file has it is named by its place in the file this copy opened: that it is there is
    // what the copies agree on)
    h.json(d.filter ? [d.filter, [...d.filterCols].sort((a, b) => a[0] - b[0]).map(([c, f]) => [c, 'kept' in f ? { kept: true, ...(f.bare ? { bare: true } : {}) } : f])] : null)
    h.tag('V')
    // a rule is its attributes and formulas, on the cells it covers (rules with the same, one rule)
    const rules = new Map<string, Range[]>()
    for (const v of d.validations) {
      const key = JSON.stringify([stableObj(v.a), v.f1, v.f2])
      rules.set(key, [...(rules.get(key) ?? []), ...v.ranges])
    }
    for (const [key, ranges] of [...rules].sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0))) {
      h.str(key)
      h.json(canonRanges(ranges))
    }
  }
  h.tag('K')
  // the comments the file holds: threads on a cell of a sheet there is, and their replies (a reply whose thread is
  // gone, a thread on no cell are never written nor shown: a copy that opened a saved file has none)
  const all = wb.comments.list()
  const paths = new Set(wb.sheets.map((s) => s.path))
  const roots = new Set(all.filter((c) => !c.parent && c.at && 'sheet' in c.at && paths.has(c.at.sheet)).map((c) => c.id))
  for (const c of all.filter((c) => roots.has(c.parent ?? c.id)).sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))) h.json(c)
  return h.hex()
}

const stableObj = (x: Record<string, string>) => Object.entries(x).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))

/** `op` saying it leaves the rows of `skip` */
function leaving(op: XOp, skip: SkipRows): XOp {
  if (op.t === 'fmt') return { ...op, patch: { ...op.patch, skip } }
  if (op.t === 'replace') return { ...op, skip }
  if (op.t === 'sheet' && (op.op.op === 'clear' || op.op.op === 'fill' || op.op.op === 'paste' || op.op.op === 'link')) return { ...op, op: { ...op.op, skip } }
  return op
}
