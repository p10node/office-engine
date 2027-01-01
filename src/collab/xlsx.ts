/**
 * XLSX collaboration (main thread): turns the view's worker calls into shared operations.
 * Cell edits, formatting, layout, fill / sort / replace are applied optimistically; inserting /
 * deleting rows or columns and sheet-list changes wait for the hub's order. Undo / redo only
 * touch the local user's own operations (shared as `revert` operations).
 */
import type { DocumentClient } from '../core/worker/client'
import type { CallsOf, Methods } from '../core/worker/protocol'
import { INSERT_KEPT, MAX_JOINED, type BookOp, type CellInput, type Range, type SetOptions, type SheetOp, type WorkbookMeta, type XlsxEditResult } from '../core/xlsx/types'
import { clearedClip, cutBlock, cutFrom, withCleared } from '../core/xlsx/clip'
import { refuseLongComment, tooLongComment } from '../core/xlsx/comment-limit'
import { inputLocale } from '../core/number-input'
import { onLocal, setLocalHistory } from './hosts'
import type { Adapter, ApplyResult, Check } from './session'
import { textFollows } from './xlsx-typed'
import { bringsFormula, changeOf, conflictsX, isStructural, MAX_RECS, readOptions, shiftInsert, shiftOf, shiftSpan, STRUCTURAL, transformX, writesCells, type PBookOp, type Peer, type XOp } from './xlsx-ops'
import type { CommentOp } from './comments'
import { checkSheetName } from '../core/names'
import { OPS_REV, TOO_LARGE, WHOLE_REV } from './protocol'

/** what each call of this format is to a room, `op`: the session takes it. A method without an entry does not compile (see `DOCX_CALLS`) */
const CALLS: Record<CallsOf<'xlsx'>, 'read' | 'op'> = {
  'xlsx.load': 'read',
  'xlsx.block': 'read',
  'xlsx.cell': 'read',
  'xlsx.unlocked': 'read',
  'xlsx.hrefs': 'read',
  'xlsx.stats': 'read',
  'xlsx.figures': 'read',
  'xlsx.names': 'read',
  'xlsx.nameOf': 'read',
  'xlsx.placeOf': 'read',
  'xlsx.fillTarget': 'read',
  'xlsx.totals': 'read',
  'xlsx.noteBoxes': 'read',
  'xlsx.drawings': 'read',
  'xlsx.sparklines': 'read',
  'xlsx.outline': 'read',
  'xlsx.tabColors': 'read',
  'xlsx.chartSheet': 'read',
  'xlsx.find': 'read',
  'xlsx.findPart': 'read',
  'xlsx.text': 'read',
  'xlsx.replace': 'op',
  'xlsx.comment': 'op',
  'xlsx.set': 'op',
  'xlsx.listValues': 'read',
  'xlsx.refused': 'read',
  'xlsx.vet': 'read',
  'xlsx.tableRow': 'read',
  'xlsx.addRow': 'op',
  'xlsx.region': 'read',
  'xlsx.copy': 'read',
  'xlsx.formatOf': 'read',
  'xlsx.checks': 'read',
  'xlsx.format': 'op',
  'xlsx.formats': 'read',
  'xlsx.sheetOp': 'op',
  'xlsx.sheetOps': 'op',
  'xlsx.tableOps': 'read',
  'xlsx.pasteTable': 'op',
  'xlsx.filterValues': 'read',
  'xlsx.bookOp': 'op',
  'xlsx.import': 'op',
  'xlsx.undo': 'op',
  'xlsx.redo': 'op',
  'xlsx.svg': 'read',
}
const CAPTURED = new Set<keyof Methods>(['comments.set', ...(Object.keys(CALLS) as CallsOf<'xlsx'>[]).filter((m) => CALLS[m] === 'op')])

/**
 * An undo step of rows / columns inserted: deleting them (`undo`), inserting them again (`redo`). It names rows by
 * their numbers, so later rows / columns inserted or deleted move them (see `shiftEntry`).
 */
interface Inverse {
  kind: 'inverse'
  sheet: string
  undo: SheetOp
  redo: SheetOp
  /** the ops that made, undid or redid it (applying one of them is not a later change to its rows) */
  ids: string[]
  /** the rows are in the sheet now (the insert was applied, and not undone since) */
  live: boolean
  /** the last op of it that was let through, and the last that is applied: another one means it still waits for the hub */
  last?: string
  done?: string
  /** the rows are in the sheet once `last` is applied */
  in: boolean
  /**
   * nothing to undo or redo any more: its rows cannot be named (deleted by others, others' rows among them), they hold
   * what was entered in them since, or the insert was refused
   */
  gone?: boolean
}

/**
 * How many widths an imported file gives its columns, at most. Each is an operation, and every copy lays its sheet out
 * and draws it again for each: 1,000 of them hold a browser up for seconds, 16,384 for minutes, and React takes more
 * than 50 in a row for a loop. Of more, neighbours share one: that of the widest.
 */
const IMPORT_WIDTHS = 32

/** asked of a step that is so already, or gone: nothing to do, and nothing to say */
class Nothing extends Error {}

/**
 * an operation of one's own, taken back by its record (`block`: it wrote its cells as one, see `XOp` revert). `with`: the
 * paste of cells cut, one step with the operation before it that cleared them where they were (so the heights of rows with
 * the edit they were measured for)
 */
type Own = { kind: 'op'; id: string; block?: true; with?: string; table?: true; moved?: true }

/** whether `above`, made after `below`, is one step with it (`Own.with`); the merged cells of a pasted table are one with each other too */
const oneStep = (above: Own, below: Own) => above.with !== undefined && (above.with === below.id || (!!above.table && above.with === below.with))

type UndoEntry = Own | Inverse

/**
 * `e` after rows / columns were inserted (n > 0) or deleted (n < 0) at `at` on `axis` of `sheet`: where its rows are
 * now. False when it can no longer be undone: the rows it inserted were deleted, or others went in among them.
 */
function shiftEntry(e: Inverse, sheet: string, axis: 'row' | 'col', at: number, n: number): boolean {
  const u = e.undo as { op: string; at: number; n: number }
  if (e.sheet !== sheet || u.op.endsWith('Rows') !== (axis === 'row')) return true
  let to = u.at
  let count = u.n
  if (e.live) {
    // its rows [u.at, u.at + u.n): others inserted among them, they would be deleted with them; deleted, fewer are left
    if (n > 0 && at > u.at && at < u.at + u.n) return false
    const s = shiftSpan(u.at, u.at + u.n - 1, at, n)
    if (!s) return false
    ;[to, count] = [s[0], s[1] - s[0] + 1]
  } else to = shiftInsert(u.at, at, n)
  if (to === u.at && count === u.n) return true
  e.undo = { ...e.undo, at: to, n: count } as SheetOp
  e.redo = { ...e.redo, at: to, n: count } as SheetOp
  return true
}

export interface XlsxPresence {
  k: 'xlsx'
  /** sheet part path */
  sheet: string
  /** selected range and active cell */
  range: Range
  ar: number
  ac: number
  /** every selected range, where there are several (`range` is the one with the active cell) */
  ranges?: Range[]
}

/** what XlsxView publishes about the local selection */
export interface XlsxLocalSel {
  sheet: number
  range: Range
  ar: number
  ac: number
  /** every selected range, where there are several (`range` is the one with the active cell) */
  ranges?: Range[]
}

export class XlsxCollab implements Adapter<XOp> {
  submit?: (op: XOp) => Promise<unknown>
  submitAll?: (ops: XOp[], check?: Check<XOp>, again?: boolean) => Promise<unknown[] | null>
  nextId?: () => string
  onPresence?: (p: XlsxPresence) => void
  /** the revision of the editor that made what is applied (see `Adapter.madeAt`) */
  private rev = OPS_REV
  private undoStack: UndoEntry[] = []
  private redoStack: UndoEntry[] = []
  /** counts what was done here: a step left out goes on to the one before it only when nothing was done meanwhile */
  private done = 0
  /** counts the changes of rows, columns and sheets, by anyone: steps that were in no list meanwhile were not moved with them */
  private moved = 0
  /** the step an op that inserts rows / columns, undoes that or redoes it belongs to, until it is let through (`vet`) */
  private steps = new Map<XOp, Inverse>()
  /** cells being cut and pasted: the paste, by the operation that clears them where they were */
  private moves = new WeakMap<XOp, Extract<XOp, { t: 'sheet' }>>()
  /** of the pastes among them, the tables their clear takes (see `SheetOp` clear `keeps`) */
  private kept = new WeakMap<XOp, string[]>()
  /** the last comment set here as a step of Undo */
  private commented?: { id: string; cid: string }
  /** operations made here that changed nothing */
  private idle = new WeakSet<XOp>()
  /** the operations made here that were over cells a formula fills, as they were last applied (see `conflicts`) */
  private results = new WeakSet<XOp>()
  private offLocal: () => void
  /** its session is over: what the document shows of Undo and Redo is the next one's */
  private over = false
  /** the sheets added since the start that are still there, by path, each with the operation that added it: a path is used again once its sheet is deleted */
  private born = new Map<string, string>()
  /** the sheets as the last operation that changed them left them (`meta` is kept by whoever shows the workbook, if anybody does) */
  private sheets?: WorkbookMeta['sheets']
  private chartSheets?: WorkbookMeta['chartSheets']
  /** what an import puts in its sheet, with the operation that added it */
  private onto = new WeakMap<XOp, string>()
  /** the operations that grow tables, made of an edit here, until they are applied */
  private followers = new WeakSet<XOp>()
  /** the id of such an operation, by the edit it was made of */
  private grown = new WeakMap<XOp, string>()

  constructor(private client: DocumentClient) {
    this.publishHistory()
    this.offLocal = onLocal(client, (d) => {
      const s = d as XlsxLocalSel
      const sheet = this.path(s.sheet)
      if (sheet) this.onPresence?.({ k: 'xlsx', sheet, range: s.range, ar: s.ar, ac: s.ac, ...(s.ranges ? { ranges: s.ranges } : {}) })
    })
  }

  dispose() {
    this.offLocal()
    setLocalHistory(this.client)
    this.over = true
  }

  private publishHistory() {
    if (this.over) return
    const count = (stack: UndoEntry[]) => stack.length - stack.filter((x) => x.kind === 'op' && x.with !== undefined && stack.some((y) => y.kind === 'op' && y.id === x.with)).length
    const waits = (stack: UndoEntry[]) => stack[stack.length - 1]?.kind === 'inverse'
    setLocalHistory(this.client, { undo: count(this.undoStack), redo: count(this.redoStack) }, { undo: waits(this.undoStack), redo: waits(this.redoStack) })
  }

  private get meta() {
    return this.client.info.xlsx as WorkbookMeta
  }

  private path(i: number): string {
    return this.meta.sheets[i]?.path ?? ''
  }

  private id() {
    return this.nextId!()
  }

  /** a comment is shared by `set`, unless its text is longer than Excel reads: refused here, as every copy applies what is sent */
  private ifFits<T>(id: string, c: unknown, set: () => Promise<T>): Promise<T> {
    if (!tooLongComment((c as { text?: unknown } | null)?.text)) return set()
    return this.client.direct('comments.list').then((list) => (refuseLongComment(list, id, c), set()))
  }

  captures(method: keyof Methods): boolean {
    return CAPTURED.has(method)
  }

  intercept(method: keyof Methods, args: unknown[]): Promise<unknown> | undefined {
    if (!this.submit) return undefined
    const a = args as never[]
    switch (method) {
      case 'xlsx.import':
        return this.importFile(this.path(a[0]), a[1], a[2] ?? {})
      case 'comments.set':
        return this.ifFits(a[0], a[1], () => this.submit!({ t: 'comment', id: this.id(), cid: a[0], c: a[1] as CommentOp['c'] })).then((r) => (r as XlsxEditResult | null)?.was ?? null)
      case 'xlsx.comment': {
        const set = () => {
          const op: XOp = { t: 'comment', id: this.id(), cid: a[0], c: a[1] as CommentOp['c'] }
          // (a reply that opened its thread again is one step with that)
          const last = this.commented
          const top = this.undoStack.at(-1)
          const after = a[2] && last && top?.kind === 'op' && top.id === last.id && op.c?.parent === last.cid ? last.id : undefined
          this.commented = { id: op.id!, cid: op.cid }
          return this.local(op, after)
        }
        return this.ifFits(a[0], a[1], set)
      }
      case 'xlsx.set': {
        const opts = a[2] as SetOptions | undefined
        // (the locale goes with the op: each replica, and a server replaying the log, reads the numbers as typed)
        const locale = inputLocale(opts?.locale)
        // (and the year here: a date typed without one is the same day for everyone, also when the log is replayed later)
        const year = opts?.year ?? new Date().getFullYear()
        const cells = (a[1] as CellInput[]).map(({ read: _, unquote: __, ...c }) => c)
        const written = this.local({ t: 'set', id: this.id(), sheet: this.path(a[0]), cells, ...(locale ? { locale } : {}), ...(year ? { year } : {}), ...(opts?.validate ? { validate: true } : {}), ...(opts?.around ? { around: true } : {}), ...(opts?.grow ? { grow: true } : {}) })
        const table = opts?.addRow
        return table === undefined ? written : written.then((res) => this.addRow(a[0], table, res as XlsxEditResult))
      }
      case 'xlsx.addRow':
        return this.addRow(a[0], a[1], null)
      case 'xlsx.format': {
        if (!Array.isArray(a[1])) return this.local({ t: 'fmt', id: this.id(), sheet: this.path(a[0]), range: a[1], patch: a[2] })
        const sheet = this.path(a[0])
        return this.joined((a[1] as Range[]).map((range): XOp => ({ t: 'fmt', id: this.id(), sheet, range, patch: a[2] })))
      }
      case 'xlsx.sheetOp': {
        const o = a[1] as SheetOp
        // (columns widened for what an edit wrote: no step of one's own to undo, nor the end of what can be redone, and
        // to the others widths like any. That edit undone meanwhile: they stay as they are. With no edit to be a part of,
        // as from a double click on columns' edges, it goes as it is: one operation, one step, however many columns)
        if (o.op === 'widen' && o.joins !== undefined) {
          if (!this.undoStack.some((x) => x.kind === 'op' && x.id === o.joins)) return Promise.resolve(null)
          const sheet = this.path(a[0])
          const runs: { op: 'colWidth'; c0: number; c1: number; px: number }[] = []
          for (const { c, px } of [...o.cols].sort((x, y) => x.c - y.c)) {
            const last = runs[runs.length - 1]
            if (last && last.c1 === c - 1 && last.px === px) last.c1 = c
            else runs.push({ op: 'colWidth', c0: c, c1: c, px })
          }
          const ops = runs.map((op): XOp => ({ t: 'sheet', id: this.id(), sheet, op }))
          return Promise.all(ops.map((op) => this.submit!(op).then((r) => (this.idle.delete(op), r)))).then((all) => all[all.length - 1] ?? null)
        }
        // (and the heights of rows: one operation, one step of Undo with that edit, see `UndoEntry.with`)
        if (o.op === 'rowHeights' && o.joins !== undefined) {
          const { joins, ...op } = o
          const edit = () => this.undoStack.findIndex((x) => x.kind === 'op' && x.id === joins)
          if (edit() < 0) return Promise.resolve(null)
          const sent = this.local({ t: 'sheet', id: this.id(), sheet: this.path(a[0]), op }, joins as string)
          // (next to its edit, whatever was done in between: the two are taken back together)
          const own = this.undoStack.pop()!
          this.undoStack.splice(edit() + 1, 0, own)
          return sent
        }
        // (rows / columns moving, or sorted: the name the sheet goes by here, for the formulas others type meanwhile)
        const name = STRUCTURAL.has(o.op) || o.op === 'sort' || (o.op === 'paste' && o.moved) ? this.meta.sheets[a[0]]?.name : undefined
        // (a cut says the name of its sheet: what it reads there, should others change the block meanwhile)
        const op = o.op === 'paste' && o.moved ? { ...o, from: { ...o.from, name: this.meta.sheets.find((x) => x.path === o.from.sheet)?.name } } : o
        if (op.op === 'paste' && op.clears) return this.move(this.path(a[0]), op, name)
        return this.local({ t: 'sheet', id: this.id(), sheet: this.path(a[0]), op, ...(name !== undefined ? { name } : {}) })
      }
      case 'xlsx.pasteTable':
        return this.client.direct('xlsx.tableOps', a[0], a[1], a[2], a[3]).then((ops) => this.several(a[0], ops, true))
      case 'xlsx.sheetOps': {
        if (!a[2]) return this.several(a[0], a[1])
        const sheet = this.path(a[0])
        // (one refused on a protected sheet refuses them all, before any is sent)
        return this.client.direct('xlsx.vet', a[0], a[1]).then(() => this.joined((a[1] as SheetOp[]).map((op): XOp => ({ t: 'sheet', id: this.id(), sheet, op }))))
      }
      case 'xlsx.replace':
        return this.local({ t: 'replace', id: this.id(), sheet: this.path(a[0]), query: a[1], by: a[2], opts: a[3], at: a[4] })
      case 'xlsx.bookOp':
        try {
          checkSheetName(a[0])
        } catch (e) {
          return Promise.reject(e)
        }
        return this.local({ t: 'book', id: this.id(), op: this.pbook(a[0]) })
      case 'xlsx.undo': {
        // (a step asked for by its name, here that of its operation, or nothing)
        const top = this.undoStack.at(-1)
        if (a[0] !== undefined && !(top?.kind === 'op' && top.id === a[0])) return Promise.resolve(null)
        return this.history(this.undoStack, this.redoStack, 'prev')
      }
      case 'xlsx.redo':
        return this.history(this.redoStack, this.undoStack, 'next')
    }
    return undefined
  }

  /**
   * Operations asked for as one: each is one of the room, and a step of its own to undo where it is one (those of a
   * pasted `table` are one step: the paste and then its merged cells). They are sent
   * together, not each after the answer to the one before: rows others put in or take out meanwhile move them all.
   */
  private async several(sheet: number, ops: SheetOp[], table = false): Promise<XlsxEditResult | null> {
    if (ops.length > MAX_JOINED) throw new Error(`More than ${MAX_JOINED} operations cannot be one step`)
    // (one that is refused refuses them all, before any is sent)
    await this.client.direct('xlsx.vet', sheet, ops)
    let first: string | undefined
    const entries: (UndoEntry | undefined)[] = []
    const { redoStack: redo, moved } = this
    let done = 0
    const all = await Promise.allSettled(
      ops.map(async (op, i) => {
        const before = this.undoStack.at(-1)
        const sending = this.intercept('xlsx.sheetOp', [sheet, op])
        done = this.done
        // (all are sent before the first answer: the entry of each is on top now; rows deleted have none)
        const top = this.undoStack.at(-1)
        const entry = top === before ? undefined : top
        entries[i] = entry
        if (table && entry?.kind === 'op') {
          if (i === 0) first = entry.id
          else if (first !== undefined) Object.assign(entry, { with: first, table: true })
          this.publishHistory()
        }
        const res = (await sending) as XlsxEditResult | null
        // (shown as it is made, in its order with what comes from the others; the last is the answer)
        if (res && i < ops.length - 1) this.client.notify('collab:xlsx', res)
        return res
      }),
    )
    // Never half of them: what was applied of the others is taken back. A merged cell of a pasted table that is refused
    // after all is left out, the values stay.
    const failed = all.find((x, i): x is PromiseRejectedResult => x.status === 'rejected' && !(table && i > 0))
    if (failed) {
      for (let i = all.length - 1; i >= 0; i--) {
        const entry = entries[i]
        if (all[i].status !== 'fulfilled' || !entry || !this.undoStack.includes(entry)) continue
        this.undoStack.splice(this.undoStack.indexOf(entry), 1)
        this.publishHistory()
        const res = (await (entry.kind === 'op' ? this.back([entry], 'prev', true) : this.backRows(entry, 'prev'))) as XlsxEditResult | null
        if (res) this.client.notify('collab:xlsx', res)
      }
      // (each of them put an end to what could be redone, the later ones to an empty list: where nothing else was done
      // meanwhile, and no rows, columns or sheets changed, it still can)
      if (this.done === done && this.moved === moved && !this.redoStack.length) {
        this.redoStack = redo
        this.publishHistory()
      }
      throw failed.reason
    }
    const last = [...all].reverse().find((x): x is PromiseFulfilledResult<XlsxEditResult | null> => x.status === 'fulfilled')
    return last?.value ?? null
  }

  /**
   * The operations of one command on several ranges: one batch, done all or none (see `CollabSession.submitAll`), and
   * one step of undo, however many they are.
   */
  private async joined(ops: XOp[]): Promise<XlsxEditResult | null> {
    if (ops.length > MAX_JOINED) throw new Error(`More than ${MAX_JOINED} operations cannot be one step`)
    const results = (await this.step(ops, undefined, true)).filter((r): r is XlsxEditResult => !!r)
    const answer = results.pop()
    return answer ? { ...answer, ...(results.length ? { earlier: results } : {}) } : null
  }

  /** whether the session is live (set by it) */
  live: () => boolean = () => true

  /**
   * `Tab` in the last cell of a table: a row of the sheet inserted where needed, which like any inserted row waits for
   * the hub's order, then the growth. `before`: the answer to the entry it follows, given as it was when the table takes
   * no row.
   */
  private async addRow(sheet: number, table: string, before: XlsxEditResult | null): Promise<XlsxEditResult | null> {
    let res = before
    try {
      const path = this.path(sheet)
      const plan = await this.client.direct('xlsx.tableRow', sheet, table)
      if (!plan) return res
      let at = plan.at
      if (plan.insert) {
        // (a row of the sheet waits for the others: not asked for while they are known to be out of reach)
        if (!this.live()) return res
        const made = (await this.intercept('xlsx.sheetOp', [sheet, { op: 'insertRows', at, n: 1 }])) as XlsxEditResult | null
        if (!made) return { ...(res ?? {}), rowRefused: true } as XlsxEditResult
        // (where it went, past rows others put in or took out meanwhile)
        if (made.relocated?.kind === 'shift') at = made.relocated.at
        res = made
      }
      const grown = (await this.local({ t: 'sheet', id: this.id(), sheet: path, op: { op: 'table', table, down: [at, at], rows: [at, at] } })) as XlsxEditResult | null
      return { ...(res ?? {}), ...grown!, addedRow: at, recalc: [...new Set([...(res?.recalc ?? []), ...(grown?.recalc ?? [])])] }
    } catch (e) {
      if (!res) throw e
      return { ...res, rowRefused: true }
    }
  }

  /**
   * A delimited text file as a new sheet after sheet `near`. The worker of a document of one's own streams the file into
   * it; here the others have no file, and receive its cells: what the same reader made of them, never read as typing.
   */
  private async importFile(near: string, src: Blob | ArrayBuffer | string, params: { name?: string; sep?: string; encoding?: string; dateOrder?: 'dmy' | 'mdy' }): Promise<XlsxEditResult> {
    // (a file that cannot be read, or fits no sheet, fails here: before a sheet is added for everybody)
    const { name, parts, cols } = await this.client.direct('collab.xlsx.fields', src, params)
    const show = (r: unknown) => void (r && this.client.notify('collab:xlsx', { ...(r as XlsxEditResult), imported: true }))
    let made = ''
    const add = (after?: string) => this.submit!({ t: 'book', id: (made = this.id()), op: { op: 'add', name: name || 'Imported', after } }) as Promise<XlsxEditResult | null>
    // (`near` deleted by someone while the file was read, or while this was on its way: the sheet goes last)
    const res = (this.meta.sheets.some((s) => s.path === near) ? await add(near) : null) ?? (await add())
    const sheet = res?.added
    if (!sheet) throw new Error('The file was not imported: no sheet could be added for it')
    // The list of sheets as it is by now: others may have changed it since. The new one may be gone from it, and its path
    // be that of a sheet somebody made after that, which is not to be written to.
    const there = () => this.born.get(sheet) === made
    const answer = (): XlsxEditResult => ({ ...res, sheets: this.sheets, chartSheets: this.chartSheets, added: there() ? sheet : undefined })
    show(answer())
    // (asked again as each of them is about to be made: what the others did may be on its way here)
    const put = (op: XOp) => {
      this.onto.set(op, made)
      return this.submit!(op).catch((e) => {
        if (e instanceof Nothing) return null
        throw e
      })
    }
    // The widths come first: applied at once, they would be made again after every part. All in one go, so that nothing
    // is ordered here between two parts but what the session moves the later ones past.
    const share = Math.ceil(cols.length / IMPORT_WIDTHS)
    const widths: Promise<unknown>[] = []
    for (let i = 0; i < cols.length; i += share) {
      const runs = cols.slice(i, i + share)
      const px = runs.reduce((most, x) => Math.max(most, x.w), 0)
      widths.push(put({ t: 'sheet', id: this.id(), sheet, op: { op: 'colWidth', c0: runs[0].min, c1: runs[runs.length - 1].max, px } }))
    }
    const cells = parts.map((part) => put({ t: 'set', id: this.id(), sheet, cells: part, ordered: true }).then(show))
    // As alone, an import is no step to undo (the sheet can be deleted), and what was done before it stays done: Undo
    // right after it would take back something older, out of sight.
    this.done++
    this.undoStack = []
    this.redoStack = []
    this.publishHistory()
    await Promise.all([Promise.all(widths).then((done) => show(done.at(-1))), ...cells])
    return answer()
  }

  private pbook(b: BookOp): PBookOp {
    switch (b.op) {
      case 'add':
        return { op: 'add', name: b.name, after: b.after !== undefined ? this.path(b.after) : undefined }
      case 'rename':
        return { op: 'rename', path: this.path(b.index), name: b.name, was: this.meta.sheets[b.index]?.name }
      case 'delete':
        return { op: 'delete', path: this.path(b.index) }
      case 'move':
        return { op: 'move', path: this.path(b.from), to: b.to }
      case 'duplicate':
        return { op: 'duplicate', path: this.path(b.index) }
      case 'hide':
        return { op: 'hide', path: this.path(b.index), hidden: b.hidden }
    }
  }

  /**
   * Cells cut and pasted: an operation clears them where they are, the next pastes them (as the others know a cut). They
   * are one step of undo and one batch, and done both or not at all (see `CollabSession.submitAll`).
   */
  private async move(sheet: string, { clears: _, ...op }: Extract<SheetOp, { op: 'paste' }>, name?: string): Promise<unknown> {
    const clear = { t: 'sheet' as const, id: this.id(), sheet: op.from.sheet, op: { op: 'clear' as const, range: cutFrom(op), hidden: true, cut: cutBlock(op) } }
    const paste = { t: 'sheet' as const, id: this.id(), sheet, op, ...(name !== undefined ? { name } : {}) }
    this.moves.set(clear, paste)
    const [cleared, pasted] = await this.step([clear, paste])
    return pasted && withCleared(pasted as XlsxEditResult, cleared as XlsxEditResult | null)
  }

  private local(op: XOp, after?: string): Promise<unknown> {
    return this.step([op], after).then(([r]) => r)
  }

  /** makes `ops` as one step of undo (of the operation `after`, if it says one); `many`: a step of more than two */
  private step(ops: XOp[], after?: string, many = false): Promise<unknown[]> {
    this.done++
    const entries = ops.map((op, i): UndoEntry | undefined => {
      const of = i ? ops[0].id : after
      if (op.t === 'sheet' && (op.op.op === 'insertRows' || op.op.op === 'insertCols')) {
        const del: SheetOp = { op: op.op.op === 'insertRows' ? 'deleteRows' : 'deleteCols', at: op.op.at, n: op.op.n }
        const entry: Inverse = { kind: 'inverse', sheet: op.sheet, undo: del, redo: op.op, ids: [op.id], live: false, in: false }
        this.steps.set(op, entry)
        return entry
      }
      return isStructural(op) ? undefined : { kind: 'op', id: op.id, ...(op.t === 'sheet' && (op.op.op === 'paste' || op.op.op === 'fill' || op.op.op === 'sort') ? { block: true as const } : {}), ...(of !== undefined ? { with: of } : {}), ...(many ? { table: true as const } : {}), ...(i && this.moves.has(ops[0]) ? { moved: true as const } : {}) }
    })
    for (const e of entries) if (e) this.undoStack.push(e)
    const redo = this.redoStack
    const cleared: UndoEntry[] = (this.redoStack = [])
    this.publishHistory()
    // refused here (a value its cell's list does not take, a sort over merged cells), or without effect (a list taken
    // away where there is none): nothing to undo, and what could be redone still can
    const nothing = (of: (UndoEntry | undefined)[]) => {
      for (const stack of [this.undoStack, this.redoStack]) for (const e of of) if (e && stack.includes(e)) stack.splice(stack.indexOf(e), 1)
      if (this.redoStack === cleared && !cleared.length && !entries.some((e) => e && !of.includes(e))) this.redoStack = redo
      this.publishHistory()
    }
    return (this.submitAll!(ops) as Promise<unknown[]>).then(
      (all) => {
        // (only now: one that is refused takes the place of none)
        while (this.undoStack.length > 200) {
          const gone = this.undoStack.shift()!
          // (cells cut go with their paste: taken back alone, it would leave them nowhere)
          while (gone.kind === 'op' && this.undoStack[0]?.kind === 'op' && (this.undoStack[0] as Own).with === gone.id) this.undoStack.shift()
        }
        const idle = entries.filter((_, i) => this.idle.delete(ops[i]))
        if (idle.length) nothing(idle)
        else this.publishHistory()
        // (its step here goes by the name of the operation)
        all.forEach((r, i) => {
          if (entries[i]?.kind === 'op' && !idle.includes(entries[i]) && r && typeof r === 'object') (r as XlsxEditResult).step = ops[i].id
        })
        return all
      },
      (e) => {
        for (const op of ops) {
          this.steps.delete(op)
          // (the growth of a table, made of it and taken back with it)
          const next = this.grown.get(op)
          if (next !== undefined) this.undoStack = this.undoStack.filter((x) => x.kind !== 'op' || x.id !== next)
        }
        nothing(entries)
        throw e
      },
    )
  }

  /**
   * Takes off the top of each stack the steps a structural change has left nothing of (what they changed was deleted).
   * The ones under them are looked at when they come up: following every record at once would cost as much as the
   * whole history holds, at each change of rows, columns or sheets.
   */
  private async trim() {
    for (const stack of ['undoStack', 'redoStack'] as const)
      for (;;) {
        // (a step of several operations goes when nothing of any is left: one of them alone is for `back` to judge)
        const step = this.topStep(this[stack], stack === 'undoStack' ? 'prev' : 'next')
        if (!step.length || (await this.client.direct('collab.xlsx.lost', step.map((e) => e.id))).length < step.length) break
        this[stack] = this[stack].filter((x) => !step.includes(x as Own))
      }
  }

  /**
   * The operations at the top of `from` that are one step, in the order each way takes them: cells cut and pasted (the
   * clear and the paste), an edit and the heights of its rows, a table pasted and its merged cells
   */
  private topStep(from: readonly UndoEntry[], which: 'prev' | 'next'): Own[] {
    const chain: Own[] = []
    let at = from.length - 1
    for (let top = from[at]; top?.kind === 'op' && (chain.length < 2 || chain.some((x) => x.table)); ) {
      chain.push(top)
      const next = from[--at]
      if (next?.kind !== 'op' || !(which === 'prev' ? oneStep(top, next) : oneStep(next, top))) break
      // (a pair, unless it is of a table: that is as long as it is)
      if (chain.length === 2 && !chain.some((x) => x.table)) break
      top = next
    }
    return chain
  }

  /** the operation `id` of ours is too old to be taken back once the one after it was (counted by our ids, one at most for each record, see `MAX_RECS`) */
  private aged(id: string): boolean {
    const [site, n] = id.split('.')
    const [now, at] = this.id().split('.')
    return site === now && Number(at) - Number(n) > MAX_RECS - 2
  }

  private history(from: UndoEntry[], to: UndoEntry[], which: 'prev' | 'next'): Promise<unknown> {
    const chain = this.topStep(from, which)
    const e = from.pop()
    if (!e) return Promise.resolve(null)
    to.push(e)
    for (let i = 1; i < chain.length; i++) to.push(from.pop()!)
    if (chain.length > 1) {
      const last = chain[chain.length - 1]
      if (which === 'prev' && this.aged(last.id)) {
        // (the room forgets the clear before the paste: with the paste alone taken back, the cells would be nowhere)
        to.splice(-chain.length)
        return this.history(from, to, which)
      }
      this.publishHistory()
      return this.back(chain, which)
    }
    this.publishHistory()
    return e.kind === 'op' ? this.back([e], which) : this.backRows(e, which)
  }

  /** these steps cannot be taken: passed by, so that the next undo is of what was done before them */
  private pass(...steps: UndoEntry[]) {
    this.undoStack = this.undoStack.filter((x) => !steps.includes(x))
    this.redoStack = this.redoStack.filter((x) => !steps.includes(x))
    this.publishHistory()
  }

  /** the same of one that is left as it is: whoever asked for it is told */
  private leave(steps: UndoEntry[], which: 'prev' | 'next') {
    this.pass(...steps)
    this.client.notify('collab:left', which === 'prev' ? 'undo' : 'redo')
  }

  private reverts(steps: Own[], which: 'prev' | 'next', id = () => this.id()) {
    return steps.map((e): Extract<XOp, { t: 'revert' }> => ({ t: 'revert', id: id(), target: e.id, which, follows: true, ...(e.block ? { block: true } : {}) }))
  }

  /** cells cut and pasted: the undo says all of them twice, where they were and where they went */
  async undoOf(ops: XOp[]): Promise<XOp[] | undefined> {
    if (!this.moves.has(ops[0])) return undefined
    const of = [ops[1], ops[0]]
    // (only measured, so it takes no ids: `aged` counts them)
    const steps: Own[] = [{ kind: 'op', id: of[0].id, block: true, moved: true, with: of[1].id }, { kind: 'op', id: of[1].id }]
    const undo = this.withPeers(this.reverts(steps, 'prev', () => ops[0].id), steps, await this.whole(steps, 'prev'))
    const recs = await this.client.direct('collab.xlsx.records', of.map((op) => op.id))
    // (the columns of a table renamed are named back)
    return undo.map((op, i) => ({ ...op, rec: recs[i], ...(of[i].renamed ? { renamed: of[i].renamed } : {}) }))
  }

  /**
   * Whether all of `steps`, which are one, can be taken: null when not, else what each says to the others (see `Peer`).
   * `own`: the room does not have them yet. Nobody did anything after them then, and it is not asked whether the cells
   * they moved still go where they came from: what stood there is what they found there, by whomever it was typed.
   */
  private whole(steps: Own[], which: 'prev' | 'next', own = false): Promise<(Peer | null)[] | null> {
    const paste = own ? undefined : steps.find((e) => e.moved)
    return this.client.direct('collab.xlsx.whole', steps.map((e) => e.id), which, paste?.with, paste?.id)
  }

  private withPeers(ops: Extract<XOp, { t: 'revert' }>[], steps: Own[], whole: (Peer | null)[] | null | undefined): Extract<XOp, { t: 'revert' }>[] {
    if (!whole) return ops
    const peers = whole.map((p, i) => p && (steps[i].block ? { ...p, block: true as const } : p))
    // (of cells cut and pasted, each says which it is and by what name the others are taken back, see `Peer.move`)
    return ops.map((op, i) => {
      const move = peers[i]?.move
      return { ...op, ...(move ? { move } : {}), peers: peers.flatMap((p, j) => (j !== i && p ? [{ ...p, op: ops[j].id }] : [])) }
    })
  }

  /**
   * takes `steps`, one or those that are one, back or makes them again: all or none (see `CollabSession.submitAll`).
   * `only`: when nothing of it is here, none before it is taken in its place
   */
  private async back(steps: Own[], which: 'prev' | 'next', only = false): Promise<unknown> {
    const done = this.done
    const ops = this.reverts(steps, which)
    // of a step of several, all or nothing: asked when its turn comes, right before it is taken (`now`), and again each
    // time it is made again after what others did, until it is sent. Where it cannot be taken by then it says nothing
    // (what is in its way may be taken back as well, and it is asked once more), and its author is told
    let stood = false
    let told = false
    const check = async (now: XOp[], before: XOp[]) => {
      // (where nobody has them yet, cells they moved may have others in their place by now, and go back all the same. Only
      // then: once the cut is sent others work on it, and the undo that comes after that has to ask, see `Peer.move`)
      const own = steps.every((e) => before.some((op) => op.id === e.id))
      const whole = (await this.whole(steps, which)) ?? (own ? await this.whole(steps, which, true) : null)
      if (whole) this.withPeers(now as typeof ops, steps, whole).forEach((op, i) => Object.assign(now[i], op))
      else if (stood) {
        for (const op of now as typeof ops) op.rec = null
        if (!told) this.leave(steps, which)
        told = true
      }
      return (stood ||= !!whole)
    }
    let all: (XlsxEditResult | null)[]
    try {
      const made = (await this.submitAll!(ops, steps.length > 1 ? check : undefined, true)) as (XlsxEditResult | null)[] | null
      if (!made) {
        this.leave(steps, which)
        if (only || this.done !== done) return null
        return which === 'prev' ? this.history(this.undoStack, this.redoStack, which) : this.history(this.redoStack, this.undoStack, which)
      }
      all = made
    } catch (err) {
      // (too large to share, and it stays so)
      if ((err as Error).message === TOO_LARGE) this.pass(...steps)
      throw err
    }
    for (const op of ops) this.idle.delete(op)
    // nothing of it is here to take back, what it changed is gone: the step is left, and the one before it taken
    const gone = steps.filter((_, i) => ops[i].rec === null || all[i]?.stale)
    if (gone.length) this.pass(...gone)
    // (the cells changed while this was being asked for: the step of a cut is left as a whole)
    if (all.some((r) => r?.left)) {
      this.client.notify('collab:left', which === 'prev' ? 'undo' : 'redo')
      await this.trim().then(() => this.publishHistory())
      return null
    }
    if (gone.length < steps.length) await this.trim().then(() => this.publishHistory())
    else if ((steps.length === 1 || all.every((r) => r?.stale)) && !only && this.done === done) return which === 'prev' ? this.history(this.undoStack, this.redoStack, which) : this.history(this.redoStack, this.undoStack, which)
    if (steps.some((x) => x.table)) {
      const results = all.filter((r): r is XlsxEditResult => !!r)
      const answer = results.pop()
      return answer ? { ...answer, ...(results.length ? { earlier: results } : {}) } : null
    }
    const [first, second] = which === 'prev' ? all : [...all].reverse()
    return first && second ? withCleared(first, second) : first ?? second ?? null
  }

  /** the same of rows / columns inserted */
  private backRows(e: Inverse, which: 'prev' | 'next'): Promise<unknown> {
    const op: XOp = { t: 'sheet', id: this.id(), sheet: e.sheet, op: which === 'prev' ? e.undo : e.redo, ...(which === 'prev' ? { ifEmpty: true } : {}) }
    e.ids.push(op.id)
    this.steps.set(op, e)
    // (it was let through and came to nothing, or was not sent: the step is as the op applied last left it)
    const over = () => {
      this.steps.delete(op)
      if (e.last === op.id) [e.last, e.in] = [e.done, e.live]
    }
    return this.submit!(op).then((r) => (over(), r), (err: Error) => {
      over()
      if (err instanceof Nothing) return null
      if (err.message === INSERT_KEPT) {
        // (the rows stay: the step is passed by, so that the next undo is of what was done before it)
        e.gone = true
        for (const stack of [this.undoStack, this.redoStack]) if (stack.includes(e)) stack.splice(stack.indexOf(e), 1)
        this.publishHistory()
        throw err
      }
      // refused (the rows would now cut through a structure of the sheet): the step is where it was
      const [back, on] = which === 'prev' ? [this.undoStack, this.redoStack] : [this.redoStack, this.undoStack]
      const i = on.indexOf(e)
      if (i >= 0) back.push(...on.splice(i, 1))
      this.publishHistory()
      throw err
    })
  }

  // ---------------------------------------------------------------- adapter

  /** applying an op writes on it the columns it renamed: what later ops are moved past (see `Adapter.amends`) */
  readonly amends = true

  transform(op: XOp, prior: XOp, seen?: boolean): XOp | null {
    return transformX(op, prior, seen)
  }

  conflicts(pending: XOp[], remote: XOp[]): boolean | Promise<boolean> {
    if (conflictsX(pending, remote)) return true
    // What an array formula shows is read from anywhere: an edit over part of one, or a fill from it, makes a constant of
    // that, and which one is a matter of what was typed before it, on any cell.
    if (!pending.some(writesCells) || !remote.some(writesCells)) return false
    return bringsFormula(remote) || pending.some((op) => this.results.has(op)) || this.client.direct('collab.xlsx.results', remote)
  }

  knows(op: XOp): boolean {
    return ['set', 'fmt', 'sheet', 'replace', 'book'].includes(op.t)
  }

  pessimistic(op: XOp): boolean {
    return isStructural(op) || (op.t === 'set' && !!op.ordered)
  }

  /**
   * an Undo puts back what this copy recorded of the step it takes back: what it has recorded when it is made again, also
   * where that was nothing (the cells another cleared may be back). What it says of the others of its step: see `back`
   */
  anew(op: XOp): XOp {
    if (op.t !== 'revert' || !op.follows || op.rec === undefined) return op
    const { rec: _, peers: _p, move: _m, ...asked } = op
    return asked
  }

  /** a part of an import whose sheet was deleted since: nothing is made of it, also where another sheet has its path by now */
  private stray(op: XOp) {
    const made = this.onto.get(op)
    if (made !== undefined && 'sheet' in op && this.born.get(op.sheet) !== made) throw new Nothing()
  }

  async vet(op: XOp): Promise<void> {
    this.stray(op)
    // (a sheet that cannot be duplicated: said to the one who asked, before it goes to the room)
    if (op.t === 'book' && op.op.op === 'duplicate') return void (await this.client.direct('collab.xlsx.vet', op))
    if (op.t !== 'sheet') return
    const e = this.steps.get(op)
    if (!e) return void (await this.client.direct('collab.xlsx.vet', op))
    this.steps.delete(op)
    const puts = op.op.op === e.redo.op
    if (e.gone || e.in === puts) throw new Nothing()
    if (e.last !== e.done) {
      // the op before it still waits: this one waits behind it, and is of the rows that one will have put in or taken out
      // (as they come: there is nothing in them yet that could be cut through)
      op.after = e.last
    } else {
      // (its rows as everything applied so far left them)
      if (e.last !== undefined) op.op = puts ? e.redo : e.undo
      if (op.ifEmpty) await this.empty(op)
      try {
        await this.client.direct('collab.xlsx.vet', op)
      } catch (err) {
        if (e.last === undefined) e.gone = true
        throw err
      }
    }
    e.last = op.id
    e.in = puts
  }

  /** refuses the undo of an insert whose rows / columns hold what was entered in them since */
  private async empty(op: XOp): Promise<void> {
    if (await this.client.direct('collab.xlsx.holds', op)) throw new Error(INSERT_KEPT)
  }

  async due(op: XOp, behind: boolean): Promise<XOp | null | undefined> {
    if (op.t !== 'sheet') return op
    // (what it waited for came to nothing: others deleted those rows, or their sheet, or the rows stay)
    if (op.after !== undefined) return null
    if (!op.ifEmpty) return op
    // (the rows are looked at again: it may have waited long, for a connection, and others typed meanwhile)
    if (behind) return undefined
    await this.empty(op)
    const { ifEmpty: _, ...sent } = op
    return sent
  }

  async apply(op: XOp, kind: 'local' | 'replay' | 'remote'): Promise<ApplyResult> {
    const res = await this.write(op, kind)
    // (cells cut hold the header of a table: their formulas say its columns as the clear left them)
    const paste = kind === 'local' && op.renamed ? this.moves.get(op) : undefined
    if (paste?.op.op === 'paste') paste.op = { ...paste.op, cells: clearedClip(paste.op.cells, paste.op.from, paste.op.from.name ?? '', op.renamed!) }
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'clear' && op.op.keeps) {
      const after = this.moves.get(op)
      if (after) this.kept.set(after, op.op.keeps)
    }
    return res
  }

  private async write(op: XOp, kind: 'local' | 'replay' | 'remote'): Promise<ApplyResult> {
    // (a comment is recorded as other changes are, so that it can be taken back: see `XlsxEditor.setComment`)
    if (op.t === 'comment') {
      const { res, rec } = await this.client.direct('collab.xlsx.apply', op, kind)
      if (kind === 'local' && rec === null) this.idle.add(op)
      return { result: res, undo: rec }
    }
    if (kind === 'local' && !this.pessimistic(op)) this.stray(op)
    // (a revert that follows structural changes always says what it takes back: one from the room without it is no
    // editor's, and each copy's own record would not be every copy's)
    if (kind === 'remote' && op.t === 'revert' && op.follows && op.rec === undefined) op.rec = null
    if (kind === 'local' && op.t === 'set' && op.validate) {
      delete op.validate
      // what is typed here where a list says which values a cell takes: refused before it is shared (what the room
      // sends was let through where it was typed)
      const sheet = this.meta.sheets.findIndex((s) => s.path === op.sheet)
      const no = sheet < 0 ? null : await this.client.direct('xlsx.refused', sheet, op.cells, readOptions(op))
      if (no) throw new Error(no.title ? `${no.title}: ${no.message}` : no.message)
    }
    // (the columns it renames are what this application renames, not what another made of it; so for what it found)
    delete op.renamed
    delete op.did
    const { res, rec, carried } = await this.client.direct('collab.xlsx.apply', op, kind, this.rev < WHOLE_REV || undefined).catch((e) => {
      // (it goes to the room as it is, and is nothing there: no copy may make something of it later)
      if (op.t === 'revert') op.rec ??= null
      throw e
    })
    // an operation taken back goes to the room with what it had changed: a copy that joined since holds no record of it
    // (null: this copy holds no record of it, nothing is taken back anywhere)
    if (op.t === 'revert' && op.follows && op.rec === undefined) op.rec = carried?.rec ?? null
    if (carried?.results) this.results.add(op)
    else this.results.delete(op)
    // (an Undo of cells cut made again after what others did meanwhile can turn out not to stand: its author is told)
    if (res?.left && kind !== 'local') {
      if (kind === 'replay' && op.t === 'revert') {
        const step = [...this.undoStack, ...this.redoStack].filter((e): e is Own => e.kind === 'op' && e.id === op.target)
        if (step.length) this.leave([...this.undoStack, ...this.redoStack].filter((e) => e.kind === 'op' && step.some((x) => x.id === e.id || x.with === e.id || e.with === x.id)), op.which)
      }
      return { result: null, undo: rec }
    }
    if (op.t === 'book') {
      if (op.op.op === 'delete') this.born.delete(op.op.path)
      if (res?.added) this.born.set(res.added, op.id)
      if (res?.sheets) {
        this.sheets = res.sheets
        this.chartSheets = res.chartSheets
      }
    }
    // (checked where the paste was made, in that one call: nobody else is asked about it)
    if (op.t === 'set') delete op.around
    if (kind === 'local' && carried?.keeps && op.t === 'sheet' && op.op.op === 'clear') op.op = { ...op.op, keeps: carried.keeps }
    // one that wrote header cells of tables, with the columns it renamed
    if (carried?.renamed) op.renamed = carried.renamed
    if (carried?.did) op.did = carried.did
    if (kind === 'local' && rec === null && !isStructural(op)) this.idle.add(op)
    // a paint format goes to the room as the format itself (a style index is this workbook's table, which a collaborator's differs from)
    if (kind === 'local' && op.t === 'fmt' && carried?.style && !op.patch.style) op.patch = { ...op.patch, style: carried.style }
    if (kind === 'local' && op.t === 'fmt' && carried?.block && !op.patch.block?.styles) op.patch = { ...op.patch, block: carried.block }
    // a filter with the range it was put on here (cut to the cells this sheet has: the others' may reach further now)
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'filter' && !op.op.exact && carried && 'filter' in carried) op.op = { op: 'filter', range: carried.filter ?? null, exact: true }
    // a group opened, with the rows that came back here (a copy that joined since holds no record of what folds hid)
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'outline' && !op.op.exact && res?.unfolded) op.op = { ...op.op, show: res.unfolded, exact: true }
    // the cells of a typed edit with what each was read as here: a number or a date as this machine's data reads it, a
    // formula with the format of the cells it reads (they may have other formats elsewhere by then)
    if (kind === 'local' && op.t === 'set' && carried?.cells) op.cells = carried.cells
    // and pasted cells with their formats as content
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'paste' && carried?.styles && !op.op.styles) op.op = { ...op.op, styles: carried.styles }
    // a sort goes to the room with the order it made here: the same rows move for everyone (see `transformX`)
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'sort' && !op.op.order && res?.sorted) op.op = { ...op.op, order: res.sorted }
    // an edit of a selection, with the rows it left as they were here: a filter set at the same moment changes nothing of it
    if (kind === 'local' && carried?.skip) {
      const skip = carried.skip
      if (op.t === 'fmt') op.patch = { ...op.patch, skip }
      else if (op.t === 'replace') op.skip = skip
      else if (op.t === 'sheet' && (op.op.op === 'clear' || op.op.op === 'fill' || op.op.op === 'paste' || op.op.op === 'link')) op.op = { ...op.op, skip }
    }
    // the values of a filter column, with the rows they hid here: the same rows hide for everyone
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'filterBy' && !op.op.hidden && res?.filtered) op.op = { ...op.op, hidden: res.filtered }
    // the view follows a collaborator's rows / columns with its selection and the cell being typed in
    let seen = res
    if (kind === 'remote' && res && op.t === 'sheet' && STRUCTURAL.has(op.op.op)) {
      const o = { op: op.op.op, ...shiftOf(op) }
      seen = { ...res, moved: { axis: o.op.endsWith('Rows') ? 'row' : 'col', at: o.at, n: o.op.startsWith('insert') ? o.n : -o.n } }
    } else if (kind !== 'remote' && res?.sorted) seen = { ...res, sorted: undefined }
    if (kind === 'remote' && seen) {
      const follows = textFollows(op, seen, this.meta.sheets)
      if (follows) seen = { ...seen, follows }
    }
    if (isStructural(op)) {
      this.moved++
      // What was done before stays to be taken back: the worker moves its records with what moved. Only a step nothing
      // is left of (what it changed was deleted) goes. The rows an insert made can be deleted again, wherever later
      // inserts and deletes (made here or by others) have put them.
      const s = op.t === 'sheet' ? (op.op as { op: string; at: number; n: number }) : undefined
      const [opSheet, opId, book] = [op.t === 'sheet' ? op.sheet : '', op.id, op.t === 'book' ? op.op : undefined]
      const keep = (e: UndoEntry): boolean => {
        if (e.kind !== 'inverse') return true
        if (book) return !(book.op === 'delete' && book.path === e.sheet)
        if (e.ids.includes(opId)) {
          e.live = s!.op.startsWith('insert')
          e.done = opId
          // (where it was applied: what was ordered before it has moved it since it was made)
          e.undo = { ...e.undo, at: s!.at, n: s!.n } as SheetOp
          e.redo = { ...e.redo, at: s!.at, n: s!.n } as SheetOp
          return true
        }
        // (rows undone, too: where they would come back)
        const made = shiftOf(op as Extract<XOp, { t: 'sheet' }>)
        return shiftEntry(e, opSheet, s!.op.endsWith('Rows') ? 'row' : 'col', made.at, s!.op.startsWith('insert') ? made.n : -made.n)
      }
      // (a step just asked for may be in no stack any more: something was typed since)
      const lost = new Set([...new Set([...this.undoStack, ...this.redoStack, ...this.steps.values()])].filter((e) => !keep(e)))
      for (const e of lost) if (e.kind === 'inverse') e.gone = true
      this.undoStack = this.undoStack.filter((e) => !lost.has(e))
      this.redoStack = this.redoStack.filter((e) => !lost.has(e))
      if (changeOf(op)) await this.trim()
      this.publishHistory()
    }
    if (kind !== 'local' && seen) this.client.notify('collab:xlsx', kind === 'replay' ? { ...seen, rebased: true } : { ...seen, remote: true })
    // the table the edit made here is beside takes it in: an operation of its own, applied and shared right after it
    let after: XOp | undefined
    if (kind === 'local' && carried?.grows && (op.t === 'set' || op.t === 'sheet')) after = this.follower(op, carried.grows)
    // a table went to another sheet: the header cells it left are emptied, now that no table is over them
    if (kind === 'local' && res?.tablesAlso && op.t === 'sheet' && op.op.op === 'paste' && op.op.moved && op.op.from.sheet !== op.sheet) after = this.emptying(op, op.op)
    if (op.t === 'set') delete op.grow
    else if (op.t === 'sheet' && op.op.op === 'paste' && op.op.grow) op.op = { ...op.op, grow: undefined }
    if (this.followers.delete(op)) {
      if (rec === null) this.undoStack = this.undoStack.filter((e) => !(e.kind === 'op' && e.id === op.id))
      else if (res) this.client.notify('collab:xlsx', res)
      this.publishHistory()
    }
    return { result: res, undo: rec, ...(after ? { next: after } : {}) }
  }

  /** the operation that grows a table after `op`, with its step of Undo right after that of `op` */
  private follower(op: XOp & { sheet: string }, grows: SheetOp): XOp {
    const next: XOp = { t: 'sheet', id: this.id(), sheet: op.sheet, op: grows }
    this.followers.add(next)
    this.grown.set(op, next.id)
    // (asked to be undone meanwhile, the edit is not on the stack: its growth is the step before what is there)
    let at = this.undoStack.findIndex((e) => e.kind === 'op' && e.id === op.id)
    // (past the merged cells of a pasted table, which stay one step with it)
    for (let e = this.undoStack[at + 1]; at >= 0 && e?.kind === 'op' && e.with === op.id; e = this.undoStack[at + 1]) at++
    this.undoStack.splice(at < 0 ? this.undoStack.length : at + 1, 0, { kind: 'op', id: next.id })
    this.publishHistory()
    return next
  }

  /** the operation that empties what the paste `op` of cells cut left of its tables, one step of Undo with the two */
  private emptying(op: XOp, paste: Extract<SheetOp, { op: 'paste' }>): XOp {
    const next: XOp = { t: 'sheet', id: this.id(), sheet: paste.from.sheet, op: { op: 'clear', range: cutFrom(paste), hidden: true, cut: cutBlock(paste), keeps: this.kept.get(op) } }
    this.followers.add(next)
    this.grown.set(op, next.id)
    for (const stack of [this.undoStack, this.redoStack]) {
      const at = stack.findIndex((e) => e.kind === 'op' && e.id === op.id)
      const pasted = stack[at]
      if (pasted?.kind !== 'op' || pasted.with === undefined) continue
      const cleared = stack.find((e): e is Own => e.kind === 'op' && e.id === pasted.with)
      if (cleared) cleared.table = true
      pasted.table = true
      stack.splice(at + 1, 0, { kind: 'op', id: next.id, with: pasted.with, table: true })
    }
    this.publishHistory()
    return next
  }

  madeAt(rev: number) {
    this.rev = rev
  }

  /** the workbook's fingerprint, for the divergence check (see `Adapter.digest`) */
  async digest(): Promise<string | undefined> {
    return (await this.client.direct('collab.digest')) ?? undefined
  }

  async sequenced(undo: unknown[]) {
    const recs = undo.filter((u): u is number => typeof u === 'number')
    if (recs.length) await this.client.direct('collab.xlsx.sequenced', recs)
  }

  async revert(undo: unknown) {
    if (typeof undo !== 'number') return
    const res = await this.client.direct('collab.xlsx.revert', undo)
    if (res) this.client.notify('collab:xlsx', { ...res, rebased: true })
  }
}

