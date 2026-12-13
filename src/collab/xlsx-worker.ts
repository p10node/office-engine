/**
 * Worker side of XLSX collaboration: runs operations on the XlsxEditor without its undo
 * history, keeping one exact record per applied operation (for rebasing and shared undo).
 */
import type { Change, XlsxEditor } from '../core/xlsx/editor'
import type { BookOp, SheetProgress, XlsxEditResult } from '../core/xlsx/types'
import type { XlsxWorkbook } from '../core/xlsx/workbook'
import { STRUCTURAL, type XOp } from './xlsx-ops'
import { RecStore } from './rec-store'

interface Rec {
  ch?: Change
  /** style table sizes before the op, when the op derived new styles (dropped again when it is undone) */
  styles?: Record<string, number>
  op: string
}

export class XlsxCollabWorker {
  private recs = new RecStore<Rec>(400)

  constructor(
    private ed: XlsxEditor,
    private wb: XlsxWorkbook,
    private emit: (p: SheetProgress) => void,
  ) {}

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

  async apply(op: XOp): Promise<{ res: XlsxEditResult | null; rec: number | null }> {
    const styles = await this.ed.styleMark()
    // What the editor recorded before is not this operation's (edits made before the room was joined; an operation
    // that changes nothing records nothing): reverting it would undo those instead.
    this.ed.takeRecord()
    let res: XlsxEditResult | null
    try {
      res = await this.run(op)
    } catch (e) {
      if (e instanceof SkipOp) return { res: null, rec: null }
      throw e
    }
    const ch = this.ed.takeRecord()
    const after = await this.ed.styleMark()
    // only an op that grew the style table may shrink it back: styles derived later by others must stay
    const grew = Object.keys(after).some((k) => after[k] !== styles[k])
    if (op.t === 'book' || (op.t === 'sheet' && STRUCTURAL.has(op.op.op))) {
      // sheet list or formulas of every sheet changed: older records would restore stale ones
      this.recs.clear()
      return { res, rec: null }
    }
    // nothing changed: nothing to revert
    if (!ch && !grew) return { res, rec: null }
    return { res, rec: this.recs.add({ ch, styles: grew ? styles : undefined, op: op.id }) }
  }

  private async run(op: XOp): Promise<XlsxEditResult | null> {
    const ed = this.ed
    switch (op.t) {
      // comments are set through the engine (main-thread adapter)
      case 'comment':
        return null
      case 'set':
        return ed.setCells(await this.sheet(op.sheet), op.cells, op.locale ? { locale: op.locale } : {})
      case 'fmt':
        return ed.format(await this.sheet(op.sheet), op.range, op.patch)
      case 'sheet':
        return ed.sheetOp(await this.sheet(op.sheet), op.op)
      case 'replace':
        return ed.replace(await this.sheet(op.sheet), op.query, op.by, op.opts, op.at)
      case 'book': {
        const o = op.op
        let b: BookOp
        if (o.op === 'add') b = { op: 'add', name: o.name, after: o.after ? this.index(o.after) : undefined }
        else if (o.op === 'rename') b = { op: 'rename', index: this.index(o.path), name: o.name }
        else if (o.op === 'delete') b = { op: 'delete', index: this.index(o.path) }
        else if (o.op === 'duplicate') b = { op: 'duplicate', index: this.index(o.path) }
        else b = { op: 'move', from: this.index(o.path), to: Math.max(0, Math.min(o.to, this.wb.sheets.length - 1)) }
        try {
          return await ed.bookOp(b)
        } catch {
          // e.g. a concurrent rename to the same name: skipped everywhere alike
          throw new SkipOp()
        }
      }
      case 'revert': {
        const r = this.recs.forOp(op.target)
        if (!r?.ch) throw new SkipOp()
        return ed.restoreRecord(r.ch, op.which)
      }
    }
  }

  /** exactly undoes an applied operation (rebase) */
  async revert(id: number): Promise<XlsxEditResult | null> {
    const r = this.recs.take(id)
    if (!r) return null
    const res = r.ch ? this.ed.revertRecord(r.ch) : null
    if (r.styles) await this.ed.styleTruncate(r.styles)
    return res
  }
}

class SkipOp extends Error {}
