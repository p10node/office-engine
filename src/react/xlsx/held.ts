/**
 * What is done between `Tab` in the last cell of a table and the row it adds being there (`XlsxView.tsx`). It may be a
 * moment or, in a room or a large workbook, seconds. All of it belongs to that row, so it is gathered in order and then
 * played into the grid; where the user has gone elsewhere meanwhile, what was typed is entered into the row from here.
 */
import type { CellInput, FmtPatch, Range, SetOptions } from '../../core/xlsx/types'
import type { FormatCommand } from '../controller'
import { keyOf } from '../common/keys'
import type { LaterCopy } from './html'

export interface KeyPress {
  key: string
  code: string
  shiftKey: boolean
  ctrlKey: boolean
  metaKey: boolean
  altKey: boolean
}

/** a press on a cell (r, c; -1: a heading), taken in its turn */
export interface Pick {
  r: number
  c: number
  shift: boolean
  add: boolean
  /** pressed on a drawing that hides the cells: no cell is chosen */
  over?: string
}

export type Gathered = { text: string } | { paste: string; html?: string; values?: boolean } | { key: KeyPress } | { copy: boolean; later: LaterCopy } | { pick: Pick } | { back: 'undo' | 'redo' } | { press: HTMLElement } | Turn

/**
 * anything else that goes by what is selected, done when its turn comes. `from`: where it was given from, once the cell
 * being typed in was left: a field of the toolbar, or a press or a name that chooses by itself which cells it is for
 */
export interface Turn {
  run: (grid: GridNow) => unknown
  from?: 'field' | 'place'
}

/** the grid as it is when a turn comes: it may be that of another sheet than the one it was asked on */
export interface GridNow {
  fmt(patch: FmtPatch): unknown
  formatNow(c: FormatCommand): void
  goTo(text: string): Promise<boolean | null>
  openMenu(at?: { r: number; c: number; x: number; y: number }): void
  turnBox(range: Range, sheet: number): void
}

/** what became of the row: there; none (`Tab` goes on as in any cell); or refused or lost on the way */
export type RowOutcome = { added: number } | 'plain' | 'refused'

/** the wait for one row */
export class Held {
  queue: Gathered[] = []
  /** the row is there (or there is none): what was gathered is being played into the grid */
  playing = false
  /** the user went elsewhere: the grid is theirs again, what was gathered is entered without it */
  ended = false
  private settle!: () => void
  private closed!: () => void
  /** resolves once it is known what became of the row */
  readonly arrived = new Promise<void>((r) => (this.settle = r))
  /** resolves once nothing gathered is left to enter */
  readonly done = new Promise<void>((r) => (this.closed = r))
  outcome?: RowOutcome
  unwatch?: () => void
  /** how what is typed is read (`SetOptions`) */
  options: SetOptions = {}
  /** where the playing stood when the user went elsewhere in the middle of it */
  resume?: { r: number; c: number }

  constructor(
    /** the sheet by what it is called whatever its place among the others */
    readonly sheet: string,
    /** the cell `Tab` was pressed in, and the columns of its table */
    readonly from: { r: number; c: number },
    readonly table: { name: string; c0: number; c1: number },
  ) {}

  know(outcome: RowOutcome) {
    this.outcome = outcome
    this.unwatch?.()
    this.settle()
  }

  close() {
    this.unwatch?.()
    this.settle()
    this.closed()
  }
}

/** writes cells as one entry; with `addRow`, then adds a row to the table. Resolves to that row, when there is one. */
export type Enter = (cells: CellInput[], addRow?: string) => Promise<number | undefined>

/**
 * What was gathered, entered from cell `at` on as the grid would take it: text into the cell, `Enter`, `Tab` and the
 * arrows to the next, `Ctrl+Enter` where it is, `Escape` lets the text go. Undo takes back an entry that is not written
 * yet (and Redo gives it again), so entries are written once nothing can take them back: before a row is added, and at
 * the end. Where there is none to take back, `notUndone` is called. Other commands need the grid and are left out.
 * `table`: the one whose new row `at` is in, so that `Tab` in its last cell adds the next. A copy takes the cell the
 * entries have come to (`copy`); a press on a cell moves where the entries go;
 * presses of buttons, turns and steps of the history are of a grid that is not there.
 */
export async function enterGathered(queue: Gathered[], at: { r: number; c: number }, table: { name: string; c0: number; c1: number } | undefined, enter: Enter, notUndone: () => void = () => {}, copy: (g: { copy: boolean; later: LaterCopy }, r: number, c: number) => void | Promise<void> = (g) => g.later.drop()) {
  let { r, c } = at
  /** the row of the table being filled */
  let row = table ? at.r : -1
  let start: number | null = null
  let text: string | null = null
  /** entries made, not yet written; and those Undo took from them */
  const made: CellInput[][] = []
  const undone: CellInput[][] = []
  const make = (cells: CellInput[]) => {
    made.push(cells)
    undone.length = 0
  }
  const write = async () => {
    undone.length = 0
    for (const cells of made.splice(0)) await enter(cells)
  }
  const commit = async (addRow?: string) => {
    const cells = text === null ? [] : [{ r, c, input: text }]
    text = null
    if (addRow) {
      await write()
      return enter(cells, addRow)
    }
    if (cells.length) make(cells)
    return undefined
  }
  for (const g of queue) {
    if ('text' in g) text = (text ?? '') + g.text
    else if ('paste' in g) {
      const lines = g.paste.replace(/\r\n?/g, '\n').replace(/\n$/, '')
      if (!/[\t\n]/.test(lines)) text = (text ?? '') + lines
      else {
        await commit()
        make(lines.split('\n').flatMap((line, i) => line.split('\t').map((input, j) => ({ r: r + i, c: c + j, input }))))
      }
    } else if ('pick' in g) {
      // (a cell pressed: what is typed next is for it)
      const { r: toR, c: toC, shift, add, over } = g.pick
      if (shift || add || over || toR < 0 || toC < 0) continue
      await commit()
      r = toR
      c = toC
      start = null
    } else if ('copy' in g) {
      await commit()
      await write()
      await copy(g, r, c)
    } else if ('key' in g) {
      const { key, shiftKey, altKey, ctrlKey, metaKey } = g.key
      if (ctrlKey || metaKey) {
        const letter = keyOf(g.key)
        if (key === 'Enter' && !altKey) await commit()
        else if (letter === 'z' || letter === 'y') {
          const again = letter === 'y' || shiftKey
          // (in a cell being typed in, it takes back the typing)
          if (text !== null) text = null
          else {
            const cells = (again ? undone : made).pop()
            if (cells) (again ? made : undone).push(cells)
            else if (!again) notUndone()
          }
        }
        continue
      }
      if (key === 'Enter' && text !== null && (shiftKey || altKey)) text += '\n'
      else if (key === 'Enter') {
        await commit()
        r = Math.max(0, r + (shiftKey ? -1 : 1))
        c = start ?? c
        start = null
      } else if (key === 'Tab') {
        if (!shiftKey && table && r === row && c === table.c1) {
          const added = await commit(table.name)
          if (added !== undefined) {
            r = row = added
            c = table.c0
            start = null
            continue
          }
        }
        if (!shiftKey) start ??= c
        await commit()
        c = Math.max(0, c + (shiftKey ? -1 : 1))
      } else if (key.startsWith('Arrow')) {
        await commit()
        start = null
        if (key === 'ArrowUp') r = Math.max(0, r - 1)
        if (key === 'ArrowDown') r++
        if (key === 'ArrowLeft') c = Math.max(0, c - 1)
        if (key === 'ArrowRight') c++
      } else if (key === 'Escape') text = null
      // (on a cell, it is emptied and open to type in)
      else if (key === 'Backspace') text = [...((text as string | null) ?? '')].slice(0, -1).join('')
      else if (key === 'Delete' && text === null) make([{ r, c, input: '' }])
    }
  }
  await commit()
  await write()
}
