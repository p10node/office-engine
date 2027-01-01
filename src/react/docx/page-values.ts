/**
 * Headers and footers as a page of the view shows them: the fields only the pages know (`core/docx/page-values.ts`)
 * worked out for it. The body keeps the stored results on screen, where offsets in its text are what is edited.
 */
import { eachStyled, mapParagraphs, pageObjects, pageValue, type PageAt, type StyledPages } from '../../core/docx/page-values'
import { noteNumbers, numbered, type NoteNumbers } from '../../core/docx/note-numbers'
import type { Block, DocxMeta, Paragraph, SectExtra, TableCell } from '../../core/docx/types'
import { pageAt, pagesOf, pieceOf, type Lines, type PageSlice } from './paginate'
import type { RowBreak, RowUnits } from './rowcut'
import { drawnAs } from './walk'

/** the page that row of the table at block `bi` begins on; -1: it is on none yet */
function rowPage(pages: PageSlice[], bi: number, row: number): number {
  let [page, last] = pagesOf(pages, bi)
  while (page >= 0 && page < last && row >= (pieceOf(pages[page], bi).to ?? Infinity)) page++
  return page
}

/** a place in a row of a table: offset `o` of block `cp` of cell `ci`; of a table there `o` is its row, and `in` the place in that */
export interface InRow {
  ci: number
  cp: number
  o: number
  in?: InRow
}

/** whether what is at `at` in a row stands below the break `brk` of that row (`row`: as measured) */
function belowBreak(at: InRow, brk: RowBreak, row: RowUnits | undefined): boolean {
  const cur = brk.cur[at.ci]
  if (!cur || at.cp !== cur.b) return !cur || at.cp > cur.b
  const x = row?.cells[at.ci]?.blocks[at.cp]
  if (at.in && cur.row && at.o === cur.l) return belowBreak(at.in, cur.row, x?.rows?.[cur.l])
  // (where a line starts that is not read yet: the start of the paragraph is above it)
  return at.o >= (at.in ? cur.l : cur.l ? (x?.at?.[cur.l] ?? (at.o ? 0 : Infinity)) : 0)
}

/** The page that shows `at` in row `ri` of the table at block `bi`: a row the page end cuts goes on on the next one. -1: the table is on none yet. */
export function cellPage(pages: PageSlice[], bi: number, ri: number, at: InRow, lines: Lines | undefined): number {
  const [first, last] = pagesOf(pages, bi)
  for (let pi = last; pi > first; pi--) {
    const { from, fromRow } = pieceOf(pages[pi], bi)
    if (ri > from || (ri === from && (!fromRow || belowBreak(at, fromRow, lines?.rows?.[ri])))) return pi
  }
  return first
}

/** whether `p` is block `b`, or in it: a cell of a table, a text box */
const holds = (b: Block, p: Paragraph, depth = 0): boolean =>
  b === p ||
  (depth < 12 &&
    (b.t === 'p'
      ? b.runs.some((r) => r.t === 'box' && r.blocks.some((x) => holds(x, p, depth + 1)))
      : b.t === 'tbl' && b.rows.some((r) => r.cells.some((c) => c.blocks.some((x) => holds(x, p, depth + 1))))))

/** where offset `o` of paragraph `p` is in a row with these cells; undefined: it is not in them */
function placeIn(cells: TableCell[], p: Paragraph, o: number, depth = 0): InRow | undefined {
  for (const [ci, c] of cells.entries())
    for (const [cp, b] of c.blocks.entries()) {
      if (b.t !== 'tbl') {
        // (what is in a text box stands where the paragraph around it begins)
        if (holds(b, p)) return { ci, cp, o: b === p ? o : 0 }
        continue
      }
      for (let r = 0; r < b.rows.length && depth < 12; r++) {
        const at = placeIn(b.rows[r].cells, p, o, depth + 1)
        if (at) return { ci, cp, o: r, in: at }
      }
    }
  return undefined
}

/** `cellPage` for offset `o` of paragraph `p`, which is somewhere in row `ri` of `table` */
function pageInRow(pages: PageSlice[], bi: number, ri: number, p: Paragraph, o: number, table: Block, lines: Lines | undefined): number {
  const [first, last] = pagesOf(pages, bi)
  // (a row on one page only: no need to look for the paragraph)
  if (first === last || table.t !== 'tbl') return first
  if (!pages.slice(first + 1, last + 1).some((page) => pieceOf(page, bi).fromRow && pieceOf(page, bi).from === ri)) return rowPage(pages, bi, ri)
  const at = placeIn(table.rows[ri].cells, p, o)
  return at ? cellPage(pages, bi, ri, at, lines) : rowPage(pages, bi, ri)
}

/** the numbers the notes show on the pages laid out (see `noteNumbers`); pages count from 0 */
export function notesOnPages(blocks: Block[], sections: readonly { end: number; sx?: SectExtra }[], settings: DocxMeta['notePr'], pages: PageSlice[], lines: WeakMap<Block, Lines>): NoteNumbers | undefined {
  return noteNumbers(blocks, sections, settings, (_key, bi, row, p, offset) => {
    const b = blocks[bi]
    // (a reference in a text box stands where the paragraph around it does)
    const page = b.t === 'tbl' ? pageInRow(pages, bi, row, p, offset, b, lines.get(b)) : b === p ? pageAt(pages, bi, offset, lines.get(b)) : pagesOf(pages, bi)[0]
    return page < 0 ? undefined : page
  })
}

/** block `b` of the body as the page shows it: with the notes' numbers */
export const numberedBlock = (b: Block, n: NoteNumbers): Block => numbered([b], n, { copied: drawnAs })[0]

/** where the paragraphs of the styles `wanted` begin, on the pages laid out */
export function styledOnPages(blocks: Block[], wanted: ReadonlySet<string>, pages: PageSlice[], lines: WeakMap<Block, Lines>): StyledPages {
  const out: StyledPages = new Map()
  if (!wanted.size) return out
  eachStyled(blocks, wanted, (id, s, bi, row, p) => {
    const b = blocks[bi]
    const page = b.t === 'tbl' ? pageInRow(pages, bi, row, p, 0, b, lines.get(b)) : pagesOf(pages, bi)[0]
    if (page < 0) return
    let list = out.get(id)
    if (!list) out.set(id, (list = []))
    list.push({ page, s })
  })
  return out
}

/**
 * A header or footer part with its page fields as `at` has them, the same list where it has none. Each is one object,
 * for the finder too (no `at`: the stored results), which so finds nothing in what another page shows otherwise.
 */
export function pageBlocks(part: Block[], at?: PageAt): Block[] {
  return mapParagraphs(part, (p, was) => {
    const now = pageObjects(p, (code) => at && pageValue(code, at))
    if (now !== was) drawnAs(now, was)
    return now
  })
}
