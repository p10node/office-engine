/**
 * A block of HTML in a Markdown file is shown as an HTML file with the same content is, by its reader: what a script, a
 * style or a form would do is never done, an address that may not be followed is no link, and nothing of the source is
 * put into a page as markup. A save changes its source as that of an HTML file (see plainmerge.ts).
 */
import { paragraphOrder, type ImportPara } from '../convert'
import { importParas } from '../htmlimport'
import { readPage } from '../plain'
import { fillCells, type Filled } from './htmlcells'
import type { SourceUnits, Whole } from './held'
import type { Cells } from './tree'

export interface HtmlBlock {
  paras: ImportPara[]
  /** how many paragraphs of a document they are */
  count: number
  /** a table that goes on over blank lines */
  apart?: true
  /** there is Markdown in its cells (`paras` has the paragraphs of it) */
  filled?: Filled
}

/** what a block of HTML shows; undefined: nothing (a comment, a script, the end of an element) */
export function htmlBlock(text: string): HtmlBlock | undefined {
  const paras = importParas(readPage(text, undefined, true).paras, { levels: true, away: true })
  return paras.length ? { paras, count: paragraphOrder(paras).length } : undefined
}

/** the same of a table with Markdown in its cells; undefined: it cannot be shown as one, see `fillCells` */
export function cellsBlock(cells: Cells, al: Whole['al'], read: (text: string, al: Whole['al']) => SourceUnits): HtmlBlock | undefined {
  if (!cells.runs.length) {
    const shown = htmlBlock(cells.text)
    return shown && { ...shown, apart: true }
  }
  const filled = fillCells(cells, al, read)
  return filled && { paras: filled.all, count: filled.count, apart: true, filled }
}
