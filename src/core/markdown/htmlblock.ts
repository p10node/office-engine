/**
 * A block of HTML in a Markdown file is shown as an HTML file with the same content is, by its reader: what a script, a
 * style or a form would do is never done, an address that may not be followed is no link, and nothing of the source is
 * put into a page as markup. A save changes its source as that of an HTML file (see plainmerge.ts).
 */
import { paragraphOrder, type ImportPara } from '../convert'
import { importParas } from '../htmlimport'
import { readPage } from '../plain'

export interface HtmlBlock {
  paras: ImportPara[]
  /** how many paragraphs of a document they are */
  count: number
  /** it was read otherwise before (see `OpenResult.misnested`) */
  misnested?: true
}

/** what a block of HTML shows; undefined: nothing (a comment, a script, the end of an element) */
export function htmlBlock(text: string): HtmlBlock | undefined {
  const { root, paras: read } = readPage(text, undefined, true)
  const paras = importParas(read, { levels: true, away: true })
  return paras.length ? { paras, count: paragraphOrder(paras).length, ...(root.misnested ? { misnested: true } : {}) } : undefined
}
