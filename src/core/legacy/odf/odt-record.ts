/**
 * What the OpenDocument text converter notes about where things came from, for a file that is written back as .odt
 * (see `odt-write.ts`). The DOCX it makes is the document the editor works on; its paragraphs, runs, tables and
 * objects carry marks (in a namespace of their own) that say which element of content.xml they are. The marks are in
 * places every edit keeps: paragraph and run properties are copied from the source when a paragraph is written
 * again, an object's run and a point between runs are written back as they were. A DOCX with marks never leaves the
 * engine (see `unmarked`).
 */
import type { ONode } from './common'

export const OEO_NS = 'xmlns:oeo="urn:p10node:office-engine:odf-source"'

/**
 * the mark of a paragraph, run, table, row or cell: a child of its properties; `cased`: see `OdtRecord.cased`. A cell
 * made in the editor has the mark of the one it was made like, with oeo:made
 */
export const mark = (id: number, cased?: number) => `<oeo:src oeo:n="${id}"${cased === undefined ? '' : ` oeo:t="${cased}"`}/>`
/** the mark of a paragraph the file does not have (between two tables, at the end of a cell…) */
export const SYNTH = mark(0)
export const SYNTH_PPR = `<w:pPr>${SYNTH}</w:pPr>`

/** run properties with a mark */
export const markRPr = (rPr: string, id: number, cased?: number) => (rPr ? rPr.slice(0, -'</w:rPr>'.length) : '<w:rPr>') + mark(id, cased) + '</w:rPr>'

/** main part XML without the marks, nor the points between runs that are only that */
export const unmarked = (xml: string): string =>
  xml
    .replace(/<(?:[^<>"']|"[^"]*"|'[^']*')*>/g, (tag) =>
      !tag.includes('oeo') ? tag : /^<(?:oeo:src|w:perm(?:Start|End) w:id="0" oeo:n=)/.test(tag) ? '' : tag.replace(/\s(?:oeo:n|xmlns:oeo)="[^"]*"/g, ''),
    )
    .replace(/<w:((?:p|r|tr)Pr)><\/w:\1>/g, '')

/** letters whose case their style changes (`changeCase`): in the file, and as they are shown */
export interface Cased {
  text: string
  shown: string
  transform: string
}

/** a word cut where its letters begin or cease to be shown in another case (whole when some became two, as İ does) */
export function casePieces(word: string, shown: string): { text: string; shown: string }[] {
  const [a, b] = [[...word], [...shown]]
  if (a.length !== b.length) return [{ text: word, shown }]
  const out: { text: string; shown: string }[] = []
  a.forEach((c, i) => {
    const last = out[out.length - 1]
    if (last && (last.text === last.shown) === (c === b[i])) {
      last.text += c
      last.shown += b[i]
    } else out.push({ text: c, shown: b[i] })
  })
  return out
}

export class OdtRecord {
  /** the elements marked, by id (from 1) */
  readonly nodes: (ONode | undefined)[] = [undefined]
  private ids = new Map<ONode, number>()
  /** inline element → the inline element around it (0: the paragraph) */
  readonly around = new Map<number, number>()
  /** elements kept or dropped as a whole: fields and what else shows text the file does not let edit in place */
  readonly whole = new Set<number>()
  /** text:a elements that became links */
  readonly links = new Set<number>()
  /** drawings of the body itself (anchored to a page), shown with the paragraph after them */
  readonly loose = new Set<number>()
  /** the drawings a group (draw:g, draw:a) is shown as, one run each, in order */
  readonly parts = new Map<number, ONode[]>()
  /** some text is nested deeper than it is read: a paragraph written again would lose it */
  deep = false
  /** the comments (w:id: their index) */
  readonly comments: { start: number; end?: number }[] = []
  /** the letters shown in another case than the file has them, one run for those that follow each other in a word */
  readonly cased: Cased[] = []
  /** the words, as shown, whose style decides on their letters' case (`changeCase`) */
  readonly turned = new Set<string>()

  id(n: ONode): number {
    let id = this.ids.get(n)
    if (id === undefined) {
      id = this.nodes.push(n) - 1
      this.ids.set(n, id)
    }
    return id
  }

  /** the id of an element if it was marked */
  known(n: ONode): number | undefined {
    return this.ids.get(n)
  }

  inside(n: ONode, around: number, whole = false): number {
    const id = this.id(n)
    this.around.set(id, around)
    if (whole) this.whole.add(id)
    return id
  }

  link(n: ONode): number {
    const id = this.id(n)
    this.links.add(id)
    return id
  }
}
