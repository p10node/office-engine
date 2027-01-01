/**
 * A table of HTML in a Markdown file with Markdown in its cells (see `Cells` of tree.ts), which a page shows as one
 * table. Its HTML is read as any block of HTML is, with a paragraph of one word in the place of each stretch of Markdown
 * (its number between two signs no text has); the paragraphs of the Markdown then take the place of that one. A save goes
 * the same way back: the HTML is changed as an HTML file is, the numbers going where the paragraphs went, and each
 * stretch is written as the Markdown file it is by itself (see cellsave.ts).
 */
import { paragraphOrder, type ImportPara } from '../convert'
import { importParas } from '../htmlimport'
import { readPage, unitParas } from '../plain'
import type { SourceUnits, Whole } from './held'
import type { Cells } from './tree'

/** the lines of a stretch of Markdown in a block of HTML */
export interface Part {
  text: string
  /** it stands right under the line above it, or over the one below it, with no blank line between */
  above?: string
  below?: string
  /** and on the same line */
  begins?: true
  ends?: true
}

/** a stretch that shows something */
export interface Stretch {
  /** its number: which of the block's parts it is */
  n: number
  /** how the cell aligns it, which its paragraphs do not say themselves */
  al?: 'left' | 'center' | 'right' | 'justify'
  /** and how its paragraphs are, by that or by what is around the block ('': as they come) */
  alone: Whole['al']
  /** read as a file of its own (its paragraphs numbered from 1) */
  read: SourceUnits
  /** the paragraph it stands as in the HTML */
  as: ImportPara
  paras: ImportPara[]
  /** the paragraphs of the block that are its: the first, counted from 0, and how many */
  at: number
  count: number
  /** which of its paragraphs stand in a table of it */
  inTable: Uint8Array
}

export interface Filled {
  /** the block with a number in the place of each stretch */
  html: string
  paras: ImportPara[]
  parts: Part[]
  stretches: Stretch[]
  /** the paragraphs of the block, those of the stretches in their places, and how many of a document they are */
  all: ImportPara[]
  count: number
  /** its paragraphs, in the order of the document, without those of the stretches, by their place in the block (from 0) */
  own: Map<number, number>
}

const [OPEN, CLOSE] = ['\uE000', '\uE001']
export const MARKED = /\uE000(\d+)\uE001/

export const marked = (n: number) => `${OPEN}${n}${CLOSE}`

/** what stands for a stretch in the HTML; one that shows nothing is a comment, which stands anywhere */
const standIn = (n: number, silent: boolean) => (silent ? `<!--${marked(n)}-->` : `<p>${marked(n)}</p>`)

/** the number the paragraph is of, when it is that of a stretch */
const numberOf = (p: ImportPara): number | undefined => {
  const m = p.runs.length === 1 ? MARKED.exec(p.runs[0].text) : null
  return m && m[0] === p.runs[0].text ? Number(m[1]) : undefined
}

const blank = (line: string | undefined) => line === undefined || !/[^ \t]/.test(line)

/**
 * The block of HTML `of` with its stretches of Markdown; `read` reads one, `al` is how what is around aligns the block.
 * Undefined: not all of them are shown by it (one stands in a table that is hidden), or it shows nothing.
 */
export function fillCells(of: Cells, al: Whole['al'], read: (text: string, al: Whole['al']) => SourceUnits): Filled | undefined {
  const { lines, runs } = of
  if (lines.some((l) => l.includes(OPEN))) return undefined
  const parts = runs.map(({ from, to, begins, ends }): Part => ({
    text: lines.slice(from, to + 1).join('\n'),
    // (a table in a cell begins behind its indentation)
    ...(blank(lines[from - 1]) && !begins ? {} : { above: lines[from - 1] }),
    ...(blank(lines[to + 1]) ? {} : { below: lines[to + 1] }),
    ...(begins ? { begins } : {}),
    ...(ends ? { ends } : {}),
  }))
  const silent = runs.map((r) => r.silent)
  const made = new Map<number, Pick<Stretch, 'read' | 'paras' | 'alone'>>()
  for (;;) {
    const out: string[] = []
    let next = 0
    runs.forEach((r, n) => {
      out.push(...lines.slice(next, r.from), standIn(n, silent[n]))
      next = r.to + 1
    })
    out.push(...lines.slice(next))
    const html = out.join('\n')
    const paras = importParas(readPage(html, undefined, true).paras, { levels: true, away: true })
    const shown = numbered(paras)
    if (!paras.length || shown.length !== silent.filter((x) => !x).length) return undefined
    for (const [n, as] of shown) {
      if (made.has(n)) continue
      const side = as.align ?? al
      const alone = side === 'left' ? '' : side
      const units = read(parts[n].text, alone)
      const own = unitParas(units.units, units.notes.map(() => []))
      made.set(n, { read: units, paras: own, alone })
      // (an empty quote: read once more without it)
      if (!own.length) silent[n] = true
    }
    if (shown.some(([n]) => silent[n])) continue
    const stretches = shown.map(([n, as]): Stretch => ({ n, ...made.get(n)!, as, at: 0, count: 0, inTable: new Uint8Array(0), ...(as.align ? { al: as.align } : {}) }))
    const filled: Filled = { html, paras, parts, stretches, all: [], count: 0, own: new Map() }
    return place(filled) ? filled : undefined
  }
}

/** the paragraphs that stand for stretches, with their numbers */
function numbered(paras: ImportPara[], out: [number, ImportPara][] = []): [number, ImportPara][] {
  for (const p of paras) {
    if (p.table) for (const row of p.table.rows) for (const cell of row) numbered(cell.paras, out)
    else {
      const n = numberOf(p)
      if (n !== undefined) out.push([n, p])
    }
  }
  return out
}

/** the paragraphs of the block, those of its stretches in their places; `of`: the paragraphs of one */
export function filledParas({ paras, stretches }: Filled, of: (s: Stretch) => ImportPara[] = (s) => s.paras): ImportPara[] {
  const by = new Map(stretches.map((s) => [s.n, s]))
  const fill = (list: ImportPara[]): ImportPara[] =>
    list.flatMap((p) => {
      if (p.table) return [{ ...p, table: { ...p.table, rows: p.table.rows.map((r) => r.map((c) => ({ ...c, paras: fill(c.paras) }))) } }]
      const n = numberOf(p)
      return n === undefined ? [p] : of(by.get(n)!)
    })
  return fill(paras)
}

/** finds where the paragraphs of the stretches are among those of the block, and which are the block's own */
function place(f: Filled): boolean {
  f.all = filledParas(f)
  const all = paragraphOrder(f.all)
  f.count = all.length
  const where = new Map<ImportPara, number>()
  all.forEach((p, k) => p && where.set(p, k))
  const taken = new Uint8Array(all.length)
  for (const s of f.stretches) {
    const mine = paragraphOrder(s.paras)
    const first = mine.findIndex((p) => p)
    const k = first < 0 ? undefined : where.get(mine[first]!)
    if (k === undefined) return false
    s.at = k - first
    s.count = mine.length
    // (behind a table at the end of a cell, or before another one, stands an empty line: it is of the Markdown)
    if (s.paras[s.paras.length - 1].table && s.at + s.count < all.length && !all[s.at + s.count]) s.count++
    for (let i = s.at; i < s.at + s.count; i++) taken[i] = 1
    s.inTable = new Uint8Array(s.count)
    let i = 0
    for (const p of s.paras) {
      if (p.table) {
        // (with the empty lines behind tables in its cells, and not with the one behind itself)
        const inside = paragraphOrder([p]).length
        s.inTable.fill(1, i, i + inside)
        i += inside
        if (i < s.count && !all[s.at + i]) i++
      } else i++
    }
  }
  // the others, in the order they have in the HTML
  const own = paragraphOrder(f.paras).flatMap((p, k) => (p && numberOf(p) !== undefined ? [] : [k]))
  let n = 0
  for (let k = 0; k < all.length; k++) if (!taken[k]) f.own.set(k, own[n++])
  return n === own.length
}
