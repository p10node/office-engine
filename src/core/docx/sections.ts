/**
 * Which section a page belongs to, what it shows from it and what number it has: one rule, for the pages of a PDF
 * (`layout/flow.ts`) and those of the view (`react/docx`).
 */
import { gone } from './hidden'
import { formatNumber } from './numbering'
import type { Block, DocxMeta, LineNumbers, PageSetup, SectExtra, Paragraph } from './types'

export interface Section {
  /** the section's blocks end before this one: the break that ends it, else the end of the document */
  end: number
  page: PageSetup
  sx?: SectExtra
  /** how it starts after the one before: 'nextPage', 'continuous', 'evenPage', 'oddPage', 'nextColumn' */
  kind: string
  /** header / footer ids in effect (those a section does not set are the section before's) */
  hf: SectExtra['hf']
}

/**
 * The sections of a document: one for each break, then the body's own (`meta`), which has no blocks when the document
 * ends with a break and is left out then. A break's setup is its block's, unless a change made here has it otherwise
 * (`meta.sects`, by the paragraph of the file the break is from). Headers and footers that the first section had from
 * breaks deleted before it stay its (`meta.sectHf`; a save writes them to it).
 */
export function sectionsOf(blocks: Block[], meta: Pick<DocxMeta, 'page' | 'sx' | 'sectKind' | 'sects' | 'sectHf'>): Section[] {
  const out: Section[] = []
  let start = 0
  let hf: SectExtra['hf'] = {}
  if (meta.sectHf) {
    const first = blocks.find((b) => b.t === 'sect')?.from
    const gone = first === undefined ? meta.sectHf.length : meta.sectHf.findIndex((s) => s.from === first)
    for (let i = 0; i < gone; i++) hf = { ...hf, ...meta.sectHf[i].hf }
  }
  const push = (end: number, page: PageSetup, sx: SectExtra | undefined, kind: string) => {
    hf = { ...hf, ...sx?.hf }
    out.push({ end, page, sx, kind, hf })
    start = end + 1
  }
  // (a plain loop: the view does this again with every change of a long document)
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i]
    if (b.t !== 'sect') continue
    const now = b.from === undefined ? undefined : meta.sects?.get(b.from)
    push(i, now?.page ?? b.page, now?.sx ?? b.sx, b.kind)
  }
  if (blocks.length > start || !out.length) push(blocks.length, meta.page, meta.sx, meta.sectKind ?? 'nextPage')
  return out
}

/** the text columns of a page of this setup: where each starts (from the left margin) and how wide it is, pt */
export function columnsIn(page: PageSetup): { x: number; w: number }[] {
  if (page.colOwn) {
    let x = 0
    return page.colOwn.map(([w, gap]) => ({ x: (x += w + gap) - w - gap, w }))
  }
  const n = page.cols && page.cols > 1 ? page.cols : 1
  const gap = n > 1 ? (page.colGap ?? 36) : 0
  const w = (page.w - page.ml - page.mr - gap * (n - 1)) / n
  return Array.from({ length: n }, (_, k) => ({ x: k * (w + gap), w }))
}

/** a continuous section goes on on the page only when its paper is the same */
export const samePaper = (a: PageSetup, b: PageSetup) => a.w === b.w && a.h === b.h

/**
 * The setup of page `number` with the margins its text is set in: the gutter is part of the margin on its side, and on
 * an even page of a document with facing pages left and right are exchanged. The text is as wide on every page.
 */
export function sidesOf(page: PageSetup, number = 1): PageSetup {
  if (!page.gutter && !page.mirror) return page
  const top = page.gutterAt === 'top'
  // (a gutter that leaves no room for text counts as far as it does)
  const room = top ? page.h - page.mt - page.mb : page.w - page.ml - page.mr
  const g = Math.max(0, Math.min(page.gutter ?? 0, room - 72))
  const inner = page.ml + (page.gutterAt ? 0 : g)
  const outer = page.mr + (page.gutterAt === 'right' ? g : 0)
  const turned = page.mirror && number % 2 === 0
  return { ...page, gutter: undefined, mt: page.mt + (top ? g : 0), ...(top && page.fixedTop !== undefined ? { fixedTop: page.fixedTop + g } : {}), ml: turned ? outer : inner, mr: turned ? inner : outer }
}

/** whether the header (`foot`: the footer) moves the text when it reaches past the margin: not where the margin is an exact one */
export const movesText = (page: PageSetup, foot = false) => (foot ? page.fixedBottom !== page.mb : page.fixedTop !== page.mt)

/** the least room a tall header and footer leave the text (px): a line of it, on the page (over the header, where that is as tall as the page) */
export const LEAST_TEXT = 24
const LEAST_PT = LEAST_TEXT * 0.75

/**
 * The margins above and below the text of a page (pt) whose header and footer are `header` and `footer` high (pt): one
 * that reaches past its margin moves the text.
 */
export function textArea(page: PageSetup, header: number, footer: number): { mt: number; mb: number } {
  const most = (own: number, asked: number, other: number) => Math.max(own, Math.min(asked, page.h - other - LEAST_PT))
  const mt = header && movesText(page) ? most(page.mt, page.header + header, page.mb) : page.mt
  return { mt, mb: footer && movesText(page, true) ? most(page.mb, page.footer + footer, mt) : page.mb }
}

/** the header and footer a page shows: its section's first, even or default ones */
export type HFPageKind = 'first' | 'even' | 'default'

export interface PageNumbering {
  /** the section the page began in */
  sec: number
  /** its index among that section's pages */
  inSection: number
  /** its number as shown */
  number: number
  hfKind: HFPageKind
  /** left empty before the section that begins on the page after it (`pageLeftOut`) */
  blank?: boolean
}

/**
 * The numbering of the page after `prev` (none: the first page), which begins in section `sec`. After a blank page the
 * number goes on, and the section begins: this is its first page, with the first page's header.
 */
export function numberPage(prev: PageNumbering | undefined, sec: number, sx: Pick<SectExtra, 'titlePg' | 'pgStart'> | undefined, evenOdd: boolean | undefined): PageNumbering {
  const first = !prev || prev.sec !== sec
  const inSection = first || prev.blank ? 0 : prev.inSection + 1
  const number = first && sx?.pgStart !== undefined ? sx.pgStart : (prev?.number ?? 0) + 1
  const hfKind = inSection === 0 && sx?.titlePg ? 'first' : evenOdd && number % 2 === 0 ? 'even' : 'default'
  return { sec, inSection, number, hfKind }
}

/** the parity of the number a section's first page is to have ('evenPage', 'oddPage') */
const parityOf = (kind: string) => (kind === 'evenPage' ? 0 : kind === 'oddPage' ? 1 : undefined)

/**
 * The page left empty, and counted, between `prev` and the first page of section `s` (its index `sec`), which begins on a
 * page of its own; undefined: none. A section on an even or odd page has its place in the numbering. Where even and odd
 * pages are the two sides of a sheet (headers of their own, or facing pages), two odd ones, or two even ones, have an
 * empty one between them: a section whose numbers start again at 1 after page i.
 */
export function pageLeftOut(prev: PageNumbering | undefined, sec: number, s: Pick<Section, 'kind' | 'sx' | 'page'>, evenOdd: boolean | undefined): PageNumbering | undefined {
  if (!prev || prev.sec === sec) return undefined
  const page = numberPage(prev, sec, s.sx, evenOdd)
  const want = parityOf(s.kind)
  if (want !== undefined && page.number % 2 !== want) return { ...page, blank: true }
  // (a column break is no new page)
  const sides = (evenOdd || s.page.mirror) && s.kind !== 'nextColumn'
  // (the section has the number it starts at: that of the empty page is the one before)
  return sides && (page.number - prev.number) % 2 === 0 ? { ...page, number: page.number - 1, blank: true } : undefined
}

/** the header's and the footer's key in `SectExtra.hf` for each kind of page */
export const HF_OF = {
  first: ['firstHeader', 'firstFooter'],
  even: ['evenHeader', 'evenFooter'],
  default: ['header', 'footer'],
} as const

/** the number format a field's switch asks for, else the section's */
export function numFormat(instr: string | undefined, fmt: string | undefined): string {
  const m = /\\\*\s*(\w+)/.exec(instr ?? '')
  const sw = m?.[1]
  if (sw) {
    if (sw === 'roman') return 'lowerRoman'
    if (sw === 'ROMAN' || sw === 'Roman') return 'upperRoman'
    if (sw === 'alphabetic') return 'lowerLetter'
    if (sw === 'ALPHABETIC' || sw === 'Alphabetic') return 'upperLetter'
    if (/^arabicdash$/i.test(sw)) return 'numberInDash'
    if (/^arabic$/i.test(sw)) return 'decimal'
    if (/^cardtext$/i.test(sw)) return 'cardinalText'
    if (/^ordtext$/i.test(sw)) return 'ordinalText'
    if (/^ordinal$/i.test(sw)) return 'ordinal'
  }
  return fmt ?? 'decimal'
}

export function pageNumber(n: number, fmt: string): string {
  if (fmt === 'numberInDash') return `- ${n} -`
  if (fmt === 'decimal' || n <= 0) return String(n)
  return formatNumber(n, fmt)
}

/** a NUMPAGES field that counts its section's pages only (SECTIONPAGES is one whose instruction says so) */
export const isSectionPages = (instr: string | undefined) => /^SECTIONPAGES\b/i.test(instr ?? '')

/**
 * The paragraph is nothing but the mark left behind a page break of the body, which takes no line of the new page: in
 * the view and in the PDF alike, from what it holds now (not the half without the break that a split of it makes)
 */
export const markOnly = (p: Paragraph): boolean => !!p.mark && !!p.pb && !p.runs.length && !p.marker

/** whether block `i` of the body is an empty paragraph that ends a section: Word begins no page for the line it may have */
export const endsEmpty = (blocks: readonly Block[], i: number): boolean => {
  const p = blocks[i]
  return p?.t === 'p' && !p.runs.length && blocks[i + 1]?.t === 'sect'
}

/**
 * Whether such a paragraph only carries the break: it has no line, no number, no border and no space of its own then. Not
 * where it is all the text of its section, nor after a floating table or a drop cap (which go with it), nor, from Word 2013 on
 * (`DocxMeta.modern`), after any table.
 */
export const flatEnd = (blocks: readonly Block[], i: number, modern: boolean | undefined): boolean => {
  // (the mark behind a column break has its line)
  if (!endsEmpty(blocks, i) || (blocks[i] as Paragraph).br?.col) return false
  let j = i - 1
  while (j >= 0 && gone(blocks, j)) j--
  const prev = blocks[j]
  // (after a hidden paragraph it has its line: from Word 2013 on always, before that where a page break comes before them)
  if ((j < i - 1 || (blocks[i] as Paragraph).behind) && (modern || (prev?.t === 'p' && markOnly(prev)))) return false
  return (prev?.t === 'p' && !prev.ps.cap) || (prev?.t === 'tbl' && !prev.fl && !modern)
}

/** the count of the numbered lines: the last number given, and the page and section it is of */
export interface LineCount {
  n: number
  page?: unknown
  sec?: number
}

/** whether the lines of a paragraph are counted where its section numbers its lines */
export const countsLines = (p: Paragraph): boolean => !p.ps.noLineNumbers && !markOnly(p)

/** counts one more line, in section `sec` on `page`: its number, or undefined where the section does not show it */
export function countLine(c: LineCount, ln: LineNumbers, page: unknown, sec: number): number | undefined {
  const again = c.page === undefined || (ln.restart === 'newPage' && c.page !== page) || (ln.restart === 'newSection' && c.sec !== sec)
  c.n = again ? ln.first : c.n + 1
  c.page = page
  c.sec = sec
  return c.n % ln.by === 0 ? c.n : undefined
}

/** from the text to the numbers of its lines, pt: Word leaves less where the text has columns */
export const lineNumberGap = (ln: LineNumbers, cols: number): number => ln.distance ?? (cols > 1 ? 9.35 : 18)

/** where a page's text begins below its top margin (`free`: what it leaves of the height), by its section */
export const dropOf = (sx: Pick<SectExtra, 'vAlign'> | undefined, free: number): number => (free <= 0 ? 0 : sx?.vAlign === 'center' ? free / 2 : sx?.vAlign === 'bottom' ? free : 0)

/** the box the lines around a page are drawn on (left, top, right, bottom, pt), when it has any */
export function borderBox(sx: Pick<SectExtra, 'borders'> | undefined, at: Pick<PageNumbering, 'inSection' | 'blank'>, s: Pick<PageSetup, 'w' | 'h' | 'ml' | 'mr' | 'mt' | 'mb'>): [number, number, number, number] | undefined {
  const b = sx?.borders
  if (!b || at.blank || (b.display === 'firstPage' && at.inSection > 0) || (b.display === 'notFirstPage' && at.inSection === 0)) return undefined
  const [t, r, bt, l] = b.space
  return b.from === 'page' ? [l, t, s.w - r, s.h - bt] : [s.ml - l, s.mt - t, s.w - s.mr + r, s.h - s.mb + bt]
}
