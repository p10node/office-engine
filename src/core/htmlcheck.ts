/**
 * Whether the .html file a save wrote says all the document does: the file is opened again, and the two documents are
 * compared by everything a paragraph and its characters have, not by a list of the looks a web page is known to take.
 * What a later editor learns to change is told of here until the save writes it.
 */
import { headingRun } from './convert'
import { latinLook } from './docx/scripts'
import type { Block, Inline, Paragraph, ParaStyle, RunStyle } from './docx/types'
import { rulesApart } from './markdown/rules'
import { saveMarkdown, type Lost } from './markdown/save'
import { firstWords, mergeSource, type MadeTable, type SavedHtml } from './plainmerge'
import { matchItems } from './textfile'

/** what is not of the paragraph's look: where it is from, the editor's notes, the name of its style, its mark */
const PARA = new Set(['pid', 'from', 'orig', 'runs', 'marker', 't', 'pd', 'edited', 'ver', 'caret', 'ro', 'sid', 'markSz', 'markFont', 'ilvl'])
const SPACING = new Set(['after', 'before'])

/** a font is the first family named: the rest is what stands in for it */
const value = (k: string, v: unknown) => (typeof v !== 'string' ? JSON.stringify(v) : (/font$/i.test(k) ? v.split(',')[0].replace(/["']/g, '').trim() : v).toLowerCase().replace(/^#/, ''))

/** a value without what says nothing: unset, off, the default */
function plain(o: object, skip: (k: string, v: unknown) => boolean): string {
  const out = Object.entries(o)
    .filter(([k, v]) => v !== undefined && v !== null && v !== false && v !== '' && v !== 'none' && v !== 'auto' && !skip(k, v))
    .map(([k, v]) => `${k}=${value(k, v)}`)
  return out.sort().join(';')
}

/** a paragraph's look; the side its text begins at is where it comes anyway */
const placed = (ps: ParaStyle): ParaStyle => (ps.align === (ps.bidi ? 'right' : 'left') ? { ...ps, align: undefined } : ps)

/** a run's look as a web page has it: one font and size, and one background (highlighting covers shading) */
function shownLook(s: RunStyle): RunStyle {
  const { hl, shd, ...look } = latinLook(s)
  return { ...look, hl: hl ?? shd }
}

/** what a paragraph says, and its spacing where that is its own: of an item of a list (or one that was), it is the list's */
function paragraph(p: Paragraph): Omit<Said, 'p'> {
  const h = p.ps.outline !== undefined && p.ps.outline < 6 ? p.ps.outline + 1 : 0
  const base: Record<string, unknown> = { sz: 11, font: 'calibri', ...(h ? headingRun(h) : {}) }
  const usual = (k: string, v: unknown) => k in base && value(k, base[k]) === value(k, v)
  // (by pieces: reading the end off a long text each time takes time in proportion to the text)
  const chars: string[] = []
  /** whether the last piece is a space or a line break, after which a space shows nothing */
  const atSpace = () => chars.length > 0 && /^[ \n]\{/.test(chars[chars.length - 1])
  for (const r of p.runs as Inline[]) {
    // (a comment on the words: a web page holds none)
    if ('cm' in r && r.cm?.length && !(r.t === 'text' && r.tc?.k === 'del')) chars.push('[comment]')
    if (r.t === 'text' || r.t === 'ref') {
      if (r.tc?.k === 'del' || r.s.vanish) continue
      // (a web page has one font and one size for all scripts, and what is set here is set for all of them)
      const look = plain(shownLook(r.s), usual) + (r.t === 'text' && r.href ? `>${r.href}` : '')
      // (a link's blue and line are the link's, however they are given)
      const said = r.t === 'text' && r.href ? look.replace(/(?:color=[^;>]*|u=[^;>]*);?/g, '') : look
      for (const c of r.t === 'ref' && r.math ? [`$${r.math.tex}$`] : r.text) {
        // (a line break looks like nothing)
        const drawn = c === '\n' ? '' : said
        const space = c === ' ' || c === '\u00a0' || c === '\t'
        // (a browser shows no space at an end of a line, nor a second one)
        if (space && !p.code && (!chars.length || atSpace())) continue
        if (c === '\n' && !p.code && atSpace() && chars[chars.length - 1][0] === ' ') chars.pop()
        // (and of a space's look only what is drawn without a letter)
        chars.push(space ? ` {${drawn.split(';').filter((x) => /^(?:u|strike|hl)=|^>/.test(x)).join(';')}}` : `${c}{${drawn}}`)
      }
    } else if (r.t === 'img') chars.push(`[picture ${r.alt ?? ''} ${Math.round(r.w)}x${Math.round(r.h)}${r.href ? `>${r.href}` : ''}]`)
    else chars.push(`[${r.t}]`)
  }
  if (!chars.length) return { said: '' }
  if (chars[chars.length - 1][0] === ' ') chars.pop()
  const listed = !!p.lst || p.sid === 'ListParagraph'
  // (the line kept between two tables is made thin for the layout: what is typed in it is not said to be)
  const thin = p.ps.lineRule === 'exact' && p.ps.line === 6
  /** (the line height a page is opened with) */
  const single = thin || (p.ps.lineRule === 'auto' && Math.abs((p.ps.line ?? 0) - 259 / 240) < 1e-6)
  const ps = plain(placed(p.ps), (k) => k === 'contextual' || SPACING.has(k) || (single && (k === 'line' || k === 'lineRule')) || (!!p.lst && (k === 'indL' || k === 'indFirst')))
  // (how deep a list item is)
  const rest = plain(p, (k) => PARA.has(k) || k === 'ps') + (p.ilvl ? `;level=${p.ilvl}` : '')
  // (spaces a browser would not show)
  const said = `${rest}|${ps}|${chars.join('')}`
  return { said, head: said.length - chars.join('').length, ...(p.lst === 'number' && p.marker?.num ? { num: `${p.marker.num.n} ${p.marker.num.fmt}` } : {}), ...(listed || thin ? {} : { spacing: plain(p.ps, (k) => !SPACING.has(k)) }) }
}

interface Said {
  said: string
  /** the number a numbered item has, and its kind */
  num?: string
  spacing?: string
  /** where in `said` the characters begin */
  head?: number
  p: Paragraph
}

/** the paragraphs in reading order, those of table cells with their cell; `each`: those of a cell that look alike too */
function paragraphs(blocks: Block[], each = false): Said[] {
  const out: Said[] = []
  // (a paragraph of a table is one of its cell: the row, the cell and what it spans)
  const walk = (bs: Block[], cell = '') => {
    for (const b of bs) {
      if (b.t === 'tbl') b.rows.forEach((r, y) => r.cells.forEach((c, x) => walk(c.blocks, `${cell}${y}.${x}:${c.colSpan}x${c.rowSpan}/`)))
      else if (b.t === 'p') {
        const x = paragraph(b)
        if (x.said) x.said = cell + x.said
        const last = out[out.length - 1]
        const head = x.said.slice(0, cell.length + (x.head ?? 0))
        // (a cell's paragraphs that look alike are written as its lines, and read as one paragraph with line breaks: the
        // page shows the same)
        if (!each && cell && x.said && last && last.p.pid !== b.pid && last.said.slice(0, cell.length + (last.head ?? 0)) === head) last.said += `\n{}${x.said.slice(head.length)}`
        else
        // (the parts of a paragraph on two pages share its id)
        if (last && b.pid !== undefined && last.p.pid === b.pid) last.said += x.said.slice(x.said.lastIndexOf('|') + 1)
        else if (x.said) out.push({ ...x, p: b })
      }
    }
  }
  walk(blocks)
  return out
}

/** what Markdown has no form for and its save does not name (see markdown/save.ts) */
const UNNAMED = new Set(['font', 'sz', 'line', 'before', 'after', 'pageBreakBefore', 'bidi'])

/**
 * The paragraphs of a Markdown file saved and opened again whose words are there, but not in their font, size or
 * spacing: the rest of what Markdown cannot keep its own save says.
 */
export function plainer(edited: Block[], reopened: Block[]): Paragraph[] {
  const words = (p: Paragraph) => p.runs.map((r) => ('text' in r ? r.text : '')).join('').replace(/\s+/g, ' ').trim()
  const looks = (p: Paragraph) => {
    const of = (o: object) => plain(o, (k, v) => !UNNAMED.has(k) || (k === 'sz' && v === 11))
    let out = p.lst ? '' : of(p.ps)
    let last = ''
    for (const r of p.runs) {
      if ('s' in r && 'text' in r && r.text.trim()) if (of(r.s) !== last) out += `|${(last = of(r.s))}`
      // (a picture's size and a comment on the words: Markdown has no form for them)
      if (r.t === 'img') out += `|${Math.round(r.w)}x${Math.round(r.h)}`
      if ('cm' in r && r.cm?.length) out += '|comment'
    }
    return out
  }
  const want = paragraphs(edited, true).map((x) => x.p)
  const have = paragraphs(reopened, true).map((x) => x.p)
  const m = matchItems(have.map(words), want.map(words))
  return want.filter((p, k) => m[k] >= 0 && looks(p) !== looks(have[m[k]]))
}

/**
 * The paragraphs of a saved Markdown file that do not look as the document does once it is opened again. A block of HTML
 * can say any look, so what its writer left out of one is found by everything the paragraph shows, as for an HTML file
 * (`unsaved`); `html`: the ids of those paragraphs. For the rest, see `plainer`: its save names what else it cannot keep.
 */
export function unlooked(edited: Block[], reopened: Block[], html: Set<number> = new Set()): Paragraph[] {
  const out = plainer(edited, reopened)
  if (!html.size) return out
  return [...new Set([...out, ...unsaved(rulesApart(edited), reopened).filter((p) => p.pid !== undefined && html.has(p.pid))])]
}

/** the paragraphs of `edited` that `reopened` does not have as they are */
export function unsaved(edited: Block[], reopened: Block[]): Paragraph[] {
  const want = paragraphs(edited)
  const have = paragraphs(reopened)
  const m = matchItems(
    have.map((x) => x.said),
    want.map((x) => x.said),
  )
  const spaced = (a: Said, b: Said) => a.spacing === undefined || b.spacing === undefined || a.spacing === b.spacing
  const numbered = (a: Said, b: Said) => a.num === undefined || b.num === undefined || a.num === b.num
  return want.filter((x, k) => m[k] < 0 || !spaced(x, have[m[k]]) || !numbered(x, have[m[k]])).map((x) => x.p)
}
/**
 * Where the empty lines of a document are, among the paragraphs and tables of the page: `unsaved` compares what is said,
 * and an empty line says nothing.
 */
function emptyLines(blocks: Block[]): string {
  let out = ''
  let pid: number | undefined
  for (const b of blocks) {
    if (b.t === 'tbl') out += 't'
    if (b.t !== 'p') continue
    const empty = !b.runs.some((r) => (r.t === 'text' ? r.tc?.k !== 'del' && !!r.text.trim() : true))
    // (not the thin line the layout keeps between two tables; the parts of a paragraph on two pages are one)
    if (!(empty && b.ps.lineRule === 'exact' && b.ps.line === 6) && !(b.pid !== undefined && b.pid === pid)) out += empty ? 'e' : 'x'
    pid = b.pid
  }
  // (a file that shows nothing opens as one empty paragraph)
  return out === 'e' ? '' : out
}

/**
 * `mergeSource`, checked: `reopen` opens the file written, and what it does not have as the document does is named with
 * the rest of what is lost.
 */
export async function saveHtml(source: string, blocks: Block[], table: MadeTable, images: Map<string, string>, reopen: (text: string) => Promise<Block[]>): Promise<SavedHtml> {
  // (which pictures of the file are which of the document: by the file opened again)
  const opened = /<img[\s/]/i.test(source) ? await reopen(source) : []
  const { text, lost } = mergeSource(source, blocks, table, images, opened)
  const reopened = await reopen(text)
  for (const said of firstWords(unsaved(blocks, reopened))) if (!lost.includes(said)) lost.push(said)
  // (nothing else to name: an empty line more, less, or elsewhere)
  if (!lost.length && emptyLines(blocks) !== emptyLines(reopened)) lost.push('¶')
  return { text, lost }
}

/**
 * `saveMarkdown`, checked the same way. `opened`: the document `source` opens as (undefined: it could not be read again).
 * A font, a size, a spacing that Markdown has no form for is said, and in a block of HTML any look its writer left out.
 */
export async function saveMarkdownFile(source: string, blocks: Block[], table: MadeTable, images: Map<string, string>, opened: Block[] | undefined, reopen: (text: string) => Promise<Block[]>): Promise<{ text: string; lost: Lost[] }> {
  const { text, lost, html } = saveMarkdown(source, blocks, images, table, opened)
  if (text) {
    const dropped = firstWords(unlooked(blocks, await reopen(text), html))
    for (const at of dropped) if (!lost.some((l) => at.startsWith(l.at.replace('…', '')))) lost.push({ what: 'format', at })
  }
  return { text, lost }
}
