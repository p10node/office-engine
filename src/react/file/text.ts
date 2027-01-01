import { cleanAlt, refusedAddress } from '../../core/docx/away'
import { groupPictures } from '../../core/docx/shapes'
import { destination } from '../../core/markdown/escape'
import { titleIn } from '../../core/markdown/titles'
import { isPageRun } from '../../core/docx/page-values'
import { shownBlocks } from '../../core/docx/hidden'
import { own } from '../../core/dict'
import { autoInk, cssColor, runFill, WHITE_INK } from '../../core/color'
import { awayWords, webAddress } from '../../core/docx/away'
import { slantedBy } from '../../core/docx/marks'
import { wholeLook } from '../../core/docx/scripts'
import { noteKey, type Block, type DocxMeta, type Inline, type NoteRef, type Paragraph, type RunStyle, type Table, type TableCell, type TableRow } from '../../core/docx/types'
import { plainLine } from '../../core/docx/border-lines'
import { joinedAt } from '../../core/docx/borders'
import { withoutHidden } from '../../core/docx/table-look'
import { findMath, mathSource } from '../../core/math/scan'
import { texMathml } from '../../core/math/tex'
import { codeText, dirSaid, type MadeTable } from '../../core/plainmerge'
import type { SlideEl, SlideModel, TextBody } from '../../core/pptx/types'
import { safeHref } from '../../core/url'
import { headerRows, headingLevel, listItem, ListLevels, type ListItem } from '../../core/docx/structure'
import { slug } from '../docx/anchors'
import { live } from '../docx/rows'
import { gapsOf } from '../docx/tables'
import { resolveMarks } from '../docx/track'
import { headerFooters, type Notes } from '../docx/walk'

// ---------------------------------------------------------------- DOCX

/**
 * What a download of the whole document reads besides the body: the headers and footers of `meta` and the notes.
 * (Not what is copied, nor what a Markdown or HTML file is saved as: those are the body.)
 */
export interface Around {
  meta: DocxMeta | null
  notes: Notes
}

/** the notes a download comes to a reference of, in that order, each with the label it is listed by */
class Cited {
  readonly list: { label: string; blocks: Block[] }[] = []
  private labels = new Map<string, string>()
  constructor(
    private notes: Notes,
    /** the label of the `n`th note of its kind cited, referred to as `r` */
    private name: (kind: NoteRef[0], n: number, r: Inline & { t: 'ref' }) => string,
  ) {}

  private count = { foot: 0, end: 0 }

  /** the label of the note `r` refers to; undefined: it refers to none that is there */
  of(r: Inline): string | undefined {
    if (r.t !== 'ref' || !r.note) return undefined
    const [kind, id] = r.note
    let label = this.labels.get(noteKey(r.note))
    const blocks = this.notes[kind].get(id)
    if (label === undefined && blocks) {
      this.labels.set(noteKey(r.note), (label = this.name(kind, ++this.count[kind], r)))
      this.list.push({ label, blocks: shownBlocks(blocks) })
    }
    return label
  }
}

/** the text of a run; guide text over it (furigana, pinyin) is after it in parentheses, as Word writes it to a text file */
const read = (r: Extract<Inline, { t: 'text' | 'ref' }>) => (r.t === 'ref' && r.ruby ? `${r.text}(${r.ruby.text})` : r.text)

/** text as it reads with its tracked changes accepted: deleted text is left out; a TeX formula is its source, a field its result */
const plain = (runs: Inline[], cited?: Cited) =>
  runs
    .map((r) => {
      if (r.t === 'field') return r.s.vanish || r.tc?.k === 'del' ? '' : (r.result ?? '')
      if (r.t === 'img') return r.away !== undefined && r.tc?.k !== 'del' ? awayWords({ alt: r.alt, away: r.away }) : ''
      if ((r.t !== 'text' && r.t !== 'ref') || r.s.vanish || r.tc?.k === 'del') return ''
      if (r.t === 'ref' && r.math) return mathSource(r.math)
      const note = cited?.of(r)
      // (a note with a mark of its own: the mark is the text after its reference)
      return note === undefined || (r.t === 'ref' && r.own !== undefined) ? read(r) : `[${note}]`
    })
    .join('')

/** the runs of a header line without what stands between its tabs beside a page's number: "Report⇥⇥Page 3" is "Report" */
function unpaged(runs: Inline[]): Inline[] {
  // (a page number, or a field worked out from one or from what the page holds)
  const paged = (r: Inline) => r.t === 'field' || isPageRun(r)
  if (!runs.some(paged)) return runs
  const parts: Inline[][] = [[]]
  for (const r of runs) {
    if ((r.t !== 'text' && r.t !== 'ref') || !r.text.includes('\t')) parts[parts.length - 1].push(r)
    else
      r.text.split('\t').forEach((text, i) => {
        if (i) parts.push([])
        if (text) parts[parts.length - 1].push({ ...r, text })
      })
  }
  const kept = parts.map((part) => (part.some(paged) ? part.filter((r) => r.t === 'box') : part)).filter((part) => part.length)
  return kept.flatMap((part, i) => (i ? [{ t: 'text', text: '\t', s: {} } as Inline, ...part] : part))
}

/**
 * A header or footer as it is written once. What stands with a page's number or their count goes, up to the next tab (its
 * text boxes stay): what the file has for them is true of one page at most.
 */
const unnumbered = (blocks: Block[]): Block[] =>
  blocks.map((b) => {
    if (b.t === 'tbl') return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: unnumbered(c.blocks) })) })) }
    if (b.t !== 'p') return b
    const runs = unpaged(b.runs)
    return { ...b, ...(runs === b.runs || runs.some((r) => r.t !== 'box') ? {} : { marker: undefined }), runs: runs.map((r) => (r.t === 'box' ? { ...r, blocks: unnumbered(r.blocks) } : r)) }
  })

/** the headers and the footers as `write` spells them, each text once however many parts have it, empty ones left out */
function edges(blocks: Block[], meta: DocxMeta | null, write: (part: Block[]) => string): { header: string[]; footer: string[] } {
  const out = { header: new Set<string>(), footer: new Set<string>() }
  for (const s of headerFooters(blocks, meta, true)) {
    const text = write(unnumbered(shownBlocks(s.blocks)))
    if (text.trim()) out[s.kind as 'header' | 'footer'].add(text)
  }
  return { header: [...out.header], footer: [...out.footer] }
}

interface CodeItem {
  t: 'code'
  lang: string
  paras: Paragraph[]
}

/**
 * What a download reads of a document: the plain text, the Markdown and the web page are written from this one walk,
 * of the body, of table cells at any depth and of text boxes. They differ in how they spell a thing, not in what
 * they find.
 */
type Item = (
  | { t: 'p'; p: Paragraph }
  /** consecutive code paragraphs of one language: one block */
  | CodeItem
  | { t: 'tbl'; rows: Cell[][]; alt?: string; /** its leading rows that are header rows */ heads: number; /** its rows in the document */ of: TableRow[] }
) & {
  /** the fill of the text box it is in, and the box's text color, as CSS (asked for by `walk`'s `fills`) */
  over?: string
}

interface Cell {
  colSpan: number
  rowSpan: number
  items: Item[]
  /** the cell of the document */
  of: TableCell
}

/** `blocks` with the paragraphs a tracked deletion of their marks joins, as it reads accepted */
function joined(blocks: Block[]): Block[] {
  if (!blocks.some((b) => b.t === 'p' && b.end?.k === 'del')) return blocks
  const out: Block[] = []
  let run: Paragraph[] = []
  // (the text of a heading that goes on as plain text is not bold for having been one: its style said so)
  const plain = (r: Inline): Inline => (r.t === 'text' ? { ...r, s: { ...r.s, b: undefined, i: undefined } } : r)
  const flush = () => {
    // (nor are the parts of it before a page break, which stay parts and are of the plain text by then)
    const heads = new Set(run.filter(headingLevel).map((p) => p.runs))
    const now = resolveMarks(run, (i) => run[i].end!.k === 'del', true, (a, b) => ({ ...a, runs: [...(headingLevel(a) && !headingLevel(b) ? a.runs.map(plain) : a.runs), ...b.runs], end: b.end }))
    out.push(...now.map((p) => (heads.has(p.runs) && !headingLevel(p) ? { ...p, runs: p.runs.map(plain) } : p)))
    run = []
  }
  for (const b of blocks) {
    if (b.t === 'p') run.push(b)
    else {
      flush()
      out.push(b)
    }
  }
  flush()
  return out
}

/**
 * `inCell`: a cell's code paragraphs are paragraphs like its others, written with all they hold (links, footnote
 * numbers, formulas, pictures), which a block of code takes none of.
 */
function walk(blocks: Block[], out: Item[] = [], inCell = false, fills = false): Item[] {
  /** the code block the next paragraph may still belong to */
  let code = null as Extract<Item, { t: 'code' }> | null
  for (const b of joined(live(blocks))) {
    if (b.t === 'tbl') {
      const { rows: shown } = filled(withoutHidden(b))
      const rows = shown.map((r) => r.cells.map((c) => ({ colSpan: c.colSpan, rowSpan: c.rowSpan, items: walk(c.blocks, [], true, fills), of: c })))
      if (rows.length) out.push({ t: 'tbl', rows, heads: headerRows(shown), of: shown, ...(b.alt ? { alt: b.alt } : {}) })
    }
    if (b.t !== 'p') {
      code = null
      continue
    }
    const boxes = b.runs.flatMap((r) => (r.t === 'box' && r.tc?.k !== 'del' ? [r] : []))
    // a paragraph that only holds its text box is not a line of its own: the box's paragraphs stand where it does
    if (!boxes.length || b.marker || plain(b.runs) || b.runs.some((r) => r.t === 'img' && r.tc?.k !== 'del')) {
      if (b.code === undefined || inCell) {
        out.push({ t: 'p', p: b })
        code = null
      } else if (code?.lang === b.code && !b.marker) code.paras.push(b)
      else out.push((code = { t: 'code', lang: b.code, paras: [b] }))
    }
    for (const box of boxes) {
      code = null
      if (!fills || !box.frames) {
        walk(box.blocks, out, inCell, fills)
        continue
      }
      let at = 0
      for (const f of box.frames) {
        const over = fillCss(f.fill, f.color)
        // (a box in the box has its own)
        for (const i of walk(box.blocks.slice(at, (at += f.n)), [], inCell, true)) out.push(over && !i.over ? { ...i, over } : i)
      }
    }
  }
  return out
}

/** `t` with an empty cell for the columns a row leaves out before its first cell: a row of text has no other way to say it */
function filled(t: Table): Table {
  if (!t.rows.some((r) => r.before)) return t
  const gaps = gapsOf(t)
  return { ...t, rows: t.rows.map((r, i) => (gaps[i].length ? { ...r, before: 0, cells: [...gaps[i].map(([, colSpan]): TableCell => ({ blocks: [], colSpan, rowSpan: 1, borders: {}, pad: [0, 0, 0, 0] })), ...r.cells] } : r)) }
}

/**
 * The texts of a table, each in its column: a cell over several columns or rows has its text in the first of them,
 * and the others are there, empty. (Left out, every cell after a merged one stood a column too far left.)
 */
function tableGrid(rows: Cell[][], text: (cell: Cell) => string): string[][] {
  /** rows below the one being read that a cell above still covers, by column */
  const covered: number[] = []
  return rows.map((row) => {
    const line: string[] = []
    const under = () => {
      while (covered[line.length] > 0) {
        covered[line.length]--
        line.push('')
      }
    }
    for (const c of row) {
      under()
      const at = line.length
      const span = Math.max(1, c.colSpan || 1)
      line.push(text(c))
      for (let k = 1; k < span; k++) line.push('')
      if (c.rowSpan > 1) for (let k = 0; k < span; k++) covered[at + k] = c.rowSpan - 1
    }
    under()
    return line
  })
}

/** a paragraph as a line of plain text, its list marker in front */
const textLine = (p: Paragraph, cited?: Cited) => (p.marker?.text ? p.marker.text + (p.marker.tab ? '\t' : ' ') : '') + plain(p.runs, cited)

/** everything in a cell as one line, the cells of a table inside it in their order */
const cellLine = (items: Item[], cited?: Cited): string =>
  items
    .flatMap((i) => (i.t === 'p' ? [textLine(i.p, cited)] : i.t === 'tbl' ? i.rows.flatMap((r) => r.map((c) => cellLine(c.items, cited))) : []))
    .join(' ')
    .replace(/\s+/g, ' ')
    .trim()

function textLines(blocks: Block[], cited?: Cited): string[] {
  const out: string[] = []
  for (const i of walk(blocks)) {
    if (i.t === 'p') out.push(textLine(i.p, cited))
    else if (i.t === 'code') out.push(...i.paras.map((p) => textLine(p, cited)))
    else for (const row of tableGrid(i.rows, (c) => cellLine(c.items, cited))) out.push(row.join('\t'))
  }
  return out
}

/** without the empty lines at its ends */
const filledLines = (blocks: Block[]) => textLines(blocks).join('\n').replace(/^\s*\n|\n\s*$/g, '')

/**
 * Plain text: one line per paragraph, list markers kept, table cells separated by tabs. `around`: the headers before
 * and the footers after it, then the notes under a rule, each by the mark its references have in the text.
 */
export function docxToText(blocks: Block[], around?: Around): string {
  blocks = shownBlocks(blocks)
  if (!around) return textLines(blocks).join('\n') + '\n'
  /** an endnote whose mark a footnote has is told apart */
  const used = new Set<string>()
  /** the marks each kind has used, and where the count of each repeated one stands */
  const had = { foot: new Set<string>(), end: new Set<string>() }
  const next = new Map<string, number>()
  const cited = new Cited(around.notes, (kind, _n, r) => {
    const own = r.own || r.text
    let label = own
    // (an endnote whose mark a footnote has is told apart by its kind)
    if (used.has(label) && !had[kind].has(own)) label = (kind === 'end' ? 'e' : 'f') + own
    // (numbers that start again in a section or on a page: by one count, in a form no number has)
    if (used.has(label)) {
      let k = next.get(own) ?? 2
      while (used.has(`${own}#${k}`)) k++
      label = `${own}#${k}`
      next.set(own, k + 1)
    }
    used.add(label)
    had[kind].add(own)
    return label
  })
  const body = textLines(blocks, cited)
  const { header, footer } = edges(blocks, around.meta, filledLines)
  const notes = cited.list.map((n) => `[${n.label}] ${filledLines(n.blocks).trim()}`)
  return [...(header.length ? [...header, ''] : []), ...body, ...(footer.length ? ['', ...footer] : []), ...(notes.length ? ['', '----------', ...notes] : [])].join('\n') + '\n'
}

// ---------------------------------------------------------------- DOCX → Markdown

// A document's text is literal: whatever CommonMark could take for markup is escaped, so that it reads back.

/** what a paragraph's line may not start with: a heading, a quote, a list item, a rule */
const LEAD = /^(\s*)(#{1,6}(?=\s|$)|>|[-+*](?=\s|$)|\d+(?=[.)](?:\s|$))|([-*_])(?:\s*\3){2,}\s*$)/

/** (a dollar sign is marked \u0003: escaped or not once the whole paragraph is known, see dollars) */
const mdEsc = (s: string) =>
  s
    .replace(/([\\`*[\]<>~])/g, '\\$1')
    .replace(/&(?=(?:#\d+|#[xX][\da-fA-F]+|[A-Za-z][A-Za-z\d]*);)/g, '\\&')
    // a lone underscore between two word characters is no emphasis mark (snake_case stays as typed); any other one is escaped
    .replace(/_+/g, (run, at: number, all: string) => (run.length === 1 && /\w/.test(all[at - 1] ?? '') && /\w/.test(all[at + 1] ?? '') ? run : run.replace(/_/g, '\\_')))
    .replace(/\$/g, '\u0003')

/**
 * A paragraph's Markdown with its formulas put in (marked \u0004n\u0004) and its dollar signs (\u0003) escaped only when,
 * left as they are, the text would not read back as the same formulas (`costs $5` stays as it is).
 */
function dollars(out: string, maths: string[]): string {
  const put = (s: string) => (maths.length ? s.replace(/\u0004(\d+)\u0004/g, (_, k: string) => maths[Number(k)]) : s)
  if (!out.includes('\u0003')) return put(out)
  const want: [number, number][] = []
  let read = ''
  for (const part of out.split(/(\u0004\d+\u0004)/)) {
    const k = /^\u0004(\d+)\u0004$/.exec(part)
    if (!k) read += part.replace(/\u0003/g, '$')
    else {
      const src = maths[Number(k[1])]
      want.push([read.length, read.length + src.length])
      read += src
    }
  }
  const found = findMath(read)
  const same = found.length === want.length && found.every((f, x) => f.start === want[x][0] && f.end === want[x][1])
  return put(out.replace(/\u0003/g, same ? '$' : '\\$'))
}

/**
 * a line that would read as a heading, quote, list item or rule given its first characters: the first one escaped.
 * `next`: a line after a break, which could also make the line above it a heading or a table's
 */
function mdLead(s: string, lead: RegExp, next = false): string {
  const out = s.replace(lead, (_, sp: string, m: string) => (/^\d/.test(m) ? `${sp}${m}\\` : `${sp}\\${m}`))
  // (a code span whose fence is three backticks or more would open a code block: an empty element stands before it)
  if (/^\s*```/.test(out)) return out.replace('```', '<em></em>```')
  if (!next || out !== s) return out
  const t = s.trim()
  const under = /^(?:=+|-+)$/.test(t) || (/[|:]/.test(t) && /^(?:\|\s*)?:?-+:?(?:\s*\|\s*:?-+:?)*(?:\s*\|)?$/.test(t))
  return under ? s.replace(/^(\s*)/, '$1\\') : s
}

/** a code font: the run is code */
const MONO = /courier|mono|consolas|menlo|fira code|source code/i

/** pictures of a document as data URLs, by part path (see pictureData) */
export type Pictures = Map<string, string>

/** text as a code span: fenced by one more backtick than the longest run inside it */
function codeSpan(text: string): string {
  let n = 0
  for (const m of text.matchAll(/`+/g)) n = Math.max(n, m[0].length)
  const fence = '`'.repeat(n + 1)
  const pad = text.startsWith('`') || text.endsWith('`') ? ' ' : ''
  return `${fence}${pad}${text}${pad}${fence}`
}

/** what the paragraphs of a document are written as Markdown with */
interface MdCtx {
  images?: Pictures
  /** see `DocxMeta.marks` */
  marks?: Record<string, string>
  cited?: Cited
  places?: Places
  /** of a header or footer: its lines are of the page, and are not written */
  edge?: boolean
  /** inside a table cell: pipes in code are marked for escaping */
  codePipes?: { collision: boolean }
}

/**
 * Where the links to places in the document go in its Markdown, which has no bookmarks: a heading is found by its words
 * there (`#getting-started`). A link to a bookmark anywhere else would lead nowhere: it is its text alone.
 */
class Places {
  private names?: Map<string, string>
  constructor(private blocks: Block[]) {}

  /** the address to write for `href`; undefined: none */
  link(href: string): string | undefined {
    if (!href.startsWith('#')) return href
    let name = href.slice(1)
    try {
      name = decodeURIComponent(name)
    } catch {
      // (a % that starts no escape: the name as it is written)
    }
    const to = (this.names ??= this.read()).get(name.toLowerCase())
    // (a name the document has no bookmark for: as the file has it)
    return to === undefined ? href : to && `#${to}`
  }

  /** the headings the bookmarks are in, by name ('': one that is in none) */
  private read(): Map<string, string> {
    const names = new Map<string, string>()
    const seen = new Map<string, number>()
    let waits: string[] = []
    const all = (items: Item[], top: boolean) => {
      for (const i of items) {
        if (i.t === 'tbl') for (const row of i.rows) for (const c of row) all(c.items, false)
        for (const p of i.t === 'p' ? [i.p] : i.t === 'code' ? i.paras : []) {
          const level = top && i.t === 'p' ? headingOf(p) : 0
          const text = plain(p.runs)
          const label = level ? (listItem(p)?.label ?? '') : ''
          // (those of a paragraph with nothing to show belong to what comes next)
          waits.push(...(p.bm ?? []))
          if (!text.trim() && !label) continue
          let to = ''
          if (level) {
            to = slug(`${label} ${text.replace(/\s+/g, ' ')}`)
            const n = seen.get(to) ?? 0
            seen.set(to, n + 1)
            if (n) to = `${to}-${n}`
          }
          for (const b of waits) if (!names.has(b.toLowerCase())) names.set(b.toLowerCase(), to)
          waits = []
        }
      }
    }
    all(walk(this.blocks), true)
    for (const b of waits) if (!names.has(b.toLowerCase())) names.set(b.toLowerCase(), '')
    // (Word's name for the start of the document)
    if (!names.has('_top')) names.set('_top', '')
    return names
  }
}

/** what a paragraph is made of, as far as Markdown tells looks apart */
type Seg = { t: 'text'; text: string; b: boolean; i: boolean; s: boolean; code: boolean; va?: 'sup' | 'sub'; href?: string; codePipes?: boolean } | { t: 'raw'; md: string; note?: boolean }

/** which text of a heading is in italics by its style (Word's *Heading 4*): they are its look, not emphasis */
function slanted(p: Paragraph, { marks }: MdCtx): (s: RunStyle) => boolean {
  // (not said what the styles have: of the style where all of it is)
  if (!marks) {
    const all = !p.runs.some((r) => (r.t === 'text' || r.t === 'field' || r.t === 'ref') && !!(r.t === 'field' ? r.result : r.text)?.trim() && !wholeLook(r.s).i)
    return () => all
  }
  const styled = own(marks, p.sid) ?? own(marks, '') ?? ''
  return (s) => slantedBy(styled, !!(s.rtl || s.cs))
}

/** `slanted`: the text whose italics are not written, see there */
function segments(runs: Inline[], heading: boolean, maths: string[], { images, cited, places }: MdCtx, slanted?: (s: RunStyle) => boolean): Seg[] {
  const out: Seg[] = []
  /** the mark still to be passed over after a reference written as `[^n]`; '': it is a symbol */
  let mark: string | undefined
  for (const r of groupPictures(runs)) {
    if (r.tc?.k === 'del' || (r.t === 'img' && r.hidden)) continue
    if (r.t === 'img' && r.away !== undefined) {
      // (an address no picture has goes out as words)
      out.push(refusedAddress(r.away) ? { t: 'raw', md: mdEsc(awayWords({ alt: r.alt, away: r.away })) } : { t: 'raw', md: `![${mdEsc(cleanAlt(r.alt ?? ''))}](${destination(r.away)})` })
      continue
    }
    if (r.t === 'img') {
      if (images?.has(r.target)) out.push({ t: 'raw', md: `![${mdEsc(r.alt ?? '')}](${images.get(r.target)})` })
      continue
    }
    if ((r.t !== 'text' && r.t !== 'ref' && r.t !== 'field') || r.s.vanish) continue
    const note = cited?.of(r)
    if (note !== undefined) {
      out.push({ t: 'raw', md: `[^${note}]`, note: true })
      // (a note with a mark of its own: the mark is the text after its reference, which shows nothing itself)
      if (r.t === 'ref') mark = r.own
      continue
    }
    const own = mark
    mark = undefined
    if (own === '' && r.t === 'ref' && r.sym) continue
    // a TeX formula: as it was written
    if (r.t === 'ref' && r.math) {
      out.push({ t: 'raw', md: `\u0004${maths.push(mathSource(r.math)) - 1}\u0004` })
      continue
    }
    // a script link is exported as its text
    const href = r.t === 'text' && safeHref(r.href) ? (places ? places.link(r.href!) : r.href) : undefined
    let text = r.t === 'field' ? (r.result ?? '') : read(r)
    if (own && text.startsWith(own)) text = text.slice(own.length)
    if (!text) continue
    const look = wholeLook(r.s)
    const seg: Seg = { t: 'text', text, b: !!look.b && !heading, i: !!look.i && !slanted?.(r.s), s: !!r.s.strike, code: !!r.s.font && MONO.test(r.s.font), va: r.s.va, href }
    const last = out[out.length - 1]
    // runs that look alike here are one, however they differ otherwise: no `**a****b**`
    if (last?.t === 'text' && last.b === seg.b && last.i === seg.i && last.s === seg.s && last.code === seg.code && last.va === seg.va && last.href === seg.href) last.text += seg.text
    else out.push(seg)
  }
  return out
}

/** a pipe inside code in a table cell: backslashes in code are literal, so every such pipe is escaped */
const CODE_PIPE = '\u0006'

/** a line break, until the lines are put together */
const BREAK = '\u0005'
const SPACE = /[\s\u0005]/
// (\u0003 and \u0004: a dollar sign and a formula, not put in yet)
const PUNCT = /[\p{P}\p{S}\u0003\u0004]/u

/**
 * Markdown being written: its pieces, and how it ends, which decides how the next piece is written. (Kept as it grows:
 * reading it off the text so far copies the text every time, and a paragraph of thousands of runs took seconds.)
 */
class Out {
  private pieces: string[] = []
  /** the last character */
  last: string
  /** it ends with a `*` or `~` that is a mark, not an escaped character */
  mark = false
  /** how many backslashes it ends with */
  private slashes = 0

  constructor(before = '') {
    this.last = before
  }

  add(s: string) {
    if (!s) return
    this.pieces.push(s)
    this.last = s[s.length - 1]
    const slashesBefore = (end: number) => {
      let n = 0
      while (n < end && s[end - 1 - n] === '\\') n++
      // (the piece is backslashes to its start: those before it count too)
      return n === end ? n + this.slashes : n
    }
    this.mark = (this.last === '*' || this.last === '~') && slashesBefore(s.length - 1) % 2 === 0
    this.slashes = slashesBefore(s.length)
  }

  /** a `!` at its end escaped: a link after it would make it a picture */
  escapeBang() {
    const k = this.pieces.length - 1
    if (this.last !== '!' || k < 0) return
    this.pieces[k] = this.pieces[k].slice(0, -1)
    this.add('\\!')
  }

  toString() {
    return this.pieces.join('')
  }
}

/**
 * One run's text between its marks, the spaces around the words outside them. Where `**`, `*` or `~~` would not be
 * read as marks (inside a word next to punctuation, or against other marks), the elements Markdown allows are used,
 * as they are for raised and lowered text, which has no marks.
 */
function mdText(x: Extract<Seg, { t: 'text' }>, text: string, out: Out, after: string | undefined): string {
  const core = text.trim()
  if (!core) return text
  const lead = text.slice(0, text.indexOf(core[0]))
  const trail = text.slice(text.lastIndexOf(core[core.length - 1]) + 1)
  if (x.va) return `${lead}<${x.va}>${mdText({ ...x, va: undefined }, core, new Out('>'), '<')}</${x.va}>${trail}`
  const body = x.code ? codeSpan(x.codePipes ? core.replace(/\|/g, CODE_PIPE) : core) : mdEsc(core)
  if (!x.b && !x.i && !x.s) return lead + body + trail
  const before = lead ? ' ' : out.last
  const next = trail ? ' ' : (after ?? '')
  const open = (s: string) => !s || SPACE.test(s)
  const tags =
    ((!open(before) && !PUNCT.test(before) && PUNCT.test(body[0])) ||
      (!open(next) && !PUNCT.test(next) && PUNCT.test(body[body.length - 1])) ||
      // (marks against marks, and `*` after a word, would be read otherwise)
      (!lead && out.mark) ||
      (x.i && !x.b && !x.s && /\w/.test(before)))
  if (tags) {
    let h = body
    if (x.i) h = `<em>${h}</em>`
    if (x.b) h = `<strong>${h}</strong>`
    if (x.s) h = `<del>${h}</del>`
    return lead + h + trail
  }
  const mark = (x.b ? '**' : '') + (x.i ? '*' : '')
  const strike = x.s ? '~~' : ''
  return `${lead}${strike}${mark}${body}${mark}${strike}${trail}`
}

/** the first character of what follows `segs[k]`, as far as a mark before it minds */
function following(segs: Seg[], k: number): string | undefined {
  const n = segs[k + 1]
  if (!n) return undefined
  return n.t === 'text' && !n.b && !n.i && !n.s && !n.code && !n.va && !n.href ? n.text[0] : '.'
}

/** segments as Markdown; `before`: the character they stand after */
function mdSegs(segs: Seg[], before = ''): string {
  const out = new Out(before)
  for (let k = 0; k < segs.length; k++) {
    const x = segs[k]
    if (x.t === 'raw') {
      // (a `!` before a note's mark would read as a picture's; a `(` or `:` after it as a link's or a definition's)
      if (x.note) out.escapeBang()
      out.add(x.md)
      const next = segs[k + 1]
      if (x.note && next?.t === 'text' && !next.href && /^[(:]/.test(next.text)) out.add('\\')
      continue
    }
    if (x.href) {
      // a link spans the consecutive runs with the same target, each keeping its look (bold, italic) inside the brackets
      const inner: Seg[] = []
      for (; k < segs.length; k++) {
        const y = segs[k]
        if (y.t !== 'text' || y.href !== x.href) break
        inner.push({ ...y, href: undefined })
      }
      k--
      out.escapeBang()
      out.add(`[${mdSegs(inner, '[')}](${x.href.replace(/[()\s]/g, encodeURIComponent)})`)
      continue
    }
    const lines = x.text.replace(/\t/g, ' ').split('\n')
    lines.forEach((line, i) => {
      if (i) out.add(BREAK)
      out.add(mdText(x, line, out, i < lines.length - 1 ? ' ' : following(segs, k)))
    })
  }
  return out.toString()
}

/** `heading`: bold is the heading's own look, not emphasis (`slanted`: so are its italics); `images`: pictures written as ![alt](data:…) */
const mdInline = (runs: Inline[], heading: boolean, maths: string[], ctx: MdCtx, slanted?: (s: RunStyle) => boolean) => {
  const segs = segments(runs, heading, maths, ctx, slanted)
  if (ctx.codePipes) {
    for (const x of segs) {
      if (x.t === 'text') {
        if (x.text.includes(CODE_PIPE) || x.href?.includes(CODE_PIPE)) ctx.codePipes.collision = true
        if (x.code) x.codePipes = true
      } else if (x.md.includes(CODE_PIPE)) ctx.codePipes.collision = true
    }
  }
  return mdSegs(segs)
}

/** the lines of a paragraph or list item, its breaks written so that they read as breaks */
function mdLines(text: string, indent = ''): string {
  const lines = text.split(BREAK)
  return lines
    .map((l, k) => {
      // (a line after a break is new with the reader that reads breaks, and escaped for it in both)
      // (a first line that is a marker alone has no space after it: before a break it is escaped all the same, or it is lost)
      const line = k ? mdLead(l.trimStart(), LEAD, true) : mdLead(l, LEAD)
      const end = k === lines.length - 1
      // an empty line would end the paragraph: a backslash alone is a break too
      return (k ? indent : '') + (end ? line : line.trim() ? `${line.trimEnd()}  ` : '\\')
    })
    .join('\n')
}

/** breaks at the ends of a paragraph, and the spaces there, are not text */
function trimBreaks(s: string): string {
  // (by hand: a pattern anchored at the end is tried from every space of a long run of them)
  let a = 0
  let b = s.length
  while (a < b && SPACE.test(s[a])) a++
  while (b > a && SPACE.test(s[b - 1])) b--
  return s.slice(a, b)
}

/**
 * What a cell holds, as the row of a Markdown table can: its paragraphs and lines one below the other by `<br>`, which
 * the readers of such tables take. `inner`: of a table in a cell, all on one line, its cells in their order.
 */
function mdCell(items: Item[], maths: string[], ctx: MdCtx, inner = false): string {
  const one = (p: Paragraph) => {
    const list = listItem(p)
    // (a list cannot stand in a cell: its marker is text)
    if (ctx.codePipes && list?.label.includes(CODE_PIPE)) ctx.codePipes.collision = true
    return (list?.label ? `${mdEsc(list.label)} ` : '') + trimBreaks(mdInline(p.runs, false, maths, ctx))
  }
  return items
    .map((i) => (i.t === 'p' ? one(i.p) : i.t === 'tbl' ? i.rows.flatMap((r) => r.map((c) => mdCell(c.items, maths, ctx, true))).filter(Boolean).join(' ') : ''))
    .filter(Boolean)
    .flatMap((text) => text.split(BREAK))
    .map((line) => line.replace(/\s+/g, ' ').trim())
    .join(inner ? ' ' : '<br>')
}

function mdTable(rows: Cell[][], ctx: MdCtx): string {
  const grid = tableGrid(rows, (c) => {
    let maths: string[] = []
    const codePipes = { collision: false }
    let text = mdCell(c.items, maths, { ...ctx, codePipes })
    // (if the document itself contains the marker, write the cell as before)
    const marked = !codePipes.collision && !maths.some((m) => m.includes(CODE_PIPE))
    if (!marked) {
      maths = []
      text = mdCell(c.items, maths, ctx)
    }
    // (the | that would end the cell escaped, in code too: the table is read before what is in it)
    const cell = dollars(text, maths.map((m) => m.replace(/\s+/g, (space) => (space.includes('\n') ? ' ' : space)).replace(/\|/g, '\\|')))
    // (a bar with a backslash of its own before it is escaped already, except inside code)
    if (marked && cell.includes(CODE_PIPE)) {
      return cell.replace(/\\[\s\S]|\||\u0006/g, (m) => {
        if (m.endsWith(CODE_PIPE)) return (m.length > 1 ? '\\' : '') + '\\|'
        return m === '|' ? '\\|' : m
      })
    }
    return cell.replace(/\\[\s\S]|\|/g, (m) => (m === '|' ? '\\|' : m))
  }).map((r) => r.map((c) => c || ' '))
  const n = Math.max(...grid.map((r) => r.length))
  const line = (r: string[]) => `| ${Array.from({ length: n }, (_, k) => r[k] ?? ' ').join(' | ')} |`
  return [line(grid[0]), `|${' --- |'.repeat(n)}`, ...grid.slice(1).map(line)].join('\n')
}

/** a fenced code block, its fence longer than any run of backticks that starts a line of the code */
export function mdFence(lang: string, code: string): string {
  let n = 3
  for (const m of code.matchAll(/^[ \t]*(`{3,})/gm)) n = Math.max(n, m[1].length + 1)
  const f = '`'.repeat(n)
  return `${f}${lang}\n${code}${code ? '\n' : ''}${f}`
}

/** a heading of Markdown and of HTML has a level up to 6 */
const headingOf = (p: Paragraph) => {
  const level = headingLevel(p)
  return level && level <= 6 ? level : 0
}

/**
 * Markdown: headings (outline levels), lists, bold / italic / strike, links, tables, pictures (as data URLs when given),
 * code blocks (fenced, with their language, the code as it is).
 *
 * `saved`: what is written is a chunk of a file, whose lists are numbered every number `1.`, any other marker a
 * bullet. (A `.md` file is saved by `saveMarkdown`, not by this.)
 *
 * `around`: the headers before and the footers after it, then the footnotes and endnotes (`[^1]`, `[^e1]`).
 *
 * In a cell paragraphs and line breaks are `<br>`. A table inside a table is one line in its cell, the texts of its
 * cells in their order: Markdown has no such table.
 */
export function docxToMarkdown(blocks: Block[], images?: Pictures, { saved = false, around, marks }: { saved?: boolean; around?: Around; marks?: DocxMeta['marks'] } = {}): string {
  blocks = shownBlocks(blocks)
  const ctx: MdCtx = { images, marks, ...(saved ? {} : { places: new Places(blocks) }) }
  if (!around) return markdown(blocks, ctx, saved)
  const cited = new Cited(around.notes, (kind, n) => (kind === 'end' ? `e${n}` : `${n}`))
  const body = markdown(blocks, { ...ctx, cited }, saved)
  const write = (part: Block[]) => markdown(part, ctx, saved).trim()
  const { header, footer } = edges(blocks, around.meta, (part) => markdown(part, { ...ctx, edge: true }, saved).trim())
  const notes = cited.list.map(({ label, blocks }) => {
    const lines = write(blocks).split('\n')
    // (what is a block of its own starts on its own line, indented like the lines after the first)
    const block = /^(?:\s|[-*+] |\d+[.)] |\||```|#)/.test(lines[0])
    const indented = lines.map((l, k) => (l && (k || block) ? `    ${l}` : l)).join('\n')
    return `[^${label}]:${block ? '\n\n' : ' '}${indented}`
  })
  return [...header, body.trim(), ...footer, ...notes].filter(Boolean).join('\n\n') + '\n'
}

/**
 * Whether a line across the page is all that is seen of `p`, a paragraph without text: Word's *Horizontal Line*, or a border
 * above or below it. `at`: where it stands in `blocks`, if it does.
 */
function isRule(p: Paragraph, blocks: Block[], at: number): boolean {
  if (p.runs.some((r) => r.t === 'shape' && r.rule && r.tc?.k !== 'del')) return true
  const { bTop, bBottom, bLeft, bRight } = p.ps
  // (a border on both sides makes it a box; paragraphs of one box have one line around them all)
  if (!(bTop || bBottom) || (bLeft && bRight)) return false
  const [above, below] = at < 0 ? [false, false] : joinedAt(blocks, at)
  return (!!bTop && !above) || (!!bBottom && !below)
}

function markdown(blocks: Block[], ctx: MdCtx, saved: boolean): string {
  const out: string[] = []
  let prevList = false
  /** the lists open at each depth: where their markers stand, how many are around, and the number and delimiter of the last item */
  let lists: ({ indent: number; width: number; nest: number; n?: number; delim?: string } | undefined)[] = []
  // code blocks wait in `codes` until the blank lines between blocks are made even: their own blank lines stay
  const codes: string[] = []
  const fenced = (i: CodeItem) => mdFence(i.lang, i.paras.map((p) => codeText(p.runs)).join('\n'))
  // (a block of code holds no reference: those of its notes follow it, or the notes would be left out)
  const refsOf = (i: CodeItem) =>
    i.paras
      .flatMap((p) => p.runs)
      .flatMap((r) => (r.tc?.k === 'del' || (r.t === 'ref' && r.s.vanish) ? [] : (ctx.cited?.of(r) ?? [])))
      .map((n) => `[^${n}]`)
      .join(' ')
  const levels = new ListLevels()
  const places = new Map(blocks.map((b, k) => [b, k]))
  /** the last item written has no text */
  let bare = false
  // (an item without text can hold only what is right below it)
  const blank = () => !bare && out.push('')
  for (const i of walk(blocks)) {
    /** a block of code that is an item: its first paragraph has the marker */
    const item = i.t === 'code' && i.paras[0].marker ? i : undefined
    if (i.t !== 'p' && !item) {
      levels.apart()
      // (a block right after a list is set off from it, or it reads as more of the last item)
      if (prevList) out.push('')
      if (i.t === 'code') {
        out.push(`\u0000${codes.push(fenced(i)) - 1}\u0000`, '')
        const refs = refsOf(i)
        if (refs) out.push(refs, '')
      } else out.push(mdTable(i.rows, ctx), '')
      prevList = false
      lists = []
      continue
    }
    const b = i.t === 'p' ? i.p : item!.paras[0]
    const level = item ? 0 : headingOf(b)
    const maths: string[] = []
    const text = item ? `\u0000${codes.length}\u0000` : trimBreaks(mdInline(b.runs, !!level, maths, ctx, level ? slanted(b, ctx) : undefined))
    const list = levels.item(b, !level)
    // a numbered heading stays a heading, its number in front as text
    if (list) {
      const { depth } = list
      if (!prevList) lists = []
      // (the item above it is the nearest of a lower level: levels may be left out, and a list may start on any. With
      // none it stands at the margin, as four spaces there are a code block)
      const parent = lists.slice(0, depth).filter(Boolean).at(-1)
      const nest = parent ? parent.nest + 1 : 0
      const indent = parent ? parent.indent + Math.max(3, parent.width) : 0
      // Markdown numbers in digits only. Letters and roman numerals under a numbered list are how nested numbers are
      // shown anyway (and how a Markdown file opened here numbers them); any other marker is written as it reads
      const usual = list.type === '1' || (list.delim === '.' && nest > 0 && list.type === (nest % 3 === 1 ? 'a' : nest % 3 === 2 ? 'i' : '1'))
      const n = !saved && !list.bullet && usual ? list.n : undefined
      // (one of a deeper level that stands there is the same list to Markdown)
      const open = lists.slice(depth).find((l) => l?.indent === indent)
      let delim: string = list.delim
      if (n !== undefined && open?.n !== undefined) {
        delim = open.delim!
        // a number that does not follow on: a new list (another delimiter, and a blank line)
        if (n !== open.n + 1) {
          delim = delim === '.' ? ')' : '.'
          blank()
        }
      }
      const one = saved && /^[\da-zA-Z]{1,4}[.)]$/.test(list.label)
      const marker = one ? '1.' : n !== undefined ? `${n}${delim}` : '-'
      const label = !saved && n === undefined && !list.bullet ? `${mdEsc(list.label)} ` : ''
      // (right below a line of text only a list that begins with 1 is one, and only an item that has text)
      if (prevList && !open && ((n !== undefined && n !== 1) || !(label + text))) blank()
      if (!prevList && out.length && out[out.length - 1] !== '') out.push('')
      lists.length = depth
      lists[depth] = { indent, width: marker.length + 1, nest, n, delim }
      const inside = ' '.repeat(indent + marker.length + 1)
      if (item) {
        // (a fence behind a label would be none)
        out.push(`${' '.repeat(indent)}${marker} ${label && `${mdLead(label.trim(), LEAD)}\n\n${inside}`}${text}`)
        codes.push(fenced(item).replace(/\n(?=.)/g, `\n${inside}`))
        const refs = refsOf(item)
        if (refs) out.push('', inside + refs)
        prevList = true
        bare = false
        continue
      }
      let line = mdLines(label + text, inside)
      // (`- --` is a rule, not an item of two dashes)
      if (marker === '-' && /^-[ -]*-[ \t]*(?:\n|$)/.test(line)) line = `\\${line}`
      out.push(`${' '.repeat(indent)}${marker} ${dollars(line, maths)}`)
      prevList = true
      bare = !line
      continue
    }
    const number = level ? listItem(b)?.label : ''
    const label = number ? `${mdEsc(number)} ` : ''
    // (nothing is written for it: to a reader of Markdown what comes next stands below the list, and may go on with it)
    if (!text && !label) {
      if (!ctx.edge && isRule(b, blocks, places.get(b) ?? -1)) {
        if (prevList) out.push('')
        prevList = false
        lists = []
        // (`---` as the first line would begin front matter)
        out.push(out.length ? '---' : '***', '')
      } else if (prevList) blank()
      continue
    }
    if (prevList) out.push('')
    prevList = false
    lists = []
    if (level) {
      // one line, and a `#` at its end is its text, not the closing of the heading
      const line = (label + text)
        .split(BREAK)
        .map((l) => l.trim())
        .filter(Boolean)
        .join(' ')
      out.push(`${'#'.repeat(level)} ${dollars(line.replace(/(^|\s)(#+)$/, '$1\\$2'), maths)}`, '')
    } else out.push(dollars(mdLines(text), maths), '')
  }
  return (
    out
      .join('\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim()
      .replace(/\u0000(\d+)\u0000/g, (_, k: string) => codes[Number(k)]) + '\n'
  )
}

// ---------------------------------------------------------------- DOCX → HTML

const hEsc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/**
 * one run's text with its formatting as elements; a heading's bold and color and a link's color and underline are
 * the look of the heading / link itself, not formatting of the text
 */
function styled(text: string, look: RunStyle, heading: boolean, file: boolean, link = false, looks = false, edge = false): string {
  const s = wholeLook(look)
  let h = hEsc(text).replace(/\n/g, '<br>')
  // tabs and runs of spaces, which a browser would show as one space
  // (`edge`: a space at an end of the paragraph, which a browser would leave out too)
  if (!file && (edge || /\t| {2}/.test(text))) h = `<span style="white-space:pre-wrap">${h}</span>`
  if (!text.trim()) return h
  if (s.font && MONO.test(s.font)) h = `<code>${h}</code>`
  if (s.b && !heading) h = `<strong>${h}</strong>`
  if (s.i) h = `<em>${h}</em>`
  if (s.u && s.u !== 'none' && !link) h = `<u>${h}</u>`
  if (s.strike || s.dstrike) h = `<s>${h}</s>`
  if (s.va === 'sup') h = `<sup>${h}</sup>`
  else if (s.va === 'sub') h = `<sub>${h}</sub>`
  // (of a page only: `htmlInline` takes it from the runs of the other forms)
  if (s.lang) h = `<span lang="${hEsc(s.lang)}">${h}</span>`
  // into a style attribute of the page written out: colors only (the text of anything else would be markup there)
  const color = cssColor(s.color)
  const hl = cssColor(s.hl)
  const css = [
    color && color !== 'auto' && !heading && !link ? `color:${color}` : '',
    hl && hl !== 'none' ? `background:${hl}` : '',
    !file && s.caps ? 'text-transform:uppercase' : !file && s.smallCaps ? 'font-variant:small-caps' : '',
    looks && s.sz ? `font-size:${Number(s.sz)}pt` : '',
    // (a name alone: nothing of it is read as more of the style or as markup)
    looks && s.font ? `font-family:'${s.font.split(',')[0].replace(/[^\p{L}\p{N} _.-]/gu, '')}'` : '',
  ]
    .filter(Boolean)
    .join(';')
  return css ? `<span style="${css}">${h}</span>` : h
}

/** consecutive text runs alike (same look, link and tracking) as one, so a word does not come out as three <strong>s */
function merged(runs: Inline[]): Inline[] {
  const out: Inline[] = []
  for (const r of runs) {
    const last = out[out.length - 1]
    if (r.t === 'text' && last?.t === 'text' && last.href === r.href && last.tc?.k === r.tc?.k && JSON.stringify(last.s) === JSON.stringify(r.s) && last.mk === r.mk) out[out.length - 1] = { ...last, text: last.text + r.text }
    else out.push(r)
  }
  return out
}

/** on the clipboard, the title of a link or a picture of a Markdown file, for other programs (see markdown/titles) */
const titled = (mk: string | undefined, kind: 'l' | 'p', address: string, clipboard: boolean) => {
  const title = clipboard && titleIn(mk, kind, address)
  return title ? ` title="${hEsc(title)}"` : ''
}

/** on the clipboard of a document read from Markdown, a run keeps which constructs of the file it shows (see `Run.mk`) */
const tagged = (html: string, r: Inline, clipboard: boolean) => (clipboard && r.t === 'text' && r.mk ? `<span data-oe-mk="${hEsc(r.mk)}">${html}</span>` : html)

function htmlInline(runs: Inline[], heading = false, images?: Pictures, file = false, clipboard = false, looks = false): string {
  let out = ''
  let i = 0
  // (only a web page says the language of a run: nothing else that is written here has it, and runs that differ in it
  // alone are one there)
  if (file || clipboard) runs = runs.map((r) => ((r.t === 'text' || r.t === 'ref') && r.s.lang ? { ...r, s: { ...r.s, lang: undefined } } : r))
  runs = merged(groupPictures(runs))
  // (on the clipboard the spaces a paragraph or a line of it begins and ends with are text; a space that is not the
  // plain one, as a no-break or an ideographic one, is text wherever it stands)
  // (and one that meets another, or a line break, of the text beside it: a browser shows one space there)
  const meets = new Set<Inline>()
  let left: { t: 'text' | 'ref'; text: string } & Inline | undefined
  for (const r of clipboard ? runs : []) {
    if (r.tc?.k === 'del' || ((r.t === 'text' || r.t === 'ref') && r.s.vanish)) continue
    const here = (r.t === 'text' || r.t === 'ref') && r.text ? (r as NonNullable<typeof left>) : undefined
    if (left && here && /^( [ \n]|\n )$/.test(left.text.slice(-1) + here.text[0])) for (const x of [left, here]) meets.add(x)
    left = here
  }
  const edge = (r: Inline) => clipboard && (r.t === 'text' || r.t === 'ref') && (meets.has(r) || (r === runs[0] && r.text.startsWith(' ')) || (r === runs[runs.length - 1] && r.text.endsWith(' ')) || / \n|\n |[^\S\t\n\f\r ]/.test(r.text))
  while (i < runs.length) {
    const r = runs[i++]
    if (r.tc?.k === 'del' || (r.t === 'img' && r.hidden && !clipboard)) continue
    // (not in the document: its words, linked where it is of the web, so that nothing is fetched by who opens this; on
    // the clipboard it says what it is, for a Markdown file it is pasted into)
    if (r.t === 'img' && r.away !== undefined) {
      const to = safeHref(r.href) ? r.href : webAddress(r.away)
      const words = hEsc(awayWords({ alt: r.alt, away: r.away }))
      const own = clipboard
        ? `<span data-oe-pic="${hEsc(r.away)}" data-oe-alt="${hEsc(r.alt ?? '')}"${r.href ? ' data-oe-linked' : ''}${titled(r.mk, 'p', r.away, clipboard)}${r.mk ? ` data-oe-mk="${hEsc(r.mk)}"` : ''}>${words}</span>`
        : words
      out += to ? `<a href="${hEsc(to)}">${own}</a>` : own
      continue
    }
    if (r.t === 'img') {
      // (on the clipboard of the editor, a picture of the document has its key, see docx/own-pictures.ts, and for
      // other programs its `data:` address where the editor had one to give)
      const { own, data } = clipboard ? (r as { own?: string; data?: string }) : {}
      const url = own ? data : images?.get(r.target)
      if (!url && !own) continue
      const img = `<img${own ? ` data-oe-own="${hEsc(own)}"` : ''}${url ? ` src="${url}"` : ''} alt="${hEsc(r.alt ?? '')}" width="${Math.round((r.w * 96) / 72)}" height="${Math.round((r.h * 96) / 72)}">`
      out += safeHref(r.href) ? `<a href="${hEsc(r.href!)}">${img}</a>` : img
      continue
    }
    // a linked picture: its frame, as the page shows it, a link where it is of the web; nothing is fetched by it
    const frame = r.t === 'shape' ? r.diagram?.els[0] : undefined
    if (r.t === 'shape' && frame?.t === 'shape' && frame.linked && !file) {
      const box = `<span style="display:inline-block;box-sizing:border-box;width:${Math.round((r.w * 96) / 72)}px;min-height:${Math.round((r.h * 96) / 72)}px;border:1px dashed #b8bec6;color:#6a737d;overflow-wrap:anywhere">${hEsc(frame.alt ?? '')}</span>`
      const to = webAddress(frame.linked)
      out += to ? `<a href="${hEsc(to)}">${box}</a>` : box
      continue
    }
    // a TeX formula: MathML, the TeX in an annotation
    if (r.t === 'ref' && r.math) {
      out += texMathml(r.math.tex, r.math.delim === '$$')
      continue
    }
    if (r.t === 'field' && !r.s.vanish && r.result) out += styled(r.result, r.s, heading, file, false, clipboard)
    // (a note goes with no paste of HTML: its number alone would be a dead reference)
    if (clipboard && r.t === 'ref' && r.note) continue
    if (r.t !== 'text' && r.t !== 'ref') continue
    if (r.s.vanish) continue
    if (r.t === 'text' && safeHref(r.href)) {
      // a link spans the consecutive runs with the same target
      const href = r.href!
      let inner = tagged(styled(r.text, r.s, heading, file, true, looks, edge(r)), r, clipboard)
      while (i < runs.length && runs[i].t === 'text' && (runs[i] as { href?: string }).href === href) {
        const x = runs[i++] as Inline & { t: 'text' }
        if (x.tc?.k !== 'del' && !x.s.vanish) inner += tagged(styled(x.text, x.s, heading, file, true, looks, edge(x)), x, clipboard)
      }
      out += `<a href="${hEsc(href)}"${titled(r.mk, 'l', href, clipboard)}>${inner}</a>`
      continue
    }
    if (r.t === 'ref' && r.ruby) {
      out += `<ruby>${styled(r.text, r.s, heading, file, false, looks)}<rp>(</rp><rt>${hEsc(r.ruby.text)}</rt><rp>)</rp></ruby>`
      continue
    }
    out += tagged(styled(r.text, r.s, heading, file, false, looks, edge(r)), r, clipboard)
  }
  return out
}

/**
 * What is written after the text of a block: a line break that ends it is followed by an empty line in a document, in
 * HTML only when another one follows.
 */
function lastLine(runs: Inline[]): string {
  for (let i = runs.length - 1; i >= 0; i--) {
    const r = runs[i]
    if (r.tc?.k === 'del' || (r.t !== 'text' && r.t !== 'ref' && r.t !== 'img') || (r.t === 'text' && (r.s.vanish || !r.text))) continue
    return r.t === 'text' && r.text.endsWith('\n') ? '<br>' : ''
  }
  return ''
}

/** an empty line: a paragraph with nothing in it but its mark (not one whose text is deleted or hidden, nor one that holds a break or a picture) */
const blankLine = (p: Paragraph): boolean => p.runs.every((r) => r.t === 'text' && !r.tc && !r.s.vanish && !r.text.trim())

/** what is behind code */
const CODE_BOX = '#f3f3f3'

/** how light a color looks, 0 to 1 */
function lightness(color: string | undefined): number {
  const m = /^#(..)(..)(..)$/.exec(color ?? '')
  const [r, g, b] = m ? m.slice(1).map((x) => (parseInt(x, 16) / 255) ** 2.2) : [0, 0, 0]
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}
/** whether text in this color is not read in the box of code (a contrast below 3) */
const lostInCode = (color: string | undefined) => lightness(color) > 0.265
/** whether the blue a browser gives a link is not read on this fill */
const hidesLinks = (fill: string | undefined) => !!fill && lightness(fill) < 0.285

const HTML_CSS =
  'body{max-width:48em;margin:2em auto;padding:0 1em;font:16px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:#222}' +
  'table{border-collapse:collapse}td,th{border:1px solid #ccc;padding:4px 8px;vertical-align:top}th{font-weight:inherit;text-align:start}img{max-width:100%;height:auto}' +
  `code{font-family:ui-monospace,Menlo,Consolas,monospace;background:${CODE_BOX};padding:0 .2em}pre{background:${CODE_BOX};padding:.6em .8em;overflow:auto}pre code{padding:0}` +
  'merror{border:0;background:none;color:#a33;font-family:ui-monospace,Menlo,Consolas,monospace}'

/**
 * A web page of the document: headings (outline levels), paragraphs, nested lists, bold / italic / underline / strike,
 * links and the places they go to, code, colors, tables, pictures (as data URLs when given). The text reads with its
 * tracked changes accepted. `lang`: the language the document says its text is in. `back`: the color of its pages.
 */
export function docxToHtml(blocks: Block[], opts: { title?: string; images?: Pictures; lang?: string; back?: string; asStored?: boolean } = {}): string {
  blocks = shownBlocks(blocks)
  const back = cssColor(opts.back)
  // The text of a cell, a paragraph or a run was chosen for the fill it has: white on dark is not read without. So was
  // the page's text for this color, and a text box's for its fill, which is written on a page with a color. Text and
  // links without a color of their own go by what is behind them; code keeps its light box.
  const body = htmlBlocks(walk(blocks, [], false, !!back), { images: opts.images, as: 'page', ids: new Set(), fills: true })
  const dark = autoInk(back) === WHITE_INK
  // on a page without a color: over a fill that hides a link's blue it has the color of the text there, and code is dark
  // in its light box
  const fills = back ? [] : [...new Set(Array.from(body.matchAll(/style="[^"]*background:(#[0-9a-f]{6});color:#/gi), (m) => m[1]))].filter(hidesLinks)
  const over = fills.length ? `:is(${fills.map((f) => `[style*="background:${f};color"]`)}) a{color:inherit}[style*=";color:${WHITE_INK}"] :is(code,pre){color:#222}` : ''
  const page = back ? `html{background:${back}}${dark ? `body{color:${WHITE_INK}}a{color:inherit}` : '[style*="background:"] a{color:inherit}'}code,pre{color:#222}.box{padding:.1px .6em}` : ''
  return (
    `<!doctype html>\n<html${opts.lang ? ` lang="${hEsc(opts.lang)}"` : ''}><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">` +
    `<title>${hEsc(opts.title ?? '')}</title>\n<style>${HTML_CSS}${page}${over}${opts.asStored ? 'img{image-orientation:none}' : ''}</style></head>\n<body>\n${body}\n</body></html>\n`
  )
}

/**
 * What the elements are for. A `page` (a download) says all the document shows. The `clipboard` is a page whose
 * markers written as text are marked, so that pasting does not take them for text (see htmlToParas). A `file` is what
 * goes into a `.html` file written back (a table made in the editor): it has what the reader of such a file reads back
 * and nothing more (no numbering of its lists, no alignment, spacing or capitals).
 */
export type HtmlForm = 'page' | 'clipboard' | 'file'

interface HtmlCtx {
  images?: Pictures
  as: HtmlForm
  /** bookmarks written so far: an id is once in a page */
  ids: Set<string>
  /** the size and font a run says are written too: a slide's text has them of its own */
  looks?: boolean
  /** what is filled has its fill written */
  fills?: boolean
  /** of a `file`: it goes where text runs right to left */
  rtl?: boolean
}

/** a fill as CSS, with the color of the text on it that has none of its own (one partly clear: the page's); '' for none */
function fillCss(fill: string | null | undefined, ink?: string): string {
  const color = cssColor(fill)
  const text = cssColor(ink) ?? autoInk(color)
  return color && color !== 'none' && color !== 'auto' ? `background:${color}${text ? `;color:${text}` : ''}` : ''
}

/** the runs written by `html`, those with a fill in an element with it */
function overFills(runs: Inline[], ctx: HtmlCtx, html: (runs: Inline[]) => string): string {
  if (!ctx.fills) return html(runs)
  // (light text is not read in the light box of code; a link is not blue on a dark highlight)
  runs = runs.map((r) => (r.t === 'text' && r.s.font && MONO.test(r.s.font) && lostInCode(cssColor(r.s.color)) ? { ...r, s: { ...r.s, color: undefined } } : r))
  const css = (r: Inline) => (('s' in r && fillCss(r.t === 'text' && r.href && hidesLinks(cssColor(r.s.hl)) ? r.s.hl : runFill(r.s))) || '')
  let out = ''
  for (let a = 0, b = 0; a < runs.length; a = b) {
    const over = css(runs[a])
    while (b < runs.length && css(runs[b]) === over) b++
    const h = html(runs.slice(a, b))
    out += over && h ? `<span style="${over}">${h}</span>` : h
  }
  return out
}

/** the places of a paragraph that links go to */
function anchors(p: Paragraph, ctx: HtmlCtx): string {
  let out = ''
  for (const name of (ctx.as === 'file' ? [] : p.bm) ?? []) {
    if (ctx.ids.has(name)) continue
    ctx.ids.add(name)
    out += `<a id="${hEsc(name)}"></a>`
  }
  return out
}

const dirOf = (p: Paragraph, ctx: HtmlCtx) => (p.ps.bidi && ctx.as !== 'file' ? ' dir="rtl"' : '')

// scattered text has no CSS keyword: justified, with its last line stretched
const alignCss = (p: Paragraph, ctx: HtmlCtx) =>
  // (left is said only where the direction written would put the text on the right)
  p.ps.align === 'center' || p.ps.align === 'right' || (p.ps.align === 'justify' && ctx.as !== 'file') || (p.ps.align === 'left' && !!dirOf(p, ctx))
    ? `text-align:${p.ps.align}`
    : p.ps.align === 'distribute'
      ? 'text-align:justify;text-align-last:justify'
      : ''

const styleAttr = (css: string) => (css ? ` style="${css}"` : '')

/** what a copy in the editor adds to a paragraph: the style's name (without it, nothing more is said) */
export interface Copied {
  copied?: { style?: string; first?: boolean }
}

/** on the clipboard, the indent for other programs, and for another document of ours what HTML does not say (see own-para.ts) */
function ownAttrs(p: Paragraph, ctx: HtmlCtx, css: string, listed = false): string {
  const { copied } = p as Paragraph & Copied
  if (ctx.as !== 'clipboard' || !copied) return styleAttr(css)
  const { indL, indFirst, align, bidi } = p.ps
  // (`indL` is the indent at the start of the paragraph: the right side of a right-to-left one)
  const indent = listed ? [] : [indL ? `margin-${bidi ? 'right' : 'left'}:${indL}pt` : '', indFirst ? `text-indent:${indFirst}pt` : '']
  // (the side the text is at is said where the direction of where it lands may be another: a right-to-left paragraph)
  const side = align ?? (bidi ? 'right' : undefined)
  const own = { ...(copied.style && !headingOf(p) ? { style: copied.style } : {}), ...(side && (bidi || side !== 'left') ? { align: side } : {}), ...(!listed && indL ? { indL, ...(bidi ? { rtl: true } : {}) } : {}), ...(listed && copied.first ? { first: true } : {}) }
  return styleAttr([css, ...indent].filter(Boolean).join(';')) + ` data-oe-p="${hEsc(JSON.stringify(own))}"`
}

/** a marker that no element of HTML shows by itself */
const markerText = (label: string, ctx: HtmlCtx) => (ctx.as === 'clipboard' ? `<span style="mso-list:Ignore">${hEsc(label)} </span>` : `${hEsc(label)} `)

function htmlCell(c: Cell, ctx: HtmlCtx, head = false): string {
  // (a header cell of a web page is a `th`; nothing else reads one back)
  const tag = head && ctx.as === 'page' ? 'th' : 'td'
  const fill = ctx.fills ? fillCss(c.of.shd) : ''
  let span = `${c.colSpan > 1 ? ` colspan="${c.colSpan}"` : ''}${c.rowSpan > 1 ? ` rowspan="${c.rowSpan}"` : ''}`
  // (another program has no style sheet for them: the cell says its fill and its lines)
  const lines = ctx.as === 'clipboard' ? (['top', 'right', 'bottom', 'left'] as const).flatMap((side) => (c.of.borders[side[0] as 't'] ? [`border-${side}:${hEsc(plainLine(c.of.borders[side[0] as 't']!))}`] : [])).join(';') : ''
  if (ctx.as === 'clipboard' && c.of.shd) span += ` bgcolor="${hEsc(cssColor(c.of.shd) ?? '')}"`
  // (one that says nothing has its text in the middle)
  if (ctx.as === 'clipboard') span += ` valign="${c.of.vAlign ?? 'top'}"`
  const scope = tag === 'th' ? ' scope="col"' : ''
  const paras = c.items.flatMap((i) => (i.t === 'p' ? [i.p] : []))
  /** the paragraphs that show something, and the empty lines between them */
  const shown = (all: { p: Paragraph; h: string }[]) => {
    const has = all.map((x) => !!x.h)
    const [first, last] = [has.indexOf(true), has.lastIndexOf(true)]
    return all.filter((x, i) => x.h || (i > first && i < last && blankLine(x.p)))
  }
  // (a saved file's cell is its paragraphs as lines)
  if (ctx.as === 'file') {
    const all = shown(paras.map((p) => ({ p, h: htmlInline(p.runs, false, ctx.images, true).trim() })))
    /** those that run the same way, and what says so where it is another than that of the text around */
    const parts: { dir: string; of: typeof all }[] = []
    for (const x of all.length ? all : paras.slice(0, 1).map((p) => ({ p, h: '' }))) {
      const dir = !!x.p.ps.bidi === !!ctx.rtl ? '' : dirSaid(x.p.ps.bidi)
      if (parts.at(-1)?.dir === dir) parts.at(-1)!.of.push(x)
      else parts.push({ dir, of: [x] })
    }
    const text = (of: typeof all) => of.map((x) => x.h).join('<br>') + lastLine(of.at(-1)?.p.runs ?? [])
    if (parts.length > 1) return `<${tag}${scope}${span}>${parts.map(({ dir, of }) => `<p${dir}>${text(of) || '<br>'}</p>`).join('')}</${tag}>`
    return `<${tag}${scope}${span}${parts[0]?.dir ?? ''}>${text(parts[0]?.of ?? [])}</${tag}>`
  }
  // paragraphs alone are lines of the cell; with a list, a heading, code or a table in it, it is written like the body
  if (paras.length < c.items.length || paras.some((p) => p.marker || headingOf(p)) || c.items.some((i) => i.over)) return `<${tag}${scope}${span}${styleAttr(lines || fill)}>${htmlBlocks(c.items, ctx)}</${tag}>`
  const texts = shown(paras.map((p) => ({ p, h: anchors(p, ctx) + overFills(p.runs, ctx, (runs) => htmlInline(runs, false, ctx.images, false, ctx.as === 'clipboard', ctx.looks)).trim() })))
  // what they have in common is the cell's
  const same = (f: (p: Paragraph, ctx: HtmlCtx) => string) => (texts.length && texts.every((x) => f(x.p, ctx) === f(texts[0].p, ctx)) ? f(texts[0].p, ctx) : undefined)
  const align = same(alignCss)
  const dir = same(dirOf)
  const own = texts.map(({ p }) => `${dir === undefined ? dirOf(p, ctx) : ''}${styleAttr([align === undefined ? alignCss(p, ctx) : '', ctx.fills ? fillCss(p.ps.shd) : ''].filter(Boolean).join(';'))}`)
  const inner = texts.map(({ p, h }, i) => {
    // (its paragraphs stay apart when they are pasted)
    if (ctx.as === 'clipboard' && texts.length > 1) return `<p${dir === undefined ? dirOf(p, ctx) : ''}${styleAttr(['margin:0', align === undefined ? alignCss(p, ctx) : ''].filter(Boolean).join(';'))}>${h || '<br>'}${lastLine(p.runs)}</p>`
    if (own[i]) return `<div${own[i]}>${h || '<br>'}${lastLine(p.runs)}</div>`
    // (a line ends by itself at a <div> and at the end of the cell)
    return h + (i < texts.length - 1 && !own[i + 1] ? '<br>' : h ? lastLine(p.runs) : '<br>')
  })
  return `<${tag}${scope}${span}${dir ?? ''}${styleAttr([align, lines, fill].filter(Boolean).join(';'))}>${inner.join('')}</${tag}>`
}

/** an open list, an <li> open in it */
interface OpenList {
  tag: 'ul' | 'ol'
  /** what makes it one list: its tag, its kind of number */
  key: string
  /** the number the next item would have by itself */
  next?: number
}

function htmlBlocks(items: Item[], ctx: HtmlCtx): string {
  const out: string[] = []
  // the text of a filled text box in an element with the fill
  if (items.some((i) => i.over)) {
    for (let a = 0, b = 0; a < items.length; a = b) {
      const over = items[a].over
      while (b < items.length && items[b].over === over) b++
      const h = htmlBlocks(items.slice(a, b).map((i) => ({ ...i, over: undefined })), ctx)
      if (h) out.push(over ? `<div class="box" style="${over}">\n${h}\n</div>` : h)
    }
    return out.join('\n')
  }
  // closing tags go on the line of the last item
  const lists: OpenList[] = []
  const closeTo = (n: number) => {
    while (lists.length > n) out[out.length - 1] += `</li></${lists.pop()!.tag}>`
  }
  // bookmarks of paragraphs with nothing to show go to what comes next
  let pending = ''
  const take = () => {
    const a = pending
    pending = ''
    return a
  }
  // empty lines wait for what comes after them: the last ones are not written (a cell must end in a paragraph, and has an
  // empty one after a table in it)
  let blanks = ''
  const levels = new ListLevels()
  const lines = () => {
    if (blanks) out.push(blanks)
    blanks = ''
  }
  const pre = (i: CodeItem) => {
    let code = i.paras.map((p) => codeText(p.runs)).join('\n')
    // (the line break before the end tag is not a line)
    if (code.endsWith('\n')) code += '\n'
    return `<pre><code${i.lang ? ` class="language-${hEsc(i.lang)}"` : ''}>${hEsc(code)}</code></pre>`
  }
  for (const i of items) {
    /** a block of code that is an item: its first paragraph has the marker */
    const item = i.t === 'code' && i.paras[0].marker ? i : undefined
    if (i.t !== 'p' && !item) {
      levels.apart()
      closeTo(0)
      lines()
      if (pending) out.push(take())
      if (i.t === 'code') {
        const at = i.paras.map((p) => anchors(p, ctx)).join('')
        out.push(at + pre(i))
      } else {
        // (another program reads the height of a row, and which ones are repeated, as Word writes them)
        const clip = ctx.as === 'clipboard'
        const row = (r: Cell[], ri: number) => `<tr${clip && i.of[ri].h ? ` style="height:${Number(i.of[ri].h)}pt${i.of[ri].exact ? ';mso-height-rule:exactly' : ''}"` : ''}>${r.map((c) => htmlCell(c, ctx, ri < i.heads)).join('')}</tr>`
        const rows = i.rows.map(row)
        if (clip && i.heads) rows.splice(0, i.heads, `<thead>${rows.slice(0, i.heads).join('\n')}</thead>`)
        // (each cell says the lines it has: one that says nothing has none)
        out.push(`<table${clip ? ' border="0" style="border-collapse:collapse"' : ''}${i.alt ? ` aria-label="${hEsc(i.alt)}"` : ''}>\n${rows.join('\n')}\n</table>`)
      }
      continue
    }
    const b = i.t === 'p' ? i.p : item!.paras[0]
    const level = item ? 0 : headingOf(b)
    const file = ctx.as === 'file'
    let list: ListItem | null = levels.item(b, file || !level)
    // a saved file's list is a numbered or a bulleted one, and a numbered heading an item of it
    if (file && list) list = { bullet: !/^[\da-zA-Z]{1,4}[.)]$/.test(list.label), depth: list.depth, label: list.label, delim: list.delim }
    const inner = item ? pre(item) : overFills(b.runs, ctx, (runs) => htmlInline(runs, !!level, ctx.images, file, ctx.as === 'clipboard', ctx.looks)).trim() + lastLine(b.runs)
    const at = anchors(b, ctx)
    const fill = ctx.fills ? fillCss(b.ps.shd) : ''
    if (list) {
      // a marker HTML cannot number by: the item has it as text (on the clipboard it is still a numbered item)
      const literal = !file && !list.bullet && list.n === undefined
      const tag = list.bullet || (literal && ctx.as !== 'clipboard') ? 'ul' : 'ol'
      const key = tag + (literal ? ' none' : (list.type ?? ''))
      const depth = list.depth + 1
      // a shallower item, or another kind of list at this depth: the deeper / other list ends
      closeTo(lists[depth - 1]?.key === key ? depth : depth - 1)
      lines()
      let value = ''
      const open = (first: boolean) => {
        const type = !first || !list.type || list.type === '1' ? '' : ` type="${list.type}"`
        const start = !first || list.n === undefined || list.n === 1 ? '' : ` start="${list.n}"`
        lists.push({ tag, key, ...(first && list.n !== undefined ? { next: list.n } : {}) })
        out.push(`<${tag}${type}${start}${styleAttr(literal ? 'list-style-type:none' : '')}>`)
      }
      if (depth > lists.length) {
        // deeper: a list inside the open item
        while (lists.length < depth) open(lists.length === depth - 1)
      } else {
        out[out.length - 1] += '</li>'
        const next = lists[depth - 1].next
        // (a list opened only to stand between has no item yet: its first counts from 1)
        if (list.n !== undefined && (next ?? 1) !== list.n) value = ` value="${list.n}"`
      }
      if (list.n !== undefined) lists[depth - 1].next = list.n + 1
      // (an item without text has its line, or it would be left out when read again as the first or the last: on the
      // clipboard that is right, it is where the selection ends)
      out.push(`<li${value}${dirOf(b, ctx)}${ownAttrs(b, ctx, '', true)}>${take()}${at}${fill && `<div style="${fill}">`}${literal ? markerText(list.label, ctx) : ''}${inner || (literal || ctx.as === 'clipboard' ? '' : '<br>')}${fill && '</div>'}`)
      continue
    }
    closeTo(0)
    const number = level ? listItem(b)?.label : ''
    const label = number ? markerText(number, ctx) : ''
    if (!inner && !label) {
      pending += at
      if (blankLine(b)) blanks += `${blanks && '\n'}<p${ownAttrs(b, ctx, '')}><br></p>`
      continue
    }
    lines()
    const tag = level ? `h${level}` : 'p'
    out.push(`<${tag}${dirOf(b, ctx)}${ownAttrs(b, ctx, [alignCss(b, ctx), fill].filter(Boolean).join(';'))}>${take()}${at}${label}${inner}</${tag}>`)
  }
  closeTo(0)
  // (empty lines that end what is copied are copied too)
  if (ctx.as !== 'page') lines()
  if (pending) out.push(pending)
  return out.join('\n')
}

/** the elements of a page's body for the blocks (see docxToHtml), for what `as` says */
export function docxBodyHtml(blocks: Block[], images?: Pictures, as: HtmlForm = 'page', looks = false): string {
  return htmlBlocks(walk(blocks), { images, as, ids: new Set(), looks })
}

/** a table made in the editor as what goes into the file saved over itself (see `mergeSource`) */
export const fileTable = (images: Pictures): MadeTable => (t, rtl) => htmlBlocks(walk([t]), { images, as: 'file', ids: new Set(), rtl })

/** The pictures of a document (paragraphs, table cells and text boxes) as data URLs, by part path; `part` reads a package part. */
export async function pictureData(blocks: Block[], part: (target: string) => Promise<Blob>): Promise<Pictures> {
  const targets = new Set<string>()
  const walk = (bs: Block[]) => {
    for (const b of bs) {
      if (b.t === 'p')
        for (const r of groupPictures(b.runs)) {
          if (r.t === 'img' && !r.hidden) targets.add(r.target)
          if (r.t === 'box') walk(r.blocks)
        }
      if (b.t === 'tbl') for (const row of b.rows) for (const c of row.cells) walk(c.blocks)
    }
  }
  walk(blocks)
  const out: Pictures = new Map()
  for (const t of targets) {
    try {
      const blob = await part(t)
      const bytes = new Uint8Array(await blob.arrayBuffer())
      let s = ''
      for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
      out.set(t, `data:${blob.type || 'application/octet-stream'};base64,${btoa(s)}`)
    } catch {
      // a missing part: the picture is left out
    }
  }
  return out
}

// ---------------------------------------------------------------- PPTX

/** the lines of a text's paragraphs, each with its bullet and a tab for each level below the first */
const bodyText = (t: TextBody | undefined) =>
  t
    ? t.paras
        .map((p) => {
          const indent = '\t'.repeat(p.lvl ?? 0)
          return indent + (p.bullet ? p.bullet.text + ' ' : '') + p.runs.map((r) => (r.br ? '\n' + indent : r.text)).join('')
        })
        .filter((l) => l.trim())
        .join('\n')
    : ''

/** the text of a slide's elements: shapes, tables, a diagram's shapes */
function elementsText(els: SlideEl[], out: string[]) {
  for (const el of els) {
    // (the frame of a linked picture says its description and address: no text of the slide)
    if (el.t === 'shape' && !el.linked) {
      const t = bodyText(el.text)
      if (t) out.push(t, '')
    } else if (el.t === 'table') {
      for (const row of el.rows) out.push(row.cells.filter((c) => !c.hidden).map((c) => bodyText(c.text).replace(/\s+/g, ' ').trim()).join('\t'))
      out.push('')
    } else if (el.t === 'diagram') elementsText(el.els, out)
  }
}

const isTitle = (el: SlideEl) => el.t === 'shape' && !!el.isTitle

/** Text of each slide (shapes, tables, diagrams, speaker notes). */
export function slidesToText(slides: SlideModel[]): string {
  const out: string[] = []
  for (const s of slides) {
    out.push(`Slide ${s.number ?? s.index + 1}`, '')
    // the title first, as an outline has it, wherever it is among the shapes
    elementsText([...s.els].sort((a, b) => Number(isTitle(b)) - Number(isTitle(a))), out)
    if (s.notes?.trim()) out.push('Notes:', s.notes.trim(), '')
    out.push('')
  }
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim() + '\n'
}

// ---------------------------------------------------------------- CSV

/** RFC 4180 output (CRLF; fields with separators, quotes or line breaks are quoted). */
export { toCsv } from '../../core/convert'
