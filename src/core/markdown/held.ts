/**
 * What a Markdown file can hold of a document: a flat list of units, one for each paragraph (or table) of the document
 * the file opens as. The reader of a file makes them of its tree (`unitsOfSource`), the save makes them of the edited
 * document (`unitsOfDoc`), and a saved text is right when it reads as the same units as the document (`same`).
 * Everything a document may hold besides (colors, sizes, alignment, merged cells…) is left out here, on purpose.
 */
import { cleanAddress, cleanAlt } from '../docx/away'
import { diagramAlt, FENCE_LANG, renderDiagrams, type DiagramImage, type DiagramLang } from '../diagram'
import type { Block as DocBlock, Inline as DocInline, Paragraph, Table } from '../docx/types'
import { hash128, hexOf } from '../hash'
import { dataPicture } from '../htmlimport'
import { bare, safeHref } from '../url'
import { parseSource, type Source } from './blocks'
import { normalizeLabel, type References } from './inline'
import { alignmentIn, takeAround, type Around, BOLD, CODE, HIGHLIGHT, ITALIC, MAX_WRAPS, readTag, SMALL, STRIKE, SUB, SUP, UNDER, grantedBits, wrapId } from './inlinehtml'
import { cellsBlock, htmlBlock, type HtmlBlock } from './htmlblock'
import { MAX_WITHIN, quotesWithin } from './quotebar'
import type { Lost } from './save'
import type { Block, Construct, Inline } from './tree'

export { BOLD, CODE, HIGHLIGHT, ITALIC, SMALL, STRIKE, SUB, SUP, UNDER } from './inlinehtml'

export interface Run {
  /** the text; "\n" alone is a hard line break */
  t: string
  m: number
  href?: string
  math?: { tex: string; delim: '$' | '$$' }
  /** a picture: which one, by what it shows (see `PictureIds`) */
  pic?: number
  /** the address of a picture that is not in the document, as it is named (see `away` of `Inline`) */
  at?: string
  /** an address the source has in angle brackets, and it stays in them */
  angle?: boolean
  /** the mark of a footnote of the file: its number (the text is the mark as written, `[^label]`: a label is one in any case) */
  note?: number
  /** what is written for it as it is: the construct of the file it is */
  raw?: string
  alt?: string
  /**
   * Which constructs of the file it was read from show as this text (their `id`s, with spaces between). It goes where
   * the text goes; text typed anew has none of its own. A save writes a construct by this, never by what it looks like.
   */
  mk?: string
  /** a link written with a title, a reference or brackets of its own: the construct (set by the save, from `mk`) */
  link?: Construct
  /** the elements of HTML around it, the outermost first, and what is written before and behind it (set by the save, from `mk`) */
  wraps?: Construct[]
  pre?: string
  post?: string
  /** those of them that had a space on each side */
  spaced?: string[]
}

/** where a unit stands in a list and in quotes */
interface Place {
  /** quotes around it */
  q: number
  /** list items around it, its own included */
  depth: number
}

export type Unit =
  | (Place & {
      k: 'text'
      /** heading level (0: none) */
      h: number
      /** the list it is an item of: none, bullets, numbers */
      list: 0 | 1 | 2
      /** the number an item of a numbered list shows */
      num: number
      runs: Run[]
    })
  | (Place & { k: 'code'; lang: string; text: string })
  | (Place & { k: 'rule' })
  /** a block of HTML: its source, as one */
  | (Place & { k: 'html'; text: string })
  | { k: 'table'; q: 0; depth: 0; align: string[]; rows: Run[][][] }

/** a unit of a file, and where it stands there */
export type SourceUnit = Unit & {
  /** its first and last line */
  from: number
  to: number
  /** the number the editor gives its (first) paragraph, counted from 1 in reading order */
  pid: number
  /** how many paragraphs it is */
  paras: number
  /** what its text holds that is more than text */
  made: Construct[]
  /** the quotes ("q") and list items ("l") around it, the outermost first */
  around: string
  /** a heading the file has over two lines with a hard break between, which a heading of the document does not say */
  broke?: boolean
  /** an item whose first line is also the first line of the block it begins with (`- ```sh`) */
  shares?: boolean
  /**
   * An item that begins with a block of code or a quote, whose paragraph has the item's bullet or number: the item is no
   * paragraph of its own, and its `pid` is `ITEM_PID` before that one's. How many quotes begin in the item.
   */
  leads?: number
  /** an item: the list it is one of */
  listId?: object
  /** an item of a numbered list: the number its list starts at */
  start?: number
  /** a drawn diagram (a paragraph of one picture): its drawing */
  image?: DiagramImage
  /** an item whose lines hold a block of HTML that shows nothing */
  hides?: boolean
  /** a block of HTML: what it shows */
  html?: HtmlBlock
  /** how elements of the file around it align it: see `takeAround` */
  al?: 'center' | 'right' | 'justify'
  /** pictures of the file it holds, as they are written there: alt and address */
  pictures?: { pic: number; alt: string; src: string; width?: number; height?: number; tag?: { lit: string; alt: string } }[]
}

/** the deepest quote a document can say (see QUOTE_SPACE: a border's space ends at 31 points) */
const MAX_QUOTE = 25

/** see `leads` */
export const ITEM_PID = 0.5

/** how many quotes begin in an item before its first paragraph or its first block of code, when that can have the item's marker */
function leadsOf(head: Block | undefined, quotes = 0): number | undefined {
  if (head?.t === 'quote') return quotes < MAX_WITHIN ? leadsOf(head.children[0], quotes + 1) : undefined
  // (a diagram is a picture)
  if (head?.t === 'code') return FENCE_LANG[head.lang] ? undefined : quotes
  return quotes && (head?.t === 'paragraph' || head?.t === 'heading') ? quotes : undefined
}

/** a raster picture of a data: URL: the only kind a document is given */
export const DATA_PICTURE = /^data:image\/(png|jpe?g|gif|bmp|webp);base64,/i

// ---------------------------------------------------------------- runs as a file can hold them

/** whether an entry of `settle` is white space: each is all of it or none */
const space = (t: string) => t[0] === ' ' || t[0] === '\t'
const PARTS = /\n|[ \t\r]+|[^\n \t\r]+/g

/** the marks a paragraph's style gives all of it, which its runs need not say (and a file cannot take off) */
const given = (h: number) => (h >= 5 ? ITALIC : h ? BOLD : 0)

/** whether a run is a `$$` formula whose closing (`end`) or opening sign has a line of its own */
export const ownLine = (r: Run | undefined, end: boolean) => r?.math?.delim === '$$' && (end ? /\n[ \t]*$/ : /^[ \t]*\n/).test(r.math.tex)

/**
 * A heading and a cell are one line of a file, so a formula in them is one too: a line's end is a space to TeX, but for
 * one that ends a comment, which stays.
 */
const oneLine = (runs: Run[]) =>
  runs.map((r) => (r.math && r.math.tex.includes('\n') && !/(?<!\\)%/.test(r.math.tex) ? { ...r, math: { ...r.math, tex: r.math.tex.replace(/\s+/g, ' ').trim() } } : r))

/** runs without the space a line's end left beside a formula on lines of its own, which is shown as a block: it shows nothing */
function besideOwnLines(runs: Run[]): Run[] {
  if (!runs.some((r) => ownLine(r, true))) return runs
  const out = [...runs]
  runs.forEach((r, i) => {
    for (const [end, way] of [[true, 1], [false, -1]] as const) {
      if (!ownLine(r, end)) continue
      for (let k = i + way; out[k] && !out[k].math && out[k].pic === undefined && out[k].t !== '\n'; k += way) {
        out[k] = { ...out[k], t: out[k].t.replace(way > 0 ? /^[ \t]+/ : /[ \t]+$/, '') }
        if (out[k].t) break
      }
    }
  })
  return out.filter((r) => r.t || r.math || r.pic !== undefined)
}

/**
 * Runs as they compare: white space takes only the marks both its neighbours have (`**a **` cannot be written), none
 * stands at the ends of a paragraph or beside a hard break, and runs that look alike are one.
 */
export function settle(runs: Run[], drop = 0): Run[] {
  // one entry a stretch of white space, a stretch of anything else, a break, a formula or a picture
  const chars: Run[] = []
  for (const r of runs) {
    if (r.math || r.pic !== undefined) chars.push({ ...r, m: 0 })
    else {
      const href = r.href
      for (const [t] of r.t.matchAll(PARTS)) chars.push(t === '\n' ? { t, m: 0, ...(r.mk ? { mk: r.mk } : {}) } : { t: t.includes('\r') ? t.replace(/\r/g, ' ') : t, m: r.m & ~drop, ...(href ? { href } : {}), ...(r.mk ? { mk: r.mk } : {}), ...(r.note ? { note: r.note } : {}) })
    }
  }
  // the spaces at the ends and beside a break
  const kept: Run[] = []
  for (let i = 0; i < chars.length; i++) {
    const c = chars[i]
    if (space(c.t) && (!kept.length || kept[kept.length - 1].t === '\n')) continue
    if (c.t === '\n') while (kept.length && space(kept[kept.length - 1].t)) kept.pop()
    kept.push(c)
  }
  while (kept.length && (space(kept[kept.length - 1].t) || kept[kept.length - 1].t === '\n')) kept.pop()
  // (a formula and a footnote's mark say no link: a space beside them is of the link of the text beyond them)
  const within = (r: Run | undefined) => !!r && (!!r.math || !!r.note || space(r.t))
  let before: Run | undefined
  let next = 0
  for (let i = 0; i < kept.length; ) {
    if (!space(kept[i].t)) {
      if (!within(kept[i])) before = kept[i]
      i++
      continue
    }
    let j = i
    while (j < kept.length && space(kept[j].t)) j++
    const a = kept[i - 1]
    const b = kept[j]
    for (next = Math.max(next, j); within(kept[next]); ) next++
    const [left, right] = kept[i].href ? [before, kept[next]] : [a, b]
    for (let k = i; k < j; k++) {
      // (in a code span a space is a space of code)
      // (a space is of a link only when it was: two links to one address stay two)
      const own = kept[k].href
      const mk = shared(kept[k].mk, left?.mk, right?.mk)
      // (underline, marking and small text are an element's: a space between two elements has none of them)
      kept[k] = { t: kept[k].t, m: a.m & b.m & ~((UNDER | HIGHLIGHT | SMALL) & ~grantedBits(mk)), ...(own && left?.href === own && right?.href === own ? { href: own } : {}), ...(mk ? { mk } : {}) }
    }
    i = j
  }
  const out: Run[] = []
  for (const c of kept) {
    const last = out[out.length - 1]
    if (last && !c.math && !last.math && c.pic === undefined && last.pic === undefined && last.t !== '\n' && c.t !== '\n' && last.m === c.m && last.href === c.href && last.mk === c.mk) last.t += c.t
    else out.push({ ...c })
  }
  return out
}

/** the marks in all of the three */
function shared(own?: string, a?: string, b?: string): string | undefined {
  if (!own || !a || !b) return undefined
  if (own === a && own === b) return own
  const [x, y] = [a.split(' '), b.split(' ')]
  return own.split(' ').filter((id) => x.includes(id) && y.includes(id)).join(' ') || undefined
}

/** which text of a unit carries which marks: what `same` does not compare */
export function marksKey(u: Unit): string {
  const lists = u.k === 'text' ? [u.runs] : u.k === 'table' ? u.rows.flat() : []
  let out = ''
  lists.forEach((runs, list) => {
    let at = 0
    let last: [string, number, number] | undefined
    for (const r of runs) {
      const n = r.math || r.pic !== undefined ? 1 : r.t.length
      if (r.mk) {
        // (a copy pasted stands for what the file's own does: see `constructOf`)
        const mk = r.mk.replace(/~[\da-z]+/g, '')
        if (last && last[0] === mk && last[2] === at) last[2] += n
        else {
          if (last) out += `${list}:${last.join()};`
          last = [mk, at, at + n]
        }
      }
      at += n
    }
    if (last) out += `${list}:${last.join()};`
  })
  return out
}

/** whether two units are the same to a file; `numbers`: the numbers their items show count too */
export function same(a: Unit, b: Unit, numbers = true): boolean {
  if (a.k !== b.k || a.q !== b.q || a.depth !== b.depth) return false
  return key(a, numbers) === key(b, numbers)
}

/** runs as they are told apart: a link an address makes of itself, written bare, is the text to a file */
function runKey(runs: Run[]): string {
  const out: unknown[][] = []
  let text: unknown[] | undefined
  for (const r of besideOwnLines(runs)) {
    if (r.math || r.pic !== undefined) {
      out.push(r.math ? [r.math.delim, r.math.tex] : [r.pic, r.alt ?? '', r.href ?? ''])
      text = undefined
      continue
    }
    // (a footnote's mark is not the text that reads like it)
    if (r.note) {
      out.push(['^', normalizeLabel(r.t), r.m])
      text = undefined
      continue
    }
    const href = r.href && !bare(r.t, r.href) ? r.href : ''
    if (text && r.t !== '\n' && text[0] !== '\n' && text[1] === r.m && text[2] === href) text[0] += r.t
    else out.push((text = [r.t, r.m, href]))
  }
  return JSON.stringify(out)
}

export function key(u: Unit, numbers = true): string {
  const at = `${u.k} ${u.q} ${u.depth} `
  if (u.k === 'text') return at + `${u.h} ${u.list} ${numbers && u.list === 2 ? u.num : 0} ${runKey(u.runs)}`
  if (u.k === 'code') return at + JSON.stringify([u.lang, u.text])
  // (the spaces of a blank line are not there again when the block stands in an item or a quote)
  if (u.k === 'html') return at + u.text.replace(/^[ \t]+$/gm, '')
  if (u.k === 'table') return at + JSON.stringify(u.align) + u.rows.map((r) => r.map(runKey).join()).join(';')
  return at
}

/** a text paragraph of nothing is none: a file has no way to say it (an empty list item is one) */
export const nothing = (u: Unit) => u.k === 'text' && !u.list && !u.runs.length

// ---------------------------------------------------------------- of a file

const drawn = new Map<string, DiagramImage[] | null>()

/** the pictures of a diagram's source, or null when it cannot be drawn (and is shown as code) */
function diagrams(lang: DiagramLang, src: string): DiagramImage[] | null {
  const id = `${lang}\n${src}`
  let out = drawn.get(id)
  if (out === undefined) {
    try {
      out = renderDiagrams(lang, src)
    } catch {
      out = null
    }
    if (drawn.size > 50) drawn.clear()
    drawn.set(id, out)
  }
  return out
}

export interface SourceUnits {
  units: SourceUnit[]
  source: Source
  /** the constructs that runs are marked with, by their `id` */
  marked: Map<string, Construct>
  /** the footnotes, by their numbers */
  notes: SourceNote[]
}

/** a footnote of a file */
export interface SourceNote {
  /** `[^label]`, as it is defined */
  mark: string
  /** how each of its marks is written, in the order of the text, and the paragraph (`pid`) of its unit */
  marks: { t: string; pid: number }[]
  /** the mark of the runs that show it (see `Run.mk`), without which of them it is */
  id: string
  /** its first and last line */
  from: number
  to: number
  units: SourceUnit[]
}

/** the mark of the `n`th run that shows the footnote: each has one of its own, so that two that touch are two */
const noteMark = (note: SourceNote, n: number) => `${note.id}~${n.toString(36)}`

/** what the tags of `TAG` say of the text between them */
const TAGS: Record<string, number> = { strong: BOLD, em: ITALIC, del: STRIKE, sup: SUP, sub: SUB }

/** what a document can say of the look of a footnote's mark, which is raised by itself */
const ofNote = (m: number) => m & (BOLD | ITALIC | STRIKE)

/** tables of HTML one in another that are shown as such, at most; the cells of a deeper one stand one after the other */
const MAX_TABLES = 4

/** what a part of a text (the Markdown in a cell, see htmlcells.ts) is read with */
export interface Whole {
  /** the link definitions and footnotes of the text */
  refs: References
  /** see `SourceUnits`: its constructs get their marks in the order of the text */
  marked: Map<string, Construct>
  notes: SourceNote[]
  /** how what is around the part aligns it */
  al: SourceUnit['al'] | ''
  /** in how many tables of the text the part stands */
  deep: number
}

/** the units of a Markdown text, in the order of the document it opens as; `whole`: the text is a part of that one */
export function unitsOfSource(md: string, whole?: Whole): SourceUnits {
  const source = parseSource(md, true, whole?.refs, (whole?.deep ?? 0) < MAX_TABLES)
  let units: SourceUnit[] = []
  let pid = 1
  // (those named by an address are numbered by it, as a document's are; each of the others has a number of its own, as
  // the part that will hold it)
  const pictures: PictureIds = new Map()
  const another = () => numberOf(pictures, `#${pictures.size}`)
  let afterTable = false
  let chain = ''
  // the marks of the file's constructs, the same for every reading of one text: which in order, and how it is written.
  // (Text pasted from another document can then name only a construct that is written as its own was.)
  const marked = whole?.marked ?? new Map<string, Construct>()
  const mark = (c: Construct): string | undefined => {
    // (what the document says by itself needs no mark: a formula, a picture it holds; `<b>…</b>` is its bold)
    if (c.kind === 'math' || (c.kind === 'picture' && /^data:/i.test(c.target ?? '') && !c.lit.startsWith('<')) || c.kind === 'tag') return undefined
    if (!c.id) marked.set((c.id = wrapId(`${hexOf(hash128(c.lit), 8)}.${marked.size + 1}`, c.kind === 'wrap' ? (c.bits ?? 0) : 0)), c)
    return c.id
  }
  // (a part has the footnotes of the whole, and of their marks its own)
  const notes = whole ? whole.notes.map((n): SourceNote => ({ ...n, marks: [] })) : source.notes.map((n, k): SourceNote => {
    const lit = `[^${n.label}]`
    const id = `${hexOf(hash128(lit), 8)}.n${k + 1}`
    marked.set(id, { kind: 'footnote', lit, shown: lit, id })
    return { mark: lit, marks: [], id, from: n.lines[0], to: n.lines[1], units: [] }
  })
  let noted = 0
  const marks = (before: string | undefined, c: Construct | undefined) => {
    const id = c && mark(c)
    return id ? (before ? `${before} ${id}` : id) : before
  }
  const lines = (node: object, fallback: [number, number]) => source.at.get(node) ?? fallback

  const add = (u: Unit, from: number, to: number, extra: Partial<SourceUnit> = {}, paras = 1) => {
    // (two tables in a row are kept apart by a paragraph of their own: see the writer of the document)
    const shown = extra.html?.paras
    if (afterTable && (u.k === 'table' || !!shown?.[0].table)) pid++
    afterTable = u.k === 'table' || !!shown?.[shown.length - 1].table
    units.push({ ...u, q: Math.min(u.q, MAX_QUOTE), from, to, pid: paras ? pid : pid - ITEM_PID, paras, made: [], around: chain, ...extra } as SourceUnit)
    pid += paras
  }

  /** the runs of inline nodes; `found`: told the pictures in them */
  const runsOf = (nodes: Inline[], found: { pic: number; alt: string; src: string }[]): Run[] => {
    const out: Run[] = []
    // the tags still open, by name: where the text of each stands, and the runs after it
    const open: Record<string, number[]> = {}
    const tag = (text: string) => {
      const [, end, name] = /^<(\/?)(\w+)>$/.exec(text)!
      const from = end ? open[name]?.pop() : undefined
      if (!end) (open[name] ??= []).push(out.length)
      // (an end with no start, like a start with no end, stays as typed)
      if (from !== undefined) {
        const bit = TAGS[name]
        // (raised and lowered at once is neither in a document: the inner one of the two holds)
        const not = bit & (SUP | SUB) ? SUP | SUB : 0
        for (let k = from + 1; k < out.length; k++) if (!out[k].math && out[k].pic === undefined && !(out[k].m & not)) out[k].m |= out[k].note ? ofNote(bit) : bit
        out[from].t = ''
        return
      }
      out.push({ t: text, m: 0 })
    }
    /** the pieces of HTML, each where it stands among the runs */
    const pieces: { at: number; run: Run; made: Construct }[] = []
    const walk = (list: Inline[], m: number, href: string | undefined, mk?: string) => {
      for (const n of list) {
        const link = { ...(href ? { href } : {}), ...(mk ? { mk } : {}) }
        const own = (c: Construct | undefined) => {
          const all = marks(mk, c)
          return all ? { mk: all } : {}
        }
        if (n.t === 'text' && n.tag) tag(n.text)
        else if (n.t === 'html') {
          // (as typed until it is known what it is)
          const run: Run = { t: n.lit.replace(/\n/g, ' '), m, ...link }
          pieces.push({ at: out.length, run, made: n.made })
          out.push(run)
        } else if (n.t === 'text') out.push({ t: n.text.replace(/\n/g, ' '), m, ...link, ...own(n.made) })
        else if (n.t === 'br') out.push({ t: '\n', m: 0 })
        else if (n.t === 'code') out.push({ t: n.text, m: m | CODE, ...link })
        else if (n.t === 'math') out.push({ t: '', m: 0, math: { tex: n.tex, delim: n.display ? '$$' : '$' } })
        else if (n.t === 'note') {
          // (in a link it is none of it; however it is written here, it is the same mark)
          const { mark, marks, id } = notes[n.note.number - 1]
          const t = n.made?.lit ?? mark
          marks.push({ t, pid })
          if (n.made) Object.assign(n.made, { lit: mark, shown: mark, id })
          out.push({ t, m: ofNote(m), note: n.note.number, mk: noteMark(notes[n.note.number - 1], noted++) })
        } else if (n.t === 'link') {
          const [from, had] = [out.length, n.made?.id]
          walk(n.children, m, href ?? safeHref(n.href), safeHref(n.href) && !href ? marks(mk, n.made) : mk)
          // (around a formula or a footnote's mark only: nothing in the document says that it is a link)
          if (n.made?.id && !had && !out.slice(from).some((r) => r.pic !== undefined || (r.href && r.t.trim()))) {
            marked.delete(n.made.id)
            delete n.made.id
          }
        } else if (n.t === 'image') {
          picture(n.src, cleanAlt(plain(n.children)), n.made, m, link, own)
        } else walk(n.children, m | (n.t === 'strong' ? BOLD : n.t === 'em' ? ITALIC : STRIKE), href, mk)
      }
    }
    const picture = (src: string, alt: string, made: Construct | undefined, _m: number, link: Partial<Run>, own: (c: Construct | undefined) => Partial<Run>, size?: { width: number; height: number }, into?: Run) => {
      const put = (r: Run) => (into ? Object.assign(into, r) : out.push(r))
      const held = DATA_PICTURE.test(src) && !!dataPicture(src, 0, 0)
      const pic = held ? another() : numberOf(pictures, cleanAddress(src))
      const tag = held && made?.lit.startsWith('<') ? { tag: { lit: made.lit, alt } } : {}
      // (the size alone: `size` is the tag read, whose address and alt text are not cleaned)
      found.push({ pic, alt, src: held ? src : cleanAddress(src), ...(size ? { width: size.width, height: size.height } : {}), ...tag })
      // (not in the document, and nothing is fetched: known by its address and alt text)
      if (made) made.alt = alt
      if (held) {
        // (a picture of the document says no mark: a tag of one is told to the save by `tag`, and is a construct of the file)
        if (made?.lit.startsWith('<')) own(made)
        put({ t: '', m: 0, pic, ...(alt ? { alt } : {}), ...link })
        return
      }
      put({ t: '', m: 0, pic, at: cleanAddress(src), ...(alt ? { alt } : {}), ...link, ...own(made) })
    }
    walk(nodes, 0, undefined)
    if (pieces.length) html(out, pieces, picture)
    // (what stayed as typed is marked, so that a save writes it as it was)
    for (const { run, made } of pieces) if (made.kind === 'html' && run.t) run.mk = marks(run.mk, made)
    // (what was made into something else is gone)
    return out.filter((r) => r.t !== '' || r.math || r.pic !== undefined)
  }

  /** what says no mark in the document: a picture it holds, as one of a `data:` address, a formula, the mark of a footnote */
  const held = (r: Run) => (r.pic !== undefined && !r.at) || !!r.math || !!r.note

  /** what the pieces of HTML of a text do to its runs */
  const html = (
    out: Run[],
    pieces: { at: number; run: Run; made: Construct }[],
    picture: (src: string, alt: string, made: Construct | undefined, m: number, link: Partial<Run>, own: (c: Construct | undefined) => Partial<Run>, size?: { width: number; height: number }, into?: Run) => void,
  ) => {
    type Piece = (typeof pieces)[number]
    const open = new Map<string, { piece: Piece; tag: Extract<ReturnType<typeof readTag>, { t: 'open' }> }[]>()
    let depth = 0
    const wraps: { from: Piece; to: Piece; tag: Extract<ReturnType<typeof readTag>, { t: 'open' }> }[] = []
    /** what shows nothing, to be anchored to the text beside it; `run`: the one where it stands */
    const points: Piece[] = []
    const point = (p: Piece) => {
      p.run.t = ''
      p.made.kind = 'point'
      p.made.shown = ''
      points.push(p)
    }
    const pieceOf = new Map(pieces.map((p) => [p.run, p]))
    /** whether there is text before and behind each run: a line break at an end of a text is not kept by the document */
    const texts = out.map((r) => r.math !== undefined || r.pic !== undefined || (!pieceOf.has(r) && !!r.t.trim()))
    const first = texts.indexOf(true)
    const last = texts.lastIndexOf(true)
    for (const piece of pieces) {
      const { run, made, at } = piece
      const tag = readTag(made.lit)
      if (tag.t === 'br') {
        made.shown = ''
        if (first < 0 || at < first || at > last) point(piece)
        else {
          made.kind = 'br'
          run.t = '\n'
          run.m = 0
          delete run.href
          run.mk = marks(run.mk, made)
        }
      } else if (tag.t === 'point') point(piece)
      else if (tag.t === 'img') {
        made.kind = 'picture'
        made.target = tag.src
        made.shown = ''
        const link = { ...(run.href ? { href: run.href } : {}), ...(run.mk ? { mk: run.mk } : {}) }
        run.t = ''
        picture(tag.src, cleanAlt(tag.alt), made, run.m, link, (c) => ({ mk: marks(link.mk, c) }), tag, run)
      } else if (tag.t === 'open' && depth < MAX_WRAPS) {
        depth++
        const list = open.get(tag.name)
        if (list) list.push({ piece, tag })
        else open.set(tag.name, [{ piece, tag }])
      } else if (tag.t === 'close') {
        const from = open.get(tag.name)?.pop()
        if (from) {
          depth--
          wraps.push({ from: from.piece, to: piece, tag: from.tag })
        }
      }
    }
    // the elements from the outermost in: their marks on their text
    wraps.sort((a, b) => a.from.at - b.from.at)
    const tagged = pieceOf
    for (const w of wraps) {
      const { from, to, tag } = w
      // (in an element with nothing to show: a part of that one)
      if (from.made.kind === 'end') continue
      let text = false
      for (let k = from.at + 1; k < to.at && !text; k++) text = out[k].math !== undefined || out[k].pic !== undefined || (tagged.has(out[k]) ? out[k].t === '\n' : out[k].t !== '')
      from.made.shown = to.made.shown = ''
      from.run.t = ''
      to.run.t = ''
      to.made.kind = 'end'
      if (!text) {
        // (an element with nothing to show in it is one thing)
        from.made.lit = from.made.lit + out.slice(from.at + 1, to.at).map((r) => pieceOf.get(r)?.made.lit ?? '').join('') + to.made.lit
        for (let k = from.at + 1; k < to.at; k++) {
          const inner = pieceOf.get(out[k])
          if (!inner) continue
          inner.made.kind = 'end'
          // (and shows nothing of its own, nor stands anywhere by itself)
          inner.run.t = ''
          const listed = points.indexOf(inner)
          if (listed >= 0) points.splice(listed, 1)
        }
        point(from)
        continue
      }
      const href = tag.href === undefined ? undefined : safeHref(tag.href)
      Object.assign(from.made, { kind: 'wrap', end: to.made.lit, bits: tag.bits, ...(href ? { href } : {}) })
      // (around pictures the document holds only, no run says the mark: none is made, and it is of its unit as it is)
      let said = false
      for (let k = from.at + 1; k < to.at && !said; k++) said = !held(out[k]) && (!tagged.has(out[k]) || out[k].pic !== undefined || out[k].t === '\n')
      const id = said ? mark(from.made)! : undefined
      const not = tag.bits & (SUP | SUB) ? SUP | SUB : 0
      for (let k = from.at + 1; k < to.at; k++) {
        const r = out[k]
        if (tagged.has(r) && r.pic === undefined && r.t !== '\n') continue
        if (!r.math && r.pic === undefined && !(r.m & not)) r.m |= r.note ? ofNote(tag.bits) : tag.bits
        if (r.pic !== undefined) r.m |= tag.bits
        if (id && !held(r)) r.mk = r.mk ? `${r.mk} ${id}` : id
        if (href && !r.href && !r.math && r.t !== '\n') r.href = href
      }
    }
    // each point beside the text before it and the text behind it (a picture of the document says no mark: none is beside it)
    if (!points.length) return
    const behind = new Map<number, string[]>()
    const before = new Map<number, string[]>()
    const real = (k: number) => !held(out[k]) && (!tagged.has(out[k]) || out[k].pic !== undefined) && (out[k].math !== undefined || out[k].pic !== undefined || /\S/.test(out[k].t))
    // (none to stand beside: it is of its unit as it is, and no mark names it)
    if (!out.some((_, k) => real(k))) return
    let next = 0
    let text = -1
    const waiting: string[] = []
    const places = points.sort((a, b) => a.at - b.at)
    for (let k = 0; k <= out.length; k++) {
      while (next < places.length && places[next].at === k) {
        const c = places[next].made
        const [a, z] = [/\s$/.test(out[places[next].at - 1]?.t ?? ''), /^\s/.test(out[places[next].at + 1]?.t ?? ' ')]
        c.leans = a && !z
        c.spaced = a && z
        next++
        const id = mark(c)
        if (!id) continue
        const twin: Construct = { ...c, id: `${id}b`, twin: c }
        marked.set(twin.id!, twin)
        if (text >= 0) (behind.get(text) ?? behind.set(text, []).get(text)!).push(id)
        waiting.push(twin.id!)
      }
      if (k < out.length && real(k)) {
        if (waiting.length) before.set(k, waiting.splice(0))
        text = k
      }
    }
    if (!behind.size && !before.size) return
    // (each anchor is one character of its own)
    const split: Run[] = []
    out.forEach((r, k) => {
      const [a, z] = [before.get(k), behind.get(k)]
      const with_ = (run: Run, ids: string[] | undefined): Run => (ids ? { ...run, mk: [run.mk, ...ids].filter(Boolean).join(' ') } : run)
      if (!a && !z) split.push(r)
      else if (r.math || r.pic !== undefined) split.push(with_(with_(r, a), z))
      else {
        const trimmed = r.t.replace(/^\s+/, '')
        const lead = r.t.length - trimmed.length
        const body = trimmed.replace(/\s+$/, '')
        const head = String.fromCodePoint(body.codePointAt(0)!)
        const tail = Array.from(body.slice(-2)).at(-1)!
        if (lead) split.push({ ...r, t: r.t.slice(0, lead) })
        if (a && body.length === head.length) split.push(with_(with_({ ...r, t: head }, a), z))
        else {
          const from = a ? head.length : 0
          const to = z ? body.length - tail.length : body.length
          if (a) split.push(with_({ ...r, t: head }, a))
          if (to > from) split.push({ ...r, t: body.slice(from, to) })
          if (z) split.push(with_({ ...r, t: body.slice(Math.max(from, to)) }, z))
        }
        if (body.length + lead < r.t.length) split.push({ ...r, t: r.t.slice(lead + body.length) })
      }
    })
    out.length = 0
    for (const r of split) out.push(r)
  }

  const madeOf = (nodes: Inline[]) => source.constructs.get(nodes) ?? []

  interface Item {
    list: 1 | 2
    num: number
    start: number
    listId: object
    checked?: boolean
  }

  /** `al`: how what is around in the file aligns it */
  const textUnit = (children: Inline[], h: number, q: number, depth: number, from: number, to: number, al: SourceUnit['al'], item?: Item) => {
    const found: { pic: number; alt: string; src: string }[] = []
    let runs = runsOf(children, found)
    if (item?.checked !== undefined) runs = [{ t: item.checked ? '☑ ' : '☐ ', m: 0 }, ...runs]
    let settled = settle(runs, given(h))
    // (as `unitsOfDoc` has it: an unedited heading is the one the file has)
    // (but for a `<br>`, which a heading of the file says as well)
    const broke = !!h && settled.some((r) => r.t === '\n' && !r.mk)
    if (broke) settled = settle(settled.map((r) => (r.t === '\n' && !r.mk ? { ...r, t: ' ', m: 0 } : r)), given(h))
    add(
      { k: 'text', h, q, depth, list: item?.list ?? 0, num: item?.num ?? 0, runs: h ? oneLine(settled) : settled },
      from,
      to,
      { made: madeOf(children), ...(al ? { al } : {}), ...(broke ? { broke } : {}), ...(item ? { listId: item.listId, start: item.start } : {}), ...(found.length ? { pictures: found } : {}) },
    )
  }

  /** (nothing of a footnote's text is a mark of one) */
  let inNote = false
  const known = new Map<Block, HtmlBlock | undefined>()
  /** what a block of HTML shows, a table with Markdown in its cells too */
  const shownOf = (b: Block & { t: 'html' }, al: SourceUnit['al']): HtmlBlock | undefined => {
    if (!b.cells) return htmlBlock(b.text)
    if (!known.has(b)) known.set(b, cellsBlock(b.cells, al ?? '', (text, side) => unitsOfSource(text, { refs: inNote ? { ...source.refs, notes: undefined } : source.refs, marked, notes, al: side, deep: (whole?.deep ?? 0) + 1 })))
    return known.get(b)
  }
  /** the blocks of an item; a table at its start that cannot be shown as one is its pieces, the first of them the item's first */
  const inItem = (blocks: Block[], al: SourceUnit['al']): Block[] => {
    const [head] = blocks
    return head?.t === 'html' && head.cells && !shownOf(head, al) ? [...head.cells.blocks, ...blocks.slice(1)] : blocks
  }
  const walk = (blocks: Block[], q: number, depth: number, around: [number, number], outer = '') => {
    // (opened in this container and not ended in it: they end with it)
    const open: Around = []
    const todo = blocks.slice().reverse()
    while (todo.length) {
      const b = todo.pop()!
      const [from, to] = lines(b, around)
      const al = alignmentIn(open, outer)
      const aligned = al ? { al } : {}
      if (b.t === 'paragraph') textUnit(b.children, 0, q, depth, from, to, al)
      else if (b.t === 'heading') textUnit(b.children, b.level, q, depth, from, to, al)
      else if (b.t === 'rule') add({ k: 'rule', q, depth }, from, to)
      else if (b.t === 'html') {
        // (one that shows nothing, as a comment, is no unit: its lines stay in the file as blank ones do)
        const shown = shownOf(b, al)
        // (a table that cannot be shown as one: its pieces, one after the other)
        if (!shown && b.cells) {
          for (let k = b.cells.blocks.length - 1; k >= 0; k--) todo.push(b.cells.blocks[k])
          continue
        }
        if (shown) add({ k: 'html', q, depth, text: b.text }, from, to, { html: shown, ...aligned }, shown.count)
        takeAround(shown?.filled?.html ?? b.text, open)
      }
      else if (b.t === 'code') {
        const lang = FENCE_LANG[b.lang]
        const text = b.text.replace(/\n$/, '')
        const images = lang ? diagrams(lang, text) : null
        if (images)
          for (const image of images) {
            const run: Run = { t: '', m: 0, pic: another(), alt: diagramAlt(lang!, image) }
            add({ k: 'text', q, depth, h: 0, list: 0, num: 0, runs: [run] }, from, to, { image })
          }
        else add({ k: 'code', q, depth, lang: b.lang, text }, from, to)
      } else if (b.t === 'quote') {
        chain += 'q'
        walk(b.children, q + 1, depth, [from, to], al)
        chain = chain.slice(0, -1)
      } else if (b.t === 'table') {
        const found: { pic: number; alt: string; src: string }[] = []
        const rows = [b.head, ...b.rows].map((r, y) => r.map((c) => oneLine(settle(runsOf(c, found), y ? 0 : BOLD))))
        const made = [b.head, ...b.rows].flatMap((r) => r.flatMap(madeOf))
        const cells = rows.reduce((n, r) => n + r.length, 0)
        add({ k: 'table', q: 0, depth: 0, align: b.align, rows }, from, to, { made, ...aligned, ...(found.length ? { pictures: found } : {}) }, cells)
      } else {
        const listId = {}
        b.items.forEach((item, n) => {
          const [first, last] = lines(item, [from, to])
          const own: Item = { list: b.ordered ? 2 : 1, num: b.ordered ? b.start + n : 0, start: b.ordered ? b.start : 1, listId, checked: item.checked }
          const children = inItem(item.children, al)
          const [head, ...rest] = children
          // (a heading is the item's own text as a paragraph is: `- ## Fruit`)
          const text = head?.t === 'paragraph' || head?.t === 'heading'
          if (text) {
            const [a, z] = lines(head, [first, last])
            textUnit(head.children, head.t === 'heading' ? head.level : 0, q, depth + 1, a, z, al, own)
          } else {
            // (a block of HTML that shows nothing, as a comment, is no unit that could write the item's line with its
            // own: its lines are the item's)
            const [a] = head ? lines(head, [first + 1, last]) : [0]
            // (in a quote too)
            let lead: Block | undefined = head
            while (lead?.t === 'quote') lead = inItem(lead.children, al)[0]
            const silent = lead?.t === 'html' && a === first && !shownOf(lead, al)
            const z = silent ? lines(lead, [first, last])[1] : first
            textUnit([], 0, q, depth + 1, first, z, al, own)
            const mine = units[units.length - 1]
            if (silent) mine.hides = true
            else if (head && a === first) mine.shares = true
            const leads = item.checked === undefined && q + 1 < MAX_QUOTE - MAX_WITHIN ? leadsOf(head) : undefined
            if (leads !== undefined) {
              mine.leads = leads
              mine.paras = 0
              mine.pid -= ITEM_PID
              pid--
            }
          }
          chain += 'l'
          walk(text ? rest : children, q, depth + 1, [first, last], al)
          chain = chain.slice(0, -1)
        })
      }
    }
  }
  walk(source.blocks, 0, 0, [0, source.lines.length - 1], whole?.al)
  if (whole) return { units, source, marked, notes }
  const all = units
  inNote = true
  source.notes.forEach((n, k) => {
    units = notes[k].units
    pid = 1
    afterTable = false
    walk(n.blocks, 0, 0, n.lines)
  })
  return { units: all, source, marked, notes }
}

function plain(nodes: Inline[]): string {
  return nodes.map((n) => (n.t === 'html' ? '' : n.t === 'text' || n.t === 'code' ? n.text : n.t === 'br' ? ' ' : n.t === 'math' ? n.tex : n.t === 'note' ? `[^${n.note.label}]` : plain(n.children))).join('')
}

// ---------------------------------------------------------------- of a document

/** what of a paragraph of the document a file cannot say */
export type Unsaid = 'format' | 'indent' | 'break' | 'cells' | 'picture'

export type DocUnit = Unit & {
  /**
   * How the page aligns it: of a paragraph 'center', 'right', 'justify' or '', of a table its columns'. Undefined: nothing
   * a file could say otherwise. What the saved file reads as is compared with it.
   */
  shownAl?: string
  /** the paragraph (or a table's first cell's) it is */
  pid: number
  /** the paragraph it was made from, when it is a new one */
  from?: number
  /** what it has that a file cannot hold */
  extra?: Unsaid[]
  /** the pictures in it, with their addresses */
  pictures?: { pic: number; alt: string; src: string }[]
  /** the footnotes with a mark in it that is text now: of a code block */
  noted?: number[]
  /** text with a rule under it (typed on a rule, or joined to one): a file says it as the paragraph and then a rule */
  ruled?: boolean
  /** an item whose marker the paragraph of the block behind it has: see `SourceUnit` */
  leads?: number
  /** a block of HTML: what a save of it could not keep, by its first words */
  unkept?: string[]
  /** (of one with Markdown in its cells) what the save of that could not keep */
  lost?: Lost[]
  /** and what it says (see `innerKey` of cellsave.ts), and the footnotes with a mark in it */
  inner?: string
  cites?: number[]
  /** (of a block of HTML) a link in it has a title that is not written */
  untitled?: boolean
}

const MONO = /courier|mono|consolas|menlo|fira code|source code/i

/** what a picture is, however its address is spelled: the bytes of a data: URL, a drawing as the bytes of its text */
export function pictureId(src: string): string {
  if (/^data:/i.test(src)) return src.slice(src.indexOf(',') + 1).replace(/\s+/g, '')
  if (!src.startsWith('<')) return src
  const bytes = new TextEncoder().encode(src)
  let out = ''
  for (let i = 0; i < bytes.length; i += 0x8000) out += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(out)
}

/** a number for each picture, by what it shows: two texts compare by it */
export type PictureIds = Map<string, number>

export function numberOf(ids: PictureIds, src: string): number {
  const id = pictureId(src)
  let n = ids.get(id)
  if (n === undefined) ids.set(id, (n = ids.size + 1))
  return n
}

interface Shown {
  /** pictures of the document by the part that holds them, as data: URLs */
  images: Map<string, string>
  ids: PictureIds
  /** the footnotes of the file: note `k` of the document is the one at `k - 1` */
  notes: SourceNote[]
  /** how many of their marks were read */
  noted: number
}

const colored = (c: string | null | undefined) => !!c && c !== 'auto' && c !== '#000000'

/** whether marks the paragraph's style gives all of it (`given`) were taken off some of its words: a file cannot say so */
const takenOff = (runs: DocInline[], gives: number) =>
  runs.some((r) => r.t === 'text' && r.tc?.k !== 'del' && !!r.text.trim() && ((!!(gives & BOLD) && r.d?.b === false) || (!!(gives & ITALIC) && r.d?.i === false)))

/** whether anything of a look or a link is set on the text of a code block, which is its characters and nothing else */
const dressed = (p: Paragraph) =>
  (p.ps.align !== undefined && p.ps.align !== 'left') ||
  p.runs.some((r) => {
    // (a footnote's mark is raised as it is, and written as its text there)
    if (r.t !== 'text' || r.tc?.k === 'del' || !r.text) return false
    const s = r.s
    return !!(s.b || s.i || s.strike || s.dstrike || s.va || (s.u && s.u !== 'none') || (s.hl && s.hl !== 'none') || colored(s.color) || r.href)
  })

/** the runs of a paragraph of the document, and whether they have a look no file holds */
function docRuns(runs: DocInline[], hyper: boolean, shown: Shown, pictures: NonNullable<DocUnit['pictures']>): { runs: Run[]; extra: boolean } {
  const out: Run[] = []
  let extra = false
  for (const r of runs) {
    if (r.tc?.k === 'del') continue
    if (r.t === 'img') {
      // (a picture is what it shows, never the name of its part)
      const src = r.away ?? shown.images.get(r.target) ?? r.target
      const pic = numberOf(shown.ids, src)
      const href = safeHref(r.href)
      pictures.push({ pic, alt: r.alt ?? '', src })
      out.push({ t: '', m: 0, pic, ...(r.away !== undefined ? { at: src } : {}), ...(r.alt ? { alt: r.alt } : {}), ...(href ? { href } : {}), ...(r.mk ? { mk: r.mk } : {}) })
      continue
    }
    if ((r.t !== 'text' && r.t !== 'ref') || r.s.vanish) continue
    if (r.t === 'ref' && r.math) {
      out.push({ t: '', m: 0, math: { tex: r.math.tex, delim: r.math.delim as '$' | '$$' } })
      continue
    }
    if (r.t === 'ref' && r.note?.[0] === 'foot') {
      const note = shown.notes[Number(r.note[1]) - 1]
      if (note) {
        out.push({ t: note.mark, m: (r.s.b ? BOLD : 0) | (r.s.i ? ITALIC : 0) | (r.s.strike || r.s.dstrike ? STRIKE : 0), note: Number(r.note[1]), mk: noteMark(note, shown.noted++) })
        continue
      }
    }
    const s = r.s
    const href = r.t === 'text' ? safeHref(r.href) : undefined
    const granted = r.t === 'text' && typeof r.mk === 'string' ? grantedBits(r.mk) : 0
    const under = granted & UNDER && s.u && s.u !== 'none' ? UNDER : 0
    // (`<mark>` is yellow: another color is none it can say)
    const lit = granted & HIGHLIGHT && /^(?:yellow|#ffff00)$/i.test((s.hl && s.hl !== 'none' ? s.hl : s.shd) ?? '') ? HIGHLIGHT : 0
    const m = under | lit | (granted & SMALL && (s.sz ?? 11) < 11 ? SMALL : 0) | (s.b ? BOLD : 0) | (s.i ? ITALIC : 0) | (s.strike || s.dstrike ? STRIKE : 0) | (s.font && MONO.test(s.font) ? CODE : 0) | (s.va === 'sup' ? SUP : s.va === 'sub' ? SUB : 0)
    // (a heading's color is its style's: only one set on its words counts. No style underlines, and text moved out of a
    // block of HTML has its underline in its look alone)
    const own = hyper ? s : (r.t === 'text' ? r.d : undefined)
    if ((!lit && s.hl && s.hl !== 'none') || (!href && ((!under && s.u && s.u !== 'none') || colored(own?.color)))) extra = true
    out.push({ t: r.text, m, ...(href ? { href } : {}), ...(r.t === 'text' && typeof r.mk === 'string' ? { mk: r.mk } : {}) })
  }
  return { runs: out, extra }
}

/** the units of an edited document; `images`: its pictures by part, `ids`: see PictureIds, `notes`: the footnotes of the file it was opened from */
export function unitsOfDoc(blocks: (DocBlock | { html: DocUnit })[], images: Map<string, string> = new Map(), ids: PictureIds = new Map(), notes: SourceNote[] = []): DocUnit[] {
  const out: DocUnit[] = []
  const shown: Shown = { images, ids, notes, noted: 0 }
  // how deep the list items open above the next unit go (a table says no depth: one may stand in an item)
  let items = 0
  for (const b of blocks) {
    if ('html' in b) {
      out.push(b.html)
      items = b.html.depth
    } else if (b.t === 'tbl') {
      out.push(tableUnit(b, shown))
    } else if (b.t === 'p') for (const u of paraUnits(b, shown)) {
      if (!u || nothing(u)) continue
      if (u.k !== 'table') {
        // (a file says an indent only by the list around: an item is one level under the one above, at most)
        const most = u.k === 'text' && u.list ? items + 1 : items
        if (u.depth > most) {
          u.depth = most
          u.extra = [...(u.extra ?? []), 'indent']
        }
        items = u.depth
      }
      out.push(u)
    }
  }
  // (paragraphs with one border are one box, with its line under the last: what follows says it)
  out.forEach((u, i) => {
    const next = out[i + 1]
    if (u.k === 'text' && u.ruled && (next?.k === 'rule' || (next?.k === 'text' && next.ruled) || (next?.k === 'html' && /^\s*<hr[\s/>]/i.test(next.text)))) delete u.ruled
  })
  asWritten(out, notes)
  return out
}

/** gives each mark in `units` the letters it has in the file, where it is known which one it is: `[^Note]` for the footnote `[^note]` */
function asWritten(units: DocUnit[], notes: SourceNote[]) {
  if (!notes.some((n) => n.marks.some((x) => x.t !== n.mark))) return
  const at = new Map<number, { r: Run; pid: number }[]>()
  for (const u of units)
    for (const r of u.k === 'text' ? u.runs : u.k === 'table' ? u.rows.flat(2) : []) if (r.note) listed(at, r.note, { r, pid: u.pid })
  for (const [note, marks] of at) {
    const all = notes[note - 1].marks
    const pair = (had: { t: string }[], here: { r: Run }[]) => had.length === here.length && here.forEach(({ r }, k) => (r.t = had[k].t))
    // (as many as in the file: they are in its order)
    if (all.length === marks.length) {
      pair(all, marks)
      continue
    }
    if (all.every((x) => x.t === all[0].t)) for (const { r } of marks) r.t = all[0].t
    // (else those before and behind the change, and those of a paragraph that has as many)
    const n = Math.min(all.length, marks.length)
    let k = 0
    for (; k < n && all[k].pid === marks[k].pid; k++) marks[k].r.t = all[k].t
    for (let j = 1; j <= n - k && all[all.length - j].pid === marks[marks.length - j].pid; j++) marks[marks.length - j].r.t = all[all.length - j].t
    const had = new Map<number, typeof all>()
    const here = new Map<number, typeof marks>()
    for (const x of all) listed(had, x.pid, x)
    for (const x of marks) listed(here, x.pid, x)
    for (const [pid, list] of here) pair(had.get(pid) ?? [], list)
  }
}

/** puts `x` in the list at `key` */
function listed<T>(lists: Map<number, T[]>, key: number, x: T) {
  const list = lists.get(key)
  if (list) list.push(x)
  else lists.set(key, [x])
}

function tableUnit(t: Table, shown: Shown): DocUnit {
  const extra = new Set<Unsaid>()
  const pictures: NonNullable<DocUnit['pictures']> = []
  let pid = 0
  const align: string[] = []
  // (a table as the editor puts one in has these lines, and no message is owed for them, set again by a paste or not)
  const asPutIn = t.rows.every((r) => r.cells.every((c) => [c.borders.t, c.borders.r, c.borders.b, c.borders.l].every((b) => b === NEW_BORDER)))
  const rows = t.rows.map((r, y) =>
    r.cells.flatMap((c, x) => {
      if (c.colSpan > 1 || c.rowSpan !== 1) extra.add('cells')
      const paras = c.blocks.filter((p): p is Paragraph => p.t === 'p')
      pid ||= paras[0]?.pid ?? 0
      const a = paras[0]?.ps.align
      align[x] ||= a === 'left' || a === 'center' || a === 'right' ? a : ''
      // (a cell's background, its borders and where its text stands in it: a file's table has none of them to say)
      if (c.shd || (c.vAlign && c.vAlign !== 'top') || (c.set?.borders && !asPutIn && [c.borders.t, c.borders.r, c.borders.b, c.borders.l].some((b) => b !== FILE_BORDER))) extra.add('format')
      // (a line drawn under an empty cell's paragraph comes along with the paragraph a table is put in beside)
      const says = paras.some((p) => p.runs.some((r) => r.t !== 'text' || !!r.text.trim()))
      if (paras.some((p) => (says && (p.ps.bBottom || p.ps.bTop || p.code !== undefined)) || (!y && takenOff(p.runs, BOLD)))) extra.add('format')
      // (the lines of a cell are one in a file)
      const runs = paras.flatMap((p, k) => {
        const { runs: read, extra: look } = docRuns(p.runs, true, shown, pictures)
        // (a color, a font: as of a paragraph outside a table)
        if (look) extra.add('format')
        if (k && read.length) extra.add('break')
        return [...(k ? [{ t: ' ', m: 0 } as Run] : []), ...read]
      })
      return [oneLine(settle(runs, y ? 0 : BOLD)), ...Array.from({ length: c.colSpan - 1 }, () => [] as Run[])]
    }),
  )
  // (a file aligns whole columns, and gives them one width each)
  if (t.rows.some((r) => r.cells.some((c, x) => c.blocks.some((p) => p.t === 'p' && p.runs.length > 0 && (p.ps.align ?? 'left') !== (align[x] || 'left'))))) extra.add('format')
  if ((!t.fit || t.fit.grid) && t.cols.length && Math.max(...t.cols) - Math.min(...t.cols) > 1.5) extra.add('format')
  const shownAl = align.map((a) => (a === 'left' ? '' : a)).join()
  return { k: 'table', q: 0, depth: 0, align, rows, pid, shownAl, ...(extra.size ? { extra: [...extra] } : {}), ...(pictures.length ? { pictures } : {}) }
}

/** the line around each cell of a table as a file opens (see `parasToDocx`) */
const FILE_BORDER = '0.5pt solid #bfbfbf'
/** the line around each cell of a table put in by the editor (see `react/docx/tables.ts`) */
const NEW_BORDER = '0.5pt solid #000000'

/** points between a quote's bar and its text, before the quote's depth: see the writer of the document */
export const QUOTE_SPACE = 6

/** the quotes around a paragraph of the document */
const quotesOf = ({ ps }: Paragraph): number => (ps.bLeft?.space === undefined ? 0 : Math.max(0, Math.round(ps.bLeft.space) - QUOTE_SPACE))

/** the units of a paragraph: an item that begins with a block of code or a quote is a unit before that block's, see `leads` */
function paraUnits(p: Paragraph, shown: Shown): (DocUnit | null)[] {
  const q = quotesOf(p)
  const within = Math.min(q, quotesWithin(p.ps.bLeft?.color))
  if (!p.lst || (p.code === undefined && !within)) return [paraUnit(p, shown)]
  const depth = (p.ilvl ?? 0) + 1
  const list = p.lst === 'number' ? 2 : 1
  // (how the paragraph is aligned is for the block to say)
  const item: DocUnit = { q: q - within, depth, pid: (p.pid ?? 0) - ITEM_PID, ...(p.from !== undefined && p.from !== p.pid ? { from: p.from - ITEM_PID } : {}), k: 'text', h: 0, list, num: list === 2 ? (p.marker?.num?.n ?? 1) : 0, runs: [], leads: within }
  return [item, paraUnit({ ...p, lst: undefined, ilvl: undefined, marker: undefined, ps: { ...p.ps, indL: depth * 36 + q * 18 } }, shown)]
}

function paraUnit(p: Paragraph, shown: Shown): DocUnit | null {
  const q = quotesOf(p)
  const list = p.lst === 'number' ? 2 : p.lst === 'bullet' ? 1 : 0
  const depth = list ? (p.ilvl ?? 0) + 1 : Math.max(0, Math.round(((p.ps.indL ?? 0) - q * 18) / 36))
  const base = { q, depth, pid: p.pid ?? 0, ...(p.from !== undefined && p.from !== p.pid ? { from: p.from } : {}) }
  if (p.code !== undefined) {
    const noted: number[] = []
    let left = false
    // (it holds text only: a formula, a footnote's mark and a picture by its address are there as they are written)
    const text = p.runs.map((r) => {
      if (r.t === 'img' && r.tc?.k !== 'del') {
        left ||= r.away === undefined
        return r.away === undefined ? '' : `![${r.alt ?? ''}](${r.away})`
      }
      if ((r.t !== 'text' && r.t !== 'ref') || r.s.vanish || r.tc?.k === 'del') return ''
      if (r.t === 'text') return r.text
      if (r.math) return r.math.delim + r.math.tex + r.math.delim
      const note = r.note?.[0] === 'foot' ? shown.notes[Number(r.note[1]) - 1] : undefined
      if (!note) return ''
      noted.push(Number(r.note![1]))
      return note.mark
    }).join('')
    const unsaid: Unsaid[] = [...(left ? (['picture'] as const) : []), ...(dressed(p) ? (['format'] as const) : [])]
    return { ...base, k: 'code', lang: p.code, text, ...(noted.length ? { noted } : {}), ...(unsaid.length ? { extra: unsaid } : {}) }
  }
  const h = p.ps.outline !== undefined && p.ps.outline < 6 ? p.ps.outline + 1 : 0
  const pictures: NonNullable<DocUnit['pictures']> = []
  const read = docRuns(p.runs, !h, shown, pictures)
  let runs = settle(read.runs, given(h))
  const extra: Unsaid[] = []
  // (a `<br>` is a line break a heading can say)
  const plainBreak = (r: Run) => r.t === '\n' && !r.mk
  if (h && runs.some(plainBreak)) {
    extra.push('break')
    runs = settle(runs.map((r) => (plainBreak(r) ? { t: ' ', m: 0 } : r)), given(h))
  }
  if (!runs.length && !list && !h && p.ps.bBottom) return { ...base, k: 'rule' }
  // (a line under a heading or an item is none a file has; under a paragraph's text it is a rule after it)
  const ruled = !!p.ps.bBottom && !list && !h
  if (read.extra || takenOff(p.runs, given(h)) || p.ps.bTop || (p.ps.bBottom && !ruled)) extra.push('format')
  // (a picture alone is centered without a word: a drawing is)
  const shownAl = runs.length === 1 && runs[0].pic !== undefined ? undefined : p.ps.align && p.ps.align !== 'left' ? p.ps.align : ''
  if (h) runs = oneLine(runs)
  return { ...base, ...(extra.length ? { extra } : {}), ...(pictures.length ? { pictures } : {}), ...(ruled ? { ruled } : {}), ...(shownAl !== undefined ? { shownAl } : {}), k: 'text', h, list, num: list === 2 ? (p.marker?.num?.n ?? 1) : 0, runs }
}
