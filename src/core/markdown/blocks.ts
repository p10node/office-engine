/**
 * A Markdown text → blocks, by the algorithm of the CommonMark spec (appendix "A parsing strategy"): a line at a
 * time, first the quotes and list items it goes on in, then the blocks it starts, then its text. A tab is as wide as
 * the way to the next column that is a multiple of 4 where it helps make a block, and is kept everywhere else.
 * The text of the blocks is read after all of them, when every link definition is known.
 *
 * Added to CommonMark: GitHub's tables, task lists and footnotes, and `$$` formulas over several lines.
 */
import { displayEnd } from '../math/scan'
import type { MathMode } from './inline'
import { destination, labelEnd, linkTitle, normalizeLabel, parseInline, unescapeText, type References } from './inline'
import { cutUp, OpenTables, SOME_TAG, type LeafText } from './opentables'
import type { Align, Block, Construct, Inline, ListItem, NoteText } from './tree'

/**
 * Quotes and list items inside one another, at most: every line is matched against each of them, and what writes the
 * blocks goes down them by calling itself. What is deeper stays as text.
 */
const MAX_NESTING = 100

/**
 * Empty cells added to the short rows of a document's tables, at most: a wide header over many short rows made a page
 * as large as their product.
 */
const MAX_FILLED_CELLS = 500_000

/** what the uses of link definitions may write, at least; a longer text may have ten times its length */
const MIN_REFERENCE_BUDGET = 1_000_000

/**
 * Tables that turn out to have text in no cell, at most, in one quote or item: each was read to that text, so of more of
 * them the time would go with the square of the file. The others are read as blocks of their own.
 */
const MAX_BROKEN_TABLES = 50

/** the lines a block is on: what tells whether a list has blank lines between its parts */
interface Span {
  start: number
  end: number
}

type Leaf = Span &
  (
    | { t: 'paragraph'; lines: string[]; /** the last line of a `$$` formula in it */ mathTo: number }
    | { t: 'heading'; level: number; text: string; atx?: boolean }
    | { t: 'rule' }
    | { t: 'fence'; mark: string; indent: number; lang: string; lines: string[] }
    | { t: 'indented'; lines: string[] }
    /**
     * a block of HTML, known only where its lines are asked for (see `htmlBlockLines`); `end`: what ends it (none: a blank
     * line); `within`: the containers it stands in, the document first
     */
    | { t: 'html'; until?: RegExp; lines: string[]; within: Container[] }
    | { t: 'table'; align: Align[]; head: string[]; rows: string[][] }
  )

type Container = Span & { children: Node[] } & (
    | { t: 'document' }
    | { t: 'quote' }
    | { t: 'list'; ordered: boolean; delimiter: string; from: number }
    /** a footnote's text: `[^label]:` and what is indented by four columns under it */
    | { t: 'note'; note: NoteText }
    | { t: 'item'; /** the columns its lines are indented by */ width: number; checked?: boolean }
  )

type Node = Leaf | Container

const FENCE = /^(`{3,}(?![^`]*`)|~{3,})[ \t]*([^]*)$/
const ATX_OPEN = /^#{1,6}(?=[ \t]|$)/
const SETEXT = /^(=+|-+)[ \t]*$/
const MARKER = /^(?:[-*+]|(\d{1,9})[.)])(?=[ \t]|$)/
const DELIMITER_ROW = /^\|?[ \t]*:?-+:?(?:[ \t]*\|[ \t]*:?-+:?)*[ \t]*(?:\|[ \t]*)?$/
const NOTE = /^(\[\^[^\]\s]{1,200}\]):/
const TASK = /^\[([ xX])\][ \t]+/

/**
 * CommonMark's seven start conditions of a block of HTML, each with what ends the block (none: a blank line). The
 * last may not interrupt a paragraph. Where GitHub and the spec differ (`source`, `search`), both count.
 */
const HTML_BLOCKS: [start: RegExp, until?: RegExp][] = [
  [/^<(?:script|pre|style|textarea)(?=[ \t>]|$)/i, /<\/(?:script|pre|style|textarea)>/i],
  [/^<!--/, /-->/],
  [/^<\?/, /\?>/],
  [/^<![A-Za-z]/, />/],
  [/^<!\[CDATA\[/, /\]\]>/],
  [/^<\/?(?:address|article|aside|base|basefont|blockquote|body|caption|center|col|colgroup|dd|details|dialog|dir|div|dl|dt|fieldset|figcaption|figure|footer|form|frame|frameset|h[1-6]|head|header|hr|html|iframe|legend|li|link|main|menu|menuitem|nav|noframes|ol|optgroup|option|p|param|search|section|source|summary|table|tbody|td|tfoot|th|thead|title|tr|track|ul)(?=[ \t]|\/?>|$)/i],
  [/^(?:<(?!(?:script|pre|style|textarea)(?![A-Za-z0-9-]))[A-Za-z][A-Za-z0-9-]*(?:[ \t]+[A-Za-z_:][\w.:-]*(?:[ \t]*=[ \t]*(?:[^ \t"'=<>`]+|'[^']*'|"[^"]*"))?)*[ \t]*\/?>|<\/[A-Za-z][A-Za-z0-9-]*[ \t]*>)[ \t]*$/i],
]

const isSpaceOrTab = (c: string | undefined) => c === ' ' || c === '\t'

/** a thematic break: three or more of `-`, `*` or `_`, and only spaces and tabs besides */
function isRule(s: string): boolean {
  const mark = s[0]
  if (mark !== '-' && mark !== '*' && mark !== '_') return false
  // (from the end: a line that is something else fails there, without being read whole each time it is asked about)
  let count = 0
  for (let i = s.length - 1; i >= 0; i--) {
    if (s[i] === mark) count++
    else if (!isSpaceOrTab(s[i])) return false
  }
  return count >= 3
}

/** a heading line's text after its `#`s, the closing `#`s and the spaces around left out; read by hand, once */
function atxText(line: string, from: number): string {
  while (from < line.length && isSpaceOrTab(line[from])) from++
  let to = line.length
  while (to > from && isSpaceOrTab(line[to - 1])) to--
  // closing #s: only after a space (`# a#` keeps its own)
  let h = to
  while (h > 0 && line[h - 1] === '#') h--
  if (h < to && isSpaceOrTab(line[h - 1])) {
    to = h
    while (to > from && isSpaceOrTab(line[to - 1])) to--
  }
  return line.slice(from, to)
}

/** the cells of a table row: split at the `|` that are not escaped, those at its ends left out */
function tableCells(l: string): string[] {
  let s = l.trim()
  if (s.startsWith('|')) s = s.slice(1)
  if (s.endsWith('|') && !s.endsWith('\\|')) s = s.slice(0, -1)
  return s.split(/(?<!\\)\|/).map((c) => c.trim().replace(/\\\|/g, '|'))
}

/** a place in a line, in characters and in columns */
class Cursor {
  pos = 0
  col = 0
  /** some of the columns of the tab at `pos` are taken */
  private split = false
  private at = -1
  private atCol = 0

  constructor(readonly line: string) {}

  /** the next character that is no space or tab, and how many columns on it is */
  next(): { at: number; indent: number; blank: boolean } {
    if (this.pos > this.at) {
      let at = this.pos
      let col = this.col
      for (; isSpaceOrTab(this.line[at]); at++) col += this.line[at] === '\t' ? 4 - (col % 4) : 1
      this.at = at
      this.atCol = col
    }
    return { at: this.at, indent: this.atCol - this.col, blank: this.at >= this.line.length }
  }

  /** goes on by so many columns, or to the end of the line */
  columns(n: number): void {
    while (n > 0 && this.pos < this.line.length) {
      const width = this.line[this.pos] === '\t' ? 4 - (this.col % 4) : 1
      if (width > n) {
        this.col += n
        this.split = true
        return
      }
      this.col += width
      this.pos++
      this.split = false
      n -= width
    }
  }

  /** goes to the next character that is no space or tab */
  skip(): void {
    this.next()
    this.pos = this.at
    this.col = this.atCol
    this.split = false
  }

  /** what is left of the line; a tab partly taken leaves its other columns as spaces */
  rest(): string {
    return this.split ? ' '.repeat(4 - (this.col % 4)) + this.line.slice(this.pos + 1) : this.line.slice(this.pos)
  }
}

/** the texts of a block in which a tag of HTML may stand, in their order, and '' for its code; lines are counted from `from` */
function leavesOf(n: Node, from: number, out: LeafText[]): void {
  if ('children' in n) for (const c of n.children) leavesOf(c, from, out)
  else out.push({ text: n.t === 'paragraph' ? n.lines[0] : n.t === 'heading' ? n.text : n.t === 'html' ? n.lines.join('\n') : '', html: n.t === 'html', line: n.start - from, ...(n.t === 'table' ? { rows: true as const } : {}) })
}

class Parser {
  private doc: Container = { t: 'document', children: [], start: 0, end: 0 }
  /** the containers the next line may go on in, the document first */
  private open: Container[] = [this.doc]
  /** the block that lines are added to, inside the last of them */
  private leaf: Leaf | null = null
  /** quotes and items among the open containers */
  private depth = 0
  /** where the quotes among the open containers are, the outermost first */
  private quotes: number[] = []
  private refs: References
  private ln = 0
  private filled = 0
  /** where the nodes of the tree stand, when that is asked for (see `parseSource`) */
  at: Map<object, [first: number, last: number]> | null = null
  /** for each line: where the text of its block begins, past the quote marks and indents (-1: no block's text) */
  cut: Int32Array | null = null
  /** the labels (see `References.notes`) whose first definition is a footnote; any other is read as text */
  labels: Set<string> | null = null
  /** footnotes are read: `[^1]: word` defines no link, also where it is text */
  footnotes = false
  /** the footnotes defined, in the order of the text, and their blocks */
  private noted: (Container & { t: 'note' })[] = []
  /** the footnotes, by their numbers: see `NoteText` */
  notes: NoteText[] = []
  /** when asked for: the lines that are a block of HTML, which this reader otherwise reads as Markdown */
  html: Set<number> | null = null
  /** see parseInline */
  tags = false
  /** what each text holds besides text, when that is asked for */
  constructs: Map<Inline[], Construct[]> | null = null

  private mark(column: number) {
    if (this.cut) this.cut[this.ln] = column
  }

  constructor(
    private lines: string[],
    private math: MathMode,
    budget: number,
    /** of the text this one is a part of: all definitions are in them */
    private part?: References,
    /** see `OpenTables` */
    private nest = true,
  ) {
    this.refs = part ?? { defs: new Map(), left: budget }
  }

  /** what the marks and the links by reference of the text are read with */
  known(): References {
    return { ...this.refs, notes: new Map(this.noted.map((n) => [normalizeLabel('^' + n.note.label), n.note])) }
  }

  parse(): Block[] {
    for (; this.ln < this.lines.length; this.ln++) this.line(new Cursor(this.lines[this.ln]))
    this.closeTo(1)
    this.closeLeaf()
    if (!this.noted.length) return this.blocks(this.doc.children)
    this.refs.notes = new Map(this.noted.map((n) => [normalizeLabel('^' + n.note.label), n.note]))
    const out = this.blocks(this.doc.children)
    numberNotes(out, this.notes)
    // (a mark in a footnote's own text is text, as no footnote of a document has another; and nothing of it is edited)
    this.refs.notes = undefined
    this.constructs = null
    for (const n of this.noted) {
      n.note.lines = [n.start, n.end]
      if (n.note.number) n.note.blocks = this.blocks(n.children)
    }
    return out
  }

  /**
   * The labels to read again with: those of the footnotes the text has a mark of; null: that is all of them. One whose
   * definition is text from then on may have marks of others in it: with `slow` these are left to the next reading.
   */
  marked(slow: boolean): Set<string> | null {
    if (this.notes.length === this.noted.length) return null
    const labels = new Set(this.notes.map((n) => normalizeLabel('^' + n.label)))
    if (!slow) return labels
    const rest = new Map(this.noted.filter((n) => !n.note.number).map((n) => [normalizeLabel('^' + n.note.label), n]))
    const named = new Set<string>()
    for (const [label, n] of rest)
      for (let k = n.start; k <= n.end; k++)
        for (const m of this.lines[k].matchAll(/\[(\^[^\]\s]{1,200})\]/g)) {
          const other = normalizeLabel(m[1])
          if (other !== label) named.add(other)
        }
    const left = [...rest.keys()].filter((label) => named.has(label))
    // (where each is named by another, the first goes)
    for (const label of left.length < rest.size ? left : left.slice(1)) labels.add(label)
    return labels
  }

  /** this line is part of every block that is open */
  private touch(): void {
    for (const c of this.open) c.end = this.ln
    if (this.leaf) this.leaf.end = this.ln
  }

  /**
   * The open containers a line goes on in: how many, the cursor after their marks. `quoted` is told of each quote
   * mark met.
   */
  private match(c: Cursor, quoted?: (depth: number) => void): number {
    let k = 1
    for (; k < this.open.length; k++) {
      const box = this.open[k]
      if (box.t === 'quote') {
        const { at, indent } = c.next()
        if (indent > 3 || c.line[at] !== '>') break
        c.skip()
        c.columns(1)
        if (isSpaceOrTab(c.line[c.pos])) c.columns(1)
        quoted?.(k)
      } else if (box.t === 'note') {
        const { indent, blank } = c.next()
        if (blank) c.skip()
        else if (indent < 4) break
        else c.columns(4)
      } else if (box.t === 'item') {
        const { indent, blank } = c.next()
        if (blank) {
          c.skip()
          // no quote further in: a blank line goes on in every item, but in a last one whose marker had nothing after
          // it (each of the others holds the next). Not one item at a time: a hundred of them, line after line.
          if (k > (this.quotes[this.quotes.length - 1] ?? 0)) {
            const last = this.open[this.open.length - 1]
            return this.open.length - (last.t === 'item' && !last.children.length ? 1 : 0)
          }
          if (!box.children.length) break
        } else if (indent < box.width) break
        else c.columns(box.width)
      }
    }
    return k
  }

  private line(c: Cursor): void {
    // the innermost quote the line has the mark of: it and all around it have this line
    let quoted = -1
    let matched = this.match(c, (k) => (quoted = k))
    for (let i = 0; i <= quoted; i++) this.open[i].end = this.ln
    let all = matched === this.open.length
    const leaf = this.leaf

    if (all && leaf?.t === 'fence') {
      const { at, indent } = c.next()
      let j = at
      while (c.line[j] === leaf.mark[0]) j++
      this.touch()
      if (indent <= 3 && j - at >= leaf.mark.length && /^[ \t]*$/.test(c.line.slice(j))) this.closeLeaf()
      else {
        c.columns(Math.min(leaf.indent, indent))
        this.mark(c.pos)
        leaf.lines.push(c.rest())
      }
      return
    }
    if (all && leaf?.t === 'html') {
      const { at, blank } = c.next()
      if (!leaf.until && blank) this.closeLeaf()
      else {
        this.touch()
        this.html!.add(this.ln)
        this.mark(c.pos)
        leaf.lines.push(c.rest())
        if (leaf.until?.test(c.line.slice(at))) this.closeLeaf()
      }
      return
    }
    if (all && leaf?.t === 'indented') {
      const { indent, blank } = c.next()
      if (indent >= 4 || blank) {
        if (!blank) this.touch()
        c.columns(4)
        this.mark(c.pos)
        leaf.lines.push(c.rest())
        return
      }
      this.closeLeaf()
    }
    if (all && leaf?.t === 'paragraph' && this.ln <= leaf.mathTo) {
      this.touch()
      c.skip()
      leaf.lines.push(c.rest())
      return
    }

    // the blocks the line starts
    let opened = false
    const enter = () => {
      this.closeTo(matched)
      this.closeLeaf()
      opened = true
    }
    /** `enter` for a block that is no list item: a list whose items the line does not go on in ends */
    const interrupt = () => {
      enter()
      if (this.open[this.open.length - 1].t === 'list') this.open.pop()
      matched = this.open.length
    }
    for (;;) {
      const { at, indent, blank } = c.next()
      if (indent >= 4) {
        // (indented code cannot interrupt a paragraph; it does end a table, as on GitHub)
        if (blank || this.leaf?.t === 'paragraph') break
        interrupt()
        c.columns(4)
        this.mark(c.pos)
        this.add({ t: 'indented', lines: [c.rest()], start: this.ln, end: this.ln })
        return
      }
      this.mark(at)
      const s = c.line.slice(at)
      const first = s[0]
      if (first === '>' && this.depth < MAX_NESTING) {
        interrupt()
        c.skip()
        c.columns(1)
        if (isSpaceOrTab(c.line[c.pos])) c.columns(1)
        this.push({ t: 'quote', children: [], start: this.ln, end: this.ln })
        matched = this.open.length
        continue
      }
      let m: RegExpExecArray | null
      // (not on the line of an item's marker: the item would have no line of its own; nor in another footnote's text)
      if (first === '[' && this.labels && this.depth < MAX_NESTING && !this.open.slice(0, matched).some((b) => b.t === 'note' || (b.t === 'item' && b.start === this.ln)) && (m = NOTE.exec(s))) {
        const key = normalizeLabel(m[1].slice(1, -1))
        if (this.labels.delete(key)) {
          interrupt()
          c.skip()
          c.columns(m[0].length)
          c.skip()
          const box: Container & { t: 'note' } = { t: 'note', note: { label: m[1].slice(2, -1), number: 0, uses: 0, blocks: [], lines: [0, 0] }, children: [], start: this.ln, end: this.ln }
          this.noted.push(box)
          this.push(box)
          matched = this.open.length
          continue
        }
        // (one that is text, under a footnote: a paragraph of its own, not more of that one's)
        if (!opened && matched < this.open.length && this.open.slice(matched).some((b) => b.t === 'note')) interrupt()
      }
      if (first === '#' && (m = ATX_OPEN.exec(s))) {
        interrupt()
        this.add({ t: 'heading', level: m[0].length, text: atxText(s, m[0].length), atx: true, start: this.ln, end: this.ln })
        this.closeLeaf()
        return
      }
      if ((first === '`' || first === '~') && (m = FENCE.exec(s))) {
        interrupt()
        const lang = unescapeText(m[2]).split(/\s/).find(Boolean) ?? ''
        this.add({ t: 'fence', mark: m[1], indent, lang: lang.toLowerCase(), lines: [], start: this.ln, end: this.ln })
        return
      }
      if (first === '<' && this.html) {
        const kind = HTML_BLOCKS.findIndex(([start]) => start.test(s))
        if (kind >= 0 && !(kind === HTML_BLOCKS.length - 1 && this.leaf?.t === 'paragraph')) {
          interrupt()
          const until = HTML_BLOCKS[kind][1]
          this.mark(c.pos)
          this.add({ t: 'html', until, lines: [c.rest()], within: this.open.slice(), start: this.ln, end: this.ln })
          this.html.add(this.ln)
          if (until?.test(s)) this.closeLeaf()
          return
        }
      }
      // the line under the text of a paragraph: it may make a table or a heading of it
      if (!opened && all && this.leaf?.t === 'paragraph') {
        if (DELIMITER_ROW.test(s) && this.table(this.leaf, s)) return
        if (SETEXT.test(s)) {
          const text = this.definitions(this.leaf)
          if (text) {
            const heading: Leaf = { t: 'heading', level: first === '=' ? 1 : 2, text, start: this.leaf.start, end: this.ln }
            const box = this.open[this.open.length - 1]
            box.children[box.children.length - 1] = heading
            this.leaf = null
            this.touch()
            return
          }
          // (the paragraph was definitions only: the line is read as any other)
          this.leaf.lines = []
        }
      }
      if (isRule(s)) {
        interrupt()
        this.add({ t: 'rule', start: this.ln, end: this.ln })
        this.closeLeaf()
        return
      }
      if (this.depth < MAX_NESTING && (m = MARKER.exec(s))) {
        const empty = !/[^ \t]/.test(s.slice(m[0].length))
        const ordered = m[1] !== undefined
        // a list interrupts a paragraph only with content, and (numbered) from 1
        if (!opened && all && this.leaf?.t === 'paragraph' && (empty || (ordered && Number(m[1]) !== 1))) break
        this.item(c, m[0], ordered, m[1], indent, enter)
        matched = this.open.length
        continue
      }
      break
    }

    const { at, blank } = c.next()
    all = matched === this.open.length
    if (!opened) {
      // a line that goes on with a paragraph without the marks of its quote or item ("lazy")
      if (!all && !blank && this.leaf?.t === 'paragraph') return this.text(c)
      if (!all) this.closeTo(matched)
    }
    if (blank) {
      this.closeLeaf()
      return
    }
    if (this.open[this.open.length - 1].t === 'list') this.open.pop()
    if (this.leaf?.t === 'table') {
      this.touch()
      this.leaf.rows.push(tableCells(c.line.slice(at)))
    } else this.text(c)
  }

  /** a line of a paragraph's text */
  private text(c: Cursor): void {
    const { indent } = c.next()
    c.skip()
    this.mark(c.pos)
    const s = c.rest()
    let p = this.leaf
    if (p?.t === 'paragraph') {
      this.touch()
      p.lines.push(s)
    } else {
      p = { t: 'paragraph', lines: [s], mathTo: -1, start: this.ln, end: this.ln }
      this.add(p)
    }
    // a $$ formula over several lines: they are the paragraph's, whatever they start with
    const brackets = this.math === 'brackets'
    const opens = s.startsWith('$$') ? s.indexOf('$$', 2) < 0 : brackets && s.startsWith('\\[') && !s.includes('\\]')
    if (this.math && indent < 4 && this.ln > p.mathTo && opens) {
      const ahead = [s]
      for (let j = this.ln + 1; j < this.lines.length && j < this.ln + 1000; j++) {
        const next = new Cursor(this.lines[j])
        this.match(next)
        ahead.push(next.rest())
        if (!ahead[ahead.length - 1].trim() || ahead[ahead.length - 1].includes(s[0] === '$' ? '$$' : '\\]')) break
      }
      const to = displayEnd(ahead, 0, brackets)
      if (to > 0) p.mathTo = this.ln + to
    }
  }

  private add(leaf: Leaf): void {
    this.open[this.open.length - 1].children.push(leaf)
    this.leaf = leaf
    this.touch()
  }

  private push(box: Container): void {
    this.open[this.open.length - 1].children.push(box)
    this.open.push(box)
    if (box.t === 'quote') this.quotes.push(this.open.length - 1)
    if (box.t !== 'list') this.depth++
    this.touch()
  }

  private closeTo(length: number): void {
    if (this.open.length <= length) return
    this.closeLeaf()
    while (this.open.length > length) {
      const { t } = this.open.pop()!
      if (t === 'quote') this.quotes.pop()
      if (t !== 'list') this.depth--
    }
  }

  private closeLeaf(): void {
    const leaf = this.leaf
    this.leaf = null
    if (leaf?.t === 'paragraph') leaf.lines = [this.definitions(leaf)]
    else if (leaf?.t === 'indented') {
      let n = leaf.lines.length
      while (n && !/[^ \t]/.test(leaf.lines[n - 1])) n--
      leaf.lines.length = n
    }
  }

  /** a list item whose marker the cursor is at */
  private item(c: Cursor, marker: string, ordered: boolean, number: string | undefined, indent: number, enter: () => void): void {
    enter()
    const delimiter = marker[marker.length - 1]
    let list = this.open[this.open.length - 1]
    if (list.t === 'list' && (list.ordered !== ordered || list.delimiter !== delimiter)) {
      this.open.pop()
      list = this.open[this.open.length - 1]
    }
    if (list.t !== 'list') this.push({ t: 'list', ordered, delimiter, from: ordered ? Number(number) : 1, children: [], start: this.ln, end: this.ln })
    c.skip()
    c.columns(marker.length)
    // the content starts after 1–4 columns of space; with more, or none before the line's end, after one
    const { indent: gap, blank } = c.next()
    const taken = blank || gap > 4 ? 1 : gap
    c.columns(taken)
    const box: Container = { t: 'item', width: indent + marker.length + taken, children: [], start: this.ln, end: this.ln }
    const task = TASK.exec(c.line.slice(c.pos, c.pos + 4) + ' ')
    if (task && isSpaceOrTab(c.line[c.pos + 3])) {
      box.checked = task[1] !== ' '
      c.columns(3)
      c.skip()
    }
    this.push(box)
  }

  /**
   * The paragraph is the header of a table when the line under it says so: its last line, with as many cells (a table
   * as GitHub has it; `a | b` over `---` is a heading).
   */
  private table(p: Leaf & { t: 'paragraph' }, under: string): boolean {
    const header = p.lines[p.lines.length - 1]
    if (!header.includes('|') || !(under.includes('|') || !header.startsWith('|'))) return false
    const head = tableCells(header)
    const marks = tableCells(under)
    if (head.length !== marks.length) return false
    const align = marks.map((m): Align => (m.startsWith(':') && m.endsWith(':') ? 'center' : m.endsWith(':') ? 'right' : m.startsWith(':') ? 'left' : ''))
    const table: Leaf = { t: 'table', align, head, rows: [], start: this.ln - 1, end: this.ln }
    p.lines.pop()
    if (p.lines.length) {
      p.end = this.ln - 2
      this.closeLeaf()
      this.add(table)
    } else {
      const box = this.open[this.open.length - 1]
      box.children[box.children.length - 1] = table
      this.leaf = table
      this.touch()
    }
    return true
  }

  /** reads the link definitions a paragraph starts with; what is left of its text */
  private definitions(p: Leaf & { t: 'paragraph' }): string {
    const s = p.lines.join('\n')
    let i = 0
    while (s[i] === '[') {
      const end = this.definition(s, i)
      if (end < 0) break
      i = end
    }
    // (their lines are lines of their own)
    for (let k = s.indexOf('\n'); k >= 0 && k < i; k = s.indexOf('\n', k + 1)) p.start++
    let to = s.length
    while (to > i && (isSpaceOrTab(s[to - 1]) || s[to - 1] === '\n')) to--
    return s.slice(i, to)
  }

  /** `[label]: address "title"` at `i`: where the text goes on after it, or -1 */
  private definition(s: string, i: number): number {
    const colon = labelEnd(s, i)
    if (colon < 0 || s[colon] !== ':') return -1
    const label = normalizeLabel(s.slice(i + 1, colon - 1))
    if (!label || (this.footnotes && /^\^\S/.test(label) && !label.includes(' '))) return -1
    /** past spaces and one line break at most */
    const space = (j: number) => {
      while (isSpaceOrTab(s[j])) j++
      if (s[j] === '\n') j++
      while (isSpaceOrTab(s[j])) j++
      return j
    }
    /** after the line's end, when only spaces are left of it; else -1 */
    const lineEnd = (j: number) => {
      while (isSpaceOrTab(s[j])) j++
      return j >= s.length ? s.length : s[j] === '\n' ? j + 1 : -1
    }
    const from = space(colon + 1)
    const d = destination(s, from)
    if (!d || d.end === from) return -1
    const at = space(d.end)
    const title = at > d.end ? linkTitle(s, at) : null
    let end = title ? lineEnd(title.end) : -1
    const titled = end >= 0
    if (!titled) end = lineEnd(d.end)
    if (end < 0) return -1
    if (!this.part && !this.refs.defs.has(label)) this.refs.defs.set(label, { href: unescapeText(d.url), title: titled ? unescapeText(title!.title) : undefined })
    return end
  }

  /** the blocks as the tree has them, their text read */
  private blocks(nodes: Node[]): Block[] {
    const out: Block[] = []
    const inline = (s: string, head = false) => {
      const made: Construct[] | undefined = this.constructs ? [] : undefined
      const nodes = parseInline(s, this.refs, this.math, this.tags, made, head)
      if (made?.length) this.constructs!.set(nodes, made)
      return nodes
    }
    let broken = 0
    for (let k = 0; k < nodes.length; k++) {
      const n = nodes[k]
      const had = out.length
      if (n.t === 'html' && this.at && broken < MAX_BROKEN_TABLES) {
        const found = this.tableFrom(nodes, k)
        if (found) {
          out.push(found.block)
          k = found.last
          this.at.set(found.block, [n.start, found.end])
          continue
        }
        if (found === null) broken++
      }
      if (n.t === 'paragraph') {
        // (nothing is left of one that was definitions)
        if (n.lines[0]) out.push({ t: 'paragraph', children: inline(n.lines[0]) })
      } else if (n.t === 'heading') out.push({ t: 'heading', level: n.level, children: inline(n.text, n.atx) })
      else if (n.t === 'rule') out.push({ t: 'rule' })
      else if (n.t === 'fence' || n.t === 'indented') {
        const text = n.lines.length ? n.lines.join('\n') + '\n' : ''
        out.push({ t: 'code', lang: n.t === 'fence' ? n.lang : '', text, fenced: n.t === 'fence' })
      } else if (n.t === 'table') {
        const head = n.head.map((s) => inline(s, true))
        const rows = n.rows.map((cells) => {
          // as many cells as the header's, the missing ones empty while the document has not had too many of those
          const empty = Math.min(Math.max(0, head.length - cells.length), MAX_FILLED_CELLS - this.filled)
          this.filled += empty
          return n.head.slice(0, cells.length + empty).map((_, k) => inline(cells[k] ?? '', true))
        })
        out.push({ t: 'table', align: n.align, head, rows })
      } else if (n.t === 'quote') out.push({ t: 'quote', children: this.blocks(n.children) })
      else if (n.t === 'html') out.push(this.html_(n))
      else if (n.t === 'list') out.push(this.list(n))
      // (a footnote's text is not where it is defined: see `notes`)
      if (this.at && out.length > had) this.at.set(out[had], [n.start, n.end])
    }
    return out
  }

  /**
   * The table that begins in the block of HTML at `k` and goes on behind it: the last of the nodes it takes, and the block
   * of them all. Undefined: that block leaves no table open; null: something of it stands in no cell, or it has an end
   * that the Markdown before it cannot be cut off from.
   */
  private tableFrom(nodes: Node[], k: number): { last: number; end: number; block: Block } | undefined | null {
    const first = nodes[k] as Leaf & { t: 'html' }
    const text = first.lines.join('\n')
    if (!/<table/i.test(text)) return undefined
    const t = new OpenTables(this.nest)
    let fine = t.html(text, !!first.until)
    if (t.ended) return undefined
    let last = k
    let next = first.end + 1
    while (fine && !t.ended && last < nodes.length - 1) {
      const n = nodes[last + 1]
      // (what a footnote says is not of the text it is defined in)
      if (n.t === 'note') break
      const between = this.raw(next, n.t === 'html' ? n.start - 1 : n.end, first.within)
      t.between('\n')
      next = Math.max(next, n.end + 1)
      if (n.t === 'html') {
        // (lines that are no more blank are link definitions, as everywhere)
        if (between.length) (between.some((l) => /[^ \t]/.test(l)) ? t.markdown(between.join('\n'), false) : t.between(between.join('\n'))), t.between('\n')
        fine = t.html(n.lines.join('\n'), !!n.until)
      } else {
        let a = 0
        while (a < between.length && !/[^ \t]/.test(between[a])) a++
        if (a) t.between(between.slice(0, a).join('\n') + '\n')
        const lines = between.slice(a)
        const shown = n.t !== 'paragraph' || !!n.lines[0]
        if (!shown) t.markdown(lines.join('\n'), false)
        else {
          const leaves: LeafText[] = []
          if (!t.inCell) return null
          const all = lines.join('\n')
          if (SOME_TAG.test(all)) leavesOf(n, n.end - lines.length + 1, leaves)
          const pieces = leaves.length ? cutUp(lines, leaves) : undefined
          if (pieces === null) return null
          for (const p of pieces ?? [{ md: true, text: all }]) {
            if (!p.md) fine = t.html(p.text) && fine
            else if (t.inCell) t.markdown(p.text, true)
            else return null
          }
        }
      }
      last++
    }
    if (!fine) return null
    if (last === k) return undefined
    const all = nodes.slice(k, last + 1)
    // (none of them is the first of others: they are read as they are)
    const pieces = () => {
      const out: Block[] = []
      for (let i = 0; i < all.length; i++) {
        const n = all[i]
        if (n.t === 'html') {
          const b = this.html_(n)
          this.at!.set(b, [n.start, n.end])
          out.push(b)
          continue
        }
        let to = i
        while (to < all.length && all[to].t !== 'html') to++
        out.push(...this.blocks(all.slice(i, to)))
        i = to - 1
      }
      return out
    }
    const cells = t.cells(pieces)
    return { last, end: first.start + cells.text.split('\n').length - 1, block: { t: 'html', text: cells.text, cells } }
  }

  /** the lines `from` to `to` without the marks of the containers `within` */
  private raw(from: number, to: number, within: Container[]): string[] {
    const out: string[] = []
    for (let y = from; y <= to; y++) out.push(this.inside(this.lines[y], within))
    return out
  }

  /** a line that is not the first in the containers `within`, without their marks */
  private inside(line: string, within: Container[]): string {
    const c = new Cursor(line)
    for (const box of within) {
      const { at, indent, blank } = c.next()
      if (box.t === 'quote') {
        // (a line that goes on with a paragraph without the mark)
        if (indent > 3 || c.line[at] !== '>') break
        c.skip()
        c.columns(1)
        if (isSpaceOrTab(c.line[c.pos])) c.columns(1)
      } else if (box.t === 'item' || box.t === 'note') {
        const width = box.t === 'item' ? box.width : 4
        if (blank) c.skip()
        else if (indent < width) break
        else c.columns(width)
      }
    }
    return c.rest()
  }

  private html_(n: Leaf & { t: 'html' }): Block {
    // (blank lines at its end are of what follows)
    let k = n.lines.length
    while (k && !/[^ \t]/.test(n.lines[k - 1])) k--
    return { t: 'html', text: n.lines.slice(0, k).join('\n') }
  }

  private list(list: Container & { t: 'list' }): Block {
    // loose: a blank line between two of its items, or between two blocks of one of them
    const apart = (nodes: Node[]) => nodes.some((n, k) => k > 0 && n.start > nodes[k - 1].end + 1)
    const tight = !apart(list.children) && !list.children.some((item) => apart((item as Container).children))
    const items = list.children.map((n): ListItem => {
      const item = n as Container & { t: 'item' }
      const made: ListItem = { checked: item.checked, children: this.blocks(item.children) }
      this.at?.set(made, [item.start, item.end])
      return made
    })
    return { t: 'list', ordered: list.ordered, start: list.from, tight, items }
  }
}

/** the lines as the parser reads them: no byte order mark, one kind of line end, no NUL */
function linesOf(md: string): string[] {
  const lines = md.replace(/^\ufeff/, '').replace(/\r\n?/g, '\n').replace(/\u0000/g, '\ufffd').split('\n')
  // (the line break at the end of the text is no line of its own)
  if (lines.length > 1 && !lines[lines.length - 1]) lines.pop()
  return lines
}

const budget = (md: string) => Math.max(10 * md.length, MIN_REFERENCE_BUDGET)

/** gives each footnote its number by the order of the first marks, and counts them (those in a picture's alt text are words) */
function numberNotes(blocks: Block[], out: NoteText[]): void {
  const inline = (nodes: Inline[]) => {
    const todo = [...nodes].reverse()
    while (todo.length) {
      const n = todo.pop()!
      if (n.t === 'note') {
        if (!n.note.uses++) n.note.number = out.push(n.note)
      } else if (n.t !== 'image' && 'children' in n) for (let k = n.children.length - 1; k >= 0; k--) todo.push(n.children[k])
    }
  }
  const walk = (blocks: Block[]) => {
    for (const b of blocks) {
      if (b.t === 'paragraph' || b.t === 'heading') inline(b.children)
      else if (b.t === 'quote') walk(b.children)
      else if (b.t === 'list') for (const item of b.items) walk(item.children)
      else if (b.t === 'table') for (const row of [b.head, ...b.rows]) row.forEach(inline)
      else if (b.t === 'html' && b.cells) walk(b.cells.blocks)
    }
  }
  walk(blocks)
}

/**
 * Reads a text with its footnotes: a definition that has no mark is text, as a mark without a definition is. Which have
 * one is known once the text is read, so it is read again without the others. `make`: a parser that has read nothing.
 */
function readNotes(md: string, make: () => Parser): { parser: Parser; blocks: Block[] } {
  let labels: Set<string> | null = new Set<string>()
  for (const m of md.matchAll(/\[(\^[^\]\s]{1,200})\]:/g)) labels.add(normalizeLabel(m[1]))
  // (without some of them the lines under these are read anew: that may leave a mark, or a definition, to text again)
  for (let round = 0; labels?.size && round < 8; round++) {
    const parser = make()
    parser.labels = new Set(labels)
    parser.footnotes = true
    const blocks = parser.parse()
    labels = parser.marked(round < 4)
    if (!labels) return { parser, blocks }
  }
  const parser = make()
  parser.footnotes = true
  return { parser, blocks: parser.parse() }
}

/** the blocks of a Markdown text; `notes`: footnotes are read too, and put in it by their numbers */
export function parseMarkdown(md: string, math: MathMode, notes?: NoteText[]): Block[] {
  const make = () => new Parser(linesOf(md), math, budget(md))
  if (!notes) return make().parse()
  const { parser, blocks } = readNotes(md, make)
  notes.push(...parser.notes)
  return blocks
}

/** the lines of a Markdown text that CommonMark takes as a block of HTML, counted from 0 */
export function htmlBlockLines(md: string, math: boolean): Set<number> {
  const lines = linesOf(md)
  const front = frontLines(lines)
  // (no line of HTML without a "<" somewhere)
  if (!md.includes('<')) return new Set()
  return readNotes(md, () => {
    const parser = new Parser(front ? lines.map((l, k) => (k < front ? '' : l)) : lines, math, budget(md))
    parser.html = new Set()
    return parser
  }).parser.html!
}

/**
 * Front matter: a `---` line first, YAML right below it, and another `---` (or `...`) that closes it; how many lines it
 * takes (0: none). Anything else between the two is text: the first `---` is a rule then, as any other. (Two `---` with
 * nothing between are front matter without an entry.)
 */
export function frontLines(lines: string[]): number {
  if (!/^---[ \t]*$/.test(lines[0] ?? '') || !(lines[1] ?? '').trim()) return 0
  let yaml = false
  // the quotes and brackets open at the start of a line, and the indent of a key whose text goes on in the lines below
  const open: string[] = []
  let deep = -1
  for (let k = 1; k < lines.length; k++) {
    const line = lines[k]
    if (/^(---|\.\.\.)[ \t]*$/.test(line)) return (yaml || k === 1) && !open.length ? k + 1 : 0
    if (open.length) {
      opened(line, open)
      continue
    }
    if (/^[ \t]*(#|$)/.test(line)) continue
    const [, indent, item, rest] = /^([ \t]*)((?:-(?:[ \t]+|$))*)(.*)$/.exec(line)!
    if (deep >= 0 && indent.length > deep) continue
    // the first line that is no comment says it: `key: value`, or an open brace. Below it stand keys, items and what is indented
    if (!yaml ? !isKey(line) && line.trim() !== '{' : !indent && !item && !isKey(line)) return 0
    yaml = true
    const key = /^(?:"(?:[^"\\]|\\.)*"|'(?:[^']|'')*')[ \t]*:(?=[ \t]|$)/.exec(rest)?.[0].length ?? (/^["'[{]/.test(rest) ? 0 : rest.search(/:(?:[ \t]|$)/) + 1)
    const value = rest.slice(key).replace(/^[ \t]*(?:[&!]\S*[ \t]*)*/, '')
    if (/^["'[{]/.test(value)) opened(value, open)
    deep = !value || /^["'[{#]/.test(value) ? -1 : indent.length - (key || item ? 0 : 1)
  }
  return 0
}

/** whether the text begins with a `---` line and has another (or `...`) below: all to that one was front matter before revision 164 of the shared operations */
export const ruledFront = (lines: string[]): boolean => /^---[ \t]*$/.test(lines[0] ?? '') && lines.some((l, k) => k > 0 && /^(---|\.\.\.)[ \t]*$/.test(l))

/** `open`, the quotes and brackets of YAML that are open before `text`, made those that are behind it */
function opened(text: string, open: string[]) {
  let before = open.length ? '' : ','
  for (let k = 0; k < text.length; k++) {
    const c = text[k]
    const last = open[open.length - 1]
    if (last === '"' || last === "'") {
      if (c === '\\' && last === '"') k++
      else if (c === last) {
        if (c === "'" && text[k + 1] === c) k++
        else open.pop()
      }
    } else if (c === '#' && (!k || /[ \t]/.test(text[k - 1]))) break
    else if (c === '[' || c === '{' || ((c === '"' || c === "'") && /[[{,:]|^$/.test(before))) open.push(c)
    else if ((c === ']' && last === '[') || (c === '}' && last === '{')) open.pop()
    if (!open.length) break
    if (!/[ \t]/.test(c)) before = c
  }
}

/** whether a line gives a key of YAML its value: `title: x`, `"a b":`, `{ title: x }`; not a list, a quote, bold text … */
const isKey = (line: string) => /^[ \t]*(?![-+?][ \t]|\d+[.)][ \t])[^\s#:,[\]}&*!|>%@`~]/.test(line) && /:(?:[ \t]|$)/.test(line)

/** the tree of a text and where its nodes stand in it: lines counted from 0, as the file has them */
export interface Source {
  blocks: Block[]
  /** the first and last line of each block and list item */
  at: Map<object, [first: number, last: number]>
  /** for each line: the column (in characters) its block's text begins at; -1: none */
  cut: Int32Array
  /** what each text (a paragraph's, a heading's, a cell's) holds besides text */
  constructs: Map<Inline[], Construct[]>
  /** the footnotes, by their numbers: their lines are no part of the tree */
  notes: NoteText[]
  lines: string[]
  /** lines of front matter at the start, which are no part of the tree */
  front: number
  /** the link definitions and footnotes of the text, which a part of it is read with */
  refs: References
}

/**
 * `parseMarkdown` with the places; front matter is left out of the tree. `refs`: the text is a part of another one (the
 * content of a cell, see `Cells`), whose link definitions and footnotes these are; `nest`: see `OpenTables`
 */
export function parseSource(md: string, math: boolean, refs?: References, nest?: boolean): Source {
  const lines = linesOf(md)
  const front = refs ? 0 : frontLines(lines)
  const constructs = new Map<Inline[], Construct[]>()
  const make = () => {
    const parser = new Parser(front ? lines.map((l, k) => (k < front ? '' : l)) : lines, math, budget(md), refs, nest)
    parser.at = new Map()
    parser.html = new Set()
    parser.tags = true
    parser.constructs = constructs
    parser.cut = new Int32Array(lines.length).fill(-1)
    return parser
  }
  const read = () => {
    const parser = make()
    parser.footnotes = true
    return { parser, blocks: parser.parse() }
  }
  const { parser, blocks } = refs ? read() : readNotes(md, make)
  return { blocks, at: parser.at!, cut: parser.cut!, constructs, notes: parser.notes, lines, front, refs: refs ?? { ...parser.known(), left: budget(md) } }
}
