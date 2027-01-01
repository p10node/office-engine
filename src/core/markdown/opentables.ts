/**
 * Finds how far a table of HTML goes in a Markdown file, and what of its text is Markdown (see `Cells` of tree.ts): the
 * blocks behind the one it begins in are taken in one after the other. A tag of the table counts where a page has it as a
 * tag, at the end of a line of Markdown too.
 */
import type { Cells } from './tree'

// (comments and what is read whole first, as `AROUND` of inlinehtml.ts; the parts of a table, but its columns)
const IN_TABLES = /<!--[\s\S]*?(?:-->|$)|<(script|style|textarea)(?=[\s/>])[\s\S]*?(?:<\/\1\s*>|$)|<(\/?)(table|caption|thead|tbody|tfoot|tr|td|th)(?=[\s/>])(?:[^<>"']|"[^"<>]*"|'[^'<>]*')*>/gi
export const SOME_TAG = /<\/?(?:table|caption|thead|tbody|tfoot|tr|td|th)[\s/>]/i

/** something to see stands in a piece of HTML with no tag of a table in it */
const shows = (html: string) => /\S/.test(html) && /\S|<img[\s/>]/i.test(html.replace(/<(?!img[\s/>])(?:[^<>"']|"[^"<>]*"|'[^'<>]*')*>/gi, '').replace(/&nbsp;/gi, ' '))

/** a text of Markdown as long as it is, without what no tag can stand in */
const withoutCode = (text: string) => text.replace(/\\[!-/:-@[-`{-~]|(?<!`)(`+)(?!`)[\s\S]*?(?<!`)\1(?!`)/g, (m) => ' '.repeat(m.length))

/** the tags of the table around `text` in it, from where to where; `inner`: the tables open before it that are not around it */
function outerTags(text: string, inner: number[]): [from: number, to: number][] {
  const out: [number, number][] = []
  if (SOME_TAG.test(text))
    for (const m of text.matchAll(IN_TABLES)) {
      if (!m[3]) continue
      const table = m[3].toLowerCase() === 'table'
      if (table && !m[2]) inner.push(0)
      else if (!inner.length) out.push([m.index, m.index + m[0].length])
      else if (table) inner.pop()
    }
  return out
}

/** the text a block of Markdown ends with, as it is read for tags; `html`: a block of HTML, a tag is one wherever it stands */
export interface LeafText {
  text: string
  html: boolean
  /** the line its text begins on, counted from that of the block */
  line: number
  /** a table, whose text is that of its lines: a tag behind the last `|` of them is in none of its cells */
  rows?: true
}

/** a text that is a block of another kind, or the definition of a link, where it does not go on with a paragraph */
const BEGINS_BLOCK = /^[ \t]*(?:#{1,6}(?:\s|$)|[-+*=](?:\s|$)|\d+[.)](?:\s|$)|```|~~~|[>|<]|\[[^\]]*\]:|[-_*=]{2,}\s*$)|^(?: {4}| *\t)/

/**
 * A block of Markdown, whose `lines` are given, as the Markdown and HTML it is in a cell: a tag of the table around it in
 * the last of its `leaves` ends the Markdown, and what is behind the tag begins it again. Undefined: it has no such tag;
 * null: one where it cannot be cut.
 */
export function cutUp(lines: string[], leaves: LeafText[]): { md: boolean; text: string }[] | undefined | null {
  const inner: number[] = []
  for (const { html, line, rows, text: own } of leaves) {
    const text = rows ? lines.slice(line).join('\n') : own
    const tags = outerTags(html ? text : withoutCode(text), inner)
    if (!tags.length) continue
    const at = tags[0][0]
    if (rows && !/\|[ \t]*$/.test(text.slice(0, at))) return null
    const rest = text.slice(at).split('\n')
    const y = line + text.slice(0, at).split('\n').length - 1
    const row = lines[y]?.trimEnd() ?? ''
    const first = rest[0].trimEnd()
    // (its lines are those of the block, but for the marks of what is in it, and nothing stands behind it)
    if (!row.endsWith(first) || rest.slice(1).some((l, i) => l.trim() !== (lines[y + 1 + i] ?? '').trim()) || lines.slice(y + rest.length).some((l) => l.trim())) return null
    const col = row.length - first.length
    const out = [{ md: true, text: [...lines.slice(0, y), lines[y].slice(0, col)].join('\n') }]
    const tail = [lines[y].slice(col), ...lines.slice(y + 1)].join('\n')
    if (html) return [...out, { md: false, text: tail }]
    let from = 0
    for (const [a, b] of outerTags(withoutCode(tail), [])) {
      const between = tail.slice(from, a)
      if (between.trim()) {
        if (between.replace(/^[ \t]*\n/, '').split('\n').some((l) => BEGINS_BLOCK.test(l))) return null
        out.push({ md: true, text: between })
      } else out.push({ md: false, text: between })
      out.push({ md: false, text: tail.slice(a, b) })
      from = b
    }
    const between = tail.slice(from)
    if (between.trim() && between.replace(/^[ \t]*\n/, '').split('\n').some((l) => BEGINS_BLOCK.test(l))) return null
    out.push({ md: !!between.trim(), text: between })
    return out
  }
  return undefined
}

/** the cell that is open behind a tag of a table, as a page has it; `cell`: before it */
const cellBehind = (cell: string, tag: string, end: boolean): string =>
  /^(?:td|th|caption)$/.test(tag) ? (!end ? tag : tag === cell ? '' : cell) : end && cell === 'caption' ? cell : ''

/** where the blank lines at the end of `text` begin: the break before them */
function endOfText(text: string): number {
  let i = text.length
  while (i && ' \t\n'.includes(text[i - 1])) i--
  const at = text.indexOf('\n', i)
  return at < 0 ? text.length : at
}

/** the tables open at a place of a Markdown file, and the text read since the first of them began */
export class OpenTables {
  /** the innermost last: the cell of it (or its caption) that is open, or '' */
  private open: string[] = []
  /** the pieces of the text, HTML and Markdown in turn; `shown`: not only link definitions */
  private pieces: { md: boolean; text: string; shown: boolean }[] = []
  /** a table in a cell of the outermost one is open, which is read as the Markdown of that cell is */
  private nested = false

  /** `nest`: a table in a cell is taken as a table of its own */
  constructor(private nest: boolean) {}

  /** no table is open */
  get ended(): boolean {
    return !this.open.length
  }

  /** Markdown may stand here: a page shows what is in a table and in no cell of it before the table */
  get inCell(): boolean {
    return this.nested || !!this.open[this.open.length - 1]
  }

  private add(md: boolean, text: string, shown = true): void {
    if (!text) return
    const last = this.pieces[this.pieces.length - 1]
    // (blank lines are of what they stand beside)
    if (last && (last.md === md || !/[^ \t\n]/.test(text))) last.text += text
    else this.pieces.push({ md, text, shown: false })
    if (md && shown) this.pieces[this.pieces.length - 1].shown = true
  }

  /** the lines between two blocks, and the break before a block */
  between(text: string): void {
    this.add(false, text)
  }

  markdown(text: string, shown: boolean): void {
    this.add(true, text, shown)
  }

  /** a text of HTML; false: something in it stands in a table and in no cell. `whole`: nothing in it ends at a blank line */
  html(text: string, whole = false): boolean {
    let fine = true
    /** up to where the tags are read, and up to where the text is in `pieces` */
    let read = 0
    let from = 0
    const between = (to: number) => {
      if (this.open.length && !this.inCell && shows(text.slice(read, to))) fine = false
    }
    for (const m of text.matchAll(IN_TABLES)) {
      between(m.index)
      read = m.index + m[0].length
      const name = m[3]?.toLowerCase()
      if (!name) continue
      if (name !== 'table') {
        if (this.open.length) this.open[this.open.length - 1] = cellBehind(this.open[this.open.length - 1], name, !!m[2])
      } else if (!m[2]) {
        if (this.open.length && !this.inCell) fine = false
        if (this.nest && !whole && this.open.length === 1 && !this.nested) {
          this.add(false, text.slice(from, m.index))
          from = m.index
          this.nested = true
        }
        this.open.push('')
      } else {
        this.open.pop()
        if (this.nested && this.open.length === 1) {
          read += /^[ \t]*(?=\n|$)/.exec(text.slice(read, read + 99))?.[0].length ?? 0
          this.add(true, text.slice(from, read))
          from = read
          this.nested = false
        }
      }
    }
    between(text.length)
    this.add(this.nested, text.slice(from))
    return fine
  }

  /** the block of them all; `blocks` reads those CommonMark has there, when they are asked for */
  cells(blocks: () => Cells['blocks']): Cells {
    const { pieces } = this
    // (blank lines behind code that never ends are not of the block)
    const all = pieces.map((p) => p.text).join('')
    const whole = all.slice(0, endOfText(all))
    const lines: string[] = []
    const runs: Cells['runs'] = []
    /** the piece begins on the line the one before ends on */
    let begins = false
    /** what the piece before left to this one */
    let left = ''
    for (let k = 0; k < pieces.length; k++) {
      const { md, shown } = pieces[k]
      const last = k === pieces.length - 1
      let text = left + pieces[k].text
      left = ''
      let ends = false
      // (blank lines around Markdown are of the HTML)
      const to = md ? endOfText(text) : text.length
      if (to < text.length) {
        left = text.slice(to + 1)
        text = text.slice(0, to)
      } else if (!last) {
        if (text.endsWith('\n')) text = text.slice(0, -1)
        else if (pieces[k + 1].text.startsWith('\n')) pieces[k + 1].text = pieces[k + 1].text.slice(1)
        else ends = true
      }
      const from = lines.length
      for (const l of text.split('\n')) lines.push(l)
      if (md) runs.push({ from, to: lines.length - 1, silent: !shown, ...(begins ? { begins: true as const } : {}), ...(ends ? { ends: true as const } : {}) })
      begins = ends
    }
    let read: Cells['blocks'] | undefined
    return { lines, text: whole, runs, get blocks() { return (read ??= blocks()) } }
  }
}
