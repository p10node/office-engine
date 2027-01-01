/**
 * What a Word binary document and an RTF file both say, and the one writer of each WordprocessingML element for it:
 * the two readers only fill in the descriptions.
 */
import { formatNumber } from '../docx/numbering'
import { XML_HEAD } from '../ooxml'
import { escAttr } from '../raw'

// ---------------------------------------------------------------- notes

/** number format, first number and restart of footnotes or endnotes */
export interface NoteProps {
  fmt?: string
  start?: number
  restart?: 'continuous' | 'eachSect' | 'eachPage'
}

/** `w:footnotePr` / `w:endnotePr`, '' when all is Word's default; `refs`: the separator notes, in the settings */
export function noteProps(tag: 'footnotePr' | 'endnotePr', p: NoteProps, fmt: string, refs = ''): string {
  const x =
    (p.fmt && p.fmt !== fmt ? `<w:numFmt w:val="${p.fmt}"/>` : '') +
    (p.start !== undefined && p.start > 1 ? `<w:numStart w:val="${p.start}"/>` : '') +
    (p.restart && p.restart !== 'continuous' ? `<w:numRestart w:val="${p.restart}"/>` : '') +
    refs
  return x ? `<w:${tag}>${x}</w:${tag}>` : ''
}

// ---------------------------------------------------------------- the settings part

export interface DocSettings {
  /** the page color is shown */
  background?: boolean
  mirrorMargins?: boolean
  trackRevisions?: boolean
  /** what may be done with a protected document, and whether the protection is on (a password is not kept) */
  protection?: { edit: 'readOnly' | 'comments' | 'trackedChanges' | 'forms'; enforced: boolean }
  defaultTab: number
  autoHyphenation?: boolean
  evenAndOddHeaders?: boolean
  /** the space after a paragraph and the space before the next are added up, not the larger of the two taken */
  addSpace?: boolean
  /** `noteProps` of the footnotes and the endnotes */
  notePr?: string
}

export function settingsXml(ns: string, s: DocSettings): string {
  const p = s.protection
  return (
    `${XML_HEAD}<w:settings ${ns}>` +
    (s.background ? '<w:displayBackgroundShape/>' : '') +
    (s.mirrorMargins ? '<w:mirrorMargins/>' : '') +
    (s.trackRevisions ? '<w:trackRevisions/>' : '') +
    (p ? `<w:documentProtection w:edit="${p.edit}" w:enforcement="${p.enforced ? 1 : 0}"/>` : '') +
    `<w:defaultTabStop w:val="${s.defaultTab}"/>` +
    (s.autoHyphenation ? '<w:autoHyphenation/>' : '') +
    (s.evenAndOddHeaders ? '<w:evenAndOddHeaders/>' : '') +
    '<w:characterSpacingControl w:val="doNotCompress"/>' +
    (s.notePr ?? '') +
    `<w:compat>${s.addSpace ? '<w:doNotUseHTMLParagraphAutoSpacing/>' : ''}` +
    '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
  )
}

/** the document part with a page color (`w:background`, before the body) */
export const withBackground = (documentXml: string, color: string | undefined): string =>
  color ? documentXml.replace('<w:body>', `<w:background w:color="${color}"/><w:body>`) : documentXml

// ---------------------------------------------------------------- tables and sections

/** where a table with text around it stands */
export interface TablePos {
  hAnchor: 'text' | 'margin' | 'page'
  vAnchor: 'margin' | 'page' | 'text'
  /** twips, or an alignment (`right`, `center`…) */
  x: number | string
  y: number | string
  /** the distances from the text around */
  left: number
  right: number
  top: number
  bottom: number
  noOverlap?: boolean
}

/** the elements of `w:tblPr` that come before the width: the position of a floating table, a right-to-left table */
export function tblHeadXml(pos: TablePos | undefined, bidi: boolean): string {
  let x = ''
  if (pos) {
    const n = (v: number) => Math.round(Math.max(-31680, Math.min(31680, v)))
    const at = (axis: 'X' | 'Y', v: number | string) => (typeof v === 'string' ? ` w:tblp${axis}Spec="${v}"` : ` w:tblp${axis}="${n(v)}"`)
    const dist = (side: string, v: number) => (v > 0 ? ` w:${side}FromText="${n(v)}"` : '')
    x =
      `<w:tblpPr${dist('left', pos.left)}${dist('right', pos.right)}${dist('top', pos.top)}${dist('bottom', pos.bottom)}` +
      ` w:vertAnchor="${pos.vAnchor}" w:horzAnchor="${pos.hAnchor}"${at('X', pos.x)}${at('Y', pos.y)}/>`
    if (pos.noOverlap) x += '<w:tblOverlap w:val="never"/>'
  }
  return bidi ? x + '<w:bidiVisual/>' : x
}

export interface Ruby {
  /** the properties of the run it stands in */
  rPr: string
  align: string
  /** the sizes of the guide text and of the text below it, and how far the one is raised, in half points */
  hps: number
  size: number
  raise: number
  lid: string
  /** the runs of the guide text and of the text below it */
  rt: string
  base: string
}

/** the run of a phonetic guide (furigana, pinyin) over its text */
export const rubyRun = (r: Ruby): string =>
  `<w:r>${r.rPr}<w:ruby><w:rubyPr><w:rubyAlign w:val="${r.align}"/><w:hps w:val="${r.hps}"/><w:hpsRaise w:val="${r.raise}"/><w:hpsBaseText w:val="${r.size}"/><w:lid w:val="${escAttr(r.lid)}"/></w:rubyPr>` +
  `<w:rt>${r.rt}</w:rt><w:rubyBase>${r.base}</w:rubyBase></w:ruby></w:r>`

/** `w:tblCellSpacing` (twips): half the room between two cells, as `.doc` and RTF say it too */
export const spacingXml = (half: number): string => `<w:tblCellSpacing w:w="${Math.max(0, Math.min(15840, half))}" w:type="dxa"/>`

/**
 * Whether a table row is a tracked change: the mark at its end says so. Word marks that end alone where a whole row was
 * put in or taken out. Where some of its cells are marked and others are not, the row is not one: rejecting it would take
 * text away that was never tracked.
 */
export class RowMarks {
  private cells = 0
  private marked = { ins: 0, del: 0 }

  /** the mark at the end of the next cell */
  cell(end: { ins?: boolean; del?: boolean }) {
    this.cells++
    if (end.ins) this.marked.ins++
    if (end.del) this.marked.del++
  }

  /** whether a row whose own end has the mark is a tracked one */
  whole(kind: 'ins' | 'del'): boolean {
    return !this.marked[kind] || this.marked[kind] === this.cells
  }
}

/** `w:textDirection` of a table cell, by the binary formats' TextFlow number (RTF names its directions) */
export const CELL_FLOW: Record<number, string | undefined> = { 1: 'tbRl', 3: 'btLr', 4: 'lrTbV', 5: 'tbRlV' }

/** `w:textDirection` of a section, by its text flow number (MSOTXFL: `sprmSTextFlow`, `\stextflow`) */
export const SECTION_FLOW: Record<number, string | undefined> = { 1: 'tbRl', 2: 'btLr', 3: 'tbRl', 5: 'tbRlV' }

// ---------------------------------------------------------------- form fields

/** a check box or drop-down of a form */
export interface FormField {
  kind: 'check' | 'list'
  name?: string
  /** the value: a box's 0 / 1, a list's entry number; `res` is unset while the field has no value of its own */
  def: number
  res?: number
  /** a box's size in half-points (else it follows the text) */
  size?: number
  items: string[]
}

/** what a form field shows: a box's glyph, a list's chosen entry */
export function formShown(f: FormField): string {
  const v = f.res ?? f.def
  return f.kind === 'check' ? (v ? '\u2612' : '\u2610') : (f.items[v] ?? '')
}

/** `w:ffData`, what makes the field a form field one can still tick or choose in */
export function ffDataXml(f: FormField): string {
  // (Word's limits: a name of 20 characters, 25 entries)
  const text = (s: string, max: number) => escAttr(s.slice(0, max).replace(/[\u0000-\u001f\ufffe\uffff]|[\ud800-\udfff]/g, ''))
  const box =
    f.kind === 'check'
      ? `<w:checkBox>${f.size ? `<w:size w:val="${f.size}"/>` : '<w:sizeAuto/>'}<w:default w:val="${f.def ? 1 : 0}"/>` +
        `${f.res === undefined ? '' : `<w:checked w:val="${f.res ? 1 : 0}"/>`}</w:checkBox>`
      : `<w:ddList>${f.res === undefined ? '' : `<w:result w:val="${f.res}"/>`}<w:default w:val="${f.def}"/>` +
        `${f.items.slice(0, 25).map((i) => `<w:listEntry w:val="${text(i, 255)}"/>`).join('')}</w:ddList>`
  return `<w:ffData><w:name w:val="${text(f.name ?? '', 20)}"/><w:enabled/><w:calcOnExit w:val="0"/>${box}</w:ffData>`
}

// ---------------------------------------------------------------- numbers Word counts itself

/** the levels of an AUTONUMOUT number: its format, and what stands around it */
const OUTLINE: [string, string, string][] = [
  ['upperRoman', '', '.'], ['upperLetter', '', '.'], ['decimal', '', '.'], ['lowerLetter', '', ')'], ['decimal', '(', ')'],
  ['lowerLetter', '(', ')'], ['lowerRoman', '(', ')'], ['lowerLetter', '(', ')'], ['lowerRoman', '(', ')'],
]

/** the format a `\*` switch names */
function switchFormat(instr: string): string | undefined {
  const m = /\\\*\s*(arabic|roman|alphabetic)\b/i.exec(instr)
  if (!m) return
  const upper = m[1][0] === m[1][0].toUpperCase()
  const name = m[1].toLowerCase()
  return name === 'arabic' ? 'decimal' : name === 'roman' ? (upper ? 'upperRoman' : 'lowerRoman') : upper ? 'upperLetter' : 'lowerLetter'
}

/**
 * The fields Word numbers as it shows them and stores without a result (AUTONUM, AUTONUMLGL, AUTONUMOUT, SEQ),
 * counted in the order of the text. A paragraph's level is its heading level (0-8); text that is no heading is
 * numbered one level below the last numbered heading.
 */
export class AutoNumbers {
  private counts = new Array<number>(9).fill(0)
  private under = 0
  /** headings so far of each level or above it */
  private headings = new Array<number>(9).fill(0)
  private seqs = new Map<string, { n: number; seen: number }>()

  /** a heading paragraph of this level has been passed (a SEQ with `\s` starts again there) */
  heading(level: number) {
    for (let k = Math.max(0, level); k < 9; k++) this.headings[k]++
  }

  /**
   * What the field shows; undefined: not a field counted here. `result`: what the file stores for it, which a sequence
   * goes on from.
   */
  field(instr: string, level: number | undefined, result?: string): string | undefined {
    const m = /^\s*(AUTONUM(?:LGL|OUT)?|SEQ)\b([\s\S]*)$/i.exec(instr)
    if (!m) return
    const name = m[1].toUpperCase()
    const rest = m[2]
    if (name === 'SEQ') return this.seq(rest, result)
    const k = level === undefined ? this.under : Math.max(0, Math.min(8, level))
    this.counts[k]++
    this.counts.fill(0, k + 1)
    if (level !== undefined) this.under = Math.min(8, k + 1)
    const sep = /\\s\s*"?([^\s"\\])/i.exec(rest)?.[1]
    const fmt = switchFormat(rest)
    if (name === 'AUTONUMOUT') {
      const [f, before, after] = OUTLINE[k]
      return before + formatNumber(this.counts[k], fmt ?? f) + after
    }
    if (name === 'AUTONUMLGL') {
      const all = this.counts.slice(0, k + 1).filter((n) => n > 0)
      return all.map((n) => formatNumber(n, fmt ?? 'decimal')).join(sep ?? '.') + (/\\e\b/i.test(rest) ? '' : (sep ?? '.'))
    }
    return formatNumber(this.counts[k], fmt ?? 'decimal') + (sep ?? '.')
  }

  private seq(rest: string, result?: string): string | undefined {
    const id = /^\s*"?([^\s"\\]+)/.exec(rest)?.[1]?.toLowerCase()
    if (!id) return
    let s = this.seqs.get(id)
    if (!s) {
      if (this.seqs.size >= 1000) return
      this.seqs.set(id, (s = { n: 0, seen: 0 }))
    }
    const level = Number(/\\s\s*"?(\d)/i.exec(rest)?.[1] ?? 0)
    if (level >= 1) {
      const seen = this.headings[level - 1]
      if (seen !== s.seen) s.n = 0
      s.seen = seen
    }
    const reset = /\\r\s*"?(\d{1,9})/i.exec(rest)?.[1]
    if (reset !== undefined) s.n = Number(reset)
    else if (!/\\c\b/i.test(rest)) s.n++
    const stored = /^\s*(\d{1,9})\s*$/.exec(result ?? '')?.[1]
    if (stored) s.n = Number(stored)
    const fmt = switchFormat(rest)
    return /\\h\b/i.test(rest) && !/\\\*/.test(rest) ? '' : formatNumber(s.n, fmt ?? 'decimal')
  }
}

// ---------------------------------------------------------------- comments

export interface CommentOut {
  author: string
  initials: string
  /** ISO 8601 */
  date?: string
  /** the comment this one answers, by its place in the list (an earlier one) */
  parent?: number
  /** its paragraphs */
  blocks: string
}

const W15 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'

export const COMMENTS_EX_REL = 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended'

/**
 * `word/comments.xml`, each comment's w:id its place in the list, and `word/commentsExtended.xml` when some answer
 * others: a reply names its parent by the paragraph id of that comment's last paragraph.
 */
export function commentsXml(ns: string, list: CommentOut[]): { comments: string; extended?: string } {
  const threaded = list.some((c) => c.parent !== undefined)
  const paraId = (k: number) => (0x10000001 + k).toString(16).toUpperCase()
  // (a reply to a reply answers the comment that began the thread, as Word writes it)
  const top: number[] = []
  list.forEach((c, k) => top.push(c.parent !== undefined && c.parent >= 0 && c.parent < k ? top[c.parent] : k))
  const blocks = (c: CommentOut, k: number) => {
    if (!threaded) return c.blocks
    let b = c.blocks
    if (!b.includes('<w:p>') && !b.includes('<w:p ')) b += '<w:p/>'
    // the last paragraph's start tag
    const at = Math.max(b.lastIndexOf('<w:p>'), b.lastIndexOf('<w:p/>'))
    return at < 0 ? b : `${b.slice(0, at)}<w:p w14:paraId="${paraId(k)}"${b.slice(at + 4)}`
  }
  const body = list
    .map((c, k) => `<w:comment w:id="${k}" w:author="${escAttr(c.author || 'Unknown')}"${c.date ? ` w:date="${c.date}"` : ''}${c.initials ? ` w:initials="${escAttr(c.initials)}"` : ''}>${blocks(c, k)}</w:comment>`)
    .join('')
  if (!threaded) return { comments: `${XML_HEAD}<w:comments ${ns}>${body}</w:comments>` }
  const mc = ns.includes('xmlns:mc=') ? '' : ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
  const root = ns.includes('mc:Ignorable="') ? ns.replace('mc:Ignorable="', 'mc:Ignorable="w14 ') : `${ns}${mc} mc:Ignorable="w14"`
  const ex = list.map((_, k) => `<w15:commentEx w15:paraId="${paraId(k)}"${top[k] !== k ? ` w15:paraIdParent="${paraId(top[k])}"` : ''} w15:done="0"/>`).join('')
  return {
    comments: `${XML_HEAD}<w:comments ${root} ${W15}>${body}</w:comments>`,
    extended: `${XML_HEAD}<w15:commentsEx ${W15} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">${ex}</w15:commentsEx>`,
  }
}
