/**
 * An HTML file saved after it was edited as a document. The document holds only what the reader understands, so the file
 * is never written from it: the source is changed where the document was edited, and nowhere else.
 *
 * The one reader (`readPage`) says which node of the source each run of the document was read from. A save reads the file
 * again, ties the paragraphs of the edited document to those of the file by their ids, and compares the characters of
 * what is left. A paragraph of the file is a list of "leaves": a character it shows, or something it does not show (a
 * comment, a form field, white space), each inside a chain of elements. Leaves kept in their order write the file's own
 * bytes; typed, deleted and reformatted characters change the leaves, and with them the source at that place only.
 * (A Markdown file has a save of its own: see markdown/save.ts.)
 */
import type { Block, Inline, Paragraph, RunSet, Table, TexMath } from './docx/types'
import { headingRun, onGrid, paragraphOrder, type ImportPara } from './convert'
import { backOf, element, GRID, isBlock, lookIn, numberIn, sourceChars, styleOf, VOID, type Ctx, type LElement, type LNode, type LText, type PastedPara } from './html'
import { NOWHERE, placeOf, type Place } from './htmlcss'
import { importParas, indentSteps } from './htmlimport'
import { missing, type KeptPara } from './htmlkept'
import { nestLists, olSays, type WantedItem } from './htmllists'
import { pageLook, readPage } from './plain'
import { cssFont } from './fonts'
import { texMathml } from './math/tex'
import { matchItems } from './textfile'
import { safeHref } from './url'

/** the text of a code block as it reads (tracked deletions and hidden text left out) */
export const codeText = (runs: Inline[]) => runs.map((r) => (r.t === 'text' && !r.s.vanish && r.tc?.k !== 'del' ? r.text : '')).join('')

// ---------------------------------------------------------------- what a paragraph says

/** the look of a character, as far as a web page says it and the reader reads it back */
interface Look {
  b: boolean
  i: boolean
  u: boolean
  s: boolean
  va: string
  href: string
  color: string
  hl: string
  sz: number
  font: string
}

interface Ch {
  /** a UTF-16 unit; U+FFFC for a formula or a picture */
  t: string
  look: Look
  math?: TexMath
  /** `id`: the picture of the file it is, when it is one (see `FilePicture`) */
  img?: { url: string; key: string; alt: string; w: number; h: number; id?: string; replaced?: boolean }
}

interface Unit {
  /** heading level, 0: none */
  h: number
  /** 0: no list, 1: bulleted, 2: numbered */
  list: number
  /** of an item, how deep it stands (0: the first level) */
  lv: number
  /** how its lines are aligned ('': as they come), and the half inches it stands in by */
  al: string
  ind: number
  /** whether its text runs right to left */
  rtl: boolean
  chars: Ch[]
}

/** a character XML cannot hold is not in the document */
const CONTROL = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\uFFFE\uFFFF]/
const withoutControls = (text: string) => (CONTROL.test(text) ? text.replace(new RegExp(CONTROL, 'g'), '') : text)

const color = (c: string | undefined) => (!c || c === 'auto' || c === 'none' ? '' : c.replace('#', '').toLowerCase())
const family = (css: string) => css.split(',')[0].replace(/["']/g, '').trim().toLowerCase()
const families = new Map<string, string>()
const familyOf = (name: string) => families.get(name) ?? families.set(name, family(cssFont(name)!)).get(name)!

/** the look of what the reader set on a run (`d`), in a paragraph of heading level `h` */
function lookSet(d: Ctx | NonNullable<ImportPara['runs'][number]['set']>, href: string | undefined, h: number): Look {
  const base = h ? headingRun(h) : undefined
  const to = safeHref(href) ? withoutControls(href!) : ''
  const font = 'fontName' in d && d.fontName ? d.fontName : (d as { font?: string }).font
  return {
    b: d.b ?? !!base?.b,
    i: d.i ?? !!base?.i,
    u: !to && !!d.u && d.u !== 'none',
    s: !!d.strike,
    va: d.va ?? '',
    href: to,
    color: to ? '' : color(d.color ?? base?.color),
    hl: color(('box' in d ? backOf(d) : d.hl) ?? undefined),
    sz: d.sz ?? base?.sz ?? 11,
    font: familyOf(font || 'Calibri'),
  }
}

/** of a formula or a picture, which a web page gives no look the save would write */
const NO_LOOK: Look = { b: false, i: false, u: false, s: false, va: '', href: '', color: '', hl: '', sz: 0, font: '' }

/** of a picture, which a web page gives no look but a link: its address, when a document may keep it */
const picLook = (href: string | undefined): Look => ({ ...NO_LOOK, href: safeHref(href) ? withoutControls(href!) : '' })

const lookKey = (l: Look) => `${+l.b}${+l.i}${+l.u}${+l.s}${l.va},${l.href},${l.color},${l.hl},${l.sz},${l.font}`
const PROPS = ['b', 'i', 'u', 's', 'va', 'href', 'color', 'hl', 'sz', 'font'] as const
const differ = (a: Look, b: Look) => PROPS.reduce((n, p) => n + +(a[p] !== b[p]), 0)

/** a character as the comparison of texts takes it */
/** what a picture says: its alternative text and its bytes */
const shownAs = (img: NonNullable<Ch['img']>) => `I${img.alt}\u0004${img.key}`

/**
 * What a character is matched by, to tell which of the file's it is: a picture of the file is itself whatever its
 * alternative text or its bytes are now
 */
const token = (c: Ch) => (c.math ? 'M' + c.math.delim + c.math.tex : c.img ? (c.img.id ? `P${c.img.id}` : shownAs(c.img)) : c.t)

/**
 * What a character says: two paragraphs that say the same are written the same. A picture of the file says which it is
 * too: a paragraph with another one like it is not the paragraph the file has, whose source would write that one again
 */
const content = (c: Ch) => (c.img?.id ? `${token(c)}\u0004${shownAs(c.img)}` : c.img ? shownAs(c.img) : token(c))

function bytesBase64(bytes: Uint8Array): string {
  let s = ''
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(s)
}

/** what tells one picture from another: the end of its bytes, and how many there are */
function pictureKey(url: string): string {
  const data = url.slice(url.indexOf(',') + 1).replace(/\s|=+$/g, '')
  return `${data.length}:${data.slice(-64)}`
}

/** a character and its look as part of a key: the look is written where it changes, so that a key stays short */
function keyed(): (c: Ch) => string {
  let look: Look | undefined
  let last = ''
  return (c) => {
    let change = ''
    if (c.look !== look) {
      const k = lookKey((look = c.look))
      if (k !== last) change = '\u0002' + (last = k)
    }
    return change + '\u0003' + content(c)
  }
}

const unitKey = (u: Unit) => `${u.h}${u.list}${u.lv}${u.al}${u.ind}${u.rtl ? 'r' : ''}\u0001${u.chars.map(keyed()).join('')}`

/** one object for each character and look: a large file has millions of characters */
const looks = new Map<string, { look: Look; chars: Map<string, Ch> }>()
function charOf(look: Look): (t: string) => Ch {
  const key = lookKey(look)
  let had = looks.get(key)
  if (!had) looks.set(key, (had = { look, chars: new Map() }))
  const { look: one, chars } = had
  return (t) => {
    let c = chars.get(t)
    if (!c) chars.set(t, (c = { t, look: one }))
    return c
  }
}

/** the side a text begins at is where it comes anyway: the left, or of one that runs right to left (`rtl`) the right */
const alignment = (a: string | undefined, rtl = false) => (a === 'center' || a === (rtl ? 'left' : 'right') ? a : a === 'justify' || a === 'distribute' ? 'justify' : '')

/** a paragraph of the file as the document it opens as has it; `page`: the look the page gives all its text, those of a drawing's words too */
function fileUnit(p: ImportPara, page: RunSet): Unit {
  const h = p.heading && p.heading <= 6 ? p.heading : 0
  const chars: Ch[] = []
  if (p.image) chars.push({ t: '\uFFFC', look: NO_LOOK, img: { url: '', key: '', alt: p.image.alt ?? '', w: 0, h: 0 } })
  for (const r of p.runs) {
    const look = lookSet({ ...page, ...r.set }, r.href ?? undefined, h)
    if (r.math) chars.push({ t: '\uFFFC', look: NO_LOOK, math: r.math })
    else if (r.away) chars.push({ t: '\uFFFC', look: picLook(r.away.linked ? r.href : undefined), img: { url: '', key: '', alt: r.away.alt ?? '', w: 0, h: 0 } })
    else if (r.picture) chars.push({ t: '\uFFFC', look: picLook(r.href), img: { url: '', key: pictureKey(bytesBase64(r.picture.data)), alt: r.picture.alt ?? '', w: 0, h: 0 } })
    else {
      const ch = charOf(look)
      for (const t of r.text) if (!CONTROL.test(t)) chars.push(ch(t))
    }
  }
  return { h, list: p.list === 'number' ? 2 : p.list ? 1 : 0, lv: (p.list && p.level) || 0, al: alignment(p.align, p.bidi), ind: p.indent ?? 0, rtl: !!p.bidi, chars }
}

interface DocPara {
  unit: Unit
  pid: number
  from?: number
  /** the number a numbered item has */
  num?: number
  /** a table made in the editor: written whole */
  table?: Table
  /** a table of the file: its element, and, when it stands elsewhere now, the source to write there */
  moves?: LElement
  source?: string
  p?: Paragraph
}

/** how deep an item of a list stands */
const levelOf = (p: Paragraph) => p.pd?.ilvl ?? p.ilvl ?? 0

/** a table as the comparison takes it: one thing among the paragraphs around it */
const tableUnit = (n: number): Unit => ({ h: 0, list: 0, lv: 0, al: '', ind: 0, rtl: false, chars: [{ t: '\uFFFC', look: NO_LOOK, img: { url: '', key: `table${n}`, alt: '', w: 0, h: 0 } }] })

/** the paragraphs of the edited document; `table` puts a table among them (without it: written whole). `ids`: see `owners` */
function docParas(blocks: Block[], images: Map<string, string>, table?: (b: Table, out: DocPara[]) => void, out: DocPara[] = [], ids?: Map<Inline, string>): DocPara[] {
  for (const b of blocks) {
    if (b.t === 'tbl') {
      if (table) table(b, out)
      else out.push({ unit: { h: 0, list: 0, lv: 0, al: '', ind: 0, rtl: false, chars: [] }, pid: 0, table: b })
    }
    if (b.t !== 'p') continue
    const h = b.ps.outline !== undefined && b.ps.outline < 6 ? b.ps.outline + 1 : 0
    const chars: Ch[] = []
    for (const r of b.runs as Inline[]) {
      if ((r.t !== 'text' && r.t !== 'ref' && r.t !== 'img') || r.tc?.k === 'del') continue
      if (r.t === 'img') {
        const url = images.get(r.target) ?? ''
        chars.push({ t: '\uFFFC', look: picLook(r.href), img: { url, key: keyOf(url), alt: r.alt ?? '', w: r.w, h: r.h, id: ids?.get(r), replaced: r.repl } })
        continue
      }
      if (r.s.vanish) continue
      const href = r.t === 'text' ? r.href : undefined
      const s = r.s
      // (a background that is none of the colors a document can highlight with is shading there)
      const look = lookSet({ b: !!s.b, i: !!s.i, u: s.u, strike: s.strike || s.dstrike, va: s.va, color: color(s.color), hl: s.hl ?? s.shd, sz: s.sz ?? 11, font: s.font ? family(s.font) : undefined }, href, h)
      if (r.t === 'ref' && r.math) chars.push({ t: '\uFFFC', look: NO_LOOK, math: r.math })
      else {
        const ch = charOf(look)
        for (const t of r.text) chars.push(ch(t))
      }
    }
    const last = out[out.length - 1]
    // (the parts of a paragraph on two pages share its id)
    if (last?.p && b.pid !== undefined && last.pid === b.pid) {
      for (const c of chars) last.unit.chars.push(c)
      continue
    }
    const list = h ? 0 : b.lst === 'number' ? 2 : b.lst === 'bullet' ? 1 : 0
    out.push({
      unit: { h, list, lv: list ? levelOf(b) : 0, al: alignment(b.ps.align, b.ps.bidi), ind: b.lst ? 0 : Math.round((b.ps.indL ?? 0) / 36), rtl: !!b.ps.bidi, chars },
      pid: b.pid ?? 0,
      from: b.from,
      num: b.marker?.num?.n,
      p: b,
    })
  }
  return out
}

// ---------------------------------------------------------------- the file

/** a picture of the file, as the document it opens as has it */
interface FilePicture {
  el: LElement
  key: string
  alt: string
  w: number
  h: number
}

/** `pictureKey` of a picture of the document: '' where its bytes are not compared (none, or a drawing) */
const keyOf = (url: string) => (!url || /^data:image\/svg/.test(url) ? '' : pictureKey(url))

type Picture = Extract<Inline, { t: 'img' }>

/** the pictures of `blocks`, in the order of the text */
function picturesOf(blocks: Block[], out: Picture[] = []): Picture[] {
  for (const b of blocks) {
    if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) picturesOf(c.blocks, out)
    else if (b.t === 'p') for (const r of b.runs as Inline[]) if (r.t === 'img') out.push(r)
  }
  return out
}

/**
 * The pictures of the file by what tells them in the document (`src`: the paragraph and the run they were opened as),
 * from `opened`, the document the source opens as; the file's characters are given the same ids. A paragraph whose
 * pictures are not as many there as here names none of them.
 */
function filePictures(boxes: Box[], from: Map<Inline, LNode>, opened: Block[]): Map<string, FilePicture> {
  const out = new Map<string, FilePicture>()
  const had = new Map<number, Picture[]>()
  for (const r of picturesOf(opened)) {
    if (!r.src) continue
    const list = had.get(r.src[0])
    if (list) list.push(r)
    else had.set(r.src[0], [r])
  }
  for (const f of boxes.flatMap((box) => box.paras)) {
    const list = had.get(f.pid)
    if (!list || f.table || f.atom) continue
    const els = f.p.runs.filter((r) => r.t === 'img').map((r) => from.get(r) as LElement)
    const chars = f.unit.chars.filter((c) => c.img)
    if (els.length !== list.length || chars.length !== list.length || els.some((el) => el?.tagName !== 'IMG')) continue
    list.forEach((r, k) => {
      const id = r.src!.join('.')
      // (as `keyOf` has it of the document's: the bytes of a drawing are not compared)
      const key = /^\s*data:image\/svg/i.test(els[k].getAttribute('src') ?? '') ? '' : chars[k].img!.key
      out.set(id, { el: els[k], key, alt: r.alt ?? '', w: r.w, h: r.h })
      chars[k].img!.id = id
    })
  }
  return out
}

/**
 * Which picture of the document is each picture of the file: the one in the paragraph it was opened in, else the first
 * that was it. A copy of it is a picture of its own, and so is one with other bytes that was not put in its place.
 */
function owners(blocks: Block[], pictures: Map<string, FilePicture>, images: Map<string, string>): Map<Inline, string> {
  const found = new Map<string, Picture>()
  const home = new Set<string>()
  const walk = (bs: Block[]) => {
    for (const b of bs) {
      if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) walk(c.blocks)
      else if (b.t === 'p') {
        for (const r of b.runs as Inline[]) {
          if (r.t !== 'img' || r.tc?.k === 'del' || !r.src) continue
          const id = r.src.join('.')
          const was = pictures.get(id)
          if (!was || home.has(id) || !(r.repl || keyOf(images.get(r.target) ?? '') === was.key)) continue
          if (b.pid === r.src[0]) home.add(id)
          else if (found.has(id)) continue
          found.set(id, r)
        }
      }
    }
  }
  walk(blocks)
  return new Map([...found].map(([id, r]) => [r, id]))
}

interface Leaf {
  /** what it shows: one character, or nothing */
  t: string
  /** its stretch of the source */
  s: number
  e: number
  /** what is written in its place */
  raw?: string
  /** the elements it is in, below the paragraph's own element */
  chain: LElement[]
  /** the tab between two cells of a row that is read as a line: the elements of what is in the one before it, and in the one behind it */
  tab?: { before?: LElement[]; after?: LElement[] }
  /** a character of a quotation mark (or none, where one end of the `<q>` shows none): the element that makes it, at its start (`open`) or its end, and how many of the mark are before it */
  mark?: { q: LElement; open: boolean; k: number }
}

interface FilePara {
  /** the id its paragraph has in the document the file opens as; of a table, one below 0 */
  pid: number
  /** a table: it stands among the paragraphs as one of them */
  table?: FileTable
  unit: Unit
  /** the element of the paragraph: the nearest one that is a block or holds blocks */
  el: LElement
  /** the `<li>` it is the text of */
  item?: LElement
  /** the element holds this paragraph and no other: it goes where the paragraph goes */
  own: boolean
  /** a drawing: the element is read whole */
  atom: boolean
  /** the stretch of the source that holds what the paragraph shows */
  cs: number
  ce: number
  /**
   * The elements below its own that the stretch begins in, and those it ends in, the outermost first: such a one holds a
   * block as well, and is not in the stretch whole (`<a><div>…</div>text</a> more`)
   */
  enter: LElement[]
  exit: LElement[]
  p: PastedPara
}

/** where paragraphs stand one after another: the page, or a cell of a table */
interface Box {
  el?: LElement
  paras: FilePara[]
}

interface FileCell {
  el: LElement
  colSpan: number
  rowSpan: number
  box: Box
}

interface FileTable {
  el: LElement
  pid: number
  rows: FileCell[][]
}

/** how many rows each cell of a table of the file has in the document: as far down as no other stands in its way */
function rowsHad(rows: FileCell[][]): Map<FileCell, number> {
  const had = new Map<FileCell, number>()
  let above: (FileCell | undefined)[] = []
  for (const row of onGrid(rows)) {
    const here: typeof above = []
    for (const { cell, col } of row) {
      const c = (here[col] = cell ?? above[col])
      if (c) had.set(c, (had.get(c) ?? 0) + 1)
    }
    above = here
  }
  return had
}

interface File {
  src: string
  root: LElement
  /** the paragraphs of the page itself, or (a view of one cell) of that cell */
  paras: FilePara[]
  /** the page first, then the cells of its tables */
  boxes: Box[]
  tables: FileTable[]
  /** ids of paragraphs that are of no paragraph of the source: what a table's layout needs */
  layout: Set<number>
  from: Map<Inline, LNode>
  body?: LElement
  eol: string
  upper: boolean
  /** see `filePictures` */
  pictures: Map<string, FilePicture>
  /** the `<q>` elements that make marks, and how many leaves those are (see `Writer.quoted`) */
  quotes: Map<LElement, number>
}

const startOf = (n: LNode) => (n.nodeType === 3 ? (n as LText).segs[0] : (n as LElement).from)
const endOf = (n: LNode) => (n.nodeType === 3 ? (n as LText).segs[(n as LText).segs.length - 1] : (n as LElement).to)

/** elements that are a paragraph themselves when they hold one and nothing else; in any other it is text in a box */
const OWNS = /^(?:P|H[1-6]|PRE|DIV|LI|DT|DD)$/
const CELL = /^T[DH]$/
/** the cells of a row */
const cellsOf = (row: LElement) => row.childNodes.filter((k): k is LElement => CELL.test((k as LElement).tagName))

function readFile(src: string, away = false): File {
  const from = new Map<Inline, LNode>()
  const { root, paras } = readPage(src, from, away)
  const imported = importParas(paras, { levels: true, away })
  const page = pageLook(root)
  const layout = new Set<number>()
  const pids = new Map<ImportPara, number>()
  paragraphOrder(imported).forEach((p, k) => (p ? pids.set(p, k + 1) : layout.add(k + 1)))
  // the elements that hold blocks
  const blocky = new Set<LElement>()
  let body: LElement | undefined
  const todo: LElement[] = [root]
  while (todo.length) {
    const el = todo.pop()!
    if (el.tagName === 'BODY') body ??= el
    if (isBlock(el)) for (let a = el.parent; a && !blocky.has(a); a = a.parent) blocky.add(a)
    for (const k of el.childNodes) if (k.nodeType === 1) todo.push(k as LElement)
  }
  const count = new Map<LElement, number>()
  const found: FilePara[] = []
  const tables: FileTable[] = []
  const boxes: Box[] = [{ paras: [] }]
  const read = (list: PastedPara[], units: ImportPara[], box: Box) => {
    list.forEach((p, i) => {
      if (p.table) {
        const el = p.el!
        const table: FileTable = { el, pid: -(tables.length + 1), rows: [] }
        const para: FilePara = { pid: table.pid, table, unit: tableUnit(tables.length), el, own: true, atom: true, cs: el.from, ce: el.to, enter: [], exit: [], p }
        tables.push(table)
        box.paras.push(para)
        p.table.forEach((row, r) =>
          table.rows.push(
            row.map((cell, c) => {
              const inner: Box = { el: cell.el!, paras: [] }
              boxes.push(inner)
              blocky.add(cell.el!)
              read(cell.paras, units[i].table!.rows[r][c].paras, inner)
              return { el: cell.el!, colSpan: cell.colSpan, rowSpan: cell.rowSpan, box: inner }
            }),
          ),
        )
        return
      }
      const nodes = p.runs.map((r) => from.get(r)!)
      let el = p.el ?? root
      if (nodes.length) {
        el = nodes[0].parent!
        // (a line of a table in a cell, which is read as lines: what is written for it goes into the cell it is in)
        while (el.parent && el !== box.el && !isBlock(el) && !blocky.has(el) && !(CELL.test(el.tagName) && tableOf(el))) el = el.parent
        // (its line may go on behind the element it began in, where that holds a block too: `<a><div>…</div>text</a> more`)
        const last = nodes[nodes.length - 1]
        while (el.parent && el !== box.el && !within(last.parent, el)) el = el.parent
      } else if (p.atom) el = p.el!
      // (the empty line of a row of one: the cell its `<br>` is in, or the block that ends it)
      else if (el.tagName === 'TR' && tableOf(el)) el = cellsOf(el).find((x) => (p.br ? within(p.br as LElement, x) : blocky.has(x))) ?? cellsOf(el)[0] ?? el
      // (a line made by a `<br>` alone, in an element that holds no block: the box around it)
      else if (p.br) while (el.parent && el !== box.el && el !== body && !isBlock(el) && !blocky.has(el)) el = el.parent
      const unit = fileUnit(units[i], page)
      let item: LElement | undefined
      if (unit.list) for (item = p.el ?? el; item && item.tagName !== 'LI'; item = item.parent);
      count.set(el, (count.get(el) ?? 0) + 1)
      const para: FilePara = { pid: pids.get(units[i])!, unit, el, item, own: false, atom: !!p.atom, cs: el.inner, ce: el.inner, enter: [], exit: [], p }
      found.push(para)
      box.paras.push(para)
    })
  }
  read(paras, imported, boxes[0])
  for (const f of found) {
    if (f.atom) {
      f.own = true
      f.cs = f.el.from
      f.ce = f.el.to
      continue
    }
    f.own = count.get(f.el) === 1 && !blocky.has(f.el) && OWNS.test(f.el.tagName)
    if (f.own) {
      f.ce = f.el.innerEnd
      // (an element the file does not close: the line breaks before what follows are not of it, unless they are of an
      // element in it that is not closed either)
      const last = f.el.childNodes[f.el.childNodes.length - 1]
      const text = last?.nodeType === 1 ? (last as LElement).to : f.cs
      while (f.el.to === f.el.innerEnd && f.ce > text && ' \t\r\n'.includes(src[f.ce - 1])) f.ce--
      continue
    }
    // (an element that holds a block as well holds more than this paragraph)
    const top = (n: LNode) => {
      while (n.parent && n.parent !== f.el && !blocky.has(n.parent)) n = n.parent
      return n
    }
    const around = (n: LNode) => {
      const out: LElement[] = []
      for (let a = n.parent; a && a !== f.el; a = a.parent) out.unshift(a)
      return out
    }
    if (f.p.runs.length) {
      const node = from.get(f.p.runs[0])!
      // (a line that begins with the tab of a cell: with the empty ones before that)
      const first = CELL.test((node as LElement).tagName) ? cellsOf(node.parent!)[0] : top(node)
      const last = top(from.get(f.p.runs[f.p.runs.length - 1])!)
      f.cs = startOf(first)
      f.ce = endOf(last)
      f.enter = around(first)
      f.exit = around(last)
    }
    // The `<br>` that ends the paragraph's last line is of it, where its element holds others too: what is typed, put
    // after it or removed stands where the line does. A line made by one alone is that `<br>`.
    if (f.p.br) {
      const n = top(f.p.br) as LElement
      if (!within(n.parent, f.el) || (n !== f.p.br && (isBlock(n) || blocky.has(n)))) continue
      if (!f.p.runs.length) {
        f.cs = n.from
        f.enter = around(n)
      }
      if (n.to > f.ce) {
        f.ce = n.to
        f.exit = around(n)
      }
    }
  }
  const eol = /\r\n/.test(src) ? '\r\n' : /\r/.test(src) && !/\n/.test(src) ? '\r' : '\n'
  return { src, root, paras: boxes[0].paras, boxes, tables, layout, from, body, eol, upper: /<(?:P|DIV|BODY|LI|BR)[\s/>]/.test(src) && !/<(?:p|div|body|li|br)[\s/>]/.test(src), pictures: new Map(), quotes: new Map() }
}

/** whether the element stands in a `<pre>`, or is one */
function inPre(el: LElement | undefined): boolean {
  for (; el; el = el.parent) if (el.tagName === 'PRE') return true
  return false
}

/** the leaves of a paragraph of the file */
function leavesOf(file: File, f: FilePara): Leaf[] {
  const { src, from, quotes } = file
  const out: Leaf[] = []
  if (f.atom) return out
  const runs = new Map<LNode, Inline>()
  /** the elements something shown is in */
  const shown = new Set<LNode>()
  for (const r of f.p.runs) {
    const n = from.get(r)!
    runs.set(n, r)
    for (let a = n.parent; a && a !== f.el && !shown.has(a); a = a.parent) shown.add(a)
  }
  // (the elements around the `<br>` that ends the paragraph are read into: what is typed on its line goes before the
  // `<br>`, inside them)
  for (let a = f.p.br?.parent; a && a !== f.el; a = a.parent) shown.add(a)
  const pre = inPre(f.el)
  /** the elements that are in the paragraph's stretch in part */
  const parts = new Set([...f.enter, ...f.exit])
  const zero = (s: number, e: number, chain: LElement[]) => {
    if (e > s) out.push({ t: '', s, e, chain })
  }
  const text = (n: LText, chain: LElement[]) => {
    const run = runs.get(n)
    const own: Leaf[] = []
    let last: Leaf | undefined
    let at = n.segs[0]
    for (let k = 0; k < n.segs.length; k += 2) {
      const from_ = Math.max(n.segs[k], f.cs)
      const to = Math.min(n.segs[k + 1], f.ce)
      if (to <= from_) continue
      // (a comment, or a tag that closes nothing, between two stretches of one text)
      if (own.length && from_ > at) own.push({ t: '', s: at, e: from_, chain })
      at = to
      let first = true
      for (const x of sourceChars(src, from_, to)) {
        const space = pre ? x.c === '\n' && last?.t === '\r' : x.s + 1 === x.e && ' \t\r\n\f'.includes(x.c) ? true : ' \t\r\n\f'.includes(x.c)
        if (pre && space) {
          // CRLF: one line break
          last!.t = '\n'
          last!.e = x.e
        } else if (!pre && space && last && last.t === ' ') {
          if (first) own.push({ t: '', s: x.s, e: x.e, chain })
          else last.e = x.e
        } else {
          own.push((last = { t: !pre && space ? ' ' : x.c, s: x.s, e: x.e, chain }))
          first = false
        }
      }
    }
    // what the reader trimmed off, or all of a text it skipped, shows nothing
    const all = own.map((l) => (l.t === '\r' ? '\n' : l.t)).join('')
    const said = run && run.t === 'text' ? run.text : ''
    let skip = said ? all.indexOf(said) : all.length
    let keep = said.length
    let high: Leaf | undefined
    for (const l of own) {
      if (l.t === '\r') l.t = '\n'
      const units = l.t.length
      if (units && (skip > 0 || keep <= 0 || CONTROL.test(l.t))) {
        skip -= units
        l.t = ''
      } else keep -= units
      // (a character of two units is one leaf, as it is one character of the paragraph)
      if (high && l.t >= '\udc00' && l.t <= '\udfff') {
        high.t += l.t
        high.e = Math.max(high.e, l.e)
        high = undefined
        continue
      }
      high = l.t >= '\ud800' && l.t <= '\udbff' ? l : undefined
      out.push(l)
    }
    return at
  }
  /** the characters of the mark a `<q>` makes at one of its ends */
  const marks = (q: LElement, end: 'open' | 'close'): string[] => {
    const run = q.tagName === 'Q' && runs.get((q.childNodes as LText[]).find((k) => k.mark === end)!)
    return run && run.t === 'text' ? [...run.text] : []
  }
  /** they stand for its tag there, the first of them for all of it */
  const tag = (q: LElement, end: 'open' | 'close', chain: LElement[]) => {
    const open = end === 'open'
    const said = marks(q, end)
    ;(said.length ? said : ['']).forEach((t, k) => {
      const at = open ? q.inner : q.to
      out.push({ t, s: k ? at : open ? q.from : q.innerEnd, e: at, chain, mark: { q, open, k } })
    })
  }
  /** whether a cell holds blocks, which are paragraphs of their own */
  const blocks = (el: LElement): boolean => el.childNodes.some((k) => k.nodeType === 1 && (isBlock(k as LElement) || blocks(k as LElement)))
  const walk = (el: LElement, chain: LElement[], start: number, end: number) => {
    let pos = start
    /** of a row: the cell before, the elements of what is in it (none, where that is no part of the line), and where its leaves end */
    let last: { cell: LElement; chain?: LElement[]; end: number } | undefined
    const cell = (child: LElement, inner: LElement[] | undefined, read: () => void) => {
      if (runs.has(child)) {
        // (it stands for what the source has between the two)
        const s = last ? last.cell.to : child.from
        if (last) out.length = last.end
        out.push({ t: '\t', s, e: child.from, chain, tab: { before: last?.chain, after: inner } })
      }
      const n = out.length
      read()
      // (an empty one is there too)
      if (inner && out.length === n) out.push({ t: '', s: child.inner, e: child.inner, chain: inner })
      // (a cell in no row may have text behind it)
      if (el.tagName === 'TR') last = { cell: child, chain: inner, end: out.length }
    }
    for (const k of el.childNodes) {
      if ((k as LText).mark) continue
      const ofRow = k.nodeType === 1 && CELL.test((k as LElement).tagName)
      if (parts.has(k as LElement)) {
        const child = k as LElement
        zero(pos, child.from, chain)
        const inner = [...chain, child]
        const read = () => walk(child, inner, Math.max(start, child.inner), Math.min(end, child.innerEnd))
        if (ofRow) cell(child, inner, read)
        else read()
        pos = Math.min(end, child.to)
        continue
      }
      // (a text may go on past the paragraph: white space the file leaves to what follows)
      const s = k.nodeType === 3 ? Math.max(startOf(k), start) : startOf(k)
      const e = k.nodeType === 3 ? Math.min(endOf(k), end) : endOf(k)
      if (s < start || e > end || (k.nodeType === 3 && s >= e)) continue
      zero(pos, s, chain)
      pos = e
      if (k.nodeType === 3) {
        const n = out.length
        // (a comment at the paragraph's end, with only white space of the text after it)
        pos = text(k as LText, chain)
        // (white space between cells shows nothing, whatever stands before it: it stays as it is)
        if (GRID.test(el.tagName)) for (const l of out.slice(n)) l.raw = src.slice(l.s, l.e)
        continue
      }
      const child = k as LElement
      const run = runs.get(child)
      if (ofRow) {
        const inner = shown.has(child) || !blocks(child) ? [...chain, child] : undefined
        cell(child, inner, () => (inner ? walk(child, inner, child.inner, child.innerEnd) : zero(child.from, child.to, chain)))
        continue
      }
      if (run) out.push({ t: run.t === 'ref' || run.t === 'img' ? '\uFFFC' : '\n', s: child.from, e: child.to, chain })
      else if (!shown.has(child)) zero(child.from, child.to, chain)
      else {
        const inner = [...chain, child]
        const [open, close] = [marks(child, 'open').length, marks(child, 'close').length]
        if (open || close) {
          quotes.set(child, (open || 1) + (close || 1))
          tag(child, 'open', inner)
        }
        walk(child, inner, child.inner, child.innerEnd)
        if (open || close) tag(child, 'close', inner)
      }
    }
    zero(pos, end, chain)
  }
  walk(f.el, [], f.cs, f.ce)
  return out
}

// ---------------------------------------------------------------- writing

const FORMATS = new Set(['B', 'STRONG', 'I', 'EM', 'U', 'INS', 'S', 'STRIKE', 'DEL', 'SUP', 'SUB', 'CODE', 'KBD', 'MARK', 'SPAN', 'FONT', 'A'])
const ATTR_NAME = /([^\s"'<>/=]+)(?:\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+))?/g
/** an attribute with the white space before it, which goes with it */
const SPACED_ATTR = new RegExp(`(\\s*)${ATTR_NAME.source}`, 'g')

const escText = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\u00a0/g, '&nbsp;')
const escAttr = (s: string) => escText(s).replace(/"/g, '&quot;')

class Writer {
  constructor(readonly file: File) {}

  /** the start tag of an element of the file (a row has none where its cells are in none), or of one made here */
  tag(el: LElement): string {
    return el.from < 0 ? this.made.get(el)! : this.file.src.slice(el.from, el.inner) || `<${this.name(el.tagName.toLowerCase())}>`
  }
  /** elements made here, and their start tags */
  private made = new Map<LElement, string>()
  private cache = new Map<string, LElement>()

  name(tag: string): string {
    return this.file.upper ? tag.toUpperCase() : tag
  }

  /** an element that is not in the file; equal ones are one, so what is side by side shares it */
  make(tag: string, attrs = ''): LElement {
    const text = `<${this.name(tag)}${attrs}>`
    let el = this.cache.get(text)
    if (!el) {
      el = element(tag.toUpperCase(), attrs)
      this.made.set(el, text)
      this.cache.set(text, el)
    }
    return el
  }

  /** a start tag without the attributes named, and what says it is the one of its kind */
  without(el: LElement, ...drop: string[]): string {
    const names = new Set(['id', 'name', ...drop])
    const tag = this.tag(el)
    const head = /^<[^\s/>]+/.exec(tag)![0]
    return head + tag.slice(head.length).replace(ATTR_NAME, (m, n: string) => (names.has(n.toLowerCase()) ? '' : m)).replace(/\s+(?=\/?>$)/, '')
  }

  /**
   * The start tag `tag`, standing its paragraph where `u` does: as it is, when it does already. `el`: what it begins,
   * or is like; `outer`: where what is around it stands its text.
   */
  placed(el: LElement, tag: string, u: Unit, outer = placeAround(el)): string {
    const own = element(el.tagName, tag.slice(el.tagName.length + 1, -1))
    const has = placeOf(own, outer)
    if (!!has.rtl === u.rtl && stands(has, u)) return tag
    const head = /^<[^\s/>]+/.exec(tag)![0]
    const cut = (attrs: string, name: string) => attrs.replace(SPACED_ATTR, (m, _space: string, n: string) => (n.toLowerCase() === name ? '' : m)).replace(/\s+$/, '')
    // (the style is written behind the others)
    let attrs = cut(tag.slice(head.length, -1), 'style')
    let css = (own.getAttribute('style') ?? '').split(';').map((d) => d.trim()).filter(Boolean)
    const all = () => attrs + (css.length ? ` style="${escAttr(css.join(';'))}"` : '')
    const at = () => placeOf(element(el.tagName, all()), outer)
    if (!!has.rtl !== u.rtl) {
      attrs = cut(attrs, 'dir')
      css = css.filter((d) => !/^direction\s*:/i.test(d))
      if (!!at().rtl !== u.rtl) attrs += dirSaid(u.rtl)
    }
    if (!stands(at(), u)) {
      /** where its lines begin */
      const side = u.rtl ? 'right' : 'left'
      const says = new RegExp(`^(?:text-align|(?:margin|padding)-${side})\\s*:`, 'i')
      attrs = cut(attrs, 'align')
      css = css.filter((d) => !says.test(d))
      const bare = at()
      if (alignment(bare.align, u.rtl) !== u.al) css.push(`text-align:${u.al || side}`)
      if (!u.list && indentSteps(bare) !== u.ind) css.push(`margin-${side}:${Math.max(0, u.ind * 36 - bare.indent)}pt`)
    }
    return head + all() + '>'
  }

  /** only a look, and nothing that could be pointed at: it goes when it has nothing left */
  pure(el: LElement): boolean {
    if (!FORMATS.has(el.tagName)) return false
    const tag = this.tag(el)
    const attrs = [...tag.slice(el.tagName.length + 1, -1).matchAll(ATTR_NAME)].map((m) => m[1].toLowerCase())
    return attrs.every((a) => (el.tagName === 'A' ? a === 'href' : a === 'style' || a === 'color' || a === 'face'))
  }

  /** what ends the elements a stretch begins in, and begins those it ends in again: between the two, it stands in none */
  apart(f: { enter: LElement[]; exit: LElement[] }): [string, string] {
    return [this.write([], -1, { enter: f.enter, exit: [] }), f.exit.map((el) => this.without(el)).join('')]
  }

  /**
   * The leaves as source: each element opened where its first leaf is and closed after its last. `part`: the elements
   * that are open before the first, and those that are to be after the last.
   */
  write(leaves: Leaf[], after: number, part?: { enter: LElement[]; exit: LElement[] }): string {
    const { src, quotes } = this.file
    if (quotes.size) leaves = this.quoted(leaves)
    const open: LElement[] = [...(part?.enter ?? [])]
    const used = new Set<LElement>(open)
    let out = ''
    /** whether the file ends the element without a tag here, as it did: `same` elements stay open, `then` begins */
    const implied = (el: LElement, next: number, same: number, then: LElement | undefined) => {
      if (next < 0) return false
      if (next === el.innerEnd || then?.from === el.innerEnd) return true
      // (with the element around it, whose end tag, or end, the file has)
      const up = el.parent
      if (!up || up.to === up.innerEnd || up.innerEnd !== el.innerEnd) return false
      const k = open.indexOf(up)
      return k < 0 || k >= same
    }
    const close = (next: number, same: number, then?: LElement) => {
      const el = open.pop()!
      if (el.from < 0) out += `</${this.name(el.tagName.toLowerCase())}>`
      else if (el.to > el.innerEnd) out += src.slice(el.innerEnd, el.to)
      // (an end tag the file leaves out is written when something else follows than did)
      else if (!implied(el, next, same, then)) out += `</${this.name(el.tagName.toLowerCase())}>`
    }
    /** ends and begins elements until those open are `chain` */
    const go = (chain: LElement[], next: number) => {
      let same = 0
      while (same < open.length && open[same] === chain[same]) same++
      while (open.length > same) close(next, same, chain[same])
      for (const el of chain.slice(same)) {
        out += used.has(el) ? this.without(el) : this.tag(el)
        used.add(el)
        open.push(el)
      }
    }
    for (const leaf of leaves) {
      go(leaf.chain, leaf.s)
      out += leaf.raw ?? src.slice(leaf.s, leaf.e)
    }
    go(part?.exit ?? [], after)
    return out
  }

  /**
   * The leaves with the tags of each `<q>` where its marks stand: those are its tags, and it is around nothing itself. So
   * it is as long as both marks are there, in the same elements; else what is left of them are characters like others,
   * and the element goes, or, when its tag says something, says that it makes none.
   */
  private quoted(leaves: Leaf[]): Leaf[] {
    const { quotes } = this.file
    const chains = leaves.map((l) => l.chain.filter((el) => !quotes.has(el)))
    const starts = (chain: LElement[], outer: LElement[]) => outer.every((el, k) => el === chain[k])
    const count = new Map<LElement, number>()
    for (const { mark } of leaves) if (mark) count.set(mark.q, (count.get(mark.q) ?? 0) + 1)
    const whole = new Set<LElement>()
    const torn = new Set<LElement>()
    const open: [LElement, LElement[]][] = []
    leaves.forEach(({ mark }, n) => {
      while (open.length && !starts(chains[n], open[open.length - 1][1])) open.pop()
      if (!mark || count.get(mark.q) !== quotes.get(mark.q)) return
      const { q, k } = mark
      // (a mark of more characters: all in one place, and of one look)
      if (k && (leaves[n - 1].mark?.q !== q || chains[n].length !== chains[n - 1].length || !starts(chains[n], chains[n - 1]))) torn.add(q)
      if (k) return
      if (mark.open) open.push([q, chains[n]])
      else if (open[open.length - 1]?.[0] === q && open.pop()![1].length === chains[n].length) whole.add(q)
    })
    const gone = (el: LElement) => quotes.has(el) && !(whole.has(el) && !torn.has(el))
    const out = leaves.map((l, n): Leaf => {
      // (in one that says it makes none, no other does)
      const at = l.chain.findIndex(gone)
      const chain = at < 0 ? chains[n] : l.chain.flatMap((el, k) => (!quotes.has(el) ? [el] : k < at ? [] : this.markless(el)))
      return l.mark && (at >= 0 || gone(l.mark.q)) ? { t: l.t, s: -1, e: -1, raw: escText(l.t), chain } : { ...l, chain }
    })
    // (one the file does not end: it is ended where something else of what is around it follows)
    out.forEach((l, n) => {
      if (!l.mark || l.mark.open || l.mark.k || l.e > l.s) return
      let next = n + 1
      while (out[next]?.mark?.q === l.mark.q) next++
      if (next < out.length && starts(out[next].chain, l.chain)) l.raw = `</${this.name('q')}>`
    })
    return out
  }

  /** the `<q>` without marks; none where its tag says nothing else */
  private markless(q: LElement): LElement[] {
    const tag = this.tag(q).replace(/(?:(?<=["'\s])\/)?>$/, '').slice(2)
    if (!/\S/.test(tag)) return []
    // (a style sheet that puts marks of its own around every `<q>` does so whatever one says itself)
    if (q.childNodes.some((k) => (k as LText).fixed)) return [this.make('span', tag)]
    const attrs = tag.replace(SPACED_ATTR, (m, _space: string, n: string) => (n.toLowerCase() === 'style' ? '' : m)).replace(/\s+$/, '')
    const css = (q.getAttribute('style') ?? '').split(';').map((d) => d.trim()).filter((d) => d && !/^quotes\s*:/i.test(d))
    return [this.make('q', `${attrs} style="${escAttr([...css, 'quotes:none'].join(';'))}"`)]
  }

  /** how text in these elements looks */
  look(base: Ctx, chain: LElement[], h: number): Look {
    let c = base
    for (const el of chain) c = styleOf(el, c)
    return lookSet(c, c.href, h)
  }

  /** elements that give text the look `want`: the first of `near` that does, else the closest one changed */
  chain(base: Ctx, near: LElement[][], want: Look, h: number): LElement[] {
    let best: LElement[] = []
    let least = Infinity
    for (const c of [...near, ...(near[0]?.map((_, k) => near[0].slice(0, -k - 1)) ?? [])]) {
      const n = differ(this.look(base, c, h), want)
      if (!n) return c
      if (n < least) [best, least] = [c, n]
    }
    let chain = best
    // another address for a link of the file: that link, with it
    chain = chain.map((el) => {
      if (el.tagName !== 'A' || !want.href || el.getAttribute('href') === null || withoutControls(safeHref(el.getAttribute('href')!.trim()) ?? '') === want.href) return el
      // (the tag's attributes are walked: one may hold what looks like another)
      const attrs = this.without(el).slice(2, -1).replace(ATTR_NAME, (m, n: string) => (n.toLowerCase() === 'href' ? `${n}="${escAttr(want.href)}"` : m))
      return this.make('a', attrs)
    })
    // an element that gives a look the text is not to have is left
    for (let k = chain.length - 1; k >= 0; k--) {
      const el = chain[k]
      // (nothing in a `<mark>` can take its background away)
      if (el.tagName === 'MARK' && !want.hl && this.look(base, chain, h).hl) {
        const without = chain.filter((x) => x !== el)
        if (!this.look(base, without, h).hl) chain = without
        continue
      }
      if (!(this.pure(el) || (el.tagName === 'A' && !want.href))) continue
      const without = chain.filter((x) => x !== el)
      if (differ(this.look(base, without, h), want) < differ(this.look(base, chain, h), want)) chain = without
    }
    const add = (el: LElement) => (chain = [...chain, el])
    let has = this.look(base, chain, h)
    if (want.href && has.href !== want.href) add(this.make('a', ` href="${escAttr(want.href)}"`))
    if (want.b && !has.b) add(this.make('strong'))
    if (want.i && !has.i) add(this.make('em'))
    has = this.look(base, chain, h)
    if (want.u && !has.u) add(this.make('u'))
    if (want.s && !has.s) add(this.make('s'))
    if (want.va && has.va !== want.va) add(this.make(want.va === 'sup' ? 'sup' : 'sub'))
    has = this.look(base, chain, h)
    const css: string[] = []
    const hex = /^[0-9a-f]{6}$/
    if (has.b && !want.b) css.push('font-weight:normal')
    if (has.i && !want.i) css.push('font-style:normal')
    if ((has.u && !want.u) || (has.s && !want.s)) css.push('text-decoration:none')
    if (has.color !== want.color && !want.href) css.push(`color:${hex.test(want.color) ? '#' + want.color : '#000000'}`)
    if (has.hl !== want.hl && hex.test(want.hl)) css.push(`background-color:#${want.hl}`)
    if (has.sz !== want.sz) css.push(`font-size:${want.sz}pt`)
    if (has.font !== want.font && /^[\w -]+$/.test(want.font)) css.push(`font-family:${want.font.replace(/\b\w/g, (x) => x.toUpperCase())}`)
    if (css.length) add(this.make('span', ` style="${css.join(';')}"`))
    return chain
  }

  /** the elements around a picture that give it the link `href` (`''`: none): its links are taken out, its link's address
   * is changed or one is made; what else is around it stays, a web page gives a picture no other look */
  linkChain(chain: LElement[], href: string): LElement[] {
    // (an `<a name>` without an address is a place, not a link)
    const links = chain.filter((el) => el.tagName === 'A' && el.getAttribute('href') !== null)
    if (!href) return links.length ? chain.filter((el) => !links.includes(el)) : chain
    if (links.some((el) => withoutControls(safeHref(el.getAttribute('href')!.trim()) ?? '') === href)) return chain
    if (!links.length) return [...chain, this.make('a', ` href="${escAttr(href)}"`)]
    return chain.map((el) => {
      if (!links.includes(el)) return el
      const attrs = this.without(el).slice(2, -1).replace(ATTR_NAME, (m, n: string) => (n.toLowerCase() === 'href' ? `${n}="${escAttr(href)}"` : m))
      return this.make('a', attrs)
    })
  }

  /** the tag of a picture of the file with what was changed in it: the rest of it stays as it was written */
  private retag(was: FilePicture, now: NonNullable<Ch['img']>): string {
    const set = new Map<string, string | null>()
    if (now.alt !== was.alt) set.set('alt', now.alt)
    const other = !!now.url && (!!now.replaced || now.key !== was.key)
    // (the other files a browser may show in its place are of the old picture)
    if (other) set.set('src', now.url).set('srcset', null).set('sizes', null)
    const px = (pt: number) => Math.round((pt * 96) / 72)
    // (another picture without a size is shown at its own)
    if (other || px(now.w) !== px(was.w) || px(now.h) !== px(was.h)) {
      set.set('width', String(px(now.w))).set('height', String(px(now.h)))
      // (which a style would overrule)
      const style = was.el.getAttribute('style')
      const rest = style?.split(';').filter((d) => d.trim() && !/^\s*(?:width|height)\s*:/i.test(d))
      if (style !== null && style !== undefined && rest!.length < style.split(';').filter((d) => d.trim()).length) set.set('style', rest!.join(';').trim() || null)
    }
    const tag = this.tag(was.el)
    // (a "/" right after a value without quotes is the value's, not the tag's end)
    const end = /(?:\s+\/?|(?<=["'])\/)?>$/.exec(tag)![0]
    const written = new Set<string>()
    const attrs = tag.slice(was.el.tagName.length + 1, -end.length).replace(SPACED_ATTR, (m, space: string, n: string) => {
      const name = n.toLowerCase()
      const value = set.get(name)
      if (value === undefined) return m
      // (of an attribute written twice the first counts: the others go)
      const first = !written.has(name)
      written.add(name)
      return first && value !== null ? `${space}${n}="${escAttr(value)}"` : ''
    })
    let added = ''
    for (const [name, value] of set) if (value !== null && !written.has(name)) added += ` ${name}="${escAttr(value)}"`
    return tag.slice(0, was.el.tagName.length + 1) + attrs + added + end
  }

  /** a character typed or pasted, or a picture changed, as source */
  char(c: Ch, pre: boolean): string {
    if (c.math) return texMathml(c.math.tex, c.math.delim === '$$')
    const was = c.img?.id ? this.file.pictures.get(c.img.id) : undefined
    if (was) return this.retag(was, c.img!)
    if (c.img) return c.img.url ? `<${this.name('img')} src="${escAttr(c.img.url)}" alt="${escAttr(c.img.alt)}" width="${Math.round((c.img.w * 96) / 72)}" height="${Math.round((c.img.h * 96) / 72)}">` : ''
    if (c.t === '\n') return pre ? this.file.eol : `<${this.name('br')}>`
    if (c.t === '\t' && !pre) return '&#9;'
    return escText(c.t)
  }
}

// ---------------------------------------------------------------- merge

/** the first of `n` in order that is, `n` when none is */
function atLeast(n: number, is: (k: number) => boolean): number {
  let lo = 0
  while (lo < n) {
    const mid = (lo + n) >> 1
    if (is(mid)) n = mid
    else lo = mid + 1
  }
  return lo
}

/** of pairs (position, value) in order of position, those of the longest run whose values grow */
function rising(values: number[]): boolean[] {
  const tail: number[] = []
  const prev = new Int32Array(values.length)
  values.forEach((v, i) => {
    let lo = 0
    let hi = tail.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (values[tail[mid]] < v) lo = mid + 1
      else hi = mid
    }
    prev[i] = lo ? tail[lo - 1] : -1
    tail[lo] = i
  })
  const out = values.map(() => false)
  for (let i = tail.length ? tail[tail.length - 1] : -1; i >= 0; i = prev[i]) out[i] = true
  return out
}

/** where a character of the document is from: the paragraph of the file and the character there */
interface Origin {
  i: number
  k: number
}

interface Plan {
  /** for each paragraph of the document, the one of the file it is edited in place of; -1: written anew */
  home: Int32Array
  /** of each paragraph of the document that was compared, where its characters are from */
  origin: Map<number, (Origin | undefined)[]>
  /** of each paragraph of the file that was compared, the paragraph of the document each of its characters is in */
  to: Map<number, Map<number, number>>
  /** for each paragraph of the file, the one of the document it is the place of (-1: none) */
  of: Int32Array
  /** the paragraphs that are as the file has them, where the file has them */
  kept: Uint8Array
  /** paragraphs of the file found elsewhere in the document, unchanged: by the paragraph of the document */
  moved: Map<number, number>
}

/**
 * A text put in, or taken out, may as well be the one that begins a few characters before (of `“a” “b”` and `“b”`, `“a” `
 * and `a” “`): the pairs `m` of `b` with `a` are moved to where it leaves the quotations whole. `depth`: of each place in
 * `a`, in how many it is.
 */
function keepQuotations(a: string[], b: string[], m: Int32Array, depth: Int32Array): void {
  const whole = (s: number, e: number) => {
    for (let x = s; x < e; x++) if (depth[x] < depth[s]) return false
    return depth[s] === depth[e]
  }
  const most = 200
  for (let y = 0, from = 0; y < b.length; y++) {
    if (m[y] < 0) continue
    /** what is between the last pair and this one: `b[from, y)`, and `a[x, m[y])` */
    const x = from && m[from - 1] + 1
    const [put, taken] = [y - from, m[y] - x]
    if (from && put && !taken && depth[x]) {
      for (let n = 1; n < most && m[from - n] === x - n && b[from - n] === b[y - n] && b[y - n] !== '\u0000'; n++) {
        if (depth[x - n] >= depth[x]) continue
        m.fill(-1, from - n, from)
        for (let t = 1; t <= n; t++) m[y - t] = x - t
        break
      }
    } else if (from && !put && taken && !whole(x, m[y])) {
      for (let n = 1; n < most && m[y - n] === x - n && a[x - n] === a[m[y] - n] && a[x - n] !== '\u0000'; n++) {
        if (!whole(x - n, m[y] - n)) continue
        for (let t = 1; t <= n; t++) m[y - t] = m[y] - t
        break
      }
    }
    from = y + 1
  }
}

function plan(file: File, doc: DocPara[]): Plan {
  const paras = file.paras
  const keys = paras.map((f) => unitKey(f.unit))
  const docKeys = doc.map((d) => (d.table ? '' : unitKey(d.unit)))
  const home = new Int32Array(doc.length).fill(-1)
  const taken = new Uint8Array(paras.length)
  /** for each paragraph of the document, one of the file that it equals */
  const same = new Int32Array(doc.length).fill(-1)
  const places = new Map(paras.map((f, i) => [f.pid, i]))
  const placeOfPid = (pid: number) => places.get(pid) ?? -1
  doc.forEach((d, j) => {
    const i = placeOfPid(d.pid)
    if (i >= 0 && !taken[i] && keys[i] === docKeys[j]) taken[(same[j] = i)] = 1
  })
  const free = new Map<string, number[]>()
  for (let i = paras.length - 1; i >= 0; i--) {
    if (taken[i] || !paras[i].unit.chars.length) continue
    const list = free.get(keys[i])
    if (list) list.push(i)
    else free.set(keys[i], [i])
  }
  doc.forEach((_, j) => {
    if (same[j] >= 0) return
    const i = free.get(docKeys[j])?.pop()
    if (i !== undefined) taken[(same[j] = i)] = 1
  })
  const at = [...same.keys()].filter((j) => same[j] >= 0)
  const order = rising(at.map((j) => same[j]))
  const moved = new Map<number, number>()
  const gone = new Uint8Array(paras.length)
  at.forEach((j, k) => {
    if (order[k]) home[j] = same[j]
    else {
      moved.set(j, same[j])
      gone[same[j]] = 1
    }
  })

  const origin = new Map<number, (Origin | undefined)[]>()
  const to = new Map<number, Map<number, number>>()
  const kept = new Uint8Array(doc.length)
  for (const [j, i] of moved) {
    origin.set(j, doc[j].unit.chars.map((_, k) => ({ i, k })))
    to.set(i, new Map(doc[j].unit.chars.map((_, k) => [k, j])))
  }
  /** between two paragraphs that stay as they are: the characters of one side and the other compared */
  const region = (i0: number, i1: number, j0: number, j1: number) => {
    const files: number[] = []
    for (let i = i0; i < i1; i++) if (!gone[i]) files.push(i)
    const docs: number[] = []
    for (let j = j0; j < j1; j++) if (!moved.has(j) && !doc[j].table) docs.push(j)
    if (!files.length && !docs.length) return
    const a: string[] = []
    const aAt: number[] = []
    for (const i of files) {
      for (const c of paras[i].unit.chars) a.push(token(c)), aAt.push(i)
      a.push('\u0000'), aAt.push(-1)
    }
    const b: string[] = []
    const bAt: number[] = []
    for (const j of docs) {
      for (const c of doc[j].unit.chars) b.push(token(c)), bAt.push(j)
      b.push('\u0000'), bAt.push(-1)
    }
    const m = matchItems(a, b)
    // (a letter or two the same amid what differs is chance, and would keep the elements it stood in)
    for (let y = 0; y < b.length; ) {
      let z = y + 1
      while (z < b.length && m[y] >= 0 && m[z] === m[z - 1] + 1) z++
      if (m[y] >= 0 && z - y < 3 && y > 0 && z < b.length && m[y - 1] < 0 && m[z] < 0 && b.slice(y, z).every((t) => t !== '\u0000')) m.fill(-1, y, z)
      y = z
    }
    const quoted = new Set(files.filter((i) => paras[i].p.runs.some((r) => (file.from.get(r) as LText | undefined)?.mark)))
    if (quoted.size) {
      const depth = new Int32Array(a.length + 1)
      let x = 0
      for (const i of files) {
        let n = 0
        if (!quoted.has(i)) x += paras[i].unit.chars.length
        else for (const l of leavesOf(file, paras[i])) {
          if (l.mark?.k === 0) n += l.mark.open ? 1 : -1
          if (l.t) depth[++x] = n
        }
        x++
      }
      keepQuotations(a, b, m, depth)
    }
    const starts = new Map<number, number>()
    aAt.forEach((i, x) => i >= 0 && !starts.has(i) && starts.set(i, x))
    let y0 = 0
    for (const j of docs) {
      const mine: (Origin | undefined)[] = new Array(doc[j].unit.chars.length)
      origin.set(j, mine)
      for (let k = 0; k < doc[j].unit.chars.length; k++) {
        const x = m[y0 + k]
        if (x < 0 || aAt[x] < 0) continue
        const i = aAt[x]
        let list = to.get(i)
        if (!list) to.set(i, (list = new Map()))
        list.set(x - starts.get(i)!, j)
        mine[k] = { i, k: x - starts.get(i)! }
      }
      y0 += doc[j].unit.chars.length + 1
    }
    // a paragraph of the file goes to the one of the document that has most of it
    const counts = new Map<number, Map<number, number>>()
    for (const i of files) {
      const list = to.get(i)
      if (!list) continue
      const n = new Map<number, number>()
      for (const j of list.values()) n.set(j, (n.get(j) ?? 0) + 1)
      counts.set(i, n)
    }
    const best = new Map<number, [number, number]>()
    for (const [i, n] of counts) {
      let owner = -1
      let most = 0
      for (const [j, c] of n) if (c > most) [owner, most] = [j, c]
      // (split in two: the one that has its id keeps the element, however little of the text)
      for (const [j, c] of n) if (doc[j].pid === paras[i].pid) [owner, most] = [j, c]
      const had = best.get(owner)
      if (!had || doc[owner].pid === paras[i].pid || (doc[owner].pid !== paras[had[0]].pid && most > had[1])) best.set(owner, [i, most])
    }
    const claimed = new Set([...best.values()].map(([i]) => i))
    const homes = new Map([...best].map(([j, [i]]) => [j, i]))
    // and one of which nothing is left, or nothing was, to the one that has its id
    const inRegion = new Set(files)
    for (const j of docs) {
      const i = placeOfPid(doc[j].pid)
      if (homes.has(j) || !inRegion.has(i) || claimed.has(i)) continue
      homes.set(j, i)
      claimed.add(i)
    }
    const sorted = docs.filter((j) => homes.has(j))
    const inOrder = rising(sorted.map((j) => homes.get(j)!))
    sorted.forEach((j, k) => inOrder[k] && (home[j] = homes.get(j)!))
  }
  let i0 = 0
  let j0 = 0
  for (let j = 0; j <= doc.length; j++) {
    if (j < doc.length && (home[j] < 0 || same[j] !== home[j])) continue
    if (j < doc.length) kept[j] = 1
    const i = j < doc.length ? home[j] : paras.length
    region(i0, i, j0, j)
    i0 = i + 1
    j0 = j + 1
  }
  const of = new Int32Array(paras.length).fill(-1)
  home.forEach((i, j) => i >= 0 && (of[i] = j))
  return { home, of, origin, to, kept, moved }
}

/** what the elements around a paragraph's own, and it, give its text */
function ctxOf(el: LElement): Ctx {
  const up: LElement[] = []
  for (let a: LElement | undefined = el; a?.parent; a = a.parent) up.push(a)
  let c: Ctx = {}
  let inCell = false
  for (const a of up.reverse()) {
    // (a table inside a cell is read as lines of text)
    c = inCell ? styleOf(a, c) : lookIn(a, c)
    inCell ||= a.tagName === 'TD' || a.tagName === 'TH'
  }
  return c
}

/** a table to be written where text looks as `has` says: what its text has of that is not said again */
function without(t: Table, has: Ctx): Table {
  const [ink, back] = [color(has.color), color(has.hl ?? undefined)]
  if (!ink && !back) return t
  const bare = (r: Inline): Inline => {
    if (!('s' in r) || !r.s || !((ink && color(r.s.color) === ink) || (back && color(r.s.hl ?? r.s.shd) === back))) return r
    const { color: c, hl, shd, ...rest } = r.s
    return { ...r, s: { ...rest, ...(color(c) !== ink && c ? { color: c } : {}), ...(color(hl ?? shd) !== back ? { ...(hl ? { hl } : {}), ...(shd ? { shd } : {}) } : {}) } } as Inline
  }
  const block = (b: Block): Block => (b.t === 'p' ? { ...b, runs: b.runs.map(bare) } : b.t === 'tbl' ? without(b, has) : b)
  return { ...t, rows: t.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: c.blocks.map(block) })) })) }
}

/** the attribute that makes text run right to left, or not */
export const dirSaid = (rtl: boolean | undefined) => ` dir="${rtl ? 'rtl' : 'ltr'}"`

/** where the elements around `el` stand it */
function placeAround(el: LElement): Place {
  const up: LElement[] = []
  for (let a = el.parent; a?.parent; a = a.parent) if (!FORMATS.has(a.tagName)) up.push(a)
  return up.reduceRight((place, a) => placeOf(a, place), NOWHERE)
}

/** where `el` stands what it holds */
const placeIn = (el: LElement): Place => (el.parent ? placeOf(el, placeAround(el)) : NOWHERE)

/** where an element put beside the paragraph `f` of the file stands: one of the same list, when that is an item */
const placeBeside = (f: FilePara): Place => (f.item?.parent ? placeIn(f.item.parent) : f.own || f.table || f.atom ? placeAround(f.el) : placeIn(f.el))

/** whether what is at `at` is aligned and indented as `u` is */
const stands = (at: Place, u: Unit) => alignment(at.align, u.rtl) === u.al && (!!u.list || indentSteps(at) === u.ind)

/** a leaf that knows the character of the file it shows */
type Kept = Leaf & { i?: number; k?: number }

/**
 * The content of an edited paragraph: the leaves of the file that are still in it, what was typed put between them,
 * each in the elements that give it its look. `all`: everything is written from the document, what the file has of the
 * paragraph kept only where it is not shown.
 */
function contentOf(w: Writer, doc: DocPara[], p: Plan, j: number, base: Ctx, pre: boolean, all: boolean, leaves: (i: number) => Leaf[]): Leaf[] {
  const d = doc[j]
  const h = d.unit.h
  const { paras } = w.file
  const origin = p.origin.get(j) ?? []
  const from = new Set<number>()
  for (const o of origin) if (o) from.add(o.i)
  if (p.home[j] >= 0) from.add(p.home[j])
  const out: Kept[] = []
  /** where in `out` the character `k` of the document is */
  const at = new Map<number, Kept>()
  /** the first character of the file that is gone, and where it was */
  let replaced: Kept | undefined
  let slot = -1
  const index = new Map<string, number>()
  origin.forEach((o, k) => o && index.set(`${o.i},${o.k}`, k))
  for (const i of [...from].sort((x, y) => x - y)) {
    const list = leaves(i)
    const to = p.to.get(i)
    let n = 0
    for (const l of list) if (l.t) n++
    // the paragraph each character of the file is in, or, gone, the one the character before or after it went to
    const near: (number | undefined)[] = new Array(n)
    let last: number | undefined
    for (let k = 0; k < n; k++) near[k] = last = to?.get(k) ?? last
    last = undefined
    for (let k = n - 1; k >= 0; k--) {
      last = to?.get(k) ?? last
      near[k] ??= last
    }
    const home = p.of[i]
    let k = 0
    let prev: number | undefined
    for (const l of list) {
      if (!l.t) {
        if ((prev ?? near[0] ?? (home >= 0 ? home : undefined)) === j) out.push(l)
        continue
      }
      const have = to?.get(k)
      const x = have === j ? index.get(`${i},${k}`) : undefined
      prev = near[k] ?? (home >= 0 ? home : undefined)
      if (x !== undefined && !all) {
        const leaf: Kept = { ...l, i, k }
        const now = d.unit.chars[x]
        // (its alternative text or its bytes are others: the same element, saying so)
        if (now.img?.id && shownAs(now.img) !== shownAs(paras[i].unit.chars[k].img!)) leaf.raw = w.char(now, pre)
        out.push(leaf)
        at.set(x, leaf)
      } else if (prev === j && (have === undefined || all)) {
        // gone: an element that is more than a look stays, empty
        if (!replaced) [replaced, slot] = [{ ...l }, out.length]
        let deep = l.chain.length
        while (deep && w.pure(l.chain[deep - 1])) deep--
        if (deep) out.push({ t: '', s: l.s, e: l.s, raw: '', chain: l.chain.slice(0, deep) })
      }
      k++
    }
  }
  // the characters typed, pasted or brought from no paragraph of the file
  const chars = d.unit.chars
  const before = new Map<Kept | undefined, Kept[]>()
  let left: Kept | undefined
  /** the elements for what is put after `l`, or before it: a quotation that ends, or begins, there does not hold it; beside the tab of a cell it is in that cell */
  const beside = (l: Kept | undefined, after: boolean) =>
    (l?.tab && l.tab[after ? 'after' : 'before']) ?? (l?.mark && l.mark.open !== after ? l.chain.filter((el) => el !== l.mark!.q) : l?.chain)
  const rights: (Kept | undefined)[] = new Array(chars.length)
  for (let k = chars.length - 1, r: Kept | undefined; k >= 0; k--) rights[k] = r = at.get(k) ?? r
  chars.forEach((c, k) => {
    const want = c.look
    const has = at.get(k)
    if (has) {
      // (where the look was not edited, the elements stay as they are: whatever the reader makes of them)
      const was = paras[has.i!].unit
      const kept = has.i === p.home[j] && was.h === h && !differ(was.chars[has.k!].look, want)
      if (!kept && !c.math && !c.img && differ(w.look(base, has.chain, h), want)) has.chain = w.chain(base, [has.chain], want, h)
      // (a picture has no look but its link: only the link around it is changed)
      if (!kept && c.img) has.chain = w.linkChain(has.chain, want.href)
      left = has
      return
    }
    const near = [beside(left, true), replaced?.chain, beside(rights[k], false)].filter((c): c is LElement[] => !!c)
    // (on an empty line: in the elements around its `<br>`)
    if (!near.length) near.push(...out.filter((l) => isBreak(w, l)).slice(0, 1).map((l) => l.chain))
    const chain = c.math ? (near[0] ?? []) : c.img ? w.linkChain(near[0] ?? [], want.href) : w.chain(base, near.length ? near : [[]], want, h)
    const leaf: Kept = { t: c.t, s: -1, e: -1, raw: w.char(c, pre), chain }
    let group = before.get(left)
    if (!group) before.set(left, (group = []))
    group.push(leaf)
  })
  // (each stretch after the character before it; one before all the characters kept, before the first of them)
  const lead = before.get(undefined)
  const first = rights[0]
  const merged: Kept[] = []
  if (lead && !first) {
    // (in an empty line: before the `<br>` that holds it open)
    const br = out.findIndex((l) => isBreak(w, l))
    const where = slot >= 0 ? slot : br >= 0 ? br : out.length
    merged.push(...out.slice(0, where), ...lead, ...out.slice(where))
  }
  // (white space of the source that shows nothing, as after another space, or beside a comment there)
  const gap = (l: Kept) => !pre && !l.t && l.raw === undefined && l.s >= 0 && /^[ \t\r\n\f]+$/.test(w.file.src.slice(l.s, l.e))
  /** typed after a space that such white space follows: it goes after that too, which would show behind it */
  let waiting: Kept[] = []
  let spaced = false
  for (const l of merged.length ? merged.splice(0) : out) {
    if (lead && l === first) for (const x of lead) merged.push(x)
    if (waiting.length && l.t) {
      merged.push(...waiting)
      waiting = []
    }
    merged.push(l)
    if (l.t) spaced = l.t === ' '
    const typed = before.get(l)
    if (!typed) continue
    const next = out.indexOf(l) + 1
    let k = next
    while (k < out.length && !out[k].t && !gap(out[k])) k++
    if (spaced && k < out.length && !out[k].t) waiting = typed
    else for (const x of typed) merged.push(x)
  }
  merged.push(...waiting)
  if (!pre) {
    // and one that would show now, the space before it gone, goes with that space
    let last = ''
    merged.forEach((l, n) => {
      if (l.t) return void (last = l.t)
      if (!gap(l) || !last || last === ' ' || last === '\n') return
      let k = n + 1
      while (k < merged.length && !merged[k].t) k++
      if (k < merged.length && merged[k].t !== ' ' && merged[k].t !== '\n') merged[n] = { ...l, raw: '' }
    })
    spaces(merged, origin)
  }
  // a line break that ends the paragraph has a line after it in the document: a browser shows one only after another
  if (chars.at(-1)?.t === '\n' && !chars.at(-1)!.math) {
    let k = merged.length - 1
    while (k >= 0 && !merged[k].t && !isBreak(w, merged[k], pre)) k--
    if (k < 0 || merged[k].t) merged.push({ t: '', s: -1, e: -1, raw: pre ? w.file.eol : `<${w.name('br')}>`, chain: merged[k]?.chain ?? [] })
  }
  return merged
}

/** whether markup has no text and nothing that takes a line: what is left of a paragraph may be only empty tags */
const showsNothing = (html: string) => !html.replace(/<!--[^]*?-->|<(script|style)\b[^]*?<\/\1\s*>/gi, '').replace(/<(?!(?:\/?br|img|input|select|textarea|button|hr|svg|math|video|audio|iframe|canvas|object|embed|table)\b)\/?[a-z](?:"[^"]*"|'[^']*'|[^'">])*>/gi, '').trim()

/** a leaf that shows nothing and is a line break: a `<br>` (or `</br>`, which is read as one) that ends a block (in a `<pre>`, the newline before its end) */
const isBreak = (w: Writer, l: Leaf, pre = false) => !l.t && (/^<\/?br[\s/>]/i.test(l.raw ?? w.file.src.slice(l.s, l.e)) || (pre && /^[\r\n]+$/.test(l.raw ?? w.file.src.slice(l.s, l.e))))

/** a space a browser would not show (at an end of a line, or after another) is written as a no-break one, where the text around it changed */
function spaces(leaves: Kept[], origin: (Origin | undefined)[]) {
  const shown = leaves.filter((l) => l.t)
  const total = new Map<number, number>()
  for (const o of origin) if (o) total.set(o.i, Math.max(total.get(o.i) ?? 0, o.k + 1))
  const follows = (a: Kept | undefined, b: Kept | undefined) =>
    a && b ? a.i !== undefined && a.i === b.i && b.k === a.k! + 1 : a ? a.i !== undefined && a.k === total.get(a.i)! - 1 : b ? b.k === 0 : true
  shown.forEach((l, n) => {
    if (l.t !== ' ') return
    const prev = shown[n - 1]
    const next = shown[n + 1]
    if (l.i !== undefined && follows(prev, l) && follows(l, next)) return
    if (!prev || !next || prev.t === ' ' || prev.t === '\n' || next.t === '\n') {
      l.raw = '&nbsp;'
      l.t = '\u00a0'
    }
  })
}

interface Splice {
  from: number
  to: number
  text: string
  /** of those at one place, the order: -1 before what else is put there */
  rank: number
}

/** a paragraph written as an element: an item of a list (`list`), or a block */
interface Written {
  list: number
  html: string
  /** the number a numbered item has and its kind, and its level */
  num?: number
  fmt?: string
  level?: number
}

const LISTS = new Set(['UL', 'OL'])
/** elements that go when everything in them is removed (a `<q>` of whole paragraphs: without them it would show marks) */
const EMPTIED = new Set(['UL', 'OL', 'LI', 'DL', 'DT', 'DD', 'BLOCKQUOTE', 'Q'])

const within = (el: LElement | undefined, box: LElement): boolean => {
  for (; el; el = el.parent) if (el === box) return true
  return false
}
/** the lists an item is in, the nearest first */
const listsOf = (item: LElement): LElement[] => {
  const out: LElement[] = []
  for (let a = item.parent; a; a = a.parent) if (LISTS.has(a.tagName)) out.push(a)
  return out
}
const listKind = (list: LElement) => (list.tagName === 'OL' ? 2 : 1)
/** the table a row, or a cell, is in */
const tableOf = (el: LElement): LElement | undefined => {
  let a: LElement | undefined = el
  while (a && a.tagName !== 'TABLE') a = a.parent
  return a
}

/** the edits of the source that make the file read as the document */
class Edits {
  readonly splices: Splice[] = []
  private leaves = new Map<number, Leaf[]>()
  private removed = new Set<LElement>()
  /** the items of lists that are new, or were made such (see `levelled`) */
  readonly anew: number[] = []
  /** ranges removed, to tell what of an element is left */
  private cut: [number, number][] = []

  constructor(
    readonly w: Writer,
    readonly doc: DocPara[],
    readonly plan: Plan,
    /** paragraphs of the document written whole from it */
    readonly all: Set<DocPara>,
    readonly table: MadeTable,
    /** no element is taken apart to make or unmake a list item: only the text is written */
    readonly asItStands = false,
  ) {
    for (const f of w.file.paras) this.byPid.set(f.pid, f)
  }
  private byPid = new Map<number, FilePara>()

  private get src() {
    return this.w.file.src
  }
  private get paras() {
    return this.w.file.paras
  }

  leavesOf = (i: number): Leaf[] => {
    let l = this.leaves.get(i)
    if (!l) this.leaves.set(i, (l = leavesOf(this.w.file, this.paras[i])))
    return l
  }

  private put(from: number, to: number, text: string, rank = 0) {
    this.splices.push({ from, to, text, rank })
  }

  /** where the line `at` stands on begins, when nothing but indent is before it */
  private indent(at: number): string | null {
    let k = at
    while (k > 0 && (this.src[k - 1] === ' ' || this.src[k - 1] === '\t')) k--
    return k === 0 || this.src[k - 1] === '\n' || this.src[k - 1] === '\r' ? this.src.slice(k, at) : null
  }

  /** what goes between two elements where one begins at `at`: a line break and its indent, or nothing */
  private between(at: number | undefined): string {
    if (at === undefined) return this.w.file.eol
    const indent = this.indent(at)
    return indent === null ? '' : this.w.file.eol + indent
  }

  private trimmed(at: number): number {
    while (at > 0 && ' \t\r\n'.includes(this.src[at - 1])) at--
    return at
  }

  /** remove a stretch, and the line it stood on alone */
  private remove(from: number, to: number) {
    this.cut.push([from, to])
    let s = from
    while (s > 0 && (this.src[s - 1] === ' ' || this.src[s - 1] === '\t')) s--
    if ((s === 0 || this.src[s - 1] === '\n' || this.src[s - 1] === '\r') && (to === this.src.length || this.src[to] === '\n' || this.src[to] === '\r')) {
      if (s > 0) s -= this.src[s - 1] === '\n' && this.src[s - 2] === '\r' ? 2 : 1
      // (the first line of the file: the line break after it goes)
      else if (to < this.src.length) to += this.src.startsWith('\r\n', to) ? 2 : 1
      from = s
    }
    this.put(from, to, '')
  }

  private removeElement(el: LElement) {
    this.removed.add(el)
    this.remove(el.from, el.to)
  }

  /** the lists and items nothing is left in */
  private emptied() {
    const todo = [...this.removed].map((el) => el.parent)
    for (const el of this.blocks) todo.push(el)
    // (where something is put in)
    const puts = this.splices.filter((x) => x.text).map((x) => x.from).sort((a, b) => a - b)
    // what is removed, as stretches in order that do not touch
    const cut: [number, number][] = []
    for (const [a, b] of [...this.cut].sort((x, y) => x[0] - y[0])) {
      const last = cut[cut.length - 1]
      if (last && a <= last[1]) last[1] = Math.max(last[1], b)
      else cut.push([a, b])
    }
    /** whether nothing but white space is left of [a, b) */
    const gone = (a: number, b: number) => {
      let k = atLeast(cut.length, (k) => cut[k][1] > a)
      for (; a < b; k++) {
        const next = k < cut.length ? Math.min(cut[k][0], b) : b
        if (next > a && !/^\s*$/.test(this.src.slice(a, next))) return false
        if (k >= cut.length) break
        a = Math.max(a, cut[k][1])
      }
      return true
    }
    // (an element is looked at once for each child of it that goes, and read only when the last one did)
    const left = new Map<LElement, number>()
    for (let n = 0; n < todo.length; n++) {
      const el = todo[n]
      if (!el || !EMPTIED.has(el.tagName) || this.removed.has(el)) continue
      let k = left.get(el) ?? 0
      const kids = el.childNodes
      while (k < kids.length && (kids[k].nodeType === 3 || this.removed.has(kids[k] as LElement))) k++
      left.set(el, k)
      if (k < kids.length || puts[atLeast(puts.length, (p) => puts[p] > el.from)] < el.to || !gone(el.inner, el.innerEnd)) continue
      this.removed.add(el)
      this.remove(el.from, el.to)
      cut.splice(atLeast(cut.length, (p) => cut[p][0] > el.from), 0, [el.from, el.to])
      // (stretches in it are now parts of it)
      const at = atLeast(cut.length, (p) => cut[p][0] >= el.from)
      let end = at + 1
      while (end < cut.length && cut[end][0] < el.to) end++
      cut.splice(at, end - at, [Math.min(el.from, cut[at][0]), Math.max(el.to, cut[end - 1][1])])
      todo.push(el.parent)
    }
  }
  /** blocks a text was taken out of */
  private blocks = new Set<LElement>()

  // ------------------------------------------------------------ paragraphs written

  /** the paragraph of the file a paragraph of the document is like */
  private model(j: number): FilePara | undefined {
    const d = this.doc[j]
    const origin = this.plan.origin.get(j)?.find((o) => o)
    return this.byPid.get(d.from ?? 0) ?? this.byPid.get(d.pid) ?? (origin && this.paras[origin.i])
  }

  content(j: number, el: LElement | undefined, after: number, part?: FilePara): string {
    const model = el ?? this.model(j)?.el ?? this.w.file.body ?? this.w.file.root
    const pre = inPre(model)
    return this.w.write(contentOf(this.w, this.doc, this.plan, j, ctxOf(model), pre, this.all.has(this.doc[j]), this.leavesOf), after, part)
  }

  /** a paragraph of the document as an element of its own, which is put where `at` says */
  written(j: number, near?: FilePara, at = near ? placeBeside(near) : placeIn(this.w.file.body ?? this.w.file.root)): Written {
    const d = this.doc[j]
    const { w } = this
    if (d.table) return { list: 0, html: this.table(without(d.table, ctxOf((near?.item ?? near?.el)?.parent ?? w.file.body ?? w.file.root)), at.rtl) }
    if (d.source !== undefined) return { list: 0, html: d.source }
    const model = this.model(j)
    const { h, list } = d.unit
    const element_ = (tag: string, start: string, inner: string) => `${start}${inner}</${w.name(tag)}>`
    const moved = this.plan.moved.has(j)
    const start = (el: LElement, outer = at) => w.placed(el, moved ? w.tag(el) : w.without(el, 'value'), d.unit, outer)
    /** a start tag made here */
    const made = (tag: string) => w.placed(element(tag.toUpperCase(), '', 0, 0), `<${w.name(tag)}>`, d.unit, at)
    const tagOf = (el: LElement) => el.tagName.toLowerCase()
    if (list) {
      const item = model?.item ?? near?.item
      const box = model?.item && model.el !== model.item && model.own ? model.el : undefined
      let inner = this.content(j, model?.item ? model.el : (item ?? model?.el), -1)
      // (an empty line: the `<br>` that shows it is inside the box)
      if (box && showsNothing(inner)) inner = `${inner.trim()}<${w.name('br')}>`
      if (box) inner = element_(tagOf(box), start(box, placeAround(box)), inner)
      // (a paragraph that becomes an item: what its element says, the item says)
      const was = !item && model?.own && /^(?:P|DIV|H[1-6])$/.test(model.el.tagName) && model.el.from >= 0 ? w.placed(model.el, `<${w.name('li')}${w.tag(model.el).slice(model.el.tagName.length + 1, -1)}>`, d.unit, at) : undefined
      return { list, html: element_('li', item ? start(item) : (was ?? made('li')), !box && showsNothing(inner) ? `${inner.trim()}<${w.name('br')}>` : inner), num: d.num, fmt: d.p?.marker?.num?.fmt, level: d.unit.lv }
    }
    const el = model && !model.item && model.own && !model.atom ? model.el : undefined
    const like = h ? el && el.tagName === `H${h}` : el && /^(?:P|DIV|PRE)$/.test(el.tagName)
    const tag = like ? tagOf(el!) : h ? `h${h}` : 'p'
    let inner = this.content(j, like ? el : undefined, -1)
    // (an empty line: without a `<br>` a browser shows none, and the file read again has none)
    if (showsNothing(inner)) inner = `${inner.trim()}<${w.name('br')}>`
    // (a line break right after `<pre>` is not of the text: one the text begins with needs another before it)
    if (tag === 'pre' && /^[\r\n]/.test(inner)) inner = this.w.file.eol + inner
    return { list: 0, html: element_(tag, like ? start(el!) : made(tag), inner) }
  }

  /** whether `b` is the next item of the list of `a`: a numbered one without the number after is of another list (two were pasted, one after the other) */
  private goesOn(a: Written, b: Written): boolean {
    return a.list === b.list && (a.level !== b.level || a.fmt === b.fmt) && (b.list !== 2 || a.level !== b.level || a.num === undefined || b.num === a.num + 1)
  }

  /** elements one after another, items of a kind that follow each other in one list */
  private wrap(items: Written[], sep: string): string[] {
    const out: string[] = []
    for (let n = 0; n < items.length; ) {
      const { list, num, fmt } = items[n]
      if (!list) {
        out.push(items[n++].html)
        continue
      }
      const tag = this.w.name(list === 2 ? 'ol' : 'ul')
      let body = ''
      do body += sep + items[n++].html
      while (n < items.length && this.goesOn(items[n - 1], items[n]))
      out.push(`<${tag}${list === 2 ? olSays(num, fmt) : ''}>${body}${sep}</${tag}>`)
    }
    return out
  }

  /**
   * The end of the list `item` is in, and its start again, the numbering going on at `num`. Only its own list: what is
   * put between stands in the item around it, else every list around would be left with an item of nothing but the rest.
   */
  private split(item: LElement, num: number | undefined): [string, string] {
    const list = item.parent!
    let open = this.w.without(list, 'start')
    if (list.tagName === 'OL' && num !== undefined && num !== 1) open = open.replace(/>$/, ` start="${num}">`)
    return [`</${this.w.name(list.tagName.toLowerCase())}>`, open]
  }

  /**
   * Items of a list (siblings, one after another, becoming the same thing) that stop being items, or change the kind.
   * The list is opened and closed around them and only their tags change: whatever else an item holds (another list,
   * paragraphs, a table, comments, scripts, what is hidden) stays where it is, with the changes made in it.
   */
  private relistItems(group: [number, FilePara][], next: number | undefined) {
    const { w, src } = this
    const first = group[0][1].item!
    const last = group[group.length - 1][1].item!
    const list = first.parent!
    const all = list.childNodes.filter((c): c is LElement => c.nodeType === 1 && (c as LElement).tagName === 'LI')
    const { list: kind, h } = this.doc[group[0][0]].unit
    const to = h ? 0 : kind
    const { num, p } = this.doc[group[0][0]]
    const { rtl } = placeIn(list)
    const open = to ? `<${w.name(to === 2 ? 'ol' : 'ul')}${to === 2 ? olSays(num, p?.marker?.num?.fmt) : ''}${!rtl !== !placeAround(list).rtl ? dirSaid(rtl) : ''}>` : ''
    const close = to ? `</${w.name(to === 2 ? 'ol' : 'ul')}>` : ''
    const sep = this.between(list.from >= 0 ? list.from : first.from)
    const [up, down] = this.split(first, next)
    // (the first and the last of a list: its own tag goes, or stays with the items after it)
    const head = all[0] === first && list.from >= 0
    const tail = all[all.length - 1] === last
    const end = this.trimmed(last.to)
    if (head) this.put(list.from, list.inner, open)
    else this.put(first.from, first.from, up + sep + open + (open && sep), -1)
    if (tail) {
      if (list.to > list.innerEnd) {
        if (close) this.put(list.innerEnd, list.to, close)
        else this.remove(list.innerEnd, list.to)
      } else if (close) this.put(end, end, close, 1)
    } else {
      // (the list's own tag, where it left the items before: with what names it)
      const again = head ? w.tag(list).replace(ATTR_NAME, (m, n: string) => (n.toLowerCase() === 'start' ? '' : m)).replace(/\s+(?=>$)/, '') : ''
      this.put(end, end, (close && sep) + close + sep + (head ? (list.tagName === 'OL' && next !== undefined && next !== 1 ? again.replace(/>$/, ` start="${next}">`) : again) : down), 1)
    }
    if (to) return
    for (const [j, f] of group) {
      const li = f.item!
      const stop = this.trimmed(li.to > li.innerEnd ? li.innerEnd : li.to)
      const endTag = li.to > li.innerEnd ? li.to : stop
      // (its text stands in an element of its own inside the item: the item's tags go, that element stays)
      if (f.el !== li) {
        this.put(li.from, li.inner, '')
        if (endTag > stop) this.put(li.innerEnd, endTag, '')
        continue
      }
      const u = this.doc[j].unit
      const tag = w.name(u.h ? `h${u.h}` : 'p')
      const attrs = w.without(li, 'value')
      // (the item's id and name go along: `without` drops them, as for a copy)
      const own = [...src.slice(li.from + li.tagName.length + 1, li.inner).matchAll(ATTR_NAME)].filter((m) => /^(?:id|name)$/i.test(m[1])).map((m) => ' ' + m[0]).join('')
      this.put(li.from, li.inner, w.placed(element(tag.toUpperCase(), '', 0, 0), `<${tag}${own}${attrs.slice(li.tagName.length + 1, -1)}>`, u, placeAround(li.parent!)))
      // the paragraph ends before the first block after its text
      const block = li.childNodes.find((c): c is LElement => c.nodeType === 1 && (c as LElement).from >= f.ce && isBlock(c as LElement))
      const at = block ? this.trimmed(block.from) : stop
      if (block && endTag > stop) this.put(li.innerEnd, endTag, '')
      if (!block && endTag > stop) this.put(li.innerEnd, endTag, `</${tag}>`)
      else this.put(at, at, `</${tag}>`, 0.5)
    }
  }

  private after(pos: number, ref: number | undefined, html: string[]) {
    if (!html.length) return
    const sep = this.between(ref)
    this.put(pos, pos, html.map((x) => sep + x).join(''), 1)
  }

  private before(pos: number, ref: number | undefined, html: string[]) {
    if (!html.length) return
    const sep = this.between(ref)
    this.put(pos, pos, html.map((x) => x + sep).join(''), -1)
  }

  /** new paragraphs, after the one of the file `P` and before `N` (their places in it) */
  private insert(group: number[], P: FilePara | undefined, N: FilePara | undefined, next: number | undefined) {
    if (!group.length) return
    /** those of `js`, for a place that stands them so */
    const put = (js: number[], at: Place) => js.map((j) => this.written(j, P?.item ? P : N, at))
    // (items go into the list of `P`, or of `N`; what does not is written again for where it goes: `apart`)
    const [body, root] = [this.w.file.body, this.w.file.root]
    const into = (P?.item ?? N?.item)?.parent
    const inside = into ? placeIn(into) : P || N ? placeBeside((P ?? N)!) : placeIn(body ?? root)
    const items = put(group, inside)
    const apart = (from: number, to: number, at: Place) => (at === inside ? items.slice(from, to) : put(group.slice(from, to), at))
    const itemEnd = (el: LElement) => this.trimmed(el.to)
    /** the table a paragraph is a row of (one inside a cell, read as lines): nothing is put among its rows */
    const around = (el: LElement) => (/^(?:TR|TBODY|THEAD|TFOOT)$/.test(el.tagName) ? tableOf(el) : undefined)
    const endOfPara = (f: FilePara) => {
      const table = around(f.el)
      return table ? this.trimmed(table.to) : f.own ? this.trimmed(f.el.to) : f.ce
    }
    const startOfPara = (f: FilePara) => around(f.el)?.from ?? (f.own ? f.el.from : f.cs)
    /** how many of the last are items of the list `N` begins in, and go into it */
    const trailing = () => {
      let n = items.length
      if (N?.item?.parent) while (n && items[n - 1].list === listKind(N.item.parent) && (n === items.length || this.goesOn(items[n - 1], items[n]))) n--
      return n
    }
    // What follows the item's first text is inside the item too: a block, or a list in it. The new paragraphs go between,
    // so that the text stays in the order of the document: as items, by ending the item there and opening the next,
    // which takes the rest; else as they are, inside it.
    if (P?.item?.parent && N && within(N.el, P.item) && (P.el === P.item || P.el.parent === P.item)) {
      const pos = endOfPara(P)
      const kind = listKind(P.item.parent)
      if (items.every((x) => x.list === kind)) {
        const sep = this.between(P.item.from)
        const end = `</${this.w.name('li')}>`
        this.put(pos, pos, items.map((x) => end + sep + x.html.slice(0, -end.length)).join(''), 1)
        return
      }
      if (!(N.item && N.item !== P.item)) {
        this.put(pos, pos, this.wrap(apart(0, items.length, placeIn(P.item)), this.w.file.eol).join(''), 1)
        return
      }
    }
    if (P?.item?.parent && !(N?.item && within(N.item, P.item))) {
      const kind = listKind(P.item.parent)
      let lead = 0
      while (lead < items.length && items[lead].list === kind && (!lead || this.goesOn(items[lead - 1], items[lead]))) lead++
      const sep = this.between(P.item.from)
      const list = P.item.parent
      // A menu or a loose li has no ul or ol to step outside. Insert beside the item itself.
      const outer = listsOf(P.item).at(-1) ?? P.item
      const rest = apart(lead, items.length, placeAround(N && within(N.el, outer) ? list : outer))
      const inside = items.slice(0, lead).map((x) => x.html)
      const last = list.childNodes.filter((c) => c.nodeType === 1 && (c as LElement).tagName === 'LI').at(-1) === P.item
      // (a list in a list, at its end: they stand after it, in the item around)
      if (rest.length && N && last && list !== outer && within(N.el, outer)) {
        this.after(itemEnd(P.item), P.item.from, inside)
        this.after(this.trimmed(list.to), list.from, this.wrap(rest, this.between(list.from)))
      } else if (rest.length && N && within(N.el, outer)) {
        const [close, open] = this.split(P.item, next)
        this.after(itemEnd(P.item), P.item.from, [...inside, close, ...this.wrap(rest, sep), open])
      } else {
        this.after(itemEnd(P.item), P.item.from, inside)
        this.after(this.trimmed(outer.to), outer.from, this.wrap(rest, this.between(outer.from)))
      }
      return
    }
    const k = trailing()
    const head = apart(0, k, P ? placeBeside(P) : N?.item ? placeAround(listsOf(N.item).at(-1) ?? N.item) : inside)
    if (N?.item) this.before(N.item.from, N.item.from, items.slice(k).map((x) => x.html))
    if (P) this.after(endOfPara(P), startOfPara(P), this.wrap(head, this.between(startOfPara(P))))
    else if (N) {
      const el = N.item ? listsOf(N.item).at(-1)! : undefined
      const pos = el ? el.from : startOfPara(N)
      this.before(pos, pos, this.wrap(head, this.between(pos)))
    } else {
      const box = body ?? (root.childNodes.find((c) => c.nodeType === 1 && (c as LElement).tagName === 'HTML') as LElement | undefined) ?? root
      this.after(this.trimmed(box.innerEnd), undefined, this.wrap(head, this.w.file.eol))
    }
  }

  /**
   * Paragraphs that became items of a list, stopped being them, or changed the kind: written anew where they stand.
   * `group`: paragraphs of the document and of the file, those of the file siblings one after another.
   */
  private relist(group: [number, FilePara][], next: number | undefined) {
    const { w } = this
    const first = group[0][1]
    const last = group[group.length - 1][1]
    const items = group.map(([j, f]) => this.written(j, f))
    const lis = (l: LElement) => l.childNodes.filter((c): c is LElement => c.nodeType === 1 && (c as LElement).tagName === 'LI')
    if (first.item?.parent) return this.relistItems(group, next)
    const from = first.own ? first.el.from : first.cs
    const to = last.own ? this.trimmed(last.el.to) : last.ce
    const sep = this.between(from)
    const kind = items.every((x) => x.list === items[0].list) ? items[0].list : 0
    const siblings = first.own ? first.el.parent!.childNodes.filter((c) => c.nodeType === 1 || !/^\s*$/.test((c as LText).textContent)) : []
    const before = siblings[siblings.indexOf(first.el) - 1] as LElement | undefined
    const after = last.own ? (siblings[siblings.indexOf(last.el) + 1] as LElement | undefined) : undefined
    const same = (el: LElement | undefined) => kind && el?.nodeType === 1 && LISTS.has(el.tagName) && listKind(el) === kind && el.to > el.innerEnd
    const inside = (list: LElement) => group.map(([j, f]) => this.written(j, f, placeIn(list)).html)
    // (a numbered list the page begins again, or whose number is not the next one, is a list of its own)
    const { doc } = this
    const [top, end] = [group[0][0], group[group.length - 1][0]]
    const beside = (j: number, step: number) => {
      while (doc[j]?.unit.list && (doc[j].unit.list !== kind || doc[j].unit.lv !== doc[top].unit.lv)) j += step
      return doc[j]?.num
    }
    const goesOn = kind !== 2 || beside(top - 1, -1) === items[0].num! - 1
    const comesTo = kind !== 2 || (beside(end + 1, 1) === items[items.length - 1].num! + 1 && (numberIn(after?.getAttribute?.('start') ?? null) ?? 1) === items[0].num)
    if (same(before) && goesOn) {
      this.after(this.trimmed(before!.innerEnd), lis(before!)[0]?.from, inside(before!))
      for (const [, f] of group) this.removeElement(f.el)
    } else if (same(after) && comesTo) {
      this.before(lis(after!)[0]?.from ?? after!.inner, lis(after!)[0]?.from, inside(after!))
      for (const [, f] of group) this.removeElement(f.el)
    } else this.put(from, to, w.apart(first)[0] + this.wrap(items, sep).join(sep) + w.apart(last)[1])
  }

  /**
   * An item that is gone may have said the number the ones after it went on from (`<li value="4">`): the next one that
   * stays says it then. So does one that took the place, and the number, of an item of another list (a deletion from one
   * list into the next). `members`: the paragraphs of the file in each list.
   */
  private keepNumbers(members: Map<LElement, number[]>, relisted: Set<number>) {
    const { doc, plan: p, paras } = this
    for (const [list, m] of members) {
      if (list.tagName !== 'OL' || list.from < 0) continue
      // (and only then: a list no deletion reached is not looked at)
      if (m.every((i) => p.of[i] >= 0 && doc[p.of[i]].pid === paras[i].pid)) continue
      let before = -1
      const seen = new Set<LElement>()
      for (const i of m) {
        const j = p.of[i]
        const li = paras[i].item!
        const further = paras[i].el !== li && seen.has(li)
        seen.add(li)
        const num = j >= 0 ? doc[j].num : undefined
        if (num === undefined || relisted.has(j) || doc[j].unit.list !== 2 || further) continue
        // the number it has by itself: the one after the item before, and after the new ones that go on from that
        let at = before >= 0 ? doc[before].num! : (numberIn(list.getAttribute('start')) ?? 1) - 1
        let k = before + 1
        if (before < 0) for (k = j; k && p.home[k - 1] < 0; ) k--
        for (; k < j; k++) if (p.home[k] < 0 && doc[k].unit.list === 2 && doc[k].num === at + 1) at++
        const goes = num === at + 1
        before = j
        const said = li.getAttribute('value')
        if (said === null) {
          if (!goes) this.put(li.from + 3, li.from + 3, ` value="${num}"`, -0.5)
        } else if (numberIn(said) !== num) {
          // (its text went to an item with another number)
          const at = /\svalue\s*=\s*(?:"[^"]*"|'[^']*'|[^\s"'>]+)/i.exec(this.src.slice(li.from, li.inner))
          if (at) this.put(li.from + at.index, li.from + at.index + at[0].length, goes ? '' : ` value="${num}"`, -0.5)
        }
      }
    }
  }

  // ------------------------------------------------------------ the whole

  run() {
    const { doc, plan: p, w } = this
    const paras = this.paras
    const home = p.home
    // a list whose items all became the other kind is that kind of list
    const renamed = new Map<LElement, number>()
    const of = p.of
    const moved = new Set(p.moved.values())
    const members = new Map<LElement, number[]>()
    paras.forEach((f, i) => {
      const list = f.item?.parent
      // (an item may stand in something else: in another item, where a table in that one has no end, or in a `<div>`)
      if (!list || !/^[OU]L$/.test(list.tagName)) return
      let m = members.get(list)
      if (!m) members.set(list, (m = []))
      m.push(i)
    })
    for (const [list, m] of members) {
      const kinds = new Set(m.map((i) => (of[i] >= 0 ? doc[of[i]].unit.list : 0)))
      const [kind] = kinds
      if (kinds.size === 1 && kind && kind !== listKind(list)) renamed.set(list, kind)
    }
    const relisted = new Set<number>()
    home.forEach((i, j) => {
      if (i < 0 || p.kept[j]) return
      const f = paras[i]
      const { list, h } = doc[j].unit
      const to = f.item?.parent && renamed.get(f.item.parent)
      if (f.atom || (to ? list !== to : list !== f.unit.list) || (h && f.item)) relisted.add(j)
    })
    home.forEach((i, j) => {
      if (doc[j].unit.list && (i < 0 || relisted.has(j))) this.anew.push(j)
    })
    for (const [list, kind] of renamed) {
      const tag = w.name(kind === 2 ? 'ol' : 'ul')
      const first = kind === 2 ? doc[of[members.get(list)![0]]] : undefined
      this.put(list.from, list.from + list.tagName.length + 1, `<${tag}${olSays(first?.num, first?.p?.marker?.num?.fmt)}`)
      if (list.to > list.innerEnd) this.put(list.innerEnd, list.to, `</${tag}>`)
    }
    // Texts of one element, one before and one behind what is gone (`<div>one<p>gone</p>two</div>`), would run together:
    // the second one is an element of its own then
    const apart = new Set<number>()
    paras.forEach((f, i) => {
      const before = of[i] >= 0 && of[i] ? home[of[i] - 1] : -1
      const b = paras[before]
      if (b && before < i - 1 && b.el === f.el && ![b, f].some((x) => x.own || x.atom || x.table || x.unit.h)) apart.add(i)
    })
    // what stays in its place
    home.forEach((i, j) => {
      const f = paras[i]
      if (i < 0 || (p.kept[j] && !apart.has(i)) || (relisted.has(j) && !this.asItStands && !(f.item && !f.atom))) return
      const u = doc[j].unit
      const { h } = u
      const moved = u.al !== f.unit.al || u.ind !== f.unit.ind || u.rtl !== f.unit.rtl
      // the element that is the paragraph, when one is
      const whole = f.own || (!!f.unit.h && /^H[1-6]$/.test(f.el.tagName))
      // (an item that leaves its list and is its own element: its tags are made with the list's)
      const gone = relisted.has(j) && !this.asItStands && f.el === f.item
      const tagged = h !== f.unit.h && !(this.asItStands && relisted.has(j))
      const own = /^(?:H[1-6]|P|DIV|PRE)$/.test(f.el.tagName) && (f.own || !!f.unit.h)
      // text in a box of others: an element of its own makes it the heading it is, or stands it where it is to
      const tag = w.name(h ? `h${h}` : 'p')
      const line = w.name('p')
      const [box, unbox] =
        gone ? ['', '']
        : tagged && !own ? [`<${tag}>`, `</${tag}>`]
        : (moved || apart.has(i)) && !whole && h === f.unit.h && (f.ce > f.cs || (moved && u.chars.length)) ? [moved ? w.placed(element('P', '', 0, 0), `<${line}>`, u, placeIn(f.el)) : `<${line}>`, `</${line}>`]
        : ['', '']
      const part = f.enter.length || f.exit.length ? f : undefined
      let inner = this.content(j, f.el, f.ce, box ? undefined : part)
      // (a paragraph whose text is all deleted stays as an empty line, whatever it stands in, in the last cell of a row
      // that is one line; a cell that holds no other is one without a `<br>`)
      const alone = paras.length === 1 && CELL.test(f.el.tagName)
      if (!doc[j].unit.chars.length && f.unit.chars.length && !f.atom && !alone && showsNothing(inner)) inner = inner.replace(/(?:<\/t[dh]\s*>)?\s*$/i, (end) => `<${w.name('br')}>${end}`)
      if (box && part) {
        const [end, begin] = w.apart(part)
        inner = end + box + inner + unbox + begin
      }
      // (a row of a table in a cell, without a cell: a browser has no text in one, and shows it before the table)
      if (f.el.tagName === 'TR' && inner.trim() && tableOf(f.el) && !cellsOf(f.el).length) inner = `<${w.name('td')}>${inner}</${w.name('td')}>`
      if (inner !== this.src.slice(f.cs, f.ce)) this.put(f.cs, f.ce, inner)
      if (gone) return
      if (moved && whole) {
        const start = this.src.slice(f.el.from, f.el.inner)
        const now = w.placed(f.el, start, u)
        const at = f.el.tagName.length + 1
        if (now !== start) this.put(f.el.from + at, f.el.inner, now.slice(at))
      }
      if (box && !part) {
        this.put(f.cs, f.cs, box, -0.5)
        this.put(f.ce, f.ce, unbox, 0.5)
      }
      if (tagged && own) {
        this.put(f.el.from, f.el.from + f.el.tagName.length + 1, `<${tag}`)
        this.put(f.el.innerEnd, f.el.to, `</${tag}>`)
      }
    })
    // what is written anew where it stands: those side by side together
    let group: [number, FilePara][] = []
    const relist = (next: number | undefined) => {
      // (the number the list goes on at is its next item's: a further paragraph of the item before may stand between)
      const list = group[0]?.[1].item?.parent
      const rest = list && members.get(list)!.find((i) => i > home[group[group.length - 1][0]] && of[i] >= 0)
      if (group.length) this.relist(group, rest === undefined ? next : doc[of[rest]].num)
      group = []
    }
    for (let j = 0; j <= doc.length; j++) {
      const f = relisted.has(j) && !this.asItStands ? paras[home[j]] : undefined
      const prev = group[group.length - 1]
      // (what stands between two, a comment or a script, stays where it is)
      const apart = f && prev && !/^\s*$/.test(this.src.slice((prev[1].item ?? prev[1].el).to, (f.item ?? f.el).from))
      if (prev && (!f || apart || (f.item && (doc[j].unit.list !== doc[prev[0]].unit.list || !doc[j].unit.h !== !doc[prev[0]].unit.h)) || home[j] !== home[prev[0]] + 1 || f.item?.parent !== prev[1].item?.parent || (!f.item && f.el.parent !== prev[1].el.parent))) relist(doc[j]?.num)
      if (f?.atom) {
        // (a drawing whose words were edited: what is shown in its place is written over it)
        this.put(f.el.from, f.el.to, this.written(j, undefined, placeBeside(f)).html)
      } else if (f) group.push([j, f])
    }
    // what is new
    let fresh: number[] = []
    let before: FilePara | undefined
    for (let j = 0; j <= doc.length; j++) {
      if (j < doc.length && home[j] < 0) {
        fresh.push(j)
        continue
      }
      const N = j < doc.length ? paras[home[j]] : undefined
      this.insert(fresh, before, N, doc[j]?.num)
      fresh = []
      before = N
    }
    this.keepNumbers(members, relisted)
    // what is gone
    paras.forEach((f, i) => {
      if (of[i] >= 0) return
      const to = p.to.get(i)
      // (what of it went with its text to another paragraph is written there)
      const rest = moved.has(i) || to?.size || f.atom ? [] : this.leavesOf(i).filter((l) => !l.t)
      // (the `<br>` of an empty line goes with it)
      if (rest.some((l) => /^<(?!\/?br[\s/>])/i.test(this.src.slice(l.s, l.e).trim()))) {
        this.put(f.cs, f.ce, w.write(rest, f.ce, f))
      } else if (f.table && paras.some((g, k) => of[k] >= 0 && !g.table && within(g.el, f.el))) {
        // (its caption stays in the document: the rows go, the table and the caption stay)
        for (const row of f.table.rows) if (row.length) this.removeElement(row[0].el.parent!)
      } else if (f.atom) {
        // (a drawing is one paragraph of its element, or two: why it cannot be drawn, and its source)
        if (!this.removed.has(f.el) && ![i - 1, i + 1].some((k) => paras[k]?.el === f.el && of[k] >= 0)) this.removeElement(f.el)
      } else if (f.own) this.removeElement(f.el)
      else {
        // An item whose own text is gone and that keeps a block or a list in it would be an empty item above them: what
        // it keeps goes on in the item before (only an item whose tag says nothing)
        const li = f.item
        if (li && li === f.el && li.inner - li.from === 4 && paras.some((g, k) => k !== i && of[k] >= 0 && within(g.el, li))) {
          const items = li.parent!.childNodes.filter((c): c is LElement => c.nodeType === 1 && (c as LElement).tagName === 'LI')
          const prev = items[items.indexOf(li) - 1]
          if (prev) {
            this.remove(li.from, li.inner)
            if (prev.to > prev.innerEnd) this.remove(prev.innerEnd, prev.to)
          }
        }
        this.blocks.add(f.el)
        if (f.enter.length || f.exit.length) this.put(f.cs, f.ce, w.write([], f.ce, f))
        else if (f.ce > f.cs) this.remove(f.cs, f.ce)
      }
    })
    this.emptied()
  }

}

/** the source with the edits made */
function spliced(src: string, splices: Splice[]): string {
  const order = splices.map((x, n) => ({ ...x, n }))
  order.sort((a, b) => a.from - b.from || +(a.to > a.from) - +(b.to > b.from) || a.rank - b.rank || a.n - b.n || 0)
  let out = ''
  let at = 0
  for (const x of order) {
    // (inside what is removed whole)
    if (x.from < at) {
      // (what is put in is never dropped with what is taken out around it)
      out += x.text
      if (x.to <= at) continue
      x.from = at
      x.text = ''
    }
    out += src.slice(at, x.from) + x.text
    at = x.to
  }
  return out + src.slice(at)
}

// ---------------------------------------------------------------- the check

/** what a paragraph must read as: its text as a browser shows it, and the look of each character that shows one */
function reading(u: Unit): string {
  let out = ''
  let space = false
  // (kept apart: reading the end off a long text each time takes time in proportion to the text)
  let broke = false
  const key = keyed()
  for (const c of u.chars) {
    if (c.img) continue
    if (!c.math && (c.t === ' ' || c.t === '\u00a0' || c.t === '\t')) {
      space = true
      continue
    }
    if (space && out && c.t !== '\n' && !broke) out += ' '
    space = false
    broke = c.t === '\n' && !c.math
    out += broke ? '\n' : key(c)
  }
  return out ? `${u.h}${u.list}${u.lv}${u.al}${u.ind}${u.rtl ? 'r' : ''}\u0001${out}` : ''
}

/** the paragraphs of a file, those of its tables where the tables stand */
function inOrder(paras: FilePara[], out: FilePara[] = []): FilePara[] {
  for (const f of paras) {
    if (f.table) for (const row of f.table.rows) for (const cell of row) inOrder(cell.box.paras, out)
    else out.push(f)
  }
  return out
}

/** the paragraphs of the document that the text does not read as, and those it reads as that the document has not */
function wrong(text: string, doc: DocPara[], away: boolean): { bad: DocPara[]; extra: Unit[]; root: LElement } {
  const read = readFile(text, away)
  const got = inOrder(read.paras)
    .map((f) => [reading(f.unit), f.unit] as const)
    .filter(([r]) => r)
  const want = doc.map((d) => [d.table ? '' : reading(d.unit), d] as const).filter(([r]) => r)
  const m = matchItems(got.map(([r]) => r), want.map(([r]) => r))
  const found = new Uint8Array(got.length)
  for (const i of m) if (i >= 0) found[i] = 1
  // (a table made here is written whole: what it reads as is its own)
  const extra = doc.some((d) => d.table) ? [] : got.filter((_, i) => !found[i]).map(([, u]) => u)
  return { bad: want.filter((_, k) => m[k] < 0).map(([, d]) => d), extra, root: read.root }
}

/** what an item of a list is known by among the others, however deep it stands and whatever its number */
const itemKey = (u: Unit) => `${u.h}${u.list}\u0001${u.chars.map(content).join('\u0003')}`

/**
 * `text`, the lists around its items as deep as in the document `doc` (see htmllists.ts): the merge writes an item that
 * is new, or was set in or out, into the list beside it. `touched`: the items it did that with.
 */
function levelled(text: string, doc: DocPara[], touched: Set<DocPara>, away: boolean): string {
  const read = readFile(text, away)
  const paras = inOrder(read.paras)
  if (!touched.size && !paras.some((f) => f.unit.lv) && !doc.some((d) => d.unit.lv)) return text
  const m = matchItems(paras.map((f) => itemKey(f.unit)), doc.map((d) => (d.table ? '' : itemKey(d.unit))))
  const wanted = new Map<LElement, WantedItem>()
  doc.forEach((d, k) => {
    const li = m[k] >= 0 ? paras[m[k]].item : undefined
    if (li && !wanted.has(li)) wanted.set(li, { level: d.unit.lv, kind: d.unit.list, ...(d.unit.list === 2 ? { num: d.num, fmt: d.p?.marker?.num?.fmt } : {}), touched: touched.has(d) })
  })
  const shown = new Set<LElement>()
  for (const box of read.boxes) for (const f of box.paras) for (let el: LElement | undefined = f.el; el && !shown.has(el); el = el.parent) shown.add(el)
  const splices = nestLists(text, read.root, wanted, shown, new Writer(read), read.eol)
  return splices.length ? spliced(text, splices.map((x) => ({ ...x, rank: 0 }))) : text
}

/** the first words of a paragraph, to say which one */
function words(u: Unit): string {
  const s = u.chars.map((c) => c.math?.tex ?? (c.img ? '' : c.t)).join('').trim().replace(/\s+/g, ' ')
  return s.length <= 32 ? s : s.slice(0, 32) + '…'
}

// ---------------------------------------------------------------- tables out of order

/** whether the file does not say where the element ends. `away`: where the file ends is not where the page does (see `mergeSource`) */
const unended = (el: LElement, { src }: File, away: boolean) => el.to === el.innerEnd && !VOID.has(el.tagName) && !(away && el.to === src.length)

/** of a table: what the page shows before it, though it stands in it (in none of its cells), and what is before that */
interface Loose {
  parts: LNode[]
  prev?: LNode
}

/** the tables whose source is not in the order of the page (see `put` in html.ts), and those the file does not end */
function looseTables(file: File, away: boolean): Map<LElement, Loose> {
  const out = new Map<LElement, Loose>()
  const todo = [file.root]
  while (todo.length) {
    const kids = todo.pop()!.childNodes as LNode[]
    kids.forEach((k, i) => {
      if (k.nodeType !== 1) return
      const el = k as LElement
      todo.push(el)
      if (el.tagName !== 'TABLE') return
      let n = i
      while (n && endOf(kids[n - 1]) > el.from) n--
      if (n < i || unended(el, file, away)) out.set(el, { parts: kids.slice(n, i), prev: kids[n - 1] })
    })
  }
  return out
}

/** those of `tables` that the edits come to */
function reached(src: string, tables: Map<LElement, Loose>, splices: Splice[]): Map<LElement, Loose> {
  const order = tables.size ? [...splices].sort((a, b) => a.from - b.from) : []
  // (where the furthest of the first ones ends)
  let end = -1
  const ends = order.map((x) => (end = Math.max(end, x.to)))
  return new Map([...tables].filter(([el, { parts }]) => {
    const n = atLeast(order.length, (k) => order[k].from > el.to)
    if (!n) return false
    if (parts.length) return ends[n - 1] >= el.from
    // (one in order, but not ended: what is put behind it, or taken out there, would be of it)
    let at = el.to
    while (' \t\r\n'.includes(src[at - 1])) at--
    return order[n - 1].from >= at
  }))
}

/**
 * The source with these tables in the order of the page, and ended: the edits change stretches of it, which have to
 * follow each other as what they show does.
 */
function ordered(file: File, tables: Map<LElement, Loose>, away: boolean): string {
  const { src, root } = file
  const w = new Writer(file)
  type Out = (string | Out)[]
  const flat = (o: Out): string => o.map((x) => (typeof x === 'string' ? x : flat(x))).join('')
  const all: Out = []
  let out = all
  /** the places where something begins or ends; `to`: what of the source from there on goes */
  const cuts: { at: number; from: number; ends: boolean; then?: () => void; to?: number }[] = []
  const strays = root.strays ?? []
  const ended = new Set<LElement>()
  /** writes the end tags that the node, and what it ends with, does not have */
  const end = (n: LNode | undefined, away = false) => {
    for (; n?.nodeType === 1 && unended(n as LElement, file, away); n = n.childNodes[n.childNodes.length - 1] as LNode) {
      const el = n as LElement
      // (a row without a start tag needs no end)
      if (!ended.has(el) && el.inner > el.from) cuts.push({ at: el.to, from: el.from, ends: true, then: () => void out.push(`</${w.name(el.tagName.toLowerCase())}>`) })
      ended.add(el)
    }
  }
  for (const [table, { parts, prev }] of tables) {
    const before: Out = []
    cuts.push({ at: table.from, from: table.from, ends: false, then: () => void out.push(before) })
    end(table, away)
    // (a paragraph, or a table, that ends where this one begins would take in what is put between)
    if (parts.length && prev && endOf(prev) === table.from) end(prev)
    for (const part of parts) {
      end(part)
      const at = part.nodeType === 3 ? (part as LText).segs : [(part as LElement).from, (part as LElement).to]
      for (let k = 0; k < at.length; k += 2) {
        if (at[k] < table.from) continue
        let around = out
        cuts.push({ at: at[k], from: at[k], ends: false, then: () => void ([around, out] = [out, before]) }, { at: at[k + 1], from: at[k], ends: true, then: () => void (out = around) })
        // (an end tag that ends nothing in the table would end something outside of it)
        for (let n = 2 * atLeast(strays.length / 2, (i) => strays[2 * i] >= at[k]); strays[n] < at[k + 1]; n += 2) cuts.push({ at: strays[n], from: strays[n], ends: false, to: strays[n + 1] })
      }
    }
  }
  // (at one place what ends before what begins, the innermost first)
  cuts.sort((x, y) => x.at - y.at || +y.ends - +x.ends || (x.ends ? y.from - x.from : 0))
  let at = 0
  for (const x of cuts) {
    out.push(src.slice(at, x.at))
    at = Math.max(at, x.to ?? x.at)
    x.then?.()
  }
  out.push(src.slice(at))
  return flat(all)
}

// ---------------------------------------------------------------- tables

type DocCell = Table['rows'][number]['cells'][number]

/** the paragraphs of a cell, of a table in it too */
function cellParas(cell: DocCell): Paragraph[] {
  return cell.blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap(cellParas)) : []))
}

/**
 * Which of the file's each of the document's is: the one most of its paragraphs are from (`from` gives those), in
 * order; between two that are found, as many without a sign of theirs are paired in turn.
 */
function pair(count: number, from: (k: number) => number[], files: number): Int32Array {
  const found = Array.from({ length: count }, (_, k) => {
    const n = new Map<number, number>()
    for (const i of from(k)) n.set(i, (n.get(i) ?? 0) + 1)
    let best = -1
    let most = 0
    for (const [i, c] of n) if (c > most) [best, most] = [i, c]
    return best
  })
  const at = [...found.keys()].filter((k) => found[k] >= 0)
  const order = rising(at.map((k) => found[k]))
  const out = new Int32Array(count).fill(-1)
  at.forEach((k, n) => order[n] && (out[k] = found[k]))
  for (let k = 0, after = -1; k < count; k++) {
    if (out[k] >= 0) {
      after = out[k]
      continue
    }
    let end = k
    while (end < count && out[end] < 0) end++
    const gap = (end < count ? out[end] : files) - after - 1
    if (gap === end - k) for (let x = 0; x < gap; x++) out[k + x] = after + 1 + x
    k = end - 1
  }
  return out
}

/**
 * The source of a table that moves, with the changes made in it, and the changes that are not its own. Its caption is
 * left out: in the document that is a paragraph of its own, written wherever it now is.
 */
function moved(file: File, el: LElement, splices: Splice[]): [string, Splice[]] {
  const inside = (x: Splice) => x.from >= el.from && x.to <= el.to
  const caption = el.childNodes.find((c): c is LElement => c.nodeType === 1 && (c as LElement).tagName === 'CAPTION')
  const own = splices.filter((x) => inside(x) && !(caption && x.from >= caption.from && x.to <= caption.to))
  if (caption) own.push({ from: caption.from, to: caption.to, text: '', rank: 0 })
  const shifted = own.map((x) => ({ ...x, from: x.from - el.from, to: x.to - el.from }))
  return [spliced(file.src.slice(el.from, el.to), shifted) + (unended(el, file, false) ? `</${new Writer(file).name('table')}>` : ''), splices.filter((x) => !inside(x))]
}

/** the start tag of an element of the file to make one like it by, its spans as `cell` has them */
function cellTag(w: Writer, like: LElement | undefined, cell: DocCell): string {
  const spans = `${cell.colSpan > 1 ? ` colspan="${cell.colSpan}"` : ''}${cell.rowSpan > 1 ? ` rowspan="${cell.rowSpan}"` : ''}`
  const tag = like ? w.without(like, 'colspan', 'rowspan') : `<${w.name('td')}>`
  // (a slash that ends a value without quotes is the value's)
  return tag.replace(/(?:(?<=["'\s])\/)?>$/, `${spans}>`)
}

/**
 * The paragraphs of the document by the box of the file they stand in, and the changes of the rows and cells of its
 * tables themselves.
 */
function align(file: File, blocks: Block[], images: Map<string, string>, table: MadeTable): { boxes: Map<Box, DocPara[]>; whole: DocPara[]; structure: Splice[]; dropped: [number, number][]; out: Set<number> } {
  const { src } = file
  const boxes = new Map<Box, DocPara[]>()
  const structure: Splice[] = []
  const w = new Writer(file)
  /** where each paragraph of a table of the file is: table, row, cell */
  const where = new Map<number, [number, number, number]>()
  file.tables.forEach((t, n) =>
    t.rows.forEach((row, r) => row.forEach((cell, c) => inOrder(cell.box.paras).forEach((f) => where.set(f.pid, [n, r, c])))),
  )
  // a paragraph only the layout of a table has, and nothing was typed into
  const shows = (p: Paragraph) => p.pid === undefined || !file.layout.has(p.pid) || p.runs.some((r) => (r.t === 'text' ? !!r.text : true))
  const taken = new Set<FileTable>()
  /** the lines that are rows of a table inside a cell: no element can be put among those */
  const lines = new Set(file.boxes.flatMap((box) => box.paras).filter((f) => /^(?:TR|TABLE|TBODY|THEAD|TFOOT)$/.test(f.el.tagName) && !f.table).map((f) => f.pid))
  const joined = (docs: DocPara[]) => {
    if (!lines.size) return docs
    const out: DocPara[] = []
    for (const d of docs) {
      const last = out[out.length - 1]
      // (split by Enter: written as a line break where it was split, and said, as it is one line there)
      if (last && !d.table && lines.has(last.pid) && !lines.has(d.pid) && d.from === last.pid) {
        const look = last.unit.chars.at(-1)?.look ?? NO_LOOK
        last.unit.chars.push(charOf(look)('\n'))
        for (const c of d.unit.chars) last.unit.chars.push(c)
      } else out.push(d)
    }
    return out
  }
  const ids = owners(blocks, file.pictures, images)
  const list = (bs: Block[]) => joined(docParas(bs.filter((b) => b.t !== 'p' || shows(b)), images, place, [], ids))
  const indent = (at: number) => {
    let k = at
    while (k > 0 && (src[k - 1] === ' ' || src[k - 1] === '\t')) k--
    return k === 0 || src[k - 1] === '\n' || src[k - 1] === '\r' ? file.eol + src.slice(k, at) : ''
  }
  /** of the rows and cells taken out, those of a table that lost a row or a column: not ones a merge took in */
  const dropped: [number, number][] = []
  /** and the rows and cells themselves, whichever way */
  const out = new Set<number>()
  const remove = (el: LElement, deleted: boolean, text = '') => {
    if (deleted) dropped.push([el.from, el.to])
    out.add(el.from)
    let from = el.from
    while (from > 0 && ' \t'.includes(src[from - 1])) from--
    if (src[from - 1] === '\n') from -= src[from - 2] === '\r' ? 2 : 1
    else from = el.from
    let to = el.to
    while (to > el.from && ' \t\r\n'.includes(src[to - 1])) to--
    structure.push({ from, to, text, rank: 0 })
  }
  /** elements put after `prev`, else before `next` */
  const insert = (prev: LElement | undefined, next: LElement | undefined, html: string) => {
    if (prev) {
      let at = prev.to
      while (at > prev.from && ' \t\r\n'.includes(src[at - 1])) at--
      structure.push({ from: at, to: at, text: indent(prev.from) + html, rank: 1 })
    } else if (next) structure.push({ from: next.from, to: next.from, text: html + indent(next.from), rank: -1 })
  }
  /** a cell made in the editor, or typed into where the file had none */
  const newCell = (cell: DocCell, like: LElement | undefined) => {
    const paras = docParas(cell.blocks, images, undefined, [], ids)
    const start = cellTag(w, like, cell)
    const at = placeOf(element('TD', start.slice(3, -1), 0, 0), like ? placeAround(like) : NOWHERE)
    const inner = paras.map((d) => {
      const base = like ? ctxOf(like) : {}
      if (d.table) return table(without(d.table, base), at.rtl)
      const leaves: Leaf[] = d.unit.chars.map((c) => ({ t: c.t, s: -1, e: -1, raw: w.char(c, false), chain: c.math ? [] : c.img ? w.linkChain([], c.look.href) : w.chain(base, [[]], c.look, 0) }))
      const html = w.write(leaves, -1) || (paras.length > 1 ? `<${w.name('br')}>` : '')
      const p = w.placed(element('P', '', 0, 0), `<${w.name('p')}>`, d.unit, at)
      // (a line of the cell itself, where nothing is to be said of it)
      return paras.length > 1 || (html && p.length > 3) ? `${p}${html}</${w.name('p')}>` : html
    })
    return `${start}${inner.join('')}</${w.name(like?.tagName.toLowerCase() ?? 'td')}>`
  }
  const merge = (t: Table, ft: FileTable) => {
    const found = (id: number | undefined) => {
      const at = id === undefined ? undefined : where.get(id)
      return at && file.tables[at[0]] === ft ? at : undefined
    }
    // (a paragraph made like another, as in a new row, names it in `from`: that says where it stands only when no
    // other stands there by its own id)
    const own = new Set<string>()
    for (const row of t.rows) for (const c of row.cells) for (const p of cellParas(c)) {
      const at = found(p.pid)
      if (at) own.add(`${at[1]}`).add(`${at[1]}.${at[2]}`)
    }
    const hit = (cell: DocCell, taken: (at: [number, number, number]) => boolean) => cellParas(cell).flatMap((p) => {
      const mine = found(p.pid)
      const at = mine ?? found(p.from)
      return at && (mine || !taken(at)) ? [at] : []
    })
    const rows = pair(t.rows.length, (r) => t.rows[r].cells.flatMap((c) => hit(c, (at) => own.has(`${at[1]}`)).map((at) => at[1])), ft.rows.length)
    const kept = new Set(rows)
    const width = (rows: { colSpan: number; rowSpan: number }[][]) => Math.max(0, ...rows.map((r) => r.reduce((n, c) => n + c.colSpan, 0)))
    const smaller = t.rows.length < ft.rows.length || width(t.rows.map((r) => r.cells)) < width(ft.rows)
    ft.rows.forEach((row, r) => !kept.has(r) && row.length && remove(row[0].el.parent!, smaller))
    let prev: LElement | undefined
    /** the last row put in each part of the table, and the cells whose span is cut at the end of theirs: one put below them would be theirs */
    const put = new Map<LElement, number>()
    const cut: (() => void)[] = []
    const had = rowsHad(ft.rows)
    t.rows.forEach((row, r) => {
      const fr = rows[r] >= 0 ? ft.rows[rows[r]] : undefined
      if (!fr) {
        // (a row of the layout alone is none of the file's)
        if (row.cells.every((c) => cellParas(c).every((p) => !shows(p)))) return
        // (like the row before it: a row after the head's is one of the body)
        const before = rows.slice(0, r).reverse().find((x) => x >= 0)
        const next = ft.rows.slice(rows.slice(r).find((x) => x >= 0) ?? ft.rows.length).find((x) => x.length)
        const prior = before !== undefined && ft.rows[before].length ? ft.rows[before] : undefined
        // (made from a row of the part that follows, as one put above the first of the body: it goes there)
        const from = row.cells.flatMap(cellParas).map((p) => found(p.from)).find((at) => at)
        const below = !!(next && from && ft.rows[from[1]] === next && prior && prior[0].el.parent!.parent !== next[0].el.parent!.parent)
        const like = (below ? next : prior) ?? ft.rows.find((x) => x.length)
        const tr = like?.[0].el.parent
        const cells = row.cells.map((c, k) => newCell(c, like?.[Math.min(k, like.length - 1)]?.el)).join('')
        const html = `${tr ? w.without(tr) : `<${w.name('tr')}>`}${cells}</${w.name('tr')}>`
        const after = below ? undefined : prev
        if (prev || next) insert(after, next?.[0].el.parent, html)
        if (prev || next) put.set((after ?? next![0].el.parent!).parent!, r)
        return
      }
      const cells = pair(row.cells.length, (c) => hit(row.cells[c], (at) => own.has(`${at[1]}.${at[2]}`)).filter((at) => at[1] === rows[r]).map((at) => at[2]), fr.length)
      const stay = new Set(cells)
      // (a row that the file does not write is there only as long as a cell of it is)
      const tr = fr[0]?.el.parent
      const bare = tr?.inner === tr?.from && cells.every((x) => x < 0) ? `<${w.name('tr')}></${w.name('tr')}>` : ''
      fr.forEach((cell, c) => !stay.has(c) && remove(cell.el, smaller, c ? '' : bare))
      let before: LElement | undefined
      row.cells.forEach((cell, c) => {
        const fc = cells[c] >= 0 ? fr[cells[c]] : undefined
        if (!fc) {
          if (cellParas(cell).every((p) => !shows(p))) return
          const next = fr[cells.slice(c).find((x) => x >= 0) ?? fr.length]
          insert(before, next?.el, newCell(cell, (fr[Math.min(c, fr.length - 1)] ?? fr[0])?.el))
          return
        }
        before = fc.el
        const spans = () => {
          const now = cellTag(w, fc.el, cell)
          const at = fc.el.tagName.length + 1
          structure.push({ from: fc.el.from + at, to: fc.el.inner, text: now.slice(at), rank: 0 })
        }
        // (a span the grid has no rows or columns for is cut in the document: only a span that changed is written)
        const down = had.get(fc)!
        if (cell.colSpan !== fc.colSpan || cell.rowSpan !== down) spans()
        else if (Number(fc.el.getAttribute('rowspan')) > down) cut.push(() => (put.get(tr!.parent!) ?? 0) > r && spans())
        boxes.set(fc.box, list(cell.blocks))
      })
      prev = fr[0]?.el.parent ?? prev
    })
    for (const say of cut) say()
  }
  /** a table of the document among the paragraphs `out` */
  /** the tables the file does not have: written as a download writes them */
  const made = new Set<Table>()
  const place = (t: Table, out: DocPara[]) => {
    const n = new Map<FileTable, number>()
    for (const row of t.rows) for (const c of row.cells) for (const p of cellParas(c)) {
      const at = where.get(p.pid ?? 0)
      if (at) n.set(file.tables[at[0]], (n.get(file.tables[at[0]]) ?? 0) + 1)
    }
    const ft = [...n].filter(([x]) => !taken.has(x)).sort((a, b) => b[1] - a[1])[0]?.[0]
    if (!ft) made.add(t)
    if (!ft) return void out.push({ unit: { h: 0, list: 0, lv: 0, al: '', ind: 0, rtl: false, chars: [] }, pid: 0, table: t })
    taken.add(ft)
    out.push({ unit: tableUnit(-ft.pid - 1), pid: ft.pid, moves: ft.el, source: '' })
    merge(t, ft)
  }
  const top = list(blocks)
  // (a file that shows nothing opens as one empty paragraph, which is none of its own)
  boxes.set(file.boxes[0], file.paras.length || top.length > 1 ? top : top.filter((d) => d.table || d.unit.chars.length))
  // a paragraph that now stands in another box, as in a merged cell, and reads as it did: its source goes along
  const had = new Map<number, [Box, FilePara]>()
  for (const box of file.boxes) for (const f of box.paras) if (!f.table && !f.atom) had.set(f.pid, [box, f])
  for (const [box, docs] of boxes) {
    const here = new Set(box.paras.map((f) => f.pid))
    for (const d of docs) {
      const was = here.has(d.pid) || d.table ? undefined : had.get(d.pid)
      if (!was || unitKey(was[1].unit) !== unitKey(d.unit)) continue
      const f = was[1]
      if (f.unit.list) continue
      d.source = f.own ? src.slice(f.el.from, f.el.to) : `<${w.name('p')}>${f.enter.map((el) => w.without(el)).join('')}${src.slice(f.cs, f.ce)}${w.write([], -1, { enter: f.exit, exit: [] })}</${w.name('p')}>`
    }
  }
  const whole: DocPara[] = []
  docParas(blocks, images, (t, out) => t.rows.forEach((r) => r.cells.forEach((c) => {
    if (!made.has(t)) return void docParas(c.blocks, images, undefined, out, ids)
    // (the paragraphs of a cell of such a table that run the same way are its lines, and read as one paragraph)
    const ps = docParas(c.blocks, images, undefined, [], ids)
    ps.forEach((d, k) => {
      const last = out[out.length - 1]
      if (!k || d.table || last.table || last.unit.rtl !== d.unit.rtl) return void out.push(d)
      for (const x of [charOf(last.unit.chars.at(-1)?.look ?? NO_LOOK)('\n'), ...d.unit.chars]) last.unit.chars.push(x)
    })
  })), whole, ids)
  // (the paragraphs named for writing anew are those the boxes hold)
  const held = new Map<Paragraph, DocPara>()
  for (const docs of boxes.values()) for (const d of docs) if (d.p) held.set(d.p, d)
  return { boxes, whole: whole.map((d) => (d.p && held.get(d.p)) || d), structure, dropped, out }
}

/** says of a text written what of the file's it does not have that it should (see htmlkept.ts) */
function keptCheck(file: File, doc: DocPara[], dropped: [number, number][], out: Set<number>, moved: Set<DocPara>): (text: string, written: LElement) => string[] {
  const alive = new Set<number>()
  const items = new Set<number>()
  const links = new Set<string>()
  const pictures = new Set<number>()
  for (const d of doc) {
    alive.add(d.pid)
    // (a list all of whose items were set in or out of it goes, as one none of whose items is one any more)
    if (d.unit.list && !moved.has(d)) items.add(d.pid)
    for (const c of d.unit.chars) {
      if (c.look.href) links.add(c.look.href)
      if (c.img?.id) pictures.add(file.pictures.get(c.img.id)!.el.from)
    }
  }
  const paras: KeptPara[] = []
  for (const box of file.boxes) for (const f of box.paras) if (!f.table) paras.push({ el: f.el, alive: alive.has(f.pid), item: items.has(f.pid) })
  // rows and columns deleted, and tables none of whose text is left
  const removed = [...dropped]
  for (const t of file.tables) if (!t.rows.some((row) => row.some((c) => inOrder(c.box.paras).some((f) => alive.has(f.pid))))) removed.push([t.el.from, t.el.to])
  return (text, written) => missing(file.src, file.root, text, written, paras, removed, out, links, pictures)
}

/** a table made in the editor as HTML; `rtl`: it stands where text runs right to left */
export type MadeTable = (t: Table, rtl?: boolean) => string

export interface SavedHtml {
  text: string
  /** the first words of the paragraphs the file does not read back as the document shows them */
  lost: string[]
}

/** the first words of the paragraphs `unsaved` names (see htmlcheck.ts) */
export const firstWords = (paras: Paragraph[]): string[] => paras.map((p) => words(docParas([p], new Map())[0].unit) || '¶')

/**
 * The text of the HTML file `source` after the document it opened as was edited into `blocks`. `images`: the document's
 * pictures by the part that holds them, as data: URLs; `table`: the elements of a table made in the editor. `opened`:
 * the document `source` opens as, which tells its pictures in `blocks` (without it, a picture changed is written anew).
 * `inOrder`: the tables that the edits come to were put in order (see `ordered`).
 */
export function mergeSource(source: string, blocks: Block[], table: MadeTable, images: Map<string, string> = new Map(), opened: Block[] = [], away = false, inOrder = false): SavedHtml {
  const file = readFile(source, away)
  file.pictures = filePictures(file.boxes, file.from, opened)
  const { boxes, whole, structure, dropped, out } = align(file, blocks, images, table)
  // (of Markdown, where an `<hr>` is a paragraph with a line under it: one that is new)
  if (away) for (const [box, docs] of boxes) {
    const has = new Set(box.paras.map((f) => f.pid))
    for (const d of docs) if (d.p?.ps.bBottom && !d.unit.chars.length && !has.has(d.pid)) d.source = `<${file.upper ? 'HR' : 'hr'}>`
  }
  const all = new Set<DocPara>()
  // (the items that were set in or out: nothing else may be changed)
  const levels = new Set<DocPara>()
  const deep = new Map(file.boxes.flatMap((box) => box.paras.map((f) => [f.pid, f.unit.lv])))
  for (const d of whole) if (d.unit.list && (deep.get(d.pid) ?? 0) !== d.unit.lv) levels.add(d)
  const loose = inOrder ? new Map<LElement, Loose>() : looseTables(file, away)
  let come = loose
  let asItStands = false
  const save = () => {
    let splices: Splice[] = [...structure]
    const touched = new Set<DocPara>()
    const edit = (box: Box, doc: DocPara[], placed?: (p: Plan) => void) => {
      const w = new Writer({ ...file, paras: box.paras, body: box.el ?? file.body })
      const p = plan(w.file, doc)
      placed?.(p)
      const edits = new Edits(w, doc, p, all, table, asItStands)
      edits.run()
      for (const x of edits.splices) splices.push(x)
      for (const j of edits.anew) touched.add(doc[j])
    }
    const [page, ...cells] = file.boxes
    // the cells first: what was changed in a table that stands elsewhere now goes with it
    for (const cell of cells) if (boxes.has(cell)) edit(cell, boxes.get(cell)!)
    edit(page, boxes.get(page)!, (p) =>
      boxes.get(page)!.forEach((d, j) => {
        if (d.moves && !p.kept[j]) [d.source, splices] = moved(file, d.moves, splices)
      }),
    )
    const text = spliced(source, splices)
    come = reached(source, loose, splices)
    return text === source && !levels.size ? text : levelled(text, whole, new Set([...touched, ...levels]), away)
  }
  let text = save()
  if (text === source) return { text, lost: [] }
  if (come.size) return mergeSource(ordered(file, come, away), blocks, table, images, opened, away, true)
  const gone = keptCheck(file, whole, dropped, out, levels)
  let { bad, extra, root } = wrong(text, whole, away)
  let lost = gone(text, root)
  if (bad.length) {
    // those are written from the document, inside the element they stand in
    for (const d of bad) all.add(d)
    const again = save()
    const still = wrong(again, whole, away)
    const without = still.bad.length < bad.length ? gone(again, still.root) : undefined
    if (without && without.length <= lost.length) [text, bad, extra, lost] = [again, still.bad, still.extra, without]
    else all.clear()
  }
  if (lost.length) {
    // something of the file would go: the elements are left as they are
    asItStands = true
    const again = save()
    const still = wrong(again, whole, away)
    const without = gone(again, still.root)
    if (without.length < lost.length) {
      ;[text, bad, extra, lost] = [again, still.bad, still.extra, without]
    }
  }
  const said = bad.map((d) => words(d.unit))
  if (!said.length) said.push(...extra.map((u) => words(u)))
  return { text, lost: [...said, ...lost] }
}
