/**
 * HTML → paragraphs of formatted runs: clipboard HTML (main thread, parsed by the browser's DOMParser) and HTML files
 * (also in the worker, where a small DOM-free parser reads them).
 */
import { awayWords, cleanAddress, cleanAlt, outsidePicture, refusedAddress, webAddress } from './docx/away'
import { markerNumber } from './docx/list-starts'
import { readOwnPara, type OwnPara } from './docx/own-para'
import type { ImportPara } from './convert'
import type { Inline, RunSet, RunStyle, TexMath } from './docx/types'
import { namedColor } from './color'
import { dict } from './dict'
import { cssFont } from './fonts'
import { safeHref } from './url'
import { titleMarks } from './markdown/titles'
import { dataPicture } from './htmlimport'
import { namedEntity } from './entities'
import { mathmlTex } from './math/mathml-tex'
import { functionColor, hiddenBy, NOWHERE, placeOf, rulesFor, runsLeft, type Align, type Place } from './htmlcss'
import { quoteMarks } from './htmlquotes'

/** elements inside one another, at most (as in browsers); the code that reads the tree walks it by calling itself */
const MAX_HTML_DEPTH = 512

export interface PastedPara {
  runs: Inline[]
  heading?: number
  list?: 'bullet' | 'number'
  /** nesting of the list item (0: first level), when deeper */
  level?: number
  /** the first item of a numbered list: the number it has (`<ol start>`, else 1); a further one that says its own (`<li value>`) */
  start?: number
  /** an item of a numbered list: the kind of its number, where the page says it (`lowerRoman`: a `w:numFmt`) */
  fmt?: string
  /** of a paste, an item of a bulleted list: the mark the page or Word says it has (none said: the one of its depth) */
  mark?: 'disc' | 'circle' | 'square'
  /** of a paste, an item of a list that counts down (`<ol reversed>`): its number */
  down?: number
  /** of a paste: the list item the paragraph is a further one of (`<li><p>a</p><p>b</p></li>`): it stands under the item's text, and has no number */
  under?: PastedPara
  /** the `<ul>` / `<ol>` the item is one of: the same object for every item of a list, so a numbered one goes on counting after what stands between two of them */
  listId?: object
  /** `rich` only: a table, in place of a paragraph (`runs` is empty) */
  table?: PastedCell[][]
  /** `rich` only: the caption of the table after it */
  caption?: boolean
  /** the table has lines between its cells (a `border` attribute or style) */
  border?: boolean
  /** the widths its columns are given (a paste's: `Read.cells`) */
  cols?: PastedWidth[]
  /** a file read with where its text is (`Read`): the element that made the paragraph, when one did */
  el?: LElement
  /** a file only: where the paragraph stands */
  place?: Place
  /** of a paste, a mail or HTML in a document: how its lines are aligned, where the page says it (a file's: `place`) */
  align?: Align
  /** whether it runs right to left, where the page says it */
  bidi?: boolean
  /** a paragraph that is not read from text: a diagram's drawing (see `htmlParas`) */
  atom?: ImportPara
  /** the `<br>` of a file that ends the block it stands in, left out of the runs */
  br?: LElement
  /** an empty line of the text (`<p><br></p>`), not a block with nothing in it: the look its line has. Of a cell of a file: the look the cell gives its text */
  blank?: RunSet
  /** a paste: what our own clipboard says of the paragraph (see docx/own-para.ts) */
  own?: OwnPara
}

/** what the save of a file needs of a reading (see plainmerge.ts): the node of the source each run is read from */
export interface Read {
  from?: Map<Inline, LNode>
  /** an element read as a whole, in place of what it holds: its paragraphs, or null to read it as usual */
  special?: (el: LElement) => PastedPara[] | null
  /** set by the reading: what of the page is not shown, and where the table cell being read stands */
  hidden?: (el: HElement) => boolean | 'unseen'
  place?: Place
  /** a mail's: whether the message carries a picture of this address (`cid:…`), which then comes out with it as `target` */
  picture?: (src: string) => boolean
  /** a paste's: see `Pictures` */
  outside?: Pictures
  /** of HTML in a Markdown file: a picture that is only an address is a box with its words, as one Markdown names (see docx/away.ts) */
  away?: boolean
  /** a paste's, whose tables are made as tables: a cell has its background itself, not its text, and the columns their widths */
  cells?: boolean
  /** how the page aligns the text of the table cell being read (a file's: `place`) */
  align?: Align
  /** whether that text runs right to left (a file's: `place`) */
  bidi?: boolean
  /** a mail's or that of HTML in a document, which has a doctype: a table goes on as the text around it is aligned */
  standard?: boolean
  /** told of what was read otherwise before revision 165 of the operations (see `LElement.misnested`) */
  anew?: () => void
}

/** pictures of a paste that are only an address: nothing is fetched */
export interface Pictures {
  /** the document can name a picture by its address (a Markdown file): it is one. Else it is its alternative text, a link to it */
  named: boolean
  /** counts the ones left out: they show something, and have no such text */
  left: number
}

/** the width of a column of a pasted table: in points, or the part of the table; neither: none is given */
export interface PastedWidth {
  pt?: number
  part?: number
}

/** a cell of a pasted table, with the paragraphs it holds */
export interface PastedCell {
  /** a file's: the `<td>` or `<th>` */
  el?: LElement
  colSpan: number
  rowSpan: number
  paras: PastedPara[]
  /** background color, '#rrggbb' (`bgcolor`, `background-color`) */
  fill?: string
}

/** `rich` only: pictures are runs with the data: URL as `target` (size 0 when the HTML gives none) */
const DATA_IMG = /^data:image\/(?:png|jpe?g|gif|webp|bmp|svg\+xml)[;,]/i
export const MAX_IMG = 25_000_000

type StyleKey = 'fontWeight' | 'fontStyle' | 'textDecoration' | 'textDecorationLine' | 'color' | 'backgroundColor' | 'fontSize' | 'fontFamily' | 'verticalAlign' | 'width' | 'height' | 'whiteSpace' | 'whiteSpaceCollapse' | 'direction' | 'textAlign' | 'listStyleType' | 'listStyle'
type HStyle = Partial<Record<StyleKey, string>>

/** What the conversion reads of a node: a DOM node, or one of the light parser's */
export interface HNode {
  readonly nodeType: number
  readonly textContent: string | null
  readonly childNodes: ArrayLike<HNode>
}
export interface HElement extends HNode {
  readonly tagName: string
  readonly style: HStyle
  getAttribute(name: string): string | null
}

/** `hidden`: inside an element that is not shown (its pictures say nothing). `box`: the background of the box the text is in, which is not the text's (`layout`): given to text too light to read without it. `pre`: of a paste, its white space counts (`<pre>`, `white-space`). `look`: of a paste, how an element looks by its page's style sheet too (`pastedLook`). `page`: the size the page gives the text, in points, which `em` and `%` are of (`sz` is what the text is given here). `beside`: of raised and lowered text, the size of the text it stands beside */
export type Ctx = RunStyle & { page?: number; beside?: number; href?: string; fontName?: string; box?: string; mk?: string; paste?: boolean; hidden?: boolean; pre?: boolean; look?: (el: HElement) => HStyle }

export const BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'TR', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'HEADER', 'FOOTER', 'UL', 'OL', 'TABLE', 'TBODY', 'THEAD', 'TFOOT', 'CAPTION', 'DL', 'DT', 'DD', 'FIGURE', 'FIGCAPTION', 'FORM', 'FIELDSET', 'DETAILS', 'SUMMARY', 'MAIN', 'NAV', 'ASIDE', 'ADDRESS', 'CENTER', 'HR'])
/** the block elements that are a paragraph even when they hold nothing; any other is one only for the text it holds */
const OWN_PARA = /^(?:P|LI|H[1-6]|PRE|TR|DT|DD)$/
/** of them, those that are a block in a paste or a mail: there each but a list and the rows of a table is a paragraph */
const PASTED_BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'TR', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'HEADER', 'FOOTER', 'UL', 'OL', 'TABLE', 'TBODY', 'THEAD', 'DL', 'DT', 'DD', 'FIGURE'])
const ROWS = /^(?:TABLE|TBODY|THEAD)$/
/** what holds the rows or the cells of a table */
export const GRID = /^(?:TABLE|TBODY|THEAD|TFOOT|TR)$/
/** the white space a browser shows as one space: a no-break space is not of it */
export const SPACES = /[ \t\r\n\f]+/g
/** elements that end the paragraph before them and the one in them, and are none themselves (`rich`) */
const PARTS = new Set(['CENTER', 'NAV', 'ASIDE', 'MAIN', 'ADDRESS', 'FORM', 'FIELDSET', 'DETAILS', 'HR', 'BODY', 'HTML'])
/** of a paste and a mail: these too */
const PASTED_PARTS = new Set([...PARTS, 'FIGCAPTION', 'SUMMARY', 'LEGEND', 'CAPTION'])
/**
 * Boxes of a paste: a paragraph only for the text that is directly in them, or for an empty line. One that starts where
 * nothing is written yet goes on with the paragraph there (that of a list item, a heading), as `<p>` does.
 */
const PASTED_BOX = /^(?:DIV|BLOCKQUOTE|SECTION|ARTICLE|HEADER|FOOTER|FIGURE|DL|DT|DD)$/
/** of a paste: first in a list item, it is the item's text too, which is a heading then (`<li><h3>`), as it shows */
const ITEM_HEAD = /^(?:H[1-6]|PRE)$/
/** how such an element says that it is part of the sentence it is in */
const INLINE = /^(?:inline|contents)/i
const SKIP = new Set(['SCRIPT', 'STYLE', 'HEAD', 'TITLE', 'META', 'LINK', 'NOSCRIPT', 'TEMPLATE'])
/** what of HTML in a Markdown file is not shown besides: frames and fields of a form (GitHub shows none of them) */
const FRAMED = new Set(['TEXTAREA', 'SELECT', 'IFRAME', 'XMP', 'NOEMBED', 'NOFRAMES', 'OBJECT', 'EMBED', 'BUTTON'])
/**
 * A paragraph or `div`, first in a list item, holds the item's own text (`<li><p>`): no paragraph of its own. Not a
 * heading: the item would be a heading and a list item at once, and a web page written from it keeps only the item.
 */
const ITEM_TEXT = /^(?:P|DIV)$/
/** of a file: any other box that is not a paragraph of its own does too */
const ITEM_BOX = /^(?:P|DIV|CENTER|SECTION|ARTICLE|MAIN|NAV|ASIDE|HEADER|FOOTER|ADDRESS|FORM|FIELDSET|DETAILS|SUMMARY|FIGURE|FIGCAPTION)$/

/**
 * Whether the white space in an element of a paste counts. (A table starts anew: so it is in a page of no doctype, as
 * what the clipboard holds is. `pre-line` keeps the line breaks alone, and is read as before: as `normal`.)
 */
function keepsSpace(el: HElement, base: boolean | undefined): boolean | undefined {
  const said = el.style.whiteSpaceCollapse || el.style.whiteSpace || ''
  if (/^(?:pre|pre-wrap|break-spaces|preserve)(?:\s|$)/i.test(said)) return true
  if (/^(?:normal|nowrap|pre-line|initial|collapse|preserve-breaks|preserve-spaces)(?:\s|$)/i.test(said)) return false
  return el.tagName === 'PRE' ? true : el.tagName === 'TABLE' ? false : base
}

/** what stands in the text for a tab in what Word copies: spaces, or the line it is filled with (a table of contents) */
const TAB_FILL = /^[\s\u00a0._\u00b7-]*$/

/** how many tabs an element of Word's stands for (`mso-tab-count:1 dotted`) */
function msoTabs(el: HElement, css: string): number {
  const m = /(?:^|;)\s*mso-tab-count:\s*(\d{1,2})(?!\d)/i.exec(css)
  return m && TAB_FILL.test(textOf(el)) ? Number(m[1]) : 0
}

/** a color of CSS as '#rrggbb', a name too (`yellow`); undefined for what is none (`inherit`) or shows nothing (`transparent`) */
export function hex(color: string | null | undefined): string | undefined {
  if (!color) return undefined
  const c = color.trim().toLowerCase()
  if (/^#[0-9a-f]{6}(?:ff)?$/.test(c)) return c.slice(0, 7)
  if (/^#[0-9a-f]{3}f?$/.test(c)) return '#' + [...c.slice(1, 4)].map((x) => x + x).join('')
  return namedColor(c) ?? functionColor(c)
}

/** the color in an attribute (`bgcolor`, `color` of a `<font>`), which old pages write without its `#` too */
const attrHex = (v: string | null): string | undefined => hex(v) ?? (/^\s*[0-9a-f]{6}\s*$/i.test(v ?? '') ? '#' + v!.trim().toLowerCase() : undefined)

/** what a paste's style sheet can say of an element's look */
const LOOK = ['fontWeight', 'fontStyle', 'textDecoration', 'textDecorationLine', 'color', 'backgroundColor', 'fontSize', 'fontFamily', 'verticalAlign', 'direction', 'textAlign'] as const

/** the color in a `background`, which can say more; one without a color takes away what was there */
function backgroundOf(css: string): string {
  const said = css.replace(/url\((?:"[^"]*"|'[^']*'|[^()"']*)\)/gi, ' ')
  // (a whole word: not the end of `var(--red)`)
  return said.match(/#[0-9a-f]+\b|(?:rgb|hsl)a?\([^()]*\)|(?<![\w-])[a-z]+(?![\w(-])/gi)?.find((c) => c[0] === '#' || c.includes('(') || namedColor(c)) ?? 'transparent'
}

/** declarations as an element's look; `background` as the color in it */
function lookOf(st: HStyle): HStyle {
  const out: HStyle = {}
  for (const k of LOOK) if (st[k]) out[k] = st[k]
  const { background } = st as { background?: string }
  if (background && !out.backgroundColor) out.backgroundColor = backgroundOf(background)
  const type = st.listStyleType || st.listStyle
  if (type) out.listStyleType = type
  return out
}

/**
 * What an element of a paste looks like by its `style` and by the page's `<style>`, as Excel and Word write it
 * (`.xl65`). Not taken from the style sheet:
 *  - what Word says of its normal text (`MsoNormal`), which it repeats in every paragraph style: that text looks as the
 *    text of the document it is pasted into
 *  - the look of a heading: the document's heading style gives it
 */
function pastedLook(page: HNode): (el: HElement) => HStyle {
  const sheets = styleSheets(page)
  const rules = rulesFor(sheets)
  const read = new Map<string, HStyle>()
  const said = (body: string) => {
    let st = read.get(body)
    if (!st) read.set(body, (st = lookOf(parseStyle(body))))
    return st
  }
  const sheet = (el: { tagName: string; getAttribute(name: string): string | null }): HStyle => Object.assign({}, ...rules!(el).map(said))
  const normal = rules && sheets.some((css) => css.includes('.MsoNormal')) ? sheet({ tagName: 'P', getAttribute: (n) => (n === 'class' ? 'MsoNormal' : null) }) : undefined
  const seen = new WeakMap<HElement, HStyle>()
  return (el) => {
    let out = seen.get(el)
    if (out) return out
    out = rules ? sheet(el) : {}
    if (/^H[1-6]$/.test(el.tagName)) out = { textAlign: out.textAlign, direction: out.direction }
    else if (normal) for (const k of LOOK) if (out[k] === normal[k]) delete out[k]
    Object.assign(out, lookOf(el.style))
    seen.set(el, out)
    return out
  }
}

/** which way an element of a paste or a mail says its text runs (a file's: `place`); an explicit ltr ends an inherited rtl */
const bidiOf = (el: HElement, look = el.style): boolean | undefined => runsLeft(look.direction, el.getAttribute('dir'))

/** how an element of a paste or a mail aligns the text in it, which runs right to left when `bidi` says so: '' as it comes, undefined when it does not say */
function alignIn(el: HElement, look: HStyle, standard?: boolean, bidi?: boolean): Align | '' | undefined {
  const attr = el.tagName === 'CENTER' ? 'center' : el.tagName === 'TABLE' ? '' : el.getAttribute('align')
  const said = (/^(?:-\w+-)?(?:left|center|right|justify|start|end|initial)$/i.test(look.textAlign ?? '') ? look.textAlign! : (attr ?? '')).toLowerCase().replace(/^-\w+-/, '')
  if (said === 'left' || said === 'center' || said === 'right' || said === 'justify') return said
  if (said === 'middle') return 'center'
  if (said === 'end') return bidi ? 'left' : 'right'
  // (a table starts anew in a page of no doctype, which what the clipboard holds is)
  return said === 'start' || said === 'initial' || (el.tagName === 'TABLE' && !standard) ? '' : undefined
}

/** the size of text that is given none, in points: a document's */
const USUAL = 11
/** the sizes of headings that are given none: those of the documents made here (`headingRun`) */
const HEADS = [20, 16, 14, 12, 11, 11]

/** a `font-size` in points, in text of `around` points */
function sizePt(v: string, around: number): number | undefined {
  const m = /^(\d+\.?\d*|\.\d+)(pt|px|em|rem|%)?$/i.exec(v.trim())
  if (!m) return undefined
  const n = Number(m[1])
  switch (m[2]?.toLowerCase()) {
    case 'px': return n * 0.75
    case 'em': return n * around
    case '%': return (n * around) / 100
    // (the size of the page's root is not known)
    case 'rem': return n * USUAL
    default: return n
  }
}

/** the size text of `pt` points is given: a page's smallest and largest (text that is there for a program to read, a letter as a picture) are none here */
const given = (pt: number): number | undefined => (pt >= 4 && pt <= 200 ? Math.round(pt * 2) / 2 : undefined)

/**
 * The size of the text a paste begins in, when the page's element that gives it was not copied: Chrome gives the
 * text that stood in it an element of its own with that size, and what stood beside it (`0.6em`) none.
 */
function textAround(body: HNode): number | undefined {
  for (const k of Array.from(body.childNodes)) {
    const el = k as HElement
    if (k.nodeType !== 1 || el.tagName !== 'SPAN' || !/(?:^|;)\s*display:\s*inline\s*!important/i.test(el.getAttribute('style') ?? '')) continue
    const size = el.style.fontSize ?? ''
    return /^[\d.]+p[xt]$/i.test(size) ? sizePt(size, USUAL) : undefined
  }
  return undefined
}

/** names of CSS that are no font: what the system shows its own text in, and "some font of this kind" */
const SYSTEM_FONT = /^(?:-apple-system|blinkmacsystemfont|system-ui|ui-[a-z-]+)$/i
const FONT_KIND = /^(?:serif|sans-serif|monospace|cursive|fantasy|math|emoji|fangsong)$/i

/**
 * The font of a pasted `font-family`: its first name that is a font. A list with none gives one of the kind it asks for
 * (the text would be in another kind of letters else); undefined when the list is no list (`inherit`, `var(…)`).
 */
function pastedFont(list: string): string | undefined {
  if (/^\s*(?:inherit|initial|unset|revert|revert-layer)\s*$|\bvar\(/i.test(list)) return undefined
  const names = (list.match(/"[^"]*"|'[^']*'|[^,]+/g) ?? []).map((n) => n.replace(/['"]/g, '').trim()).filter(Boolean)
  const font = names.find((n) => !SYSTEM_FONT.test(n) && !FONT_KIND.test(n))
  if (font || !names.length) return font
  const kinds = names.join(' ')
  return /monospace/i.test(kinds) ? 'Courier New' : /(?:^|[ -])serif/i.test(kinds.replace(/sans-serif/gi, '')) ? 'Times New Roman' : 'Arial'
}

/** elements with a `bgcolor`, and of them those whose cells are filled with it */
const BACKED = /^(?:BODY|TABLE|THEAD|TBODY|TFOOT|TR|T[DH])$/
const CELLS = /^T[RDH]$/

export function styleOf(el: HElement, base: Ctx): Ctx {
  const s: Ctx = { ...base }
  const around = base.page ?? base.sz ?? USUAL
  // (from the clipboard of a document read from Markdown: see `Run.mk` of markdown/held)
  const mk = base.paste ? el.getAttribute('data-oe-mk') : null
  if (mk && mk.split(' ').every((id) => /^[\da-f]+\.\d+(~[\da-z]+)?$/.test(id) || titleMarks(id).length)) s.mk = mk
  switch (el.tagName) {
    case 'B':
    case 'STRONG':
      s.b = true
      break
    case 'I':
    case 'EM':
      s.i = true
      break
    case 'U':
    case 'INS':
      s.u = 'single'
      break
    case 'S':
    case 'STRIKE':
    case 'DEL':
      s.strike = true
      break
    case 'SUP':
      s.va = 'sup'
      break
    case 'SUB':
      s.va = 'sub'
      break
    case 'A': {
      const href = safeHref(el.getAttribute('href')?.trim())
      if (href) {
        s.href = href
        s.u = 'single'
        s.color = '#0563c1'
      }
      break
    }
    case 'FONT': {
      const c = attrHex(el.getAttribute('color'))
      if (c) s.color = c
      const f = el.getAttribute('face')
      if (f && base.paste) s.fontName = pastedFont(f) ?? s.fontName
      else if (f) s.fontName = f.split(',')[0].replace(/['"]/g, '').trim()
      break
    }
    case 'MARK':
      // (black on yellow, in a browser)
      s.hl = '#ffff00'
      if (s.color) s.color = '#000000'
      break
    case 'CODE':
    case 'KBD':
      s.fontName = 'Courier New'
      break
    // (what every browser gives these by itself, and what is copied from one does not say: they do not take the weight
    // and the size of the text around them. The size and the weight of a heading are those of the document's style)
    case 'H1':
    case 'H2':
    case 'H3':
    case 'H4':
    case 'H5':
    case 'H6':
      if (base.paste) s.b = s.sz = undefined
      if (!s.sz) s.page = HEADS[+el.tagName[1] - 1]
      break
    case 'TH':
      if (base.paste) s.b = true
      break
  }
  // (a page's or a table's is behind the text, not of it; a cell and a row of cells are filled with theirs, see `tableOf`)
  if (!base.paste && BACKED.test(el.tagName)) {
    const back = attrHex(el.getAttribute('bgcolor'))
    if (back) s.box = back
  }
  const st = base.look?.(el) ?? el.style
  if (st.fontWeight) s.b = st.fontWeight === 'bold' || st.fontWeight === 'bolder' || Number(st.fontWeight) >= 600
  if (st.fontStyle) s.i = st.fontStyle === 'italic' || st.fontStyle === 'oblique'
  const deco = `${st.textDecoration ?? ''} ${st.textDecorationLine ?? ''}`
  if (deco.includes('underline')) s.u = 'single'
  if (deco.includes('line-through')) s.strike = true
  if (st.textDecoration === 'none' && el.tagName !== 'A') s.u = undefined
  const c = hex(st.color)
  // (PowerPoint and Word also write out what a text color of their theme looks like: where it is pasted, the text has
  // that theme's own. A light one is there for the fill behind it, which is pasted too, and stays)
  if (c && !(base.paste && THEME_TEXT.test(el.getAttribute('style') ?? ''))) s.color = c
  const bg = hex(st.backgroundColor)
  if (bg && bg !== '#ffffff') s.hl = bg
  // (white is the page's own, so none: but over another one, which it covers. A cell is filled with it)
  else if (bg) s.hl = base.hl && !CELLS.test(el.tagName) ? bg : undefined
  else if (el.tagName === 'MARK' && st.backgroundColor) s.hl = base.hl
  const raised = el.tagName === 'SUP' || el.tagName === 'SUB' || st.verticalAlign === 'super' || st.verticalAlign === 'sub'
  if (raised) s.beside = around
  // (PowerPoint's style sheet gives every paragraph 149 %, which is not of anything here: such text has no size)
  const loose = base.paste && base.page === undefined && base.sz === undefined && BLOCK.has(el.tagName) && !el.style.fontSize && !!st.fontSize?.trim().endsWith('%')
  const pt = st.fontSize && !loose ? sizePt(st.fontSize, around) : undefined
  if (pt !== undefined) {
    s.page = pt
    // (raised and lowered text is smaller by itself: a smaller size a page gives it says only that. Points on what is in
    // such an element are the size before that: Word writes them so, and so does the save of a page)
    const size = st.fontSize!.trim(), part = /(?:em|%)$/i.test(size)
    // (of a paste that says no size around it, only that a part of one is smaller is known)
    const known = part || !base.paste || base.page !== undefined || base.sz !== undefined
    const said = known && s.beside !== undefined && pt < s.beside && (raised || !/^[\d.]+(?:pt)?$/i.test(size))
    // (`1em` and `100%`: that of the text around it)
    const same = part && pt === around
    if (said || same) s.sz = base.sz
    else s.sz = given(pt) ?? s.sz
  }
  if (st.fontFamily && base.paste) s.fontName = pastedFont(st.fontFamily) ?? s.fontName
  else if (st.fontFamily) s.fontName = st.fontFamily.split(',')[0].replace(/['"]/g, '').trim()
  if (st.verticalAlign === 'super') s.va = 'sup'
  else if (st.verticalAlign === 'sub') s.va = 'sub'
  if (!s.hidden && hides(el)) s.hidden = true
  if (base.paste) s.pre = keepsSpace(el, base.pre)
  return s
}

/** all that the `style` attribute of an element says, also what `HStyle` has no name for */
const cssOf = (el: HElement) => parseStyle(el.getAttribute('style') ?? '') as Record<string, string | undefined>

/** whether an element of a file is a block: one of `BLOCK`, but not one that says it is part of its sentence */
export const isBlock = (el: LElement): boolean => BLOCK.has(el.tagName) && !el.unshown && !(PARTS.has(el.tagName) && INLINE.test(cssOf(el as unknown as HElement).display ?? ''))

const NOTHING = /^(?:0+\.?0*|\.0+)(?:%|[a-z]+)?$/i
/**
 * Whether an element is not shown, with all it holds: as newsletters hide the text a list of messages previews. (Not
 * one with letters of no size: that closes the gaps between pictures; nor `mso-hide`, which is for Outlook alone.)
 */
function hides(el: HElement): boolean {
  if (el.getAttribute('hidden') !== null) return true
  const st = cssOf(el)
  const none = (v: string | undefined) => v !== undefined && NOTHING.test(v)
  const cut = [st.overflow, st.overflowX, st.overflowY].some((v) => /^(?:hidden|clip)\b/i.test(v ?? ''))
  return /^none$/i.test(st.display ?? '') || /^(?:hidden|collapse)$/i.test(st.visibility ?? '') || none(st.opacity) || (cut && [st.maxHeight, st.height, st.maxWidth, st.width].some(none))
}

/** whether a color is too light to read on a white page */
function light(color: string | undefined): boolean {
  const m = color && /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color)
  if (!m) return false
  const [r, g, b] = [m[1], m[2], m[3]].map((h) => parseInt(h, 16) / 255)
  return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.75
}

/** the background text is given: its own, or, light text in a dark box, that of the box: without it, it would not be seen */
export const backOf = (c: Ctx): string | undefined => (c.box && light(c.color) && !light(c.box) && (!c.hl || light(c.hl)) ? c.box : c.hl)

function toRun(text: string, c0: Ctx): Inline {
  const hl = backOf(c0)
  const c: Ctx = hl !== c0.hl ? { ...c0, hl } : c0
  const { href, fontName, box: _box, mk, paste: _paste, hidden: _hidden, pre: _pre, look: _look, page: _page, beside: _beside, ...rest } = c
  const s: RunStyle = { ...rest }
  if (fontName) s.font = cssFont(fontName)
  const d: RunSet = {}
  if (c.b !== undefined) d.b = c.b
  if (c.i !== undefined) d.i = c.i
  if (c.u) d.u = c.u
  if (c.strike) d.strike = true
  if (c.color) d.color = c.color
  if (c.sz) d.sz = c.sz
  if (fontName) d.font = fontName
  if (c.hl) d.hl = c.hl
  if (c.va) d.va = c.va
  return { t: 'text', text, s, d: Object.keys(d).length ? d : undefined, href, ...(mk ? { mk } : {}) } as Inline
}

/** an attribute or style that makes a picture a dot or a line: no width, or one pixel */
const thin = (v: string | null | undefined): boolean => /^[01](?:\.\d*)?(?:p[xt])?(?![\w.%])/i.test((v ?? '').trim())

/**
 * What stands for a picture that is not loaded: its alternative text, in brackets, as mail programs show it. '' for one
 * with nothing to say: without that text, one pixel wide or high (it counts who reads, or spaces the layout; the style
 * is what holds, not the attribute), or hidden, by itself or by what it is in (`c`).
 */
function altWords(img: HElement, c: Ctx): string {
  const alt = cleanAlt(img.getAttribute('alt') ?? '').trim()
  return alt && !unseen(img, c) ? `[${alt}]` : ''
}

const unseen = (img: HElement, c: Ctx): boolean =>
  !!c.hidden || hides(img) || thin(img.style.width || img.getAttribute('width')) || thin(img.style.height || img.getAttribute('height'))

/** an emoji a page draws as a picture: its text is the emoji */
const EMOJI = /^(?=.*[\p{Extended_Pictographic}\p{Regional_Indicator}])[\p{Extended_Pictographic}\p{Emoji_Component} ]+$/u

/** what a paste has for a picture that is only an address (`Pictures`); null: nothing. `lost`: one that was shown from that address, said to be left out however small */
function pastedPicture(img: HElement, src: string, c: Ctx, how: Pictures, lost: boolean): Inline | null {
  // (one that is kept from screen readers stands beside what it shows: a formula, drawn)
  if (unseen(img, c) || /^true$/i.test(img.getAttribute('aria-hidden') ?? '')) return null
  const said = img.getAttribute('alt')
  const alt = cleanAlt(said ?? '').trim()
  // (`alt=""` is for a picture that only decorates, and on many a page for any: a small one is not missed)
  const big = [img.getAttribute('width') || img.style.width, img.getAttribute('height') || img.style.height].every((v) => lengthPt(v) >= 48)
  if (!lost && !alt && said !== null && !big) return null
  if (EMOJI.test(alt)) return toRun(alt, c)
  const href = webAddress(src)
  const at = how.named && href ? outsidePicture(src, alt) : null
  if (at) return { t: 'img', target: '', w: 0, h: 0, ...at, ...(c.href ? { href: c.href } : {}) } as Inline
  if (lost || !alt) how.left++
  // (in a link it is what the link says)
  return alt ? toRun(alt, c.href || !href ? c : { ...c, href, u: 'single', color: '#0563c1' }) : null
}

/** the text of a node and what is inside it (the light parser's elements have no textContent) */
function textOf(n: HNode): string {
  return n.nodeType === 3 ? (n.textContent ?? '') : Array.from(n.childNodes).map(textOf).join('')
}

const TEX_ENCODING = /^(?:application\/x-tex|application\/x-latex|text\/x-tex|text\/x-latex|tex|latex)$/i

/** the TeX of a MathML element, from its TeX annotation; null when it has none */
function texAnnotation(n: HNode): string | null {
  for (const k of Array.from(n.childNodes)) {
    if (k.nodeType !== 1) continue
    const e = k as HElement
    if (e.tagName.toUpperCase() === 'ANNOTATION' && TEX_ENCODING.test((e.getAttribute('encoding') ?? '').trim())) return textOf(e)
    const inner = texAnnotation(e)
    if (inner !== null) return inner
  }
  return null
}

/** whether a node is white space between elements, or a comment */
const blankNode = (n: HNode) => n.nodeType !== 1 && (n.nodeType !== 3 || !(n.textContent ?? '').trim())

/** whether an element is a `math` element, or holds that and nothing else */
function isFormula(el: HElement, depth = 0): boolean {
  if (el.tagName.toUpperCase() === 'MATH') return true
  const kids = Array.from(el.childNodes).filter((k) => !blankNode(k))
  return depth < 4 && kids.length === 1 && kids[0].nodeType === 1 && isFormula(kids[0] as HElement, depth + 1)
}

/**
 * The elements among `nodes`, all that one element holds, that are the picture of a formula standing beside them: a page
 * writes it as MathML for who reads with the ears and again for the eyes, hidden from the ears (KaTeX's `katex-html`,
 * MathJax's `mjx-math`, Wikipedia's picture of it). Only where the two are all the element holds: other hidden text stays.
 */
function formulaPictures(nodes: ArrayLike<HNode>): { pictures: Set<HNode>; formula: HNode } | undefined {
  const hidden = new Set<HNode>()
  let formula: HNode | undefined
  let formulas = 0
  for (const n of Array.from(nodes)) {
    if (blankNode(n)) continue
    if (n.nodeType !== 1) return undefined
    const el = n as HElement
    if (el.getAttribute('aria-hidden') === 'true') hidden.add(el)
    else if (isFormula(el)) (formula = el), formulas++
    else return undefined
  }
  return formulas === 1 && hidden.size ? { pictures: hidden, formula: formula! } : undefined
}

/** the formula of a `math` element: the TeX it says of itself, else read from its MathML */
function formulaOf(el: HElement): TexMath | undefined {
  const display = el.getAttribute('display') === 'block'
  const tex = texAnnotation(el) ?? mathmlTex(el, display)
  return tex === null ? undefined : { tex, delim: display ? '$$' : '$' }
}

/** whether the marker text Word writes in front of a list paragraph ("1.", "a)", "(i)") numbers, as opposed to a bullet ("·", "o", "§") */
const NUMBERED = /^\(?[\dA-Za-z]{1,4}[.)]$/

/** a size in an attribute or style: px or pt (no unit: px), in points */
function lengthPt(v: string | null | undefined): number {
  // (the spaces after the number are read by one part only: by two, every way to share them was tried)
  const m = /^\s*([\d.]+)\s*(?:(px|pt)\s*)?$/i.exec(v ?? '')
  return m ? Math.round(Number(m[1]) * (m[2]?.toLowerCase() === 'pt' ? 1 : 0.75) * 10) / 10 : 0
}

/** an outline level of PowerPoint's clipboard: `O` the first, `O1` the one under it */
const OUTLINE = /(?:^|\s)O([1-8])?(?=\s|$)/
/** the bullet or number PowerPoint writes as text of its own, in front of a paragraph */
const PPT_MARKER = /(?:^|;)\s*mso-special-format:\s*["']?(?:num)?bullet/i
const THEME_TEXT = /mso-style-textfill-fill-themecolor:\s*(?:text|tx|dark|dk)\d/i

/** the level Word gives a list paragraph (`mso-list: l0 level2 lfo1`) and what names its list, looked for once in each declaration */
function msoList(css: string): { level: number; list: string } | null {
  for (const decl of css.split(';')) {
    const at = decl.search(/mso-list:/i)
    if (at < 0) continue
    const said = decl.slice(at + 'mso-list:'.length)
    const m = /level(\d+)/i.exec(said)
    if (m) return { level: Math.max(0, Math.min(8, Number(m[1]) - 1)), list: said.replace(m[0], '').trim().replace(/\s+/g, ' ') }
  }
  return null
}

/** the kinds of number `type` and `list-style-type` can say that a document has too */
const KINDS: Record<string, string> = dict({ '1': 'decimal', a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman' })
const CSS_KINDS: Record<string, string> = dict({
  decimal: 'decimal', 'decimal-leading-zero': 'decimalZero', 'lower-alpha': 'lowerLetter', 'lower-latin': 'lowerLetter', 'upper-alpha': 'upperLetter',
  'upper-latin': 'upperLetter', 'lower-roman': 'lowerRoman', 'upper-roman': 'upperRoman',
})

/** the kind of number an `<ol>` or an `<li>` says its items have */
export function kindOf(el: HElement, look: HStyle): string | undefined {
  for (const word of (look.listStyleType || look.listStyle || '').toLowerCase().split(/\s+/)) if (CSS_KINDS[word]) return CSS_KINDS[word]
  return KINDS[el.getAttribute('type')?.trim() ?? '']
}

/** the mark a `<ul>` or an `<li>` says its items have */
function markOf(el: HElement, look: HStyle): PastedPara['mark'] {
  const said = `${look.listStyleType || look.listStyle || ''} ${el.getAttribute('type') ?? ''}`.toLowerCase()
  return /(?:^|\s)(disc|circle|square|none)(?=\s|$)/.exec(said)?.[1].replace('none', 'disc') as PastedPara['mark']
}
/** the mark Word writes as text in front of an item: the characters of its symbol fonts, and those drawn */
const markIn = (marker: string): PastedPara['mark'] => (/^[o○◦\uf06f]$/.test(marker) ? 'circle' : /^[§■▪\uf0a7\uf06e]$/.test(marker) ? 'square' : 'disc')

/** the number in a `start` or a `value`; a blank one is none, as in a browser (`Number` would read it as 0) */
export function numberIn(v: string | null): number | undefined {
  const n = v?.trim() ? Number(v) : NaN
  return Number.isInteger(n) && n >= 0 && n <= 32767 ? n : undefined
}

/** whether a style gives its element a border: a `border` that is not none, hidden or of no width ("0", "0px") */
function styledBorder(style: string): boolean {
  // (the last one said is the one that holds)
  const value = [...style.matchAll(/(?:^|;)\s*border\s*:\s*([^;]*)/gi)].at(-1)?.[1].trim()
  if (!value) return false
  return !value.split(/\s+/).some((part) => /^(?:none|hidden|(?:0+(?:\.0*)?|\.0+)[a-z%]*)$/i.test(part))
}

/**
 * Converts HTML (clipboard from Word, Google Docs, web pages; .html files) into paragraphs of formatted runs (`dom`: false reads it with the light parser also where DOMParser exists, as the worker does).
 * `rich` (the clipboard, mail): data: pictures come out as picture runs and, with `tables`, tables as `table` paragraphs; else a table is flattened to tab-separated lines. A picture that does not come out is its alternative text, and a paragraph ends at a `<center>`, a `<form>`… too (`PARTS`). Without it pictures are left out, and those elements are read through. An HTML file is read by `fileParas`: there they are blocks (`isBlock`), which the save cuts its source by too (see plainmerge.ts).
 * `paste`: a paste into the editor, where what our own clipboard says (`data-oe-*`) counts, `pictures` says what a
 * picture that does not come out leaves, and a box around other blocks leaves no empty paragraph; in a file or a mail not.
 * `layout` (a mail message): a table of one column that holds tables lays the page out (a newsletter's): its cells come
 * one after the other, the tables in them as tables; the background of a block (a cell, a box) is not the text's
 * `picture` (a mail message): see `Read`
 */
export function htmlToParas(html: string, dom = true, rich?: { tables: boolean; layout?: boolean; paste?: boolean; picture?: Read['picture']; pictures?: Pictures; cells?: boolean; anew?: Read['anew'] }): PastedPara[] {
  const page = dom && typeof DOMParser !== 'undefined' ? new DOMParser().parseFromString(html, 'text/html') : null
  const body: HNode = page ? quoted(page).body : parseHtml(html)
  if ((body as LElement).misnested) rich?.anew?.()
  // (Excel and Word write their style sheet in the head)
  const look = rich?.paste ? pastedLook(page?.documentElement ?? body) : undefined
  const size = look && textAround(body)
  return convert(body, look ? { paste: true, look, ...(size ? { sz: given(size), page: size } : {}) } : {}, !!rich, !!rich?.tables, !!rich?.layout, {
    bidi: page ? bidiOf(page.body, look?.(page.body)) ?? bidiOf(page.documentElement, look?.(page.documentElement)) : undefined,
    picture: rich?.picture,
    outside: rich?.pictures,
    cells: rich?.cells,
    anew: rich?.anew,
    standard: !rich?.paste && /^\s*(?:<!--(?:[^-]|-(?!->))*-->\s*)*<!doctype\s/i.test(html),
  })
}

/**
 * Whether clipboard HTML holds text out of a paragraph, not the paragraph: our own says so (`data-oe-part`), and Word
 * begins what was copied inside the element of the paragraph then, not before it.
 */
export function isPartOfPara(html: string): boolean {
  if (/<[a-z][^<>]*\sdata-oe-part\b/i.test(html)) return true
  const at = html.lastIndexOf('<!--StartFragment')
  return at >= 0 && [...html.slice(0, at).matchAll(/<(\/?)(?:p|li|h[1-6])(?=[\s>])/gi)].at(-1)?.[1] === ''
}

/** the paragraphs of a file, from the tree of the light parser: the one reading of it, for the view and for the save */
export function fileParas(root: LElement, read: Read): PastedPara[] {
  return convert(root, {}, true, true, false, { ...read, anew: () => void (root.misnested = true) })
}

/** elements whose background is a box's, not the text's (`layout`) */
const BOXES = new Set([...PASTED_BLOCK, ...PARTS, 'TD', 'TH', 'TFOOT'])

/** the style of an element; with `layout`, the background of a box is left to the box */
function styleIn(el: HElement, base: Ctx, layout: boolean): Ctx {
  const s = styleOf(el, base)
  if (layout && BOXES.has(el.tagName)) {
    // (as `background-color`, or the `bgcolor` newsletters still write)
    const own = s.hl !== base.hl ? s.hl : attrHex(el.getAttribute('bgcolor'))
    if (own) s.box = own
    s.hl = base.hl
  }
  return s
}

/** whether an element has one of these inside it */
const holds = (el: HElement, tags: Set<string>): boolean => Array.from(el.childNodes).some((k) => k.nodeType === 1 && (tags.has((k as HElement).tagName) || holds(k as HElement, tags)))
const TABLES = new Set(['TABLE'])
const SHOWN = new Set(['TABLE', 'IMG'])

/**
 * A table that lays a page out (`layout`): one that holds tables, and has one column of content (cells left empty for
 * margins apart). Its rows are taller than a page more often than not: they are read as the content they hold.
 */
const laysOut = (table: HElement): boolean =>
  holds(table, TABLES) && tableRows(table).every((tr) => cellsOf(tr).filter((td) => textOf(td).trim() || holds(td, SHOWN)).length <= 1)

function convert(root: HNode, base: Ctx, rich: boolean, tables: boolean, layout = false, read: Read = {}): PastedPara[] {
  const out: PastedPara[] = []
  let cur: PastedPara | null = null
  const file = !!(read.from || read.special)
  const hidden = read.hidden ?? (read.hidden = hiddenBy(styleSheets(root)))
  /** where the block being read stands */
  let place: Place = read.place ?? NOWHERE
  /** of a paste: the list item being read, once its own paragraph is there */
  let host: PastedPara | null = null
  /** whether the text being read runs right to left, where the page says it, and how it is aligned (a file's: `place`) */
  let bidi = file ? place.rtl : read.bidi
  let align: Align | '' = read.align ?? ''
  const turns = (el: HElement, c: Ctx) => (file ? place.rtl : (bidiOf(el, c.look?.(el)) ?? bidi))
  const says = (el: HElement, c: Ctx) => (rich && !file ? alignIn(el, c.look?.(el) ?? el.style, read.standard, bidi) : undefined)
  const para = (props: Partial<PastedPara> = {}) => {
    cur = { runs: [], ...(bidi !== undefined ? { bidi } : {}), ...(file && place !== NOWHERE ? { place } : {}), ...(align ? { align } : {}), ...(host && !props.list && !props.heading ? { under: host } : {}), ...props }
    out.push(cur)
    return cur
  }
  /** of each `<ol>` being read whose first item is still to come, by the depth of its items: the number that one has */
  const starts: (number | undefined)[] = []
  /** the kind of number each `<ol>` says, by the `listId` of its items */
  const kinds = new WeakMap<object, string>()
  /** of a paste, by the `listId` too: the mark a `<ul>` says, and the number the next item of an `<ol reversed>` has */
  const marks = new WeakMap<object, PastedPara['mark']>()
  const downs = new WeakMap<object, number>()
  /** the lists of Word's paragraphs: what is the `listId` of their items, and the number of the last one at each level */
  const wordLists = new Map<string, { id: object; last: { n: number; fmt?: string }[] }>()
  /** the level of the block being read, where PowerPoint says it */
  let outline = 0
  /** makes `p` the item of a list at `level` that `marker` stands in front of; `of`: what is known of that list */
  const asItem = (p: PastedPara, level: number, marker: string, key: string) => {
    let of = wordLists.get(key)
    if (!of) wordLists.set(key, (of = { id: {}, last: [] }))
    const before = of.last[level]
    // (one that numbers, but as no document does ("1a."), is the next one of its list)
    const said = markerNumber(marker, before) ?? (NUMBERED.test(marker) ? { n: (before?.n ?? 0) + 1, fmt: before?.fmt } : undefined)
    p.list = said ? 'number' : 'bullet'
    if (level) p.level = level
    if (!said) p.mark = markIn(marker)
    if (said) {
      p.listId = of.id
      if (said.fmt) p.fmt = said.fmt
      // (one that goes on, or begins at 1, need not say it)
      if (said.n !== (before?.n ?? 0) + 1) p.start = said.n
      of.last[level] = said
    }
    of.last.length = Math.min(of.last.length, level + 1)
  }
  /** the paragraph of the list item opened last */
  let item: PastedPara | null = null
  const waits = (p: PastedPara | null) => (p?.runs.every((r) => r.t === 'text' && r.text === ' ') ? p : null)
  const showNothing = (runs: Inline[]) => runs.every((r) => r.t === 'text' && /^[ \t]*$/.test(r.text))
  /** `item` while it has nothing in it but the white space of the source */
  const emptyItem = () => waits(item)
  /** the paragraphs boxes of a paste made (`PASTED_BOX`) */
  const boxes = new Set<PastedPara>()
  /** the runs of a paste whose spaces count, at the edges of a paragraph too */
  const kept = new Set<Inline>()
  /** the line breaks that are `<br>` elements, outside preformatted text */
  const breaks = new Set<Inline>()
  const block = (n: HNode | undefined) => n?.nodeType === 1 && PASTED_BLOCK.has((n as HElement).tagName)
  const cell = /^T[DH]$/.test((root as HElement).tagName ?? '')
  /** the last `<br>` of a paste, not of a cell in it. `alone`: no paragraph was open. `mark`: the browser's, for "copied up to the end of the paragraph" */
  let lastBr: { br: Inline; alone: boolean; mark: boolean } | null = null
  /** a run of the current paragraph, read from `node` */
  const add = (run: Inline, node: HNode) => {
    ;(cur ?? para()).runs.push(run)
    read.from?.set(run, node as LNode)
  }
  const walk = (node: HNode, c: Ctx, list: 'bullet' | 'number' | undefined, depth: number, pre: boolean, listId?: object) => {
    const nodes = (node as HElement).tagName === 'TABLE' ? partsOf(node) : Array.from(node.childNodes)
    const grid = GRID.test((node as HElement).tagName)
    /** the cells of a row read as a line that are behind */
    let cells = 0
    // (Word writes the spaces of a row of them as no-break ones, and says that they are not)
    const spaceRun = c.paste && node.nodeType === 1 && /mso-spacerun:\s*yes/i.test((node as HElement).getAttribute?.('style') ?? '')
    const twice = formulaPictures(nodes)
    for (const [i, child] of nodes.entries()) {
      if (twice?.pictures.has(child)) continue
      if (child.nodeType === 3) {
        let text = child.textContent ?? ''
        // (white space between cells is how the source is laid out)
        if (grid && /^[ \t\r\n\f]*$/.test(text)) {
          if (cur) read.anew?.()
          continue
        }
        // (so is that beside a block, also where white space counts)
        const keep = c.pre && !(/^[ \t\r\n\f]*$/.test(text) && (block(nodes[i - 1]) || block(nodes[i + 1])))
        if (keep) {
          if (!text) continue
          const run = toRun(text.replace(/\r\n?/g, '\n'), c)
          kept.add(run)
          add(run, child)
          continue
        }
        if (spaceRun && /\u00a0/.test(text) && !/\S/.test(text)) {
          const run = toRun(' '.repeat(text.replace(SPACES, ' ').length), c)
          kept.add(run)
          add(run, child)
          continue
        }
        // (white space between two elements is no paragraph of its own; a no-break space is not white space)
        if (!pre && !cur && (read.from || read.special ? /^[ \t\r\n\f]*$/.test(text) : !text.trim())) continue
        if (pre) text = text.replace(/\r\n?/g, '\n')
        // a file, a mail (`layout`) and a paste keep their no-break spaces; elsewhere only one that stands alone stays one
        else if (read.from || read.special || layout || c.paste) text = text.replace(SPACES, ' ')
        else text = text.replace(/[\s\u00a0]+/g, (m) => (m === '\u00a0' ? m : ' '))
        if (!text) continue
        add(toRun(text, c), child)
        continue
      }
      if (child.nodeType !== 1) continue
      const el = child as HElement
      // (what a browser does not show is left out of a file's view, where a save keeps it, and of a paste: rows hidden in
      // a spreadsheet, hidden text of Word. A mail shows it)
      // (Wikipedia hides the MathML and shows its picture: the formula is read, the picture is not)
      if (SKIP.has(el.tagName) || (read.away && FRAMED.has(el.tagName)) || ((file || c.paste) && child !== twice?.formula && hidden(el))) continue
      if ((el as LElement).lone) {
        cur = waits(cur)
        continue
      }
      const whole = read.special?.(el as LElement)
      if (whole) {
        out.push(...whole)
        cur = null
        continue
      }
      const css = el.getAttribute('style') ?? ''
      // Word writes the list marker as text of its own, in an element it marks to be ignored: the paragraph is the item
      if (/mso-list:\s*ignore/i.test(css)) {
        if (cur) markers.set(cur, textOf(el).replace(/\s+/g, ''))
        continue
      }
      if (c.paste && PPT_MARKER.test(css)) {
        const p: PastedPara = cur ?? para()
        if (!p.list && !p.heading) asItem(p, outline, textOf(el).replace(/\s+/g, ''), 'PowerPoint')
        continue
      }
      const tabs = c.paste ? msoTabs(el, css) : 0
      if (tabs) {
        add(toRun('\t'.repeat(tabs), styleOf(el, c)), el)
        continue
      }
      if (el.tagName === 'BR') {
        const alone = !cur
        const br = toRun('\n', c)
        add(br, el)
        if (!pre) breaks.add(br)
        if (c.paste && !cell) lastBr = { br, alone, mark: /\bApple-interchange-newline\b/.test(el.getAttribute('class') ?? '') }
        continue
      }
      // MathML is a formula, of the TeX it says (a Markdown formula, ours copied, KaTeX / Wikipedia) or of what it shows;
      // what cannot be made one is its text
      if (el.tagName.toUpperCase() === 'MATH') {
        const math = formulaOf(el)
        if (math) {
          add({ t: 'ref', text: math.tex.trim(), s: c.sz ? { sz: c.sz } : {}, math }, el)
          continue
        }
      }
      // a picture a Markdown file names by an address, ours copied (see docx/away.ts): one item again
      const away = c.paste ? outsidePicture(el.getAttribute('data-oe-pic'), el.getAttribute('data-oe-alt')) : null
      // (it stands for the element whole: only for one that holds those words and nothing else)
      if (away && Array.from(el.childNodes).every((k) => k.nodeType !== 1) && cleanAlt(textOf(el)) === cleanAlt(awayWords(away))) {
        const linked = el.getAttribute('data-oe-linked') !== null && c.href
        const { mk } = styleOf(el, c)
        ;(cur ?? para()).runs.push({ t: 'img', target: '', w: 0, h: 0, ...away, ...(linked ? { href: c.href } : {}), ...(mk ? { mk } : {}) } as Inline)
        continue
      }
      if (el.tagName === 'IMG' && rich) {
        const src = (el.getAttribute('src') ?? '').trim()
        const words = c.paste || file ? '' : altWords(el, c)
        const data = (DATA_IMG.test(src) && src.length <= MAX_IMG) || !!read.picture?.(src)
        if (data) {
          const st = el.style
          const img = { t: 'img', target: data ? src : '', w: lengthPt(el.getAttribute('width') ?? st.width), h: lengthPt(el.getAttribute('height') ?? st.height), alt: el.getAttribute('alt') || undefined, ...(c.href && !c.paste ? { href: c.href } : {}) } as Extract<Inline, { t: 'img' }>
          // (a file's: only one the document can hold, so what the reading says and what the view shows are one)
          if (!file || dataPicture(src, img.w, img.h)) add(img, el)
        } else if (file && read.away && src && !refusedAddress(src)) {
          const at = cleanAddress(src)
          const alt = cleanAlt(el.getAttribute('alt') ?? '')
          add({ t: 'img', target: '', w: 0, h: 0, away: at, ...(alt ? { alt } : {}), ...(c.href ? { href: c.href } : {}) } as Inline, el)
        } else if (words) add(toRun(words, c), el)
        else if (c.paste && read.outside) {
          // (a picture of a page that is gone or cannot be read from here: ours copied without its bytes, any `blob:`)
          // (a picture bullet is a mark of the text: its alternative text says it)
          const lost = el.getAttribute('data-oe-mark') === null && (el.getAttribute('data-oe-own') !== null || /^blob:/i.test(src))
          const run = pastedPicture(el, src, c, read.outside, lost)
          if (run) add(run, el)
        }
        continue
      }
      if (el.tagName === 'TABLE' && tables) {
        cur = null
        // (its caption is a paragraph before it)
        const before = out.length
        for (const k of Array.from(el.childNodes)) if (k.nodeType === 1 && (k as HElement).tagName === 'CAPTION') walk({ nodeType: 1, textContent: null, childNodes: [k] }, styleIn(el, c, layout), list, depth, pre, listId)
        if (c.paste) for (const p of out.slice(before)) p.caption = true
        cur = null
        if (layout && laysOut(el)) {
          const tc = styleIn(el, c, true)
          const within = new Map<HElement, HElement>()
          for (const tr of tableRows(el, within)) {
            const part = within.get(tr)
            for (const cell of cellsOf(tr)) {
              const outerAlign = align
              const outerBidi = bidi
              for (const x of [el, part, tr, cell]) if (x) bidi = turns(x, c)
              align = says(cell, c) ?? says(tr, c) ?? (part && says(part, c)) ?? says(el, c) ?? align
              walk(cell, styleIn(cell, styleIn(tr, part ? styleIn(part, tc, true) : tc, true), true), list, depth, pre, listId)
              align = outerAlign
              bidi = outerBidi
              cur = null
            }
          }
          continue
        }
        const border = /^\s*[1-9]/.test(el.getAttribute('border') ?? '') || styledBorder(el.getAttribute('style') ?? '')
        const table = tableOf(el, c, rich, layout, bidi, file ? { ...read, place: placeOf(el, place) } : { hidden, picture: read.picture, outside: read.outside, cells: read.cells, standard: read.standard, anew: read.anew, align: (says(el, c) ?? align) || undefined })
        // (of a file, a table that shows no cell is none: it is not in the document, so a save leaves it alone)
        if (!(file || c.paste) || table.some((row) => row.length)) out.push({ runs: [], table, ...(border ? { border } : {}), ...(read.cells ? { cols: columnsOf(el, table, c.paste ? hidden : undefined) } : {}), ...(file ? { el: el as LElement } : {}) })
        continue
      }
      if (el.tagName === 'TD' || el.tagName === 'TH') {
        // (the line of its row, which goes on behind a tab; not where the cell begins with a block)
        const line: PastedPara | null = cur
        const n = line?.runs.length ?? 0
        if (line && (cells || n)) {
          if (!n) read.anew?.()
          add(toRun('\t', c), el)
        }
        cells++
        walk(el, styleIn(el, c, layout), list, depth, pre, listId)
        if (line && out.at(-1) !== line && line.runs.length > n && showNothing(line.runs.slice(n))) {
          line.runs.length = n
          read.anew?.()
        }
        continue
      }
      const st = styleIn(el, c, layout)
      if (file ? isBlock(el as LElement) : PASTED_BLOCK.has(el.tagName)) {
        const outer = place
        if (file) place = placeOf(el, place)
        const outerBidi = bidi
        bidi = turns(el, c)
        const outerAlign = align
        // (a row read as a line of text is of no cell's alignment)
        if (el.tagName !== 'TR') align = says(el, c) ?? align
        const isList = el.tagName === 'UL' || el.tagName === 'OL'
        const nextList = el.tagName === 'UL' ? 'bullet' : el.tagName === 'OL' ? 'number' : list
        const nextDepth = isList ? depth + 1 : depth
        let made: PastedPara | undefined
        const at = out.length
        const box = !!c.paste && PASTED_BOX.test(el.tagName)
        const own = c.paste ? (box || el.tagName === 'P' || (cur === item && ITEM_HEAD.test(el.tagName)) ? waits(cur) : null) : cur && cur === item && (file ? ITEM_BOX : ITEM_TEXT).test(el.tagName) ? emptyItem() : null
        if (own) {
          own.runs.length = 0
          if (file && place !== NOWHERE) own.place = place
          if (c.paste) made = own
          const h = c.paste && /^H([1-6])$/.exec(el.tagName)
          if (h) own.heading = Number(h[1])
          if (bidi !== undefined) own.bidi = bidi
          if (align) own.align = align
        } else if (file ? OWN_PARA.test(el.tagName) : !isList && !ROWS.test(el.tagName)) {
          const h = /^H([1-6])$/.exec(el.tagName)
          made = para({ heading: h ? Number(h[1]) : undefined, list: el.tagName === 'LI' ? nextList ?? 'bullet' : undefined, level: el.tagName === 'LI' && depth > 1 ? Math.min(8, depth - 1) : undefined })
          if (box) boxes.add(made)
          if (el.tagName === 'LI') {
            item = made
            if (listId) made.listId = listId
          }
          if (el.tagName === 'LI' && starts[depth] !== undefined) {
            made.start = starts[depth]
            starts[depth] = undefined
          }
          if (made.list === 'number') {
            made.start = numberIn(el.getAttribute('value')) ?? made.start
            const fmt = kindOf(el, c.look?.(el) ?? el.style) ?? (listId && kinds.get(listId))
            if (fmt) made.fmt = fmt
            const down = listId && downs.get(listId)
            if (down !== undefined) {
              made.down = numberIn(el.getAttribute('value')) ?? down
              downs.set(listId!, made.down - 1)
            }
          } else if (c.paste && made.list) {
            const mark = markOf(el, c.look?.(el) ?? el.style) ?? (listId && marks.get(listId))
            if (mark) made.mark = mark
          }
          if (read.from) made.el = el as LElement
          const own = c.paste ? readOwnPara(el.getAttribute('data-oe-p')) : undefined
          if (own) made.own = own
        } else if (file) {
          // (a box of others is a paragraph only for what text is directly in it)
          cur = null
        } else endText()
        // (every one: two lists one after the other are two lists, the second counting from 1 again)
        if (el.tagName === 'OL') starts[nextDepth] = numberIn(el.getAttribute('start')) ?? 1
        const inner = isList ? {} : listId
        const kind = el.tagName === 'OL' && kindOf(el, c.look?.(el) ?? el.style)
        if (inner && kind) kinds.set(inner, kind)
        if (c.paste && isList && inner) {
          if (el.tagName === 'UL') marks.set(inner, markOf(el, c.look?.(el) ?? el.style))
          else if (el.getAttribute('reversed') !== null) downs.set(inner, numberIn(el.getAttribute('start')) ?? Array.from(el.childNodes).filter((k) => (k as HElement).tagName === 'LI').length)
        }
        const around = host
        if (c.paste && el.tagName === 'LI') host = made!
        const outerOutline = outline
        const said = c.paste ? OUTLINE.exec(el.getAttribute('class') ?? '') : null
        if (said) outline = Number(said[1] ?? 0)
        walk(el, st, nextList, nextDepth, !c.paste && (pre || el.tagName === 'PRE'), inner)
        outline = outerOutline
        // (of a table read as lines, a row that begins with a block: its line is the block's)
        if (el.tagName === 'TR' && made && out.at(-1) !== made && showNothing(made.runs)) {
          out.splice(at, 1)
          read.anew?.()
        }
        if (el.tagName === 'OL') starts[nextDepth] = undefined
        host = around
        // a Word list paragraph: "mso-list: l0 level2 lfo1"
        const mso = made && !made.list && !made.heading ? msoList(css) : null
        if (made && mso) asItem(made, mso.level, markers.get(made) ?? '', mso.list)
        // (an empty first block leaves the item waiting for its text)
        cur = own && cur === own ? waits(own) : null
        bidi = outerBidi
        place = outer
        align = outerAlign
        continue
      }
      const part = (file ? PARTS : PASTED_PARTS).has(el.tagName) && !INLINE.test(cssOf(el).display ?? '')
      const outerAlign = align
      const outerBidi = bidi
      const outer = place
      if (part) {
        if (file) place = placeOf(el, place)
        bidi = turns(el, c)
        endText()
        align = says(el, c) ?? align
      }
      walk(el, st, list, depth, pre, listId)
      place = outer
      bidi = outerBidi
      if (part) endText()
      align = outerAlign
    }
  }
  /** what follows is a paragraph of its own (one with nothing in it yet waits on: the item of `<li><center>`) */
  const endText = () => {
    if (rich && !file && cur?.runs.some((r) => r.t !== 'text' || r.text !== ' ')) cur = null
  }
  const markers = new Map<PastedPara, string>()
  walk(root, base, undefined, 0, false)
  // A `<br>` that ends a paste is no line of it when it is the browser's mark, or stands after a block (as the mark does
  // in what other programs write).
  const { br, alone, mark } = (lastBr as { br: Inline; alone: boolean; mark: boolean } | null) ?? {}
  if (br) {
    const text = (p: PastedPara) => p.table || p.runs.some((r) => r.t !== 'text' || /[^ ]/.test(r.text))
    let at = out.length - 1
    while (at > 0 && !text(out[at])) at--
    const { runs } = out[at]
    const i = runs.indexOf(br)
    // (`<br><br>`: the first one is alone, the last one follows a line)
    if (i >= 0 && runs.slice(i + 1).every((r) => r.t === 'text' && r.text === ' ') && (i ? mark && runs.slice(0, i).some((r) => text({ runs: [r] })) : alone && out.slice(0, at).some(text))) {
      if (i) runs.splice(i)
      else out.splice(at)
    }
  }
  // trim whitespace-only edges
  const trimEnd = (p: PastedPara) => {
    p.runs = p.runs.filter((r) => r.t !== 'text' || r.text)
    // (white space can be several runs: before `</body>` and after it)
    for (let last = p.runs[p.runs.length - 1]; last?.t === 'text' && !(last.text = last.text.replace(kept.has(last) ? /(\n) +$/ : /() +$/, '$1')); last = p.runs[p.runs.length - 1]) {
      p.runs.pop()
      if (!file) break
    }
  }
  for (const p of out) {
    const first = p.runs[0]
    if (first?.t === 'text' && !kept.has(first)) first.text = first.text.replace(/^ +/, '')
    // (in a block of HTML of a Markdown file, as a browser shows it: no space beside a `<br>`)
    if (read.away)
      p.runs.forEach((r, i) => {
        if (!breaks.has(r)) return
        const [before, after] = [p.runs[i - 1], p.runs[i + 1]]
        if (before?.t === 'text' && !kept.has(before)) before.text = before.text.replace(/ +$/, '')
        if (after?.t === 'text' && !kept.has(after)) after.text = after.text.replace(/^ +/, '')
      })
    trimEnd(p)
    // A line break that ends a block ends its last line, and no line comes after it (in a document one does): `a<br>` is
    // one line, `<p><br></p>` an empty one.
    const last = p.runs[p.runs.length - 1]
    if (last?.t !== 'text' || !last.text.endsWith('\n')) continue
    last.text = last.text.slice(0, -1)
    // (a file's empty line made by no block of its own, as of a `<div>`: the element is where its `<br>` stands)
    const br = read.from?.get(last) as LElement | undefined
    trimEnd(p)
    // (a save asks where it stands: it is of this paragraph, though it is read as no line of it)
    if (br?.nodeType === 1 && br.tagName === 'BR') p.br = br
    if (!p.runs.length) {
      p.blank = last.d ?? {}
      p.el ??= br?.parent
    }
  }
  const empty = (p: PastedPara) => !p.runs.length && !p.table && !p.atom && !p.blank
  // (a box that held other blocks, or nothing: it shows no line)
  if (boxes.size) {
    let n = 0
    for (const p of out) if (!boxes.has(p) || !empty(p)) out[n++] = p
    out.length = n
  }
  // an item left out here (all it holds is a list, or a heading) is still counted: its list goes on from the next one.
  // (Counted in one pass, and the rest looked through once: a mail can hold any number of such lists)
  const counted = new Map<object, number>()
  let lead = 0
  for (; lead < out.length && empty(out[lead]); lead++) {
    const { listId, start } = out[lead]
    const n = listId && (start ?? counted.get(listId))
    if (listId && n !== undefined) counted.set(listId, Math.min(32767, n + 1))
  }
  out.splice(0, lead)
  // (nothing stands under an item that is not there)
  const there = new Set(out)
  for (const p of out) if (p.under && !there.has(p.under)) delete p.under
  for (const p of out) {
    if (!counted.size) break
    const n = p.listId && counted.get(p.listId)
    if (n === undefined) continue
    p.start ??= n
    counted.delete(p.listId!)
  }
  while (out.length && empty(out[out.length - 1])) out.pop()
  return out
}

/** the text of the page's `<style>` elements */
function styleSheets(root: HNode): string[] {
  const out: string[] = []
  const todo: HNode[] = [root]
  while (todo.length) {
    const n = todo.pop()!
    if ((n as HElement).tagName === 'STYLE') out.push((n as { css?: string }).css ?? n.textContent ?? '')
    // (in the page's order: of two rules that count the same, the later one holds)
    else for (const k of Array.from(n.childNodes).reverse()) if (k.nodeType === 1) todo.push(k)
  }
  return out
}

/** what a table holds in the order it stands on the page: its first THEAD before all rows, its first TFOOT behind them, wherever the two are written (CSS 2, 17.2) */
function partsOf(table: HNode): HNode[] {
  const parts = Array.from(table.childNodes)
  const tags = parts.map((k) => (k as HElement).tagName)
  const [head, foot] = ['THEAD', 'TFOOT'].map((tag) => parts[tags.indexOf(tag)] as HNode | undefined)
  const rows = parts.filter((_, n) => tags[n] === 'TR' || SECTIONS.includes(tags[n]))
  if (!head && (!foot || foot === rows.at(-1))) return parts
  // (a caption and whatever else is no row stays where it is)
  const place = (k: HNode) => (k === head ? 0 : k === foot ? 2 : 1)
  const stands = new Map([...rows].sort((a, b) => place(a) - place(b)).map((k, n) => [rows[n], k]))
  return parts.map((k) => stands.get(k) ?? k)
}

/** the rows of a table (its TR elements, not those of tables inside its cells), as they stand on the page; `within`: gets the THEAD, TBODY or TFOOT each is in */
function tableRows(table: HElement, within?: Map<HElement, HElement>): HElement[] {
  const rows: HElement[] = []
  const find = (n: HNode, kids: ArrayLike<HNode>) => {
    for (const k of Array.from(kids)) {
      if (k.nodeType !== 1) continue
      const t = (k as HElement).tagName
      if (t === 'TR') {
        rows.push(k as HElement)
        if (n !== table) within?.set(k as HElement, n as HElement)
      } else if (t === 'THEAD' || t === 'TBODY' || t === 'TFOOT') find(k, k.childNodes)
    }
  }
  find(table, partsOf(table))
  return rows
}

/** of each row, the one its part of the table ends before (`part`: what it is in): no cell reaches over that (HTML Standard, 4.9.11 and 4.9.12.1) */
export function partEnds<T>(rows: T[], part: (row: T) => unknown): number[] {
  const ends: number[] = new Array(rows.length)
  for (let y = rows.length; y--; ) ends[y] = y + 1 < rows.length && part(rows[y]) === part(rows[y + 1]) ? ends[y + 1] : y + 1
  return ends
}

/** `partEnds` of the rows of `table` (`within`: see `tableRows`). One in no part is in a TBODY with those before it, up to a part, a caption or columns (HTML Standard, 13.2.6.4.13) */
function rowEnds(table: HElement, rows: HElement[], within: Map<HElement, HElement>): number[] {
  const bare = new Map<HNode, number>()
  let n = 0
  for (const k of Array.from(table.childNodes)) {
    const tag = (k as HElement).tagName
    if (tag === 'TR') bare.set(k, n)
    else if (SECTIONS.includes(tag) || tag === 'CAPTION' || tag === 'COLGROUP' || tag === 'COL') n++
  }
  return partEnds(rows, (tr) => within.get(tr) ?? bare.get(tr))
}

const cellsOf = (tr: HElement): HElement[] => Array.from(tr.childNodes).filter((k): k is HElement => k.nodeType === 1 && ((k as HElement).tagName === 'TD' || (k as HElement).tagName === 'TH'))

/** whether the rows of a table stood in another order, or its cells in other columns, before revision 165 of the operations */
function rearranged(table: LElement): boolean {
  const parts = new Map<HElement, HElement>()
  const rows = tableRows(table, parts) as LElement[]
  const ends = rowEnds(table, rows, parts)
  return rows.some((tr, y) => (y > 0 && tr.from < rows[y - 1].from) || (ends[y] < rows.length && cellsOf(tr).some((td) => parseInt(td.getAttribute('rowspan') ?? '1', 10) > ends[y] - y)))
}

/** a width as an attribute or a style says it */
function widthOf(el: HElement): PastedWidth {
  for (const v of [el.style.width, el.getAttribute('width')]) {
    const part = /^\s*(\d+(?:\.\d*)?|\.\d+)\s*%\s*$/.exec(v ?? '')
    if (part && Number(part[1]) > 0) return { part: Math.min(1, Number(part[1]) / 100) }
    // (more than any paper is wide says no more than that)
    const pt = Math.min(lengthPt(v), 10_000)
    if (pt) return { pt }
  }
  return {}
}

/** the widths of the columns of `table`, read as `rows`: those of its `<col>`, else of the first cell in each that is of this column alone and has one */
function columnsOf(table: HElement, rows: PastedCell[][], hidden?: (el: HElement) => boolean | 'unseen'): PastedWidth[] {
  // (what no cell of so many rows says, none of a long table does)
  rows = rows.slice(0, 1000)
  const cols: PastedWidth[] = []
  const add = (times: number, w: PastedWidth) => {
    for (let i = 0; i < times && cols.length < 1000; i++) cols.push(w)
  }
  const count = (el: HElement) => Math.max(1, Math.min(1000, parseInt(el.getAttribute('span') ?? '1', 10) || 1))
  for (const k of Array.from(table.childNodes) as HElement[]) {
    if (k.nodeType !== 1) continue
    // (a hidden column has no cells here either)
    if (hides(k)) continue
    if (k.tagName === 'COL') add(count(k), widthOf(k))
    else if (k.tagName === 'COLGROUP') {
      const own = Array.from(k.childNodes).filter((c): c is HElement => c.nodeType === 1 && (c as HElement).tagName === 'COL')
      // (a group has columns of its own, or says how many it is)
      for (const c of own) if (!hides(c)) add(count(c), { ...widthOf(k), ...widthOf(c) })
      if (!own.length) add(count(k), widthOf(k))
    }
  }
  if (cols.some((w) => w.pt || w.part)) return cols
  const taken: boolean[][] = []
  const out: PastedWidth[] = []
  // (what `rows` was read from)
  const all = shownRows(table, (el) => inTable(el, hidden?.(el)))
  rows.forEach((row, r) => {
    let g = 0
    row.forEach((c, i) => {
      while (taken[r]?.[g]) g++
      for (let y = r; y < Math.min(rows.length, r + c.rowSpan); y++) for (let x = g; x < g + c.colSpan; x++) (taken[y] ??= [])[x] = true
      const w = c.colSpan === 1 && !out[g] ? widthOf(all[r].cells[i].el) : {}
      if (w.pt || w.part) out[g] = w
      g += c.colSpan
    })
  })
  return Array.from(out, (w) => w ?? {})
}

/** whether a row or a cell of a paste is one of its table: a cell that is only not visible keeps its place, empty */
const inTable = (el: HElement, hidden: boolean | 'unseen' | undefined) => !hidden || (hidden === 'unseen' && el.tagName !== 'TR' && !/^T(?:HEAD|BODY|FOOT)$/.test(el.tagName))

interface ShownRow {
  tr: HElement
  /** the part of the table it is in */
  part?: HElement
  cells: { el: HElement; colSpan: number; rowSpan: number }[]
}

/** whether the rows are all of one width */
function even(rows: ShownRow[]): boolean {
  /** of each column, the row in which it is free again */
  const ends: number[] = []
  let width: number | undefined
  return rows.every((row, y) => {
    let g = 0
    for (const c of row.cells) {
      while (ends[g] > y) g++
      for (const to = g + c.colSpan; g < to; g++) {
        // (a span that runs into a cell from above is not one of this table)
        if (ends[g] > y) return false
        ends[g] = y + c.rowSpan
      }
    }
    const n = ends.filter((end) => end > y).length
    return (width ??= n) === n
  })
}

/**
 * The rows of a table that are shown, and of each the cells that are. Where some are not, a span may count what is shown,
 * as a browser does, or what is hidden too: it is taken as the first, unless only the second makes rows of one width.
 * `written`: a span is what is written.
 */
function shownRows(table: HElement, shown: (el: HElement) => boolean, written = false): ShownRow[] {
  const span = (el: HElement, name: string, max: number) => Math.max(1, Math.min(max, parseInt(el.getAttribute(name) ?? '1', 10) || 1))
  const parts = new Map<HElement, HElement>()
  const trs = tableRows(table, parts)
  const to = rowEnds(table, trs, parts)
  const all = trs.map((tr, y) => {
    const part = parts.get(tr)
    return { tr, part, on: shown(tr) && (!part || shown(part)), cells: cellsOf(tr).map((el) => ({ el, on: shown(el), colSpan: span(el, 'colspan', 64), rowSpan: span(el, 'rowspan', Math.min(1000, to[y] - y)) })) }
  })
  const plain = all.filter((r) => r.on).map((r): ShownRow => ({ ...r, cells: r.cells.filter((c) => c.on) }))
  if (written || all.every((r) => r.on && r.cells.every((c) => c.on)) || even(plain)) return plain
  const ends: number[] = []
  /** of each column that has cells of its own, or hidden ones: whether one of its own is shown */
  const columns: (boolean | undefined)[] = []
  const before = [0]
  for (const r of all) before.push(before[before.length - 1] + (r.on ? 1 : 0))
  const counted = all.map((r) => ({ ...r, cells: [] as (ShownRow['cells'][number] & { g: number })[] }))
  all.forEach((row, y) => {
    let g = 0
    for (const { el, on, colSpan, ...c } of row.cells) {
      while (ends[g] > y) g++
      const end = Math.min(all.length, y + c.rowSpan)
      for (let x = g; x < g + colSpan; x++) {
        ends[x] = end
        if (!on) columns[x] ??= false
      }
      if (on && colSpan === 1) columns[g] = true
      const rowSpan = before[end] - before[y]
      // (one that begins in a hidden row and goes on in a shown one stands in that)
      let at = y
      if (on && rowSpan) {
        while (!all[at].on) at++
        counted[at].cells.push({ el, g, colSpan, rowSpan })
      }
      g += colSpan
    }
  })
  const rows = counted.filter((r) => r.on).map((r): ShownRow => ({
    ...r,
    cells: r.cells.sort((a, b) => a.g - b.g).map((c) => ({ ...c, colSpan: Math.max(1, c.colSpan - (c.colSpan > 1 ? columns.slice(c.g, c.g + c.colSpan).filter((x) => x === false).length : 0)) })),
  }))
  return even(rows) ? rows : plain
}

const background = (el: HElement, look: HStyle) => hex(look.backgroundColor) ?? attrHex(el.getAttribute('bgcolor'))

/** `styleOf` in a table that is made as one: the background of the table, a part of it, a row or a cell fills the cells, and is not the text's (nor is what is around the table) */
export function lookIn(el: HElement, base: Ctx): Ctx {
  const s = styleOf(el, base)
  if (!/^T(?:ABLE|R|D|H|HEAD|BODY|FOOT)$/.test(el.tagName)) return s
  const fill = background(el, base.look?.(el) ?? el.style)
  if (fill) {
    // (over a background that is behind the table, the text of a file has that of the cells: the page's is in the
    // document's *Normal* style, which would show in the cells where the text has none of its own)
    if (base.hl && !base.paste) s.hl = fill
    else delete s.hl
    delete s.box
  }
  return s
}

/** `read`: a file's, whose rows and cells that are not shown are left out and whose empty cells have a paragraph */
function tableOf(table: HElement, c: Ctx, rich: boolean, layout: boolean, outerBidi: boolean | undefined, read: Read): PastedCell[][] {
  const file = !!(read.from || read.special)
  const own = !!read.cells
  /** a paste's cells that come without what fills them (into cells of a document): the text keeps the background its cell or table says as CSS, and any other where it would not be read without */
  const bare = !!c.paste && !own
  const back = (el: HElement) => background(el, c.look?.(el) ?? el.style)
  /** what an element of the table gives the text in it */
  const within = (el: HElement, base: Ctx): Ctx => {
    if (layout) return styleIn(el, base, true)
    return bare && /^T(?:ABLE|D|H)$/.test(el.tagName) ? styleOf(el, back(el) ? { ...base, hl: undefined } : base) : lookIn(el, base)
  }
  // (a mail's table may be there for the layout: its background is told by `box`, where the text needs it)
  const tc = within(table, c)
  /** the table, and each part of it: its background, the look its rows take, and where their text stands (asked once: a browser reads a style anew each time) */
  const said = new Map<HElement | undefined, { fill?: string; look: Ctx; place?: Place }>([[undefined, { fill: layout ? undefined : back(table), look: tc, place: read.place }]])
  const partOf = (el: HElement | undefined) => {
    let is = said.get(el)
    if (!is) said.set(el, (is = { fill: back(el!) ?? said.get(undefined)!.fill, look: within(el!, tc), place: read.place && placeOf(el!, read.place) }))
    return is
  }
  // (rows and cells of a file and of a paste that are not shown, by themselves or by the part of the table they are in, are left out)
  const shown = (el: HElement) => (c.paste ? inTable(el, read.hidden!(el)) : !file || !read.hidden!(el))
  // (those of a file are as written: a save goes back to its cells)
  return shownRows(table, shown, !c.paste).map(({ tr, part, cells }) => {
    const of = partOf(part)
    /** (a file's: `place`) */
    const turns = (x: HElement | undefined) => (x && !file ? bidiOf(x, c.look?.(x)) : undefined)
    const rowBidi = turns(tr) ?? turns(part) ?? turns(table) ?? outerBidi
    const rc = within(tr, of.look)
    const around = back(tr) ?? of.fill
    const place = of.place && placeOf(tr, of.place)
    return cells.map(({ el, colSpan, rowSpan }) => {
      const bidi = turns(el) ?? rowBidi
      const says = (x: HElement | undefined) => x && !file && rich ? alignIn(x, c.look?.(x) ?? x.style, read.standard, bidi) : undefined
      // (a header cell is in the middle where nothing says how it is aligned)
      const align = (says(el) ?? says(tr) ?? says(part) ?? read.align) || (!file && rich && el.tagName === 'TH' ? 'center' : undefined)
      const fill = back(el) ?? around
      const cc = within(el, rc)
      if (fill) cc.box = bare ? fill : undefined
      // a table inside a cell comes out as lines of text
      const own = file ? placeOf(el, place!) : undefined
      const paras = c.paste && read.hidden!(el) ? [] : convert(el, cc, rich, false, layout, own ? { ...read, place: own } : { bidi, hidden: read.hidden, picture: read.picture, outside: read.outside, standard: read.standard, anew: read.anew, ...(align ? { align } : {}) })
      if (file) {
        if (!paras.length) paras.push({ runs: [], el: el as LElement, ...(own!.rtl ? { bidi: true } : {}) })
        // (what is typed in it, or in a cell made like it, has the look the cell gives its text)
        const look = (toRun('', cc) as { d?: RunSet }).d
        if (look) for (const p of paras) p.blank ??= look
      }
      return { colSpan, rowSpan, paras, ...(fill ? { fill } : {}), ...(file ? { el: el as LElement } : {}) }
    })
  })
}

export interface HtmlSheetMerge {
  r0: number
  c0: number
  r1: number
  c1: number
}

export interface HtmlSheet {
  name?: string
  rows: string[][]
  merges: HtmlSheetMerge[]
}

/**
 * Plain text of an HTML subtree (cell, caption, or the page around its tables), keeping <br> and block breaks as newlines.
 * With `onTable`, each data table is handed over with the text since the one before it, and the text after the last is returned.
 */
function plainCellText(root: HNode, onTable?: (table: HElement, before: string) => void): string {
  let parts: string[] = []
  const tidy = () =>
    parts
      .join('')
      .replace(/[ \r\f\u00a0]+/g, ' ')
      .replace(/ *\t */g, '\t')
      .replace(/ *\n */g, '\n')
      .replace(/\n+/g, '\n')
      .trim()
  const walk = (n: HNode, depth: number, pre: boolean) => {
    if (depth > MAX_HTML_DEPTH) return
    if (n.nodeType === 3) {
      if (n.textContent) parts.push(pre ? n.textContent : n.textContent.replace(/\s+/g, ' '))
      return
    }
    if (n.nodeType !== 1) return
    const tag = (n as HElement).tagName
    if (SKIP.has(tag) || tag === 'XML') return
    // (a single-column table that lays out the page is read through)
    if (tag === 'TABLE' && onTable && !laysOut(n as HElement)) {
      onTable(n as HElement, tidy())
      parts = []
      return
    }
    if (tag === 'BR') {
      parts.push('\n')
      return
    }
    // (a cell holds no formula: its TeX, between the delimiters that say it is one)
    const math = tag.toUpperCase() === 'MATH' ? formulaOf(n as HElement) : undefined
    if (math) {
      parts.push(math.delim + math.tex.trim() + math.delim)
      return
    }
    if (tag === 'TR') {
      if (parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
      let firstCell = true
      for (const k of Array.from(n.childNodes)) {
        if (k.nodeType === 1 && ((k as HElement).tagName === 'TD' || (k as HElement).tagName === 'TH')) {
          if (!firstCell) parts.push('\t')
          firstCell = false
          for (const child of Array.from(k.childNodes)) walk(child, depth + 2, pre)
        } else if (k.nodeType !== 3 || k.textContent?.trim()) {
          walk(k, depth + 1, pre)
        }
      }
      if (parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
      return
    }
    const block = PASTED_BLOCK.has(tag)
    if (block && parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
    const twice = formulaPictures(n.childNodes)
    for (const k of tag === 'TABLE' ? partsOf(n) : Array.from(n.childNodes)) if (!twice?.pictures.has(k)) walk(k, depth + 1, pre || tag === 'PRE')
    if (block && parts.length && !parts[parts.length - 1].endsWith('\n')) parts.push('\n')
  }
  for (const k of Array.from(root.childNodes)) walk(k, 0, false)
  return tidy()
}

const textRows = (text: string): string[][] =>
  text
    .split('\n')
    .map((l) => [l.trim()])
    .filter(([l]) => l)

/**
 * Extracts top-level HTML tables into spreadsheet sheets (one sheet per <table>, with colspan/rowspan merges).
 * The text around them is kept as rows: above the table it comes before, or below the last one.
 */
export function htmlToSheets(html: string, root = parseHtml(html)): HtmlSheet[] {
  const tables: { table: HElement; above: string[][] }[] = []
  const rest = textRows(plainCellText(root, (table, before) => tables.push({ table, above: textRows(before) })))
  if (!tables.length) return [{ rows: rest, merges: [] }]
  return tables.map(({ table, above }, i) => {
    const caption = Array.from(table.childNodes).find((k): k is HElement => k.nodeType === 1 && (k as HElement).tagName === 'CAPTION')
    const title = caption ? plainCellText(caption) : ''
    const name = (caption ? title : table.getAttribute('data-sheet-name') ?? table.getAttribute('title') ?? '').trim() || undefined
    const parts = new Map<HElement, HElement>()
    const trs = tableRows(table, parts)
    const ends = rowEnds(table, trs, parts)
    // a caption that does not fit a sheet name is kept whole
    const rows = title.length > 31 || /[\\/?*[\]:\n]/.test(title) ? [...above, ...textRows(title)] : above
    const top = rows.length
    const merges: HtmlSheetMerge[] = []
    // exclusive row index until which column c is covered by a rowspan from above
    const coveredUntil: number[] = []
    trs.forEach((tr, r) => {
      const row: string[] = []
      let c = 0
      const skipCovered = () => {
        while ((coveredUntil[c] ?? 0) > r) {
          row[c] = ''
          c++
        }
      }
      for (const td of cellsOf(tr)) {
        skipCovered()
        const wantAcross = Math.max(1, Math.min(100, parseInt(td.getAttribute('colspan') ?? '1', 10) || 1))
        // stop before any column already covered by a rowspan above so emitted merges never overlap
        let across = 1
        while (across < wantAcross && !((coveredUntil[c + across] ?? 0) > r)) across++
        const wantDown = Math.max(1, Math.min(10_000, parseInt(td.getAttribute('rowspan') ?? '1', 10) || 1))
        const down = Math.min(wantDown, ends[r] - r)
        row[c] = plainCellText(td)
        for (let i = 1; i < across; i++) row[c + i] = ''
        if (down > 1) for (let i = 0; i < across; i++) coveredUntil[c + i] = r + down
        if (across > 1 || down > 1) merges.push({ r0: top + r, c0: c, r1: top + r + down - 1, c1: c + across - 1 })
        c += across
      }
      skipCovered()
      rows.push(row)
    })
    if (i === tables.length - 1) for (const row of rest) rows.push(row)
    return { ...(name ? { name } : {}), rows, merges }
  })
}

// ---------------------------------------------------------------- DOM-free parser (worker)

/** where a node of the light parser stands in the text it is read from */
export interface LElement extends HElement {
  childNodes: LNode[]
  parent?: LElement
  /** the start tag (`from`..`inner`), what it holds, the end tag (`innerEnd`..`to`; empty when the file leaves it out) */
  from: number
  inner: number
  innerEnd: number
  to: number
  /** a `<style>`'s text (it is not a text node: nothing of it is read as the page's) */
  css?: string
  /** of a `<p>`: it is a `</p>` with none to end, where a browser has an empty paragraph: the line before it ends, and no more */
  lone?: true
  /** of a form: it stands among the parts of a table, where a browser ends it at once and shows nothing of it */
  unshown?: true
  /** of the root: it was read as another page before revision 165 of the operations (see `MISNESTED_REV`), for tags that are out of place, the order of a table, its characters or a `<q>` */
  misnested?: true
  /** of the root: where the end tags are that end nothing ([from, to, from, to…]) */
  strays?: number[]
}
export interface LText extends HNode {
  nodeType: 3
  textContent: string
  childNodes: []
  parent?: LElement
  /** the stretches of the source the text is read from, as [from, to, from, to…] */
  segs: number[]
  /** a quotation mark of the `<q>` it is in: nothing of the source says it (`fixed`: see htmlquotes.ts) */
  mark?: 'open' | 'close'
  fixed?: boolean
}
export type LNode = LElement | LText

export const VOID = new Set(['AREA', 'BASE', 'BR', 'COL', 'EMBED', 'HR', 'IMG', 'INPUT', 'KEYGEN', 'LINK', 'META', 'PARAM', 'SOURCE', 'TRACK', 'WBR'])
/** content is text up to the end tag (only TEXTAREA's is shown) */
const RAW = new Set(['SCRIPT', 'STYLE', 'TEXTAREA', 'TITLE', 'XMP', 'IFRAME', 'NOEMBED', 'NOFRAMES', 'NOSCRIPT'])
const HEAD_CONTENT = new Set(['BASE', 'LINK', 'META', 'NOSCRIPT', 'SCRIPT', 'STYLE', 'TEMPLATE', 'TITLE'])
/** start tags that end an open paragraph */
const ENDS_P = new Set([
  'ADDRESS', 'ARTICLE', 'ASIDE', 'BLOCKQUOTE', 'DD', 'DETAILS', 'DIV', 'DL', 'DT', 'FIELDSET', 'FIGCAPTION', 'FIGURE', 'FOOTER', 'FORM',
  'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'HEADER', 'HGROUP', 'HR', 'LI', 'MAIN', 'MENU', 'NAV', 'OL', 'P', 'PRE', 'SECTION', 'TABLE', 'UL',
])
const SCOPE = ['TABLE', 'TD', 'TH', 'CAPTION', 'HTML', 'TEMPLATE', 'OBJECT', 'BUTTON']
const HEADING = /^H[1-6]$/
const HEADINGS = ['H1', 'H2', 'H3', 'H4', 'H5', 'H6']
const SECTIONS = ['THEAD', 'TBODY', 'TFOOT']
const TABLE_ROOT = ['TABLE', 'TEMPLATE']
/** the parts of a table: `like`, the open ones that the start tag of each usually ends; `within`, what it stands in, where it ends all that is open */
const TABLE_PART = new Map<string, { like: string[]; within: string[] }>()
for (const tag of ['CAPTION', 'COLGROUP']) TABLE_PART.set(tag, { like: [], within: TABLE_ROOT })
TABLE_PART.set('COL', { like: [], within: ['COLGROUP', ...TABLE_ROOT] })
for (const tag of SECTIONS) TABLE_PART.set(tag, { like: SECTIONS, within: TABLE_ROOT })
TABLE_PART.set('TR', { like: ['TR'], within: [...SECTIONS, ...TABLE_ROOT] })
const IN_ROW = ['TD', 'TH']
for (const tag of IN_ROW) TABLE_PART.set(tag, { like: IN_ROW, within: ['TR', ...SECTIONS, ...TABLE_ROOT] })
/** those that hold text, and whatever else a page does; the others hold only parts, and these */
const HOLDS_TEXT = ['TD', 'TH', 'CAPTION', 'TEMPLATE']
const AMONG_PARTS = new Set(['STYLE', 'SCRIPT', 'TEMPLATE', 'FORM'])
const HOLDS_PARTS = new Set(['TABLE', ...SECTIONS, 'TR'])
/** what an end tag does not reach out of: a table and its cells, where one is open (cells outside of any are none), and of an item of a list the list */
const scopeOf = (tag: string, inTable: boolean): string[] =>
  tag === 'TEMPLATE' ? [] : tag === 'LI' ? (inTable ? ITEM_SCOPE : ['UL', 'OL']) : !inTable ? [] : tag === 'TABLE' || TABLE_PART.has(tag) ? TABLE_ROOT : END_SCOPE
const END_SCOPE = ['TABLE', ...HOLDS_TEXT]
const ITEM_SCOPE = [...END_SCOPE, 'UL', 'OL']

/** the elements that begin and end a line of the page */
const LINES = new Set([...BLOCK, 'TD', 'TH', 'HEAD', 'BODY', 'HTML', '#ROOT'])
const endsLine = (n: LNode): boolean => n.nodeType === 1 && LINES.has((n as LElement).tagName)
/** what leaves a `</p>` before it waiting for the text behind it: these show nothing, and more text may come to stand before a table */
const KEEPS_LINE = new Set([...HEAD_CONTENT, 'TABLE'])
const blank = (n: LNode): boolean => n.nodeType === 3 && !/[^ \t\r\n\f]/.test(n.textContent!)

const ENTITY = /&(?:#(\d{1,7})|#[xX]([0-9a-fA-F]{1,6})|([A-Za-z][A-Za-z0-9]{1,31}));?/g
/** what the numbers 128 to 159 stand for: the characters of Windows-1252, which old programs meant */
const C1 = '€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008dŽ\u008f\u0090‘’“”•–—˜™š›œ\u009džŸ'

/**
 * What the character reference `m` stands for, and how much of it is one: of `&copy2024` only `&copy` (HTML Standard,
 * 13.2.5.72 to 80). Undefined when it is none, as a name without its ";" in the value of an attribute (`value`) before
 * a letter, a digit or a "=": `?a=1&copy=2` is an address. `anew`: see `decodeEntities`.
 */
function entity([m, dec, hx, name]: Iterable<string>, value = false, next?: string, anew?: () => void): [text: string, length: number] | undefined {
  if (!name) {
    const cp = dec ? Number(dec) : parseInt(hx, 16)
    const old = C1[cp - 128]
    if (old) anew?.()
    return [old ?? (cp > 0 && cp <= 0x10ffff && (cp < 0xd800 || cp > 0xdfff) ? String.fromCodePoint(cp) : '\ufffd'), m.length]
  }
  const ended = m.endsWith(';')
  const whole = namedEntity(name, ended)
  if (whole !== undefined) {
    if (!value || ended || next !== '=') return [whole, m.length]
    anew?.()
    return undefined
  }
  for (let k = value ? 0 : Math.min(name.length - 1, 6); k > 1; k--) {
    const c = namedEntity(name.slice(0, k), false)
    if (c === undefined) continue
    anew?.()
    return [c, k + 1]
  }
}

/** the text with its character references read; `value`: that of an attribute; `anew`: told of each that was read otherwise before revision 165 of the operations (see `MISNESTED_REV`) */
export function decodeEntities(s: string, value = false, anew?: () => void): string {
  if (!s.includes('&')) return s
  return s.replace(ENTITY, (m, dec, hx, name, at: number) => {
    const is = entity([m, dec, hx, name], value, s[at + m.length], anew)
    return is ? is[0] + m.slice(is[1]) : m
  })
}

/** the decoded characters of `html[from, to)`, each with the stretch of the source that stands for it */
export function sourceChars(html: string, from: number, to: number): { c: string; s: number; e: number }[] {
  const out: { c: string; s: number; e: number }[] = []
  const raw = html.slice(from, to)
  let at = 0
  const plain = (end: number) => {
    for (; at < end; at++) out.push({ c: raw[at], s: from + at, e: from + at + 1 })
  }
  for (const m of raw.matchAll(ENTITY)) {
    plain(m.index)
    const is = entity(m, false)
    if (!is) continue
    const [c, n] = is
    // (a character of two units: the second takes nothing of the source)
    for (let k = 0; k < c.length; k++) out.push({ c: c[k], s: from + (k ? m.index + n : m.index), e: from + m.index + n })
    at = m.index + n
  }
  plain(raw.length)
  return out
}

/** inline `style` declarations, camel-cased like CSSStyleDeclaration's properties */
function parseStyle(css: string | null): HStyle {
  const st: Record<string, string> = {}
  if (!css) return st
  for (const decl of css.split(';')) {
    const k = decl.indexOf(':')
    if (k < 0) continue
    const prop = decl.slice(0, k).trim().toLowerCase()
    const v = decl.slice(k + 1).replace(/!\s*important\s*$/i, '').trim()
    if (!v) continue
    st[prop.replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase())] = v
    if (prop === 'background') {
      st.backgroundColor ??= backgroundOf(v)
    }
  }
  return st as HStyle
}

const ATTR = /([^\s"'<>/=]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g

export function element(tagName: string, attrText: string, from = -1, inner = -1, anew?: () => void): LElement {
  const attrs = new Map<string, string>()
  for (const m of attrText.matchAll(ATTR)) {
    const name = m[1].toLowerCase()
    if (!attrs.has(name)) attrs.set(name, decodeEntities(m[2] ?? m[3] ?? m[4] ?? '', true, anew))
  }
  return { nodeType: 1, tagName, textContent: null, childNodes: [], from, inner, innerEnd: inner, to: inner, style: parseStyle(attrs.get('style') ?? null), getAttribute: (n) => attrs.get(n.toLowerCase()) ?? null }
}

/**
 * A forgiving HTML parser for where there is no DOMParser (the worker): elements, text and entities, with the
 * end tags HTML lets a file leave out (paragraphs, list items, table rows and cells, the head). `file`: of a file to be
 * saved, where `</body>` and `</html>` end nothing: what follows them is still in the body, as browsers read it.
 */
export function parseHtml(html: string, file = false): LElement {
  const root = element('#ROOT', '', 0, 0)
  root.innerEnd = root.to = html.length
  const anew = () => void (root.misnested = true)
  const stack: LElement[] = [root]
  const top = () => stack[stack.length - 1]
  /** where the tag being read begins (and, an end tag, where it ends): what it closes ends there */
  let tagAt = 0
  let tagEnd = 0
  /** the body and the page that were closed: they stay open (`file`) */
  const closed = new Set<LElement>()
  /** by the element it is in, a `</p>` that had none to end: it comes into the tree only where text goes on behind it */
  const lone = new Map<LElement, LElement>()
  /** how many tables and templates are open */
  let tables = 0
  /** whether there is a `<q>` */
  let quotes = false
  const popTo = (k: number, ended?: LElement) => {
    while (stack.length > Math.max(k, 1)) {
      const el = stack.pop()!
      if (TABLE_ROOT.includes(el.tagName)) tables--
      if (el.tagName === 'TABLE' && !root.misnested && rearranged(el)) anew()
      if (closed.has(el)) continue
      el.innerEnd = tagAt
      el.to = el === ended ? tagEnd : tagAt
      // (the text behind an element in the line goes on in that line)
      const p = lone.get(el)
      if (p && !endsLine(el)) lone.set(top(), Object.assign(p, { from: el.to, inner: el.to, innerEnd: el.to, to: el.to }))
      lone.delete(el)
    }
  }
  /** where in the stack the nearest open `tags` element is; 0: there is none, or one of `until` comes first */
  const nearest = (tags: string[], until: string[]): number => {
    for (let k = stack.length - 1; k > 0; k--) {
      const t = stack[k].tagName
      if (tags.includes(t)) return k
      if (until.includes(t)) return 0
    }
    return 0
  }
  /** closes that element, and says whether there is one */
  const closeIn = (tags: string[], until: string[]): boolean => {
    const k = nearest(tags, until)
    if (k) popTo(k)
    return k > 0
  }
  const leaveHead = () => closeIn(['HEAD'], [])
  /**
   * Where the page has come to: an element, and the place in it. What is in a table but in none of its cells (`loose`)
   * goes before the table, the last node there: no row can hold it, and browsers show it so (HTML Standard, 13.2.6.1,
   * "foster parenting").
   */
  const spot = (loose: boolean): [LElement, number] => {
    const table = loose && HOLDS_PARTS.has(top().tagName) ? nearest(['TABLE'], ['TEMPLATE']) : 0
    const box = table ? stack[table].parent! : top()
    return [box, box.childNodes.length - (table ? 1 : 0)]
  }
  const put = (n: LNode, loose: boolean) => {
    const [box, at] = spot(loose)
    if (at < box.childNodes.length) root.misnested = true
    const last = box.childNodes[at - 1] as LText | undefined
    const p = lone.get(box)
    if (p && !blank(n) && (n.nodeType === 3 || !KEEPS_LINE.has((n as LElement).tagName))) {
      lone.delete(box)
      if (!endsLine(n) && !endsLine((last && blank(last) ? box.childNodes[at - 2] : last) ?? box)) {
        root.misnested = true
        put(p, loose)
        return put(n, loose)
      }
    }
    if (n.nodeType === 3 && last?.nodeType === 3) {
      last.textContent += n.textContent
      last.segs.push(...(n as LText).segs)
      return
    }
    n.parent = box
    if (at < box.childNodes.length) box.childNodes.splice(at, 0, n)
    else box.childNodes.push(n)
  }
  /** the columns of a table end where something else begins */
  const leaveColumns = () => {
    if (top().tagName !== 'COLGROUP') return
    popTo(stack.length - 1)
    root.misnested = true
  }
  const text = (raw: string, at: number) => {
    if (!raw) return
    tagAt = at
    if (/\S/.test(raw)) leaveHead()
    const t = decodeEntities(raw, false, anew)
    const shows = /[^ \t\r\n\f]/.test(t)
    if (shows) leaveColumns()
    put({ nodeType: 3, textContent: t, childNodes: [], segs: [at, at + raw.length] }, shows)
  }
  const open = (tag: string, attrText: string, inner: number) => {
    if (!HEAD_CONTENT.has(tag) && tag !== 'HEAD' && tag !== 'HTML') leaveHead()
    if (tag !== 'COL' && tag !== 'TEMPLATE') leaveColumns()
    // (a form around the rows of a table holds none of them: it is empty)
    const empty = tag === 'FORM' && nearest(['TABLE'], HOLDS_TEXT) > 0
    // (a table right in another one, not in a cell of it, ends that one)
    if (empty || (tag === 'TABLE' && closeIn(['TABLE'], HOLDS_TEXT))) root.misnested = true
    if (ENDS_P.has(tag) && !empty) closeIn(['P'], SCOPE)
    const part = TABLE_PART.get(tag)
    if (part && tables) {
      const k = nearest(part.within, []) + 1
      if (k < stack.length && !part.like.includes(stack[k].tagName)) root.misnested = true
      popTo(k)
      // (a cell that is in no row begins one)
      if ((tag === 'TD' || tag === 'TH') && top().tagName !== 'TR' && top().tagName !== 'TEMPLATE') {
        const row = element('TR', '', tagAt, tagAt)
        put(row, false)
        if (stack.length < MAX_HTML_DEPTH) stack.push(row)
        root.misnested = true
      }
    } else if (part) closeIn(part.like, part.like === IN_ROW ? ['TR'] : part.within)
    else if (tag === 'LI') closeIn(['LI'], [...SCOPE, 'UL', 'OL'])
    else if (tag === 'DD' || tag === 'DT') closeIn(['DD', 'DT'], [...SCOPE, 'DL'])
    else if (tag === 'OPTION') closeIn(['OPTION'], ['SELECT'])
    else if (HEADING.test(tag) && HEADING.test(top().tagName)) popTo(stack.length - 1)
    const el = element(tag, attrText, tagAt, inner, anew)
    quotes ||= tag === 'Q'
    put(el, !part && !AMONG_PARTS.has(tag) && !(tag === 'INPUT' && /^hidden$/i.test(el.getAttribute('type') ?? '')))
    if (empty && HOLDS_PARTS.has(el.parent!.tagName)) el.unshown = true
    // nested deeper than a browser's own parser allows: what follows stays at this depth
    // (in MathML `<mspace/>` is all of the element, as a browser reads it)
    const closedAtOnce = empty || (attrText.endsWith('/') && (tag === 'MATH' || stack.some((x) => x.tagName === 'MATH')))
    if (!VOID.has(tag) && !closedAtOnce && stack.length < MAX_HTML_DEPTH) {
      stack.push(el)
      if (TABLE_ROOT.includes(tag)) tables++
    }
    return el
  }
  const n = html.length
  /** where the end tags begin that end the page: nothing is behind them, so they end whatever is open */
  const foot = n - (/(?:<\/(?:body|html)\s*>\s*)+$/i.exec(html.slice(-99))?.[0].length ?? 0)
  let i = html.charCodeAt(0) === 0xfeff ? 1 : 0
  while (i < n) {
    const lt = html.indexOf('<', i)
    if (lt < 0) {
      text(html.slice(i), i)
      break
    }
    text(html.slice(i, lt), i)
    tagAt = i = lt
    if (html.startsWith('<!--', i)) {
      const e = html.indexOf('-->', i + 4)
      i = e < 0 ? n : e + 3
      continue
    }
    const next = html[i + 1]
    if (next === '!' || next === '?') {
      const e = html.indexOf('>', i)
      i = e < 0 ? n : e + 1
      continue
    }
    const end = next === '/'
    const nameAt = i + (end ? 2 : 1)
    const m = /^[A-Za-z][^\s/>]*/.exec(html.slice(nameAt, nameAt + 64))
    if (!m) {
      text('<', i)
      i++
      continue
    }
    // the tag ends at the first ">" outside a quoted attribute value
    let j = nameAt + m[0].length
    for (let q = ''; j < n; j++) {
      const ch = html[j]
      if (q) {
        if (ch === q) q = ''
      } else if (ch === '"' || ch === "'") q = ch
      else if (ch === '>') break
    }
    const tag = m[0].toUpperCase()
    const attrText = html.slice(nameAt + m[0].length, j)
    i = Math.min(j + 1, n)
    if (end) {
      tagEnd = i
      // (an end tag in a cell ends nothing outside of the table: `<div><table><tr><td>a</div>b` has the `b` in the cell)
      const scope = tagAt < foot ? scopeOf(tag, tables > 0) : []
      // (that of any heading ends the one that is open)
      const k = nearest(HEADING.test(tag) ? HEADINGS : [tag], scope)
      const el = stack[k]
      if (k && el.tagName !== tag) anew()
      if (tag === 'BR') {
        // (a browser reads it as a `<br>`)
        open(tag, '', i)
        root.misnested = true
      } else if (!k) {
        // (rows right in a table are in a `<tbody>` that a browser makes: its end tag ends the last one)
        const row = tag === 'TBODY' ? nearest(['TR'], TABLE_ROOT) : 0
        if (row && stack[row - 1].tagName === 'TABLE') popTo(row)
        if (row || (scope.length && nearest([tag], []))) root.misnested = true
        if (tag !== 'P') {
          ;(root.strays ??= []).push(tagAt, tagEnd)
          continue
        }
        leaveColumns()
        lone.set(spot(true)[0], Object.assign(element(tag, '', tagAt, tagAt), { to: tagEnd, lone: true as const }))
      } else if (!file || (tag !== 'BODY' && tag !== 'HTML')) popTo(k, el)
      else {
        popTo(k + 1)
        if (!closed.has(el)) [el.innerEnd, el.to] = [tagAt, tagEnd]
        closed.add(el)
      }
      continue
    }
    const el = open(tag, attrText, i)
    if (RAW.has(tag)) {
      const close = new RegExp(`</${tag}[\\s/>]`, 'ig')
      close.lastIndex = i
      const e = close.exec(html)
      const content = html.slice(i, e ? e.index : n)
      if (tag === 'TEXTAREA') {
        const shown = content.replace(/^\r?\n/, '')
        text(shown, i + content.length - shown.length)
      }
      if (top() === el) stack.pop()
      el.innerEnd = i + content.length
      if (tag === 'STYLE') el.css = content
      i = e ? (html.indexOf('>', e.index) + 1 || n) : n
      el.to = i
    } else if (tag === 'PRE' || tag === 'LISTING') {
      // a newline right after the start tag is not content
      if (html[i] === '\r') i++
      if (html[i] === '\n') i++
    }
  }
  tagAt = n
  popTo(1)
  if (quotes) quoteMarks(root, styleSheets(root), (el) => isBlock(el as LElement), (el, { open, close, fixed }) => {
    const q = el as LElement
    const mark = (said: string, at: number, mark: LText['mark']): LText[] => (said ? [{ nodeType: 3, textContent: said, childNodes: [], parent: q, segs: [at, at], mark, fixed }] : [])
    q.childNodes = [...mark(open, q.inner, 'open'), ...q.childNodes, ...mark(close, q.innerEnd, 'close')]
    anew()
  })
  return root
}

/** a page of the clipboard as the browser parsed it, with the marks of its `<q>` elements in the text */
export function quoted(page: Document): Document {
  if (page.querySelector('q')) quoteMarks(page, styleSheets(page), (el) => isBlock(el as LElement), (el, { open, close }) => {
    const q = el as unknown as Element
    q.prepend(open)
    q.append(close)
  })
  return page
}
