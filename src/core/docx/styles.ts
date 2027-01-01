import { applyTint, BLACK_INK, hexToRgb, type RGB, rgbToHex, WHITE_INK } from '../color'
import { cssFont } from '../fonts'
import { lineCount, styleOf, thickness } from './border-lines'
import type { Theme } from '../theme'
import { kid, kids, num, onOff, path, type XEl } from '../xml'
import type { Border, CanonStyle, ParaStyle, RunStyle, StyleInfo, StyleText, TableLook, TableRegion, TabLeader, TabStop } from './types'
import { dict, own } from '../dict'
import { marksSaid, marksStyled } from './marks'
import { overStyles } from './toggle'

export const HIGHLIGHT: Record<string, string> = dict({
  yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff',
})

/** a WordprocessingML color (six hex digits; `auto` and anything else: none) as `#rrggbb` */
export const hexColor = (v: string | undefined): string | undefined =>
  v && v !== 'auto' && /^[0-9a-fA-F]{6}$/.test(v) ? '#' + v.toLowerCase() : undefined

const THEME_NAMES: Record<string, string> = dict({
  dark1: 'dk1', text1: 'dk1', light1: 'lt1', background1: 'lt1', dark2: 'dk2', text2: 'dk2', light2: 'lt2', background2: 'lt2', hyperlink: 'hlink', followedHyperlink: 'folHlink',
})
/** the color `w:themeColor` names, made lighter or darker by `w:themeTint` or `w:themeShade` (two hex digits: what stays of it) */
export function themeHex(theme: Theme, a: Record<string, string>): string | undefined {
  const color = own(theme.colors, THEME_NAMES[a.themeColor] ?? a.themeColor)
  if (!color) return undefined
  const part = (v: string | undefined) => (/^[0-9a-f]{2}$/i.test(v ?? '') ? parseInt(v!, 16) / 255 : 1)
  return applyTint(applyTint(color, part(a.themeShade) - 1), 1 - part(a.themeTint))
}

/** the share of `w:color` in a shading pattern (0 to 1; `pct12`, `pct37`… have a half more); stripes and crosses: a quarter, as from a DOC file */
function patternShare(val: string | undefined): number {
  if (val === 'solid') return 1
  const pct = /^pct(\d{1,3})$/.exec(val ?? '')?.[1]
  if (pct) return Math.min(100, Number(pct) + (/^(?:12|37|62|87)$/.test(pct) ? 0.5 : 0)) / 100
  return /^(?:thin)?(?:horz|vert|diag|reverseDiag)(?:Stripe|Cross)$/i.test(val ?? '') ? 0.25 : 0
}

/** the color a `w:shd` shows: its fill, or for a pattern the mix of its two colors (`auto`: black on white) */
export function shading(el: XEl | undefined): string | undefined {
  if (!el) return undefined
  const fill = hexColor(el.a.fill)
  const share = patternShare(el.a.val)
  if (!share) return fill
  const [back, fore] = [hexToRgb(fill ?? WHITE_INK), hexToRgb(hexColor(el.a.color) ?? BLACK_INK)]
  return rgbToHex(back.map((c, i) => c + (fore[i] - c) * share) as RGB)
}

export function border(el: XEl | undefined): Border | undefined | null {
  if (!el) return undefined
  const v = el.a.val
  if (!v || v === 'nil' || v === 'none') return null
  const style = styleOf(v)
  // (a single line is no thinner than half a point, a line of one of several than Word's thinnest)
  const sz = Math.max(lineCount(style) > 1 ? 0.25 : 0.5, (num(el.a.sz) ?? 4) / 8)
  const space = num(el.a.space)
  return { w: thickness(style, sz), style, color: hexColor(el.a.color) ?? '#000000', ...(space ? { space: Math.max(0, Math.min(space, 31)) } : {}) }
}

export const borderCss = (b: Border | null | undefined): string | undefined =>
  b === null ? 'none' : b ? `${b.w}pt ${b.style} ${b.color}` : undefined

const EMPHASIS: Record<string, RunStyle['em']> = dict({ dot: 'dot', comma: 'comma', circle: 'circle', underDot: 'underDot' })

/** the font an rFonts element names for Latin text (theme fonts resolved) */
export function fontName(rf: XEl, theme: Theme): string | undefined {
  return themeFont(rf.a.asciiTheme ?? rf.a.hAnsiTheme, theme) ?? rf.a.ascii ?? rf.a.hAnsi
}
/** the font of the theme such an attribute stands for: `minorHAnsi`, `majorEastAsia`, `minorBidi`, … */
function themeFont(name: string | undefined, theme: Theme): string | undefined {
  if (!name) return undefined
  const kind = name.startsWith('major') ? 'major' : 'minor'
  return (/EastAsia$/.test(name) ? theme.ea?.[kind] : /Bidi$/.test(name) ? theme.cs?.[kind] : undefined) || theme[kind]
}


/*
 * "None" is a value: a color `auto`, a highlight `none`, a shading that shows nothing, a border `nil`, a letter spacing
 * of 0 win over what a style says. Read, such a property is there with the value undefined, so that `merge` puts it over
 * the style's; who uses the result sees no property. A property the element says nothing of has no key.
 */
export function readRPr(rPr: XEl | undefined, theme: Theme): RunStyle {
  const s: RunStyle = {}
  if (!rPr) return s
  for (const c of rPr.c) {
    switch (c.n) {
      case 'b': s.b = onOff(c); break
      case 'i': s.i = onOff(c); break
      case 'strike': s.strike = onOff(c); break
      case 'dstrike': s.dstrike = onOff(c); break
      case 'caps': s.caps = onOff(c); break
      case 'smallCaps': s.smallCaps = onOff(c); break
      case 'vanish': s.vanish = onOff(c); break
      case 'u': s.u = c.a.val ?? 'single'; s.uc = hexColor(c.a.color); break
      case 'outline': s.outline = onOff(c); break
      case 'shadow': s.shadow = onOff(c); break
      case 'emboss': s.emboss = onOff(c); break
      case 'imprint': s.imprint = onOff(c); break
      case 'bdr': s.bdr = border(c) ?? undefined; break
      case 'position': { const v = num(c.a.val); if (v !== undefined) s.pos = v ? Math.max(-1584, Math.min(1584, v / 2)) : undefined; break }
      case 'em': s.em = EMPHASIS[c.a.val]; break
      case 'color': { const col = hexColor(c.a.val); if (col || c.a.val === 'auto') s.color = col; break }
      case 'sz': { const v = num(c.a.val); if (v) s.sz = v / 2; break }
      case 'rFonts': {
        // (each script on its own: what the element leaves out the style says)
        const f = cssFont(fontName(c, theme))
        if (f) s.font = f
        const ea = cssFont((c.a.eastAsiaTheme && theme.ea?.[c.a.eastAsiaTheme.startsWith('major') ? 'major' : 'minor']) || c.a.eastAsia)
        if (ea) s.fontEa = ea
        const cs = cssFont((c.a.cstheme && theme.cs?.[c.a.cstheme.startsWith('major') ? 'major' : 'minor']) || c.a.cs)
        if (cs) s.fontCs = cs
        if (c.a.hint) s.hintEa = c.a.hint === 'eastAsia'
        break
      }
      case 'szCs': { const v = num(c.a.val); if (v) s.szCs = v / 2; break }
      case 'bCs': s.bCs = onOff(c); break
      case 'iCs': s.iCs = onOff(c); break
      case 'rtl': s.rtl = onOff(c); break
      case 'cs': s.cs = onOff(c); break
      case 'highlight': { const h = HIGHLIGHT[c.a.val]; if (h || c.a.val === 'none') s.hl = h; break }
      case 'shd': s.shd = shading(c); break
      case 'lang': {
        if (c.a.val) s.lang = c.a.val
        if (c.a.eastAsia) s.langEa = c.a.eastAsia
        if (c.a.bidi) s.langBidi = c.a.bidi
        break
      }
      case 'vertAlign': s.va = c.a.val === 'superscript' ? 'sup' : c.a.val === 'subscript' ? 'sub' : undefined; break
      case 'spacing': { const v = num(c.a.val); if (v !== undefined) s.spacing = v ? v / 20 : undefined; break }
      case 'kern': { const v = num(c.a.val); if (v !== undefined) s.kern = v > 0 ? v / 2 : undefined; break }
      // (w14: 'standard', 'standardContextual', …, 'all' have the standard ones; 'none', 'contextual', … have not)
      case 'ligatures': s.lig = /^(standard|all)/.test(c.a.val ?? '') || undefined; break
    }
  }
  return s
}

export interface NumPr {
  numId: string
  ilvl: number
}

export interface PPrResult {
  ps: ParaStyle
  styleId?: string
  numPr?: NumPr
  sectPr?: XEl
}

export function readPPr(pPr: XEl | undefined): PPrResult {
  const ps: ParaStyle = {}
  const out: PPrResult = { ps }
  if (!pPr) return out
  for (const c of pPr.c) {
    switch (c.n) {
      case 'pStyle': out.styleId = c.a.val; break
      case 'numPr': {
        const id = kid(c, 'numId')?.a.val
        if (id !== undefined) out.numPr = { numId: id, ilvl: num(kid(c, 'ilvl')?.a.val, 0)! }
        break
      }
      case 'jc': {
        const v = c.a.val
        // 'distribute' (scattered): kept apart from 'both' (justified): its last line is stretched as well
        ps.align = v === 'center' ? 'center' : v === 'right' || v === 'end' ? 'right' : v === 'both' ? 'justify' : v === 'distribute' ? 'distribute' : 'left'
        break
      }
      case 'tabs': {
        const tabs: TabStop[] = []
        for (const t of kids(c, 'tab')) {
          const pos = num(t.a.pos)
          const v = t.a.val
          // (a bar tab draws a line and stops no tab: left out)
          if (pos === undefined || v === 'bar' || tabs.length >= 200) continue
          const a = v === 'clear' ? 'clear' : v === 'center' ? 'center' : v === 'right' || v === 'end' ? 'right' : v === 'decimal' ? 'decimal' : 'left'
          const ld = tabLeader(t.a.leader)
          tabs.push(ld ? { pos: pos / 20, a, ld } : { pos: pos / 20, a })
        }
        if (tabs.length) ps.tabs = tabs.sort((x, y) => x.pos - y.pos)
        break
      }
      case 'ind': {
        const l = num(c.a.left ?? c.a.start)
        const r = num(c.a.right ?? c.a.end)
        if (l !== undefined) ps.indL = l / 20
        if (r !== undefined) ps.indR = r / 20
        const hang = num(c.a.hanging)
        const first = num(c.a.firstLine)
        if (hang !== undefined) ps.indFirst = -hang / 20
        else if (first !== undefined) ps.indFirst = first / 20
        break
      }
      case 'spacing': {
        const b = num(c.a.before)
        const a = num(c.a.after)
        // (a space and whether it is automatic are two things, each its own or the style's: `w:before` is what counts once
        // `w:beforeAutospacing` is off. Off is said, `undefined`, to take it from the style.)
        const auto = (v: string) => (v === '1' || v === 'true' || v === 'on' ? true : undefined)
        if (b !== undefined) ps.before = b / 20
        if (a !== undefined) ps.after = a / 20
        if (c.a.beforeAutospacing !== undefined) ps.beforeAuto = auto(c.a.beforeAutospacing)
        if (c.a.afterAutospacing !== undefined) ps.afterAuto = auto(c.a.afterAutospacing)
        const line = num(c.a.line)
        if (line !== undefined) {
          const rule = (c.a.lineRule as ParaStyle['lineRule']) ?? 'auto'
          ps.lineRule = rule
          ps.line = rule === 'auto' ? line / 240 : line / 20
        }
        break
      }
      case 'shd': ps.shd = shading(c); break
      case 'pBdr': {
        const t = border(kid(c, 'top'))
        const b = border(kid(c, 'bottom'))
        const l = border(kid(c, 'left') ?? kid(c, 'start'))
        const r = border(kid(c, 'right') ?? kid(c, 'end'))
        const m = border(kid(c, 'between'))
        // (null: the side is said to have none)
        if (t !== undefined) ps.bTop = t ?? undefined
        if (b !== undefined) ps.bBottom = b ?? undefined
        if (l !== undefined) ps.bLeft = l ?? undefined
        if (r !== undefined) ps.bRight = r ?? undefined
        if (m !== undefined) ps.bBetween = m ?? undefined
        break
      }
      // (of frames only drop caps are laid out)
      case 'framePr': ps.cap = c.a.dropCap === 'drop' || c.a.dropCap === 'margin' ? { ...(c.a.dropCap === 'margin' ? { margin: true } : {}), space: (num(c.a.hSpace) ?? 0) / 20 } : undefined; break
      case 'keepNext': ps.keepNext = onOff(c); break
      case 'keepLines': ps.keepLines = onOff(c); break
      case 'widowControl': ps.widowControl = onOff(c); break
      case 'suppressLineNumbers': ps.noLineNumbers = onOff(c); break
      case 'snapToGrid':
      case 'wordWrap':
      case 'autoSpaceDE':
      case 'autoSpaceDN': ps[c.n] = onOff(c); break
      case 'contextualSpacing': ps.contextual = onOff(c); break
      case 'bidi': ps.bidi = onOff(c); break
      case 'pageBreakBefore': ps.pageBreakBefore = onOff(c); break
      case 'outlineLvl': ps.outline = num(c.a.val); break
      case 'sectPr': out.sectPr = c; break
    }
  }
  return out
}

/**
 * In a right-to-left paragraph (w:bidi) `left` and `right` of w:jc are the start and the end of the line: the right and
 * the left side. `align` as the other of the two says it (the model has the sides of the page, the file start and end).
 */
export const mirrored = <A extends ParaStyle['align']>(align: A, bidi: boolean | undefined): A =>
  (bidi && align === 'left' ? 'right' : bidi && align === 'right' ? 'left' : align) as A

export const merge = <T extends object>(...parts: (T | undefined)[]): T => Object.assign({}, ...parts.filter(Boolean)) as T

/**
 * Paragraph properties put together, the later over the earlier. Tab stops add up (a style's stops stay under the
 * paragraph's own); a stop at the place of an earlier one replaces it, `clear` takes it away.
 */
export function mergePs(...parts: (ParaStyle | undefined)[]): ParaStyle {
  const out = merge<ParaStyle>(...parts)
  const lists = parts.flatMap((p) => (p?.tabs ? [p.tabs] : []))
  if (lists.length > 1) {
    const at = new Map<number, TabStop>()
    for (const list of lists) for (const t of list) at.set(Math.round(t.pos * 20), t)
    out.tabs = [...at.values()].sort((a, b) => a.pos - b.pos)
  }
  return out
}

const TAB_LEADERS: Record<string, TabLeader> = dict({ dot: 'dot', hyphen: 'hyphen', underscore: 'underscore', heavy: 'underscore', middleDot: 'middleDot' })
export const tabLeader = (v: string | undefined): TabLeader | undefined => (v ? TAB_LEADERS[v] : undefined)

// ---------------------------------------------------------------------------

interface StyleDef {
  id: string
  type: string
  basedOn?: string
  el: XEl
  isDefault: boolean
  name: string
  next?: string
  quick: boolean
  hidden: boolean
}

export interface ResolvedParaStyle {
  ps: ParaStyle
  rs: RunStyle
  numPr?: NumPr
}

/** how far the properties of a table say it is indented (pt); null: `auto`, which is none, whatever the style says; undefined: nothing of it */
const indentSaid = (tblPr: XEl | undefined): number | null | undefined => {
  const ind = kid(tblPr, 'tblInd')
  return ind && ((ind.a.type ?? 'dxa') === 'dxa' ? (num(ind.a.w) ?? 0) / 20 : null)
}

/** what a table style says of one part of a table (w:tblStylePr): of its text and its cells */
export interface CondFormat {
  ps: ParaStyle
  rs: RunStyle
  region: TableRegion
}

export interface ResolvedTableStyle {
  ps: ParaStyle
  rs: RunStyle
  /** of all of the table: its w:tblPr and w:tcPr, and what a `wholeTable` condition adds */
  whole: TableRegion
  /** see `TableLook.gap` */
  gap?: number
  /** how far it is indented (pt), where it says that; null: it says `auto` */
  ind?: number | null
  /** rows and columns in a band */
  band: [number | undefined, number | undefined]
  cond: Record<string, CondFormat>
}

/** what of a table the editor's look needs: see `TableLook` */
const LINE_SIDES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const

/** the lines of a w:tblBorders or w:tcBorders as CSS */
function lines(el: XEl | undefined): TableRegion['borders'] | undefined {
  const read = readTableBorders(el)
  const out: NonNullable<TableRegion['borders']> = {}
  for (const k of LINE_SIDES) if (read[k] !== undefined) out[k] = borderCss(read[k])
  return Object.keys(out).length ? out : undefined
}

/**
 * The room between two cells, pt. The file gives half of it: a table of a web page with a `cellspacing` of 2 px (30
 * twips) is 15 in Word. (22 in is the widest page Word has.)
 */
function cellGap(tblPr: XEl | undefined): number | undefined {
  const el = kid(tblPr, 'tblCellSpacing')
  const w = num(el?.a.w)
  if (w === undefined || (el!.a.type ?? 'dxa') !== 'dxa') return undefined
  return Math.max(0, Math.min(w, 31680)) / 10
}

/** what a w:tcPr of a style says of a part's cells */
function cellRegion(tcPr: XEl | undefined): TableRegion {
  const out: TableRegion = {}
  const shd = kid(tcPr, 'shd')
  if (shd) out.shd = shading(shd) ?? null
  const borders = lines(kid(tcPr, 'tcBorders'))
  if (borders) out.borders = borders
  const va = kid(tcPr, 'vAlign')?.a.val
  if (va) out.vAlign = va === 'center' ? 'middle' : va === 'bottom' ? 'bottom' : 'top'
  const mar = kid(tcPr, 'tcMar')
  if (mar) out.mar = readMargins(mar)
  return out
}

/** `over` on `under`: the lines and margins side by side */
function regions(under: TableRegion, over: TableRegion): TableRegion {
  const out = { ...under, ...over }
  if (under.borders && over.borders) out.borders = { ...under.borders, ...over.borders }
  if (under.mar && over.mar) out.mar = { ...under.mar, ...over.mar }
  return out
}

const tableParts = new Set(['wholeTable', 'band1Vert', 'band2Vert', 'band1Horz', 'band2Horz', 'firstCol', 'lastCol', 'firstRow', 'lastRow', 'nwCell', 'neCell', 'swCell', 'seCell'])

/** w:tblLook: its attributes, or the bit mask of older files */
function readLook(el: XEl | undefined): TableLook['on'] {
  const look = { firstRow: true, lastRow: false, firstCol: true, lastCol: false, hBand: true, vBand: false }
  if (!el) return look
  const hex = el.a.val
  if (hex && /^[0-9a-fA-F]+$/.test(hex) && el.a.firstRow === undefined) {
    const v = parseInt(hex, 16)
    return {
      firstRow: !!(v & 0x20), lastRow: !!(v & 0x40), firstCol: !!(v & 0x80), lastCol: !!(v & 0x100),
      hBand: !(v & 0x200), vBand: !(v & 0x400),
    }
  }
  const b = (k: string, d: boolean) => (el.a[k] === undefined ? d : el.a[k] === '1' || el.a[k] === 'true')
  return {
    firstRow: b('firstRow', true), lastRow: b('lastRow', false), firstCol: b('firstColumn', true),
    lastCol: b('lastColumn', false), hBand: !b('noHBand', false), vBand: !b('noVBand', true),
  }
}

const CANON_BY_NAME: Record<string, CanonStyle> = dict({
  normal: 'normal',
  title: 'title',
  subtitle: 'subtitle',
  'heading 1': 'h1',
  'heading 2': 'h2',
  'heading 3': 'h3',
  'heading 4': 'h4',
  'heading 5': 'h5',
  'heading 6': 'h6',
  heading1: 'h1',
  heading2: 'h2',
  heading3: 'h3',
  heading4: 'h4',
  heading5: 'h5',
  heading6: 'h6',
})

/**
 * The paragraph style of code blocks in `lang` ('' : no language): "Source Code" (the name Pandoc gives its code
 * blocks), "Source Code (js)". The language of a code block travels in the document as its style.
 */
export const codeStyleName = (lang: string) => (lang ? `Source Code (${lang})` : 'Source Code')

/** the language of a style named by codeStyleName ('' : code in no language), undefined for any other style */
export function codeStyleLang(name: string): string | undefined {
  const m = /^source ?code(?: \((.*)\))?$/i.exec(name.trim())
  return m ? (m[1] ?? '') : undefined
}

function readDef(s: XEl): StyleDef | undefined {
  const id = s.a.styleId
  if (!id) return undefined
  return {
    id,
    type: s.a.type ?? 'paragraph',
    basedOn: kid(s, 'basedOn')?.a.val,
    el: s,
    isDefault: s.a.default === '1' || s.a.default === 'true',
    name: kid(s, 'name')?.a.val ?? id,
    next: kid(s, 'next')?.a.val,
    quick: !!onOff(kid(s, 'qFormat')),
    hidden: !!onOff(kid(s, 'semiHidden')) || !!onOff(kid(s, 'hidden')),
  }
}

export class StyleSheet {
  private defs = new Map<string, StyleDef>()
  private paraCache = new Map<string, ResolvedParaStyle>()
  private charCache = new Map<string, RunStyle>()
  private tblCache = new Map<string, ResolvedTableStyle>()
  private layerCache = new Map<string, { ps: ParaStyle; rs: RunStyle }>()
  private codeCache = new Map<string, string | null>()
  defaultPara?: string
  defaultTable?: string
  docRs: RunStyle = {}
  docPs: ParaStyle = {}
  private docPPr?: XEl
  /** the language of the text (`w:lang` of the default run properties) */
  lang?: string

  constructor(root: XEl | undefined, private theme: Theme) {
    if (!root) return
    const dd = kid(root, 'docDefaults')
    this.docRs = readRPr(path(dd, 'rPrDefault', 'rPr'), theme)
    this.lang = path(dd, 'rPrDefault', 'rPr', 'lang')?.a.val
    this.docPPr = path(dd, 'pPrDefault', 'pPr')
    this.docPs = readPPr(this.docPPr).ps
    for (const s of kids(root, 'style')) {
      const def = readDef(s)
      if (!def) continue
      this.defs.set(def.id, def)
      if (def.isDefault && def.type === 'paragraph') this.defaultPara = def.id
      if (def.isDefault && def.type === 'table') this.defaultTable = def.id
    }
  }

  /** registers a style element added to styles.xml, or the new definition of a style that changed */
  add(s: XEl) {
    const def = readDef(s)
    if (!def) return
    this.defs.set(def.id, def)
    this.byName = undefined
    this.paraCache.clear()
    this.codeCache.clear()
  }

  /** the language of the code blocks of paragraph style `id` (a "Source Code" style, or one based on it), undefined for other styles */
  code(id: string | undefined): string | undefined {
    if (!id) return undefined
    let r = this.codeCache.get(id)
    if (r === undefined) {
      r = null
      const chain = this.chain(id)
      for (let k = chain.length - 1; k >= 0 && r === null; k--) if (chain[k].type === 'paragraph') r = codeStyleLang(chain[k].name) ?? null
      this.codeCache.set(id, r)
    }
    return r ?? undefined
  }

  private byName?: Map<string, string>

  /**
   * The id of the paragraph style a field names: by name, alias or id, whatever their case, and a heading also by its
   * level (`STYLEREF 1`) or what some languages of Word call it
   */
  paragraphStyle(name: string): string | undefined {
    if (!this.byName) {
      this.byName = new Map()
      const paras = [...this.defs.values()].filter((d) => d.type === 'paragraph')
      // (a name wins over an alias, and that over an id)
      for (const d of paras) this.byName.set(d.id.toLowerCase(), d.id)
      for (const d of paras) for (const a of kid(d.el, 'aliases')?.a.val?.split(',') ?? []) this.byName.set(a.trim().toLowerCase(), d.id)
      for (const d of paras) this.byName.set(d.name.toLowerCase(), d.id)
    }
    const key = name.trim().toLowerCase()
    const level = /^(?:(?:heading|überschrift|titre|título|titolo|标题|kop|rubrik|заголовок) ?)?([1-9])$/.exec(key)?.[1]
    return this.byName.get(key) ?? (level ? this.byName.get(`heading ${level}`) : undefined)
  }

  /** the element of paragraph style `id`: what the style says itself, nothing inherited */
  own(id: string): XEl | undefined {
    const d = this.defs.get(id)
    return d?.type === 'paragraph' ? d.el : undefined
  }

  /** what paragraph style `id` gets from the styles it is based on and the document defaults, its own properties left out */
  inherited(id: string): ResolvedParaStyle {
    const base = this.defs.get(id)?.basedOn
    const r = base && base !== id && this.defs.has(base) ? this.para(base) : undefined
    return { ps: merge(this.docPs, r?.ps), rs: merge(this.docRs, r?.rs) }
  }

  /**
   * Of the attributes `names` of the paragraph property `prop` (`ind`, `spacing`), those in force in paragraph style `id`
   * (undefined: none) by what it, the styles it is based on and the document defaults say.
   */
  says(id: string | undefined, prop: string, names: readonly string[]): string[] {
    const on = new Map<string, boolean>()
    for (const pPr of [this.docPPr, ...this.chain(id).map((d) => kid(d.el, 'pPr'))]) {
      const a = kid(pPr, prop)?.a
      for (const name of names) if (a?.[name] !== undefined) on.set(name, !/^(0|false|off)$/.test(a[name]))
    }
    return names.filter((name) => on.get(name))
  }

  /** paragraph style `id` and every paragraph style based on it, directly or not */
  family(id: string): string[] {
    const out: string[] = []
    for (const d of this.defs.values()) if (d.type === 'paragraph' && this.chain(d.id).some((x) => x.id === id)) out.push(d.id)
    return out
  }

  /** ids of the built-in paragraph styles present in the document (matched by name, any locale id) */
  canonical(): Partial<Record<CanonStyle, string>> {
    const out: Partial<Record<CanonStyle, string>> = {}
    if (this.defaultPara) out.normal = this.defaultPara
    for (const d of this.defs.values()) {
      if (d.type !== 'paragraph') continue
      const k = CANON_BY_NAME[d.name.toLowerCase()] ?? CANON_BY_NAME[d.id.toLowerCase()]
      if (k && !out[k]) out[k] = d.id
    }
    return out
  }

  /** the id of the built-in style List Paragraph (its name is the same in every language of Word, its id is not) */
  listPara(): string | undefined {
    for (const d of this.defs.values()) if (d.type === 'paragraph' && d.name.toLowerCase() === 'list paragraph') return d.id
    return undefined
  }

  has(id: string): boolean {
    return this.defs.has(id)
  }

  /** the name of a style of any kind (a built-in one's is the English one in every language of Word) */
  nameOf(id: string): string | undefined {
    return this.defs.get(id)?.name
  }

  /** Paragraph styles offered in the style picker (Normal, Title, Heading 1…). */
  quickStyles(): StyleInfo[] {
    const pretty = (n: string) => n.replace(/^heading (\d)$/i, 'Heading $1').replace(/^\w/, (c) => c.toUpperCase())
    const canon = this.canonical()
    const canonOf = new Map(Object.entries(canon).map(([k, id]) => [id, k as CanonStyle]))
    return [...this.defs.values()]
      .filter((d) => d.type === 'paragraph' && (d.isDefault || canonOf.has(d.id) || (d.quick && !d.hidden)))
      .map((d) => {
        const r = this.para(d.id)
        const { b, i, color, sz, font } = r.rs
        return { id: d.id, name: pretty(d.name), next: d.next, canon: canonOf.get(d.id), outline: r.ps.outline, preview: { b, i, color, sz, font } }
      })
  }

  /** see `DocxMeta.marks` */
  marks(): Record<string, string> {
    const of = (id: string | undefined) => marksStyled(overStyles(this.docRs, this.para(id).rs, this.docRs))
    const out: Record<string, string> = dict({ '': of(undefined) })
    for (const d of this.defs.values()) if (d.type === 'paragraph') out[d.id] = of(d.id)
    return out
  }

  /** see `DocxMeta.looks` */
  looks(): Record<string, StyleText> {
    const of = (id: string | undefined): StyleText => {
      const { b, i, u, strike, caps, smallCaps, spacing, color, sz, font, hl, va } = overStyles(this.docRs, this.para(id).rs, this.docRs)
      return { b, i, u, strike, caps, smallCaps, spacing, color, sz, font, hl, va }
    }
    const out: Record<string, StyleText> = dict({ '': of(undefined) })
    for (const d of this.defs.values()) if (d.type === 'paragraph') out[d.id] = of(d.id)
    return out
  }

  /** what the editor is told of the styles */
  told() {
    return { styles: this.quickStyles(), marks: this.marks(), looks: this.looks() }
  }

  private chain(id: string | undefined): StyleDef[] {
    const out: StyleDef[] = []
    const seen = new Set<string>()
    let cur = id ? this.defs.get(id) : undefined
    while (cur && !seen.has(cur.id)) {
      seen.add(cur.id)
      out.unshift(cur)
      cur = cur.basedOn ? this.defs.get(cur.basedOn) : undefined
    }
    return out
  }

  para(id: string | undefined): ResolvedParaStyle {
    const key = id ?? this.defaultPara ?? ''
    let r = this.paraCache.get(key)
    if (r) return r
    r = { ps: {}, rs: {} }
    for (const d of this.chain(key)) {
      const p = readPPr(kid(d.el, 'pPr'))
      r.ps = mergePs(r.ps, p.ps)
      if (p.numPr) r.numPr = p.numPr
      r.rs = merge(r.rs, readRPr(kid(d.el, 'rPr'), this.theme))
    }
    this.paraCache.set(key, r)
    return r
  }

  char(id: string | undefined): RunStyle {
    if (!id) return {}
    let r = this.charCache.get(id)
    if (r) return r
    r = {}
    for (const d of this.chain(id)) r = merge(r, readRPr(kid(d.el, 'rPr'), this.theme))
    const cst = marksSaid(r)
    if (cst) r = { ...r, cst }
    this.charCache.set(id, r)
    return r
  }

  table(id: string | undefined): ResolvedTableStyle {
    const key = id ?? this.defaultTable ?? ''
    let r = this.tblCache.get(key)
    if (r) return r
    // `cond` is keyed by a type the file names
    r = { ps: {}, rs: {}, whole: {}, band: [undefined, undefined], cond: dict({}) }
    // (a name no style has stands for the default one)
    if (id && id !== this.defaultTable && !this.defs.has(id)) r.ind = this.table(undefined).ind
    for (const d of this.chain(key)) {
      r.ps = mergePs(r.ps, readPPr(kid(d.el, 'pPr')).ps)
      r.rs = merge(r.rs, readRPr(kid(d.el, 'rPr'), this.theme))
      const tblPr = kid(d.el, 'tblPr')
      r.band = [num(kid(tblPr, 'tblStyleRowBandSize')?.a.val) ?? r.band[0], num(kid(tblPr, 'tblStyleColBandSize')?.a.val) ?? r.band[1]]
      const borders = lines(kid(tblPr, 'tblBorders'))
      const mar = kid(tblPr, 'tblCellMar')
      r.gap = cellGap(tblPr) ?? r.gap
      // (Word has a style of its own by this name, whatever the file says of it, and that one says 0)
      const ind = d.name.toLowerCase() === 'normal table' ? 0 : indentSaid(tblPr)
      if (ind !== undefined) r.ind = ind
      r.whole = regions(r.whole, { ...(borders ? { borders } : {}), ...(mar ? { mar: readMargins(mar) } : {}) })
      r.whole = regions(r.whole, cellRegion(kid(d.el, 'tcPr')))
      for (const c of kids(d.el, 'tblStylePr')) {
        const type = c.a.type
        if (!type || !tableParts.has(type)) continue
        const prev = r.cond[type] ?? { ps: {}, rs: {}, region: {} }
        let region = cellRegion(kid(c, 'tcPr'))
        const t = kid(c, 'tblPr')
        const edges = lines(kid(t, 'tblBorders'))
        const margins = kid(t, 'tblCellMar')
        region = regions({ ...(edges ? { borders: edges } : {}), ...(margins ? { mar: readMargins(margins) } : {}) }, region)
        r.cond[type] = { ps: mergePs(prev.ps, readPPr(kid(c, 'pPr')).ps), rs: merge(prev.rs, readRPr(kid(c, 'rPr'), this.theme)), region: regions(prev.region, region) }
      }
    }
    this.tblCache.set(key, r)
    return r
  }

  /** how far a table with the properties `tblPr` is indented (pt), by itself or by its style; undefined: neither says it */
  tableIndent(tblPr: XEl | undefined): number | undefined {
    const own = indentSaid(tblPr)
    return (own === undefined ? this.table(kid(tblPr, 'tblStyle')?.a.val).ind : own) ?? undefined
  }

  /** the look of a table with the properties `tblPr` (see `dressTable`) */
  tableLook(tblPr: XEl | undefined): TableLook {
    const ts = this.table(kid(tblPr, 'tblStyle')?.a.val)
    const style: TableLook['style'] = {}
    const whole = regions(ts.whole, ts.cond.wholeTable?.region ?? {})
    if (Object.keys(whole).length) style.wholeTable = whole
    for (const [type, c] of Object.entries(ts.cond)) if (type !== 'wholeTable' && Object.keys(c.region).length) style[type] = c.region
    const size = (name: string, n: number | undefined) => Math.max(1, Math.trunc(num(kid(tblPr, name)?.a.val) ?? n ?? 1) || 1)
    const borders = lines(kid(tblPr, 'tblBorders'))
    const mar = kid(tblPr, 'tblCellMar')
    const gap = cellGap(tblPr) ?? ts.gap
    const marks = [...new Set([ts, ...Object.values(ts.cond)].flatMap(({ rs }) => marksSaid(rs).split(' ')))].filter(Boolean)
    return {
      style,
      band: [size('tblStyleRowBandSize', ts.band[0]), size('tblStyleColBandSize', ts.band[1])],
      on: readLook(kid(tblPr, 'tblLook')),
      own: { ...(borders ? { borders } : {}), ...(mar ? { mar: readMargins(mar) } : {}) },
      ...(gap ? { gap } : {}),
      ...(this.tableIndent(tblPr) === undefined ? { noIndent: true } : {}),
      ...(marks.length ? { marks: marks.join(' ') } : {}),
      ...(this.defaultPara ? { plain: this.defaultPara } : {}),
    }
  }

  /**
   * What table style `id` gives the text of a cell that is in `parts` of the table (each over those before): under the
   * paragraph's own style. The same object for the same look, so that who keeps it can tell a change by it.
   */
  tableLayer(id: string | undefined, parts: readonly string[]): { ps: ParaStyle; rs: RunStyle } {
    const ts = this.table(id)
    const said = ['wholeTable', ...parts].filter((p) => ts.cond[p] && (Object.keys(ts.cond[p].ps).length || Object.keys(ts.cond[p].rs).length))
    const key = `${id ?? ''}\n${said.join()}`
    let r = this.layerCache.get(key)
    if (!r) this.layerCache.set(key, (r = { ps: mergePs(ts.ps, ...said.map((p) => ts.cond[p].ps)), rs: merge(ts.rs, ...said.map((p) => ts.cond[p].rs)) }))
    return r
  }
}

export function readTableBorders(el: XEl | undefined): Record<string, Border | null | undefined> {
  // keyed by the side elements' names
  const out: Record<string, Border | null | undefined> = dict({})
  if (!el) return out
  for (const c of el.c) {
    const k = c.n === 'start' ? 'left' : c.n === 'end' ? 'right' : c.n
    const b = border(c)
    if (b !== undefined) out[k] = b
  }
  return out
}

export function readMargins(el: XEl | undefined): Partial<Record<'top' | 'left' | 'bottom' | 'right', number>> {
  const out: Partial<Record<'top' | 'left' | 'bottom' | 'right', number>> = {}
  if (!el) return out
  for (const c of el.c) {
    const k = (c.n === 'start' ? 'left' : c.n === 'end' ? 'right' : c.n) as 'top' | 'left' | 'bottom' | 'right'
    const w = num(c.a.w)
    if (w !== undefined && (c.a.type === undefined || c.a.type === 'dxa')) out[k] = w / 20
  }
  return out
}
