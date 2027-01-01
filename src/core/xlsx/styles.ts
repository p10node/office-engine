import { XF_COMPLEMENT_URI } from './checkbox'
import { customIndexed, sheetColor } from '../color'
import { cssFont } from '../fonts'
import type { Theme } from '../theme'
import { kid, kids, num, onOff, type XEl } from '../xml'
import { BUILTIN_FORMATS } from './numfmt'
import type { CellCss } from './types'
import { dict } from '../dict'

interface Font {
  b?: boolean
  i?: boolean
  u?: string
  strike?: boolean
  sz?: number
  color?: string
  ink?: string
  name?: string
}

const BORDER: Record<string, [number, string]> = dict({
  thin: [1, 'solid'], medium: [2, 'solid'], thick: [3, 'solid'], dashed: [1, 'dashed'], dotted: [1, 'dotted'],
  double: [3, 'double'], hair: [1, 'dotted'], mediumDashed: [2, 'dashed'], dashDot: [1, 'dashed'],
  mediumDashDot: [2, 'dashed'], dashDotDot: [1, 'dotted'], mediumDashDotDot: [2, 'dotted'], slantDashDot: [2, 'dashed'],
})

/** share of the foreground a pattern fill shows (the rest is the background): lines and grids as their ink coverage */
const PATTERN_INK: Record<string, number> = dict({
  gray125: 0.125, gray0625: 0.0625, lightGray: 0.25, mediumGray: 0.5, darkGray: 0.75,
  lightDown: 0.25, lightUp: 0.25, lightHorizontal: 0.25, lightVertical: 0.25, lightGrid: 0.3, lightTrellis: 0.3,
  darkDown: 0.5, darkUp: 0.5, darkHorizontal: 0.5, darkVertical: 0.5, darkGrid: 0.6, darkTrellis: 0.6,
})

/** `fg` over `bg` by `ink` (0…1), as a hex color; `fg` itself when a color is not plain hex */
function mixHex(fg: string, bg: string, ink: number): string {
  const f = /^#([0-9a-f]{6})$/i.exec(fg)
  const b = /^#([0-9a-f]{6})$/i.exec(bg)
  if (!f || !b) return fg
  let out = '#'
  for (let i = 0; i < 6; i += 2) out += Math.round(parseInt(f[1].slice(i, i + 2), 16) * ink + parseInt(b[1].slice(i, i + 2), 16) * (1 - ink)).toString(16).padStart(2, '0')
  return out
}

export interface XfInfo {
  numFmt: string
  /** font size in pt */
  fontPt: number
  css: CellCss
  /** the font color the format gives of its own: not the theme's text color, automatic or the workbook font's */
  ink?: string
  /** explicit horizontal alignment */
  hAlign?: string
  wrap: boolean
  /** the cell is locked (the default): what a protected sheet refuses to change */
  locked: boolean
  /** what the cell holds is not shown but as its value in the grid, once the sheet is protected */
  hidden?: boolean
  /** its text was typed after an apostrophe (`quotePrefix`) */
  quote?: boolean
  /** its format is the built-in 14 (the short date) or 22 (with the time): that of whoever reads the file */
  local?: 14 | 22
}

export interface SheetStyles {
  xfs: XfInfo[]
  baseFont: CellCss
}

type ColorOf = (el: XEl | undefined) => string | undefined

/**
 * The background of a `<fill>`. `dxf`: the fill of a differential format (conditional formats), which names the color
 * of a solid fill in `bgColor`, other than a cell's, and may leave the pattern type out.
 */
export function fillCss(f: XEl, col: ColorOf, dxf = false): string | undefined {
  const pf = kid(f, 'patternFill')
  if (pf) {
    const t = pf.a.patternType
    if (dxf && (!t || t === 'solid')) return t || kid(pf, 'bgColor') || kid(pf, 'fgColor') ? col(kid(pf, 'bgColor')) ?? col(kid(pf, 'fgColor')) : undefined
    if (!t || t === 'none') return undefined
    if (t === 'solid') return col(kid(pf, 'fgColor')) ?? col(kid(pf, 'bgColor'))
    // a pattern (dots, lines) is not drawn: the cell shows what the eye would see of it, its colors mixed
    return mixHex(col(kid(pf, 'fgColor')) ?? '#000000', col(kid(pf, 'bgColor')) ?? '#ffffff', PATTERN_INK[t] ?? 0.5)
  }
  const gf = kid(f, 'gradientFill')
  if (gf) {
    const stops = kids(gf, 'stop').map((s) => col(kid(s, 'color'))).filter(Boolean)
    if (stops.length >= 2) return `linear-gradient(${num(gf.a.degree, 90)! + 90}deg, ${stops.join(', ')})`
    return stops[0]
  }
  return undefined
}

/** the lines of a `<border>` */
export function borderCss(b: XEl, col: ColorOf): CellCss {
  const css: CellCss = {}
  // a diagonal is a line across the cell: a gradient with a hard stripe (the 50 % line of "to bottom right" joins the top right and the bottom left corners)
  const dg = kid(b, 'diagonal')
  if (dg?.a.style && dg.a.style !== 'none') {
    const [w] = BORDER[dg.a.style] ?? [1]
    const color = col(kid(dg, 'color')) ?? '#000'
    const line = (to: string) => `linear-gradient(${to}, transparent calc(50% - ${w / 2}px), ${color} calc(50% - ${w / 2}px), ${color} calc(50% + ${w / 2}px), transparent calc(50% + ${w / 2}px))`
    const on = (v: string | undefined) => v === '1' || v === 'true'
    const lines = [on(b.a.diagonalUp) ? line('to bottom right') : '', on(b.a.diagonalDown) ? line('to top right') : ''].filter(Boolean)
    if (lines.length) css.backgroundImage = lines.join(', ')
  }
  const side = (el: XEl | undefined, key: string) => {
    const st = el?.a.style
    if (!st || st === 'none') return
    const [w, s] = BORDER[st] ?? [1, 'solid']
    css[key] = `${w}px ${s} ${col(kid(el, 'color')) ?? '#000'}`
  }
  side(kid(b, 'left') ?? kid(b, 'start'), 'borderLeft')
  side(kid(b, 'right') ?? kid(b, 'end'), 'borderRight')
  side(kid(b, 'top'), 'borderTop')
  side(kid(b, 'bottom'), 'borderBottom')
  return css
}

/** the color of a text whose font names none */
export const AUTOMATIC = '#000000'

/** whether a format gives its text a color: a link in one that does not is blue */
export const ownColor = (css: CellCss): boolean => css.color !== undefined && !(css.autoColor && css.color === AUTOMATIC)

export function parseSheetStyles(root: XEl | undefined, theme: Theme, checkboxes?: ReadonlySet<number>): SheetStyles {
  const indexed = customIndexed(root)
  const col = (el: XEl | undefined) => sheetColor(el, theme, indexed)
  const numFmts = new Map<number, string>()
  for (const f of kids(kid(root, 'numFmts'), 'numFmt')) numFmts.set(Number(f.a.numFmtId), f.a.formatCode ?? 'General')

  /** what a `<color>` says, to tell one from the workbook font's */
  const said = (el: XEl | undefined) => (el ? ['rgb', 'theme', 'indexed', 'tint'].map((k) => el.a[k] ?? '').join() : '')
  const normal = said(kid(kid(kid(root, 'fonts'), 'font'), 'color'))
  const fonts: Font[] = kids(kid(root, 'fonts'), 'font').map((f) => ({
    // (`theme="1"` is the text color: what a font says that has no color of its own)
    ...(said(kid(f, 'color')) !== normal && !(kid(f, 'color')?.a.theme === '1' && !Number(kid(f, 'color')!.a.tint ?? 0)) ? { ink: col(kid(f, 'color')) } : {}),
    b: onOff(kid(f, 'b')),
    i: onOff(kid(f, 'i')),
    u: kid(f, 'u') ? kid(f, 'u')!.a.val ?? 'single' : undefined,
    strike: onOff(kid(f, 'strike')),
    sz: num(kid(f, 'sz')?.a.val),
    color: col(kid(f, 'color')),
    name: kid(f, 'name')?.a.val,
  }))
  const fills = kids(kid(root, 'fills'), 'fill').map((f) => fillCss(f, col))
  const borders = kids(kid(root, 'borders'), 'border').map((b) => borderCss(b, col))

  const f0 = fonts[0] ?? {}
  const baseFont: CellCss = {
    fontFamily: cssFont(f0.name ?? 'Calibri')!,
    fontSize: `${f0.sz ?? 11}pt`,
    color: f0.color ?? AUTOMATIC,
  }

  const xfs: XfInfo[] = kids(kid(root, 'cellXfs'), 'xf').map((xf) => {
    const css: CellCss = {}
    const id = num(xf.a.numFmtId, 0)!
    const font = fonts[num(xf.a.fontId, 0)!]
    if (font) {
      if (font.b) css.fontWeight = 700
      if (font.i) css.fontStyle = 'italic'
      const deco = [font.u && font.u !== 'none' ? 'underline' : '', font.strike ? 'line-through' : ''].filter(Boolean).join(' ')
      if (deco) css.textDecoration = deco
      if (font.u === 'double' || font.u === 'doubleAccounting') css.textDecorationStyle = 'double'
      if (font.sz && font.sz !== f0.sz) css.fontSize = `${font.sz}pt`
      if (font.color && font.color !== f0.color) css.color = font.color
      // (a font without a color has the automatic one, also where the first font, the sheet's, has another: marked, for
      // it is no color of its own, see `ownColor`)
      else if (!font.color && f0.color && f0.color !== AUTOMATIC) Object.assign(css, { color: AUTOMATIC, autoColor: 1 })
      if (font.name && font.name !== f0.name) css.fontFamily = cssFont(font.name)!
    }
    const fill = fills[num(xf.a.fillId, 0)!]
    if (fill) css.background = fill
    Object.assign(css, borders[num(xf.a.borderId, 0)!])
    const al = kid(xf, 'alignment')
    let hAlign: string | undefined
    let wrap = false
    if (al) {
      const h = al.a.horizontal
      const rot = num(al.a.textRotation)
      if (h && h !== 'general') {
        hAlign = h
        css.textAlign = h === 'center' || h === 'centerContinuous' ? 'center' : h === 'right' ? 'right' : h === 'justify' || h === 'distributed' ? 'justify' : 'left'
        // centred over the empty cells after it too, or repeated over them (`textrun.ts`), and lines spread to both edges:
        // no CSS of their own, the views take them out
        if (h === 'centerContinuous') css.centerAcross = 1
        if (h === 'fill') css.fillText = 1
        if (h === 'distributed' && !rot) css.distributed = 1
      }
      const v = al.a.vertical
      css.alignItems = v === 'top' || v === 'justify' ? 'flex-start' : v === 'center' || v === 'distributed' ? 'center' : 'flex-end'
      if ((v === 'justify' || v === 'distributed') && !rot) css.valignSpread = 1
      wrap = al.a.wrapText === '1' || al.a.wrapText === 'true'
      // (Excel wraps a distributed text whether or not the cell says so)
      if (wrap || css.distributed) css.whiteSpace = 'pre-wrap'
      // shrink to fit applies to text that does not wrap: the grid scales it down to the cell
      else if (al.a.shrinkToFit === '1' || al.a.shrinkToFit === 'true') css.shrinkToFit = 1
      const ind = num(al.a.indent)
      if (ind) css[hAlign === 'right' ? 'paddingRight' : 'paddingLeft'] = `${ind * 9 + 2}px`
      // (a distributed text keeps its indent from both sides)
      if (ind && hAlign === 'distributed') css.paddingRight = css.paddingLeft
      if (rot) css.textRotate = rot === 255 ? 255 : rot > 90 ? 90 - rot : rot
      // (0, or none: by the text, see `readsRtl`)
      if (al.a.readingOrder === '1' || al.a.readingOrder === '2') css.direction = al.a.readingOrder === '2' ? 'rtl' : 'ltr'
    }
    const complement = kids(kid(xf, 'extLst'), 'ext').find((x) => x.a.uri === XF_COMPLEMENT_URI)
    if (checkboxes?.has(Number(kid(complement, 'xfComplement')?.a.i ?? NaN))) css.checkbox = 1
    const { locked: lock, hidden } = kid(xf, 'protection')?.a ?? {}
    return { numFmt: numFmts.get(id) ?? BUILTIN_FORMATS[id] ?? 'General', fontPt: font?.sz ?? f0.sz ?? 11, css, ...(font?.ink ? { ink: font.ink } : {}), hAlign, wrap, locked: lock !== '0' && lock !== 'false', ...(hidden === '1' || hidden === 'true' ? { hidden: true } : {}), ...(xf.a.quotePrefix === '1' || xf.a.quotePrefix === 'true' ? { quote: true } : {}), ...((id === 14 || id === 22) && !numFmts.has(id) ? { local: id } : {}) }
  })
  if (!xfs.length) xfs.push({ numFmt: 'General', fontPt: f0.sz ?? 11, css: {}, wrap: false, locked: true })
  return { xfs, baseFont }
}
