/**
 * WordprocessingML → OpenDocument text: the properties of paragraphs, runs and cells that changed as attributes, and
 * the automatic styles that hold them. A new style is a copy of the one the paragraph (cell, table) had with the
 * changed attributes set, so that what the converter does not read stays.
 */
import { lineCount, styleOf, thickness } from '../../docx/border-lines'
import { dict } from '../../dict'
import { hexColor as hex, HIGHLIGHT } from '../../docx/styles'
import { overStyles } from '../../docx/toggle'
import { clone, el, escAttr, getAttr, isNode, kidOf, kidsOf, local, parseRaw, rootEl, serialize, setAttr, type RNode } from '../../raw'
import { child, children, type OdfPackage, type ONode, parseOdfXml, toPt } from './common'
import { fontSize, type RP, rPrXml, textProps } from './odt-props'
import type { OdtStyles, RunCtx } from './odt-styles'

export type Attrs = Record<string, string>
/** attributes to set (undefined: to remove) */
export type Patch = Record<string, string | undefined>
/** the child elements of a w:rPr or w:pPr: local name → element */
export type Props = Map<string, RNode>

/** twentieths of a point → an ODF length */
export const pts = (twips: number) => `${Math.round(twips * 50) / 1000}pt`

/** the attributes of a WordprocessingML element, by local name */
export const attrsOf = (n: RNode | undefined): Attrs => {
  const out: Attrs = dict<Attrs>({})
  if (n) for (const m of n.a.matchAll(/([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)) out[local(m[1])] = getAttr(n, m[1]) ?? ''
  return out
}

const isOn = (v: string | undefined) => v === undefined || !/^(0|false|off|none)$/.test(v)
const TOGGLES = new Set(['b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'vanish', 'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'contextualSpacing', 'bidi'])
/** what a run or paragraph carries that is not a property of it (OpenDocument has the direction of text from its letters) */
const NO_PROP = new Set(['src', 'rtl', 'rPrChange', 'pPrChange', 'sectPr', 'rPr', 'ins', 'del', 'moveFrom', 'moveTo', 'noProof'])

export function propsOf(pr: RNode | undefined): Props {
  const out: Props = new Map()
  for (const k of kidsOf(pr)) if (!NO_PROP.has(local(k.q))) out.set(local(k.q), k)
  return out
}

/** the mark of a paragraph, run, table, row or cell (undefined: none, 0: not the file's); `oeo:t`: the letters a run is */
export function markOf(pr: RNode | undefined, attr = 'oeo:n'): number | undefined {
  const m = pr?.c.find((c): c is RNode => isNode(c) && c.q === 'oeo:src')
  const v = m && getAttr(m, attr)
  return v === undefined ? undefined : Number(v)
}

/** a property compared by what it says */
export function sameProp(l: string, a: RNode | undefined, b: RNode | undefined): boolean {
  if (!a || !b) return a === b
  return propKey(l, a) === propKey(l, b)
}

export function propKey(l: string, n: RNode): string {
  if (TOGGLES.has(l)) return isOn(attrsOf(n).val) ? '1' : '0'
  const a = attrsOf(n)
  const kids = kidsOf(n)
  return (
    Object.keys(a)
      .sort()
      .map((k) => `${k}=${a[k]}`)
      .join(' ') + (kids.length ? `(${kids.map((k) => `${local(k.q)} ${propKey(local(k.q), k)}`).join(',')})` : '')
  )
}

export const propsKey = (p: Props) =>
  [...p]
    .map(([l, n]) => `${l}:${propKey(l, n)}`)
    .sort()
    .join('|')

const parseProps = (xml: string) => propsOf(rootEl(parseRaw(xml)))

// ---------------------------------------------------------------- character properties

const UNDERLINE: Record<string, [style: string, type?: string, width?: string]> = dict({
  single: ['solid'], double: ['solid', 'double'], thick: ['solid', 'single', 'bold'], words: ['solid'],
  dotted: ['dotted'], dottedHeavy: ['dotted', 'single', 'bold'], dash: ['dash'], dashedHeavy: ['dash', 'single', 'bold'], dashLong: ['long-dash'], dashLongHeavy: ['long-dash', 'single', 'bold'],
  dotDash: ['dot-dash'], dashDotHeavy: ['dot-dash', 'single', 'bold'], dotDotDash: ['dot-dot-dash'], dashDotDotHeavy: ['dot-dot-dash', 'single', 'bold'],
  wave: ['wave'], wavyDouble: ['wave', 'double'], wavyHeavy: ['wave', 'single', 'bold'],
})


/** run properties the file cannot take on, or that say nothing in it: not told */
const QUIET = new Set(['rStyle', 'kern', 'cs', 'snapToGrid', 'webHidden', 'effect', 'specVanish', 'bdr', 'lang', 'eastAsianLayout', 'fitText', 'ligatures', 'numForm', 'numSpacing', 'stylisticSets', 'cntxtAlts'])

const EMPHASIS: Record<string, string> = dict({ dot: 'dot above', comma: 'accent above', circle: 'circle above', underDot: 'dot below' })

/** the groups of w:rPr elements that say one thing in OpenDocument */
const GROUP: Record<string, string> = dict({ strike: 'strike', dstrike: 'strike', highlight: 'bg', shd: 'bg', vertAlign: 'pos', position: 'pos' })

export interface FontNames {
  /** the declared name (style:font-name) of a font family */
  declared: Map<string, string>
}

function fontAttrs(family: string, script: '' | '-asian' | '-complex', fonts: FontNames): Patch {
  const name = fonts.declared.get(family)
  const plain = script ? `style:font-family${script}` : 'fo:font-family'
  if (name !== undefined) return { [`style:font-name${script}`]: name, [plain]: undefined }
  return { [plain]: /^[\w-]+$/.test(family) ? family : `'${family.replace(/'/g, '')}'`, [`style:font-name${script}`]: undefined }
}

/**
 * The attributes of `style:text-properties` that turn text with the run properties `was` into text with `now`.
 * `under`: what shows where `now` says nothing any more (the named styles'). `lost` is told of what has no counterpart.
 */
export function textPatch(was: Props, now: Props, under: Props, fonts: FontNames, lost?: (l: string) => void): Patch {
  const out: Patch = {}
  const done = new Set<string>()
  const val = (l: string) => attrsOf(now.get(l) ?? under.get(l))
  const on = (l: string) => {
    const n = now.get(l) ?? under.get(l)
    return !!n && isOn(attrsOf(n).val)
  }
  for (const l of new Set([...was.keys(), ...now.keys()])) {
    if (sameProp(l, was.get(l), now.get(l))) continue
    const group = GROUP[l] ?? l
    if (done.has(group)) continue
    done.add(group)
    switch (group) {
      case 'b':
        out['fo:font-weight'] = out['style:font-weight-asian'] = on('b') ? 'bold' : 'normal'
        break
      case 'bCs':
        out['style:font-weight-complex'] = on('bCs') ? 'bold' : 'normal'
        break
      case 'i':
        out['fo:font-style'] = out['style:font-style-asian'] = on('i') ? 'italic' : 'normal'
        break
      case 'iCs':
        out['style:font-style-complex'] = on('iCs') ? 'italic' : 'normal'
        break
      case 'caps':
        out['fo:text-transform'] = on('caps') ? 'uppercase' : 'none'
        break
      case 'smallCaps':
        out['fo:font-variant'] = on('smallCaps') ? 'small-caps' : 'normal'
        break
      case 'strike': {
        const [d, s] = [on('dstrike'), on('strike')]
        out['style:text-line-through-style'] = d || s ? 'solid' : 'none'
        out['style:text-line-through-type'] = d ? 'double' : s ? 'single' : 'none'
        break
      }
      case 'u': {
        const a = val('u')
        const u = UNDERLINE[a.val ?? 'none']
        out['style:text-underline-style'] = u ? u[0] : 'none'
        out['style:text-underline-type'] = u ? (u[1] ?? 'single') : undefined
        out['style:text-underline-width'] = u ? (u[2] ?? 'auto') : undefined
        out['style:text-underline-color'] = u ? (hex(a.color) ?? 'font-color') : undefined
        if (a.val === 'words') out['style:text-underline-mode'] = 'skip-white-space'
        break
      }
      case 'color': {
        const c = hex(val('color').val)
        if (c) {
          out['fo:color'] = c
          out['style:use-window-font-color'] = undefined
        } else out['style:use-window-font-color'] = 'true'
        break
      }
      case 'sz':
      case 'szCs': {
        const v = Number(val(group).val ?? val('sz').val)
        if (!(v > 0)) break
        if (group === 'sz') out['fo:font-size'] = out['style:font-size-asian'] = pts(v * 10)
        else out['style:font-size-complex'] = pts(v * 10)
        break
      }
      case 'rFonts': {
        const a = val('rFonts')
        const b = attrsOf(was.get('rFonts'))
        for (const [k, script] of [['ascii', ''], ['eastAsia', '-asian'], ['cs', '-complex']] as const) if (a[k] && a[k] !== b[k]) Object.assign(out, fontAttrs(a[k], script, fonts))
        break
      }
      case 'bg': {
        const h = now.has('highlight') || !now.has('shd') ? HIGHLIGHT[val('highlight').val ?? ''] : undefined
        out['fo:background-color'] = h ?? hex(val('shd').fill) ?? 'transparent'
        break
      }
      case 'pos': {
        const v = val('vertAlign').val
        const p = Number(val('position').val)
        const size = Number(val('sz').val) || 24
        out['style:text-position'] = v === 'superscript' ? 'super 58%' : v === 'subscript' ? 'sub 58%' : p ? `${Math.round((p / size) * 100)}% 100%` : '0% 100%'
        break
      }
      case 'spacing':
        out['fo:letter-spacing'] = Number(val('spacing').val) ? pts(Number(val('spacing').val)) : 'normal'
        break
      case 'w':
        out['style:text-scale'] = `${Number(val('w').val) || 100}%`
        break
      case 'outline':
        out['style:text-outline'] = String(on('outline'))
        break
      case 'shadow':
        out['fo:text-shadow'] = on('shadow') ? '1pt 1pt' : 'none'
        break
      case 'emboss':
      case 'imprint':
        out['style:font-relief'] = on('emboss') ? 'embossed' : on('imprint') ? 'engraved' : 'none'
        break
      case 'vanish':
        out['text:display'] = on('vanish') ? 'none' : 'true'
        break
      case 'em':
        out['style:text-emphasize'] = EMPHASIS[val('em').val ?? ''] ?? 'none'
        break
      default:
        if (!QUIET.has(l)) lost?.(l)
    }
  }
  return out
}

// ---------------------------------------------------------------- borders

const LINE: Record<string, string> = dict({
  single: 'solid', thick: 'solid', double: 'double', dotted: 'dotted', dashed: 'dashed', dashSmallGap: 'fine-dashed', dotDash: 'dash-dot', dotDotDash: 'dash-dot-dot',
  threeDEngrave: 'groove', threeDEmboss: 'ridge', inset: 'inset', outset: 'outset',
})

/** a WordprocessingML border as fo:border */
export function borderAttr(n: RNode | undefined): string {
  const a = attrsOf(n)
  if (!n || !a.val || a.val === 'nil' || a.val === 'none') return 'none'
  // (ODF says the width of the whole border: a double line is taken apart again in `border` of odt-props)
  const w = thickness(styleOf(a.val), (Number(a.sz) || 4) / 8)
  return `${pts(w * 20)} ${LINE[a.val] ?? (lineCount(styleOf(a.val)) > 1 ? 'double' : 'solid')} ${hex(a.color) ?? '#000000'}`
}

const SIDES = ['top', 'left', 'bottom', 'right'] as const

/** the borders of `el` (w:tcBorders, w:pBdr): the sides that differ from `was` */
export function borderPatch(was: RNode | undefined, now: RNode | undefined): Patch {
  const out: Patch = {}
  for (const s of SIDES) {
    const [a, b] = [kidOf(was, s), kidOf(now, s)]
    if (borderAttr(a) !== borderAttr(b)) {
      out[`fo:border-${s}`] = borderAttr(b)
      out[`style:border-line-width-${s}`] = undefined
    }
  }
  return out
}

// ---------------------------------------------------------------- paragraph properties

/** what the indents and tab stops of a paragraph are counted from in the file (see `pPrXml`) */
export interface ParaBase {
  /** added to the paragraph's own left margin by its list, points */
  listLeft: number
  /** whether the paragraph was, and is now, right to left (by its own setting or its style's) */
  rtl?: { was: boolean; now: boolean }
  /** left and right are written as such in left-to-right paragraphs too: a page of the file is right to left */
  sides?: boolean
}

/** the attributes of `style:paragraph-properties` that turn the paragraph properties `was` into `now` */
export function paraPatch(was: Props, now: Props, base: ParaBase, lost?: (l: string) => void): Patch {
  const out: Patch = {}
  for (const l of new Set([...was.keys(), ...now.keys()])) {
    if (l === 'pStyle' || l === 'numPr' || sameProp(l, was.get(l), now.get(l))) continue
    const n = now.get(l)
    const a = attrsOf(n)
    const b = attrsOf(was.get(l))
    const on = n && isOn(a.val)
    switch (l) {
      // (below: it depends on the direction too)
      case 'jc':
        break
      case 'spacing':
        for (const [k, name] of [['before', 'fo:margin-top'], ['after', 'fo:margin-bottom']] as const) if (a[k] !== b[k]) out[name] = a[k] === undefined ? undefined : pts(Number(a[k]) || 0)
        if (a.line !== b.line || (a.lineRule ?? 'auto') !== (b.lineRule ?? 'auto')) {
          const v = Number(a.line)
          const least = a.lineRule === 'atLeast'
          out['fo:line-height'] = !v || least ? undefined : a.lineRule === 'exact' ? pts(v) : `${Math.round(v / 2.4)}%`
          out['style:line-height-at-least'] = v && least ? pts(v) : undefined
          out['style:line-spacing'] = undefined
        }
        break
      case 'ind': {
        const first = (x: Attrs) => (x.hanging !== undefined ? String(-Number(x.hanging)) : x.firstLine)
        const left = (x: Attrs) => x.left ?? x.start
        const right = (x: Attrs) => x.right ?? x.end
        if (left(a) !== left(b)) out['fo:margin-left'] = left(a) === undefined ? undefined : pts((Number(left(a)) || 0) - base.listLeft * 20)
        if (right(a) !== right(b)) out['fo:margin-right'] = right(a) === undefined ? undefined : pts(Number(right(a)) || 0)
        if (first(a) !== first(b)) out['fo:text-indent'] = first(a) === undefined ? undefined : pts(Number(first(a)) || 0)
        break
      }
      case 'pageBreakBefore':
        out['fo:break-before'] = n ? (on ? 'page' : 'auto') : undefined
        break
      case 'keepNext':
        out['fo:keep-with-next'] = n ? (on ? 'always' : 'auto') : undefined
        break
      case 'keepLines':
        out['fo:keep-together'] = n ? (on ? 'always' : 'auto') : undefined
        break
      case 'widowControl':
        out['fo:widows'] = out['fo:orphans'] = n ? (on ? '2' : '0') : undefined
        break
      case 'shd':
        out['fo:background-color'] = n ? (hex(a.fill) ?? 'transparent') : undefined
        break
      case 'pBdr':
        Object.assign(out, borderPatch(was.get(l), n))
        break
      case 'bidi':
        out['style:writing-mode'] = n ? (on ? 'rl-tb' : 'lr-tb') : undefined
        break
      case 'contextualSpacing':
        out['style:contextual-spacing'] = n ? String(!!on) : undefined
        break
      // (the level of a heading is its element's)
      case 'outlineLvl':
        break
      default:
        lost?.(l)
    }
  }
  const [a, b] = [was.get('jc'), now.get('jc')]
  const rtl = base.rtl ?? { was: false, now: false }
  if ((a || b) && (!sameProp('jc', a, b) || rtl.was !== rtl.now)) out['fo:text-align'] = b ? textAlign(attrsOf(b).val, rtl.now, rtl.now || !!base.sides) : undefined
  return out
}

/**
 * fo:text-align of a w:jc. A right-to-left paragraph says the side of the page (left, right): LibreOffice up to 25.8 and
 * later ones both read those as such, while start and end are sides of the page to the one and of the line to the other.
 * A left-to-right one says start and end, as LibreOffice writes it.
 */
function textAlign(jc: string | undefined, rtl: boolean, sides: boolean): string {
  if (jc === 'center') return 'center'
  if (jc === 'both' || jc === 'distribute') return 'justify'
  const end = jc === 'right' || jc === 'end'
  if (!sides) return end ? 'end' : 'start'
  return end !== rtl ? 'right' : 'left'
}

// ---------------------------------------------------------------- styles

const SHORTHANDS = ['fo:margin', 'fo:border', 'fo:padding', 'style:border-line-width']

/** a length of 0 */
const NONE = /^0(\.0+)?(%|[a-z]+)?$/

/**
 * Attributes LibreOffice keeps as one: a style that says one of them does not take the others from the style it is
 * based on (a space above, and the one below is 0). So they are all said, with what each is when nothing is.
 */
const TOGETHER: { group: string; of: Record<string, RegExp> }[] = [
  { group: 'style:paragraph-properties', of: { 'fo:margin-top': NONE, 'fo:margin-bottom': NONE, 'style:contextual-spacing': /^false$/ } },
  { group: 'style:paragraph-properties', of: { 'fo:text-align': /^(start|left)$/, 'style:justify-single-word': /^false$/ } },
  { group: 'style:paragraph-properties', of: { 'fo:break-before': /^auto$/, 'fo:break-after': /^auto$/ } },
  { group: 'style:paragraph-properties', of: Object.fromEntries(SIDES.flatMap((s) => [[`fo:border-${s}`, /^none$/], [`fo:padding-${s}`, NONE], [`style:border-line-width-${s}`, /^$/]])) },
  { group: 'style:text-properties', of: { 'style:text-underline-style': /^none$/, 'style:text-underline-type': /^single$/, 'style:text-underline-width': /^auto$/, 'style:text-underline-color': /^font-color$/ } },
]

/** the direction paragraph properties say themselves */
export function bidiOf(p: Props): boolean | undefined {
  const b = p.get('bidi')
  return b && !!isOn(attrsOf(b).val)
}

/** sets attributes on an element; a shorthand (fo:margin, fo:border, fo:padding) one of them belongs to is written out first */
export function patchNode(n: RNode, patch: Patch) {
  for (const short of SHORTHANDS) {
    const v = getAttr(n, short)
    if (v === undefined || !SIDES.some((s) => `${short}-${s}` in patch)) continue
    setAttr(n, short, undefined)
    for (const s of SIDES) if (getAttr(n, `${short}-${s}`) === undefined) setAttr(n, `${short}-${s}`, v)
  }
  for (const [k, v] of Object.entries(patch)) setAttr(n, k, v)
}

const PROP_ORDER = ['paragraph-properties', 'text-properties']

/** a property group of a style, made when it has none */
function groupOf(style: RNode, q: string): RNode {
  const found = style.c.find((c): c is RNode => isNode(c) && c.q === q)
  if (found) return found
  const n = el(q)
  // (the groups come first in a style, a paragraph's before the text's; style:map after them)
  const at = style.c.findIndex((c) => isNode(c) && (c.q === 'style:map' || PROP_ORDER.indexOf(local(c.q)) > PROP_ORDER.indexOf(local(q))))
  style.c.splice(at < 0 ? style.c.length : at, 0, n)
  style.self = false
  return n
}

/** changes to a style: attributes of the style itself, and of its property groups */
export interface StylePatch {
  own?: Patch
  groups?: Record<string, Patch>
  /** added to the positions of the tab stops of its own, points (they are counted from the indent) */
  tabs?: number
}

/** a style whose size is in percent of the style it is based on, with the size that comes to (that one is another now) */
function sized(style: RNode, size: number) {
  const g = kidOf(style, 'text-properties')
  if (g) for (const a of ['fo:font-size', 'style:font-size-asian', 'style:font-size-complex']) if (getAttr(g, a)?.includes('%')) setAttr(g, a, pts(size * 20))
}

const anyIn = (p: Patch | undefined) => !!p && Object.keys(p).length > 0

const NAME_PREFIX: Record<string, string> = dict({ paragraph: 'P', text: 'T', list: 'L', graphic: 'fr', table: 'Table', 'table-cell': 'Cell', 'table-column': 'Column', 'table-row': 'Row' })

/** a style name as the file writes one: what is not a name character as _hex_ */
export const encodeName = (n: string) => n.replace(/^[^\p{L}]|[^\p{L}\p{N}.-]/gu, (c) => `_${c.codePointAt(0)!.toString(16)}_`)

export class StyleWriter {
  /** the automatic styles made, in order */
  readonly made: string[] = []
  /** styles added to office:styles of styles.xml */
  readonly named: string[] = []
  readonly fonts: FontNames = { declared: new Map() }
  private taken = new Set<string>()
  private next = new Map<string, number>()
  private byXml = new Map<string, string>()
  /** the automatic styles made as copies of others, by family and name */
  private written = new Map<string, RNode>()

  constructor(
    private pkg: OdfPackage,
    private sty: OdtStyles,
    private slice: (n: ONode) => string,
  ) {
    const walk = (n: ONode | undefined, depth: number) => {
      for (const k of children(n)) {
        const name = k.attrs['style:name']
        if (name !== undefined) this.taken.add(name)
        if (depth) walk(k, depth - 1)
      }
    }
    // (a style's name is an attribute of an element of a container of the root)
    walk(pkg.content, 1)
    walk(pkg.stylesRoot, 1)
    for (const f of children(child(pkg.content, 'office:font-face-decls'), 'style:font-face')) {
      const name = f.attrs['style:name']
      const family = name && pkg.styles.font(name)
      if (family && (!this.fonts.declared.has(family) || family === name)) this.fonts.declared.set(family, name)
    }
  }

  /** a name no style of the file has */
  private fresh(family: string): string {
    const prefix = NAME_PREFIX[family] ?? 'S'
    let n = this.next.get(prefix) ?? 1
    while (this.taken.has(prefix + n)) n++
    this.next.set(prefix, n + 1)
    this.taken.add(prefix + n)
    return prefix + n
  }

  /** the name of the automatic style with this XML (written with its name where `name` puts it), made once */
  add(family: string, xml: (name: string) => string): string {
    const key = `${family}/${xml('')}`
    let name = this.byXml.get(key)
    if (name === undefined) {
      name = this.fresh(family)
      this.byXml.set(key, name)
      this.made.push(xml(name))
    }
    return name
  }

  /** an automatic text style with some attributes, on top of a named one */
  text(attrs: Patch, parent?: string): string {
    const props = el('style:text-properties', attrs)
    return this.add('text', (name) => `<style:style style:name="${name}" style:family="text"${parent ? ` style:parent-style-name="${escAttr(parent)}"` : ''}>${props.a ? serialize(props) : ''}</style:style>`)
  }

  /**
   * An automatic style like the style `name` with changes. A named style is not copied: the new one is based on it.
   * `parent` replaces the named style it is based on (null: none). Without changes, the style itself.
   */
  like(family: string, name: string | undefined, patch: StylePatch, parent?: string | null): string | undefined {
    const own = name === undefined ? undefined : this.written.get(`${family}/${name}`)
    const chain = own ? [] : this.sty.chain(family, name)
    const k = chain.findIndex((s) => this.sty.common.has(s))
    const autos = k < 0 ? chain : chain.slice(0, k)
    const based = parent === undefined ? (own ? getAttr(own, 'style:parent-style-name') : autos.length ? autos[autos.length - 1].attrs['style:parent-style-name'] : name) : (parent ?? undefined)
    if (parent === undefined && !anyIn(patch.own) && !Object.values(patch.groups ?? {}).some(anyIn) && !patch.tabs) return name
    // (an automatic style based on another one is not what programs write: what they set is put together)
    const node = own ? clone(own) : autos.length ? (rootEl(parseRaw(this.slice(autos[0]))) as RNode) : el('style:style', { 'style:family': family })
    for (const up of autos.slice(1)) {
      for (const g of kidsOf(rootEl(parseRaw(this.slice(up))))) {
        const mine = node.c.find((c): c is RNode => isNode(c) && c.q === g.q)
        if (!mine) {
          node.c.push(clone(g))
          node.self = false
        } else for (const m of g.a.matchAll(/([^\s=]+)\s*=/g)) if (getAttr(mine, m[1]) === undefined) setAttr(mine, m[1], getAttr(g, m[1]))
      }
    }
    if (!own && family === 'paragraph' && (parent !== undefined || this.looks.size)) sized(node, this.sty.chainSize(chain))
    if (patch.own) patchNode(node, patch.own)
    for (const [q, p] of Object.entries(patch.groups ?? {})) if (anyIn(p) && (Object.values(p).some((v) => v !== undefined) || node.c.some((c) => isNode(c) && c.q === q))) patchNode(groupOf(node, q), p)
    if (family === 'paragraph') this.complete(node, parent === undefined ? patch.groups : undefined, based)
    if (patch.tabs) {
      for (const g of kidsOf(node, 'paragraph-properties')) {
        for (const t of kidsOf(kidOf(g, 'tab-stops'), 'tab-stop')) setAttr(t, 'style:position', pts(((toPt(getAttr(t, 'style:position')) ?? 0) + patch.tabs) * 20))
      }
    }
    node.c = node.c.filter((c) => isNode(c) && (c.a.trim() || c.c.length))
    node.self = !node.c.length
    setAttr(node, 'style:display-name', undefined)
    setAttr(node, 'style:parent-style-name', based)
    setAttr(node, 'style:name', undefined)
    // nothing of its own: the named style says it all
    const rest = Object.keys(attrsOf(node)).filter((a) => a !== 'family' && a !== 'parent-style-name')
    if (!node.c.length && !rest.length) return based
    const body = serialize(node).replace(/^<style:style/, '')
    const made = this.add(family, (n) => `<style:style style:name="${n}"${body}`)
    this.written.set(`${family}/${made}`, node)
    return made
  }

  /** a paragraph style and those it is based on: the ones added to the file (the first made first), and the file's (the style first) */
  private upwards(name: string | undefined): { added: ONode[]; chain: ONode[] } {
    const added: ONode[] = []
    for (let n = this.added.get(name ?? ''); n; n = this.added.get(name ?? '')) added.unshift(n), (name = n.attrs['style:parent-style-name'])
    return { added, chain: this.sty.chain('paragraph', name) }
  }

  /** a paragraph style's elements and those of the styles under it, from the default style up */
  private layers(name: string | undefined): (ONode | undefined)[] {
    const { added, chain } = this.upwards(name)
    return [this.pkg.styles.defaults.get('paragraph'), ...chain.reverse().map(this.look), ...added]
  }

  /** whether a paragraph style is right to left, by what it or the styles under it say (as `paraProps` reads it: `page` says nothing) */
  rtl(name: string | undefined): boolean {
    const modes = this.layers(name).map((s) => child(s, 'style:paragraph-properties')?.attrs['style:writing-mode'] ?? '')
    return !!modes.filter((m) => /^(rl|lr)(-tb)?$/.test(m)).pop()?.startsWith('rl')
  }
  /** whether a page of the file is right to left */
  get rtlPages(): boolean {
    return [...this.pkg.styles.pageLayouts.values()].some((l) => /^rl(-tb)?$/.test(child(l, 'style:page-layout-properties')?.attrs['style:writing-mode'] ?? ''))
  }

  /** the attributes of a property group a paragraph style has, those it is based on included; shorthands are written out */
  private said(name: string | undefined, group: string): Record<string, string> {
    const out: Record<string, string> = {}
    for (const s of this.layers(name)) {
      const attrs = child(s, group)?.attrs ?? {}
      for (const short of SHORTHANDS) if (attrs[short] !== undefined) for (const side of SIDES) out[`${short}-${side}`] = attrs[short]
      Object.assign(out, attrs)
    }
    return out
  }

  /** completes what a paragraph style says (see `TOGETHER`) where `patch` changed it (undefined: all of it); `parent`: the style it is based on */
  private complete(style: RNode, patch: Record<string, Patch> | undefined, parent: string | undefined) {
    for (const { group, of } of TOGETHER) {
      const n = style.c.find((c): c is RNode => isNode(c) && c.q === group)
      const names = Object.keys(of)
      if (!n || (patch && !names.some((a) => patch[group] && a in patch[group]))) continue
      const has = (a: string) => getAttr(n, a) !== undefined || SHORTHANDS.some((short) => a.startsWith(short + '-') && getAttr(n, short) !== undefined)
      if (!names.some(has) && !(names.includes('style:contextual-spacing') && getAttr(n, 'loext:contextual-spacing') !== undefined)) continue
      if (getAttr(n, 'style:text-underline-style') === 'none' && group === 'style:text-properties') continue
      const said = this.said(parent, group)
      const more = names.filter((a) => !has(a) && said[a] !== undefined && !of[a].test(said[a]) && !said[a].includes('%'))
      patchNode(n, Object.fromEntries(more.map((a) => [a, said[a]])))
    }
  }

  /** what the named styles say of the text in a paragraph (`name`: its paragraph style) and in a character style */
  under(paragraph: string | undefined, text: ONode | undefined): Props {
    let rp: RP = {}
    let sz = 12
    const add = (n: ONode | undefined) => {
      const t = textProps(child(n && this.look(n), 'style:text-properties'), sz, this.sty.font)
      rp = { ...rp, ...t }
      sz = t.sz ?? sz
    }
    add(this.pkg.styles.defaults.get('paragraph'))
    const def = rp
    const { added, chain } = this.upwards(paragraph)
    for (const s of chain.reverse()) if (this.sty.common.has(s)) add(s)
    added.forEach(add)
    if (text) {
      const para = rp
      rp = {}
      for (const s of this.sty.chain('text', text.attrs['style:name']).reverse()) add(s)
      rp = overStyles(para, rp, def)
    }
    rp.sz ??= fontSize('12pt', 12)
    rp.font ??= 'Times New Roman'
    return parseProps(rPrXml(rp))
  }

  /** the properties of a table style */
  table(name: string | undefined): Record<string, string> {
    return this.sty.props('table', name, 'style:table-properties')
  }

  /** what Word turns off again in a character style over paragraph style `name` (see `RunCtx.on`) */
  toggles(name: string | undefined): RP {
    const { added, chain } = this.upwards(name)
    return this.sty.toggles([...chain.reverse().filter((s) => this.sty.common.has(s)).map(this.look), ...added])
  }

  runProps(rc: RunCtx): Props {
    return parseProps(rPrXml(this.sty.direct(rc), rc.rStyle))
  }

  /** the ids Word knows the file's styles by → the styles */
  private byId?: Map<string, ONode>
  styleOf(family: 'paragraph' | 'text', id: string): ONode | undefined {
    if (!this.byId) {
      this.byId = new Map()
      for (const [s, sid] of this.sty.styleIds) this.byId.set(`${s.attrs['style:family']}/${sid}`, s)
    }
    return this.byId.get(`${family}/${id}`)
  }

  private madeNamed = new Map<string, string>()
  /** the named styles added to the file, by name */
  private added = new Map<string, ONode>()
  /**
   * The name of the paragraph style with a Word id; one the file does not have (a heading level it had no use for) is
   * added to its named styles as `defs`, the styles of the edited document, have it.
   */
  paragraphStyle(id: string | undefined, defs: Map<string, RNode>, lost?: (l: string) => void): string | undefined {
    if (id === undefined) return undefined
    const own = this.styleOf('paragraph', id)
    if (own) return own.attrs['style:name']
    if (id === 'Normal') return undefined
    const known = this.madeNamed.get(id)
    if (known !== undefined) return known
    const def = defs.get(id)
    if (!def) return undefined
    const shown = (attrsOf(kidOf(def, 'name')).val ?? id).replace(/^[a-z]/, (c) => c.toUpperCase())
    let name = encodeName(shown)
    for (let n = 2, base = name; this.taken.has(name); n++) name = `${base}_${n}`
    this.taken.add(name)
    this.madeNamed.set(id, name)
    const parent = this.paragraphStyle(attrsOf(kidOf(def, 'basedOn')).val, defs)
    const next = this.paragraphStyle(attrsOf(kidOf(def, 'next')).val, defs)
    const pPr = kidOf(def, 'pPr')
    const lvl = attrsOf(kidOf(pPr, 'outlineLvl')).val
    const none: Props = new Map()
    const rtl = bidiOf(propsOf(pPr)) ?? this.rtl(parent)
    const pp = el('style:paragraph-properties', paraPatch(none, propsOf(pPr), { listLeft: 0, rtl: { was: rtl, now: rtl }, sides: this.rtlPages }, lost))
    const tp = el('style:text-properties', textPatch(none, propsOf(kidOf(def, 'rPr')), none, this.fonts, lost))
    const style = el(
      'style:style',
      { 'style:name': name, 'style:display-name': shown === name ? undefined : shown, 'style:family': 'paragraph', 'style:parent-style-name': parent, 'style:next-style-name': next, 'style:default-outline-level': lvl === undefined ? undefined : String(Number(lvl) + 1) },
      [pp, tp].filter((g) => g.a),
    )
    this.complete(style, undefined, parent)
    const xml = serialize(style)
    this.named.push(xml)
    this.added.set(name, parseOdfXml(xml))
    return name
  }

  /** the styles as they look now, where that was changed */
  readonly looks = new Map<ONode, { node: ONode; xml: string }>()
  private look = (s: ONode): ONode => this.looks.get(s)?.node ?? s
  /** the size of text under a paragraph style as it looks now */
  sizeUnder(name: string | undefined): number {
    const { added, chain } = this.upwards(name)
    return this.sty.chainSize([...added.reverse(), ...chain.map(this.look)])
  }
  /** the styles sized in percent of one that has another size now keep the one they had */
  keepSizes() {
    const all = [...this.pkg.styles.styles].filter(([k]) => k.startsWith('paragraph/')).map(([, s]) => ({ s, chain: this.sty.chain('paragraph', s.attrs['style:name']) }))
    // (those the others are based on first)
    for (const { s, chain } of this.looks.size ? all.sort((a, b) => a.chain.length - b.chain.length) : []) {
      const size = this.sty.chainSize(chain)
      if (!child(this.look(s), 'style:text-properties')?.attrs['fo:font-size']?.includes('%') || Math.abs(size - this.sizeUnder(s.attrs['style:name'])) < 0.01) continue
      const node = rootEl(parseRaw(this.looks.get(s)?.xml ?? this.slice(s))) as RNode
      sized(node, size)
      this.looked(s, serialize(node))
    }
  }
  private looked(style: ONode, xml: string) {
    this.looks.set(style, { node: parseOdfXml(xml), xml })
  }
  /** gives a named style the look its Word style was given */
  relook(style: ONode, was: RNode, now: RNode, lost?: (l: string) => void) {
    const none: Props = new Map()
    const dir = this.rtl(style.attrs['style:name'])
    const bidi = [bidiOf(propsOf(kidOf(was, 'pPr'))), bidiOf(propsOf(kidOf(now, 'pPr')))]
    const rtl = { was: bidi[0] ?? dir, now: bidi[1] ?? (bidi[0] === undefined ? dir : this.rtl(style.attrs['style:parent-style-name'])) }
    const pp = paraPatch(propsOf(kidOf(was, 'pPr')), propsOf(kidOf(now, 'pPr')), { listLeft: 0, rtl, sides: this.rtlPages }, lost)
    const [a, b] = [propsOf(kidOf(was, 'rPr')), propsOf(kidOf(now, 'rPr'))]
    const tp = textPatch(a, b, none, this.fonts, lost)
    // what the style no longer says comes from the style it is based on
    const gone: Props = new Map([...a].filter(([l]) => !b.has(l)))
    const says = textPatch(none, b, none, this.fonts)
    for (const k of Object.keys({ ...textPatch(gone, none, none, this.fonts), ...textPatch(none, gone, none, this.fonts) })) if (!(k in says)) tp[k] = undefined
    if (gone.has('rFonts')) for (const s of ['', '-asian', '-complex']) (tp[`style:font-name${s}`] = undefined), (tp[s ? `style:font-family${s}` : 'fo:font-family'] = undefined)
    if (!anyIn(pp) && !anyIn(tp)) return
    const node = rootEl(parseRaw(this.slice(style))) as RNode
    if (anyIn(pp)) patchNode(groupOf(node, 'style:paragraph-properties'), pp)
    if (anyIn(tp)) patchNode(groupOf(node, 'style:text-properties'), tp)
    this.complete(node, { 'style:paragraph-properties': pp, 'style:text-properties': tp }, style.attrs['style:parent-style-name'])
    this.looked(style, serialize(node))
  }
}
