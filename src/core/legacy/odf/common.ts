/**
 * OpenDocument plumbing shared by the text, spreadsheet and presentation converters: the package (ZIP or flat XML),
 * an element tree with mixed content kept in order, styles with their inheritance, lengths.
 */
import { decodeEntities, MAX_XML_DEPTH, tooDeep } from '../../xml'
import type { ZipArchive } from '../../zip'
import { dict } from '../../dict'
import { type CustomValue, type DocProps, isoDate } from '../props'

/** an element: qualified name with the usual ODF prefix (office:, style:, text:, table:, draw:, fo:…), attributes decoded */
export interface ONode {
  name: string
  attrs: Record<string, string>
  /** child elements and text, in document order (text decoded; whitespace kept as is) */
  kids: (ONode | string)[]
}

/** the prefixes used for the ODF namespaces whatever a file declares */
const CANON: Record<string, string> = dict({
  'urn:oasis:names:tc:opendocument:xmlns:office:1.0': 'office',
  'urn:oasis:names:tc:opendocument:xmlns:style:1.0': 'style',
  'urn:oasis:names:tc:opendocument:xmlns:text:1.0': 'text',
  'urn:oasis:names:tc:opendocument:xmlns:table:1.0': 'table',
  'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0': 'draw',
  'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0': 'fo',
  'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0': 'svg',
  'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0': 'number',
  'urn:oasis:names:tc:opendocument:xmlns:presentation:1.0': 'presentation',
  'urn:oasis:names:tc:opendocument:xmlns:meta:1.0': 'meta',
  'urn:oasis:names:tc:opendocument:xmlns:chart:1.0': 'chart',
  'urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0': 'dr3d',
  'urn:oasis:names:tc:opendocument:xmlns:form:1.0': 'form',
  'urn:oasis:names:tc:opendocument:xmlns:script:1.0': 'script',
  'urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0': 'smil',
  'urn:oasis:names:tc:opendocument:xmlns:animation:1.0': 'anim',
  'urn:oasis:names:tc:opendocument:xmlns:config:1.0': 'config',
  'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0': 'loext',
  'http://openoffice.org/2009/office': 'officeooo',
  'http://www.w3.org/1999/xlink': 'xlink',
  'http://purl.org/dc/elements/1.1/': 'dc',
  'http://www.w3.org/1998/Math/MathML': 'math',
})

const ATTR = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g

/** where an element is in its XML: its start tag [s, open), its content [open, close) and its end tag [close, e); a self-closing one has none of the last two */
export interface Span {
  s: number
  open: number
  close: number
  e: number
}

/** The text an XML document was parsed from, and where its elements are in it: what is not changed is written back from there. */
export class SourceMap {
  readonly spans = new Map<ONode, Span>()
  /**
   * Why pieces of this text cannot be put next to ones written here (undefined: they can): namespace prefixes other than
   * the usual ODF ones, declarations that change on the way, elements that do not close as they open.
   */
  odd?: string
  /** the namespace of each prefix (one that means two makes the file `odd`) */
  readonly prefixes = new Map<string, string>()
  constructor(readonly xml: string) {}

  /** an element as written */
  slice(n: ONode): string | undefined {
    const p = this.spans.get(n)
    return p && this.xml.slice(p.s, p.e)
  }

  /** the start tag of an element as written (never self-closing) */
  tag(n: ONode): string | undefined {
    const p = this.spans.get(n)
    return p && this.xml.slice(p.s, p.open).replace(/\s*\/>$/, '>')
  }
}

const CANON_PREFIX = new Set(Object.values(CANON))

/**
 * Parses XML into ONodes (the root element); namespace prefixes are made the canonical ODF ones. One pass straight
 * to the tree (a large spreadsheet's content.xml is 100 MB and more); a namespace scope is copied only by the
 * elements that declare one. `map` (made of the same text) takes where the elements are.
 */
export function parseOdfXml(xml: string, map?: SourceMap): ONode {
  const base = new Map<string, string>()
  const stack: { node: ONode; scope: Map<string, string> }[] = []
  let scope = base
  let root: ONode | undefined
  /** prefix → canonical prefix, per scope (most files declare every namespace once, on the root) */
  const canonOf = new WeakMap<Map<string, string>, Map<string, string>>()
  const fix = (q: string) => {
    const i = q.indexOf(':')
    if (i < 0) return q
    let memo = canonOf.get(scope)
    if (!memo) canonOf.set(scope, (memo = new Map()))
    const prefix = q.slice(0, i)
    let canon = memo.get(prefix)
    if (canon === undefined) memo.set(prefix, (canon = CANON[scope.get(prefix) ?? ''] ?? prefix))
    return canon === prefix ? q : canon + q.slice(i)
  }
  const n = xml.length
  let i = 0
  while (i < n) {
    const lt = xml.indexOf('<', i)
    const top = stack[stack.length - 1]
    if (lt < 0) {
      if (top) top.node.kids.push(decodeEntities(xml.slice(i)))
      break
    }
    if (lt > i && top) top.node.kids.push(decodeEntities(xml.slice(i, lt)))
    const c = xml.charCodeAt(lt + 1)
    // comments, CDATA, declarations, processing instructions
    if (c === 33 || c === 63) {
      let end: number
      if (xml.startsWith('<!--', lt)) end = xml.indexOf('-->', lt) + 3
      else if (xml.startsWith('<![CDATA[', lt)) {
        end = xml.indexOf(']]>', lt) + 3
        if (top) top.node.kids.push(xml.slice(lt + 9, end > 2 ? end - 3 : n))
      } else if (c === 63) end = xml.indexOf('?>', lt) + 2
      else {
        end = xml.indexOf('>', lt) + 1
        if (map && xml.slice(lt, end).includes('[')) map.odd ??= 'it has a document type of its own'
      }
      i = end <= 2 ? n : end
      continue
    }
    if (c === 47) {
      const gt = xml.indexOf('>', lt)
      const closed = stack.pop()
      if (map) {
        const p = closed && map.spans.get(closed.node)
        if (p) {
          p.close = lt
          p.e = gt < 0 ? n : gt + 1
        }
        const name = xml.slice(lt + 2, gt < 0 ? n : gt).trim()
        if (!p || !xml.startsWith(name, p.s + 1) || /[^\s>]/.test(xml[p.s + 1 + name.length])) map.odd ??= 'its XML is damaged'
      }
      scope = stack.length ? stack[stack.length - 1].scope : base
      i = gt < 0 ? n : gt + 1
      continue
    }
    // the tag ends at the first ">" outside quotes
    let gt = -1
    let q = 0
    for (let j = lt + 1; j < n; j++) {
      const ch = xml.charCodeAt(j)
      if (q) {
        if (ch === q) q = 0
      } else if (ch === 34 || ch === 39) q = ch
      else if (ch === 62) {
        gt = j
        break
      }
    }
    if (gt < 0) gt = n
    const self = xml.charCodeAt(gt - 1) === 47
    const body = xml.slice(lt + 1, self ? gt - 1 : gt)
    const nameEnd = body.search(/[\s/>]|$/)
    const qname = body.slice(0, nameEnd)
    const pairs: [string, string][] = []
    let own = scope
    if (nameEnd < body.length) {
      for (const m of body.slice(nameEnd).matchAll(ATTR)) {
        const v = decodeEntities(m[2] ?? m[3] ?? '')
        if (m[1].startsWith('xmlns:')) {
          if (own === scope) own = new Map(scope)
          const prefix = m[1].slice(6)
          own.set(prefix, v)
          // (a prefix that means the same everywhere in the file, the usual one for an ODF namespace)
          if (map && ((CANON[v] ?? prefix) !== prefix || (CANON_PREFIX.has(prefix) && !CANON[v]) || (map.prefixes.get(prefix) ?? v) !== v)) map.odd ??= 'it names the namespaces in its own way'
          map?.prefixes.set(prefix, v)
        } else pairs.push([m[1], v])
      }
    }
    scope = own
    const node: ONode = { name: fix(qname), attrs: {}, kids: [] }
    map?.spans.set(node, { s: lt, open: gt + 1, close: gt + 1, e: gt + 1 })
    for (const [k, v] of pairs) node.attrs[fix(k)] = v
    if (top) top.node.kids.push(node)
    else root ??= node
    if (self) scope = top ? top.scope : base
    else if (stack.length >= MAX_XML_DEPTH) throw tooDeep()
    else stack.push({ node, scope })
    i = gt + 1
  }
  if (!root) throw new Error('Empty XML document')
  if (map && stack.length) map.odd ??= 'its XML is damaged'
  return root
}

export const isEl = (x: ONode | string | undefined): x is ONode => typeof x === 'object' && x !== null

/** the first child element with the name */
export const child = (n: ONode | undefined, name: string): ONode | undefined => n?.kids.find((k): k is ONode => isEl(k) && k.name === name)

/** the child elements (with the name, when given) */
export const children = (n: ONode | undefined, name?: string): ONode[] => (n ? n.kids.filter((k): k is ONode => isEl(k) && (!name || k.name === name)) : [])

/** every descendant element with the name (not looking inside a match) */
export function descendants(n: ONode | undefined, name: string, out: ONode[] = []): ONode[] {
  for (const k of children(n)) {
    if (k.name === name) out.push(k)
    else descendants(k, name, out)
  }
  return out
}

/** the text of an element and its descendants (text:s, text:tab, text:line-break as the characters they stand for) */
export function textContent(n: ONode | string): string {
  if (typeof n === 'string') return n
  // (as many spaces as it says, 1 to 1000 as the readers of each kind of file take them: a negative count threw)
  if (n.name === 'text:s') return ' '.repeat(Math.max(1, Math.min(1000, Math.floor(Number(n.attrs['text:c'] ?? 1)) || 1)))
  if (n.name === 'text:tab') return '\t'
  if (n.name === 'text:line-break') return '\n'
  if (n.name === 'text:note' || n.name === 'office:annotation') return ''
  return n.kids.map(textContent).join('')
}

/** a length in points: "2.5cm", "12pt", "0.5in", "10mm", "1pc", "96px"; undefined for none or a percentage */
export function toPt(v: string | undefined): number | undefined {
  // (a length is short: the pattern over a long run of spaces takes minutes)
  if (v === undefined || v.length > 100) return undefined
  const m = /^\s*(-?[\d.]+(?:e-?\d+)?)\s*(cm|mm|in|inch|pt|pc|px|em)?\s*$/i.exec(v)
  if (!m) return undefined
  const n = Number(m[1])
  // (no page is a billion points wide, and every unit of one that large stays a number)
  if (!(Math.abs(n) <= 1e9)) return undefined
  switch ((m[2] ?? 'pt').toLowerCase()) {
    case 'cm':
      return (n * 72) / 2.54
    case 'mm':
      return (n * 72) / 25.4
    case 'in':
    case 'inch':
      return n * 72
    case 'pc':
      return n * 12
    case 'px':
      return (n * 72) / 96
    case 'em':
      return n * 12
    default:
      return n
  }
}

/** "#rrggbb" → "RRGGBB" (OOXML); undefined for "transparent" or anything else */
export const toHex = (v: string | undefined) => (/^#[0-9a-f]{6}$/i.test(v ?? '') ? v!.slice(1).toUpperCase() : undefined)

/**
 * `fo:text-transform` capitalize and lowercase, made in the text itself: neither WordprocessingML nor DrawingML has a
 * property for them. As in LibreOffice only the first character of a word changes, and a hyphen does not start a word;
 * a space, tab or line break does. `before` is the text in front of `s` in the paragraph.
 */
export function changeCase(s: string, transform: string | undefined, before = ''): string {
  if (transform === 'lowercase') return s.toLowerCase()
  if (transform !== 'capitalize') return s
  const inWord = /[^ \t\n]$/.test(before)
  return s.replace(/(^|[ \t\n])([^ \t\n])/gu, (m, gap: string, ch: string) => (inWord && !gap ? m : gap + ch.toUpperCase()))
}

/** a style's property groups merged with those it inherits: group ("style:text-properties"…) → attribute → value */
export type StyleProps = Record<string, Record<string, string>>

/**
 * The styles of a document: named styles (styles.xml office:styles), automatic styles (content.xml and styles.xml),
 * default styles per family, list styles, number (data) styles, page layouts and master pages.
 */
export class OdfStyles {
  /** `${family}/${name}` → style:style; automatic content styles override styles.xml ones of the same name */
  readonly styles = new Map<string, ONode>()
  /** automatic styles of styles.xml only (used by master pages, headers and footers) */
  readonly masterAuto = new Map<string, ONode>()
  readonly defaults = new Map<string, ONode>()
  /** text:list-style by name */
  readonly lists = new Map<string, ONode>()
  /** number:number-style, number:date-style, number:currency-style… by name */
  readonly dataStyles = new Map<string, ONode>()
  /** style:page-layout by name */
  readonly pageLayouts = new Map<string, ONode>()
  /** style:master-page by name, in document order */
  readonly masterPages = new Map<string, ONode>()
  /** office:font-face-decls: font name → family ("Liberation Serif" → svg:font-family without quotes) */
  readonly fonts = new Map<string, string>()

  constructor(stylesRoot: ONode | undefined, contentRoot: ONode | undefined) {
    const add = (container: ONode | undefined, master: boolean) => {
      for (const s of children(container)) {
        const name = s.attrs['style:name']
        switch (s.name) {
          case 'style:style':
            if (name) {
              const key = `${s.attrs['style:family']}/${name}`
              if (master) this.masterAuto.set(key, s)
              if (!master || !this.styles.has(key)) this.styles.set(key, s)
            }
            break
          case 'style:default-style':
            this.defaults.set(s.attrs['style:family'], s)
            break
          case 'text:list-style':
            if (name) this.lists.set(name, s)
            break
          case 'style:page-layout':
            if (name) this.pageLayouts.set(name, s)
            break
          case 'style:master-page':
            if (name) this.masterPages.set(name, s)
            break
          default:
            if (s.name.startsWith('number:') && name) this.dataStyles.set(name, s)
        }
      }
    }
    for (const root of [stylesRoot, contentRoot]) {
      for (const f of children(child(root, 'office:font-face-decls'), 'style:font-face')) {
        const fam = (f.attrs['svg:font-family'] ?? f.attrs['style:name'] ?? '').replace(/^['"]|['"]$/g, '')
        if (f.attrs['style:name']) this.fonts.set(f.attrs['style:name'], fam)
      }
    }
    add(child(stylesRoot, 'office:styles'), false)
    add(child(stylesRoot, 'office:automatic-styles'), true)
    add(child(stylesRoot, 'office:master-styles'), false)
    // content automatic styles win over styles.xml ones of the same name
    for (const s of children(child(contentRoot, 'office:automatic-styles'))) {
      const name = s.attrs['style:name']
      if (s.name === 'style:style' && name) this.styles.set(`${s.attrs['style:family']}/${name}`, s)
      else if (s.name === 'text:list-style' && name) this.lists.set(name, s)
      else if (s.name.startsWith('number:') && name) this.dataStyles.set(name, s)
      else if (s.name === 'style:page-layout' && name) this.pageLayouts.set(name, s)
    }
  }

  get(family: string, name: string | undefined): ONode | undefined {
    return name ? this.styles.get(`${family}/${name}`) : undefined
  }

  /** the inheritance chain of a style, the style itself first (parents after, default style last) */
  chain(family: string, name: string | undefined): ONode[] {
    const out: ONode[] = []
    const seen = new Set<string>()
    for (let s = this.get(family, name); s && out.length < 32; s = this.get(family, s.attrs['style:parent-style-name'])) {
      const key = s.attrs['style:name']
      if (seen.has(key)) break
      seen.add(key)
      out.push(s)
    }
    const def = this.defaults.get(family)
    if (def) out.push(def)
    return out
  }

  /** the properties of a style with what it inherits (parents, then the family's default style) */
  props(family: string, name: string | undefined): StyleProps {
    const out: StyleProps = {}
    for (const s of this.chain(family, name).reverse()) {
      for (const g of children(s)) {
        if (!g.name.endsWith('-properties')) continue
        Object.assign((out[g.name] ??= {}), g.attrs)
      }
    }
    return out
  }

  /** the font family a style:font-name refers to (the name itself when no font face declares it) */
  font(name: string | undefined): string | undefined {
    if (!name) return undefined
    return this.fonts.get(name) ?? name
  }
}

export const ODF_PASSWORD_MESSAGE = 'Password-protected OpenDocument files are not supported'

/** whether the columns of a table with these properties go from the right to the left */
export const isRtl = (tp: Record<string, string>) => /^rl(-tb)?$/.test(tp['style:writing-mode'] ?? '')

/**
 * Text turned in its cell or box, by the values of `style:writing-mode`: the w:textDirection of a table cell, the `vert`
 * of a text body. Word writes sideways-lr for the bt-lr of LibreOffice.
 */
const TURNED: Record<string, { cell: string; vert: string }> = dict({
  tb: { cell: 'tbRl', vert: 'eaVert' },
  'tb-rl': { cell: 'tbRl', vert: 'eaVert' },
  'tb-lr': { cell: 'tbLrV', vert: 'eaVert' },
  'tb-rl90': { cell: 'tbRl', vert: 'vert' },
  'sideways-rl': { cell: 'tbRl', vert: 'vert' },
  'bt-lr': { cell: 'btLr', vert: 'vert270' },
  'sideways-lr': { cell: 'btLr', vert: 'vert270' },
})

/** the columns a `style:columns` element sets, two or more: of a page, a section or a box (`gap`: in points, where it says one) */
export function columnsOf(cols: ONode | undefined): { n: number; gap?: number; sep: boolean } | undefined {
  const n = Math.max(1, Math.min(45, Math.floor(Number(cols?.attrs['fo:column-count'] ?? 1)) || 1))
  return n > 1 ? { n, gap: toPt(cols!.attrs['fo:column-gap']), sep: !!child(cols, 'style:column-sep') } : undefined
}

/** the `a:bodyPr` attributes for the columns of a box: Office has them of one width, 16 at most, and draws no line between them */
export function boxColumns(cols: ONode | undefined): string {
  const c = columnsOf(cols)
  return c ? ` numCol="${Math.min(16, c.n)}" spcCol="${Math.round(Math.max(0, Math.min(1584, c.gap ?? 0)) * 12700)}"` : ''
}

/** how the text of a cell or box is turned: the first of its property groups to say so counts (undefined: not at all) */
export function turned(...groups: Record<string, string>[]): { cell: string; vert: string } | undefined {
  // (LibreOffice writes `page` where the format has no name for it, and the value beside it)
  for (const g of groups) {
    const mode = g['loext:writing-mode'] ?? g['style:writing-mode'] ?? g['draw:writing-mode']
    if (mode !== undefined) return TURNED[mode]
  }
  return undefined
}

/** An OpenDocument file: its content, styles, settings and other parts. */
export class OdfPackage {
  private constructor(
    readonly content: ONode,
    readonly stylesRoot: ONode | undefined,
    readonly settings: ONode | undefined,
    readonly meta: ONode | undefined,
    private zip: ZipArchive | null,
  ) {
    this.styles = new OdfStyles(stylesRoot, content)
  }

  readonly styles: OdfStyles

  /** an object's content (a chart, an embedded file) did not make it into the converted file */
  lostObjects = false

  /** whether an embedded object (draw:object) is a chart: its document inline (flat XML) or in a folder of the package */
  async isChart(object: ONode): Promise<boolean> {
    const holds = (n: ONode, depth: number): boolean => depth < 6 && n.kids.some((k) => isEl(k) && (k.name === 'office:chart' || holds(k, depth + 1)))
    if (holds(object, 0)) return true
    const href = object.attrs['xlink:href']
    if (!href || !this.zip || /^[a-z][a-z0-9+.-]*:/i.test(href)) return false
    const path = href.replace(/^\.\//, '').replace(/\/$/, '') + '/content.xml'
    // (the chart element stands after the styles, which can be long)
    return this.zip.has(path) && new TextDecoder().decode((await this.zip.bytes(path)).subarray(0, 1 << 20)).includes('<office:chart')
  }

  /** one XML document, not a package: its relative addresses count from the file itself, not from inside it */
  get flat(): boolean {
    return !this.zip
  }

  /**
   * The address of a link of this file as another file in its folder has it. A relative one counts from inside the
   * package (ODF 1.3 part 2, 3.7): `../plan.odt` is a file next to the document.
   */
  target(href: string): string {
    return this.flat ? href : href.replace(/^\.\.\//, '') || './'
  }

  /** the text of content.xml and styles.xml with their elements' places in it (a package opened to be saved, see `open`) */
  source?: { content: SourceMap; styles?: SourceMap }

  /**
   * Reads a package (ZIP) or a flat XML document (where content, styles, settings and meta are one document).
   * `mapped`: a package that is written back keeps where its elements are (`source`).
   */
  static async open(src: ZipArchive | string, mapped = false): Promise<OdfPackage> {
    if (typeof src === 'string') {
      const root = parseOdfXml(src)
      return new OdfPackage(root, root, child(root, 'office:settings') ? root : undefined, root, null)
    }
    // the document's parts encrypted with a password: their manifest entries say how (manifest:encryption-data);
    // a password on something else (a macro library) leaves the document readable
    if (src.has('META-INF/manifest.xml')) {
      const manifest = parseOdfXml(await src.text('META-INF/manifest.xml'))
      for (const e of children(manifest)) {
        const path = Object.entries(e.attrs).find(([k]) => k.endsWith(':full-path'))?.[1]
        if ((path === 'content.xml' || path === 'styles.xml') && children(e).some((k) => k.name.endsWith(':encryption-data'))) {
          throw new Error(ODF_PASSWORD_MESSAGE)
        }
      }
    }
    const maps = new Map<string, SourceMap>()
    const read = async (p: string) => {
      if (!src.has(p)) return undefined
      const xml = await src.text(p)
      const map = mapped ? new SourceMap(xml) : undefined
      if (map) maps.set(p, map)
      return parseOdfXml(xml, map)
    }
    const content = await read('content.xml')
    if (!content) throw new Error('OpenDocument package without content.xml')
    const pkg = new OdfPackage(content, await read('styles.xml'), await read('settings.xml'), await read('meta.xml'), src)
    if (mapped) pkg.source = { content: maps.get('content.xml')!, styles: maps.get('styles.xml') }
    return pkg
  }

  /** office:body's document element: office:text, office:spreadsheet or office:presentation */
  body(kind: 'text' | 'spreadsheet' | 'presentation'): ONode | undefined {
    return child(child(this.content, 'office:body'), `office:${kind}`)
  }

  /**
   * The bytes of a file an element points to (draw:image, draw:object…): `xlink:href` into the package, or
   * office:binary-data (flat XML). Undefined for external links and missing parts.
   */
  async file(el: ONode): Promise<Uint8Array | undefined> {
    const bin = child(el, 'office:binary-data')
    if (bin) {
      const b64 = textContent(bin).replace(/\s+/g, '')
      try {
        const s = atob(b64)
        const out = new Uint8Array(s.length)
        for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i)
        return out
      } catch {
        return undefined
      }
    }
    const href = el.attrs['xlink:href']
    if (!href || !this.zip || /^[a-z][a-z0-9+.-]*:/i.test(href)) return undefined
    const path = decodeURIComponent(href.replace(/^\.\//, '').replace(/^\//, ''))
    return this.zip.has(path) ? this.zip.bytes(path) : undefined
  }

  /**
   * LibreOffice and OpenOffice write the space between a header and the body into the header's height as well as on
   * its own; others are read as XSL-FO says, the space beside the height.
   */
  get heightsIncludeSpace(): boolean {
    return /^\s*(LibreOffice|OpenOffice|Collabora|NeoOffice|StarOffice)/i.test(this.generator)
  }

  /** the program that wrote the file, as the file says ('' when it does not) */
  get generator(): string {
    const said = child(child(this.meta, 'office:meta'), 'meta:generator')
    return said ? textContent(said) : ''
  }

  /** a config:config-item of settings.xml by name (the first found, for the first view) */
  setting(name: string): string | undefined {
    for (const it of descendants(this.settings, 'config:config-item')) if (it.attrs['config:name'] === name) return textContent(it)
    return undefined
  }
}

/** the document's properties, from its office:meta */
export function odfProps(metaRoot: ONode | undefined): DocProps | undefined {
  const meta = child(metaRoot, 'office:meta')
  if (!meta) return undefined
  const get = (n: string) => {
    const el = child(meta, n)
    return el ? textContent(el).trim() : ''
  }
  const custom = children(meta, 'meta:user-defined').map((el): [string, CustomValue] => {
    const v = textContent(el)
    const type = el.attrs['meta:value-type']
    const value = type === 'boolean' ? v === 'true' : type === 'float' && v.trim() && Number.isFinite(Number(v)) ? Number(v) : type === 'date' && isoDate(v) ? { date: isoDate(v) } : v
    return [el.attrs['meta:name'] ?? '', value]
  })
  return {
    title: get('dc:title'),
    subject: get('dc:subject'),
    creator: get('meta:initial-creator') || get('dc:creator'),
    keywords: children(meta, 'meta:keyword').map((k) => textContent(k).trim()).join(', '),
    description: get('dc:description'),
    lastModifiedBy: get('dc:creator'),
    created: isoDate(get('meta:creation-date')),
    modified: isoDate(get('dc:date')),
    custom,
  }
}

// ---------------------------------------------------------------- tab stops

export interface Tab {
  val: 'left' | 'center' | 'right' | 'decimal' | 'clear'
  /** points from the paragraph's left indent */
  pos: number
  leader?: string
}

const TAB_TYPE: Record<string, Tab['val']> = dict({ left: 'left', center: 'center', right: 'right', char: 'decimal' })

const LEADER: Record<string, string> = dict({ '.': 'dot', '-': 'hyphen', _: 'underscore', '·': 'middleDot', '…': 'dot' })

/** the stops of a `style:tab-stops` element, their positions as the file has them */
export function tabStops(el: ONode): Tab[] {
  return children(el, 'style:tab-stop').flatMap((t): Tab[] => {
    const pos = toPt(t.attrs['style:position'])
    if (pos === undefined) return []
    const tab: Tab = { val: TAB_TYPE[t.attrs['style:type'] ?? 'left'] ?? 'left', pos }
    const lt = t.attrs['style:leader-text'] ?? t.attrs['style:leader-char']
    const lstyle = t.attrs['style:leader-style']
    if (lt && lt !== ' ') tab.leader = LEADER[lt] ?? 'dot'
    else if (lstyle && lstyle !== 'none') tab.leader = lstyle === 'solid' ? 'underscore' : lstyle === 'dash' || lstyle === 'long-dash' ? 'hyphen' : 'dot'
    return [tab]
  })
}

/** how far a header or footer reaches into the page (pt): its height with the space toward the body */
export function headerDepth(props: Record<string, string>, space: 'fo:margin-bottom' | 'fo:margin-top', included: boolean): number {
  const height = toPt(props['svg:height']) ?? toPt(props['fo:min-height']) ?? 0
  const gap = toPt(props[space]) ?? 0
  return included ? Math.max(height, gap) : height + gap
}
