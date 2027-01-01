/**
 * Shared OOXML builders for all format converters (iWork, ODF, legacy binary/RTF, Visio, plain/CSV/Markdown):
 * OPC packaging (parts, relationships, content types), WordprocessingML, SpreadsheetML, and PresentationML helpers.
 */
import { dict } from './dict'
import { escAttr, escText, xText } from './raw'
import { writeZip, type PartData } from './zipwrite'

export const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
export const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'

export const WML_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
export const SML_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
export const PML_CT = 'application/vnd.openxmlformats-officedocument.presentationml'
export const THEME_CT = 'application/vnd.openxmlformats-officedocument.theme+xml'

export const WML_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'

/**
 * How a text box says (in its `wps:bodyPr`) that it grows with its text and is never lower than its own height, as boxes
 * of other programs are. Word has none such: a box that fits its text is as high as that, so an extension says the rest,
 * which Word passes over.
 */
export const FIT_LEAST = '<a:spAutoFit/><a:extLst><a:ext uri="{5A2D3C1E-7B64-4E0F-9C38-1D6E8F0B2A97}"><oe:least xmlns:oe="urn:p10node:office-engine:text-box"/></a:ext></a:extLst>'

export const SML_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
export const SML_NS_R = `${SML_NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`

export const PML_NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'

export const PML_GRP =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
export const PML_CLRMAP =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'

// ---------------------------------------------------------------- OPC packaging

/** the pictures a browser shows */
const WEB_MIME: Record<string, string> = dict({
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  jpe: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  ico: 'image/x-icon',
})
const BINARY = 'application/octet-stream'

const MIME: Record<string, string> = dict({
  ...WEB_MIME,
  tif: 'image/tiff',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  pict: 'image/pict',
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
})

/** a package part and its relationships */
export class Part {
  rels: string[] = []
  private links = new Map<string, string>()
  constructor(readonly path: string) {}

  /** relationship id of a target, the same one for the same target (relationship types are the officeDocument ones: image, hyperlink…; others by their whole address) */
  rel(type: string, target: string, external = false): string {
    const key = `${type} ${target}`
    let id = this.links.get(key)
    if (!id) this.links.set(key, (id = this.addRel(type, target, external)))
    return id
  }

  /** a relationship of its own, whether or not the target has one: for references counted by their position */
  addRel(type: string, target: string, external = false): string {
    const id = `rId${this.rels.length + 1}`
    this.rels.push(`<Relationship Id="${id}" Type="${type.includes(':') ? type : `${REL_NS}/${type}`}" Target="${escAttr(target)}"${external ? ' TargetMode="External"' : ''}/>`)
    return id
  }

  get relsPath(): string {
    const slash = this.path.lastIndexOf('/')
    return `${this.path.slice(0, slash)}/_rels/${this.path.slice(slash + 1)}.rels`
  }

  relsXml(): string {
    return `${XML_HEAD}<Relationships xmlns="${PKG_REL_NS}">${this.rels.join('')}</Relationships>`
  }
}

function rootRelsXml(target: string, extra = ''): string {
  return `${XML_HEAD}<Relationships xmlns="${PKG_REL_NS}"><Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="${target}"/>${extra}</Relationships>`
}

/**
 * Collects parts, content types, relationships and media, then writes an OOXML ZIP package.
 *
 * `[Content_Types].xml` lists the parts in the order they were first declared or added, the main part before all
 * others. That order is part of what a converter writes: documents are compared by the bytes of their parts
 * (`OpcPackage.partKeys`), so a converter whose parts are listed in another order than they are written declares them.
 */
export class OoxmlPack {
  private files = new Map<string, PartData>()
  private overrides = new Map<string, string>()
  private defaults = new Set<string>()
  private rootRels: string[] = []

  /** `main`: path of the main part; `mime`: type of the package, which the main part's content type is made of */
  constructor(
    private main: string,
    private mime: string,
  ) {
    this.declare(main, `${mime}.main+xml`)
  }

  /** gives a part its place in `[Content_Types].xml` (the part itself is added later) */
  declare(path: string, contentType: string): this {
    this.overrides.set(path, contentType)
    return this
  }

  /** adds a file, with optional `<Override>` content type and part relationships */
  add(path: string, data: PartData, contentType?: string, part?: Part): this {
    this.files.set(path, data)
    if (contentType) this.declare(path, contentType)
    if (part?.rels.length) this.addRels(part)
    return this
  }

  /** adds a part that the package itself relates to (its properties) */
  addRoot(type: string, path: string, data: PartData, contentType: string): this {
    this.rootRels.push(`<Relationship Id="rId${this.rootRels.length + 2}" Type="${type}" Target="${path}"/>`)
    return this.add(path, data, contentType)
  }

  /** adds a `Part` and its `.rels` (even when `rels` is empty if `alwaysRels` is set) */
  addPart(part: Part, data: PartData, contentType: string, alwaysRels = false): this {
    this.files.set(part.path, data)
    this.declare(part.path, contentType)
    if (alwaysRels || part.rels.length) this.addRels(part)
    return this
  }

  /** writes a part's `.rels` as they are now: a part that gets relationships after it is added has this called last */
  addRels(part: Part): this {
    this.files.set(part.relsPath, part.relsXml())
    return this
  }

  /** adds the main part with its `.rels`: last, when all its relationships are known */
  addMain(part: Part, data: PartData): this {
    this.files.set(this.main, data)
    return this.addRels(part)
  }

  /** registers a `<Default>` extension (e.g. `vml`, `png`) */
  addDefault(ext: string, contentType?: string): this {
    const e = ext.toLowerCase()
    this.defaults.add(`<Default Extension="${e}" ContentType="${contentType ?? MIME[e] ?? BINARY}"/>`)
    return this
  }

  /** adds a picture under its source's file extension: one a browser shows by its type, any other (a metafile, TIFF) as binary data */
  addWebMedia(path: string, bytes: PartData): this {
    return this.addMedia(path, bytes, WEB_MIME[path.split('.').pop()!.toLowerCase()] ?? BINARY)
  }

  /** adds a binary media file and registers its extension in `[Content_Types].xml` */
  addMedia(path: string, bytes: PartData, contentType?: string): this {
    this.files.set(path, bytes)
    const ext = path.split('.').pop()?.toLowerCase()
    if (ext) this.addDefault(ext, contentType)
    return this
  }

  /** writes the ZIP blob: `[Content_Types].xml` and `_rels/.rels` first, as Office does, then the parts as added */
  pack(opts?: { undated?: boolean }): Promise<Blob> {
    return writeZip(this.parts(), this.mime, opts)
  }

  /** the files of the package, not packed */
  parts(): Map<string, PartData> {
    const overrides = [...this.overrides].map(([path, type]) => `<Override PartName="/${path}" ContentType="${type}"/>`).join('')
    const types =
      `${XML_HEAD}<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>${[...this.defaults].join('')}${overrides}</Types>`
    return new Map<string, PartData>([['[Content_Types].xml', types], ['_rels/.rels', rootRelsXml(this.main, this.rootRels.join(''))], ...this.files])
  }
}

// ---------------------------------------------------------------- WordprocessingML helpers

const WML_SEP_PPR = '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'

/** Word's required separator (-1) and continuationSeparator (0) entries for footnotes / endnotes */
function wmlNoteSeparators(kind: 'footnote' | 'endnote'): string {
  return (
    `<w:${kind} w:type="separator" w:id="-1"><w:p>${WML_SEP_PPR}<w:r><w:separator/></w:r></w:p></w:${kind}>` +
    `<w:${kind} w:type="continuationSeparator" w:id="0"><w:p>${WML_SEP_PPR}<w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`
  )
}

/** footnotes.xml / endnotes.xml: Word's separators, then the notes */
export function wmlNotesXml(kind: 'footnote' | 'endnote', notes: string, ns = WML_NS): string {
  return `${XML_HEAD}<w:${kind}s ${ns}>${wmlNoteSeparators(kind)}${notes}</w:${kind}s>`
}

/** wraps body XML in `<w:document><w:body>…</w:body></w:document>` */
export function wmlDocumentXml(body: string, finalSect = '', ns = WML_NS): string {
  return `${XML_HEAD}<w:document ${ns}><w:body>${body || '<w:p/>'}${finalSect}</w:body></w:document>`
}

// ---------------------------------------------------------------- SpreadsheetML helpers

/**
 * Excel sheet name: forbidden characters replaced, 31-char limit, case-insensitive deduplication. `biff`: a name Excel
 * wrote itself, whose spaces at the ends are kept (a control character, from a damaged file, is replaced).
 */
export function smlSheetName(name: string, used: Set<string>, biff = false): string {
  const re = biff ? /[[\]:*?/\\\u0000-\u001f]/g : /[[\]:*?/\\]/g
  const cut = name.replace(re, '_').replace(/^'+|'+$/g, '').slice(0, 31)
  const base = (biff ? cut : cut.trim()) || 'Sheet'
  let out = base
  for (let k = 2; used.has(out.toLowerCase()); k++) out = `${base.slice(0, 31 - ` (${k})`.length)} (${k})`
  used.add(out.toLowerCase())
  return out
}

/**
 * Names of cells and formulas that Excel does not take, by what a file of another kind calls them (in lower case), with
 * what they are called in a workbook: what `fit` makes of each, and a number where that is the name of another.
 */
export function smlDefinedNames(names: string[], fit: (name: string) => string): Map<string, string> {
  const out = new Map<string, string>()
  const used = new Set(names.map((n) => n.toLowerCase()))
  const next = new Map<string, number>()
  for (const name of names) {
    const fitting = fit(name)
    if (fitting === name || out.has(name.toLowerCase())) continue
    const low = fitting.toLowerCase()
    let now = fitting
    let k = next.get(low) ?? 2
    while (used.has(now.toLowerCase())) now = `${fitting.slice(0, 240)}_${k++}`
    next.set(low, k)
    used.add(now.toLowerCase())
    out.set(name.toLowerCase(), now)
  }
  return out
}

/** Deduplicating builder for XLSX `xl/styles.xml` (fonts, fills, borders, numFmts, cellXfs). */
export class StyleSheetBuilder {
  private fontIds = new Map<string, number>()
  private fillIds = new Map<string, number>()
  private borderIds = new Map<string, number>()
  private fmtIds = new Map<string, number>()
  private xfIds = new Map<string, number>()
  readonly fontXml: string[] = []
  readonly fillXml = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
  readonly borderXml = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
  private fmtList: string[] = []
  readonly xfXml: string[] = []

  private intern(map: Map<string, number>, list: string[], xml: string, offset = 0): number {
    let id = map.get(xml)
    if (id === undefined) {
      id = list.length + offset
      map.set(xml, id)
      list.push(xml)
    }
    return id
  }

  addFont(xml: string): number {
    return this.intern(this.fontIds, this.fontXml, xml)
  }

  addFill(xml: string): number {
    return this.intern(this.fillIds, this.fillXml, xml)
  }

  addSolidFill(rgb: string | undefined): number {
    if (!rgb) return 0
    return this.addFill(`<fill><patternFill patternType="solid"><fgColor rgb="FF${rgb}"/><bgColor indexed="64"/></patternFill></fill>`)
  }

  addBorder(xml: string): number {
    if (xml === this.borderXml[0]) return 0
    return this.intern(this.borderIds, this.borderXml, xml)
  }

  addNumFmt(code: string | undefined): number {
    if (!code) return 0
    return this.intern(this.fmtIds, this.fmtList, code, 164)
  }

  addXf(xml: string): number {
    return this.intern(this.xfIds, this.xfXml, xml)
  }

  /** Serializes `xl/styles.xml`. Pass `explicitFormats` when custom format IDs come from an external table (e.g. BIFF). */
  xml(explicitFormats?: Iterable<[number, string]>, ns = SML_NS): string {
    const fmts = explicitFormats
      ? [...explicitFormats].map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${escAttr(code)}"/>`)
      : [...this.fmtIds].map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escAttr(code)}"/>`)
    return (
      `${XML_HEAD}<styleSheet ${ns}>` +
      (fmts.length ? `<numFmts count="${fmts.length}">${fmts.join('')}</numFmts>` : '') +
      `<fonts count="${this.fontXml.length}">${this.fontXml.join('')}</fonts>` +
      `<fills count="${this.fillXml.length}">${this.fillXml.join('')}</fills>` +
      `<borders count="${this.borderXml.length}">${this.borderXml.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.xfXml.length}">${this.xfXml.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    )
  }
}

/** xl/sharedStrings.xml from a list of plain strings */
export function smlSharedStringsXml(strings: Iterable<string>, count: number, ns = SML_NS): string {
  const sst = [...strings].map((t) => `<si><t xml:space="preserve">${escText(xText(t))}</t></si>`).join('')
  return `${XML_HEAD}<sst ${ns} count="${count}" uniqueCount="${count}">${sst}</sst>`
}

export interface XlsxPackSheet {
  name: string
  data: PartData
  part?: Part
  state?: 'hidden' | 'veryHidden'
}

/** a package for a workbook of `sheets` sheets: its own parts come before the extra ones (comments) in `[Content_Types].xml` */
export function xlsxPack(sheets: number): OoxmlPack {
  const pack = new OoxmlPack('xl/workbook.xml', `${SML_CT}.sheet`)
  pack.declare('xl/styles.xml', `${SML_CT}.styles+xml`)
  pack.declare('xl/sharedStrings.xml', `${SML_CT}.sharedStrings+xml`)
  for (let k = 1; k <= sheets; k++) pack.declare(`xl/worksheets/sheet${k}.xml`, `${SML_CT}.worksheet+xml`)
  return pack
}

/** how a workbook made from another format says so (`fileVersion appName`) */
export const CONVERTED = 'converted'

/** Writes an XLSX package (workbook, sheets, styles, sharedStrings, and any extra parts already added to `pack`, an `xlsxPack`). */
export function packXlsx(opts: {
  pack?: OoxmlPack
  sheets: XlsxPackSheet[]
  stylesXml: string
  sharedStringsXml: string
  activeTab: number
  firstSheet?: number
  date1904?: boolean
  workbookPr?: boolean
  /** the parts of the workbooks it links to, in the order of the numbers formulas give them (`[1]Prices!B1`) */
  externalLinks?: string[]
  definedNames?: string
  fullCalcOnLoad?: boolean
  /** formulas in a circle are computed in rounds: at most how many, and the change of a value that ends them */
  iterate?: { count: number; delta: number }
  /** cells hold what their number formats show */
  precisionAsShown?: boolean
  /** made from a file of another format, not every macro and name of which is kept */
  converted?: boolean
}): Promise<Blob> {
  const pack = opts.pack ?? xlsxPack(opts.sheets.length)
  const wb = new Part('xl/workbook.xml')
  const sheetTags = opts.sheets
    .map((s, k) => {
      const path = `xl/worksheets/sheet${k + 1}.xml`
      pack.add(path, s.data, undefined, s.part)
      const rid = wb.rel('worksheet', `worksheets/sheet${k + 1}.xml`)
      return `<sheet name="${escAttr(s.name)}" sheetId="${k + 1}"${s.state ? ` state="${s.state}"` : ''} r:id="${rid}"/>`
    })
    .join('')
  wb.rel('styles', 'styles.xml')
  wb.rel('sharedStrings', 'sharedStrings.xml')
  pack.add('xl/styles.xml', opts.stylesXml)
  pack.add('xl/sharedStrings.xml', opts.sharedStringsXml)
  const links = (opts.externalLinks ?? []).map((target) => `<externalReference r:id="${wb.rel('externalLink', target)}"/>`).join('')
  const pr = opts.date1904 ? '<workbookPr date1904="1"/>' : opts.workbookPr ? '<workbookPr/>' : ''
  const first = opts.firstSheet && opts.firstSheet > 0 ? ` firstSheet="${opts.firstSheet}"` : ''
  let calc = ''
  if (opts.iterate) {
    const { count, delta } = opts.iterate
    // (from 1 to 32767 in Excel, and 100 and 0.001 where nothing else is said)
    calc += ` iterate="1" iterateCount="${count >= 1 ? Math.min(Math.floor(count), 32767) : 100}" iterateDelta="${delta >= 0 && delta < Infinity ? delta : 0.001}"`
  }
  if (opts.precisionAsShown) calc += ' fullPrecision="0"'
  if (opts.fullCalcOnLoad) calc += ' fullCalcOnLoad="1"'
  const wbXml =
    `${XML_HEAD}<workbook ${SML_NS_R}>${opts.converted ? `<fileVersion appName="${CONVERTED}"/>` : ''}${pr}<bookViews><workbookView${first} activeTab="${Math.max(0, opts.activeTab)}"/></bookViews>` +
    `<sheets>${sheetTags}</sheets>${links && `<externalReferences>${links}</externalReferences>`}${opts.definedNames ?? ''}${calc && `<calcPr${calc}/>`}</workbook>`
  return pack.addMain(wb, wbXml).pack()
}

/** xl/drawings/vmlDrawingN.vml: the note boxes (Excel shows a comment from its shape); shape ids from `block` on */
export function smlVmlNotes(notes: { r: number; c: number; shown?: boolean }[], block: number): string {
  const blocks = Array.from({ length: Math.ceil((notes.length + 1) / 1024) }, (_, i) => block + i).join(',')
  const shapes = notes
    .map(
      ({ r, c, shown }, i) =>
        `<v:shape id="_x0000_s${block * 1024 + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:${shown ? 'visible' : 'hidden'}" fillcolor="#ffffe1" o:insetmode="auto">` +
        '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>' +
        '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
        `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${r}, 2, ${c + 3}, 15, ${r + 4}, 16</x:Anchor><x:AutoFill>False</x:AutoFill>` +
        `<x:Row>${r}</x:Row><x:Column>${c}</x:Column>${shown ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`,
    )
    .join('')
  return (
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${blocks}"/></o:shapelayout>` +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    `${shapes}</xml>`
  )
}

// ---------------------------------------------------------------- PresentationML helpers

/** `ppt/slides/slideN.xml` */
export function pmlSlideXml(shapes: string, opts: { bg?: string; name?: string; hidden?: boolean; attrs?: string } = {}): string {
  const show = opts.hidden ? ' show="0"' : ''
  const name = opts.name !== undefined ? ` name="${escAttr(opts.name)}"` : ''
  return `${XML_HEAD}<p:sld ${PML_NS}${show}${opts.attrs ?? ''}><p:cSld${name}>${opts.bg ?? ''}<p:spTree>${PML_GRP}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
}

/** `ppt/slideLayouts/slideLayoutN.xml` */
export function pmlLayoutXml(shapes: string, opts: { name: string; type?: string; bg?: string; attrs?: string }): string {
  const type = opts.type ? ` type="${opts.type}"` : ''
  return `${XML_HEAD}<p:sldLayout ${PML_NS}${type} preserve="1"${opts.attrs ?? ''}><p:cSld name="${escAttr(opts.name)}">${opts.bg ?? ''}<p:spTree>${PML_GRP}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`
}

/** `ppt/slideMasters/slideMasterN.xml` */
export function pmlMasterXml(opts: { bg: string; shapes?: string; layoutIds: string; txStyles: string }): string {
  return `${XML_HEAD}<p:sldMaster ${PML_NS}><p:cSld>${opts.bg}<p:spTree>${PML_GRP}${opts.shapes ?? ''}</p:spTree></p:cSld>${PML_CLRMAP}<p:sldLayoutIdLst>${opts.layoutIds}</p:sldLayoutIdLst>${opts.txStyles}</p:sldMaster>`
}

/** `ppt/presentation.xml` */
export function pmlPresentationXml(opts: { masterIds: string; sldIds: string; cx: number; cy: number; notesIds?: string; notesCx?: number; notesCy?: number; attrs?: string }): string {
  return (
    `${XML_HEAD}<p:presentation ${PML_NS} saveSubsetFonts="1"${opts.attrs ?? ''}><p:sldMasterIdLst>${opts.masterIds}</p:sldMasterIdLst>${opts.notesIds ?? ''}` +
    `${opts.sldIds ? `<p:sldIdLst>${opts.sldIds}</p:sldIdLst>` : ''}<p:sldSz cx="${opts.cx}" cy="${opts.cy}"/><p:notesSz cx="${opts.notesCx ?? 6858000}" cy="${opts.notesCy ?? 9144000}"/></p:presentation>`
  )
}

/**
 * What an `a:blip` holds beside its picture when it has an SVG version: `r:embed` names the raster every program draws,
 * this extension the SVG the newer ones draw instead (MS-ODRAWXML). `rid`: the relationship to the SVG.
 */
export const svgBlipExt = (rid: string): string =>
  `<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${rid}"/></a:ext></a:extLst>`
