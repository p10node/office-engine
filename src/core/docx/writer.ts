/**
 * DOCX write-back: edited paragraphs are regenerated from their original XML
 * (pPr / rPr / inline objects copied verbatim, only changed properties patched);
 * everything else is written back byte-for-byte.
 */
import { safeHref } from '../url'
import { officeHex } from '../color'
import { relOfType, type OpcPackage } from '../opc'
import { cssFont } from '../fonts'
import {
  clone, el, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, setOrdered, walkOoxml,
  escAttr, escText, type RChild, type RNode,
} from '../raw'
import type { Theme } from '../theme'
import { DOCX_UNDERSTOOD, kid, parseXml, type XEl } from '../xml'
import { Numbering } from './numbering'
import { docxCommentFiles, fixCommentMarks, markEnd, markStart, numbering as commentNumbering, writeDocxComments, type DocxCommentFile } from './comments'
import { PAGE_FIELD, paraSpec, TRACK_SLOT } from './spec'
import { markerLook, type DocxDocument, type GenRun } from './parser'
import { fontName, HIGHLIGHT, readPPr, readRPr } from './styles'
import type {
  Block, CanonStyle, CellSpec, EditOp, EditResult, ParaDirty, ParaSpec, ParaStyle, Paragraph, RunSet, RunStyle, SpecRun, SrcRef, StyleInfo, StyleLook, StyleSetResult,
  TableOp, TableSpec, PageSet, PageSetResult, PageSetup, HFKind, HFLine, HFSet, HFSetResult, TrackMark,
} from './types'
import { RUN_OBJECTS, RUN_TEXT } from './types'
import { dict } from '../dict'
import { MC_NS, mathOmml, OE_NS } from '../math/omml'
import { hash128, hexOf } from '../hash'

export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const NUMBERING_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'
const NUMBERING_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'

const PPR_ORDER = [
  'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd',
  'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi',
  'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection',
  'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange',
]
const RPR_ORDER = [
  'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
  'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u',
  'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange',
]
// move ranges stay with the paragraph (they pair by id / name), at its start and end
const START_MARKS = new Set(['bookmarkStart', 'commentRangeStart', 'permStart', 'moveFromRangeStart', 'moveToRangeStart'])
const END_MARKS = new Set(['bookmarkEnd', 'commentRangeEnd', 'permEnd', 'moveFromRangeEnd', 'moveToRangeEnd'])
/** inline elements around runs that the model does not hold: kept around the runs they held, from the source paragraph */
const WRAPPERS = new Set(['sdt', 'smartTag', 'customXml', 'bdo', 'dir'])
const RUN_STOP = new Set(['p', 'oMath', 'oMathPara', 'pPr', 'rPr', 'r', 'fldSimple'])
// what counts as a run for the ordinals (as the converter's collectRuns): equations and simple fields are kept whole
const RUN_LIKE = new Set(['r', 'oMath', 'oMathPara', 'fldSimple'])
const HL_NAME: Record<string, string> = dict(Object.fromEntries(Object.entries(HIGHLIGHT).map(([k, v]) => [v, k])))

interface ParaLoc {
  node: RNode
  list: RChild[]
  index: number
}

/** Paragraphs of a body item in the same preorder the converter uses. */
export function collectParasRaw(nodes: RChild[]): ParaLoc[] {
  const out: ParaLoc[] = []
  nodes.forEach((n, i) => {
    if (!isNode(n)) return
    if (local(n.q) === 'p') out.push({ node: n, list: nodes, index: i })
    walkOoxml(n, (c, parent, idx) => {
      if (local(c.q) === 'p') out.push({ node: c, list: parent.c, index: idx })
    }, DOCX_UNDERSTOOD)
  })
  return out
}

export function collectRunsRaw(p: RNode): RNode[] {
  const out: RNode[] = []
  walkOoxml(p, (c) => {
    const l = local(c.q)
    if (RUN_LIKE.has(l)) out.push(c)
    return RUN_STOP.has(l)
  }, DOCX_UNDERSTOOD)
  return out
}

// ---------------------------------------------------------------- source lookup

const itemCache = new WeakMap<DocxDocument, Map<number, ParaLoc[]>>()

function itemParas(doc: DocxDocument, item: number): ParaLoc[] {
  let m = itemCache.get(doc)
  if (!m) itemCache.set(doc, (m = new Map()))
  let paras = m.get(item)
  if (!paras) {
    paras = collectParasRaw(parseRaw(doc.items[item] ?? ''))
    if (m.size > 64) m.delete(m.keys().next().value as number)
    m.set(item, paras)
  }
  return paras
}

export function origPara(doc: DocxDocument, pid: number): RNode | undefined {
  const loc = doc.origLoc.get(pid)
  if (!loc) return undefined
  return itemParas(doc, loc.item)[loc.ord]?.node
}

/** for each run of a source paragraph, the wrapper elements (content control, smart tag, direction…) it lies in, outermost first */
const wrapCache = new WeakMap<RNode, Map<RNode, RNode[]>>()
function wrapChains(p: RNode): Map<RNode, RNode[]> {
  let m = wrapCache.get(p)
  if (m) return m
  m = new Map()
  const parent = new Map<RNode, RNode>()
  walkOoxml(p, (c, par) => {
    parent.set(c, par)
    const l = local(c.q)
    if (RUN_LIKE.has(l)) {
      const chain: RNode[] = []
      for (let n: RNode | undefined = par; n && n !== p; n = parent.get(n)) if (WRAPPERS.has(local(n.q))) chain.unshift(n)
      m!.set(c, chain)
    }
    return RUN_STOP.has(l)
  }, DOCX_UNDERSTOOD)
  wrapCache.set(p, m)
  return m
}

/** the opening of a wrapper element: its own properties come with it */
function wrapOpen(n: RNode): string {
  const l = local(n.q)
  const q = n.q
  if (l === 'sdt') {
    const pr = kidOf(n, 'sdtPr')
    return `<${q}${n.a}>${pr ? serialize(pr) : ''}<${prefixOf(q)}sdtContent>`
  }
  const pr = kidsOf(n).filter((c) => local(c.q) === 'smartTagPr' || local(c.q) === 'customXmlPr')
  return `<${q}${n.a}>${pr.map((c) => serialize(c)).join('')}`
}
function wrapClose(n: RNode): string {
  if (local(n.q) !== 'sdt') return `</${n.q}>`
  const end = kidOf(n, 'sdtEndPr')
  return `</${prefixOf(n.q)}sdtContent>${end ? serialize(end) : ''}</${n.q}>`
}

const runCache = new WeakMap<RNode, RNode[]>()
/** the wrappers of the source run `src` points to */
function wrapsOf(doc: DocxDocument, src: SrcRef | undefined): RNode[] {
  const run = origRun(doc, src)
  const p = src && origPara(doc, src[0])
  return (run && p && wrapChains(p).get(run)) || []
}

/** the mark a converter left on a field (see `legacy/odf/odt-record.ts`): in the properties of its run */
function sourceMark(n: RNode | undefined): RNode | undefined {
  const r = n && (local(n.q) === 'r' ? n : kidOf(n, 'r'))
  return kidOf(r, 'rPr')?.c.find((c): c is RNode => isNode(c) && c.q === 'oeo:src')
}

function origRun(doc: DocxDocument, src: SrcRef | undefined): RNode | undefined {
  if (!src) return undefined
  const p = origPara(doc, src[0])
  if (!p) return undefined
  let runs = runCache.get(p)
  if (!runs) runCache.set(p, (runs = collectRunsRaw(p)))
  // (a reference may come from a peer: the name of something every list has is not a run)
  const run = Number.isInteger(src[1]) ? runs[src[1]] : undefined
  return run && src[2] !== undefined ? objectRun(run, src[2]) : run
}

/**
 * A source run with one of its objects alone: the `k`-th (counted as the parser meets them), without the run's other
 * objects and without its text, which the model holds as runs of their own.
 */
function objectRun(run: RNode, k: number): RNode {
  const r = clone(run)
  let n = 0
  r.c = r.c.filter((c) => {
    if (!isNode(c)) return true
    const l = local(c.q)
    if (RUN_TEXT.has(l)) return false
    const first = n
    if (RUN_OBJECTS.has(l)) n++
    else if (l === 'AlternateContent')
      walkOoxml(c, (x) => {
        if (!RUN_OBJECTS.has(local(x.q))) return false
        n++
        return true
      }, DOCX_UNDERSTOOD)
    // no object in it (run properties, markup that is carried along): it stays
    return n === first || (k >= first && k < n)
  })
  return r
}

// ---------------------------------------------------------------- generation

function applyRunSet(rPr: RNode, set: RunSet, W: string) {
  const val = W + 'val'
  const put = (l: string, node: RNode | undefined) => setOrdered(rPr, node, l, RPR_ORDER)
  // null: the element goes, the property comes from the style again
  const toggle = (l: string, on: boolean | null) => put(l, on === null ? undefined : on ? el(W + l) : el(W + l, { [val]: '0' }))
  if (set.b !== undefined) {
    toggle('b', set.b)
    toggle('bCs', set.b)
  }
  if (set.i !== undefined) {
    toggle('i', set.i)
    toggle('iCs', set.i)
  }
  if (set.strike !== undefined) {
    toggle('strike', set.strike)
    if (set.strike) put('dstrike', undefined)
  }
  if (set.u !== undefined) put('u', set.u === null ? undefined : el(W + 'u', { [val]: set.u && set.u !== 'none' ? set.u : 'none' }))
  const color = set.color === 'auto' ? 'auto' : officeHex(set.color)
  if ('color' in set) put('color', color ? el(W + 'color', { [val]: color }) : undefined)
  if (set.sz !== undefined) {
    const v = set.sz === null ? undefined : String(Math.round(set.sz * 2))
    put('sz', v ? el(W + 'sz', { [val]: v }) : undefined)
    put('szCs', v ? el(W + 'szCs', { [val]: v }) : undefined)
  }
  if (set.font !== undefined) {
    const f = set.font
    put('rFonts', f === null ? undefined : el(W + 'rFonts', { [W + 'ascii']: f, [W + 'hAnsi']: f, [W + 'eastAsia']: f, [W + 'cs']: f }))
  }
  if ('hl' in set) {
    const name = set.hl ? HL_NAME[set.hl.toLowerCase()] : undefined
    const fill = officeHex(set.hl)
    if (!set.hl || (!name && !fill)) {
      put('highlight', undefined)
      put('shd', undefined)
    } else if (name) put('highlight', el(W + 'highlight', { [val]: name }))
    else put('shd', el(W + 'shd', { [val]: 'clear', [W + 'color']: 'auto', [W + 'fill']: fill! }))
  }
  if ('va' in set) put('vertAlign', set.va ? el(W + 'vertAlign', { [val]: set.va === 'sup' ? 'superscript' : 'subscript' }) : undefined)
}

/**
 * Paragraph spacing attributes: a number sets one (pt; `line` counted as `rule` says: a multiple when 'auto'),
 * null removes it, undefined leaves it.
 */
function putSpacing(pPr: RNode, W: string, v: { before?: number | null; after?: number | null; line?: number | null }, rule: NonNullable<ParaStyle['lineRule']> = 'auto') {
  if (v.line === undefined && v.before === undefined && v.after === undefined) return
  const sp = clone(kidOf(pPr, 'spacing') ?? el(W + 'spacing'))
  const twips = (x: number | null) => (x === null ? undefined : String(Math.round(x * 20)))
  if (v.before !== undefined) {
    setAttr(sp, W + 'before', twips(v.before))
    setAttr(sp, W + 'beforeAutospacing', undefined)
  }
  if (v.after !== undefined) {
    setAttr(sp, W + 'after', twips(v.after))
    setAttr(sp, W + 'afterAutospacing', undefined)
  }
  if (v.line !== undefined) {
    setAttr(sp, W + 'line', v.line === null ? undefined : String(Math.round(v.line * (rule === 'auto' ? 240 : 20))))
    setAttr(sp, W + 'lineRule', v.line === null ? undefined : rule)
  }
  setOrdered(pPr, sp.a.trim() ? sp : undefined, 'spacing', PPR_ORDER)
}

const jcEl = (W: string, align: NonNullable<ParaStyle['align']>) => el(W + 'jc', { [W + 'val']: align === 'justify' ? 'both' : align })

function textContentXml(text: string, W: string): string {
  let out = ''
  // (the non-breaking and the optional hyphen are elements of their own in a run, as Word writes them: the parser reads
  // them as U+2011 and U+00AD, which as characters of a w:t are not the same to Word: a font may lack them)
  for (const piece of text.split(/(\t|\n|\u2011|\u00AD)/)) {
    if (!piece) continue
    if (piece === '\t') out += `<${W}tab/>`
    else if (piece === '\n') out += `<${W}br/>`
    else if (piece === '\u2011') out += `<${W}noBreakHyphen/>`
    else if (piece === '\u00AD') out += `<${W}softHyphen/>`
    else out += `<${W}t xml:space="preserve">${escText(piece)}</${W}t>`
  }
  return out
}

function abstractXml(W: string, id: number, kind: 'bullet' | 'number'): string {
  const bullets = ['•', '◦', '▪']
  const fmts = ['decimal', 'lowerLetter', 'lowerRoman']
  let lv = ''
  for (let l = 0; l < 9; l++) {
    const fmt = kind === 'bullet' ? 'bullet' : fmts[l % 3]
    const text = kind === 'bullet' ? bullets[l % 3] : `%${l + 1}.`
    lv +=
      `<${W}lvl ${W}ilvl="${l}"><${W}start ${W}val="1"/><${W}numFmt ${W}val="${fmt}"/><${W}lvlText ${W}val="${text}"/>` +
      `<${W}lvlJc ${W}val="left"/><${W}pPr><${W}ind ${W}left="${720 * (l + 1)}" ${W}hanging="360"/></${W}pPr></${W}lvl>`
  }
  return `<${W}abstractNum ${W}abstractNumId="${id}"><${W}multiLevelType ${W}val="hybridMultilevel"/>${lv}</${W}abstractNum>`
}

const STYLES_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles'
const STYLES_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml'

/** Word's built-in look for the canonical styles (used when a document lacks them) */
function canonDef(kind: Exclude<CanonStyle, 'normal'>, W: string): { id: string; name: string; ppr: string; rpr: string } {
  const sz = (v: number) => `<${W}sz ${W}val="${v}"/><${W}szCs ${W}val="${v}"/>`
  const color = (c: string) => `<${W}color ${W}val="${c}"/>`
  if (kind === 'title')
    return { id: 'Title', name: 'Title', ppr: `<${W}spacing ${W}after="80" ${W}line="240" ${W}lineRule="auto"/><${W}contextualSpacing/>`, rpr: `<${W}spacing ${W}val="-10"/><${W}kern ${W}val="28"/>${sz(56)}` }
  if (kind === 'subtitle') return { id: 'Subtitle', name: 'Subtitle', ppr: `<${W}spacing ${W}after="160"/>`, rpr: `${color('5A5A5A')}<${W}spacing ${W}val="15"/>${sz(28)}` }
  const n = Number(kind.slice(1))
  const look: Record<number, [number, number, string, boolean]> = {
    1: [240, 32, '2F5496', false],
    2: [40, 26, '2F5496', false],
    3: [40, 24, '1F3763', false],
    4: [40, 22, '2F5496', true],
    5: [40, 22, '2F5496', false],
    6: [40, 22, '1F3763', true],
  }
  const [before, size, c, italic] = look[n]
  return {
    id: `Heading${n}`,
    name: `heading ${n}`,
    ppr: `<${W}keepNext/><${W}keepLines/><${W}spacing ${W}before="${before}" ${W}after="0"/><${W}outlineLvl ${W}val="${n - 1}"/>`,
    rpr: `${italic ? `<${W}i/><${W}iCs/>` : ''}${color(c)}${sz(size)}`,
  }
}

/** Id of a built-in paragraph style (Title, Heading 1…), added to styles.xml when the document lacks it. */
export async function ensureStyle(doc: DocxDocument, kind: CanonStyle): Promise<{ id: string; styles: StyleInfo[] }> {
  // the kind may come from a collaborator: one of the built-in styles, not any key of the table below
  if (!CANON_KINDS.includes(kind)) throw new Error('Unknown style')
  const have = doc.styles.canonical()[kind]
  if (have || kind === 'normal') return { id: have ?? '', styles: doc.styles.quickStyles() }
  const rel = relOfType(doc.rels, 'styles')
  const path = rel?.target ?? 'word/styles.xml'
  const xml = doc.pkg.has(path)
    ? await doc.pkg.text(path)
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>'
  const nodes = parseRaw(xml)
  const root = rootEl(nodes)!
  const W = prefixOf(root.q)
  const def = canonDef(kind, W)
  let id = def.id
  for (let i = 2; doc.styles.has(id); i++) id = def.id + i
  const base = doc.styles.defaultPara
  const link = base ? `<${W}basedOn ${W}val="${base}"/><${W}next ${W}val="${base}"/>` : ''
  const styleXml =
    `<${W}style ${W}type="paragraph" ${W}styleId="${id}"><${W}name ${W}val="${def.name}"/>${link}<${W}uiPriority ${W}val="9"/><${W}qFormat/>` +
    `<${W}pPr>${def.ppr}</${W}pPr><${W}rPr>${def.rpr}</${W}rPr></${W}style>`
  root.c.push(parseRaw(styleXml)[0])
  root.self = false
  doc.pkg.setPart(path, serialize(nodes))
  if (!rel) {
    await doc.pkg.addRel(doc.mainPath, STYLES_REL, path)
    await doc.pkg.setContentType(path, STYLES_CT)
    doc.rels = await doc.pkg.rels(doc.mainPath)
  }
  doc.styles.add(parseStyle(styleXml, W))
  doc.markEdited()
  return { id, styles: doc.styles.quickStyles() }
}

// ---------------------------------------------------------------- style look ("update style to match")

const STYLE_ORDER = [
  'name', 'aliases', 'basedOn', 'next', 'link', 'autoRedefine', 'hidden', 'uiPriority', 'semiHidden', 'unhideWhenUsed', 'qFormat', 'locked',
  'personal', 'personalCompose', 'personalReply', 'rsid', 'pPr', 'rPr', 'tblPr', 'trPr', 'tcPr', 'tblStylePr',
]
/** run properties of a look → the rPr elements holding them */
const RUN_ELS = { b: ['b', 'bCs'], i: ['i', 'iCs'], u: ['u'], strike: ['strike'], color: ['color'], sz: ['sz', 'szCs'], font: ['rFonts'] } as const
const LOOK_KEYS = ['b', 'i', 'u', 'strike', 'color', 'sz', 'font', 'align', 'line', 'before', 'after'] as const
type LookKey = (typeof LOOK_KEYS)[number]

/** a resolved style as a look: every property has a value (the font as the CSS stack it renders with) */
function resolvedLook({ rs, ps }: { rs: RunStyle; ps: ParaStyle }): StyleLook {
  return {
    b: !!rs.b, i: !!rs.i, u: rs.u ?? 'none', strike: !!rs.strike, color: rs.color ?? 'auto', sz: rs.sz ?? 10, font: rs.font ?? null,
    align: ps.align ?? 'left', line: ps.line ?? 1, lineRule: ps.lineRule === 'exact' || ps.lineRule === 'atLeast' ? ps.lineRule : undefined,
    before: ps.before ?? 0, after: ps.after ?? 0,
  }
}

/** what a style element says itself about the properties of a look; one it leaves to the style it is based on is absent */
function ownLook(s: XEl, theme: Theme): StyleLook {
  const out: StyleLook = {}
  const rPr = kid(s, 'rPr')
  const rs = readRPr(rPr, theme)
  if (kid(rPr, 'b')) out.b = !!rs.b
  if (kid(rPr, 'i')) out.i = !!rs.i
  if (kid(rPr, 'u')) out.u = rs.u ?? 'none'
  if (kid(rPr, 'strike')) out.strike = !!rs.strike
  if (kid(rPr, 'color')) out.color = rs.color ?? 'auto'
  if (rs.sz !== undefined) out.sz = rs.sz
  const rf = kid(rPr, 'rFonts')
  const font = rf && fontName(rf, theme)
  if (font) out.font = font
  const pPr = kid(s, 'pPr')
  const ps = readPPr(pPr).ps
  if (kid(pPr, 'jc')) out.align = ps.align
  if (ps.before !== undefined) out.before = ps.before
  if (ps.after !== undefined) out.after = ps.after
  if (ps.line !== undefined) {
    out.line = ps.line
    if (ps.lineRule === 'exact' || ps.lineRule === 'atLeast') out.lineRule = ps.lineRule
  }
  return out
}

/** a property of a look in the form two looks are compared in; `css`: its font already is a CSS stack */
function lookValue(k: LookKey, o: StyleLook, css = false): unknown {
  const v = o[k]
  if (v === undefined || v === null) return v
  if (k === 'font') return css ? v : cssFont(v as string)
  if (k === 'line') return `${o.lineRule ?? 'auto'} ${Math.round((v as number) * 100) / 100}`
  return typeof v === 'number' ? Math.round(v * 100) / 100 : v
}

const CANON_KINDS: readonly CanonStyle[] = ['normal', 'title', 'subtitle', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6']
const PAGE_KEYS = ['w', 'h', 'mt', 'mr', 'mb', 'ml', 'cols', 'colGap'] as const

/** `look` with only the values a look can hold (it may come from a collaborator) */
function checkedLook(look: StyleLook): StyleLook {
  const out: Record<string, unknown> = {}
  const ok: Record<LookKey, (v: unknown) => boolean> = {
    b: (v) => typeof v === 'boolean',
    i: (v) => typeof v === 'boolean',
    strike: (v) => typeof v === 'boolean',
    u: (v) => typeof v === 'string' && /^[A-Za-z]{1,24}$/.test(v),
    color: (v) => typeof v === 'string' && /^(#[0-9a-fA-F]{6}|auto)$/.test(v),
    sz: (v) => typeof v === 'number' && v >= 1 && v <= 1638,
    font: (v) => typeof v === 'string' && v.length > 0 && v.length <= 100,
    align: (v) => v === 'left' || v === 'center' || v === 'right' || v === 'justify' || v === 'distribute',
    line: (v) => typeof v === 'number' && v > 0 && v <= 1584,
    before: (v) => typeof v === 'number' && v >= 0 && v <= 1584,
    after: (v) => typeof v === 'number' && v >= 0 && v <= 1584,
  }
  for (const k of LOOK_KEYS) if (look?.[k] === null || (look?.[k] !== undefined && ok[k](look[k]))) out[k] = look[k]
  if (out.line && (look?.lineRule === 'exact' || look?.lineRule === 'atLeast')) out.lineRule = look.lineRule
  return out as StyleLook
}

const WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const parseStyle = (xml: string, W: string) => parseXml(W ? xml.replace(`<${W}style`, `<${W}style xmlns:${W.slice(0, -1)}="${WML}"`) : xml)

/**
 * Gives paragraph style `id` a look, in the document's own styles part: every paragraph of that style, and of the
 * styles based on it, follows. The style only defines what differs from the style it is based on.
 */
export async function setStyleLook(doc: DocxDocument, id: string, asked: StyleLook): Promise<StyleSetResult> {
  const look = checkedLook(asked)
  const styles = doc.styles
  const rel = relOfType(doc.rels, 'styles')
  const x = styles.own(id)
  const nodes = rel && x && doc.pkg.has(rel.target) ? parseRaw(await doc.pkg.text(rel.target)) : []
  const root = rootEl(nodes)
  const node = kidsOf(root, 'style').find((n) => getAttr(n, 'styleId', true) === id)
  if (!rel || !x || !root || !node) return { styles: styles.quickStyles(), changed: [], undo: {}, missing: true }
  const W = prefixOf(root.q)
  // the definition the file came with: a property going back to the value it had there gets its elements back as
  // they were (theme fonts and colours stay tied to the theme)
  let orig = doc.styleOrig.get(id)
  if (!orig) doc.styleOrig.set(id, (orig = { x, raw: clone(node) }))
  const first = ownLook(orig.x, doc.theme)
  const mine = ownLook(x, doc.theme)
  const from = resolvedLook(styles.inherited(id))
  const rPr = clone(kidOf(node, 'rPr') ?? el(W + 'rPr'))
  const pPr = clone(kidOf(node, 'pPr') ?? el(W + 'pPr'))
  const undo: StyleLook = {}
  const set: RunSet = {}
  const back: (keyof typeof RUN_ELS)[] = []
  for (const k of LOOK_KEYS) {
    if (look[k] === undefined) continue
    const want = lookValue(k, look)
    // what the style it is based on gives anyway is not repeated in it
    const keep = want !== null && want !== lookValue(k, from, true)
    const had = lookValue(k, mine)
    if (keep ? had === want : had === undefined) continue
    ;(undo as Record<string, unknown>)[k] = mine[k] ?? null
    if (k === 'line' && mine.lineRule) undo.lineRule = mine.lineRule
    if (k === 'align') setOrdered(pPr, keep ? jcEl(W, look.align!) : undefined, 'jc', PPR_ORDER)
    else if (k === 'line' || k === 'before' || k === 'after') putSpacing(pPr, W, { [k]: keep ? look[k] : null }, look.lineRule ?? 'auto')
    else {
      ;(set as Record<string, unknown>)[k] = keep ? look[k] : null
      if (keep && lookValue(k, first) === want) back.push(k)
    }
  }
  if (!Object.keys(undo).length) return { styles: styles.quickStyles(), changed: [], undo }
  applyRunSet(rPr, set, W)
  const origRPr = kidOf(orig.raw, 'rPr')
  for (const k of back) for (const l of RUN_ELS[k]) setOrdered(rPr, kidOf(origRPr, l) && clone(kidOf(origRPr, l)!), l, RPR_ORDER)
  setOrdered(node, kidsOf(pPr).length ? pPr : undefined, 'pPr', STYLE_ORDER)
  setOrdered(node, kidsOf(rPr).length ? rPr : undefined, 'rPr', STYLE_ORDER)
  doc.pkg.setPart(rel.target, serialize(nodes))
  styles.add(parseStyle(serialize(node), W))
  doc.markEdited()
  return { styles: styles.quickStyles(), changed: styles.family(id), undo, headers: await doc.headers() }
}

/** Finds (or creates in numbering.xml) a list definition of the given kind. */
async function ensureList(doc: DocxDocument, kind: 'bullet' | 'number'): Promise<string> {
  const found = doc.numbering.findList(kind, (style) => doc.styles.para(style).ps.outline !== undefined)
  if (found) return found
  const rel = relOfType(doc.rels, 'numbering')
  const path = rel?.target ?? 'word/numbering.xml'
  const xml = doc.pkg.has(path)
    ? await doc.pkg.text(path)
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:numbering>'
  const nodes = parseRaw(xml)
  const root = rootEl(nodes)!
  const W = prefixOf(root.q)
  // The ids of the list made for a kind are the kind's, after the file's own: two copies that each made one, in
  // another order (two people starting a bulleted and a numbered list), have the same numbering, the same ids.
  const base = rel && doc.pkg.zip.has(path) ? new Numbering(parseXml(await doc.pkg.zip.text(path)), doc.theme).ids() : { abstract: 0, num: 1 }
  const k = kind === 'bullet' ? 0 : 1
  const abstract = base.abstract + k
  const num = base.num + k
  const absNode = parseRaw(abstractXml(W, abstract, kind))[0] as RNode
  const numNode = parseRaw(`<${W}num ${W}numId="${num}"><${W}abstractNumId ${W}val="${abstract}"/></${W}num>`)[0] as RNode
  const idxOf = (l: string, last: boolean) => {
    let at = -1
    root.c.forEach((c, i) => {
      if (isNode(c) && local(c.q) === l && (last || at < 0)) at = i
    })
    return at
  }
  /** before the first of the lists made here with a greater id (the file's have smaller ones): in the order of their ids */
  const before = (l: string, attr: string, id: number) => root.c.findIndex((c) => isNode(c) && local(c.q) === l && Number(getAttr(c, W + attr)) > id)
  const lastAbs = idxOf('abstractNum', true)
  const firstNum = idxOf('num', false)
  const absAt = before('abstractNum', 'abstractNumId', abstract)
  root.c.splice(absAt >= 0 ? absAt : lastAbs >= 0 ? lastAbs + 1 : firstNum >= 0 ? firstNum : root.c.length, 0, absNode)
  const lastNum = idxOf('num', true)
  const cleanup = idxOf('numIdMacAtCleanup', false)
  const numAt = before('num', 'numId', num)
  root.c.splice(numAt >= 0 ? numAt : lastNum >= 0 ? lastNum + 1 : cleanup >= 0 ? cleanup : root.c.length, 0, numNode)
  root.self = false
  const out = serialize(nodes)
  doc.pkg.setPart(path, out)
  if (!rel) {
    await doc.pkg.addRel(doc.mainPath, NUMBERING_REL, path)
    await doc.pkg.setContentType(path, NUMBERING_CT)
    doc.rels = await doc.pkg.rels(doc.mainPath)
  }
  doc.numbering = new Numbering(parseXml(out), doc.theme)
  return String(num)
}

const LEVEL_BULLETS = ['•', '◦', '▪']
const LEVEL_FORMATS = ['decimal', 'lowerLetter', 'lowerRoman']

/**
 * A list of the file may define fewer levels than the nine a paragraph can be moved to (a single one, as generators
 * write it): a paragraph moved to a level the list does not have would lose its marker. The levels missing are added
 * to the list, in the manner of its first one: bullets or numbers, each half an inch further in.
 */
async function ensureLevel(doc: DocxDocument, numId: string, ilvl: number) {
  if (doc.numbering.level(numId, ilvl)) return
  const abstractId = doc.numbering.abstractOf(numId)
  const path = relOfType(doc.rels, 'numbering')?.target
  if (abstractId === undefined || !path || !doc.pkg.has(path)) return
  const nodes = parseRaw(await doc.pkg.text(path))
  const root = rootEl(nodes)
  const W = root ? prefixOf(root.q) : ''
  const abs = kidsOf(root, 'abstractNum').find((a) => getAttr(a, W + 'abstractNumId') === abstractId)
  if (!abs) return
  const levelOf = (n: RChild) => (isNode(n) && local(n.q) === 'lvl' ? Number(getAttr(n, W + 'ilvl') ?? 0) : -1)
  const first = abs.c.find((c) => levelOf(c) === 0) as RNode | undefined
  const bullet = kidOf(first, 'numFmt') ? getAttr(kidOf(first, 'numFmt')!, W + 'val') === 'bullet' : false
  const ind = kidOf(kidOf(first, 'pPr'), 'ind')
  const twips = (name: string, or: number) => {
    const v = Number(ind && (getAttr(ind, W + name) ?? (name === 'left' ? getAttr(ind, W + 'start') : undefined)))
    return Number.isFinite(v) && v >= 0 ? v : or
  }
  const left = twips('left', 720)
  const hanging = twips('hanging', 360)
  for (let l = 0; l < 9; l++) {
    if (abs.c.some((c) => levelOf(c) === l)) continue
    const node = parseRaw(
      `<${W}lvl ${W}ilvl="${l}"><${W}start ${W}val="1"/><${W}numFmt ${W}val="${bullet ? 'bullet' : LEVEL_FORMATS[l % 3]}"/>` +
        `<${W}lvlText ${W}val="${bullet ? LEVEL_BULLETS[l % 3] : `%${l + 1}.`}"/><${W}lvlJc ${W}val="left"/>` +
        `<${W}pPr><${W}ind ${W}left="${left + 720 * l}" ${W}hanging="${hanging}"/></${W}pPr></${W}lvl>`,
    )[0] as RNode
    // the levels stay in their order, after what else the list holds
    const deeper = abs.c.findIndex((c) => levelOf(c) > l)
    const last = abs.c.reduce((at, c, i) => (levelOf(c) >= 0 ? i : at), -1)
    abs.c.splice(deeper >= 0 ? deeper : last >= 0 ? last + 1 : abs.c.length, 0, node)
  }
  abs.self = false
  const type = kidOf(abs, 'multiLevelType')
  if (type && getAttr(type, W + 'val') === 'singleLevel') setAttr(type, W + 'val', 'hybridMultilevel')
  const out = serialize(nodes)
  doc.pkg.setPart(path, out)
  doc.numbering = new Numbering(parseXml(out), doc.theme)
}

async function applyParaDirty(doc: DocxDocument, pPr: RNode, pd: ParaDirty, W: string) {
  const val = W + 'val'
  const put = (l: string, node: RNode | undefined) => setOrdered(pPr, node, l, PPR_ORDER)
  if (pd.style !== undefined) put('pStyle', pd.style && pd.style !== doc.styles.defaultPara ? el(W + 'pStyle', { [val]: pd.style }) : undefined)
  if (pd.align !== undefined) put('jc', pd.align ? jcEl(W, pd.align) : undefined)
  putSpacing(pPr, W, pd)
  if (pd.pageBreak !== undefined) put('pageBreakBefore', pd.pageBreak ? el(W + 'pageBreakBefore') : undefined)
  if (pd.indL !== undefined) {
    const ind = clone(kidOf(pPr, 'ind') ?? el(W + 'ind'))
    setAttr(ind, W + 'start', undefined)
    setAttr(ind, W + 'left', String(Math.max(0, Math.round(pd.indL * 20))))
    put('ind', ind)
  }
  const styleNum = doc.styles.para(readStyle(pPr)).numPr
  const numPr = (numId: string, ilvl: number) =>
    el(W + 'numPr', {}, [el(W + 'ilvl', { [val]: String(ilvl) }), el(W + 'numId', { [val]: numId })])
  if (pd.list === 'none') put('numPr', styleNum ? numPr('0', 0) : undefined)
  else if (pd.list) put('numPr', numPr(await ensureList(doc, pd.list), pd.ilvl ?? 0))
  else if (pd.ilvl !== undefined) {
    const cur = kidOf(pPr, 'numPr')
    const numId = (cur && attrOf(kidOf(cur, 'numId'), val)) ?? styleNum?.numId
    if (numId && numId !== '0') {
      if (pd.ilvl > 0) await ensureLevel(doc, numId, pd.ilvl)
      put('numPr', numPr(numId, pd.ilvl))
    }
  }
}

function attrOf(n: RNode | undefined, q: string): string | undefined {
  if (!n) return undefined
  const m = new RegExp(`(?:^|\\s)${q.replace(':', '\\:')}="([^"]*)"`).exec(n.a)
  return m?.[1]
}

function readStyle(pPr: RNode): string | undefined {
  const ps = kidOf(pPr, 'pStyle')
  return ps ? /="([^"]*)"/.exec(ps.a)?.[1] : undefined
}

/** deleted text: w:delText instead of w:t */
function delTextXml(text: string, W: string): string {
  return textContentXml(text, W)
    .replace(new RegExp(`<${W}t([ >])`, 'g'), `<${W}delText$1`)
    .replace(new RegExp(`</${W}t>`, 'g'), `</${W}delText>`)
}

/**
 * A run wrapped in its tracked change. The change keeps the w:id the file gave it (a review tool, a macro or a diff tells
 * changes apart by it); a fresh one is made when it cannot: the id was used already (a change split by editing is two
 * elements, and one id must not stand for both), came from another paragraph (a copy), or is not a number. A fresh id
 * is a placeholder (`tc:`): the save numbers the changes by where they stand in the document (`numberChanges`), not
 * by how many times their paragraphs were written, which is not the same on two copies of the document.
 */
function trackXml(W: string, tc: TrackMark, run: string, ids: TrackIds): string {
  const tag = tc.k === 'ins' ? (tc.mv ? 'moveTo' : 'ins') : tc.mv ? 'moveFrom' : 'del'
  const own = ownTrackId(tc, ids) !== undefined && !ids.used.has(tc.id!) ? tc.id : undefined
  const id = own ?? `${TRACK_SLOT}${ids.used.size}`
  ids.used.add(id)
  const attrs = ` ${W}id="${id}"` + (tc.author ? ` ${W}author="${escText(tc.author).replace(/"/g, '&quot;')}"` : '') + (tc.date ? ` ${W}date="${escText(tc.date)}"` : '')
  const out = `<${W}${tag}${attrs}>${run}</${W}${tag}>`
  // text deleted after someone inserted it: the deletion inside the insertion, as Word writes it
  return tc.k === 'del' && tc.ins ? trackXml(W, tc.ins, out, ids) : out
}

/** the w:id of the file a change keeps, when it may (see `trackXml`) */
const ownTrackId = (tc: TrackMark, ids: TrackIds) => (ids.keep && tc.id !== undefined && /^\d{1,9}$/.test(tc.id) ? tc.id : undefined)

/** what a change is, for runs to join under it: its kind, author, time, the insertion it deletes, the file's id */
const trackKey = (tc: TrackMark, ids: TrackIds): string =>
  JSON.stringify([tc.k, tc.author, tc.date, !!tc.mv, ownTrackId(tc, ids), tc.ins ? [tc.ins.k, tc.ins.author, tc.ins.date, !!tc.ins.mv, ownTrackId(tc.ins, ids)] : null])

/**
 * The tracked changes written with a placeholder id numbered in the order they stand in `xml`, from `base` (above the
 * file's own ids): the same document is numbered the same, however its paragraphs came to be written.
 */
export function numberChanges(xml: string, base: number): string {
  let n = base
  return xml.replace(new RegExp(`(\\s(?:\\w+:)?id=")${TRACK_SLOT}\\d+"`, 'g'), (_, head: string) => `${head}${n++}"`)
}

/** the tracked-change ids written in one paragraph; `keep`: the paragraph is the file's own (a copy gets fresh ids) */
interface TrackIds {
  keep: boolean
  used: Set<string>
}

/** a point of a source paragraph between its runs: a bookmark, a permission range or a move range boundary */
interface PointMark {
  /** the number of runs (as the converter counts them) before it: it stands before run `at` */
  at: number
  xml: string
  start: boolean
}

/**
 * The points between the runs of the source paragraphs of `spec` (bookmarks, permission ranges, move ranges: comment
 * ranges come from the runs' own marks), to write back where they stood. A point stays between the source runs it was
 * between: `before(src)` gives those that stood before the run `src` is a part of, once, as the runs are written; text
 * edited around a bookmark moves with it, and `Pre <bookmarkStart/>marked<bookmarkEnd/> post` does not become a
 * bookmark of the whole paragraph (a REF field to it would then show all of it).
 */
function pointMarks(doc: DocxDocument, spec: ParaSpec) {
  const queues: { pid: number; list: PointMark[]; i: number; runs: number }[] = []
  for (const pid of spec.orig ?? (spec.pid === spec.from ? [spec.from] : [])) {
    const op = origPara(doc, pid)
    if (!op) continue
    const list: PointMark[] = []
    let runs = 0
    // also those inside a link, a content control or a tracked insertion
    walkOoxml(op, (c) => {
      const l = local(c.q)
      if (l === 'commentRangeStart' || l === 'commentRangeEnd') return true
      if (RUN_LIKE.has(l)) runs++
      else if (START_MARKS.has(l)) list.push({ at: runs, xml: serialize(c), start: true })
      else if (END_MARKS.has(l)) list.push({ at: runs, xml: serialize(c), start: false })
      return RUN_STOP.has(l)
    }, DOCX_UNDERSTOOD)
    if (list.length) queues.push({ pid, list, i: 0, runs })
  }
  return {
    /** the points before the run `src`: those of its paragraph up to it, and everything of the paragraphs that come before it */
    before(src: SrcRef | undefined): string {
      const at = src ? queues.findIndex((q) => q.pid === src[0]) : -1
      if (!src || at < 0) return ''
      let out = ''
      for (let k = 0; k <= at; k++) {
        const q = queues[k]
        while (q.i < q.list.length && (k < at || q.list[q.i].at <= src[1])) out += q.list[q.i++].xml
      }
      return out
    },
    rest(): { starts: string; ends: string } {
      let starts = ''
      let ends = ''
      for (const q of queues)
        for (; q.i < q.list.length; q.i++) {
          const m = q.list[q.i]
          if (m.start && m.at < q.runs) starts += m.xml
          else ends += m.xml
        }
      return { starts, ends }
    },
  }
}

/**
 * The w:hyperlink of the file that the run `src` lies in, when it still points where the model's link `lk` does (a link
 * the user retargeted is a new one: its other attributes belonged to the old target).
 */
const linkCache = new WeakMap<RNode, Map<RNode, RNode>>()
function linkOf(doc: DocxDocument, src: SrcRef | undefined, lk: string): RNode | undefined {
  const p = src && origPara(doc, src[0])
  if (!src || !p) return undefined
  let runs = runCache.get(p)
  if (!runs) runCache.set(p, (runs = collectRunsRaw(p)))
  const run = runs[src[1]]
  if (!run) return undefined
  let m = linkCache.get(p)
  if (!m) {
    m = new Map()
    const parent = new Map<RNode, RNode>()
    walkOoxml(p, (c, par) => {
      parent.set(c, par)
      const l = local(c.q)
      if (RUN_LIKE.has(l))
        for (let n: RNode | undefined = par; n && n !== p; n = parent.get(n))
          if (local(n.q) === 'hyperlink') {
            m!.set(c, n)
            break
          }
      return RUN_STOP.has(l)
    }, DOCX_UNDERSTOOD)
    linkCache.set(p, m)
  }
  const hl = m.get(run)
  if (!hl) return undefined
  const rid = attrOf(hl, 'r:id')
  const anchor = attrOf(hl, prefixOf(hl.q) + 'anchor')
  return (rid ? 'r:' + rid : anchor ? 'a:' + anchor : undefined) === lk ? hl : undefined
}

export async function genParagraph(doc: DocxDocument, spec: ParaSpec): Promise<{ xml: string; map: GenRun[] }> {
  const tpl = origPara(doc, spec.from)
  const pq = tpl?.q ?? 'w:p'
  const W = prefixOf(pq) || 'w:'
  const pPr = clone(kidOf(tpl, 'pPr') ?? el(W + 'pPr'))
  if (spec.pd) await applyParaDirty(doc, pPr, spec.pd, W)
  const keepSect = spec.keepSect ?? spec.pid === spec.from
  if (!keepSect) removeKids(pPr, 'sectPr')
  const markRPr = kidOf(pPr, 'rPr')
  // a copy of a paragraph (or the second half of a split one) is not the file's: its tracked changes get ids of their own
  const ids: TrackIds = { keep: spec.pid === spec.from, used: new Set() }
  const points = pointMarks(doc, spec)

  const map: GenRun[] = []
  let body = ''
  /**
   * The text run written last, while nothing has been written after it. A text run that would be written with the
   * same properties joins it when nothing comes between them: no mark, link, wrapper or page break. Then the XML is
   * that of the text and its look, not of how the model happens to cut it. Two runs that write alike can differ in
   * what is not written: the look shown, which source run they came from. So a run typed here and the same text
   * received from a peer were written as two runs on one copy and one on another.
   */
  let lastText: { start: number; end: number; text: string; key: string; head: string; tail: string; content: (text: string) => string } | undefined
  /** the new pictures written so far: each one's id until the save numbers it (see `DRAWING_SLOT`) */
  let pictures = 0
  let openLink: string | undefined
  // the w:hyperlink of the file the open link was written from (its attributes were carried along)
  let openLinkNode: RNode | undefined
  const closeLink = () => {
    if (openLink !== undefined) body += `</${W}hyperlink>`
    openLink = undefined
    openLinkNode = undefined
  }
  // content controls, smart tags… around the runs, as the source had them
  const openWraps: RNode[] = []
  const syncWrap = (chain: RNode[]) => {
    let k = 0
    while (k < openWraps.length && k < chain.length && openWraps[k] === chain[k]) k++
    if (k === openWraps.length && k === chain.length) return
    closeLink()
    while (openWraps.length > k) body += wrapClose(openWraps.pop()!)
    for (const n of chain.slice(k)) {
      body += wrapOpen(n)
      openWraps.push(n)
    }
  }
  const runXml = (rPr: RNode | undefined, content: string) => `<${W}r>${rPr && rPr.c.length ? serialize(rPr) : ''}${content}</${W}r>`
  const baseRPr = (src: SrcRef | undefined) => {
    const sr = origRun(doc, src)
    const own = kidOf(sr, 'rPr')
    // A run of the file with no properties of its own has none: the paragraph mark's (w:pPr/w:rPr) is how the mark itself
    // looks (and the default of text typed into an empty paragraph), not a property of the runs, which Word never takes from
    // it ("Marks" in a paragraph whose mark is bold stays plain). Only text with no source run (just typed, a field made
    // here) starts from the mark's.
    const r = own ?? (src ? undefined : markRPr)
    if (!r) return undefined
    const c = clone(r)
    c.q = W + 'rPr'
    // a format change of the run's own properties is the file's (someone else's, to review); the paragraph mark's is not the run's
    removeKids(c, (l) => (!own && l === 'rPrChange') || l === 'ins' || l === 'del' || l === 'moveFrom' || l === 'moveTo')
    return c
  }

  // comment ranges: each thread's part of its range starts before the first run it covers here and ends after the last
  const firstAt = new Map<string, SpecRun>()
  const lastAt = new Map<string, SpecRun>()
  for (const part of spec.parts)
    for (const run of part as SpecRun[]) {
      if (!run.cm || !('obj' in run || run.text)) continue
      for (const id of run.cm) {
        if (!firstAt.has(id)) firstAt.set(id, run)
        lastAt.set(id, run)
      }
    }
  const openMarks = (run: SpecRun) => {
    // (the points of the file that stood before the run this one is written from: bookmarks, permission ranges)
    body += points.before('src' in run ? run.src : undefined)
    for (const id of run.cm ?? []) if (firstAt.get(id) === run) body += markStart(W, id)
  }
  const closeMarks = (run: SpecRun) => {
    for (const id of run.cm ?? []) {
      if (lastAt.get(id) !== run) continue
      closeLink()
      body += markEnd(W, id)
      map.push({})
    }
  }

  spec.parts.forEach((part, pi) => {
    if (pi > 0) {
      closeLink()
      syncWrap([])
      body += `<${W}r><${W}br ${W}type="page"/></${W}r>`
      map.push({})
    }
    for (const run of part as SpecRun[]) {
      if ('obj' in run) {
        closeLink()
        syncWrap('src' in run ? wrapsOf(doc, run.src) : [])
        openMarks(run)
        if (run.obj === 'field') {
          let rPr = baseRPr(undefined)
          if (run.set) applyRunSet((rPr ??= el(W + 'rPr')), run.set, W)
          const from = origRun(doc, run.src)
          const mark = sourceMark(from)
          if (mark) (rPr ??= el(W + 'rPr')).c.push(clone(mark))
          // (the instruction of the file, when it is one of a page number: checked here too, a spec may come from a peer)
          const instr = typeof run.instr === 'string' && PAGE_FIELD.test(run.instr) ? run.instr : run.kind
          body += `<${W}fldSimple ${W}instr=" ${escAttr(instr)} ">${runXml(rPr, `<${W}t>1</${W}t>`)}</${W}fldSimple>`
          map.push({ ...(from ? { src: run.src } : {}), d: run.set })
        } else if (run.obj === 'sym') {
          // (from the clipboard or a peer: checked)
          const y = run.sym
          if (y && typeof y.char === 'string' && /^[0-9A-Fa-f]{1,4}$/.test(y.char) && (y.font === undefined || typeof y.font === 'string')) {
            const xml = runXml(baseRPr(undefined), `<${W}sym${y.font ? ` ${W}font="${escAttr(y.font)}"` : ''} ${W}char="${y.char.toUpperCase()}"/>`)
            body += run.tc ? trackXml(W, run.tc, xml, ids) : xml
            map.push({ cm: run.cm })
          }
        } else if (run.obj === 'image') {
          body += imageRunXml(W, run.rid, run.w, run.h, `${DRAWING_SLOT}${spec.pid}.${pictures++}`, run.name, run.alt)
          map.push({ cm: run.cm })
        } else if (run.obj === 'math') {
          // (from the clipboard or a peer: checked)
          const m = run.math
          if (m && typeof m.tex === 'string' && (m.delim === '$' || m.delim === '$$')) {
            const xml = mathOmml({ tex: m.tex, delim: m.delim }, W, true)
            body += run.tc ? trackXml(W, run.tc, xml, ids) : xml
            map.push({ cm: run.cm })
          }
        } else {
          const src = origRun(doc, run.src)
          if (src) {
            if (run.size || run.alt !== undefined || run.rid) {
              const r = clone(src)
              const cx = run.size && String(Math.round(run.size[0] * 12700))
              const cy = run.size && String(Math.round(run.size[1] * 12700))
              walkOoxml(r, (n) => {
                const l = local(n.q)
                if (cx && cy && (l === 'extent' || (l === 'ext' && /\scx=/.test(n.a)))) {
                  setAttr(n, 'cx', cx)
                  setAttr(n, 'cy', cy)
                }
                if (run.alt !== undefined && (l === 'docPr' || (l === 'cNvPr' && /\sid=/.test(n.a)))) setAttr(n, 'descr', run.alt || undefined)
                if (run.rid && l === 'blip') {
                  const m = /([\w.-]+):embed="/.exec(n.a)
                  setAttr(n, m ? `${m[1]}:embed` : 'r:embed', run.rid)
                }
              })
              body += run.tc ? trackXml(W, run.tc, serialize(r), ids) : serialize(r)
            } else body += run.tc ? trackXml(W, run.tc, serialize(src), ids) : serialize(src)
            map.push({ src: run.src, cm: run.cm })
          }
        }
        closeMarks(run)
        continue
      }
      if (run.text) syncWrap(wrapsOf(doc, run.src))
      // the link's source element, when the run comes from one that is still the link it was (not retargeted)
      const hl = run.lk ? linkOf(doc, run.src, run.lk) : undefined
      // (a run with no source element, typed at the end of a link's text, goes on in the link that is open)
      if (run.lk !== openLink || (hl && openLinkNode && hl !== openLinkNode)) {
        closeLink()
        if (run.lk) {
          // the attributes of the file's own w:hyperlink come along (w:tooltip, w:history, w:tgtFrame, w:docLocation…)
          if (hl) body += `<${hl.q}${hl.a}>`
          else {
            const attr = run.lk.startsWith('r:') ? `r:id="${escAttr(run.lk.slice(2))}"` : `${W}anchor="${escAttr(run.lk.slice(2))}"`
            body += `<${W}hyperlink ${attr}>`
          }
          openLink = run.lk
          openLinkNode = hl
        }
      }
      else if (hl && !openLinkNode) openLinkNode = hl
      let rPr = baseRPr(run.src)
      if (run.set && Object.keys(run.set).length) applyRunSet((rPr ??= el(W + 'rPr')), run.set, W)
      if (!run.text) continue
      openMarks(run)
      const props = rPr && rPr.c.length ? serialize(rPr) : ''
      // (a tracked change too: text of one change, written alike, is one run of one change element). Runs that differ
      // in the comment threads covering them stay two: the one written is converted back with what the first of them
      // holds (`map`), and the second would lose its threads in the editor's model, on the copy that converts it.
      const key = props + '\u0000' + (run.tc ? trackKey(run.tc, ids) : '') + '\u0000' + (run.cm?.length ? JSON.stringify(run.cm) : '')
      if (lastText && lastText.end === body.length && lastText.key === key) {
        // written the same way as the text run just before it, with nothing between them: one run (see `lastText`)
        lastText.text += run.text
        body = body.slice(0, lastText.start) + lastText.head + `<${W}r>${props}${lastText.content(lastText.text)}</${W}r>` + lastText.tail
        lastText.end = body.length
      } else {
        const start = body.length
        const content = (text: string) => (run.tc?.k === 'del' ? delTextXml(text, W) : textContentXml(text, W))
        // (the change element around the run, if any: its id is the one this run's change gets)
        const [head, tail] = run.tc ? trackXml(W, run.tc, '\u0002', ids).split('\u0002') : ['', '']
        body += head + runXml(rPr, content(run.text)) + tail
        map.push({ src: run.src, d: run.set, cm: run.cm })
        lastText = { start, end: body.length, text: run.text, key, head, tail, content }
      }
      closeMarks(run)
    }
  })
  closeLink()
  syncWrap([])

  // the points whose place was not met (the runs around them are gone, or none comes after them): a start goes to the
  // start of the paragraph and an end to its end, so that what a cross-reference or a table of contents elsewhere points
  // to is not lost with the text; those that stood after the last run stay at the end
  const { starts, ends } = points.rest()

  let attrs = tpl?.a ?? ''
  if (spec.pid !== spec.from) attrs = attrs.replace(/\s+w14:(paraId|textId)="[^"]*"/g, '')
  const ppr = pPr.c.length ? serialize(pPr) : ''
  return { xml: `<${pq}${attrs}>${ppr}${starts}${body}${ends}</${pq}>`, map }
}

/**
 * What a paragraph is written as now: generated XML, or none (`read`) when its content is the file's paragraph as
 * read, by whatever edits it came back to it. Such a paragraph's XML is worked out when the document is saved (see
 * `bodyXml`), from the document as it stands then: the file's own XML, or, where a comment range it is part of
 * changed elsewhere, XML generated from it as read. So what a paragraph is written as depends on what the document
 * holds, never on the edits that led there (text typed and deleted, a format set and taken back, by one person or
 * another; a collaborator's undo arrives as an edit, `pristine` tells it apart only by history).
 * `xml` / `map` are what the paragraph converts from: the XML generated from it (the model as the editor has it,
 * what is not written included), the file's own when it was not edited (`file`: its comment marks are read).
 */
async function paraXml(doc: DocxDocument, spec: ParaSpec): Promise<{ xml: string; map: GenRun[]; read: boolean; file: boolean }> {
  const orig = origPara(doc, spec.pid)
  if (orig && spec.pristine) return { xml: serialize(orig), map: srcMap(spec.pid, orig), read: true, file: true }
  const gen = await genParagraph(doc, spec)
  return { ...gen, read: !!orig && gen.xml === (await writtenAsRead(doc, spec.pid)), file: false }
}

/** the runs of a paragraph of the file, each its own source */
const srcMap = (pid: number, orig: RNode): GenRun[] => collectRunsRaw(orig).map((_, k) => ({ src: [pid, k] as SrcRef }))

/** per document: a paragraph of the file, written from its own model as read (that never changes: it is cached) */
const asReadXml = new WeakMap<DocxDocument, Map<number, string>>()

async function writtenAsRead(doc: DocxDocument, pid: number): Promise<string> {
  let byPid = asReadXml.get(doc)
  if (!byPid) asReadXml.set(doc, (byPid = new Map()))
  const known = byPid.get(pid)
  if (known !== undefined) return known
  const orig = origPara(doc, pid)!
  const parts = doc.reconvert(pid, serialize(orig), srcMap(pid, orig), doc.info.get(pid)?.layer, undefined, true).blocks.filter((b): b is Paragraph => b.t === 'p')
  const xml = parts.length ? (await genParagraph(doc, { ...paraSpec(parts), pristine: false })).xml : ''
  byPid.set(pid, xml)
  return xml
}

/** a paragraph's place in a table the editor regenerated: its XML is put there at the save (see `paraXml`) */
const slot = (pid: number) => `\u0001${pid}\u0001`
const SLOT_RE = /\u0001(\d+)\u0001/g

/** a paragraph converted, its XML kept as `paraXml` says */
function keepPara(doc: DocxDocument, pid: number, x: { xml: string; read: boolean }) {
  if (x.read) doc.genXml.delete(pid)
  else doc.genXml.set(pid, x.xml)
}

/** the comment threads generated XML marks (it marks every thread whose text it holds, start and end) */
const markedIn = (xml: string): Set<string> => new Set([...xml.matchAll(/<(?:\w+:)?commentRangeStart\b[^>]*?\s(?:\w+:)?id="cm:([^"]*)"/g)].map((m) => m[1]))

/**
 * The paragraphs of the body as they stand, in order: a table the editor regenerated by the paragraphs in its cells.
 * Those of the file that no edit reached included. (What a save writes them in: the order the editor's model must have.)
 */
export function bodyOrder(doc: DocxDocument): number[] {
  const out: number[] = []
  const touched = new Set<number>()
  for (const key of doc.groups.keys()) touched.add(Number(key.split(':')[0]))
  for (let i = 0; i < doc.items.length; i++) {
    if (doc.itemXml.has(i)) {
      if (doc.itemXml.get(i)) out.push(...(doc.itemTables.get(i) ?? []))
      continue
    }
    const pids = doc.itemParas.get(i) ?? []
    for (let o = 0; o < pids.length; o++) {
      const g = touched.has(i) ? doc.groups.get(`${i}:${o}`) : undefined
      if (!g) {
        if (pids[o] !== undefined) out.push(pids[o])
        continue
      }
      for (const x of g) out.push(...(doc.newTables.get(x) ?? [x]))
    }
  }
  return out
}

/**
 * The paragraphs whose content is the file's as read (see `paraXml`) that are written from that content, generated,
 * rather than as the file's XML: those a comment range needs to mark their part of it.
 *
 * The file's XML of a paragraph holds the file's marks of the ranges it is part of. A thread none of whose paragraphs
 * changed (all there, all as read) keeps them all, as the file had them. One whose paragraphs changed is marked anew:
 * a generated paragraph marks its own part of every range (start and end), and saving keeps a thread's first start
 * and last end (`fixCommentMarks`). Its range is then whole when its first start comes no later than its first text
 * and its last end no earlier than its last text; else the paragraph of that text marks its part, and so on until
 * every range is whole. A thread left with no text loses its marks (and leaves the file). All of it is worked out
 * from the document as it stands: the same document is written the same, whatever edits made it.
 */
async function remarked(doc: DocxDocument, order: number[]): Promise<Set<number>> {
  const out = new Set<number>()
  type Cm = { text: ReadonlySet<string>; start: ReadonlySet<string>; end: ReadonlySet<string> }
  // a generated paragraph marks its own part of every thread it holds text of
  const own = (ids: Set<string>): Cm => ({ text: ids, start: ids, end: ids })
  /** the threads each paragraph holds text of, starts and ends the range of, as written now (none: left out) */
  const cms = new Map<number, Cm>()
  for (const pid of order) {
    const xml = doc.genXml.get(pid)
    if (xml !== undefined) {
      if (xml.includes('commentRangeStart')) cms.set(pid, own(markedIn(xml)))
      continue
    }
    const f = doc.cmFile.get(pid)
    if (f && (f.text || f.start || f.end)) cms.set(pid, { text: new Set(f.text), start: new Set(f.start), end: new Set(f.end) })
  }
  if (!cms.size) return out
  const at = new Map(order.map((pid, i) => [pid, i]))
  const asRead = (pid: number) => !doc.genXml.has(pid) && !out.has(pid)
  for (let changed = true; changed; ) {
    changed = false
    const holders = new Map<string, number[]>()
    for (const pid of order) {
      const c = cms.get(pid)
      if (!c) continue
      for (const id of new Set([...c.text, ...c.start, ...c.end])) {
        let list = holders.get(id)
        if (!list) holders.set(id, (list = []))
        list.push(pid)
      }
    }
    // (worked out from the paragraphs as they are written at the start of this round: the order threads are looked at in does not matter)
    const remark = new Set<number>()
    for (const [id, list] of holders) {
      // untouched: every paragraph of the file it has to do with is there as read, no other one has it
      if (list.every(asRead) && (doc.cmParas.get(id) ?? []).every((pid) => at.has(pid) && asRead(pid))) continue
      const text = list.filter((pid) => cms.get(pid)!.text.has(id))
      if (!text.length) {
        // no text left: its marks go too
        for (const pid of list) remark.add(pid)
        continue
      }
      let firstStart = Infinity
      let lastEnd = -Infinity
      for (const pid of list) {
        if (cms.get(pid)!.start.has(id)) firstStart = Math.min(firstStart, at.get(pid)!)
        if (cms.get(pid)!.end.has(id)) lastEnd = Math.max(lastEnd, at.get(pid)!)
      }
      if (firstStart > at.get(text[0])!) remark.add(text[0])
      if (lastEnd < at.get(text[text.length - 1])!) remark.add(text[text.length - 1])
    }
    for (const pid of remark) {
      if (!asRead(pid)) continue
      out.add(pid)
      const ids = markedIn(await writtenAsRead(doc, pid))
      if (ids.size) cms.set(pid, own(ids))
      else cms.delete(pid)
      changed = true
    }
  }
  return out
}

/**
 * The blocks each paragraph converts to with the styles as they are now (after a style changed), in the order
 * given. The document stays as it is, but for the look of list markers, which follows the paragraphs'.
 * `bare`: as the paragraphs look outside their table (nothing taken from a table style).
 */
export async function convertParas(doc: DocxDocument, specs: ParaSpec[], bare = false): Promise<Block[][]> {
  if (!doc.ready) throw new Error('Document is still loading')
  const out: Block[][] = []
  for (const spec of specs) {
    const { xml, map, file } = await paraXml(doc, spec)
    const { blocks, rec } = doc.reconvert(spec.pid, xml, map, bare ? undefined : doc.info.get(spec.from)?.layer, undefined, file)
    const paras = blocks.filter((b): b is Paragraph => b.t === 'p')
    for (const p of paras) {
      delete p.marker
      delete p.lst
    }
    const inf = doc.info.get(spec.pid)
    if (inf?.marker && paras[0]) {
      // numbering is the document's: the marker keeps its text, and takes the look the paragraph's mark gives it now
      // (a paragraph tried with another style, or outside its table, is not the document's)
      if (!bare && paras[0].sid === inf.sid && rec.markRs) {
        inf.markRs = rec.markRs
        inf.marker = { ...inf.marker, s: markerLook(rec.markRs, doc.numbering.level(inf.num!.numId, inf.num!.ilvl)?.rs) }
      }
      paras[0].marker = inf.marker
      paras[0].lst = inf.lst
    }
    out.push(blocks)
  }
  return out
}

// ---------------------------------------------------------------- edit operations

function groupFor(doc: DocxDocument, key: string): number[] {
  let g = doc.groups.get(key)
  if (!g) {
    const p = doc.ordPid.get(key)
    g = p !== undefined ? [p] : []
    doc.groups.set(key, g)
  }
  return g
}

/** the group that holds block `id`: a paragraph, or a table new to the file (that of its own place, for a paragraph of the file no edit reached) */
function groupOf(doc: DocxDocument, id: number): number[] | undefined {
  for (const g of doc.groups.values()) if (g.includes(id)) return g
  const inf = doc.info.get(id)
  return inf ? groupFor(doc, `${inf.item}:${inf.ord}`) : undefined
}

function detach(doc: DocxDocument, pid: number) {
  const inf = doc.info.get(pid)
  if (!inf) return
  const g = groupFor(doc, `${inf.item}:${inf.ord}`)
  const i = g.indexOf(pid)
  if (i >= 0) g.splice(i, 1)
}

export async function applyEdit(doc: DocxDocument, op: EditOp): Promise<EditResult> {
  if (!doc.ready) throw new Error('Document is still loading')
  const anchor = doc.info.get(op.anchor)
  if (!anchor) throw new Error(`Unknown paragraph ${op.anchor}`)
  doc.markEdited()
  // list numbering only needs recomputing when list paragraphs or paragraph properties are involved
  const involved = [op.anchor, ...op.list.map((x) => x.pid), ...(op.remove ?? [])]
  const listy = op.list.some((x) => x.pd) || involved.some((pid) => doc.info.get(pid)?.num)
  const item = anchor.item
  const ord = anchor.ord
  const listPids = op.list.map((s) => s.pid)
  for (const pid of [...listPids, ...(op.remove ?? [])]) if (pid !== op.anchor) detach(doc, pid)
  const group = groupFor(doc, `${item}:${ord}`)
  const idx = group.indexOf(op.anchor)
  if (idx >= 0) {
    // nothing takes its place: remember where it stood
    if (!listPids.length) doc.gone.set(op.anchor, group[idx - 1])
    group.splice(idx, 1, ...listPids)
  } else {
    // removed on its own, it comes back the same way (collaboration reverting that removal: tables around it, no
    // paragraph to place it by): to where it stood
    if (!doc.gone.has(op.anchor) || !listPids.includes(op.anchor)) throw new Error(`Paragraph ${op.anchor} is not in the document`)
    const after = doc.gone.get(op.anchor)
    doc.gone.delete(op.anchor)
    group.splice(after === undefined ? 0 : group.indexOf(after) + 1, 0, ...listPids)
  }
  for (const pid of [op.anchor, ...(op.remove ?? [])]) if (!listPids.includes(pid)) doc.genXml.delete(pid)

  const blocks: Record<number, Block[]> = {}
  for (const spec of op.list) {
    const tplInfo = doc.info.get(spec.from) ?? anchor
    const prev = doc.info.get(spec.pid)
    const x = await paraXml(doc, spec)
    keepPara(doc, spec.pid, x)
    const { blocks: bl, rec } = doc.reconvert(spec.pid, x.xml, x.map, tplInfo.layer, prev?.marker, x.file)
    doc.info.set(spec.pid, { ...rec, item, ord, marker: prev?.marker, lst: prev?.lst })
    if (op.want) blocks[spec.pid] = bl
  }
  return editResult(doc, blocks, listy || op.list.some((x) => doc.info.get(x.pid)?.num))
}

/** The answer to an edit: the blocks converted, and the list markers it changed anywhere (`listy`: it may have). */
function editResult(doc: DocxDocument, blocks: Record<number, Block[]>, listy: boolean): EditResult {
  const changed = listy ? doc.recomputeMarkers() : new Map()
  const markers: EditResult['markers'] = {}
  for (const [pid, inf] of changed) markers[pid] = inf.marker ? { ...inf.marker, lst: inf.lst } : null
  // returned blocks carry the final markers
  for (const [pid, bl] of Object.entries(blocks)) {
    const inf = doc.info.get(Number(pid))
    bl.filter((b): b is Paragraph => b.t === 'p').forEach((p, i) => {
      delete p.marker
      delete p.lst
      if (i === 0 && inf?.marker) {
        p.marker = inf.marker
        p.lst = inf.lst
      }
    })
  }
  return { blocks, markers }
}

/**
 * The id a new picture is written with until the save numbers it (`numberDrawings`): its paragraph and its place there,
 * not how many pictures were written before it (a counter gave a picture another id each time its paragraph was
 * written again, and another on each copy of the document).
 */
const DRAWING_SLOT = 'dp:'

/**
 * The pictures written with a placeholder id (see `DRAWING_SLOT`) numbered in the order they stand in `xml`, after the
 * ids the file's own drawings have: the same document is numbered the same, however its paragraphs came to be written.
 */
function numberDrawings(xml: string, base: number): string {
  if (!xml.includes(`"${DRAWING_SLOT}`) && !xml.includes(` ${DRAWING_SLOT}`)) return xml
  const given = new Map<string, number>()
  let n = base
  return xml.replace(new RegExp(`${DRAWING_SLOT}(\\d+\\.\\d+)`, 'g'), (_, key: string) => {
    let id = given.get(key)
    if (id === undefined) given.set(key, (id = n++))
    return String(id)
  })
}

/** the first id after those of the drawings of the body as the file has it (7001 at least, as the editor always wrote) */
function drawingBase(doc: DocxDocument): number {
  let max = 7000
  for (const item of doc.items) for (const m of item.matchAll(/<(?:\w+:)?docPr\b[^>]*?\sid="(\d{1,9})"/g)) max = Math.max(max, Number(m[1]))
  return max + 1
}

function imageRunXml(W: string, rid: string, w: number, h: number, id: string, name = 'Picture', alt?: string): string {
  const cx = Math.round(w * 12700)
  const cy = Math.round(h * 12700)
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
  const n = escText(name)
  const descr = alt ? ` descr="${escText(alt).replace(/"/g, '&quot;')}"` : ''
  return (
    `<${W}r><${W}drawing><wp:inline xmlns:wp="${WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${n} ${id}"${descr}/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${A}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic xmlns:a="${A}"><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}"><pic:nvPicPr><pic:cNvPr id="${id}" name="${n}"${descr}/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></${W}drawing></${W}r>`
  )
}

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const HYPERLINK_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const IMG_TYPES: Record<string, string> = dict({ png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' })

/** Adds an image part to the document; returns its relationship id and part path. */
export async function addImage(doc: DocxDocument, bytes: Uint8Array, ext: string): Promise<{ rid: string; path: string }> {
  ext = ext.toLowerCase().replace('jpeg', 'jpg')
  if (!IMG_TYPES[ext]) throw new Error(`Unsupported image type .${ext}`)
  const path = doc.pkg.contentName('word/media', 'image', bytes, ext)
  doc.pkg.setPart(path, bytes)
  await doc.pkg.ensureDefaultType(ext, IMG_TYPES[ext])
  const rid = await doc.pkg.addRel(doc.mainPath, IMAGE_REL, path)
  doc.rels = await doc.pkg.rels(doc.mainPath)
  doc.markEdited()
  return { rid, path }
}

/** External hyperlink relationship; returns the run link key ('r:rIdN'). */
export async function addLink(doc: DocxDocument, url: string): Promise<string> {
  // the file is read by other programs: a link that runs code (javascript:, data:…) is not written into it
  if (!safeHref(url)) throw new Error('This link cannot be used: a document takes web, mail and phone links')
  const rid = await doc.pkg.addRel(doc.mainPath, HYPERLINK_REL, url, true)
  doc.rels = await doc.pkg.rels(doc.mainPath)
  return 'r:' + rid
}

// ---------------------------------------------------------------- tables

const CSS_TO_LINE: Record<string, string> = dict({ solid: 'single', dashed: 'dashed', dotted: 'dotted', double: 'double' })

/** a border element from a CSS line ('0.5pt solid #000000', 'none') */
export function borderXml(W: string, side: string, css: string): string {
  const m = /^([\d.]+)pt\s+(\w+)\s+(#[0-9a-fA-F]{6}|\w+)/.exec(css.trim())
  if (!m || css.trim() === 'none') return `<${W}${side} ${W}val="nil"/>`
  const sz = Math.max(2, Math.min(96, Math.round(Number(m[1]) * 8)))
  const color = m[3].startsWith('#') ? m[3].slice(1).toUpperCase() : 'auto'
  return `<${W}${side} ${W}val="${CSS_TO_LINE[m[2]] ?? 'single'}" ${W}sz="${sz}" ${W}space="0" ${W}color="${color}"/>`
}

const TCPR_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark']

function rawRows(tbl: RNode): RNode[] {
  const out: RNode[] = []
  const rec = (n: RNode) => {
    for (const c of kidsOf(n)) {
      const l = local(c.q)
      if (l === 'tr') out.push(c)
      else if (l === 'sdt' || l === 'sdtContent' || l === 'customXml') rec(c)
    }
  }
  rec(tbl)
  return out
}

function rawCells(tr: RNode): RNode[] {
  const out: RNode[] = []
  const rec = (n: RNode) => {
    for (const c of kidsOf(n)) {
      const l = local(c.q)
      if (l === 'tc') out.push(c)
      else if (l === 'sdt' || l === 'sdtContent' || l === 'customXml') rec(c)
    }
  }
  rec(tr)
  return out
}

/** the tables a cell holds (not those inside them), in the order the reader gives them (see `DocxParser.blocks`) */
function rawTables(tc: RNode | undefined): RNode[] {
  const out: RNode[] = []
  const rec = (n: RNode | undefined) => {
    for (const c of kidsOf(n)) {
      const l = local(c.q)
      if (l === 'tbl') out.push(c)
      else if (l === 'sdt') rec(kidOf(c, 'sdtContent'))
      else if (l === 'customXml' || l === 'ins' || l === 'smartTag' || l === 'sdtContent') rec(c)
    }
  }
  rec(tc)
  return out
}

/**
 * Regenerates a whole table from the editor model, reusing original row/cell properties. Each paragraph of its cells
 * has its place in it (`slot`): the XML it is written as is put there at the save. `paras` receives them, as
 * `paraXml` gives them, in document order.
 */
async function genTable(doc: DocxDocument, spec: TableSpec, paras: { spec: ParaSpec; xml: string; map: GenRun[]; file: boolean }[]): Promise<string> {
  let orig: RNode | undefined
  if (spec.item !== undefined) {
    const nodes = parseRaw(doc.items[spec.item] ?? '')
    const top = rootEl(nodes)
    if (top) {
      if (local(top.q) === 'tbl') orig = top
      else walkOoxml(top, (n) => {
        if (!orig && local(n.q) === 'tbl') orig = n
        return !!orig
      }, DOCX_UNDERSTOOD)
    }
  }
  const W = orig ? prefixOf(orig.q) || 'w:' : 'w:'
  const val = W + 'val'
  const rows = orig ? rawRows(orig) : []
  let tblPr = orig ? kidOf(orig, 'tblPr') : undefined
  if (!tblPr) {
    const style = doc.styles.has('TableGrid') ? `<${W}tblStyle ${val}="TableGrid"/>` : ''
    const borders = style
      ? ''
      : `<${W}tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<${W}${b} ${val}="single" ${W}sz="4" ${W}space="0" ${W}color="auto"/>`).join('')}</${W}tblBorders>`
    tblPr = parseRaw(`<${W}tblPr>${style}<${W}tblW ${W}w="0" ${W}type="auto"/>${borders}<${W}tblLook ${val}="04A0" ${W}firstRow="1" ${W}lastRow="0" ${W}firstColumn="1" ${W}lastColumn="0" ${W}noHBand="0" ${W}noVBand="1"/></${W}tblPr>`)[0] as RNode
  }
  const grid = `<${W}tblGrid>${spec.cols.map((w) => `<${W}gridCol ${W}w="${Math.round(w * 20)}"/>`).join('')}</${W}tblGrid>`
  const firstTcPr = rows.length ? kidOf(rawCells(rows[0])[0], 'tcPr') : undefined
  const nCols = spec.cols.length
  const cont: ({ left: number; span: number; src?: [number, number]; cell?: CellSpec } | undefined)[] = []
  let out = `<${W}tbl${orig?.a ?? ''}>${serialize(tblPr)}${grid}`
  const tcPrFor = (src: [number, number] | undefined, g: number, span: number, vm?: 'restart' | 'continue', shd?: string, cell?: CellSpec) => {
    const tpl = src ? kidOf(rawCells(rows[src[0]] ?? ({ c: [] } as unknown as RNode))[src[1]], 'tcPr') : undefined
    const pr = clone(tpl ?? firstTcPr ?? el(W + 'tcPr'))
    pr.q = W + 'tcPr'
    removeKids(pr, (l) => l === 'gridSpan' || l === 'vMerge' || l === 'hMerge')
    const w = spec.cols.slice(g, g + span).reduce((a, b) => a + b, 0)
    setOrdered(pr, el(W + 'tcW', { [W + 'w']: String(Math.round(w * 20)), [W + 'type']: 'dxa' }), 'tcW', TCPR_ORDER)
    if (span > 1) setOrdered(pr, el(W + 'gridSpan', { [val]: String(span) }), 'gridSpan', TCPR_ORDER)
    if (vm) setOrdered(pr, el(W + 'vMerge', vm === 'restart' ? { [val]: 'restart' } : {}), 'vMerge', TCPR_ORDER)
    if (shd !== undefined) setOrdered(pr, shd ? el(W + 'shd', { [val]: 'clear', [W + 'color']: 'auto', [W + 'fill']: officeHex(shd) ?? 'auto' }) : undefined, 'shd', TCPR_ORDER)
    if (cell?.borders) {
      const lines = (['t', 'l', 'b', 'r'] as const).map((k) => [{ t: 'top', l: 'left', b: 'bottom', r: 'right' }[k], cell.borders![k]] as const)
      const xml = lines.filter(([, css]) => css !== undefined).map(([side, css]) => borderXml(W, side, css!)).join('')
      setOrdered(pr, xml ? (parseRaw(`<${W}tcBorders>${xml}</${W}tcBorders>`)[0] as RNode) : undefined, 'tcBorders', TCPR_ORDER)
    }
    if (cell?.vAlign) setOrdered(pr, el(W + 'vAlign', { [val]: cell.vAlign === 'middle' ? 'center' : cell.vAlign }), 'vAlign', TCPR_ORDER)
    return serialize(pr)
  }
  for (const row of spec.rows) {
    const trSrc = row.src !== undefined ? rows[row.src] : undefined
    const trPr = kidOf(trSrc, 'trPr')
    out += `<${W}tr${trSrc?.a ?? ''}>${trPr ? serialize(trPr) : ''}`
    let g = 0
    let k = 0
    const cells: CellSpec[] = row.cells
    while (g < nCols && (k < cells.length || cont[g])) {
      const c = cont[g]
      if (c && c.left > 0) {
        // the merged cell's properties (Word draws its sides and bottom from the continuation cells)
        out += `<${W}tc>${tcPrFor(c.src, g, c.span, 'continue', c.cell?.shd, c.cell)}<${W}p/></${W}tc>`
        c.left--
        if (!c.left) cont[g] = undefined
        g += c.span
        continue
      }
      const cell = cells[k++]
      if (!cell) break
      const span = Math.max(1, Math.min(cell.colSpan, nCols - g))
      let content = ''
      // the tables of the file the cell holds, copied where they stand between its paragraphs
      const kept = (at: number, last = false) => {
        let xml = ''
        for (const t of cell.tables ?? []) {
          if (last ? t.at < at : t.at !== at) continue
          const node = rawTables(rawCells(rows[t.src[0]] ?? ({ c: [] } as unknown as RNode))[t.src[1]])[t.src[2]]
          if (node) xml += serialize(node)
        }
        return xml
      }
      for (const [k, p] of cell.paras.entries()) {
        const x = await paraXml(doc, p)
        paras.push({ spec: p, ...x })
        keepPara(doc, p.pid, x)
        content += kept(k) + slot(p.pid)
      }
      const after = kept(cell.paras.length, true)
      // (a cell ends with a paragraph: Word does not open a file where one ends with a table)
      if (after) content += `${after}<${W}p/>`
      out += `<${W}tc>${tcPrFor(cell.src, g, span, cell.rowSpan > 1 ? 'restart' : undefined, cell.shd, cell)}${content || `<${W}p/>`}</${W}tc>`
      if (cell.rowSpan > 1) cont[g] = { left: cell.rowSpan - 1, span, src: cell.src, cell }
      g += span
    }
    out += `</${W}tr>`
  }
  return out + `</${W}tbl>`
}

/**
 * Writes a table regenerated by the editor (`spec` null: deletes it). Its paragraphs are converted as `applyEdit` does
 * and numbered with the document's lists: the answer is the same as an edit's (`op.want`: the blocks to return).
 */
export async function applyTable(doc: DocxDocument, op: TableOp): Promise<EditResult> {
  if (!doc.ready) throw new Error('Document is still loading')
  doc.markEdited()
  const paras: { spec: ParaSpec; xml: string; map: GenRun[]; file: boolean }[] = []
  const xml = op.spec ? await genTable(doc, op.spec, paras) : ''
  const pids = paras.map((p) => p.spec.pid)
  // the paragraphs it held: a list among them numbered the lists after it
  const was = (op.item !== undefined ? (doc.itemTables.get(op.item) ?? doc.itemParas.get(op.item)) : doc.newTables.get(op.tid)) ?? []
  const listy = paras.some((p) => p.spec.pd) || was.some((pid) => doc.info.get(pid)?.num)
  if (op.item !== undefined) {
    doc.itemXml.set(op.item, xml)
    doc.itemTables.set(op.item, pids)
  } else {
    // new table living inside a paragraph group
    let key: string | undefined
    for (const [k, g] of doc.groups) if (g.includes(op.tid)) key = k
    if (!op.spec) {
      if (key) doc.groups.get(key)!.splice(doc.groups.get(key)!.indexOf(op.tid), 1)
      doc.genXml.delete(op.tid)
      doc.newTables.delete(op.tid)
    } else {
      if (!key) {
        // next to the block it follows (or comes before): a table new to the file has its place in a paragraph group,
        // as a paragraph does, so one that follows another goes after it, not after the paragraph before them both
        // (the one before first; the one after when the worker has no place for that one)
        const after = op.anchor !== undefined ? groupOf(doc, op.anchor) : undefined
        const ref = after ? op.anchor! : op.before
        const g = after ?? (ref !== undefined ? groupOf(doc, ref) : undefined)
        if (!g || ref === undefined) throw new Error('Table anchor paragraph not found')
        const i = g.indexOf(ref)
        g.splice(i < 0 ? (after ? 0 : g.length) : after ? i + 1 : i, 0, op.tid)
      }
      doc.genXml.set(op.tid, xml)
      doc.newTables.set(op.tid, pids)
    }
  }
  const want = new Set(op.want)
  const blocks: Record<number, Block[]> = {}
  for (const { spec, xml, map, file } of paras) {
    const prev = doc.info.get(spec.pid)
    const tpl = doc.info.get(spec.from) ?? prev
    if (!tpl || (prev?.xml === xml && !want.has(spec.pid))) continue
    const { blocks: bl, rec } = doc.reconvert(spec.pid, xml, map, tpl.layer, prev?.marker, file)
    // (never an edit's anchor: the place kept is only there to have one)
    const { item, ord } = prev ?? tpl
    doc.info.set(spec.pid, { ...rec, item, ord, marker: prev?.marker, lst: prev?.lst, xml })
    if (want.has(spec.pid)) blocks[spec.pid] = bl
  }
  return editResult(doc, blocks, listy || pids.some((pid) => doc.info.get(pid)?.num))
}

// ---------------------------------------------------------------- page setup

const SECT_ORDER = [
  'headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols',
  'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange',
]

/** Changes the page setup ("whole document"): resolves to the new setup and the change that undoes it. */
export async function setPage(doc: DocxDocument, asked: PageSet): Promise<PageSetResult> {
  if (!doc.ready) throw new Error('Document is still loading')
  // only the keys of a page setup (it may come from a collaborator)
  const set: PageSet = {}
  for (const k of PAGE_KEYS) if (asked?.[k] !== undefined) set[k] = asked[k]
  const ok = (v: number | undefined, min: number, max: number) => v === undefined || (Number.isFinite(v) && v >= min && v <= max)
  if (!ok(set.w, 72, 1584) || !ok(set.h, 72, 1584) || ![set.mt, set.mr, set.mb, set.ml].every((m) => ok(m, 0, 432)) || !ok(set.cols, 1, 12) || !ok(set.colGap, 0, 288))
    throw new Error('Invalid page setup')
  const cur: PageSetup = { ...doc.page, ...doc.pageSet }
  const undo: PageSet = {}
  for (const k of Object.keys(set) as (keyof PageSet)[]) undo[k] = k === 'cols' ? (cur.cols ?? 1) : k === 'colGap' ? (cur.colGap ?? 36) : cur[k]
  const merged: PageSet = { ...doc.pageSet, ...set }
  // a value back to what the file had (undo) is no change: the sections keep their own values on save
  const orig: Required<PageSet> = { w: doc.page.w, h: doc.page.h, mt: doc.page.mt, mr: doc.page.mr, mb: doc.page.mb, ml: doc.page.ml, cols: doc.page.cols ?? 1, colGap: doc.page.colGap ?? 36 }
  for (const k of Object.keys(merged) as (keyof PageSet)[]) if (Math.abs((merged[k] as number) - orig[k]) < 0.01) delete merged[k]
  doc.pageSet = Object.keys(merged).length ? merged : undefined
  doc.sectTouched = true
  doc.markEdited()
  const page: PageSetup = { ...doc.page, ...doc.pageSet }
  if (!page.cols || page.cols <= 1) delete page.cols
  if (page.cols && page.colGap === undefined) page.colGap = 36
  if (!page.cols) delete page.colGap
  return { page, undo }
}

/** every sectPr element (outermost only) of `xml`, rewritten by `fn` */
function rewriteSects(xml: string, fn: (sect: RNode) => void): string {
  const open = /<([\w.-]+:)?sectPr\b/g
  let out = ''
  let from = 0
  for (let m = open.exec(xml); m; m = open.exec(xml)) {
    const q = `${m[1] ?? ''}sectPr`
    // matching end tag, nested sectPr (inside sectPrChange) counted
    let depth = 0
    let end = -1
    const tag = new RegExp(`<(/?)${q.replace('.', '\\.')}\\b[^>]*?(/?)>`, 'g')
    tag.lastIndex = m.index
    for (let t = tag.exec(xml); t; t = tag.exec(xml)) {
      if (t[1]) depth--
      else if (!t[2]) depth++
      if (depth === 0) {
        end = t.index + t[0].length
        break
      }
    }
    if (end < 0) break
    const node = rootEl(parseRaw(xml.slice(m.index, end)))
    if (!node) continue
    fn(node)
    out += xml.slice(from, m.index) + serialize(node)
    from = end
    open.lastIndex = end
  }
  return out + xml.slice(from)
}

/** the document with a final (body-level) sectPr: an empty one is added before </w:body> when it has none */
function withBodySect(xml: string): string {
  const end = /<\/([\w.-]+:)?body>/.exec(xml)
  if (!end) return xml
  const before = xml.slice(0, end.index).trimEnd()
  const W = end[1] ?? ''
  if (new RegExp(`(</${W}sectPr>|<${W}sectPr\\b[^>]*/>)$`).test(before)) return xml
  return xml.slice(0, end.index) + `<${W}sectPr/>` + xml.slice(end.index)
}

function applyPageSet(sect: RNode, set: PageSet, page: PageSetup) {
  const W = prefixOf(sect.q)
  const tw = (v: number) => String(Math.round(v * 20))
  if (set.w !== undefined || set.h !== undefined) {
    const sz = kidOf(sect, 'pgSz') ?? el(W + 'pgSz')
    setAttr(sz, W + 'w', tw(page.w))
    setAttr(sz, W + 'h', tw(page.h))
    setAttr(sz, W + 'orient', page.w > page.h ? 'landscape' : undefined)
    setOrdered(sect, sz, 'pgSz', SECT_ORDER)
  }
  if (set.mt !== undefined || set.mr !== undefined || set.mb !== undefined || set.ml !== undefined) {
    // (a section that had no margins of its own gets all of them: Word does not open a file where one is missing)
    const whole = { [W + 'top']: tw(page.mt), [W + 'right']: tw(page.mr), [W + 'bottom']: tw(page.mb), [W + 'left']: tw(page.ml), [W + 'header']: tw(page.header), [W + 'footer']: tw(page.footer), [W + 'gutter']: '0' }
    const mar = kidOf(sect, 'pgMar') ?? el(W + 'pgMar', whole)
    for (const [k, v] of [['top', set.mt], ['right', set.mr], ['bottom', set.mb], ['left', set.ml]] as const) if (v !== undefined) setAttr(mar, W + k, tw(v))
    for (const [k, v] of Object.entries(whole)) if (getAttr(mar, k) === undefined) setAttr(mar, k, v)
    setOrdered(sect, mar, 'pgMar', SECT_ORDER)
  }
  if (set.cols !== undefined || set.colGap !== undefined) {
    const cols = kidOf(sect, 'cols') ?? el(W + 'cols')
    const n = set.cols ?? page.cols ?? 1
    setAttr(cols, W + 'num', n > 1 ? String(n) : undefined)
    setAttr(cols, W + 'space', tw(set.colGap ?? page.colGap ?? 36))
    // column widths of unequal columns no longer fit: equal columns
    setAttr(cols, W + 'equalWidth', undefined)
    cols.c = []
    cols.self = true
    setOrdered(sect, cols, 'cols', SECT_ORDER)
  }
}

// ---------------------------------------------------------------- headers / footers

const HF_REL = { header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header', footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer' }
const HF_CT = {
  header: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  footer: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
}
const HF_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const isFooter = (k: HFKind) => k === 'footer' || k === 'firstFooter'
const hfType = (k: HFKind) => (k === 'firstHeader' || k === 'firstFooter' ? 'first' : 'default')

/** a header / footer paragraph; {PAGE} / {NUMPAGES} become fields Word updates */
function hfParaXml(doc: DocxDocument, k: HFKind, line: HFLine, carry: string[] = []): string {
  const style = isFooter(k) ? 'Footer' : 'Header'
  const ppr = (doc.styles.has(style) ? `<w:pStyle w:val="${style}"/>` : '') + (line.align && line.align !== 'left' ? `<w:jc w:val="${line.align}"/>` : '')
  const rpr = (line.b ? '<w:b/>' : '') + (line.sz ? `<w:sz w:val="${Math.round(line.sz * 2)}"/><w:szCs w:val="${Math.round(line.sz * 2)}"/>` : '')
  const R = rpr ? `<w:rPr>${rpr}</w:rPr>` : ''
  let runs = ''
  for (const part of line.text.split(/(\{PAGE\}|\{NUMPAGES\})/)) {
    if (!part) continue
    if (part === '{PAGE}' || part === '{NUMPAGES}') runs += `<w:fldSimple w:instr=" ${part.slice(1, -1)} "><w:r>${R}<w:t>1</w:t></w:r></w:fldSimple>`
    else runs += `<w:r>${R}${textContentXml(part, 'w:')}</w:r>`
  }
  // comments anchored in the part before: the range covers the paragraph now (the text it covered may be gone)
  const starts = carry.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join('')
  const ends = carry.map((id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`).join('')
  return `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${starts}${runs}${ends}</w:p>`
}

/** the comments a header / footer part anchors that `now` (what it is rewritten as: no anchor of the old part) does not, with the text each covered */
function lostAnchors(was: string, now: string): Map<string, string> {
  const out = new Map<string, string>()
  const has = (xml: string, id: string) => new RegExp(`(?:commentRangeStart|commentReference)\\b[^>]*\\bid="${id}"`).test(xml)
  for (const m of was.matchAll(/<([\w.-]+):(?:commentRangeStart|commentReference)\b[^>]*?\bid="([^"]*)"/g)) {
    const id = m[2]
    if (out.has(id) || has(now, id)) continue
    const from = was.indexOf('>', m.index) + 1
    const end = new RegExp(`<${m[1]}:commentRangeEnd\\b[^>]*\\bid="${id}"`).exec(was.slice(from))
    const covered = end ? was.slice(from, from + end.index) : ''
    out.set(id, [...covered.matchAll(/<[\w.-]+:t\b[^>]*>([^<]*)</g)].map((t) => t[1]).join(''))
  }
  return out
}

/** the whole part: the original root element (namespaces) kept when there is one */
function hfXml(doc: DocxDocument, k: HFKind, lines: HFLine[], was?: string): string {
  const tag = isFooter(k) ? 'w:ftr' : 'w:hdr'
  // an empty part may be a self-closing root: reopen it
  const head = was ? (/^[\s\S]*?<w:(hdr|ftr)\b[^>]*>/.exec(was)?.[0] ?? '').replace(/\s*\/>$/, '>') : ''
  const open = head || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<${tag} ${HF_NS}>`
  const end = head ? `</w:${/<w:(hdr|ftr)\b/.exec(head)![1]}>` : `</${tag}>`
  // comments anchored in the part are kept (a comment without its anchor would be left in comments.xml for nothing)
  const carry: string[][] = lines.map(() => [])
  const extra: string[] = []
  if (was) {
    for (const [id, text] of lostAnchors(was, '')) {
      const at = text ? lines.findIndex((l) => l.text.includes(text)) : -1
      if (at >= 0) carry[at].push(id)
      else if (lines.length) carry[0].push(id)
      else extra.push(id)
    }
  }
  return open + (lines.length ? lines.map((l, i) => hfParaXml(doc, k, l, carry[i])).join('') : extra.length ? hfParaXml(doc, k, { text: '' }, extra) : '<w:p/>') + end
}

/** Changes the headers / footers ("different first page" too); resolves to them converted again and the undo. */
export async function setHeaderFooter(doc: DocxDocument, set: HFSet): Promise<HFSetResult> {
  if (!doc.ready) throw new Error('Document is still loading')
  const kinds = new Set<HFKind>([...(Object.keys(set.parts ?? {}) as HFKind[]), ...(Object.keys(set.raw ?? {}) as HFKind[])])
  for (const k of kinds) if (!['header', 'footer', 'firstHeader', 'firstFooter'].includes(k)) throw new Error('Invalid header / footer')
  if (Object.values(set.raw ?? {}).some((xml) => typeof xml !== 'string')) throw new Error('Invalid header / footer')
  for (const lines of Object.values(set.parts ?? {}))
    if (!Array.isArray(lines) || lines.length > 20 || lines.some((l) => typeof l?.text !== 'string' || l.text.length > 2000 || (l.sz !== undefined && !(l.sz >= 4 && l.sz <= 96))))
      throw new Error('Invalid header / footer')
  doc.hfRefs ??= { header: undefined, footer: undefined, firstHeader: undefined, firstFooter: undefined }
  const undo: HFSet = {}
  for (const k of kinds) {
    let rid = doc.hfRefs[k]
    const rel = rid ? doc.rels.get(rid) : undefined
    const was = rel ? await doc.pkg.text(rel.target) : undefined
    if (was !== undefined) (undo.raw ??= {})[k] = was
    else (undo.parts ??= {})[k] = []
    const raw = set.raw?.[k]
    const xml = raw !== undefined ? raw : hfXml(doc, k, set.parts![k]!, was)
    if (rel) {
      doc.pkg.setPart(rel.target, xml)
      continue
    }
    const f = isFooter(k) ? 'footer' : 'header'
    const path = doc.pkg.freeName('word', f, 'xml')
    doc.pkg.setPart(path, xml)
    await doc.pkg.setContentType(path, HF_CT[f])
    rid = await doc.pkg.addRel(doc.mainPath, HF_REL[f], path)
    doc.rels = await doc.pkg.rels(doc.mainPath)
    doc.hfRefs[k] = rid
    doc.hfNew.set(k, rid)
  }
  const titleWas = doc.titlePgSet ?? doc.titlePg
  if (set.titlePg !== undefined) {
    undo.titlePg = titleWas
    // back to the file's own setting: left as it is in every section
    doc.titlePgSet = set.titlePg === doc.titlePg ? undefined : set.titlePg
  }
  doc.sectTouched = true
  doc.markEdited()
  const headers = (await doc.headers()) ?? {}
  return { headers, titlePg: doc.titlePgSet ?? doc.titlePg, undo }
}

/** references to the headers / footers the editor created, and "different first page", in every section */
function applyHF(sect: RNode, doc: DocxDocument) {
  const W = prefixOf(sect.q)
  for (const [k, rid] of doc.hfNew) {
    const tag = isFooter(k) ? 'footerReference' : 'headerReference'
    const type = hfType(k)
    const refs = sect.c.filter((c): c is RNode => isNode(c) && local(c.q) === tag)
    if (refs.some((r) => (getAttr(r, W + 'type') ?? 'default') === type)) continue
    const node = el(W + tag, { [W + 'type']: type, 'r:id': rid })
    // references come first, headers before footers
    const at = sect.c.findIndex((c) => isNode(c) && (tag === 'headerReference' ? local(c.q) !== 'headerReference' : !['headerReference', 'footerReference'].includes(local(c.q))))
    if (at < 0) sect.c.push(node)
    else sect.c.splice(at, 0, node)
    sect.self = false
  }
  if (doc.titlePgSet !== undefined) setOrdered(sect, doc.titlePgSet ? el(W + 'titlePg') : undefined, 'titlePg', SECT_ORDER)
}

/**
 * The main part's XML with the body as the editor left it (undefined: it changed nothing). Every paragraph is written
 * as the document holds it now (see `paraXml`, `remarked`): the same document is written the same, whatever edits
 * made it, on whichever copy.
 */
async function bodyXml(doc: DocxDocument): Promise<string | undefined> {
  if (!doc.groups.size && !doc.itemXml.size) return undefined
  const regen = await remarked(doc, bodyOrder(doc))
  const written = async (pid: number): Promise<string> => {
    const xml = doc.genXml.get(pid)
    // (a new table: the paragraphs of its cells go in their places)
    if (xml !== undefined) return fill(xml)
    if (regen.has(pid)) return writtenAsRead(doc, pid)
    const orig = origPara(doc, pid)
    return orig ? serialize(orig) : ''
  }
  const fill = async (xml: string): Promise<string> => {
    if (!xml.includes('\u0001')) return xml
    const parts = xml.split(SLOT_RE)
    // (split keeps the ids caught: every other part)
    for (let k = 1; k < parts.length; k += 2) parts[k] = await written(Number(parts[k]))
    return parts.join('')
  }
  const touched = new Set<number>()
  for (const key of doc.groups.keys()) touched.add(Number(key.split(':')[0]))
  for (const pid of regen) {
    const at = doc.origLoc.get(pid)
    if (at) touched.add(at.item)
  }
  const out: string[] = [doc.prefix]
  for (let i = 0; i < doc.items.length; i++) {
    const whole = doc.itemXml.get(i)
    if (whole !== undefined) {
      // keep whitespace that followed the item
      out.push((await fill(whole)) + (/\s*$/.exec(doc.items[i])?.[0] ?? ''))
      continue
    }
    if (!touched.has(i)) {
      out.push(doc.items[i])
      continue
    }
    const nodes = parseRaw(doc.items[i])
    const paras = collectParasRaw(nodes)
    for (let o = 0; o < paras.length; o++) {
      const own = doc.ordPid.get(`${i}:${o}`)
      const g = doc.groups.get(`${i}:${o}`) ?? (own !== undefined && regen.has(own) ? [own] : undefined)
      if (!g) continue
      const loc = paras[o]
      const xml: string[] = []
      for (const pid of g) xml.push(await written(pid))
      loc.list[loc.index] = xml.join('')
    }
    out.push(serialize(nodes))
  }
  out.push(doc.suffix)
  return numberDrawings(numberChanges(out.join(''), doc.nextTrackId), drawingBase(doc))
}

/**
 * What a save writes of the document itself, worked out from the document and written nowhere: the main part's XML
 * (undefined: the file's, which no edit reached) and the comment parts (undefined: as they are). The save puts them
 * in the package (`saveDocx`); the document's fingerprint is made of them (`docxDigest`).
 */
async function savedParts(doc: DocxDocument): Promise<{ body?: string; comments?: DocxCommentFile[] }> {
  const comments = doc.comments
  let body = await bodyXml(doc)
  let files: DocxCommentFile[] | undefined
  // comments: one range per thread in the body, then the comment parts when they changed
  if (body !== undefined || comments.dirty) {
    const num = commentNumbering(comments)
    // (the body as the file has it when no edit reached it: never the one a previous save left in the package, whose
    // new comments were numbered for that save's document)
    const fixed = fixCommentMarks(body ?? doc.prefix + doc.items.join('') + doc.suffix, comments, num)
    body = fixed.xml
    const lost = [...comments.inBody].some((id) => !fixed.found.has(id))
    if (comments.dirty || lost) files = docxCommentFiles(comments, num, fixed.found)
  }
  // section properties are rebuilt from the file as opened on every save: the package's main part may hold a
  // previous save's, and a change undone since must not stay in it
  if (doc.sectTouched) body ??= doc.prefix + doc.items.join('') + doc.suffix
  // a body without a final sectPr (allowed: Word's defaults apply) gets one, or the changes below would be lost
  if (doc.hfNew.size || doc.titlePgSet !== undefined || doc.pageSet) body = withBodySect(body!)
  if (doc.hfNew.size || doc.titlePgSet !== undefined) body = rewriteSects(body!, (sect) => applyHF(sect, doc))
  if (doc.pageSet) {
    const set = doc.pageSet
    const page: PageSetup = { ...doc.page, ...set }
    body = rewriteSects(body!, (sect) => applyPageSet(sect, set, page))
  }
  // an equation made from TeX (pasted): its TeX attributes are in a namespace Word must be told to ignore
  if (body?.includes(' oe:tex=')) body = withMathNs(body)
  return { body, comments: files }
}

/**
 * A fingerprint (32 hex digits) of the document: of the file a save would write, worked out on a copy of the package
 * (nothing is written). A save is a function of the document (see `paraXml`, `bodyXml`, `numberChanges`, the ids of
 * relationships, the names of pictures): two copies that hold the same document have the same fingerprint, whatever
 * edits made it and whatever they saved before; copies that differ in anything the file would hold do not.
 */
export async function docxDigest(doc: DocxDocument): Promise<string> {
  if (!doc.ready) throw new Error('Document is still loading')
  const { body, comments } = await savedParts(doc)
  const pkg = doc.pkg.fork()
  if (comments) await writeDocxComments(pkg, doc.mainPath, doc.comments, comments)
  if (body !== undefined) pkg.setPart(doc.mainPath, body)
  const keys = await pkg.partKeys()
  const list = [...keys].map(([p, k]) => `${p.toLowerCase()}\u0000${k}`).sort()
  return hexOf(hash128(list.join('\n')), 32)
}

/** `pkg`: the package to write into (a copy of the document's leaves nothing of this save for the next one) */
export async function saveDocx(doc: DocxDocument, pkg: OpcPackage = doc.pkg): Promise<Blob> {
  if (!doc.ready) throw new Error('Document is still loading')
  const { body, comments } = await savedParts(doc)
  if (comments) await writeDocxComments(pkg, doc.mainPath, doc.comments, comments)
  if (body !== undefined) pkg.setPart(doc.mainPath, body)
  return pkg.save(DOCX_MIME)
}

/** the root of the main part declares the TeX namespace, ignorable (Markup Compatibility), as Word wants it */
export function withMathNs(xml: string): string {
  const m = /<(?:[\w.-]+:)?document\b[^>]*>/.exec(xml)
  if (!m) return xml
  let tag = m[0]
  const add = (attr: string) => (tag = tag.replace(/\s*\/?>$/, (end) => ` ${attr}${end}`))
  if (!/\sxmlns:oe=/.test(tag)) add(`xmlns:oe="${OE_NS}"`)
  let mc = new RegExp(`\\sxmlns:([\\w.-]+)="${MC_NS.replace(/[.]/g, '\\.')}"`).exec(tag)?.[1]
  if (!mc) {
    mc = /\sxmlns:mc=/.test(tag) ? 'mce' : 'mc'
    add(`xmlns:${mc}="${MC_NS}"`)
  }
  const ign = new RegExp(`\\s${mc}:Ignorable="([^"]*)"`).exec(tag)
  if (!ign) add(`${mc}:Ignorable="oe"`)
  else if (!ign[1].split(/\s+/).includes('oe')) tag = tag.replace(ign[0], ` ${mc}:Ignorable="${(ign[1] + ' oe').trim()}"`)
  return xml.slice(0, m.index) + tag + xml.slice(m.index + m[0].length)
}
