/**
 * DOCX write-back: edited paragraphs are regenerated from their original XML
 * (pPr / rPr / inline objects copied verbatim, only changed properties patched);
 * everything else is written back byte-for-byte.
 */
import { sizeOf, styleOf } from './border-lines'
import { fitControls } from './control-kinds'
import { awayWords, cleanAddress, cleanAlt } from './away'
import { fixMoves, hasMoves } from './moves'
import { mdPicXml } from '../convert'
import { anchorName, safeHref } from '../url'
import { markBound } from './bound'
import { carriedFrom, carriedInOrder, carriedMarks, carriedPid } from './carried'
import { officeHex } from '../color'
import { relOfType, type OpcPackage } from '../opc'
import { cssFont } from '../fonts'
import {
  attrText, clone, declareIgnorable, el, getAttr, isNode, kidOf, kidsOf, kidsRead, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, setOrdered, takenBranch, walkOoxml,
  escAttr, escText, type RChild, type RNode,
} from '../raw'
import type { Theme } from '../theme'
import { decodeEntities, DOCX_UNDERSTOOD, kid, lineEnds, parseXml, type XEl } from '../xml'
import { Numbering } from './numbering'
import { dropUnused } from './unused'
import { svgBlipExt } from '../ooxml'
import { APART, TCPR_ORDER, textFor, vMergeOf, withoutGone } from './changes'
import { docxCommentFiles, fixCommentMarks, markEnd, markStart, numbering as commentNumbering, refsIn, writeDocxComments, type DocxCommentFile } from './comments'
import { columnsIn, sidesOf } from './sections'
import { apart, columnWidths, noGrid, saidAs } from './table-fit'
import { columnsOf, partsAt, placeCells } from './table-look'
import { columnsBefore, fileTable, goneWith, isBlockId, markId, PAGE_FIELD, paraSpec, placeOfTable, tableId, tableOf, TRACK_SLOT } from './spec'
import { farFields, partFieldList, partLines, type FarField, type PartLine } from './hf-fields'
import { FIELD_TOKEN, likeness, lineEdits, pairLines } from './hf-lines'
import { FORM_FIELD } from './form'
import { textContentXml } from './run-text'
import { fieldInstr, fieldKind, markerLook, pageSetup, sectExtra, type DocxDocument, type GenRun, type NoteMark, type PInfo } from './parser'
import { fontName, HIGHLIGHT, mirrored, readPPr, readRPr } from './styles'
import { saidSpace } from './spacing'
import type {
  SectSetups,
  Block, BlockPlace, CanonStyle, CellSpec, EditOp, EditResult, ParaDirty, ParaSpec, ParaStyle, Paragraph, RunSet, RunStyle, SpecRun, SrcRef, StyleLook, StyleSetResult,
  TableOp, TableSpec, PageSet, PageSetResult, PageSetup, HFKind, HFLine, HFSet, HFSetResult, TrackMark,
} from './types'
import { RUN_OBJECTS, RUN_TEXT, isLinkLook, noteKey } from './types'
import { dict } from '../dict'
import { mathOmml, OE_NS } from '../math/omml'
import { hash128, hash128Bytes, hexOf } from '../hash'

export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const NUMBERING_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'
const NUMBERING_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'

export const PPR_ORDER = [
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
export const RUN_STOP = new Set(['p', 'oMath', 'oMathPara', 'pPr', 'rPr', 'r', 'fldSimple'])
// what counts as a run for the ordinals (as the converter's collectRuns): equations and simple fields are kept whole
export const RUN_LIKE = new Set(['r', 'oMath', 'oMathPara', 'fldSimple'])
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

// ---------------------------------------------------------------- namespaces

/** the namespaces declared at a place of the body, by the attribute that does (`xmlns`, `xmlns:w`): the declaration as written */
export type Scope = ReadonlyMap<string, string>
export const uriOf = (decl: string | undefined) => decl?.slice(decl.search(/["']/) + 1, -1)

/** the scope inside an element with the attributes `a` that stands in `s` */
export function inside(s: Scope, a: string): Scope {
  if (!a.includes('xmlns')) return s
  const own = [...a.matchAll(/([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)].filter(([decl, name]) => /^xmlns(?::|$)/.test(name) && uriOf(s.get(name)) !== uriOf(decl))
  return own.length ? new Map([...s, ...own.map(([decl, name]) => [name, decl] as const)]) : s
}

const bodyScopes = new WeakMap<DocxDocument, Scope>()
function bodyScope(doc: DocxDocument): Scope {
  let s = bodyScopes.get(doc)
  if (!s) {
    s = new Map()
    // the elements open where the first body item begins (not one closed before it, or what a comment says)
    const around: Scope[] = []
    for (const [, close, a, self] of doc.prefix.replace(/<!--[^]*?-->|<\?[^]*?\?>/g, '').matchAll(/<(\/?)[^\s/>!]+((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>/g)) {
      if (close) s = around.pop() ?? s
      else if (!self) {
        around.push(s)
        s = inside(s, a)
      }
    }
    bodyScopes.set(doc, s)
  }
  return s
}

/** the scope the elements of the file stand in, where an element of their body item declares something (else the body's) */
const scopes = new WeakMap<RNode, Scope>()
const scopeOf = (doc: DocxDocument, n: RNode): Scope => scopes.get(n) ?? bodyScope(doc)

/** a body item, parsed */
function parseItem(doc: DocxDocument, item: number): RChild[] {
  const xml = doc.items[item] ?? ''
  const nodes = parseRaw(xml)
  const body = bodyScope(doc)
  if (xml.includes('xmlns')) scoped(doc, nodes, body)
  return nodes
}

/** notes the scope each element of `list`, which stands in `s`, stands in */
function scoped(doc: DocxDocument, list: RChild[], s: Scope) {
  for (const n of list) {
    if (!isNode(n)) continue
    if (s !== bodyScope(doc)) scopes.set(n, s)
    else scopes.delete(n)
    scoped(doc, n.c, inside(s, n.a))
  }
}

/** `n`, taken out of `from`: with the namespaces it uses that are declared there */
function takenOut(n: RNode, from: { a: string }): RNode {
  let xml: string | undefined
  let add = ''
  for (const [decl, name] of from.a.matchAll(/([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)) {
    if (!/^xmlns(?::|$)/.test(name) || getAttr(n, name) !== undefined) continue
    xml ??= serialize(n)
    // (a prefix is also used in values: mc:Ignorable, Requires)
    if ((name === 'xmlns' ? /<[^\s:/>!?]+[\s/>]/ : new RegExp(`[<\\s"']${name.slice(6).replace(/\W/g, '\\$&')}[:\\s"']`)).test(xml)) add += ` ${decl}`
  }
  n.a = add + n.a
  return n
}

/** what stood in the scope `from`, to be written where `to` holds: with the namespaces it uses that are not declared, or otherwise, there */
export function moved(n: RNode, from: Scope, to: Scope): RNode {
  const a = from === to ? '' : [...from].flatMap(([name, decl]) => (uriOf(to.get(name)) === uriOf(decl) ? [] : [decl])).join(' ')
  return a ? takenOut({ ...n }, { a }) : n
}
/**
 * An element of the file from the scope `from`, to be written where `to` holds around elements the writer names with the
 * prefix `W` (`q`: itself too): that prefix stays what it is there. Each child brings the namespaces it uses.
 */
function reopened(n: RNode, q: string, W: string, from: Scope, to: Scope): RNode {
  const own = inside(from, n.a)
  const w = W.slice(0, -1)
  const other = own.get(`xmlns:${w}`)
  let a = n.a
  if (other !== undefined && to.has(`xmlns:${w}`) && uriOf(other) !== uriOf(to.get(`xmlns:${w}`))) {
    // (an attribute with that prefix, of another namespace, gets a prefix of its own)
    let alias = `${w}_`
    while (own.has(`xmlns:${alias}`) || to.has(`xmlns:${alias}`)) alias += '_'
    from = new Map([...own].flatMap(([name, decl]) => (name === `xmlns:${w}` ? [[`xmlns:${alias}`, decl.replace(name, `xmlns:${alias}`)] as const] : [[name, decl] as const])))
    a = a.replace(/(\s*)([^\s=]+)(\s*=\s*(?:"[^"]*"|'[^']*'))/g, (attr, space: string, name: string, value: string) =>
      name === `xmlns:${w}` ? '' : name.startsWith(W) ? `${space}${alias}:${name.slice(W.length)}${value}` : attr,
    )
  }
  ;({ a } = moved({ ...n, q, a, c: [] }, from, to))
  const here = inside(to, a)
  return { ...n, q, a, c: n.c.map((c) => (isNode(c) ? moved(c, own, here) : c)) }
}
const movedXml = (xml: string, from: Scope, to: Scope): string => (from === to ? xml : serialize(parseRaw(xml).map((n) => (isNode(n) ? moved(n, from, to) : n))))

// ---------------------------------------------------------------- source lookup

const itemCache = new WeakMap<DocxDocument, Map<number, ParaLoc[]>>()

function itemParas(doc: DocxDocument, item: number): ParaLoc[] {
  let m = itemCache.get(doc)
  if (!m) itemCache.set(doc, (m = new Map()))
  let paras = m.get(item)
  if (!paras) {
    paras = collectParasRaw(parseItem(doc, item))
    if (m.size > 64) m.delete(m.keys().next().value as number)
    m.set(item, paras)
  }
  return paras
}

/** body items `items` of the file read otherwise from now on (see `settleChanges`): what was worked out from them is not kept */
export function forgetItems(doc: DocxDocument, items: Iterable<number>): void {
  sectItems.delete(doc.items)
  for (const i of items) {
    itemCache.get(doc)?.delete(i)
    cellCache.get(doc)?.delete(i)
    const prompts = promptCache.get(doc)
    prompts?.of.delete(i)
    for (const pid of doc.itemParas.get(i) ?? []) {
      asReadXml.get(doc)?.delete(pid)
      if (pid !== undefined) prompts?.text.delete(pid)
    }
  }
}

export function origPara(doc: DocxDocument, pid: number): RNode | undefined {
  const loc = doc.origLoc.get(pid)
  if (!loc) return undefined
  return itemParas(doc, loc.item)[loc.ord]?.node
}

/** what of the elements around a run is written again around it (a paragraph written again has nothing else of them) */
const AROUND = new Set([...WRAPPERS, 'hyperlink', 'ins', 'del', 'moveTo', 'moveFrom'])
const CHANGES = new Set(['ins', 'del', 'moveTo', 'moveFrom'])

/** for each run of a source paragraph, the elements of `AROUND` it lies in, outermost first */
const aroundCache = new WeakMap<RNode, Map<RNode, RNode[]>>()
function aroundRuns(p: RNode): Map<RNode, RNode[]> {
  let m = aroundCache.get(p)
  if (m) return m
  m = new Map()
  const parent = new Map<RNode, RNode>()
  walkOoxml(p, (c, par) => {
    parent.set(c, par)
    const l = local(c.q)
    if (RUN_LIKE.has(l)) {
      const chain: RNode[] = []
      for (let n: RNode | undefined = par; n && n !== p; n = parent.get(n)) if (AROUND.has(local(n.q))) chain.push(n)
      m!.set(c, chain.reverse())
    }
    return RUN_STOP.has(l)
  }, DOCX_UNDERSTOOD)
  aroundCache.set(p, m)
  return m
}

/** the opening of a wrapper element: its own properties come with it */
function wrapOpen(n: RNode): string {
  const l = local(n.q)
  const q = n.q
  if (l === 'sdt') {
    // (the order of the schema: what ends it comes before its content, though it says the look of its end mark)
    const before = [kidOf(n, 'sdtPr'), kidOf(n, 'sdtEndPr')].map((c) => (c ? serialize(c) : '')).join('')
    return `<${q}${n.a}>${before}<${prefixOf(q)}sdtContent>`
  }
  const pr = kidsOf(n).filter((c) => local(c.q) === 'smartTagPr' || local(c.q) === 'customXmlPr')
  return `<${q}${n.a}>${pr.map((c) => serialize(c)).join('')}`
}
function wrapClose(n: RNode): string {
  return local(n.q) === 'sdt' ? `</${prefixOf(n.q)}sdtContent></${n.q}>` : `</${n.q}>`
}

const runCache = new WeakMap<RNode, RNode[]>()
function runsOfPara(p: RNode): RNode[] {
  let runs = runCache.get(p)
  if (!runs) runCache.set(p, (runs = collectRunsRaw(p)))
  return runs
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
  // (a reference may come from a peer: the name of something every list has is not a run)
  const run = Number.isInteger(src[1]) ? runsOfPara(p)[src[1]] : undefined
  return run && src[2] !== undefined ? objectRun(run, src[2]) : run
}

/** whether control `n` is around paragraphs: its own, or those of a control that is all it holds */
const holdsParas = (n: RNode): boolean => kidsOf(kidOf(n, 'sdtContent')).some((c) => local(c.q) === 'p' || (local(c.q) === 'sdt' && holdsParas(c)))

/** the content controls around paragraphs of each paragraph asked about, outermost first (see `controlsLeft`) */
const holding = new WeakMap<DocxDocument, Map<number, RNode[]>>()
function controlsHolding(doc: DocxDocument, pid: number): RNode[] {
  let of = holding.get(doc)
  if (!of) holding.set(doc, (of = new Map()))
  let found = of.get(pid)
  if (found) return found
  found = []
  const at = doc.origLoc.get(pid)
  if (at && doc.items[at.item]?.includes('sdtContent')) {
    const nodes = parseItem(doc, at.item)
    const target = collectParasRaw(nodes)[at.ord]?.node
    const walk = (list: RChild[], around: RNode[]): boolean =>
      list.some((n) => {
        if (!isNode(n)) return false
        if (n === target) return !!(found = around)
        const holds = local(n.q) === 'sdt' && holdsParas(n)
        return walk(n.c, holds ? [...around, n] : around)
      })
    walk(nodes, [])
    for (const n of found) controlNames.set(n, `${pid}.${AROUND_TEXT}`)
  }
  of.set(pid, found)
  return found
}

/** the controls around paragraph `pid` of the file that are not around paragraph `from` */
function controlsLeft(doc: DocxDocument, pid: number, from: number): RNode[] {
  const around = controlsHolding(doc, pid)
  if (!around.length) return around
  const still = new Set(controlsHolding(doc, from).map(serialize))
  // (of one item: the same control is the same XML; a prompt is no text of its own)
  return around.filter((n) => !still.has(serialize(n)) && !isAsking(n))
}

const isAsking = (n: RNode): boolean => local(n.q) === 'sdt' && !!kidOf(kidOf(n, 'sdtPr'), 'showingPlcHdr')

/** for each item of the file, which of its paragraphs are in a content control that shows its prompt */
const askingCache = new WeakMap<DocxDocument, Map<number, Set<number>>>()
function askingParas(doc: DocxDocument, item: number): Set<number> {
  let m = askingCache.get(doc)
  if (!m) askingCache.set(doc, (m = new Map()))
  let ords = m.get(item)
  if (!ords) {
    m.set(item, (ords = new Set()))
    if (/showingPlcHdr/.test(doc.items[item] ?? '')) {
      const nodes = parseItem(doc, item)
      const held = new Set<RNode>()
      const visit = (list: RChild[], inside: boolean) => {
        for (const n of list) if (isNode(n)) local(n.q) === 'p' ? inside && held.add(n) : visit(n.c, inside || isAsking(n))
      }
      visit(nodes, false)
      collectParasRaw(nodes).forEach((loc, ord) => held.has(loc.node) && ords!.add(ord))
    }
  }
  return ords
}

/**
 * The runs of the file that are the prompt of a content control, and still are in `spec`: the control says it shows its
 * prompt, they are in the style of one (by its name: the id is not the same in every language), and the text is the one
 * it was, whatever pieces it is in. An answer has it another way.
 */
function promptRuns(doc: DocxDocument, spec: ParaSpec): Set<RNode> {
  const out = new Set<RNode>()
  const loc = doc.origLoc.get(spec.from)
  const p = loc && /showingPlcHdr/.test(doc.items[loc.item] ?? '') ? origPara(doc, spec.from) : undefined
  if (!p) return out
  const styled = (r: RNode) => {
    const style = kidOf(kidOf(r, 'rPr'), 'rStyle')
    const id = style && getAttr(style, 'val', true)
    return !!id && [id, doc.styles.nameOf(id)].some((n) => /^placeholder ?text$/i.test(n ?? ''))
  }
  const around = aroundRuns(p)
  const of = (r: RNode): RNode | undefined => around.get(r)?.find(isAsking) ?? (askingParas(doc, loc!.item).has(loc!.ord) ? p : undefined)
  const texts = new Map<RNode, { was: string; now: string }>()
  for (const r of runsOfPara(p)) {
    const n = of(r)
    if (n) texts.set(n, { was: (texts.get(n)?.was ?? '') + textIn(r), now: '' })
  }
  for (const run of spec.parts.flat() as SpecRun[]) {
    const r = 'obj' in run ? undefined : origRun(doc, run.src)
    const t = r && texts.get(of(r) ?? r)
    if (t) t.now += (run as { text: string }).text
  }
  for (const r of runsOfPara(p)) {
    const t = texts.get(of(r) ?? r)
    if (t && t.was === t.now && styled(r)) out.add(r)
  }
  return out
}

/**
 * A source run with one of its objects alone: the `k`-th (counted as the parser meets them), without the run's other
 * objects and without its text, which the model holds as runs of their own. A `k` past the objects is one of its texts
 * alone (one in a field's instruction, which the model holds no text of). No piece has the run's comment reference:
 * that is written with its range.
 */
function objectRun(run: RNode, k: number): RNode {
  const r = clone(run)
  const scope = scopes.get(run)
  if (scope) scopes.set(r, scope)
  let n = 0
  const texts: RNode[] = []
  r.c = r.c.filter((c) => {
    if (!isNode(c)) return true
    const l = local(c.q)
    if (RUN_TEXT.has(l)) {
      texts.push(c)
      return false
    }
    if (l === 'commentReference') return false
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
  // (no object is the `k`-th: what stayed is the run's properties and what it carries along)
  if (k >= n && texts[k - n]) r.c.push(texts[k - n])
  return r
}

// ---------------------------------------------------------------- generation

/** what hides text */
const HIDES = new Set(['vanish', 'specVanish', 'webHidden'])
/** of the properties of text, those that are no format: its language and direction, that it is hidden, tracked changes */
const KEPT_WHEN_CLEARED = new Set(['lang', 'rtl', 'cs', 'noProof', 'vanish', 'webHidden', 'specVanish', 'ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'oMath', 'mdMark'])
/** and those that stay on what is more than text (`RunSet.clear`): the look of a link, a note's mark raised, the font of an equation */
const KEPT_ON = { link: new Set(['rStyle', 'color', 'u']), note: new Set(['rStyle', 'vertAlign']), math: new Set(['rFonts']) }

/** what was set on text besides "Clear formatting" (which takes nothing off a prompt, see `promptRuns`) */
const besideClear = (set: RunSet): RunSet => Object.fromEntries(Object.entries(set).filter(([k, v]) => k !== 'clear' && v !== null))

/**
 * `applyRunSet` on text of the document. "Clear formatting" leaves what is more than a look there: the style of the mark
 * of a note (the text of one the writer chose too, and a reference to it), a style that hides text or shows it, which
 * would come or go with it, and the font of characters that have a place of their own in it (Wingdings, `text`)
 */
function formatRun(rPr: RNode, set: RunSet, W: string, styles: DocxDocument['styles'], text = '') {
  const style = set.clear ? kidOf(rPr, 'rStyle') : undefined
  const id = style && getAttr(style, 'val', true)
  const stays = !!id && (/^(foot|end)note reference$/i.test(styles.nameOf(id) ?? '') || styles.char(id).vanish !== undefined)
  const font = set.clear && set.font === null && /[\uF000-\uF0FF]/.test(text) ? kidOf(rPr, 'rFonts') : undefined
  applyRunSet(rPr, set, W)
  if (stays) setOrdered(rPr, style, 'rStyle', RPR_ORDER)
  if (font) setOrdered(rPr, font, 'rFonts', RPR_ORDER)
}

function applyRunSet(rPr: RNode, set: RunSet, W: string) {
  const val = W + 'val'
  const put = (l: string, node: RNode | undefined) => setOrdered(rPr, node, l, RPR_ORDER)
  if (set.clear) for (const x of [...kidsOf(rPr)]) if (!KEPT_WHEN_CLEARED.has(local(x.q)) && !(set.clear !== true && KEPT_ON[set.clear]?.has(local(x.q)))) put(local(x.q), undefined)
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
  if (set.caps !== undefined) toggle('caps', set.caps)
  if (set.smallCaps !== undefined) toggle('smallCaps', set.smallCaps)
  if (set.spacing !== undefined) put('spacing', set.spacing === null ? undefined : el(W + 'spacing', { [val]: String(Math.round(set.spacing * 20)) }))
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
  if (set.hl === 'none') {
    put('highlight', el(W + 'highlight', { [val]: 'none' }))
    put('shd', el(W + 'shd', { [val]: 'clear', [W + 'color']: 'auto', [W + 'fill']: 'auto' }))
  } else if ('hl' in set) {
    const name = set.hl ? HL_NAME[set.hl.toLowerCase()] : undefined
    const fill = officeHex(set.hl)
    if (!set.hl || (!name && !fill)) {
      put('highlight', undefined)
      put('shd', undefined)
    } else if (name) put('highlight', el(W + 'highlight', { [val]: name }))
    else {
      // (one of its own, or of its style, would hide the shading)
      put('highlight', el(W + 'highlight', { [val]: 'none' }))
      put('shd', el(W + 'shd', { [val]: 'clear', [W + 'color']: 'auto', [W + 'fill']: fill! }))
    }
  }
  if ('va' in set) put('vertAlign', set.va ? el(W + 'vertAlign', { [val]: set.va === 'sup' ? 'superscript' : set.va === 'sub' ? 'subscript' : 'baseline' }) : undefined)
}

/** of a run's own properties, what a link gave them (see `RunSet.link`); what the author set since (`set`) is applied after */
function dropLinkLook(rPr: RNode, set: RunSet, styleName: (id: string) => string | undefined) {
  const put = (l: string) => setOrdered(rPr, undefined, l, RPR_ORDER)
  const style = kidOf(rPr, 'rStyle')
  const id = style && getAttr(style, 'val', true)
  if (id && [id, styleName(id)].some((n) => /^(followed ?)?hyperlink$/i.test(n ?? ''))) put('rStyle')
  const color = kidOf(rPr, 'color')
  const u = kidOf(rPr, 'u')
  const look = { color: color && '#' + getAttr(color, 'val', true), u: u && getAttr(u, 'val', true) }
  // (colour and underline came together: with one of them set since, both are the author's)
  if (set.color === undefined && set.u === undefined && isLinkLook(look)) {
    put('color')
    put('u')
  }
}

/** the run style of a prompt: named so in every language of Word (its id is not always) */
function hasPromptStyle(rPr: RNode | undefined, styles: DocxDocument['styles']): boolean {
  const style = kidOf(rPr, 'rStyle')
  const id = style && getAttr(style, 'val', true)
  return !!id && [id, styles.nameOf(id)].some((n) => /^placeholder ?text$/i.test(n ?? ''))
}
function dropPromptStyle(rPr: RNode, styles: DocxDocument['styles']) {
  if (hasPromptStyle(rPr, styles)) removeKids(rPr, 'rStyle')
}

/**
 * A length of w:ind or w:spacing can be said a second way (in characters, in lines, "auto"), which counts before the
 * one in twips: the names of those attributes, by the length the editor sets.
 */
const SECOND_FORMS = {
  before: ['beforeLines', 'beforeAutospacing'],
  after: ['afterLines', 'afterAutospacing'],
  left: ['leftChars', 'startChars'],
  right: ['rightChars', 'endChars'],
  first: ['firstLineChars', 'hangingChars'],
} as const

/**
 * Takes the second forms of the length `key` off `node` (w:ind or w:spacing). `set`: it gets a length of its own, so a
 * second form of its styles (`style`) is switched off as well (0 in characters or lines, autospacing off).
 */
function oneForm(doc: DocxDocument, node: RNode, key: keyof typeof SECOND_FORMS, set: boolean, style: string | undefined, W: string) {
  const names: readonly string[] = SECOND_FORMS[key]
  for (const name of names) setAttr(node, W + name, undefined)
  if (set) for (const name of doc.styles.says(style, local(node.q), names)) setAttr(node, W + name, '0')
}

/**
 * Paragraph spacing attributes: a number sets one (pt; `line` counted as `rule` says: a multiple when 'auto'),
 * null removes it, undefined leaves it.
 */
function putSpacing(doc: DocxDocument, pPr: RNode, W: string, v: { before?: number | null; after?: number | null; line?: number | null }, style: string | undefined, rule: NonNullable<ParaStyle['lineRule']> = 'auto') {
  if (v.line === undefined && v.before === undefined && v.after === undefined) return
  const sp = clone(kidOf(pPr, 'spacing') ?? el(W + 'spacing'))
  const twips = (x: number | null) => (x === null ? undefined : String(Math.round(x * 20)))
  for (const k of ['before', 'after'] as const) {
    const x = v[k]
    if (x === undefined) continue
    setAttr(sp, W + k, twips(x))
    oneForm(doc, sp, k, x !== null, style, W)
  }
  if (v.line !== undefined) {
    setAttr(sp, W + 'line', v.line === null ? undefined : String(Math.round(v.line * (rule === 'auto' ? 240 : 20))))
    setAttr(sp, W + 'lineRule', v.line === null ? undefined : rule)
  }
  setOrdered(pPr, sp.a.trim() ? sp : undefined, 'spacing', PPR_ORDER)
}

/** `align` as the file says it, start and end of the line: see `mirrored` for that of a side of the page */
const jcEl = (W: string, align: NonNullable<ParaStyle['align']>) => el(W + 'jc', { [W + 'val']: align === 'justify' ? 'both' : align })

/** whether the paragraph with these properties is right-to-left, by itself, its list level or its style */
function rightToLeft(doc: DocxDocument, pPr: RNode): boolean {
  const own = kidOf(pPr, 'bidi')
  if (own) return !/^(0|false|off)$/.test(getAttr(own, 'val', true) ?? '')
  const style = doc.styles.para(readStyle(pPr))
  const numPr = kidOf(pPr, 'numPr')
  const [id, ilvl] = [kidOf(numPr, 'numId'), kidOf(numPr, 'ilvl')]
  const num = id ? { numId: getAttr(id, 'val', true)!, ilvl: Number((ilvl && getAttr(ilvl, 'val', true)) ?? 0) } : style.numPr
  return !!(num && doc.numbering.level(num.numId, num.ilvl)?.ps.bidi) || !!(style.ps.bidi ?? doc.styles.docPs.bidi)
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
export async function ensureStyle(doc: DocxDocument, kind: CanonStyle): Promise<{ id: string } & ReturnType<DocxDocument['styles']['told']>> {
  // the kind may come from a collaborator: one of the built-in styles, not any key of the table below
  if (!CANON_KINDS.includes(kind)) throw new Error('Unknown style')
  const have = doc.styles.canonical()[kind]
  if (have || kind === 'normal') return { id: have ?? '', ...doc.styles.told() }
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
  return { id, ...doc.styles.told() }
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
  const said = saidSpace(ps)
  return {
    b: !!rs.b, i: !!rs.i, u: rs.u ?? 'none', strike: !!rs.strike, color: rs.color ?? 'auto', sz: rs.sz ?? 10, font: rs.font ?? null,
    align: ps.align ?? 'left', line: ps.line ?? 1, lineRule: ps.lineRule === 'exact' || ps.lineRule === 'atLeast' ? ps.lineRule : undefined,
    before: said.before ?? 0, after: said.after ?? 0,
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
  const { before, after } = saidSpace(ps)
  if (before !== undefined) out.before = before
  if (after !== undefined) out.after = after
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
  if (!rel || !x || !root || !node) return { ...styles.told(), changed: [], undo: {}, missing: true }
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
  const basedOn = kidOf(node, 'basedOn')
  const base = basedOn && getAttr(basedOn, 'val', true)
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
    else if (k === 'line' || k === 'before' || k === 'after') putSpacing(doc, pPr, W, { [k]: keep ? look[k] : null }, base, look.lineRule ?? 'auto')
    else {
      ;(set as Record<string, unknown>)[k] = keep ? look[k] : null
      if (keep && lookValue(k, first) === want) back.push(k)
    }
  }
  if (!Object.keys(undo).length) return { ...styles.told(), changed: [], undo }
  applyRunSet(rPr, set, W)
  const origRPr = kidOf(orig.raw, 'rPr')
  for (const k of back) for (const l of RUN_ELS[k]) setOrdered(rPr, kidOf(origRPr, l) && clone(kidOf(origRPr, l)!), l, RPR_ORDER)
  setOrdered(node, kidsOf(pPr).length ? pPr : undefined, 'pPr', STYLE_ORDER)
  setOrdered(node, kidsOf(rPr).length ? rPr : undefined, 'rPr', STYLE_ORDER)
  doc.pkg.setPart(rel.target, serialize(nodes))
  styles.add(parseStyle(serialize(node), W))
  doc.markEdited()
  return { ...styles.told(), changed: styles.family(id), undo, headers: await doc.headers() }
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
  fillLevels(abs, W)
  const out = serialize(nodes)
  doc.pkg.setPart(path, out)
  doc.numbering = new Numbering(parseXml(out), doc.theme)
}

/** gives the definition `abs` the levels it does not have, see `ensureLevel` */
function fillLevels(abs: RNode, W: string) {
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
}

/** the kinds of number a pasted list can have */
const NUMBER_KINDS = new Set(['decimal', 'decimalZero', 'lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman'])

/**
 * Gives `num`, a list being made in `root`, these kinds of number at these levels, and the definition of the lists
 * pasted with it (`apart`): lists of one definition count together.
 */
function dressList(doc: DocxDocument, root: RNode, W: string, num: RNode, of: string, fmts: (readonly [level: number, fmt: string])[], apart: number | undefined) {
  const val = W + 'val'
  const at = (n: RNode) => Number(getAttr(n, W + 'ilvl') ?? 0)
  const idOf = (a: RNode) => getAttr(a, W + 'abstractNumId')
  // (the one that holds the levels, for a list that follows a list style)
  const from = doc.numbering.abstractOf(of)
  const all = kidsOf(root, 'abstractNum')
  const definition = all.find((a) => idOf(a) === from)
  if (!definition) return
  for (const [l, fmt] of fmts) {
    let over = kidsOf(num, 'lvlOverride').find((o) => at(o) === l)
    const level = over && kidOf(over, 'lvl') ? kidOf(over, 'lvl') : kidsOf(definition, 'lvl').find((x) => at(x) === l)
    if (!level) continue
    if (!over) {
      over = el(W + 'lvlOverride', { [W + 'ilvl']: String(l) })
      const after = num.c.findIndex((c) => isNode(c) && local(c.q) === 'lvlOverride' && at(c) > l)
      num.c.splice(after < 0 ? num.c.length : after, 0, over)
    }
    const own = clone(level)
    // (Word writes `001, 002, …` as a choice of two formats, in an `mc:AlternateContent`)
    own.c = own.c.filter((c) => !(isNode(c) && local(c.q) === 'AlternateContent' && c.c.some((x) => isNode(x) && kidOf(x, 'numFmt'))))
    const kind = kidOf(own, 'numFmt')
    if (kind) {
      setAttr(kind, val, fmt)
      setAttr(kind, W + 'format', undefined)
    }
    else own.c.splice(own.c.findIndex((c) => isNode(c) && local(c.q) === 'start') + 1, 0, el(W + 'numFmt', { [val]: fmt }))
    removeKids(own, (x) => x === 'isLgl' || x === 'pStyle')
    removeKids(over, 'lvl')
    over.c.push(own)
    over.self = false
  }
  if (apart === undefined || !Number.isSafeInteger(apart)) return
  const key = `${apart}:${from}`
  let id = doc.apart.get(key)
  if (id === undefined) {
    // (the ids after the last are for the lists `ensureList` makes)
    id = String(Math.max(...all.map((a) => Number(idOf(a)) || 0)) + (doc.apart.size ? 1 : 3))
    const own = clone(definition)
    setAttr(own, W + 'abstractNumId', id)
    // (what names a definition names that one: Word takes a second one with the same `nsid` for it)
    removeKids(own, (x) => x === 'nsid' || x === 'tmpl' || x === 'name' || x === 'styleLink')
    for (const l of kidsOf(own, 'lvl')) removeKids(l, 'pStyle')
    // (all of them: which ones the definition has by now is another in each copy of a room)
    fillLevels(own, W)
    root.c.splice(root.c.lastIndexOf(all[all.length - 1]) + 1, 0, own)
    doc.apart.set(key, id)
  }
  setAttr(kidOf(num, 'abstractNumId')!, val, id)
}

/**
 * The list the items of `numId` are in after a "Restart at 1" (`restart`), which starts at 1 on the level that was asked
 * for. It has the same definition, so the levels above that one count on. Made once for all its items. A list that was
 * pasted may start at another number, have another kind of number, and have a definition of its own (`ParaDirty.restart`).
 */
async function restartedList(doc: DocxDocument, numId: string, restart: Restart): Promise<string> {
  const key = restartKey(restart, numId)
  if (!doc.restarted.has(key)) await restartLists(doc, numId, [restart])
  return doc.restarted.get(key) ?? numId
}
type Restart = NonNullable<ParaDirty['restart']>
const restartKey = (restart: Restart, numId: string) => `${restart.id}:${restart.lvl}:${numId}`

/** the lists the paragraphs of a paste go into, made at once: for each on its own, the numbering was read and written again */
async function pastedLists(doc: DocxDocument, specs: ParaSpec[]) {
  for (const kind of ['number', 'bullet'] as const) {
    const lists = new Map(specs.flatMap(({ pd }) => (pd?.list === kind && isRestart(pd.restart) && pd.restart.apart !== undefined ? [[pd.restart.id, pd.restart] as const] : [])))
    if (lists.size > 1) await restartLists(doc, await ensureList(doc, kind), [...lists.values()])
  }
}

/** makes those of the lists of `restarts` that are not there yet, see `restartedList` */
async function restartLists(doc: DocxDocument, numId: string, restarts: Restart[]) {
  restarts = restarts.filter((r) => !doc.restarted.has(restartKey(r, numId)))
  if (!restarts.length) return
  const kinds = (r: Restart) => LEVELS.flatMap((l) => (NUMBER_KINDS.has(r.fmts?.[l] ?? '') ? [[l, r.fmts![l]] as const] : []))
  for (const l of new Set(restarts.flatMap((r) => kinds(r).map(([l]) => l)))) await ensureLevel(doc, numId, l)
  const path = relOfType(doc.rels, 'numbering')?.target
  if (!path || !doc.pkg.has(path)) return
  const nodes = parseRaw(await doc.pkg.text(path))
  const root = rootEl(nodes)
  const W = root ? prefixOf(root.q) : ''
  const nums = kidsOf(root, 'num')
  const of = nums.find((n) => getAttr(n, W + 'numId') === numId)
  if (!root || !of) return
  // (the ids after the last are for the lists `ensureList` makes)
  let last = Math.max(...nums.map((n) => Number(getAttr(n, W + 'numId')) || 0)) + (doc.restarted.size ? 0 : 2)
  const level = (n: RNode) => Number(getAttr(n, W + 'ilvl') ?? 0)
  const made = restarts.map((restart) => {
    const ilvl = restart.lvl
    const next = clone(of)
    setAttr(next, W + 'numId', String(++last))
    // (Word knows a list by it: a second one with the same is taken for a copy)
    setAttr(next, 'w16cid:durableId', undefined)
    let own = kidsOf(next, 'lvlOverride').find((n) => level(n) === ilvl)
    if (!own) {
      own = el(W + 'lvlOverride', { [W + 'ilvl']: String(ilvl) })
      const after = next.c.findIndex((c) => isNode(c) && local(c.q) === 'lvlOverride' && level(c) > ilvl)
      next.c.splice(after < 0 ? next.c.length : after, 0, own)
    }
    // (a start the list had for a level above is not said again: that level goes on)
    for (const o of kidsOf(next, 'lvlOverride')) if (level(o) <= ilvl) removeKids(o, 'startOverride')
    next.c = next.c.filter((c) => c === own || !isNode(c) || local(c.q) !== 'lvlOverride' || kidsOf(c).length > 0)
    own.c.unshift(el(W + 'startOverride', { [W + 'val']: String(isCount(restart.start) ? Math.min(restart.start, 32767) : 1) }))
    own.self = next.self = false
    const fmts = kinds(restart)
    if (fmts.length || restart.apart !== undefined) dressList(doc, root, W, next, numId, fmts, restart.apart)
    doc.restarted.set(restartKey(restart, numId), String(last))
    return next
  })
  root.c.splice(root.c.lastIndexOf(nums[nums.length - 1]) + 1, 0, ...made)
  const out = serialize(nodes)
  doc.pkg.setPart(path, out)
  doc.numbering = new Numbering(parseXml(out), doc.theme)
}

const isCount = (n: unknown): n is number => Number.isSafeInteger(n) && (n as number) >= 0
const LEVELS = [0, 1, 2, 3, 4, 5, 6, 7, 8]
/** (it may come from a peer: checked) */
const isRestart = (r: ParaDirty['restart']): r is Restart => !!r && Number.isSafeInteger(r.id) && LEVELS.includes(r.lvl)

/** whether a paragraph's changes may reach the list it is in (nearly every paragraph made by an Enter says it has no page break) */
const mayList = (x: ParaSpec) => !!x.pd && Object.keys(x.pd).some((k) => k !== 'pageBreak' && k !== 'mark')

async function applyParaDirty(doc: DocxDocument, pPr: RNode, pd: ParaDirty, W: string) {
  const val = W + 'val'
  const put = (l: string, node: RNode | undefined) => setOrdered(pPr, node, l, PPR_ORDER)
  if (pd.style !== undefined) put('pStyle', pd.style && pd.style !== doc.styles.defaultPara ? el(W + 'pStyle', { [val]: pd.style }) : undefined)
  if (typeof pd.bidi === 'boolean') put('bidi', el(W + 'bidi', pd.bidi ? {} : { [val]: '0' }))
  // (the side of the page that was asked for)
  if (pd.align !== undefined) put('jc', pd.align ? jcEl(W, mirrored(pd.align, rightToLeft(doc, pPr))) : undefined)
  putSpacing(doc, pPr, W, pd, readStyle(pPr) ?? doc.styles.defaultPara, pd.lineRule === 'exact' || pd.lineRule === 'atLeast' ? pd.lineRule : 'auto')
  if (pd.pageBreak !== undefined) {
    // (turned off in so many words only where the style would turn it on)
    const off = pd.pageBreak === false && doc.styles.para(readStyle(pPr)).ps.pageBreakBefore
    put('pageBreakBefore', pd.pageBreak ? el(W + 'pageBreakBefore') : off ? el(W + 'pageBreakBefore', { [val]: '0' }) : undefined)
  }
  if (pd.indL !== undefined || pd.indR !== undefined || pd.indFirst !== undefined) {
    const ind = clone(kidOf(pPr, 'ind') ?? el(W + 'ind'))
    const style = readStyle(pPr) ?? doc.styles.defaultPara
    const twips = (pt: number) => String(Math.round(pt * 20))
    if (pd.indL !== undefined) {
      setAttr(ind, W + 'start', undefined)
      oneForm(doc, ind, 'left', true, style, W)
      setAttr(ind, W + 'left', twips(pd.indL))
    }
    if (pd.indR !== undefined) {
      setAttr(ind, W + 'end', undefined)
      oneForm(doc, ind, 'right', true, style, W)
      setAttr(ind, W + 'right', twips(pd.indR))
    }
    if (pd.indFirst !== undefined) {
      // (one of the two only: a hanging indent beside it would count; none is a first line of 0, over that of a style)
      const hangs = pd.indFirst < 0
      setAttr(ind, W + (hangs ? 'firstLine' : 'hanging'), undefined)
      oneForm(doc, ind, 'first', true, style, W)
      setAttr(ind, W + (hangs ? 'hanging' : 'firstLine'), twips(Math.abs(pd.indFirst)))
    }
    put('ind', ind)
  }
  const styleNum = doc.styles.para(readStyle(pPr)).numPr
  const numPr = (numId: string, ilvl: number) =>
    el(W + 'numPr', {}, [el(W + 'ilvl', { [val]: String(ilvl) }), el(W + 'numId', { [val]: numId })])
  if (pd.list === 'none') put('numPr', styleNum ? numPr('0', 0) : undefined)
  else if (pd.list) {
    const numId = await ensureList(doc, pd.list)
    // (an item pasted on a deeper level, or moved there after it was made)
    if (pd.ilvl) await ensureLevel(doc, numId, pd.ilvl)
    put('numPr', numPr(numId, pd.ilvl ?? 0))
  }
  else if (pd.ilvl !== undefined) {
    const cur = kidOf(pPr, 'numPr')
    const numId = (cur && attrOf(kidOf(cur, 'numId'), val)) ?? styleNum?.numId
    if (numId && numId !== '0') {
      if (pd.ilvl > 0) await ensureLevel(doc, numId, pd.ilvl)
      put('numPr', numPr(numId, pd.ilvl))
    }
  }
  if (isRestart(pd.restart)) {
    const cur = kidOf(pPr, 'numPr')
    const numId = (cur && attrOf(kidOf(cur, 'numId'), val)) ?? styleNum?.numId
    const ilvl = Number((cur && attrOf(kidOf(cur, 'ilvl'), val)) ?? styleNum?.ilvl ?? 0)
    if (numId && numId !== '0') {
      const own = await restartedList(doc, numId, pd.restart)
      // (its definition may have been made for an item of a level above)
      if (ilvl && pd.restart.apart !== undefined) await ensureLevel(doc, own, ilvl)
      put('numPr', numPr(own, ilvl))
    }
  }
}

function attrOf(n: RNode | undefined, q: string): string | undefined {
  if (!n) return undefined
  const m = new RegExp(`(?:^|\\s)${q.replace(':', '\\:')}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(n.a)
  return m?.[1] ?? m?.[2]
}

function readStyle(pPr: RNode): string | undefined {
  const ps = kidOf(pPr, 'pStyle')
  const m = ps && /=\s*(?:"([^"]*)"|'([^']*)')/.exec(ps.a)
  return m ? (m[1] ?? m[2]) : undefined
}

/** deleted text: w:delText instead of w:t */
function delTextXml(text: string, W: string): string {
  return textContentXml(text, W)
    .replace(new RegExp(`<${W}t([ >])`, 'g'), `<${W}delText$1`)
    .replace(new RegExp(`</${W}t>`, 'g'), `</${W}delText>`)
}

/** the w:id of the file a change keeps, when it may (see `changeId`) */
const ownTrackId = (id: string | undefined, ids: TrackIds) => (ids.keep && id !== undefined && /^\d{1,9}$/.test(id) ? id : undefined)

/**
 * The w:id a tracked change is written with. It keeps the one the file gave it (a review tool, a macro or a diff tells
 * changes apart by it); a fresh one is made when it cannot: the id was used already (a change split by editing is two
 * elements, and one id must not stand for both), came from another paragraph (a copy), or is not a number. A fresh id
 * is a placeholder (`tc:`): the save numbers the changes by where they stand in the document (`numberChanges`), not
 * by how many times their paragraphs were written, which is not the same on two copies of the document.
 */
function changeId(id: string | undefined, ids: TrackIds): string {
  const own = ownTrackId(id, ids)
  const out = own !== undefined && !ids.used.has(own) ? own : `${TRACK_SLOT}${ids.used.size}${id === undefined ? '' : `:${id}`}`
  ids.used.add(out)
  return out
}

const ID_ATTR = /(?:^|\s)((?:[\w.-]+:)?id)\s*=/
/** `n` (a tracked change) with `id` for its w:id */
function putChangeId(n: RNode, id: string, W: string) {
  setAttr(n, ID_ATTR.exec(n.a)?.[1] ?? `${W}id`, id)
}

/** the namespace of the UTC time of a tracked change ([MS-DOCX] 2.12.2.1), and that attribute as it is written here */
const W16DU_NS = 'http://schemas.microsoft.com/office/word/2023/wordml/word16du'
const UTC_ATTR = 'w16du:dateUtc'

const changeTag = (tc: TrackMark) => (tc.k === 'ins' ? (tc.mv ? 'moveTo' : 'ins') : tc.mv ? 'moveFrom' : 'del')
const changeAttr = (n: RNode, name: string) => getAttr(n, name, true)
/** whether the element `n` of the file is the change `tc` (its UTC time is that of its date, said again: an edit made by an older version does not say it) */
const isChange = (n: RNode, tc: TrackMark) => local(n.q) === changeTag(tc) && changeAttr(n, 'id') === tc.id && changeAttr(n, 'author') === tc.author && changeAttr(n, 'date') === tc.date
/** what a change is, for runs next to each other to stand in one element: its kind, author, time, the file's id */
const changeKey = (tag: string, author: string | undefined, date: string | undefined, utc: string | undefined, id: string | undefined): string => JSON.stringify([tag, author, date, utc, id])
/** all a mark of the model says */
const markKey = (tc: TrackMark | undefined): string => (tc ? JSON.stringify([tc.k, tc.id, tc.author, tc.date, !!tc.mv, tc.ins && markKey(tc.ins)]) : '')

/**
 * A pattern for the tags of XML as written: `tag` (one capture group and on) is not met in a comment, a CDATA section or
 * a processing instruction, and as it begins with `<`, not in a text or an attribute either. What a save numbers or takes
 * out is found by its element, never by how it is spelled, which a text of the file may spell too.
 */
const inTags = (tag: string) => new RegExp(`<!--[^]*?-->|<!\\[CDATA\\[[^]*?\\]\\]>|<\\?[^]*?\\?>|${tag}`, 'g')

/** the elements of a tracked change that have a w:id: of runs and paragraphs, of their properties, of tables */
const CHANGE_ELEMENTS = 'ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|numberingChange|cellIns|cellDel|cellMerge|tcPrChange|trPrChange|tblPrChange|tblPrExChange|tblGridChange'
/** the start of a change element up to its w:id, where that is a placeholder (see `TRACK_SLOT`); however its attributes are quoted */
const TRACKED_ID = inTags(`(<(?:[\\w.-]+:)?(?:${CHANGE_ELEMENTS})(?:\\s+[\\w.:-]+\\s*=\\s*(?:"[^"]*"|'[^']*'))*?\\s+(?:[\\w.-]+:)?id=")${TRACK_SLOT}\\d+(?::[^"]*)?(?=")`)

/**
 * The tracked changes written with a placeholder id numbered in the order they stand in `xml`, from `base` (above the
 * file's own ids): the same document is numbered the same, however its paragraphs came to be written.
 */
export function numberChanges(xml: string, base: number): string {
  let n = base
  return xml.replace(TRACKED_ID, (all: string, head?: string) => (head ? `${head}${n++}` : all))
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
  node?: RNode
  /** a comment range with nothing in it, as it is written */
  xml?: string
  start: boolean
  /** the kind and id of a range, the same at its start and its end */
  key?: string
}

/** per document: the paragraphs of the file each generated one has text or marks of */
const madeOf = new WeakMap<DocxDocument, Map<number, Set<number>>>()

function noteMade(doc: DocxDocument, spec: ParaSpec) {
  const has = spec.orig ?? (spec.pid === spec.from ? [spec.from] : [])
  const of = new Set([...has.flatMap((c) => carriedPid(c) ?? []), ...carriedFrom(spec.parts.flat()).map((s) => s[0])])
  ;(madeOf.get(doc) ?? madeOf.set(doc, new Map()).get(doc)!).set(spec.pid, of)
}

/**
 * The points between the runs of the source paragraphs of `spec` (bookmarks, permission ranges, move ranges, and comment
 * ranges with nothing in them: the others come from the runs' own marks), to write back where they stood. A point stays between the source runs it was
 * between: `before(src)` gives those that stood before the run `src` is a part of, once, as the runs are written; text
 * edited around a bookmark moves with it, and `Pre <bookmarkStart/>marked<bookmarkEnd/> post` does not become a
 * bookmark of the whole paragraph (a REF field to it would then show all of it).
 */
function pointMarks(doc: DocxDocument, spec: ParaSpec) {
  const queues: { pid: number; list: PointMark[]; i: number; runs: number; ended: Set<string>; met?: boolean }[] = []
  const has = spec.orig ?? (spec.pid === spec.from ? [spec.from] : [])
  for (const pid of carriedInOrder(has, carriedFrom(spec.parts.flat()))) {
    const op = origPara(doc, pid)
    if (!op) continue
    const list: PointMark[] = []
    let runs = 0
    /** those of them that are content of a range */
    let covered = 0
    /** the comment ranges open here, by thread: where each started */
    const open = new Map<string, number>()
    const marked = new Set<string>()
    const point = (id: string, q: string) => list.push({ at: runs, xml: markStart(prefixOf(q), id) + markEnd(prefixOf(q), id), start: true })
    const threadOf = (c: RNode) => doc.comments.rootOfNum(getAttr(c, prefixOf(c.q) + 'id'))
    /** the paragraphs of a range the file has nothing in: marks of paragraphs alone, runs of nothing; undefined: it has */
    const overNothing = (id: string) => {
      const on = doc.cmParas.get(id)
      return on?.some((x) => doc.cmFile.get(x)?.text?.includes(id)) ? undefined : on
    }
    /** a paragraph of nothing but comment references: a comment without a range then has no text to cover */
    const bare = runsOfPara(op).every((r) => local(r.q) === 'r' && kidsOf(r).every((c) => local(c.q) === 'rPr' || local(c.q) === 'commentReference'))
    // also those inside a link, a content control or a tracked insertion
    walkOoxml(op, (c) => {
      const l = local(c.q)
      if (l === 'commentRangeStart' || l === 'commentRangeEnd') {
        const id = threadOf(c)
        if (id === undefined) return true
        marked.add(id)
        // (nothing between its start and here: no run says it is covered, so it stands as a point)
        // (one that ends in a later paragraph is a point at both its ends: saved, it goes from the first to the last)
        const none = overNothing(id)
        if (none && none.length > 1) point(id, c.q)
        else if (l === 'commentRangeStart') open.set(id, covered)
        else if (open.get(id) === covered || (none && open.has(id))) point(id, c.q)
        return true
      }
      if (l === 'r' && bare)
        for (const ref of kidsOf(c, 'commentReference')) {
          const id = threadOf(ref)
          if (id !== undefined && !marked.has(id)) point(id, ref.q)
        }
      // (the run of a range's reference is no content of it)
      if (RUN_LIKE.has(l) && !(l === 'r' && kidOf(c, 'commentReference') && kidsOf(c).every((x) => local(x.q) === 'rPr' || local(x.q) === 'commentReference'))) covered++
      if (RUN_LIKE.has(l)) runs++
      else if (START_MARKS.has(l) || END_MARKS.has(l)) list.push({ at: runs, node: c, start: START_MARKS.has(l), key: `${l.replace(/(Start|End)$/, '')} ${getAttr(c, prefixOf(c.q) + 'id')}` })
      return RUN_STOP.has(l)
    }, DOCX_UNDERSTOOD)
    // (one without any too: what stood before its text is of the paragraph joined before it)
    const mine = carriedMarks(list, has.filter((c) => carriedPid(c) === pid))
    if (mine.length || queues.length) queues.push({ pid, list: mine, i: 0, runs, ended: new Set(mine.flatMap((m) => (!m.start && m.key ? [m.key] : []))) })
  }
  const xmlOf = (m: PointMark, to: Scope) => m.xml ?? serialize(moved(m.node!, scopeOf(doc, m.node!), to))
  return {
    /** the points before the run `src`: those of its paragraph up to it, and everything of the paragraphs that come before it (`to`: where they are written) */
    before(src: SrcRef | undefined, to: Scope): string {
      const at = src ? queues.findIndex((q) => q.pid === src[0]) : -1
      if (!src || at < 0) return ''
      let out = ''
      for (let k = 0; k <= at; k++) {
        const q = queues[k]
        while (q.i < q.list.length && (k < at || q.list[q.i].at <= src[1])) out += xmlOf(q.list[q.i++], to)
      }
      queues[at].met = true
      return out
    },
    rest(to: Scope): { starts: string; ends: string } {
      let starts = ''
      let ends = ''
      for (const q of queues)
        for (; q.i < q.list.length; q.i++) {
          const m = q.list[q.i]
          // (a bookmark that goes on in the next paragraph, its text in this one deleted: behind the text before it)
          const on = q.met && m.key?.startsWith('bookmark ') && !q.ended.has(m.key)
          if (m.start && m.at < q.runs && !on) starts += xmlOf(m, to)
          else ends += xmlOf(m, to)
        }
      return { starts, ends }
    },
  }
}

/** an element written around runs: a wrapper the model does not hold, the run's link, a tracked change it is in */
type Around =
  | { k: 'wrap'; node: RNode }
  /** `node`: the w:hyperlink of the file, when the run comes from one that is still the link it was (not retargeted) */
  | { k: 'link'; lk: string; node?: RNode }
  /** `node`: the element of the file; `tc`: a change that has none there */
  | { k: 'tc'; key: string; node?: RNode; tc?: TrackMark }

/** whether the next run, in `b`, goes on in the element `a` that is open */
function goesOn(a: Around, b: Around): boolean {
  if (a.k === 'wrap') return b.k === 'wrap' && a.node === b.node
  if (a.k === 'tc') return b.k === 'tc' && a.key === b.key
  // (a run with no source element, typed at the end of a link's text, goes on in the link that is open)
  return b.k === 'link' && a.lk === b.lk && (!a.node || !b.node || a.node === b.node)
}

/** the link a w:hyperlink of the file is, as the model names it */
function linkKey(hl: RNode): string | undefined {
  const rid = getAttr(hl, 'r:id')
  const anchor = getAttr(hl, prefixOf(hl.q) + 'anchor')
  return rid ? 'r:' + rid : anchor ? 'a:' + anchor : undefined
}
function innerLink(nodes: RNode[]): RNode | undefined {
  for (let i = nodes.length - 1; i >= 0; i--) if (local(nodes[i].q) === 'hyperlink') return nodes[i]
  return undefined
}

/** the mark the parser gives a run that stands in `nodes` */
function markOf(nodes: RNode[]): TrackMark | undefined {
  let tc: TrackMark | undefined
  for (const n of nodes) {
    const tag = local(n.q)
    if (!CHANGES.has(tag)) continue
    const id = changeAttr(n, 'id')
    const prev: TrackMark | undefined = tc
    tc = {
      k: tag === 'ins' || tag === 'moveTo' ? 'ins' : 'del',
      id: markId(id),
      author: changeAttr(n, 'author'),
      date: changeAttr(n, 'date'),
      ...(changeAttr(n, 'dateUtc') ? { utc: changeAttr(n, 'dateUtc') } : {}),
      ...(tag === 'moveTo' || tag === 'moveFrom' ? { mv: true } : {}),
    }
    if (tc.k === 'del' && prev?.k === 'ins') tc.ins = prev
  }
  return tc
}

/**
 * What a run is written in, outermost first: the elements of the file it stood in (`nodes`), in their order, with its
 * link and its tracked change as the model has them now. The wrappers stay. The file's w:hyperlink stays where it is
 * still the run's link. Where the run's mark is the one `nodes` give it, their change elements stay as they are (more
 * than a mark can say, too); else each change of the mark takes its element there, and one that has none there is
 * innermost, as is a link that is new.
 */
function aroundOf(nodes: RNode[], lk: string | undefined, tc: TrackMark | undefined, ids: TrackIds): Around[] {
  const same = markKey(markOf(nodes)) === markKey(tc)
  const marks = tc ? (tc.ins ? [tc.ins, tc] : [tc]) : []
  const found = new Map<RNode, TrackMark>()
  const missing: TrackMark[] = []
  if (!same)
    for (const m of marks) {
      const n = nodes.find((x) => !found.has(x) && isChange(x, m))
      if (n) found.set(n, m)
      else missing.push(m)
    }
  const hl = lk ? innerLink(nodes) : undefined
  const link = hl && linkKey(hl) === lk ? hl : undefined
  const out: Around[] = []
  for (const n of nodes) {
    const tag = local(n.q)
    if (WRAPPERS.has(tag)) out.push({ k: 'wrap', node: n })
    else if (tag === 'hyperlink') {
      if (n === link) out.push({ k: 'link', lk: lk!, node: n })
    } else if (same || found.has(n))
      out.push({ k: 'tc', key: changeKey(tag, changeAttr(n, 'author'), changeAttr(n, 'date'), changeAttr(n, 'dateUtc') || undefined, ownTrackId(changeAttr(n, 'id'), ids)), node: n })
  }
  // (a link a field makes is the field's marks around the run, no element)
  if (lk && !link && !lk.startsWith('f:')) {
    const at = out.findIndex((a) => a.k === 'tc')
    out.splice(at < 0 ? out.length : at, 0, { k: 'link', lk })
  }
  for (const m of missing) {
    // (the insertion a deletion is of goes around the deletion)
    const inner = m === tc?.ins ? out.findIndex((a) => a.k === 'tc' && !!a.node && found.get(a.node) === tc) : -1
    out.splice(inner < 0 ? out.length : inner, 0, { k: 'tc', key: changeKey(changeTag(m), m.author, m.date, m.utc, ownTrackId(m.id, ids)), tc: m })
  }
  return out
}

const layerKey = (a: Exclude<Around, { k: 'wrap' }>): string => (a.k === 'link' ? 'l' + a.lk : 'c' + a.key)

/**
 * For each wrapper, the links and changes around it that all of its runs are in. A wrapper is one element (a content
 * control has an id): what only some of its runs are in goes inside it (`arrange`), or it would be cut in two.
 */
function outsideWraps(chains: Around[][]): Map<RNode, Set<string>> {
  const out = new Map<RNode, Set<string>>()
  for (const chain of chains) {
    const keys = new Set<string>()
    for (const a of chain) {
      if (a.k !== 'wrap') {
        keys.add(layerKey(a))
        continue
      }
      const all = out.get(a.node)
      if (!all) out.set(a.node, new Set(keys))
      else for (const key of all) if (!keys.has(key)) all.delete(key)
    }
  }
  return out
}

/**
 * What the format does not let an element hold directly, whatever a file it was read from held: a tracked change at run
 * level holds runs, content controls, smart tags and custom XML, not a hyperlink or a simple field (those hold
 * changes), and no hyperlink holds another.
 */
const NOT_IN: Record<string, ReadonlySet<string>> = { hyperlink: new Set([...CHANGES, 'hyperlink']), fldSimple: CHANGES }
const mayHold = (parent: string, child: string): boolean => !NOT_IN[child]?.has(parent)

/** the name of the element `a` is written as */
const elementOf = (a: Around): string => (a.k === 'link' ? 'hyperlink' : a.node ? local(a.node.q) : changeTag((a as Extract<Around, { k: 'tc' }>).tc!))

/**
 * `chain` in an order the format allows. Only for a chain that is not the file's own: that one stands as the file has
 * it. A link goes around the changes it may not be in; no change is around a wrapper the link may not be in.
 */
function allowed(chain: Around[]): Around[] {
  const out: Around[] = []
  for (const a of chain) {
    let at = out.length
    while (at && !mayHold(elementOf(out[at - 1]), elementOf(a))) at--
    out.splice(at, 0, a)
  }
  return out
}

/** whether text written in `chain` is deleted text to the file (`w:delText`): it is in a `w:del`. Where moved text was, it is `w:t` */
const deletes = (chain: Around[]): boolean => chain.some((a) => a.k === 'tc' && elementOf(a) === 'del')
/** whether text written in `chain` is no more in the document: deleted, or where moved text was. It looks as it did */
const gone = (chain: Around[]): boolean => chain.some((a) => a.k === 'tc' && /^(del|moveFrom)$/.test(elementOf(a)))

/** the changes all of a simple field's content is in, one inside the other: as if they stood around it */
function changesInside(fld: RNode): RNode[] {
  const out: RNode[] = []
  for (let n = fld; ; ) {
    const kids = kidsOf(n).filter((c) => local(c.q) !== 'proofErr')
    if (kids.length !== 1 || !CHANGES.has(local(kids[0].q))) return out
    out.push((n = kids[0]))
  }
}
const holdsChange = (n: RNode): boolean => kidsOf(n).some((c) => CHANGES.has(local(c.q)) || holdsChange(c))

/** `chain` with what is not around a wrapper for all of its runs moved inside it (see `outsideWraps`) */
function arrange(chain: Around[], outer: Map<RNode, Set<string>>): Around[] {
  const out: Around[] = []
  let pending: Exclude<Around, { k: 'wrap' }>[] = []
  for (const a of chain) {
    if (a.k !== 'wrap') {
      pending.push(a)
      continue
    }
    const all = outer.get(a.node)
    const rest: typeof pending = []
    for (const x of pending) (all?.has(layerKey(x)) ? out : rest).push(x)
    pending = rest
    out.push(a)
  }
  return out.concat(pending)
}

/** a complex field that begins and ends in one paragraph: its runs, and the places of its marks in the first and the last */
interface FieldRuns {
  from: number
  to: number
  begin: number
  end: number
  instr: string
  /** it holds nothing but its marks, its instruction and the text of its result: nothing the model holds apart from it */
  plain: boolean
}

/** what the result of a page field may hold to be written from its runs: the model holds nothing of it apart from the field */
const FIELD_RESULT = new Set(['rPr', 't', 'delText', 'tab', 'lastRenderedPageBreak'])

/** the complex fields of a paragraph of the file, by the run the model names each by (`separate`, else `end`); null: two have it */
const fieldCache = new WeakMap<RNode, Map<number, FieldRuns | null>>()
function fieldsOf(p: RNode): Map<number, FieldRuns | null> {
  let out = fieldCache.get(p)
  if (out) return out
  out = new Map()
  const open: (Omit<FieldRuns, 'to' | 'end' | 'plain'> & { gone: string; sep?: number; other: number })[] = []
  /** how much was met so far that a field written from its runs may not hold */
  let other = 0
  for (const [k, r] of runsOfPara(p).entries()) {
    if (local(r.q) !== 'r') {
      other++
      continue
    }
    for (const [i, c] of r.c.entries()) {
      if (!isNode(c)) continue
      const tag = local(c.q)
      const f = open[open.length - 1]
      if (tag === 'fldChar') {
        const type = getAttr(c, 'fldCharType', true)
        if (type === 'begin') {
          if (f) other++
          open.push({ from: k, begin: i, instr: '', gone: '', other })
        } else if (type === 'separate' && f) f.sep = k
        else if (type === 'end' && f) {
          open.pop()
          const at = f.sep ?? k
          out.set(at, out.has(at) ? null : { from: f.from, to: k, begin: f.begin, end: i, instr: f.instr.trim() ? f.instr : f.gone, plain: f.other === other })
        }
      } else if (tag === 'instrText' || tag === 'delInstrText') {
        if (f && f.sep === undefined) f[tag === 'instrText' ? 'instr' : 'gone'] += attrText(c.c.filter((x) => typeof x === 'string').join(''))
        else other++
      } else if (!FIELD_RESULT.has(tag)) other++
    }
  }
  fieldCache.set(p, out)
  return out
}

/**
 * Whether the field `instr` of the file is the one the model has as `run` (checked: a spec may come from a peer), and
 * one of a page number that may be written back: an instruction is something Word runs (see `PAGE_FIELD`).
 */
const sameField = (instr: string, run: { kind: string; instr?: string }) =>
  PAGE_FIELD.test(instr.trim().replace(/\s+/g, ' ')) && fieldKind(instr) === run.kind && fieldInstr(instr)?.instr === run.instr

/** whether the simple field `n` holds nothing but the text of its result */
const plainResult = (n: RNode): boolean =>
  kidsOf(n).every((c) => (local(c.q) === 'r' ? kidsOf(c).every((x) => FIELD_RESULT.has(local(x.q))) : (AROUND.has(local(c.q)) || local(c.q) === 'proofErr') && plainResult(c)))

/** what the text under `n` reads as in a model run */
function textIn(n: RNode): string {
  const l = local(n.q)
  if (l === 't' || l === 'delText') return attrText(n.c.filter((x) => typeof x === 'string').join(''))
  if (l === 'tab' || l === 'ptab') return '\t'
  if (l === 'br') return /type\s*=\s*["']page/.test(n.a) ? '' : '\n'
  if (l === 'cr') return '\n'
  if (l === 'noBreakHyphen') return '\u2011'
  if (l === 'softHyphen') return '\u00AD'
  if (APART.has(l)) return ''
  return kidsOf(n).map(textIn).join('')
}

/**
 * `set` applied to the `w:rPr` of the runs under `n` (of a field, a note's reference, a symbol), and in an equation to
 * that of its runs (`m:r`, after their `m:rPr`) and of the control characters it has properties for (`m:ctrlPr`)
 */
function formatRuns(n: RNode, set: RunSet, W: string, styles: DocxDocument['styles']) {
  const l = local(n.q)
  // (not into a ctrlPr that holds its properties in a tracked change)
  if (l === 'r' || (l === 'ctrlPr' && kidsOf(n).every((c) => local(c.q) === 'rPr'))) {
    let rPr = kidsOf(n).find((c) => c.q === W + 'rPr')
    if (!rPr) n.c.splice(n.c.findIndex((c) => isNode(c) && local(c.q) === 'rPr') + 1, 0, (rPr = el(W + 'rPr')))
    formatRun(rPr, set, W, styles)
    rPr.self = false
    n.self = false
    // (ruby has runs of its own inside the run: its text and its annotation)
    if (!kidOf(n, 'ruby')) return
  }
  for (const c of kidsOf(n)) if (local(c.q) !== 'rPr') formatRuns(c, set, W, styles)
}

const CONTROL_TAG = inTags(`<(\\/?)(?:[\\w.-]+:)?(sdtPr|AlternateContent|Choice|Fallback|id)(?=[\\s/>])((?:"[^"]*"|'[^']*'|[^"'>])*)>`)
/**
 * Before the id of a content control written from the file: which control it is (`sdt:paragraph.which:`), until the save
 * has seen how often that one is written (`numberControls`).
 */
const CONTROL_VAL = /(\s(?:[\w.-]+:)?val\s*=\s*["'])(?:sdt:(\d+\.\d+):)?(-?\d+)(?=["'])/

/** `xml` with each content control's id as `fn` says (`of`: the control of the file it is marked as) */
function mapControls(xml: string, fn: (id: number, of: string | undefined) => string | number): string {
  let inPr = false
  /** for each mc:AlternateContent open: what its choice made of each id, for its fallback to say the same */
  const alts: { choice: Map<string, string | number>; in?: string }[] = []
  return xml.replace(CONTROL_TAG, (tag: string, close?: string, name?: string, attrs = '') => {
    // (a comment, a CDATA section or a processing instruction)
    if (name === undefined) return tag
    const self = attrs.endsWith('/')
    if (name === 'sdtPr') inPr = !close && !self
    else if (name === 'AlternateContent') {
      if (close) alts.pop()
      else if (!self) alts.push({ choice: new Map() })
    } else if (name === 'Choice' || name === 'Fallback') {
      const alt = alts[alts.length - 1]
      if (alt) alt.in = close || self ? undefined : name
    } else if (inPr && !close) {
      return tag.replace(CONTROL_VAL, (_, head: string, of: string | undefined, val: string) => {
        let id: string | number | undefined
        for (const alt of alts) if (alt.in === 'Fallback') id ??= alt.choice.get(val)
        id ??= fn(Number(val), of)
        for (const alt of alts) if (alt.in === 'Choice') alt.choice.set(val, id)
        return head + id
      })
    }
    return tag
  })
}

/** in place of its number: a control around paragraphs written around text that was joined out of it */
const AROUND_TEXT = 999999
/** the content controls of a paragraph of the file, by their element: which each is (the paragraph's id and its number there) */
const controlNames = new WeakMap<RNode, string>()
const namedParas = new WeakSet<RNode>()
function nameControls(pid: number, p: RNode) {
  if (namedParas.has(p)) return
  namedParas.add(p)
  let k = 0
  const rec = (n: RNode) => {
    if (local(n.q) === 'sdt') controlNames.set(n, `${pid}.${k++}`)
    for (const c of n.c) if (isNode(c)) rec(c)
  }
  rec(p)
}

/** `xml`, written from the run `run` of the file, with the content controls in it (a text box's) marked as that run's */
function markControls(xml: string, run: RNode): string {
  if (!xml.includes('sdtPr')) return xml
  const left: { name: string; id: string }[] = []
  const rec = (n: RNode) => {
    const id = local(n.q) === 'sdt' ? kidOf(kidOf(n, 'sdtPr'), 'id') : undefined
    const name = id && controlNames.get(n)
    if (name) left.push({ name, id: getAttr(id!, 'val', true) ?? '' })
    for (const c of n.c) if (isNode(c)) rec(c)
  }
  rec(run)
  return mapControls(xml, (id) => {
    const i = left.findIndex((x) => x.id === String(id))
    return i < 0 ? id : `sdt:${left.splice(i, 1)[0].name}:${id}`
  })
}

/**
 * Where one content control of the file is written more than once (split by Enter, copied and pasted), its first writing
 * keeps its id (`w:sdtPr/w:id`) and each other one gets an id no control of the body or of another part (`others`) has.
 * One that `standing` says the file's own XML of its paragraph still has is written there already. Controls that are
 * different ones in the file keep the ids it gave them, equal or not. Worked out from the XML as it is saved, so it is
 * the same on every copy of a room. Nothing in the file refers to a control by this id: a data binding names a store and
 * a path, a repeating section's items are those inside it.
 */
export async function numberControls(xml: string, standing: (pid: number) => boolean, others: () => Promise<string[]>): Promise<string> {
  if (!xml.includes('="sdt:')) return xml
  const written = new Set<string>()
  const taken = new Set<number>()
  /** ids written as they are, and those of controls written around joined text so far */
  const plain = new Set<number>()
  const around = new Set<number>()
  /** whether this writing of the control `of` is another one of it */
  const again = (of: string, id: number) => {
    const [pid, k] = of.split('.').map(Number)
    // (one around joined text: another writing where the control itself still stands, or was written so already)
    if (k === AROUND_TEXT) {
      const is = plain.has(id) || around.has(id)
      around.add(id)
      return is
    }
    const is = written.has(of) || standing(pid)
    written.add(of)
    return is
  }
  let more = false
  mapControls(xml, (id, of) => {
    taken.add(id)
    if (of === undefined) plain.add(id)
    return id
  })
  mapControls(xml, (id, of) => {
    if (of !== undefined && again(of, id)) more = true
    return id
  })
  written.clear()
  around.clear()
  if (more) for (const part of await others()) mapControls(part, (id) => (taken.add(id), id))
  let next = 0
  for (const id of taken) next = Math.max(next, id)
  return mapControls(xml, (id, of) => {
    if (of === undefined || !again(of, id)) return id
    do next = next >= 0x7fffffff ? 1 : next + 1
    while (taken.has(next))
    taken.add(next)
    return next
  })
}

/** a run of a paragraph as it is about to be written: what stands around it, and what goes before and after it */
interface Piece {
  around: Around[]
  /** no run of the file says which wrappers it is in */
  loose?: boolean
  /** the run of the file it is written from, for the points that stood before it */
  src?: SrcRef
  /** the comment threads whose range starts before it, and ends after it */
  starts: string[]
  ends: string[]
  /** the elements of the file around it, outermost first */
  nodes: RNode[]
  /** of a text run: its text */
  text?: string
  /** those of `nodes` that stand inside its `w:fldSimple` in the file */
  inner?: RNode[]
  /** it is written as a `w:fldSimple`, which the changes around it may have to go inside */
  field?: boolean
  /** what is written is not the element of the file: what stood around that one does not say what may stand around it */
  made?: boolean
  /** `around`: what it is written in; `inside`: the changes that go inside its `w:fldSimple` */
  write: (around: Around[], inside: Around[]) => void
}

/** the w:sectPr of a paragraph of the file, as it is read (one in an mc:AlternateContent too) */
function sectOf(doc: DocxDocument, pid: number): RNode | undefined {
  const pPr = kidOf(origPara(doc, pid), 'pPr')
  let sect: RNode | undefined
  if (pPr)
    walkOoxml(pPr, (c) => {
      if (local(c.q) === 'sectPr') sect = c
      return true
    }, DOCX_UNDERSTOOD)
  return sect
}

/** the paragraph of the file whose section break paragraph `pid` has there: itself, or none */
const ownSect = (doc: DocxDocument, pid: number): number | undefined => (sectOf(doc, pid) ? pid : undefined)

/** the paragraph of the file whose section break `spec` ends with (none: it ends no section, or names one that has none: a peer's may) */
function sectFrom(doc: DocxDocument, spec: ParaSpec): number | undefined {
  const keep = spec.keepSect ?? spec.pid === spec.from
  const pid = keep === true ? spec.from : keep
  return typeof pid === 'number' && sectOf(doc, pid) ? pid : undefined
}

/** puts the section break of paragraph `from` of the file, or none, in place of the one in `pPr`, which stands in the scope `around` */
function setSect(doc: DocxDocument, pPr: RNode, from: number | undefined, around: Scope) {
  // (the branches of an mc:AlternateContent each have it, for one reader or another)
  for (const alt of kidsOf(pPr, 'AlternateContent')) {
    for (const branch of kidsOf(alt)) removeKids(branch, 'sectPr')
    if (!kidsOf(alt).some((branch) => kidsOf(branch).length)) pPr.c.splice(pPr.c.indexOf(alt), 1)
  }
  const sect = from !== undefined ? sectOf(doc, from) : undefined
  setOrdered(pPr, sect && moved(clone(sect), scopeOf(doc, sect), inside(around, pPr.a)), 'sectPr', PPR_ORDER)
}

/** paragraph `p`, which stands in the scope `at`, with the section break of paragraph `from` of the file, or none: nothing else of it changes */
function withSect(doc: DocxDocument, p: RNode, from: number | undefined, at: Scope): RNode {
  const own = kidOf(p, 'pPr')
  const pPr = clone(own ?? el(prefixOf(p.q) + 'pPr'))
  setSect(doc, pPr, from, inside(at, p.a))
  return { ...p, c: own ? p.c.map((c) => (c === own ? pPr : c)) : [pPr, ...p.c] }
}

/** a paragraph as it is written. `typed`: the look (`w:rPr`) of text typed in it while it is empty, where that is not all of its mark's (see `ParaDirty.mark`) */
interface Written {
  xml: string
  map: GenRun[]
  typed?: string
  /** the prompts of content controls in it that do not show any more: their style went (see `offPrompt`) */
  unasked?: number
}

/** the element `tag` that says the change `tc` */
const changeEl = (W: string, tag: string, tc: TrackMark, ids: TrackIds, utc = tc.utc) =>
  el(W + tag, { [W + 'id']: changeId(tc.id, ids), [W + 'author']: tc.author, [W + 'date']: tc.date, [UTC_ATTR]: utc })

/** puts tracked changes of a row or cell in its properties: the last there, but for a change of their format */
function addChanges(pr: RNode, marks: RNode[]) {
  const at = pr.c.findIndex((c) => isNode(c) && /^t[rc]PrChange$/.test(local(c.q)))
  pr.c.splice(at < 0 ? pr.c.length : at, 0, ...marks)
  pr.self = !pr.c.length
}

/** `n`, a table of the file in a cell, deleted as `tc` says of what is around it: its rows, paragraphs and their text. What is deleted in it already stays so. */
function struckTable(n: RNode, tc: TrackMark, ids: TrackIds, W: string): RNode {
  const l = local(n.q)
  if (l === 'del' || l === 'moveFrom' || APART.has(l)) return n
  const out: RNode = { ...n, c: [] }
  let last: RNode | undefined
  for (const x of n.c) {
    if (!isNode(x) || local(x.q) !== 'r') {
      if (isNode(x)) last = undefined
      out.c.push(isNode(x) ? struckTable(x, tc, ids, W) : x)
      continue
    }
    if (!last) out.c.push((last = changeEl(W, 'del', tc, ids)))
    last.c.push(textFor(x, true))
    last.self = false
  }
  const props = l === 'tr' ? 'trPr' : l === 'p' ? 'pPr' : undefined
  if (!props) return out
  let pr = kidOf(out, props)
  if (!pr) out.c.splice(l === 'tr' && kidOf(out, 'tblPrEx') ? out.c.indexOf(kidOf(out, 'tblPrEx')!) + 1 : 0, 0, (pr = el(W + props)))
  else out.c[out.c.indexOf(pr)] = pr = clone(pr)
  out.self = false
  if (l === 'p' && !kidsOf(kidOf(pr, 'rPr')).some((c) => CHANGES.has(local(c.q)))) writeMarkChange(pr, tc, ids, W)
  if (l === 'tr' && !kidOf(pr, 'del')) addChanges(pr, [changeEl(W, 'del', tc, ids)])
  return out
}

/** the tracked change of the paragraph mark (`end`) put in the paragraph's properties, in place of what they had */
function writeMarkChange(pPr: RNode, end: TrackMark | undefined, ids: TrackIds, W: string) {
  let rPr = kidOf(pPr, 'rPr')
  const was = kidsOf(rPr).filter((c) => CHANGES.has(local(c.q)))
  const had = was.length > 0
  // (an edit made by an older version does not say the moment: that of the file's element for the change; its id may be a copy's by now)
  const utcOf = (tc: TrackMark) => {
    const n = was.find((c) => local(c.q) === changeTag(tc) && changeAttr(c, 'author') === tc.author && changeAttr(c, 'date') === tc.date)
    return tc.utc ?? (n && changeAttr(n, 'dateUtc'))
  }
  if (had) removeKids(rPr!, (l) => CHANGES.has(l))
  if (!end) {
    if (had && !rPr!.c.length) pPr.c.splice(pPr.c.indexOf(rPr!), 1)
    return
  }
  if (!rPr) setOrdered(pPr, (rPr = el(W + 'rPr')), 'rPr', PPR_ORDER)
  // (first in it; a deletion of a mark someone inserted says both)
  const marks = (end.ins ? [end.ins, end] : [end]).map((tc) => changeEl(W, changeTag(tc), tc, ids, utcOf(tc)))
  rPr.c.unshift(...marks)
  rPr.self = false
}

/** what of a paragraph's properties a tracked change of them is about: not its mark, nor the section it ends (which may stand in an mc:AlternateContent) */
const isLook = (c: RChild) => isNode(c) && !/^(rPr|sectPr|AlternateContent|pPrChange)$/.test(local(c.q))
/** the rest, which stands after it, without such a change */
const besideLook = (pPr: RNode) => pPr.c.filter((c) => !isLook(c) && !(isNode(c) && local(c.q) === 'pPrChange'))

/** the properties of paragraph `pid` of the file with `pd` */
async function propsOf(doc: DocxDocument, pid: number, pd: ParaDirty | undefined, W: string): Promise<RNode> {
  const pPr = clone(kidOf(origPara(doc, pid), 'pPr') ?? el(W + 'pPr'))
  if (!pd) return pPr
  if (pd.old || pd.was === null) {
    // (that change was decided for this paragraph: what is decided in the file since says nothing of it)
    const read = doc.changedPPr.get(pid) ?? pPr
    const look = (pd.old && kidOf(kidOf(read, 'pPrChange'), 'pPr')) || read
    pPr.c = [...look.c.filter(isLook).map(clone), ...besideLook(pPr)]
  }
  await applyParaDirty(doc, pPr, pd, W)
  return pPr
}

/**
 * The properties `pPr` as those of the paragraph `like` of the file with `pd`, as a tracked change that keeps what they
 * were (`pd.was`). The mark's own look and a section break are no part of it, as in Word. `at`: the paragraph they are of
 */
async function writeLook(doc: DocxDocument, pPr: RNode, like: number, pd: ParaDirty, ids: TrackIds, W: string, at: RNode | undefined) {
  const scope = (p: RNode | undefined) => (p ? inside(scopeOf(doc, p), p.a) : bodyScope(doc))
  const src = origPara(doc, like)
  const now = await propsOf(doc, like, pd, W)
  // (changed before already, in the file: it is that look a reject gives back)
  const first = kidOf(kidOf(pPr, 'pPrChange'), 'pPr')
  const old = el(W + 'pPr', {}, (first ?? pPr).c.filter(isLook))
  const own = besideLook(pPr)
  const { author, date, utc } = pd.was!
  const change = changeEl(W, 'pPrChange', { k: 'ins', author, date, utc }, ids)
  change.c = [old]
  change.self = false
  pPr.c = [...now.c.filter(isLook).map((c) => (isNode(c) ? moved(c, scope(src), scope(at)) : c)), ...own, change]
}

/**
 * A paragraph as XML that stands where the one it is made from (`spec.from`) does in the file: what comes from another
 * one has the namespaces it uses that are not declared there (see `moved`).
 */
export async function genParagraph(doc: DocxDocument, spec: ParaSpec): Promise<Written> {
  const was = spec.pd?.was
  // (one that looks as the paragraph a tracked change joins it to is its own still in all but that)
  const like = spec.from
  if (was) spec = { ...spec, from: was.from }
  const tpl = origPara(doc, spec.from)
  const pq = tpl?.q ?? 'w:p'
  const W = prefixOf(pq) || 'w:'
  const pPr = await propsOf(doc, spec.from, was ? was.pd : spec.pd, W)
  // a copy of a paragraph (or the second half of a split one) is not the file's: its tracked changes get ids of their own
  const ids: TrackIds = { keep: spec.pid === spec.from, used: new Set() }
  // (those of its mark and its properties too)
  if (!ids.keep)
    walkOoxml(pPr, (c) => {
      const l = local(c.q)
      if ((CHANGES.has(l) || /^(rPr|pPr|sectPr)Change$/.test(l)) && ID_ATTR.test(c.a)) putChangeId(c, changeId(undefined, ids), W)
      return false
    }, DOCX_UNDERSTOOD)
  if (was) await writeLook(doc, pPr, like, spec.pd!, ids, W, tpl)
  writeMarkChange(pPr, spec.end, ids, W)
  const markRPr = kidOf(pPr, 'rPr')
  // a prompt that is a paragraph (or some) and says something else by now: what stands there is not in its style any more
  // (all of it moved down by Enter before it: it is the prompt there)
  const answered = !!promptsAt(doc, spec.from).length && specText(spec) !== (await promptText(doc, spec.from))
  if (answered && markRPr) dropPromptStyle(markRPr, doc.styles)
  const points = pointMarks(doc, spec)
  const here = tpl ? inside(scopeOf(doc, tpl), tpl.a) : bodyScope(doc)
  const from = sectFrom(doc, spec)
  if (from !== spec.from) setSect(doc, pPr, from, here)

  const map: GenRun[] = []
  let body = ''
  /**
   * The text run written last, while nothing has been written after it. A text run that would be written with the
   * same properties joins it when nothing comes between them: no mark, link, wrapper or page break. Then the XML is
   * that of the text and its look, not of how the model happens to cut it. Two runs that write alike can differ in
   * what is not written: the look shown, which source run they came from. So a run typed here and the same text
   * received from a peer were written as two runs on one copy and one on another.
   */
  let lastText: { start: number; end: number; text: string; key: string; props: string; content: (text: string) => string } | undefined
  /** the new pictures written so far: each one's id until the save numbers it (see `DRAWING_SLOT`) */
  let pictures = 0
  /** the elements open around what is written next, outermost first */
  const open: { a: Around; tail: string; scope: Scope }[] = []
  /** the scope of what is written next */
  const scope = () => (open.length ? open[open.length - 1].scope : here)
  /** the source runs whose tracked change of format was written */
  const formatted = new Set<RNode>()

  const openElement = (a: Around) => {
    const at = scope()
    if (a.k === 'wrap') {
      let pr = a.node.c.filter((c) => isNode(c) && /Pr$/.test(c.q))
      const name = local(a.node.q) === 'sdt' ? controlNames.get(a.node) : undefined
      if (name)
        pr = pr.map((c) => {
          const own = clone(c)
          const id = isNode(own) ? kidOf(own, 'id') : undefined
          const val = id && getAttr(id, 'val', true)
          if (val && /^-?\d{1,10}$/.test(val)) setAttr(id!, `${prefixOf(id!.q)}val`, `sdt:${name}:${val}`)
          const binding = doc.bound && isNode(own) ? kidOf(own, 'dataBinding') : undefined
          if (binding) markBound(binding, name, name.split('.')[0] !== String(spec.pid))
          return own
        })
      // (a control whose content is another than in the file no longer shows its prompt)
      if (filled.has(a.node))
        pr = pr.map((c) => {
          if (!isNode(c) || !kidOf(c, 'showingPlcHdr')) return c
          const own = clone(c)
          removeKids(own, 'showingPlcHdr')
          return own
        })
      const wrap = reopened({ ...a.node, c: pr }, a.node.q, W, scopeOf(doc, a.node), at)
      body += wrapOpen(wrap)
      open.push({ a, tail: wrapClose(a.node), scope: inside(at, wrap.a) })
      return
    }
    const head = headOf(a, at)
    body += `<${head.q}${head.attrs}>`
    open.push({ a: { ...a }, tail: `</${head.q}>`, scope: inside(at, head.attrs) })
  }
  /** the name and attributes a link or a change is written with where `at` holds */
  const headOf = (a: Exclude<Around, { k: 'wrap' }>, at: Scope): { q: string; attrs: string } => {
    if (a.node) {
      // the attributes of the file's own element come along (w:tooltip, w:history, w:tgtFrame, w:docLocation…)
      const own = reopened({ ...a.node, c: [] }, a.node.q, W, scopeOf(doc, a.node), at)
      if (a.k === 'tc') putChangeId(own, changeId(changeAttr(a.node, 'id'), ids), W)
      return { q: own.q, attrs: own.a }
    }
    if (a.k === 'link') return { q: `${W}hyperlink`, attrs: a.lk.startsWith('r:') ? ` r:id="${escAttr(a.lk.slice(2))}"` : ` ${W}anchor="${escAttr(a.lk.slice(2))}"` }
    const tc = a.tc!
    return { q: W + changeTag(tc), attrs: ` ${W}id="${escAttr(changeId(tc.id, ids))}"` + (tc.author ? ` ${W}author="${escText(tc.author).replace(/"/g, '&quot;')}"` : '') + (tc.date ? ` ${W}date="${escText(tc.date)}"` : '') + (tc.utc ? ` ${UTC_ATTR}="${escAttr(tc.utc)}"` : '') }
  }
  /** the simple field `fld` (from the scope `from`) as it is written here, its content in the changes `changes` */
  const fieldXml = (fld: RNode, from: Scope, changes: Around[]): string => {
    const own = moved(textFor(fld, deletes(open.map((x) => x.a).concat(changes))), from, scope())
    if (!changes.length) return serialize(own)
    let at = inside(scope(), own.a)
    let start = ''
    let end = ''
    for (const a of changes) {
      const head = headOf(a as Exclude<Around, { k: 'wrap' }>, at)
      at = inside(at, head.attrs)
      start += `<${head.q}${head.attrs}>`
      end = `</${head.q}>` + end
    }
    return `<${own.q}${own.a}>${start}${serialize(own.c)}${end}</${own.q}>`
  }
  const closeTo = (k: number) => {
    while (open.length > k) body += open.pop()!.tail
  }
  /** how many of the open elements the run with `around` goes on in */
  const shared = (around: Around[]) => {
    let k = 0
    while (k < open.length && k < around.length && goesOn(open[k].a, around[k])) {
      const a = open[k].a
      const b = around[k++]
      if (a.k === 'link' && b.k === 'link') a.node ??= b.node
    }
    return k
  }

  /**
   * The entries of the run map for comment marks written as `xml`: a range's end comes with the run of its reference, and
   * every run written has its entry, or the runs after it would be read with another's source and ranges
   */
  const marked = (xml: string): GenRun[] => Array.from(xml.matchAll(/<(?:[\w.-]+:)?commentReference\b/g), () => ({}))
  /** comment marks and the like written into the body, their runs counted */
  const put = (xml: string) => {
    body += xml
    map.push(...marked(xml))
  }
  const runXml = (rPr: RNode | undefined, content: string) => `<${W}r>${rPr && rPr.c.length ? serialize(rPr) : ''}${content}</${W}r>`
  /**
   * whether the run `sr` of the file is of a prompt that does not stand here as it did (`empty`: no text does). `around`:
   * what is around the text written from it
   */
  const offPrompt = (src: SrcRef, sr: RNode, empty: boolean, around?: Around[]): boolean => {
    const inLine = aroundRuns(origPara(doc, src[0])!).get(sr)?.filter(showsPrompt) ?? []
    if (inLine.some((n) => empty || filled.has(n))) return true
    // (a prompt in the line that is as it was, be there another text around it)
    if (around?.some((a) => a.k === 'wrap' && inLine.includes(a.node))) return false
    return (answered || src[0] !== spec.from) && !!promptsAt(doc, src[0]).length
  }
  /** `of`: what it is for (deleted text looks as it did) */
  const baseRPr = (src: SrcRef | undefined, of?: 'gone' | 'mark', around?: Around[]) => {
    const sr = origRun(doc, src)
    const own = kidOf(sr, 'rPr')
    // A run of the file with no properties of its own has none: the paragraph mark's (w:pPr/w:rPr) is how the mark itself
    // looks (and the default of text typed into an empty paragraph), not a property of the runs, which Word never takes from
    // it ("Marks" in a paragraph whose mark is bold stays plain). Only text with no source run (just typed, a field made
    // here) starts from the mark's, and is not hidden as that may be: it would be gone from the page as it is typed.
    const r = own ?? (src || spec.pd?.mark?.bare ? undefined : markRPr)
    if (!r) return undefined
    const c = clone(r)
    // a format change of the run's own properties is the file's (someone else's, to review); the paragraph mark's is not the run's
    removeKids(c, (l) => (!own && (l === 'rPrChange' || (of !== 'mark' && HIDES.has(l)))) || l === 'ins' || l === 'del' || l === 'moveFrom' || l === 'moveTo')
    if (own && of !== 'gone' && offPrompt(src!, sr!, of === 'mark', around)) dropPromptStyle(c, doc.styles)
    return reopened(c, W + 'rPr', W, own ? inside(scopeOf(doc, sr!), sr!.a) : inside(here, pPr.a), scope())
  }
  /** the controls in the paragraph that showed their prompt and hold something else by now */
  const filled = new Set<RNode>()
  const mark = spec.pd?.mark
  let typed: string | undefined
  if (mark) {
    const own = baseRPr(mark.src, 'mark') ?? el(W + 'rPr')
    if (mark.set?.link === null) dropLinkLook(own, mark.set, (id) => kid(doc.styles.own(id), 'name')?.a.val)
    if (mark.set) applyRunSet(own, mark.set, W)
    removeKids(own, (l) => l === 'rPrChange' || l === 'mdMark' || l === 'src')
    typed = serialize(own)
    // the look of the text goes over that of the mark: a number that is red stays so beside text that only has a size.
    // (Text that says nothing of its look leaves the mark as it is; what is tracked of the mark is no part of its look)
    if (mark.bare || !noLook(own)) {
      const look = markRPr ? clone(markRPr) : el(W + 'rPr')
      if (mark.bare) removeKids(look, (l) => !PARA_CHANGES.has(l))
      const style = kidOf(own, 'rStyle')
      const named = doc.styles.char(style && getAttr(style, 'val', true))
      for (const k in named) for (const l of RUN_ELS[k as keyof typeof RUN_ELS] ?? []) removeKids(look, (x) => x === l)
      for (const c of kidsOf(own)) setOrdered(look, BY_SCRIPT.has(local(c.q)) ? overAttrs(kidOf(look, local(c.q)), c) : c, local(c.q), RPR_ORDER)
      setOrdered(pPr, look.c.length ? look : undefined, 'rPr', PPR_ORDER)
    }
  }
  /** the tracked change of format in `rPr`, written from the run `src` of the file, has an id of its own each time but the first */
  const ownFormatChange = (rPr: RNode | undefined, src: SrcRef | undefined) => {
    const change = kidOf(rPr, 'rPrChange')
    const run = change && src ? origRun(doc, [src[0], src[1]]) : undefined
    if (!change || !run) return
    if (!ids.keep || formatted.has(run)) putChangeId(change, changeId(undefined, ids), W)
    formatted.add(run)
  }

  // comment ranges: each thread's part of its range starts before the first run it covers here and ends after the last
  const firstAt = new Map<string, { cm?: string[] }>()
  const lastAt = new Map<string, { cm?: string[] }>()
  const cover = (run: { cm?: string[] }) => {
    for (const id of run.cm ?? []) {
      if (!firstAt.has(id)) firstAt.set(id, run)
      lastAt.set(id, run)
    }
  }
  spec.parts.forEach((part, pi) => {
    if (pi > 0 && spec.breaks?.[pi - 1]) cover(spec.breaks[pi - 1]!)
    for (const run of part as SpecRun[]) if ('obj' in run || run.text) cover(run)
  })

  const pieces: Piece[] = []
  let prompts: Set<RNode> | undefined
  const isPrompt = (run: { src?: SrcRef }) => {
    const r = origRun(doc, run.src)
    return !!r && (prompts ??= promptRuns(doc, spec)).has(r)
  }
  /**
   * A run of the model, written from the run `src` of the file: it stands where that one did, or where the one it names
   * does (`in`), with the link and the change the model gives it
   */
  const piece = ({ src, lk, tc, in: stands }: { src?: SrcRef; lk?: string; tc?: TrackMark; in?: SrcRef }, write: Piece['write']): Piece => {
    const at = stands ?? src
    const own = origRun(doc, src && [src[0], src[1]])
    const run = stands ? origRun(doc, [stands[0], stands[1]]) : own
    const p = at && origPara(doc, at[0])
    let nodes = run && p && aroundRuns(p).get(run)
    if (p) nameControls(at![0], p)
    // text a join took out of a content control keeps the control, around itself
    // (the paragraph stands where it did, whichever one of the file its look is from)
    const home = doc.origLoc.has(spec.pid) ? spec.pid : spec.from
    if (nodes && stands && stands[0] !== home && stands[0] !== spec.pid) {
      const left = controlsLeft(doc, at![0], home)
      if (left.length) nodes = [...left, ...nodes]
    }
    const out: Piece = {
      around: aroundOf(nodes || [], lk, tc, ids),
      nodes: nodes || [],
      ...(nodes ? {} : { loose: true }),
      ...(own && local(own.q) === 'fldSimple' ? { field: true } : {}),
      src,
      starts: [],
      ends: [],
      write,
    }
    pieces.push(out)
    return out
  }

  /** a page number field, or a form's, as the file has it, with the format the user gave it; false: not one that can be */
  const fileField = (run: Extract<SpecRun, { obj: 'field' | 'form' }>): boolean => {
    const node = origRun(doc, run.src)
    const p = run.src && origPara(doc, run.src[0])
    if (!node || !p || run.src![2] !== undefined) return false
    nameControls(run.src![0], p)
    const form = run.obj === 'form'
    if (local(node.q) === 'fldSimple') {
      if (form || !sameField(getAttr(node, 'instr', true) ?? '', run) || !plainResult(node)) return false
      // (changes around part of its result are kept while the model still says there are some: accepted or rejected, the
      // field is written anew)
      const all = changesInside(node)
      const content = all.length ? all[all.length - 1] : node
      const mixed = holdsChange(content)
      if (mixed && !run.other) return false
      const out = piece(run, (_around, changes) => {
        const own = clone({ ...node, c: content.c })
        if (run.set) formatRuns(own, run.set, W, doc.styles)
        body += fieldXml(own, scopeOf(doc, content), changes)
        map.push({ src: run.src, d: run.set, cm: run.cm, in: run.in })
      })
      out.inner = all
      out.nodes = [...out.nodes, ...all]
      out.around = aroundOf(out.nodes, run.lk, run.tc, ids)
      return true
    }
    const at = run.src![1]
    const f = fieldsOf(p).get(at)
    if (!f?.plain || !(form ? FORM_FIELD.test(f.instr) : sameField(f.instr, run))) return false
    const runs = runsOfPara(p)
    const around = aroundRuns(p)
    const anchor = around.get(runs[at]) ?? []
    const hl = innerLink(anchor)
    const marked = markKey(run.tc) !== markKey(markOf(anchor))
    const relinked = run.lk !== (hl && linkKey(hl))
    // A field whose runs are in different changes stays so while the model says of it what the file does, and that there
    // are others (`other`): under another link too. Accepted or rejected, it is written anew with the mark the model has
    // left it. (Those of a form's are changes of one kind by one person: each stays, or all of them are as the model says.)
    let mixed = false
    for (let k = f.from; k <= f.to && !mixed && !form; k++) mixed = markKey(markOf(around.get(runs[k]) ?? [])) !== markKey(markOf(anchor))
    if (mixed && (marked || run.obj === 'form' || !run.other)) return false
    for (let k = f.from; k <= f.to; k++) {
      const source = runs[k]
      const nodes = around.get(source) ?? []
      const link = innerLink(nodes)
      const src: SrcRef = [run.src![0], k]
      pieces.push({
        around: aroundOf(nodes, relinked ? run.lk : link && linkKey(link), marked ? run.tc : markOf(nodes), ids),
        nodes,
        src,
        starts: [],
        ends: [],
        write: (chain) => {
          const own = clone(source)
          // (what the first and the last run hold outside the field is text of its own, which the model has)
          own.c = own.c.filter((c, i) => !isNode(c) || local(c.q) === 'rPr' || ((k !== f.from || i >= f.begin) && (k !== f.to || i <= f.end)))
          if (run.set) formatRuns(own, run.set, W, doc.styles)
          ownFormatChange(kidOf(own, 'rPr'), src)
          body += serialize(moved(textFor(own, deletes(chain)), scopeOf(doc, source), scope()))
          map.push({ src: k === at ? run.src : src, d: run.set, cm: run.cm })
        },
      })
    }
    return true
  }

  /** the ranges that start or end with `run`, written as the pieces from `from` on */
  const ranges = (run: { cm?: string[] }, from: number) => {
    for (const id of run.cm ?? []) {
      if (firstAt.get(id) === run) pieces[from].starts.push(id)
      if (lastAt.get(id) === run) pieces[pieces.length - 1].ends.push(id)
    }
  }

  spec.parts.forEach((part, pi) => {
    if (pi > 0) {
      // (the run of the file the break is in: its properties, and what it stands in)
      const br = spec.breaks?.[pi - 1]
      piece(br ?? {}, () => {
        const rPr = br?.src ? baseRPr(br.src) : undefined
        ownFormatChange(rPr, br?.src)
        body += runXml(rPr, `<${W}br ${W}type="${br?.col ? 'column' : 'page'}"/>`)
        map.push(br?.src ? { src: br.src, cm: br.cm } : { cm: br?.cm })
      })
      if (br) ranges(br, pieces.length - 1)
    }
    for (const run of part as SpecRun[]) {
      if (!('obj' in run) && !run.text) continue
      const from = pieces.length
      if (!('obj' in run)) {
        const out = piece(run, (around) => {
          let rPr = baseRPr(run.src, gone(around) ? 'gone' : undefined, around)
          if (run.set?.link === null && rPr) dropLinkLook(rPr, run.set, (id) => kid(doc.styles.own(id), 'name')?.a.val)
          // (nor is the prompt said to be cleared then: what is typed into it later has the look the page shows)
          const set = run.set?.clear && isPrompt(run) ? besideClear(run.set) : run.set
          if (set && Object.keys(set).length) formatRun((rPr ??= el(W + 'rPr')), set, W, doc.styles, run.text)
          // (a document read from Markdown: the mark is the text's, whatever run of the file it is written from)
          if (doc.markdown && (run.mk || kidOf(rPr, 'mdMark'))) {
            if (rPr) removeKids(rPr, 'mdMark')
            if (typeof run.mk === 'string') (rPr ??= el(W + 'rPr')).c.push(el('oe:mdMark', { v: run.mk }))
          }
          let props = rPr && rPr.c.length ? serialize(rPr) : ''
          // Runs that differ in the comment threads covering them stay two: the one written is converted back with what
          // the first of them holds (`map`), and the second would lose its threads in the editor's model, on the copy
          // that converts it.
          // So do those a change of format was decided of: taken back, it is that of the one alone.
          // So do runs of two source runs where a point is placed by them: joined, the one run would be converted back
          // as the first's, and a point would move on the copies that had converted it before the point's place was told.
          const key = props + '\u0000' + (run.cm?.length ? JSON.stringify(run.cm) : '') + (run.src && doc.pointed.has(run.src[0]) ? '\u0000' + run.src.join('.') : '') + (run.src && doc.decided.has(`${run.src[0]}:${run.src[1]}`) ? '\u0000' + run.src.join(':') : '')
          if (lastText && lastText.end === body.length && lastText.key === key) {
            // written the same way as the text run just before it, with nothing between them: one run (see `lastText`)
            lastText.text += run.text
            body = body.slice(0, lastText.start) + `<${W}r>${lastText.props}${lastText.content(lastText.text)}</${W}r>`
            lastText.end = body.length
            return
          }
          const start = body.length
          const deleted = deletes(around)
          const content = (text: string) => (deleted ? delTextXml(text, W) : textContentXml(text, W))
          if (props) {
            ownFormatChange(rPr, run.src)
            props = serialize(rPr!)
          }
          body += `<${W}r>${props}${content(run.text)}</${W}r>`
          map.push({ src: run.src, d: set && Object.keys(set).length ? set : undefined, cm: run.cm, in: run.in })
          lastText = { start, end: body.length, text: run.text, key, props, content }
        })
        out.text = run.text
      } else if (run.obj === 'field') {
        if (!fileField(run)) {
          const from = origRun(doc, run.src)
          const out = piece(run, (_around, changes) => {
            let rPr = baseRPr(from ? run.src : undefined)
            if (run.set) formatRun((rPr ??= el(W + 'rPr')), run.set, W, doc.styles)
            const mark = sourceMark(from)
            if (mark && !kidOf(rPr, mark.q)) (rPr ??= el(W + 'rPr')).c.push(clone(mark))
            // (the instruction of the file, when it is one of a page number: checked here too, a spec may come from a peer)
            const instr = typeof run.instr === 'string' && PAGE_FIELD.test(run.instr) ? run.instr : run.kind
            // (what the file last showed for it, where that is known)
            const result = typeof run.result === 'string' && run.result && run.result.length <= 1000 ? textContentXml(run.result, W) : `<${W}t>1</${W}t>`
            const fld = parseRaw(`<${W}fldSimple ${W}instr=" ${escAttr(instr)} ">${runXml(rPr, result)}</${W}fldSimple>`)[0] as RNode
            body += fieldXml(fld, scope(), changes)
            map.push({ ...(from ? { src: run.src } : {}), d: run.set, cm: run.cm, in: run.in })
          })
          out.field = true
          out.made = true
        }
      } else if (run.obj === 'form') {
        fileField(run)
      } else if (run.obj === 'sym') {
        // (from the clipboard or a peer: checked)
        const y = run.sym
        if (y && typeof y.char === 'string' && /^[0-9A-Fa-f]{1,4}$/.test(y.char) && (y.font === undefined || typeof y.font === 'string'))
          piece(run, () => {
            let rPr = baseRPr(undefined)
            if (run.set) formatRun((rPr ??= el(W + 'rPr')), run.set, W, doc.styles)
            body += runXml(rPr, `<${W}sym${y.font ? ` ${W}font="${escAttr(y.font)}"` : ''} ${W}char="${y.char.toUpperCase()}"/>`)
            map.push({ d: run.set, cm: run.cm, in: run.in })
          })
      } else if (run.obj === 'image') {
        piece(run, () => {
          body += imageRunXml(W, run.rid, run.w, run.h, `${DRAWING_SLOT}${spec.pid}.${pictures++}`, run.name, run.alt, doc.svgOf.get(run.rid))
          map.push({ cm: run.cm, in: run.in })
        })
      } else if (run.obj === 'away') {
        // (from the clipboard or a peer: checked)
        if (typeof run.at === 'string')
          piece(run, (around) => {
            const alt = typeof run.alt === 'string' ? cleanAlt(run.alt) : undefined
            const at = cleanAddress(run.at)
            const mark = typeof run.mk === 'string' ? `<oe:mdMark v="${escAttr(run.mk)}"/>` : ''
            const look = run.lk ? `<${W}color ${W}val="0563C1"/><${W}u ${W}val="single"/>` : ''
            const text = awayWords({ alt, away: at })
            body += `<${W}r><${W}rPr>${look}${mark}${doc.markdown ? mdPicXml({ at, alt, linked: !!run.linked }) : ''}</${W}rPr>${deletes(around) ? delTextXml(text, W) : textContentXml(text, W)}</${W}r>`
            map.push({ cm: run.cm, in: run.in })
          })
      } else if (run.obj === 'math') {
        // (from the clipboard or a peer: checked)
        const m = run.math
        if (m && typeof m.tex === 'string' && (m.delim === '$' || m.delim === '$$'))
          piece(run, () => {
            let xml = mathOmml({ tex: m.tex, delim: m.delim }, W, true)
            if (run.set) {
              const [node] = parseRaw(xml) as [RNode]
              formatRuns(node, run.set, W, doc.styles)
              xml = serialize(node)
            }
            body += xml
            map.push({ d: run.set, cm: run.cm, in: run.in })
          })
      } else {
        const src = origRun(doc, run.src)
        // (a field with all of its result in a change: the model's, as `fileField` has it)
        const all = src && local(src.q) === 'fldSimple' ? changesInside(src) : []
        if (src) {
          const out = piece(run, (around, changes) => {
            let own = all.length ? clone({ ...src, c: all[all.length - 1].c }) : src
            if (run.size || run.alt !== undefined || run.rid) {
              own = clone(src)
              const cx = run.size && String(Math.round(run.size[0] * 12700))
              const cy = run.size && String(Math.round(run.size[1] * 12700))
              // (of VML, the first picture is the one shown; one in a group has its size in the group's own units)
              let vml = true
              // (a group or a canvas has a size and a name of its own, and its members keep theirs: they are placed in
              // the group's units, which scale with its size)
              let group: RNode | undefined
              let canvas: RNode | undefined
              let members = 0
              walkOoxml(own, (n) => {
                const l = local(n.q)
                if (l === 'group') vml = false
                else if (l === 'wgp') group ??= n
                else if (l === 'wpc') canvas = n
                else if (l === 'pic' || l === 'wsp' || l === 'graphicFrame') members++
              }, DOCX_UNDERSTOOD)
              const several = !!canvas && members > 1
              // (a Choice that is not read, ink, is what Word shows: it takes the new size and words with its Fallback,
              // and gives way to it where the picture is another one)
              const unread = unreadChoices(own, DOCX_UNDERSTOOD)
              if (run.rid) for (const u of unread) u.parent.c.splice(u.parent.c.indexOf(u.alt), 1, ...u.fallback.c)
              // (the one picture of the group a new one takes the place of: the first, which is the run's)
              let replaced = false
              const patch = (n: RNode, parent: RNode) => {
                const l = local(n.q)
                if (l === 'imagedata' && vml) {
                  vml = false
                  editVmlPicture(parent, n, run)
                }
                // (the cut of the old picture says nothing of the new one)
                if (run.rid && l === 'blipFill' && !replaced) removeKids(n, 'srcRect')
                // (a share of the page would win over the size given here, in Word too)
                if (cx && cy && l === 'anchor') n.c = n.c.filter((c) => !saysShare(c))
                if (cx && cy && !several && (l === 'extent' || (!group && l === 'ext' && /\scx\s*=/.test(n.a)))) {
                  setAttr(n, 'cx', cx)
                  setAttr(n, 'cy', cy)
                }
                if (run.alt !== undefined && (l === 'docPr' || (!group && !several && l === 'cNvPr' && /\sid\s*=/.test(n.a)))) setAttr(n, 'descr', run.alt || undefined)
                if (run.rid && l === 'blip' && !replaced) {
                  replaceBlip(n, run.rid, doc.svgOf.get(run.rid))
                  replaced = !!group || several
                }
              }
              walkOoxml(own, patch, DOCX_UNDERSTOOD)
              if (!run.rid) for (const u of unread) walkOoxml(u.choice, patch)
              const frame = group && kidOf(kidOf(group, 'grpSpPr'), 'xfrm')
              const ext = frame && kidOf(frame, 'ext')
              if (ext && cx && cy) (setAttr(ext, 'cx', cx), setAttr(ext, 'cy', cy))
            }
            if (run.set) formatRuns((own = own === src ? clone(src) : own), run.set, W, doc.styles)
            if (local(own.q) === 'fldSimple') body += fieldXml(own, scopeOf(doc, all[all.length - 1] ?? src), changes)
            else body += markControls(serialize(moved(textFor(own, deletes(around)), scopeOf(doc, src), scope())), runsOfPara(origPara(doc, run.src[0])!)[run.src[1]])
            map.push({ src: run.src, d: run.set, cm: run.cm, in: run.in })
          })
          if (all.length) {
            out.inner = all
            out.nodes = [...out.nodes, ...all]
            out.around = aroundOf(out.nodes, run.lk, run.tc, ids)
          }
        }
      }
      // (what cannot be written any more still ends or starts the ranges it was covered by)
      if (pieces.length === from) piece({}, () => {})
      ranges(run, from)
    }
  })

  // what stands around each run: wrappers are not cut in two, and a run with no source (a picture put in, a page break
  // made here) stays inside those that the runs on both its sides are in
  const outer = outsideWraps(pieces.filter((x) => !x.loose).map((x) => x.around))
  const after: (Piece | undefined)[] = []
  for (let i = pieces.length - 1, next: Piece | undefined; i >= 0; i--) {
    after[i] = next
    if (!pieces[i].loose) next = pieces[i]
  }
  let before: Piece | undefined
  pieces.forEach((x, i) => {
    if (!x.loose) {
      before = x
      return
    }
    const a = before?.around.filter((y) => y.k === 'wrap') ?? []
    const b = after[i]?.around.filter((y) => y.k === 'wrap') ?? []
    const own = new Set(x.around.flatMap((y) => (y.k === 'wrap' ? [] : [layerKey(y)])))
    let k = 0
    while (k < a.length && k < b.length && a[k].node === b[k].node && [...(outer.get(a[k].node) ?? [])].every((key) => own.has(key))) k++
    x.around = [...a.slice(0, k), ...x.around]
  })

  // the controls showing their prompt whose text is not the file's any more
  const inPrompt = new Map<RNode, string>()
  for (const x of pieces)
    for (const a of x.around)
      if (a.k === 'wrap' && showsPrompt(a.node)) inPrompt.set(a.node, (inPrompt.get(a.node) ?? '') + (x.text ?? ''))
  for (const [node, text] of inPrompt) if (textIn(node) !== text) filled.add(node)

  // the one rule: an element stays open while the next run is in it, and is closed when it is not
  let ending: string[] = []
  const endRanges = (next: Around[]) => {
    // (a range ends right after its run: inside the content controls there, never inside a tracked change, and inside a
    // link only when the next run goes on in it)
    const on = shared(next)
    let k = open.length
    while (k && (open[k - 1].a.k === 'tc' || (k > on && open[k - 1].a.k === 'link'))) k--
    closeTo(k)
    for (const id of ending) put(markEnd(W, id))
    ending = []
  }
  for (const x of pieces) {
    let around = arrange(x.around, outer)
    // whether it is what the file has around this run: then it is written so, else as the format allows
    const own = !x.made && around.length === x.nodes.length && around.every((a, i) => a.node === x.nodes[i])
    if (!own) around = allowed(around)
    // (a simple field is written whole: a change it may not be in goes inside it, and so does one the file has there)
    let changes: Around[] = []
    if (x.field) {
      let k = around.length
      if (!own) while (k && !mayHold(elementOf(around[k - 1]), 'fldSimple')) k--
      // (those inside it in the file)
      while (own && k && x.inner?.includes(x.nodes[k - 1])) k--
      changes = around.slice(k)
      around = around.slice(0, k)
    }
    if (ending.length) endRanges(around)
    const k = shared(around)
    closeTo(k)
    // the points that stood before it (bookmarks, permission ranges) and the ranges that start at it: before its change
    let i = k
    while (i < around.length && around[i].k !== 'tc') openElement(around[i++])
    put(points.before(x.src, scope()))
    for (const id of x.starts) body += markStart(W, id)
    while (i < around.length) openElement(around[i++])
    x.write(around, changes)
    ending = x.ends
  }
  if (ending.length) endRanges([])
  closeTo(0)

  // the points whose place was not met (the runs around them are gone, or none comes after them): a start goes to the
  // start of the paragraph and an end to its end, so that what a cross-reference or a table of contents elsewhere points
  // to is not lost with the text; those that stood after the last run stay at the end
  const { starts, ends } = points.rest(here)
  map.unshift(...marked(starts))
  map.push(...marked(ends))

  let attrs = tpl?.a ?? ''
  if (spec.pid !== spec.from) attrs = attrs.replace(/\s+w14:(paraId|textId)="[^"]*"/g, '')
  const ppr = pPr.c.length ? serialize(pPr) : ''
  return { xml: `<${pq}${attrs}>${ppr}${starts}${body}${ends}</${pq}>`, map, ...(typed ? { typed } : {}), ...(answered || filled.size ? { unasked: filled.size + (answered ? 1 : 0) } : {}) }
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
 * `sect`: the paragraph of the file whose section break it ends with. That depends on what follows it, it is no part of
 * its content: one as read can have another than in the file, or none (see `DocxDocument.sectFrom`).
 */
async function paraXml(doc: DocxDocument, spec: ParaSpec): Promise<Written & { read: boolean; file: boolean; sect: number | undefined }> {
  const orig = origPara(doc, spec.pid)
  const sect = sectFrom(doc, spec)
  if (orig && spec.pristine) return { xml: serialize(orig), map: srcMap(spec.pid, orig), read: true, file: true, sect }
  noteMade(doc, spec)
  const gen = await genParagraph(doc, spec)
  const own = !orig || sect === ownSect(doc, spec.pid) ? gen : await genParagraph(doc, { ...spec, keepSect: spec.pid })
  return { ...gen, read: !!orig && own.xml === (await writtenAsRead(doc, spec.pid)), file: false, sect }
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
function keepPara(doc: DocxDocument, pid: number, x: { xml: string; read: boolean; sect: number | undefined }) {
  if (x.read) doc.genXml.delete(pid)
  else doc.genXml.set(pid, x.xml)
  if (!x.read && x.sect !== undefined) doc.genSect.set(pid, x.sect)
  else doc.genSect.delete(pid)
  if (x.read && x.sect !== ownSect(doc, pid)) doc.sectFrom.set(pid, x.sect)
  else doc.sectFrom.delete(pid)
}

/** the comment threads generated XML marks (it marks every thread whose text it holds, start and end) */
const markedIn = (xml: string): Set<string> => new Set([...xml.matchAll(/<(?:\w+:)?commentRangeStart\b[^>]*?\s(?:\w+:)?id="cm:([^"]*)"/g)].map((m) => m[1]))

/** the paragraphs of the body as they stand (see `DocxDocument.order`), but for those written with what they are in (`DocxDocument.within`) */
export const bodyOrder = (doc: DocxDocument): number[] => (doc.within.size ? doc.order().filter((pid) => !doc.within.has(pid)) : doc.order())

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
    const { xml, map, file, typed } = await paraXml(doc, spec)
    const inBoxes = boxParas(doc, spec, file)
    const { blocks, rec } = doc.reconvert(spec.pid, xml, map, bare ? undefined : (doc.info.get(spec.pid) ?? doc.info.get(spec.from))?.layer, undefined, file, inBoxes.map((b) => b.id), typed)
    markBoxes(doc, blocks, inBoxes)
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

/** a place for blocks: a paragraph of the file, or (`ord` -1, -2…) the first, second… table of body item `item` (see `DocxDocument.groups`) */
interface Place {
  item: number
  ord: number
}

const keyOf = (p: Place) => `${p.item}:${p.ord}`
/** what the file has at a place */
const ownAt = (doc: DocxDocument, p: Place): number | undefined => (p.ord < 0 ? fileTable(tableId(p.item, -1 - p.ord)) : doc.ordPid.get(keyOf(p)))

function groupFor(doc: DocxDocument, p: Place): number[] {
  let g = doc.groups.get(keyOf(p))
  if (!g) {
    const own = ownAt(doc, p)
    g = own !== undefined ? [own] : []
    doc.groups.set(keyOf(p), g)
  }
  return g
}

/** the places of body item `item`, in order */
function placesIn(doc: DocxDocument, item: number): Place[] {
  const out: Place[] = []
  const pids = doc.itemParas.get(item) ?? []
  let ord = 0
  const paras = (to: number) => {
    for (; ord < to; ord++) if (pids[ord] !== undefined && !doc.origLoc.get(pids[ord])!.inner) out.push({ item, ord })
  }
  doc.tables.get(item)?.forEach((t, nth) => {
    paras(t.from)
    out.push({ item, ord: -1 - nth })
    ord = t.to
  })
  paras(pids.length)
  return out
}

/** per document: for the paragraphs of a body item's cells, by their ord, the places of the cell they are in (see `cellPlaces`) */
const cellCache = new WeakMap<DocxDocument, Map<number, Map<number, Place[]>>>()

/** the places of the cell that place `at` is in, in order, as far as no table stands between them (none: it is in no cell) */
function cellPlaces(doc: DocxDocument, at: Place): Place[] {
  let items = cellCache.get(doc)
  if (!items) cellCache.set(doc, (items = new Map()))
  let of = items.get(at.item)
  if (!of) {
    const into = new Map<number, Place[]>()
    items.set(at.item, (of = into))
    const nodes = parseItem(doc, at.item)
    const ords = new Map(collectParasRaw(nodes).map((p, ord) => [p.node, ord]))
    /** the places since the start of the cell, or the last table in it */
    let here: Place[] | undefined
    const rec = (n: RNode) => {
      const l = local(n.q)
      if (l === 'p') {
        const ord = ords.get(n)
        // (what is in its text boxes is in no cell, and a branch that is not taken holds no paragraph)
        if (here && ord !== undefined && ownAt(doc, { item: at.item, ord }) !== undefined) (here.push({ item: at.item, ord }), into.set(ord, here))
        return
      }
      const outer = here
      if (l === 'tc') here = []
      kidsOf(n).forEach(rec)
      here = outer
      if (l === 'tbl' && here) here = []
    }
    for (const n of nodes) if (isNode(n)) rec(n)
  }
  return of.get(at.ord) ?? []
}

/** where the file has the table that `id` names (`Table.item`); undefined when it has no such table */
function homeOf(doc: DocxDocument, id: number): Place | undefined {
  const { item, nth } = placeOfTable(id)
  return doc.tables.get(item)?.[nth] && { item, ord: -1 - nth }
}

/** where block `id` stands (see `BlockPlace`), or for a paragraph that is gone, stood; undefined for a table that is not in the document */
function placeOf(doc: DocxDocument, id: number): Place | undefined {
  const own = id < 0 ? homeOf(doc, tableOf(id)) : doc.info.get(id)
  // (each place there is looked through only for one that was moved: a long document has many, of which many are written at once)
  if (id < 0 && doc.itemXml.get(tableOf(id)) === '') return undefined
  if (own && (doc.groups.get(keyOf(own))?.includes(id) ?? ownAt(doc, own) === id)) return { item: own.item, ord: own.ord }
  for (const [key, g] of doc.groups)
    if (g.includes(id)) {
      const [item, ord] = key.split(':').map(Number)
      return { item, ord }
    }
  // (no edit reached its place yet)
  if (id >= 0) return own
  return own && !doc.groups.has(keyOf(own)) ? own : undefined
}

/**
 * Puts blocks next to the first block `op` names that has a place (see `BlockPlace`); tells where, undefined when none has.
 * `own`: where the file has the table that comes back, which goes there when neither block next to it has a place,
 * unless `near` stands in an item after that.
 */
function putBy(doc: DocxDocument, ids: number[], op: BlockPlace, own?: Place): Place | undefined {
  for (const [by, after] of [['anchor', 1], ['before', 0], ['near', 1]] as const) {
    const ref = op[by]
    const at = ref !== undefined ? placeOf(doc, ref) : undefined
    if (!at) continue
    if (own && by === 'near' && at.item <= own.item) break
    const g = groupFor(doc, at)
    const i = g.indexOf(ref as number)
    g.splice(i < 0 ? (after ? 0 : g.length) : i + after, 0, ...ids)
    return { item: at.item, ord: at.ord }
  }
  if (own) groupFor(doc, own).unshift(...ids)
  return own
}

/** the longest part of `xs` that never falls, as a set of its indexes */
function rising(xs: number[]): Set<number> {
  const ends: number[] = []
  const prev: number[] = []
  xs.forEach((x, i) => {
    let a = 0
    let b = ends.length
    while (a < b) {
      const m = (a + b) >> 1
      if (xs[ends[m]] <= x) a = m + 1
      else b = m
    }
    prev[i] = a ? ends[a - 1] : -1
    ends[a] = i
  })
  const out = new Set<number>()
  for (let i = ends.length ? ends[ends.length - 1] : -1; i >= 0; i = prev[i]) out.add(i)
  return out
}

/**
 * The paragraph groups as a save writes them, worked out from the order the blocks stand in, which is all the groups
 * edits leave say: two paragraphs joined, and split again by undo, are both at the first one's place, and a bookmark
 * between them (or the edge of a content control), which the editor does not show, would come after both; where an edit
 * put a block differs from one copy of a shared document to another, too.
 *
 * A block of the file is where the file has it, as far as the order allows, and one new to the file where the paragraph
 * is (or was) that it was made from, if that is between the blocks of the file around it. Any other is at the place of
 * the block before it, but in front of the next one after a table of the file or a paragraph that ends a section: what
 * ends there, a bookmark or a content control, ends before it.
 *
 * `ranges`: the body items looked at. All of them give the same (see `unsettled`), which the test compares.
 */
export function settled(doc: DocxDocument, ranges = unsettled(doc)): Map<string, number[]> {
  const out = new Map(doc.groups)
  for (const [from, to] of ranges) {
    const places: Place[] = []
    for (let item = from; item <= to; item++) places.push(...placesIn(doc, item))
    settlePlaces(doc, places, out)
  }
  // (what a cell holds stays in it: each is looked at by itself)
  const cells = new Set<Place[]>()
  for (const [key, g] of doc.groups) {
    const [item, ord] = key.split(':').map(Number)
    const own = ownAt(doc, { item, ord })
    if (own === undefined || !doc.origLoc.get(own)?.inner || (g.length === 1 && g[0] === own)) continue
    const places = cellPlaces(doc, { item, ord })
    if (places.length) cells.add(places)
  }
  for (const places of cells) settlePlaces(doc, places, out)
  return out
}

/**
 * The ranges of body items `settled` has something to work out in, in order (a save after one edit in a long document
 * looks at the few blocks around it). A block no edit moved, with none that belongs on its other side, parts what is
 * before it from what is after: every range begins and ends with such a block's item, or with the body.
 */
function unsettled(doc: DocxDocument): [number, number][] {
  const out: [number, number][] = []
  /** from the item a block stands in now to the one the file has it in */
  const moved: [number, number][] = []
  const emptied = new Set<string>()
  for (const [key, g] of doc.groups) {
    const item = parseInt(key)
    if (!g.length) emptied.add(key)
    else if (g.length > 1 || g[0] !== ownAt(doc, { item, ord: Number(key.slice(key.indexOf(':') + 1)) })) {
      const range: [number, number] = [item, item]
      for (const id of g) {
        const home = id < 0 ? placeOfTable(tableOf(id)).item : (doc.origLoc.get(id)?.item ?? item)
        range[0] = Math.min(range[0], home)
        range[1] = Math.max(range[1], home)
      }
      moved.push(range)
    }
  }
  moved.sort((a, b) => a[0] - b[0])
  /** whether an item none moved in or out of has a block that is where the file has it */
  const holds = (item: number) => placesIn(doc, item).some((p) => !emptied.has(keyOf(p)))
  for (let i = 0; i < moved.length; i++) {
    let [from, to] = moved[i]
    while (from > 0 && !holds(--from));
    for (let ended = false; ; ) {
      if (moved[i + 1]?.[0] <= to) {
        to = Math.max(to, moved[++i][1])
        ended = false
      } else if (ended || to >= doc.items.length - 1) break
      else ended = holds(++to)
    }
    const last = out[out.length - 1]
    if (last && from <= last[1]) last[1] = to
    else out.push([from, to])
  }
  return out
}

/** `settled`, for the places `all`, one after another: puts their groups in `out` */
function settlePlaces(doc: DocxDocument, all: Place[], out: Map<string, number[]>) {
  const places: string[] = []
  const blocks: number[] = []
  /** the file's block → its place, by number */
  const homes = new Map<number, number>()
  for (const p of all) {
    const own = ownAt(doc, p)!
    homes.set(own, places.length)
    places.push(keyOf(p))
    for (const id of doc.groups.get(keyOf(p)) ?? [own]) blocks.push(id)
  }
  const next = places.map((): number[] => [])
  /** whether something may end with block `id` that what is new after it is not in */
  const ends = (id: number) => {
    if (id < 0) return true
    const xml = doc.genXml.get(id)
    return xml !== undefined ? /<(?:[\w.-]+:)?sectPr\b/.test(xml) : (doc.sectFrom.has(id) ? doc.sectFrom.get(id) : ownSect(doc, id)) !== undefined
  }
  const madeAt = (id: number) => {
    const pid = doc.newTables.get(id)?.[0] ?? id
    return homes.get((doc.origLoc.has(pid) ? pid : doc.madeFrom.get(pid)) ?? id)
  }
  /** block → its place: the file's blocks that stay where they are, then what was made from a paragraph whose place is between those */
  const home = new Map<number, number>()
  const settle = (ids: number[], of: (id: number) => number | undefined, from: number, to: number) => {
    const known = ids.filter((id) => of(id)! >= from && of(id)! < to)
    const stay = rising(known.map((id) => of(id)!))
    known.forEach((id, i) => stay.has(i) && home.set(id, of(id)!))
  }
  settle(blocks, (id) => homes.get(id), 0, places.length)
  let run: number[] = []
  let at = 0
  for (const id of [...blocks, undefined]) {
    const own = id === undefined ? places.length : home.get(id)
    if (own === undefined) run.push(id!)
    else {
      settle(run, madeAt, at, own)
      run = []
      at = own
    }
  }
  /** the place of the first block from the `i`th on that has one */
  const ahead: (number | undefined)[] = []
  for (let i = blocks.length - 1; i >= 0; i--) ahead[i] = home.get(blocks[i]) ?? ahead[i + 1]
  at = 0
  /** whether what is new goes on to the next block that has a place: at the start, and after a block that `ends` something, all its parts */
  let over = true
  blocks.forEach((id, i) => {
    const to = home.get(id) ?? (over ? ahead[i] : undefined) ?? at
    const then = blocks[i + 1]
    // (not looked at when a block of the file follows, as nearly everywhere)
    over = !(homes.has(then) && home.has(then)) && (ends(id) || (over && to === at && !homes.has(id)))
    next[(at = to)].push(id)
  })
  places.forEach((key, i) => {
    if (out.has(key) || next[i].length !== 1 || homes.get(next[i][0]) !== i) out.set(key, next[i])
  })
}

function detach(doc: DocxDocument, pid: number) {
  const inf = doc.info.get(pid)
  if (!inf) return
  const g = groupFor(doc, inf)
  const i = g.indexOf(pid)
  if (i >= 0) g.splice(i, 1)
}

/**
 * Throws for ids of paragraphs, and of the table new to the file they are in, that would be taken for something else: a
 * table of the file (`fileTable`), or the table for a paragraph in itself.
 */
function checkIds(pids: number[], tid?: number) {
  if (pids.some((pid) => !isBlockId(pid) || pid === tid) || (tid !== undefined && !isBlockId(tid))) throw new Error('Not the id of a paragraph or a new table')
}

/** notes what a paragraph is made from (see `DocxDocument.madeFrom`) */
function made(doc: DocxDocument, { pid, from }: ParaSpec) {
  if (from !== pid) doc.madeFrom.set(pid, from)
  else doc.madeFrom.delete(pid)
}

export async function applyEdit(doc: DocxDocument, op: EditOp): Promise<EditResult> {
  if (!doc.ready) throw new Error('Document is still loading')
  const anchor = doc.info.get(op.anchor)
  if (!anchor) throw new Error(`Unknown paragraph ${op.anchor}`)
  checkIds(op.list.map((x) => x.pid))
  doc.markEdited()
  // list numbering only needs recomputing when list paragraphs or paragraph properties are involved
  const involved = [op.anchor, ...op.list.map((x) => x.pid), ...(op.remove ?? [])]
  await pastedLists(doc, op.list)
  const listy = op.list.some(mayList) || involved.some((pid) => doc.info.get(pid)?.num)
  const listPids = op.list.map((s) => s.pid)
  const noted = notesIn(doc, op.beside ? listPids : [op.anchor, ...(op.remove ?? [])])
  for (const pid of [...listPids, ...(op.remove ?? [])]) if (pid !== op.anchor || op.beside) detach(doc, pid)
  let at: Place = anchor
  const group = op.beside ? [] : groupFor(doc, at)
  const idx = group.indexOf(op.anchor)
  if (op.beside) {
    const put = putBy(doc, listPids, op.beside)
    // (no block next to them has a place: where the file had them)
    if (put) at = put
    else groupFor(doc, at).unshift(...listPids)
  } else if (idx >= 0) {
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
  for (const pid of [...(op.beside ? [] : [op.anchor]), ...(op.remove ?? [])]) {
    if (listPids.includes(pid)) continue
    doc.genXml.delete(pid)
    doc.sectFrom.delete(pid)
    doc.genSect.delete(pid)
  }

  const { item, ord } = at
  const blocks: Record<number, Block[]> = {}
  for (const spec of op.list) {
    const prev = doc.info.get(spec.pid)
    const x = await paraXml(doc, spec)
    keepPara(doc, spec.pid, x)
    const inBoxes = boxParas(doc, spec, x.file)
    // (what a table style gives it is that of the cell it is in now, not of the place it was made at)
    const { blocks: bl, rec } = doc.reconvert(spec.pid, x.xml, x.map, op.beside ? undefined : anchor.layer, prev?.marker, x.file, inBoxes.map((b) => b.id), x.typed)
    if (convertsBoxes(doc, spec.pid, inBoxes, !!op.want)) blocks[spec.pid] = bl
    doc.info.set(spec.pid, { ...rec, item, ord, marker: prev?.marker, lst: prev?.lst })
    made(doc, spec)
    if (turnsPrompt(doc, spec.pid, x.unasked) || op.want) blocks[spec.pid] = bl
  }
  // (text typed beside a reference does not move it)
  const still = !op.beside && !op.remove?.length && listPids.length === 1 && listPids[0] === op.anchor
  return { ...editResult(doc, blocks, listy || op.list.some((x) => doc.info.get(x.pid)?.num)), ...recounted(doc, noted, listPids, still) }
}

/** the references to notes in these paragraphs, in order */
const notesIn = (doc: DocxDocument, pids: number[]) => pids.flatMap((pid) => doc.info.get(pid)?.notes ?? [])

/**
 * What the references to notes show after an edit that had `was` in the paragraphs it wrote and has `pids` now: counted
 * again where it took one out, brought one in or may have moved one (`still`: these paragraphs stand where they did).
 * Those of `pids` are told in any case then: the editor may hold them with the number they had where they come from.
 */
function recounted(doc: DocxDocument, was: NoteMark[], pids: number[], still: boolean): Pick<EditResult, 'notes'> {
  const now = notesIn(doc, pids)
  if ((!was.length && !now.length) || (still && JSON.stringify(was) === JSON.stringify(now))) return {}
  const changed = doc.recountNotes()
  for (const { ref, own } of now) if (own === undefined) changed.set(noteKey(ref), doc.noteText(...ref)!)
  return changed.size ? { notes: Object.fromEntries(changed) } : {}
}

/** The answer to an edit: the blocks converted, and the list markers it changed anywhere (`listy`: it may have), those of `also` in any case. */
export function editResult(doc: DocxDocument, blocks: Record<number, Block[]>, listy: boolean, also: number[] = []): EditResult {
  const changed = listy ? doc.recomputeMarkers() : new Map()
  for (const pid of also) if (doc.info.get(pid)?.num) changed.set(pid, doc.info.get(pid)!)
  const markers: EditResult['markers'] = {}
  for (const [pid, inf] of changed) markers[pid] = inf.marker ? { ...inf.marker, lst: inf.lst } : null
  // (a paragraph in a box that is not counted by an id of its own, outside the tables written again: as the file's)
  for (const list of doc.boxParas.values())
    for (const { id, of } of list) if (id !== undefined && id !== of && !doc.info.has(id) && markers[of!] !== undefined) markers[id] = markers[of!]
  // returned blocks carry the final markers, and what is in their text boxes too
  for (const [pid, bl] of Object.entries(blocks)) {
    const inf = doc.info.get(Number(pid))
    markBoxes(doc, bl, doc.boxParas.get(Number(pid)) ?? [])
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
  // (the elements `imageRunXml` writes, their name ending in the same placeholder or in none: the alt text stays)
  return xml.replace(inTags(`(<(?:wp:docPr|pic:cNvPr) id=")${DRAWING_SLOT}(\\d+\\.\\d+)(" name="[^"]*)(?=")`), (all: string, head?: string, key?: string, name?: string) => {
    if (!head) return all
    let id = given.get(key!)
    if (id === undefined) given.set(key!, (id = n++))
    const tail = ` ${DRAWING_SLOT}${key}`
    return head + id + (name!.endsWith(tail) ? `${name!.slice(0, -tail.length)} ${id}` : name)
  })
}

/** pt in one of each unit a VML style gives a length in, as the parser reads it (a bare number: as px) */
const VML_UNIT: Record<string, number> = dict({ pt: 1, in: 72, px: 0.75, cm: 72 / 2.54, mm: 72 / 25.4, '': 0.75 })

/** a `v:shape` style with its width or height set, in the unit it was written in; the rest of it as it was */
function vmlLength(style: string, prop: 'width' | 'height', pt: number): string {
  const re = new RegExp(`((?:^|;)\\s*${prop}\\s*:\\s*)[\\d.]+\\s*(pt|in|px|cm|mm)?`, 'i')
  const m = re.exec(style)
  if (!m) return `${style.replace(/;?\s*$/, '')}${style.trim() ? ';' : ''}${prop}:${+pt.toFixed(2)}pt`
  const unit = m[2] ?? ''
  return style.replace(re, (_, head: string) => `${head}${+(pt / VML_UNIT[unit.toLowerCase()]).toFixed(4)}${unit}`)
}

/**
 * The edit of a picture written as VML (`w:pict`, or the preview of a `w:object`, whose embedded object and own size
 * stay): its size in the style of the shape, its alternative text on the shape, another picture in `v:imagedata`.
 */
function editVmlPicture(shape: RNode, data: RNode, run: { size?: [number, number]; alt?: string; rid?: string }) {
  if (run.size?.every((v) => Number.isFinite(v) && v > 0)) {
    const style = getAttr(shape, 'style') ?? ''
    setAttr(shape, 'style', vmlLength(vmlLength(style, 'width', run.size[0]), 'height', run.size[1]))
  }
  if (run.alt !== undefined) setAttr(shape, 'alt', run.alt || undefined)
  if (run.rid) {
    const id = /([\w.-]+):id\s*=/.exec(data.a)
    setAttr(data, id ? `${id[1]}:id` : 'r:id', run.rid)
    // (what was said of the old picture: its name, the file it was linked to, its cut)
    for (const [, name] of [...data.a.matchAll(/\s([\w.-]+:(?:title|href))\s*=/g)]) setAttr(data, name, undefined)
    for (const side of ['left', 'top', 'right', 'bottom']) setAttr(data, 'crop' + side, undefined)
  }
}

/** the start tags that carry what names a picture or an object: a drawing's `docPr`, a VML shape, an embedded object */
const NAMING = /<(?:(?:[\w.-]+:)?docPr|v:(?:shape|rect|roundrect|oval|line|polyline|curve|arc|image|group)|o:OLEObject)(?=[\s/>])(?:[^>"']|"[^"]*"|'[^']*')*>/g

const attr = (tag: string, name: string) => new RegExp(`(\\s${name}\\s*=\\s*["'])([^"']*)`).exec(tag)?.[2]
const withAttr = (tag: string, name: string, value: string) => tag.replace(new RegExp(`(\\s${name}\\s*=\\s*["'])[^"']*`), (_, head: string) => head + value)

/** the relationship types of a part one frame has for itself (`customXml`: ink). A picture, a link and a note's part are shared */
const FRAMES_OWN = /\/(chart|chartEx|diagramData|diagramLayout|diagramQuickStyle|diagramColors|oleObject|package|control|customXml|ink)$/
/** what such a part names that stays shared by its copies */
const SHARED_BY_COPIES = /\/(image|hyperlink)$/
const REL_ATTR = /(\s[\w.-]+:(?:id|dm|lo|qs|cs|embed|link|pict)\s*=\s*)(["'])([^"']*)\2/g
const FRAME_TAG = inTags(`<(\\/?)((?:[\\w.-]+:)?[\\w.-]+)((?:\\s+[^\\s=<>\\/]+\\s*=\\s*(?:"[^"]*"|'[^']*'))*)\\s*(\\/?)>`)

/**
 * The parts that only one frame may name (a chart, the parts of a SmartArt, an embedded object, a control, ink): each
 * frame more than the file has of one gets a copy, with the parts that part has of its own. Word does not open a file
 * in which two frames name one chart, as a cut and paste leaves it while changes are tracked (the deleted frame and the
 * inserted one). The first frame in the order they stand keeps the file's part, so that every copy of a room writes
 * the same. The two branches of an `mc:AlternateContent` are one frame.
 */
async function ownFrameParts(pkg: OpcPackage, doc: DocxDocument, xml: string): Promise<string> {
  const rels = await pkg.rels(doc.mainPath)
  const owned = new Set([...rels.values()].filter((r) => !r.external && FRAMES_OWN.test(r.type) && pkg.has(r.target)).map((r) => r.id))
  if (!owned.size) return xml
  const count = (text: string, into: Map<string, number>) => {
    for (const m of text.matchAll(REL_ATTR)) if (owned.has(m[3])) into.set(m[3], (into.get(m[3]) ?? 0) + 1)
    return into
  }
  const had = new Map<string, number>()
  // (as `met` does below: a fallback says its choice again)
  for (const item of doc.items) count(item.replace(/<((?:[\w.-]+:)?Fallback)[ >][^]*?<\/\1>/g, ''), had)
  const now = count(xml, new Map())
  const allowed = (id: string) => Math.max(1, had.get(id) ?? 0)
  if (![...now].some(([id, n]) => n > allowed(id))) return xml

  /** a copy of the part relationship `id` names, by the id of a relationship of its own */
  const copy = async (id: string): Promise<string> => {
    const r = rels.get(id)!
    const made = new Map<string, string>()
    const part = await pkg.clonePart(r.target, (t) => !SHARED_BY_COPIES.test(t), made)
    // (a diagram's drawing is named by its data, by the id the main part has for it)
    if (r.type.endsWith('/diagramData')) {
      const data = await pkg.text(part)
      const drawing = rels.get(/\brelId\s*=\s*["']([^"']+)["']/.exec(data)?.[1] ?? '')
      if (drawing && !drawing.external && drawing.type.endsWith('/diagramDrawing') && pkg.has(drawing.target)) {
        const own = await pkg.addRel(doc.mainPath, drawing.type, await pkg.clonePart(drawing.target, (t) => !SHARED_BY_COPIES.test(t), made))
        pkg.setPart(part, data.replace(/(\brelId\s*=\s*["'])[^"']+/, `$1${own}`))
      }
    }
    return pkg.addRel(doc.mainPath, r.type, part)
  }

  const met = new Map<string, number>()
  /** for each mc:AlternateContent open: what its choice made of each id, for its fallback to say the same */
  const alts: { made: Map<string, string>; fallback?: boolean }[] = []
  let out = ''
  let from = 0
  for (const m of xml.matchAll(FRAME_TAG)) {
    const [tag, close, name] = m
    if (name === undefined) continue
    const l = local(name)
    if (l === 'AlternateContent') close ? alts.pop() : tag.endsWith('/>') || alts.push({ made: new Map() })
    else if (l === 'Fallback' && alts.length) alts[alts.length - 1].fallback = !close
    if (close) continue
    let next = tag
    for (const a of tag.matchAll(REL_ATTR)) {
      const id = a[3]
      if (!owned.has(id)) continue
      const alt = [...alts].reverse().find((x) => x.fallback)
      let as = alt?.made.get(id)
      if (!alt) {
        met.set(id, (met.get(id) ?? 0) + 1)
        as = met.get(id)! > allowed(id) ? await copy(id) : id
        if (alts.length) alts[alts.length - 1].made.set(id, as)
      }
      if (as && as !== id) next = next.replace(a[0], `${a[1]}${a[2]}${as}${a[2]}`)
    }
    if (next === tag) continue
    out += xml.slice(from, m.index) + next
    from = m.index + tag.length
  }
  return from ? out + xml.slice(from) : xml
}

/**
 * A picture or an embedded object of the file pasted beside itself is its own XML again. Each one more than the file has
 * gets an id of its own (a drawing's, a VML shape's and what points at that, an object's: Word wants them distinct).
 * What parts it has of its own are copied by `ownFrameParts`.
 */
function ownCopies(doc: DocxDocument, xml: string): string {
  const had = new Map<string, number>()
  const used = new Set<string>()
  // (what a tag is told by: the kind of name, and the name)
  const names = (tag: string): [string, string | undefined][] =>
    tag.startsWith('<o:') ? [['object', attr(tag, 'ObjectID')]] : [[tag.startsWith('<v:') ? 'shape' : 'drawing', attr(tag, 'id')]]
  for (const item of doc.items)
    for (const [tag] of item.matchAll(NAMING))
      for (const [kind, name] of names(tag)) {
        if (name === undefined) continue
        had.set(`${kind} ${name}`, (had.get(`${kind} ${name}`) ?? 0) + 1)
        used.add(name)
      }
  const tags = [...xml.matchAll(NAMING)]
  for (const [tag] of tags) for (const name of [attr(tag, 'id'), attr(tag, 'o:spid'), attr(tag, 'ObjectID')]) if (name !== undefined) used.add(name)
  const met = new Map<string, number>()
  const more = (kind: string, name: string | undefined) => {
    if (name === undefined) return false
    const n = (met.get(`${kind} ${name}`) ?? 0) + 1
    met.set(`${kind} ${name}`, n)
    return n > Math.max(1, had.get(`${kind} ${name}`) ?? 0)
  }
  let next = 7001
  const fresh = (prefix: string) => {
    while (used.has(prefix + next)) next++
    used.add(prefix + next)
    return prefix + next
  }
  // the name each shape met last goes by now: what points at it (`ShapeID`) follows it
  const shapes = new Map<string, string>()
  let out = ''
  let from = 0
  for (const m of tags) {
    let tag = m[0]
    if (tag.startsWith('<v:')) {
      const id = attr(tag, 'id')
      const now = more('shape', id) ? fresh(/^(_x0000_[a-z])\d+$/.exec(id!)?.[1] ?? `${id}_`) : id
      if (id !== undefined) shapes.set(id, now!)
      if (now !== id) {
        tag = withAttr(tag, 'id', now!)
        if (attr(tag, 'o:spid') !== undefined) tag = withAttr(tag, 'o:spid', fresh('_x0000_s'))
      }
    } else if (tag.startsWith('<o:')) {
      const shape = attr(tag, 'ShapeID')
      if (shape !== undefined && shapes.has(shape)) tag = withAttr(tag, 'ShapeID', shapes.get(shape)!)
      if (more('object', attr(tag, 'ObjectID'))) tag = withAttr(tag, 'ObjectID', fresh('_'))
    } else if (more('drawing', attr(tag, 'id'))) tag = withAttr(tag, 'id', fresh(''))
    out += xml.slice(from, m.index) + tag
    from = m.index + m[0].length
  }
  return out + xml.slice(from)
}

/** the `mc:AlternateContent` below `n` of which a reader that understands `understood` takes the Fallback */
function unreadChoices(n: RNode, understood: ReadonlySet<string>, out: { parent: RNode; alt: RNode; choice: RNode; fallback: RNode }[] = []) {
  for (const c of n.c) {
    if (!isNode(c)) continue
    const taken = local(c.q) === 'AlternateContent' ? takenBranch(c, understood) : undefined
    const choice = taken && local(taken.q) === 'Fallback' ? kidOf(c, 'Choice') : undefined
    if (choice) out.push({ parent: n, alt: c, choice, fallback: taken! })
    else unreadChoices(c, understood, out)
  }
  return out
}

/** the first id after those of the drawings of the body as the file has it (7001 at least, as the editor always wrote) */
function drawingBase(doc: DocxDocument): number {
  let max = 7000
  for (const item of doc.items) for (const m of item.matchAll(/<(?:\w+:)?docPr\b[^>]*?\sid\s*=\s*["'](\d{1,9})["']/g)) max = Math.max(max, Number(m[1]))
  return max + 1
}

function imageRunXml(W: string, rid: string, w: number, h: number, id: string, name = 'Picture', alt?: string, svg?: string): string {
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
    `<pic:blipFill><a:blip r:embed="${rid}"${svg ? `>${svgBlipExt(svg)}</a:blip>` : '/>'}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></${W}drawing></${W}r>`
  )
}

/**
 * Makes `a:blip` show the picture `rid` (`svg`: its SVG version). Where that is another picture than the blip had, what
 * the old one had beside it (its SVG, the layers of its effects) goes: Word would draw the SVG in place of the new one.
 */
function replaceBlip(blip: RNode, rid: string, svg: string | undefined) {
  const m = /([\w.-]+):embed\s*=/.exec(blip.a)
  const embed = m ? `${m[1]}:embed` : 'r:embed'
  if (getAttr(blip, embed) === rid) return
  setAttr(blip, embed, rid)
  const list = kidOf(blip, 'extLst')
  if (list) list.c = list.c.filter((c) => !(isNode(c) && /:(?:embed|link)\s*=/.test(serialize(c))))
  if (list && !list.c.some(isNode)) blip.c = blip.c.filter((c) => c !== list)
  if (!svg) return
  const added = rootEl(parseRaw(svgBlipExt(svg)))!
  const into = kidOf(blip, 'extLst')
  if (into) into.c.push(...added.c)
  else blip.c.push(added)
  blip.self = false
}

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const HYPERLINK_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const IMG_TYPES: Record<string, string> = dict({ png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' })

/**
 * Adds an image part to the document; returns its relationship id and part path. `svg`: the picture is an SVG and
 * `bytes` its raster, which the file names first (Word and every other program draw it), the SVG beside it.
 */
export async function addImage(doc: DocxDocument, bytes: Uint8Array, ext: string, svg?: Uint8Array): Promise<{ rid: string; path: string }> {
  const beside = svg && (await addImage(doc, svg, 'svg'))
  ext = ext.toLowerCase().replace('jpeg', 'jpg')
  if (!IMG_TYPES[ext]) throw new Error(`Unsupported image type .${ext}`)
  // (the raster of an SVG is named for that SVG too: another that draws the same, or the raster inserted by itself,
  // is another picture of the document)
  const path = doc.pkg.contentName('word/media', svg ? `image-${hexOf(hash128Bytes(svg), 16)}` : 'image', bytes, ext)
  doc.pkg.setPart(path, bytes)
  await doc.pkg.ensureDefaultType(ext, IMG_TYPES[ext])
  const rid = await doc.pkg.addRel(doc.mainPath, IMAGE_REL, path)
  doc.rels = await doc.pkg.rels(doc.mainPath)
  if (beside) doc.svgOf.set(rid, beside.rid)
  doc.markEdited()
  return { rid, path }
}

/** The run link key of a link to `url`: an external relationship ('r:rIdN'), or a place in the document ('a:name'). */
export async function addLink(doc: DocxDocument, url: string): Promise<string> {
  // the file is read by other programs: a link that runs code (javascript:, data:…) is not written into it
  if (!safeHref(url)) throw new Error('This link cannot be used: a document takes web, mail and phone links, and files by a relative path')
  const place = anchorName(url)
  if (place) return 'a:' + place
  const rid = await doc.pkg.addRel(doc.mainPath, HYPERLINK_REL, url, true)
  doc.rels = await doc.pkg.rels(doc.mainPath)
  return 'r:' + rid
}

// ---------------------------------------------------------------- tables

// (a name of the model that is not one of CSS is Word's own)
const CSS_TO_LINE: Record<string, string> = dict({ solid: 'single', ridge: 'threeDEmboss', groove: 'threeDEngrave' })

/** a border element from a CSS line ('0.5pt solid #000000', 'none') */
export function borderXml(W: string, side: string, css: string): string {
  const m = /^([\d.]+)pt\s+(\w+)\s+(#[0-9a-fA-F]{6}|\w+)/.exec(css.trim())
  if (!m || css.trim() === 'none') return `<${W}${side} ${W}val="nil"/>`
  const style = styleOf(CSS_TO_LINE[m[2]] ?? m[2])
  // (the CSS width is that of the whole border, w:sz that of one of its lines)
  const sz = Math.max(2, Math.min(96, Math.round(sizeOf(style, Number(m[1])) * 8)))
  const color = m[3].startsWith('#') ? m[3].slice(1).toUpperCase() : 'auto'
  return `<${W}${side} ${W}val="${style === 'solid' ? 'single' : style}" ${W}sz="${sz}" ${W}space="0" ${W}color="${color}"/>`
}

/** whether a child of a `wp:anchor` says its size as a share of the page: `wp14:sizeRelH`, `sizeRelV`, or a choice of them */
const saysShare = (c: RChild): boolean =>
  isNode(c) && (/^sizeRel[HV]$/.test(local(c.q)) || (local(c.q) === 'AlternateContent' && kidsOf(c).every((branch) => kidsOf(branch).every(saysShare))))

/** the tracked changes a cell, a row, its table properties and a paragraph's can hold: each has an id of its own */
const CELL_CHANGES = new Set(['cellIns', 'cellDel', 'cellMerge', 'tcPrChange'])
const ROW_CHANGES = new Set(['ins', 'del', 'trPrChange', 'tblPrExChange'])
const PARA_CHANGES = new Set(['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange'])
const attrNames = (n: RNode) => [...n.a.matchAll(/([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)].map((m) => m[1])
/** whether `rPr` says nothing of how text looks: at most its language, which script its signs are of, and what is tracked */
const noLook = (rPr: RNode | undefined) =>
  kidsOf(rPr).every((c) => {
    const l = local(c.q)
    return l === 'lang' || l === 'noProof' || PARA_CHANGES.has(l) || (l === 'rFonts' && attrNames(c).every((n) => local(n) === 'hint'))
  })
/** the elements of a run's properties that say something for each script on its own: one of them can say it of a part only */
const BY_SCRIPT = new Set(['rFonts', 'lang'])
/** what `over` says, and for the scripts it says nothing of what `under` does. A font by its name and one of the theme (`w:ascii`, `w:asciiTheme`) take each other's place. */
function overAttrs(under: RNode | undefined, over: RNode): RNode {
  if (!under) return over
  const out = clone(under)
  const script = (n: string) => local(n).replace(/theme$/i, '')
  const names = attrNames(over)
  for (const n of attrNames(under)) if (!names.includes(n) && names.some((x) => script(x) === script(n))) setAttr(out, n, undefined)
  for (const n of names) setAttr(out, n, getAttr(over, n))
  return out
}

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

/** the elements around blocks that the editor does not show, and what they hold beside blocks (see `Converter.blocks`) */
const BLOCK_WRAPS = new Set(['sdt', 'sdtContent', 'customXml', 'ins', 'smartTag'])
const NO_BLOCKS = new Set(['sdtPr', 'sdtEndPr', 'customXmlPr', 'smartTagPr', 'proofErr', ...START_MARKS, ...END_MARKS])

/** the element each element around `units` (rows, cells or blocks among `nodes`), and each unit, is in: not looked for inside them */
function parentsOf(nodes: RChild[], units: { has(n: RNode): boolean }, parent?: RNode, into = new Map<RNode, RNode>()): Map<RNode, RNode> {
  for (const n of nodes) {
    if (!isNode(n)) continue
    if (parent) into.set(n, parent)
    const l = local(n.q)
    if (l !== 'p' && l !== 'tbl' && !units.has(n)) parentsOf(n.c, units, n, into)
  }
  return into
}

/** whether it is a block or holds one: not a mark, a comment or space (XML put in for a paragraph or a table is) */
const hasBlock = (c: RChild): boolean =>
  isNode(c) ? !NO_BLOCKS.has(local(c.q)) && (!BLOCK_WRAPS.has(local(c.q)) || c.c.some(hasBlock)) : !!c.trim() && !/^<(?:!--|\?)/.test(c)

/** the bookmarks and other marks between the blocks of an element, taken out of it */
const marksOf = (n: RNode): RNode[] =>
  kidsOf(n)
    .flatMap((c) => (BLOCK_WRAPS.has(local(c.q)) ? marksOf(c) : START_MARKS.has(local(c.q)) || END_MARKS.has(local(c.q)) ? [c] : []))
    .map((c) => takenOut(c, n))

/** what a table, a row, a cell or a body item holds has, one after another: rows, cells, or paragraphs and tables */
interface Unit {
  /** the one of the source it is; none: new */
  of?: RNode
  xml: RChild
  /** a new paragraph of a cell: the one of the source it is made from */
  by?: RNode
  /** a new row made like one that is an item of a repeating section: that item's control, for it to be an item too */
  item?: RNode
}

/** whether `n` is a content control of the kind `kind`, as its properties say */
const isControl = (n: RNode | undefined, kind: string): boolean => !!n && local(n.q) === 'sdt' && !!kidOf(kidOf(n, 'sdtPr'), kind)

/** whether the content control `n` shows its prompt: what the file has in it is that, not an answer */
const showsPrompt = (n: RNode): boolean => isControl(n, 'showingPlcHdr')

/** a content control around paragraphs (or cells, rows) that shows its prompt */
interface Prompt {
  /** which of its item's controls it is (see `heldControls`) */
  control: number
  id?: string
  pids: number[]
  /** the paragraphs that are the prompt: those in its style, all of them where none is */
  own: Set<number>
  /** none is in the style */
  plain: boolean
}
const controlId = (n: RNode): string | undefined => {
  const id = kidOf(kidOf(n, 'sdtPr'), 'id')
  return id && getAttr(id, 'val', true)
}
/** whether text in paragraph `p` is in the style of a prompt */
const hasPromptText = (doc: DocxDocument, p: RNode): boolean => collectRunsRaw(p).some((r) => hasPromptStyle(kidOf(r, 'rPr'), doc.styles) && textIn(r) !== '')
/** (of an item: all of them, and those around each paragraph) */
const promptCache = new WeakMap<DocxDocument, { of: Map<number, { list: Prompt[]; at: Map<number, Prompt[]> }>; text: Map<number, string>; unasked: Map<number, number> }>()
const promptsKept = (doc: DocxDocument) => {
  let m = promptCache.get(doc)
  if (!m) promptCache.set(doc, (m = { of: new Map(), text: new Map(), unasked: new Map() }))
  return m
}

/**
 * Whether paragraph `pid` is converted for the editor because a prompt in it came or went: the look of its text is
 * another one then, which only the worker knows (once: an answer written over since is asked for again, see `overtaken`)
 */
function turnsPrompt(doc: DocxDocument, pid: number, unasked = 0): boolean {
  const kept = promptsKept(doc).unasked
  if ((kept.get(pid) ?? 0) === unasked) return false
  kept.set(pid, unasked)
  return true
}

/** the prompts of item `item` of the file that are whole paragraphs */
function promptsOf(doc: DocxDocument, item: number): { list: Prompt[]; at: Map<number, Prompt[]> } {
  const { of } = promptsKept(doc)
  let out = of.get(item)
  if (out) return out
  of.set(item, (out = { list: [], at: new Map() }))
  if (!/showingPlcHdr/.test(doc.items[item] ?? '')) return out
  const nodes = parseItem(doc, item)
  const pids = new Map(collectParasRaw(nodes).map((loc, ord) => [loc.node, doc.ordPid.get(`${item}:${ord}`)]))
  for (const [control, n] of [...heldControls(nodes)].entries())
    if (showsPrompt(n)) {
      const paras = collectParasRaw([n]).flatMap(({ node }) => (pids.has(node) ? [{ node, pid: pids.get(node)! }] : []))
      const own = paras.filter((x) => hasPromptText(doc, x.node))
      const prompt: Prompt = { control, id: controlId(n), pids: paras.map((x) => x.pid), own: new Set((own.length ? own : paras).map((x) => x.pid)), plain: !own.length }
      out.list.push(prompt)
      for (const pid of prompt.pids) out.at.set(pid, [...(out.at.get(pid) ?? []), prompt])
    }
  return out
}
const promptsAt = (doc: DocxDocument, pid: number): Prompt[] => {
  const at = doc.origLoc.get(pid)
  return (at && promptsOf(doc, at.item).at.get(pid)) ?? []
}

/** the text of a paragraph as an edit says it */
const specText = (spec: ParaSpec): string => spec.parts.map((part) => (part as SpecRun[]).map((run) => ('obj' in run ? '' : run.text)).join('')).join('')

/** the text of paragraph `pid` of the file, as an edit that changes nothing says it */
async function promptText(doc: DocxDocument, pid: number): Promise<string> {
  const { text } = promptsKept(doc)
  let out = text.get(pid)
  if (out === undefined) {
    const orig = origPara(doc, pid)!
    const parts = doc.reconvert(pid, serialize(orig), srcMap(pid, orig), doc.info.get(pid)?.layer, undefined, true).blocks.filter((b): b is Paragraph => b.t === 'p')
    text.set(pid, (out = parts.length ? specText(paraSpec(parts)) : ''))
  }
  return out
}

/** a paragraph in a control: by its id, or as it stands in XML that was not written again */
type Held = number | RNode

/**
 * The paragraphs in `nodes`, those of each table cell on their own. `of`: what a node or a text stands for, paragraphs
 * or other nodes in its place (undefined: what is in it)
 */
function flowsIn(nodes: RChild[], of: (x: RChild) => { held: Held[] } | { nodes: RChild[] } | undefined): Held[][] {
  const first: Held[] = []
  const out = [first]
  const rec = (x: RChild, flow: Held[]) => {
    const what = of(x)
    if (what && 'held' in what) return void flow.push(...what.held)
    if (!what && !isNode(x)) return
    if (!what && local((x as RNode).q) === 'tc') out.push((flow = []))
    for (const c of what ? what.nodes : (x as RNode).c) rec(c, flow)
  }
  for (const x of nodes) rec(x, first)
  return out
}
/** the same of a table written again, whose paragraphs are slots */
const inSlots = (x: RChild) => (!isNode(x) ? { held: Array.from(x.matchAll(SLOT_RE), (m) => Number(m[1])) } : local(x.q) === 'p' ? { held: [x] } : undefined)

/**
 * Whether the prompt `was` still stands in its control, which has the paragraphs `flows` now: one of its own at least is
 * there, and none of them says something else. What was put beside it in the same cell is an answer when there is text in
 * it; what stands in other cells is none of the prompt's (a control around a row).
 */
function promptStands(doc: DocxDocument, was: Prompt | undefined, flows: Held[][]): boolean {
  let stands = false
  for (const flow of flows) {
    const isOwn = (x: Held) => (typeof x === 'number' ? !!was?.own.has(x) : was?.plain || hasPromptText(doc, x))
    if (!flow.some(isOwn)) continue
    /** the paragraphs that are empty now and what each said, and the text of those that are not of the file */
    const left: { text: string; own: boolean }[] = []
    const put: string[] = []
    for (const x of flow) {
      const orig = typeof x === 'number' ? origPara(doc, x) : undefined
      const said = orig && textIn(orig)
      const p = typeof x !== 'number' ? undefined : doc.genXml.has(x) ? rootEl(parseRaw(doc.genXml.get(x)!)) : undefined
      const text = p ? textIn(p) : said
      if (text === said) stands ||= isOwn(x)
      else if (text !== '' || collectRunsRaw(p!).length) {
        if (isOwn(x)) return false
        put.push(text!)
      } else if (said !== undefined) left.push({ text: said, own: isOwn(x) })
    }
    // (moved down by Enter before it)
    for (const text of put) {
      const i = left.findIndex((x) => x.text === text)
      if (i < 0) return false
      stands ||= left.splice(i, 1)[0].own
    }
  }
  return stands
}

/** the control `n` does not show its prompt any more */
const noPrompt = (n: RNode) => removeKids(kidOf(n, 'sdtPr')!, 'showingPlcHdr')

/** the id a content control the editor made is written with until the save numbers it (see `numberNewControls`) */
const CONTROL_SLOT = 'sdt:new'

/** `xml` in a control of its own like `item`, one of a repeating section: with an id of its own, none of its content */
function itemLike(item: RNode, xml: RChild): string {
  const c = item.c.flatMap((k): RChild[] => {
    if (!isNode(k)) return []
    if (local(k.q) === 'sdtContent') return [{ ...k, c: [xml], self: false }]
    const pr = clone(k)
    removeKids(pr, 'showingPlcHdr')
    for (const n of kidsOf(pr, 'rPr')) removeKids(n, 'rPrChange')
    for (const id of kidsOf(pr, 'id')) setAttr(id, prefixOf(id.q) + 'val', CONTROL_SLOT)
    return [pr]
  })
  return serialize({ ...item, c, self: false })
}

/** the ids the content controls of `xml` have */
const controlIds = (xml: string): number[] => [...xml.matchAll(/<(?:[\w.-]+:)?id\s+(?:[\w.-]+:)?val\s*=\s*["'](-?\d+)["']/g)].map((m) => Number(m[1]))

/** the new content controls numbered in the order they stand in `xml`, with ids no control of the body or of another part (`others`) has */
async function numberNewControls(xml: string, others: () => Promise<string[]>): Promise<string> {
  if (!xml.includes(`"${CONTROL_SLOT}"`)) return xml
  const used = new Set([xml, ...(await others())].flatMap(controlIds))
  let n = 0
  for (const id of used) if (id > n && id < 0x7fffffff - used.size) n = id
  return xml.replace(inTags(`(<(?:[\\w.-]+:)?id\\s+(?:[\\w.-]+:)?val=")${CONTROL_SLOT}(?=")`), (all: string, head?: string) => {
    if (!head) return all
    do n++
    while (used.has(n))
    return `${head}${n}`
  })
}

/**
 * `nodes` with its `units` now being `next`, in that order: all that is around and between them stays (content controls,
 * bookmarks and other marks, whatever the editor does not show). A unit of `next` stands where it did. One that is not
 * there any more leaves `left`, and a control (or the like) left with no block in it goes too: the marks in it stay,
 * without it. A new one goes beside its neighbour: `within` what that one is in, as a paragraph typed after another
 * does (or where the one it is made from was, if that is between its neighbours: as `settled` has it), or else outside
 * what only that neighbour is in, as a new row or cell is no part of the control of the next one.
 */
function rewrite(nodes: RChild[], units: RNode[], next: Unit[], left: (gone: RNode) => RChild[], within = false): RChild[] {
  const index = new Map(units.map((n, i) => [n, i]))
  const known = [...new Map(next.flatMap((x) => (x.of && index.has(x.of) ? [[x.of, x]] : []))).values()]
  // (no unit moves; one that would is written anew where it stands now)
  const stay = rising(known.map((x) => index.get(x.of!)!))
  const kept = new Set(known.filter((_, i) => stay.has(i)))
  const parents = parentsOf(nodes, index)
  const now = new Map<RNode, RChild>()
  const before = new Map<RNode, RChild[]>()
  const after = new Map<RNode, RChild[]>()
  const put = (map: Map<RNode, RChild[]>, at: RNode, list: RChild[]) => {
    const had = map.get(at)
    if (had) for (const x of list) had.push(x)
    else map.set(at, list)
  }
  const outermost = (n: RNode) => {
    for (let p = parents.get(n); p; p = parents.get(p)) n = p
    return n
  }
  const end: RChild[] = []
  let prev: RNode | undefined
  let news: Unit[] = []
  /** the child of `content` that `n` is, or is in */
  const childOf = (n: RNode | undefined, content: RNode) => {
    while (n && parents.get(n) !== content) n = parents.get(n)
    return n
  }
  /**
   * The new ones of `news` that are items of a repeating section and stand beside one of its items go into it, each in a
   * control of its own: those after `prev` while the section has that, those before `following` likewise. (Between two
   * rows of one item they are part of that one.)
   */
  const asItems = (following?: RNode) => {
    const beside = (x: Unit, neighbour: RNode | undefined, other: RNode | undefined) => {
      const content = x.item && parents.get(x.item)
      const at = content && childOf(neighbour, content)
      return at && at !== childOf(other, content) ? at : undefined
    }
    let from = 0
    for (let at: RNode | undefined; from < news.length && (at = beside(news[from], prev, following)); from++) put(after, at, [itemLike(news[from].item!, news[from].xml)])
    let to = news.length
    const ahead: [RNode, string][] = []
    for (let at: RNode | undefined; to > from && (at = beside(news[to - 1], following, prev)); to--) ahead.push([at, itemLike(news[to - 1].item!, news[to - 1].xml)])
    for (const [at, xml] of ahead.reverse()) put(before, at, [xml])
    news = news.slice(from, to)
  }
  const place = (following?: RNode) => {
    if (!within) asItems(following)
    if (within) {
      const [from, to] = [prev ? index.get(prev)! : -1, following ? index.get(following)! : units.length]
      const made = news.filter((x) => x.by && index.has(x.by) && index.get(x.by)! >= from && index.get(x.by)! < to)
      const stay = rising(made.map((x) => index.get(x.by!)!))
      const known = new Set(made.filter((_, i) => stay.has(i)))
      /** what they go after: what none is made from goes on where the last one is (the first ones: `prev`, else with the next) */
      let at = prev ?? news.find((x) => known.has(x))?.by
      if (at)
        for (const x of news.splice(0)) {
          if (known.has(x)) at = x.by!
          put(after, at, [x.xml])
        }
    }
    const run = news.map((x) => x.xml)
    news = []
    if (!run.length) return
    if (within) {
      if (following ?? units[0]) put(before, (following ?? units[0])!, run)
      else for (const x of run) end.push(x)
    } else if (prev) {
      let at = prev
      if (following) {
        const around = new Set<RNode>()
        for (let p = parents.get(following); p; p = parents.get(p)) around.add(p)
        for (let p = parents.get(at); p && !around.has(p); p = parents.get(p)) at = p
      } else at = outermost(at)
      put(after, at, run)
    } else if (following) put(before, outermost(following), run)
    else for (const x of run) end.push(x)
  }
  for (const x of next) {
    if (!kept.has(x)) {
      news.push(x)
      continue
    }
    place(x.of)
    now.set(x.of!, x.xml)
    prev = x.of
  }
  place()
  const around = new Set<RNode>()
  for (const u of units) for (let n = parents.get(u); n && !around.has(n); n = parents.get(n)) around.add(n)
  const isAround = (c: RChild): c is RNode => isNode(c) && around.has(c)
  const isMark = (c: RChild, set: Set<string>) => isNode(c) && set.has(local(c.q))
  // from the inside out, each once
  const build = (list: RChild[]): RChild[] => {
    const out: RChild[] = []
    let due: RChild[] | undefined
    const flush = () => {
      if (due) for (const x of due) out.push(x)
      due = undefined
    }
    for (const c of list) {
      // (what ends right after a neighbour ends before what is new, and what begins right before one begins after it)
      if (!within && isMark(c, END_MARKS)) {
        out.push(c)
        continue
      }
      flush()
      if (!isNode(c)) {
        out.push(c)
        continue
      }
      const pre = before.get(c)
      if (pre) {
        let at = out.length
        while (!within && at && isMark(out[at - 1], START_MARKS)) at--
        for (const x of out.splice(at)) pre.push(x)
        for (const x of pre) out.push(x)
      }
      if (index.has(c)) {
        const x = now.get(c)
        if (x !== undefined) out.push(x)
        else for (const y of left(c)) out.push(y)
      } else if (around.has(c)) {
        c.c = build(c.c)
        // (an mc:AlternateContent whose branch read here is empty goes whole: its others are the same content, for other readers)
        if (local(c.q) === 'AlternateContent' ? c.c.some(isAround) : c.c.some(hasBlock)) out.push(c)
        else for (const y of marksOf(c)) out.push(y)
      } else out.push(c)
      due = after.get(c)
    }
    flush()
    return out
  }
  const out = build(nodes)
  for (const x of end) out.push(x)
  return out
}

/**
 * The content of a body item (`nodes`) with the tables that the editor regenerated or deleted in their places: `xml`
 * has what each is written as ('': deleted; undefined: as the file has it).
 */
function putTables(nodes: RChild[], tables: ParaLoc[], xml: (string | undefined)[]): RChild[] {
  const next = tables.flatMap((t, nth) => (xml[nth] === '' ? [] : [{ of: t.node, xml: xml[nth] ?? t.node }]))
  return rewrite(nodes, tables.map((t) => t.node), next, () => [])
}

/** the tables among blocks (not those inside them), in the order the reader gives them */
function rawTables(nodes: RChild[]): ParaLoc[] {
  const out: ParaLoc[] = []
  const stop = (node: RNode, list: RChild[], index: number, parent?: RNode): boolean => {
    const l = local(node.q)
    if (l === 'tbl') out.push({ node, list, index })
    return !BLOCK_WRAPS.has(l) || (l === 'sdtContent' && !!parent && node !== kidOf(parent, l))
  }
  nodes.forEach((n, i) => {
    if (isNode(n) && (!stop(n, nodes, i) || local(n.q) === 'AlternateContent')) walkOoxml(n, (c, parent, idx) => stop(c, parent.c, idx, parent), DOCX_UNDERSTOOD)
  })
  return out
}

/** a number of columns as a file or a peer gives it: whole, and no more than Word reads, so that sums of them stay exact */
const count = (v: unknown) => Math.min(0x7fffffff, Math.trunc(Number(v)) || 0)

/** a paragraph in a text box of a paragraph: the file's one it is (undefined: one the reader left out), and its id */
interface BoxPara {
  of?: number
  id?: number
}

/** of the `n` paragraphs in a source run, those in each of its objects (`objectRun` gives copies): from, up to */
const objectCache = new WeakMap<RNode, [number, number][]>()
function objectParas(run: RNode, n: number): [number, number][] {
  let out = objectCache.get(run)
  if (out) return out
  objectCache.set(run, (out = []))
  for (let at = 0; at < n && out.length < 10_000; at = out[out.length - 1][1]) out.push([at, at + collectParasRaw([objectRun(run, out.length)]).length])
  return out
}

/** how many of the paragraphs in a paragraph's text boxes get ids (see `boxParas`) */
const BOX_PARAS = 4096

/**
 * The paragraphs in the text boxes of a paragraph, in the order they are in its XML: all that the file's has when it is
 * the file's (`whole`), else those of the runs copied.
 *
 * A box can be in the document more than once (written twice by a paragraph, or split off by two people at once), and an
 * id stands for one paragraph. So the file's id is that of the first time in the file's own paragraph; any other is named
 * by the paragraph it is in and its place there: the same on every copy of a shared document, whatever came first.
 */
function boxParas(doc: DocxDocument, spec: ParaSpec, whole: boolean): BoxPara[] {
  const out: BoxPara[] = []
  const had = new Set<number>()
  const add = (from: number, src?: SrcRef) => {
    const loc = doc.origLoc.get(from)
    const p = origPara(doc, from)
    const k = src?.[2]
    const node = src ? origRun(doc, k === undefined ? src : [src[0], src[1]]) : p
    if (!loc || !p || !node) return
    let inside = collectParasRaw([node]).filter((x) => x.node !== p)
    if (!inside.length) return
    if (k !== undefined) inside = inside.slice(...(objectParas(node, inside.length)[k] ?? [0, 0]))
    // (they come right after the paragraph in the item)
    const ords = new Map(collectParasRaw([p]).map((x, i) => [x.node, loc.ord + i]))
    for (const x of inside) {
      const of = doc.ordPid.get(`${loc.item}:${ords.get(x.node)}`)
      const own = of !== undefined && from === spec.pid && !had.has(of)
      if (own) had.add(of)
      const id = own ? of : -1 - (spec.pid * BOX_PARAS + out.length)
      out.push(of === undefined ? {} : own || (out.length < BOX_PARAS && Number.isSafeInteger(id)) ? { of, id } : { of })
    }
  }
  if (whole) add(spec.pid)
  else for (const part of spec.parts) for (const run of part) if ('obj' in run && run.obj === 'copy') add(run.src[0], run.src)
  return out
}

/**
 * Whether paragraph `pid` is converted for the editor: it asks (`want`), or the ids it has for those in the boxes, `now`,
 * name others, a box before them gone. That goes on until it asks: an answer it has written over since is not taken in.
 * (Not when there are more than before: what is written twice would grow each time.)
 */
function convertsBoxes(doc: DocxDocument, pid: number, now: BoxPara[], want: boolean): boolean {
  const was = doc.boxParas.get(pid)
  if (want) doc.boxesMoved.delete(pid)
  else if (was && now.length <= was.length && was.some((b) => b.id !== b.of) && now.some((b, i) => b.of !== was[i].of || now.length < was.length)) doc.boxesMoved.add(pid)
  else if (!doc.boxesMoved.has(pid)) return false
  if (was || now.length) doc.boxParas.set(pid, now)
  return true
}

/** gives the paragraphs in the text boxes of converted `blocks` the list markers they have in the document */
function markBoxes(doc: DocxDocument, blocks: Block[], boxes: BoxPara[]) {
  if (!boxes.length) return
  const infos = new Map(boxes.flatMap((b) => (b.id !== undefined ? [[b.id, doc.info.get(b.id) ?? doc.info.get(b.of!)]] : [])))
  const mark = (list: Block[], inBox: boolean) => {
    for (const b of list) {
      if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) mark(c.blocks, inBox)
      if (b.t !== 'p') continue
      const inf = inBox && b.pid !== undefined ? infos.get(b.pid) : undefined
      if (inf && b.marker) b.marker = inf.marker
      for (const r of b.runs) if (r.t === 'box') mark(r.blocks, true)
    }
  }
  mark(blocks, false)
}

/** a paragraph of a regenerated table, as `paraXml` gives it; `inBoxes`: those in its text boxes */
type CellPara = Written & { spec: ParaSpec; file: boolean; inBoxes: BoxPara[] }

/** a cell of a table of the file: its place in the grid, as the reader has it (see `Converter.table`) */
interface SourceCell {
  row: number
  g: number
  span: number
  /** the rows it covers, itself the first */
  rows: number
  /** the cell it goes on from, merged down */
  under?: RNode
}

/** the cells of the rows of a table of the file */
function sourceCells(rows: RNode[], W: string, nCols: number): Map<RNode, SourceCell> {
  const out = new Map<RNode, SourceCell>()
  /** the cells that may go on in the row, by the column they start at */
  let open = new Map<number, RNode>()
  rows.forEach((tr, row) => {
    const next = new Map<number, RNode>()
    const before = kidOf(kidOf(tr, 'trPr'), 'gridBefore')
    let g = before ? columnsBefore(getAttr(before, W + 'val', true), nCols) : 0
    for (const tc of rawCells(tr)) {
      const tcPr = kidOf(tc, 'tcPr')
      const gs = kidOf(tcPr, 'gridSpan')
      const vm = vMergeOf(tcPr)
      const span = Math.max(1, gs ? count(getAttr(gs, W + 'val', true)) : 1)
      const under = vm === 'continue' ? open.get(g) : undefined
      out.set(tc, { row, g, span, rows: 1, ...(under ? { under } : {}) })
      if (under) out.get(under)!.rows++
      if (vm) next.set(g, under ?? tc)
      g += span
    }
    open = next
  })
  return out
}

/** `pr` (a cell's or a row's properties) without the tracked changes of what it was copied from */
function unchanged(pr: RNode, changes: Set<string>): RNode {
  removeKids(pr, (l) => changes.has(l))
  return pr
}

/** a paragraph new to a table, made from another one, without that one's tracked changes: two would have one id */
function freshPara(xml: string): string {
  if (!xml.includes('pPr')) return xml
  const nodes = parseRaw(xml)
  const pPr = kidOf(rootEl(nodes), 'pPr')
  if (!pPr) return xml
  unchanged(pPr, PARA_CHANGES)
  const rPr = kidOf(pPr, 'rPr')
  if (rPr) unchanged(rPr, new Set(['rPrChange']))
  return serialize(nodes)
}

/**
 * The width of a cell whose columns are `now` twips wide, and were `was` in what its properties `pr` were copied from
 * (undefined: not known). The same: as they have it. Else of the kind it was: a percentage grows or shrinks with the
 * columns, a width left to Word stays left to it.
 */
function cellWidth(pr: RNode, W: string, was: number | undefined, now: number) {
  if (was === now) return
  const old = kidOf(pr, 'tcW')
  const type = old && getAttr(old, W + 'type')
  if (type === 'auto' || type === 'nil') return
  let w = String(now)
  if (type === 'pct' && was) {
    const m = /^\s*(\d+(?:\.\d+)?)(%?)\s*$/.exec(getAttr(old!, W + 'w') ?? '')
    if (m) w = m[2] ? `${+((Number(m[1]) * now) / was).toFixed(2)}%` : String(Math.round((Number(m[1]) * now) / was))
  }
  setOrdered(pr, el(W + 'tcW', { [W + 'w']: w, [W + 'type']: type === 'pct' && was ? 'pct' : 'dxa' }), 'tcW', TCPR_ORDER)
}

/**
 * Says in the properties `pr` of a cell that it is `now` twips wide, in a table of `all`, where it says another width: as
 * a share of the table where it said one. Returns false for a cell that says none, or
 * about this one in points.
 */
function ownWidth(pr: RNode, W: string, now: number, all: number): boolean {
  const old = kidOf(pr, 'tcW')
  const said = old ? saidAs(getAttr(old, W + 'w'), getAttr(old, W + 'type')) : {}
  if (!said.pct && (!said.pt || Math.abs(said.pt * 20 - now) <= Math.max(30, 0.03 * now))) return false
  if (said.pct && Math.abs(said.pct - now / all) <= 0.0005) return true
  setOrdered(pr, el(W + 'tcW', { [W + 'w']: said.pct ? String(Math.round((now / all) * 5000)) : String(now), [W + 'type']: said.pct ? 'pct' : 'dxa' }), 'tcW', TCPR_ORDER)
  return true
}

/** the body items that hold a section's properties, by the items (see `forgetItems`) */
const sectItems = new WeakMap<string[], number[]>()

/** how wide the text is (pt) in the section that body item `item` is in: of the first column, where there are several */
function widthAt(doc: DocxDocument, item: number): number {
  let at = sectItems.get(doc.items)
  if (!at) sectItems.set(doc.items, (at = doc.items.flatMap((x, i) => (/<(?:\w+:)?sectPr[\s>/]/.test(x) ? [i] : []))))
  const find = (el: XEl | undefined): XEl | undefined => el && (el.n === 'sectPr' ? el : el.n === 'tbl' ? undefined : el.c.map(find).find(Boolean))
  for (const i of at) {
    const sect = i < item ? undefined : find(parseXml(`<x>${doc.items[i]}</x>`, undefined, DOCX_UNDERSTOOD))
    if (sect) return columnsIn({ ...sidesOf(pageSetup(sect, doc.margins)), ...doc.pageSet })[0].w
  }
  return columnsIn({ ...sidesOf(doc.page), ...doc.pageSet })[0].w
}

/**
 * Writes a table the editor changed as a whole, from its model, keeping the source of every row and cell that is still
 * there (see `rewrite`): a row none of the change reached comes out as the file has it, what is new is made from what it
 * was made beside. Each paragraph of its cells has its place in it (`slot`): the XML it is written as is put there at the
 * save. `paras` receives them, in document order, and `all` their ids with those of the other paragraphs in the table and
 * its text boxes, as they stand.
 */
async function genTable(doc: DocxDocument, spec: TableSpec, paras: CellPara[], all: number[]): Promise<{ xml: string; tblPr: RNode; heads: number }> {
  let orig: RNode | undefined
  const source = spec.item ?? spec.like
  if (source !== undefined) {
    const { item, nth } = placeOfTable(source)
    orig = rawTables(parseItem(doc, item))[nth]?.node
  }
  /** a copy of that table: all of it is new, and made like what that has */
  const copy = spec.item === undefined ? orig : undefined
  // (a row, or what is in a cell, can come from another one, or from a control or cell that declares what it uses: see `moved`)
  const inTable = orig ? inside(scopeOf(doc, orig), orig.a) : bodyScope(doc)
  const W = orig ? prefixOf(orig.q) || 'w:' : 'w:'
  const val = W + 'val'
  const rows = orig ? rawRows(orig) : []
  /**
   * A row or cell of the file where the table's prefix means something else (it, or a control around it, declares that)
   * declares it as the table does: what is written in it means what it says.
   */
  const rebase = (n: RNode) => {
    const name = `xmlns:${W.slice(0, -1)}`
    const at = scopeOf(doc, n)
    const has = inTable.get(name)
    if (!has || uriOf(inside(at, n.a).get(name)) === uriOf(has)) return
    const r = reopened(n, W + local(n.q), W, at, inTable)
    n.q = r.q
    n.a = ` ${has}${r.a}`
    n.c = r.c
    scoped(doc, n.c, inside(at, n.a))
  }
  for (const tr of rows) {
    rebase(tr)
    for (const tc of rawCells(tr)) rebase(tc)
  }
  /** the paragraphs of the table of the file by their ids, and the other way round (read before the table is changed) */
  const pidAt = new Map<RNode, number>()
  const paraAt = new Map<number, RNode>()
  if (orig && spec.item !== undefined) {
    const { item, nth } = placeOfTable(spec.item)
    const from = doc.tables.get(item)?.[nth]?.from
    if (from !== undefined)
      collectParasRaw([orig]).forEach((x, i) => {
        const pid = doc.ordPid.get(`${item}:${from + i}`)
        if (pid === undefined) return
        pidAt.set(x.node, pid)
        paraAt.set(pid, x.node)
      })
  }
  const idsIn = (n: RNode | undefined) => (n ? collectParasRaw([n]).flatMap((x) => pidAt.get(x.node) ?? []) : [])
  const cellsOf = rows.map(rawCells)
  const placed = sourceCells(rows, W, kidsOf(kidOf(orig, 'tblGrid'), 'gridCol').length)
  /** the rows of the file that the table still has */
  const stay = new Set(spec.rows.flatMap((r) => (!r.made && r.src !== undefined && rows[r.src] ? [rows[r.src]] : [])))
  const firstTcPr = kidOf(cellsOf[0]?.[0], 'tcPr')
  // (of a copied one only its properties and its grid: the marks and controls around the rows are not of the copy)
  const tbl = copy ? { ...copy, c: [kidOf(copy, 'tblPr'), kidOf(copy, 'tblGrid')].flatMap((x) => x ?? []), self: false } : (orig ?? el(W + 'tbl'))
  let tblPr = kidOf(tbl, 'tblPr')
  if (!tblPr) {
    const style = doc.styles.has('TableGrid') ? `<${W}tblStyle ${val}="TableGrid"/>` : ''
    const borders = style
      ? ''
      : `<${W}tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<${W}${b} ${val}="single" ${W}sz="4" ${W}space="0" ${W}color="auto"/>`).join('')}</${W}tblBorders>`
    // (the space the editor shows at the sides of a cell, where no style says any: Word would leave none)
    const { whole, cond } = doc.styles.table(style ? 'TableGrid' : undefined)
    const said = { ...whole.mar, ...cond.wholeTable?.region.mar }
    const sides = (['left', 'right'] as const).filter((b) => said[b] === undefined)
    const space = sides.length ? `<${W}tblCellMar>${sides.map((b) => `<${W}${b} ${W}w="108" ${W}type="dxa"/>`).join('')}</${W}tblCellMar>` : ''
    tblPr = parseRaw(`<${W}tblPr>${style}<${W}tblW ${W}w="0" ${W}type="auto"/>${borders}${space}<${W}tblLook ${val}="04A0" ${W}firstRow="1" ${W}lastRow="0" ${W}firstColumn="1" ${W}lastColumn="0" ${W}noHBand="0" ${W}noVBand="1"/></${W}tblPr>`)[0] as RNode
    tbl.c.unshift(tblPr)
  }
  const oldGrid = kidOf(tbl, 'tblGrid')
  const oldCols = kidsOf(oldGrid, 'gridCol').map((c) => Number(getAttr(c, W + 'w')) || 0)
  const cols = spec.cols.map((w) => Math.round(w * 20))
  /** the width in twips of `span` columns from `g`, in a grid of `widths` twips */
  const widthOf = (widths: number[], g: number, span: number) => Math.round(widths.slice(g, g + span).reduce((a, b) => a + b, 0))
  // (the widths it was shown with: the grid's, or those the table and its cells say)
  const fit = source === undefined ? undefined : doc.tableFits.get(source)
  const tblW = kidOf(tblPr, 'tblW')
  const said = tblW ? saidAs(getAttr(tblW, W + 'w'), getAttr(tblW, W + 'type')) : {}
  const room = said.pct && source !== undefined ? widthAt(doc, placeOfTable(source).item) : 0
  const shown = columnWidths({ cols: oldCols.map((w) => w / 20), fit }, room).map((w) => w * 20)
  const now = widthOf(cols, 0, cols.length)
  const sameCols = cols.length === shown.length && cols.every((w, i) => Math.abs(w - shown[i]) <= 1)
  const sameRows = rows.length === spec.rows.length && spec.rows.every((r, i) => r.src === i && (copy || !r.made) && r.cells.length === cellsOf[i].filter((tc) => !placed.get(tc)?.under).length && r.cells.every((c) => (copy ? c.src?.[0] === i : c.src && !c.made)))
  // (a table shown with other widths than its grid has, and left with these, keeps the grid: it goes with what the file says)
  const left = !!fit && sameCols && sameRows
  // (what a cell of a table without a grid was wide is not known here: a percentage of placeholders is of no use)
  const placeholders = !left && noGrid(oldCols.map((w) => w / 20), widthOf(cols, 0, cols.length) / 20)
  // (a share of a width is no whole number: a column that differs by the rounding alone is as wide as it was)
  const hadCols = placeholders ? oldCols : fit ? shown.map((w, i) => (cols.length === shown.length && Math.abs(w - cols[i]) <= 1 ? cols[i] : Math.round(w))) : shown
  /** whether what the file says of the widths may come to others than these, since a width, a row or a cell is another */
  const anew = !!oldCols.length && !placeholders && !(sameCols && sameRows)
  if (!left && (!oldGrid || cols.length !== oldCols.length || cols.some((w, i) => w !== Math.round(oldCols[i])))) {
    const change = copy ? undefined : kidOf(oldGrid, 'tblGridChange')
    const grid = `<${W}tblGrid>${cols.map((w) => `<${W}gridCol ${W}w="${w}"/>`).join('')}${change ? serialize(change) : ''}</${W}tblGrid>`
    if (oldGrid) tbl.c[tbl.c.indexOf(oldGrid)] = grid
    else tbl.c.splice(tbl.c.indexOf(tblPr) + 1, 0, grid)
  } else if (copy && oldGrid) removeKids(oldGrid, 'tblGridChange')
  if (copy) unchanged(tblPr, new Set(['tblPrChange']))
  // (the table says how wide it is: that goes before the grid)
  const says = (said.pt ?? (said.pct ?? 0) * room) * 20
  if (tblW && oldCols.length && (Math.abs(now - widthOf(shown, 0, shown.length)) > 20 || (anew && says && apart(says / 20, now / 20)))) {
    const share = room && now / 20 / room
    if (said.pct && share > 0 && share <= 2) setAttr(tblW, W + 'w', /%/.test(getAttr(tblW, W + 'w') ?? '') ? `${+(share * 100).toFixed(2)}%` : String(Math.round(share * 5000)))
    else if (said.pt || said.pct) {
      setAttr(tblW, W + 'w', String(now))
      setAttr(tblW, W + 'type', 'dxa')
    }
  }
  // (its cells may say other widths than it is shown with, in another measure or in a row that does not count. Once one
  // of them is written, all are)
  const layout = kidOf(tblPr, 'tblLayout')
  const cellsAnew = anew && ((!!layout && getAttr(layout, W + 'type') === 'fixed') || (!!fit && !sameCols))
  const sourceAt = (src: [number, number] | undefined) => (src ? cellsOf[src[0]]?.[src[1]] : undefined)

  // the items of repeating sections the rows are in
  const around = parentsOf(tbl.c, new Set(copy ? [] : rows))
  const items = new Map<RNode, { item: RNode; section: RNode }>()
  for (const tr of rows)
    for (let n = around.get(tr); n; n = around.get(n)) {
      const content = around.get(n)
      const section = content && around.get(content)
      if (isControl(n, 'repeatingSectionItem') && isControl(section, 'repeatingSection')) {
        items.set(tr, { item: n, section: section! })
        break
      }
    }
  // A section bound to data takes its rows from there when the file is opened: one that gets or loses a row here would
  // have it undone. Its controls go, its rows stay
  const bound = new Set<RNode>()
  const changed = [...rows.filter((tr) => !stay.has(tr)), ...spec.rows.flatMap((r) => (r.made && r.src !== undefined ? (rows[r.src] ?? []) : []))]
  for (const tr of changed) {
    const section = items.get(tr)?.section
    if (section && kidOf(kidOf(section, 'sdtPr'), 'dataBinding')) bound.add(section)
  }
  for (const section of bound) {
    const list = around.get(section)?.c ?? tbl.c
    const unwrapped = (control: RNode): RChild[] => {
      const content = kidOf(control, 'sdtContent')
      return (content?.c ?? []).flatMap((c): RChild[] => {
        if (!isNode(c)) return [c]
        const out = takenOut(takenOut(c, content!), control)
        return isControl(out, 'repeatingSectionItem') ? unwrapped(out) : [out]
      })
    }
    list.splice(list.indexOf(section), 1, ...unwrapped(section))
    for (const [tr, x] of items) if (x.section === section) items.delete(tr)
  }

  // the cells of the file that stay, each written once, and where each of the file's blocks is
  const own = new Map<CellSpec, RNode>()
  /** the cells of the file whose content is written, in one cell of the table or another */
  const claimed = new Set<RNode>()
  for (const row of spec.rows)
    for (const c of row.cells) {
      const tc = c.made || copy ? undefined : sourceAt(c.src)
      if (!tc || claimed.has(tc)) continue
      own.set(c, tc)
      claimed.add(tc)
    }
  /** what a cell of the file holds beside its properties: paragraphs and tables (not those inside them) */
  const held = new Map<RNode, { blocks: RNode[]; tables: ParaLoc[] }>()
  const inCell = (tc: RNode) => {
    let h = held.get(tc)
    if (h) return h
    const blocks: RNode[] = []
    walkOoxml(tc, (n) => {
      const l = local(n.q)
      if (l === 'tbl' || (l === 'p' && pidAt.has(n))) blocks.push(n)
      return l === 'p' || l === 'tbl' || l === 'tcPr'
    }, DOCX_UNDERSTOOD)
    held.set(tc, (h = { blocks, tables: blocks.some((n) => local(n.q) === 'tbl') ? rawTables(tc.c) : [] }))
    return h
  }
  const cellOfPara = new Map<RNode, RNode>()
  for (const tcs of cellsOf) for (const tc of tcs) for (const n of inCell(tc).blocks) cellOfPara.set(n, tc)
  /** the merged cell each cell of the table gave its content to */
  const gaveTo = new Map<RNode, CellSpec>()
  /** whether a cell of the file stands at another column than it did: columns were put in or taken out */
  let shifted = cols.length !== oldCols.length

  /** the row being written */
  let atRow = 0
  /**
   * The properties of a cell at column `g`, `span` wide: copied from `from`, a cell of the file, which is it (`same`) or
   * what it is made like. Only what differs is written over them.
   */
  const cellPr = (from: RNode | undefined, same: boolean, inRow: Scope, g: number, span: number, vm: 'restart' | 'continue' | undefined, cell: CellSpec): RNode => {
    const at = from && placed.get(from)
    const src = kidOf(from, 'tcPr') ?? (same ? undefined : firstTcPr)
    const pr = src ? reopened(clone(src), W + 'tcPr', W, scopeOf(doc, src), inRow) : el(W + 'tcPr')
    if (!same) unchanged(pr, CELL_CHANGES)
    // (what the cell says, not what the reader made of it: a mark that nothing above or below answers is not a merge the
    // editor shows, and kept it would join what is written beside it, hiding what that holds. No cell is shown merged by
    // w:hMerge at all)
    const old = kidOf(pr, 'vMerge')
    const said = old && (getAttr(old, val, true) === 'restart' ? 'restart' : 'continue')
    removeKids(pr, 'hMerge')
    // (w:cnfStyle notes which parts of the table the cell was in: gone once it may be in others. Some readers go by it)
    if (!same || !at || at.row !== atRow || at.g !== g || rows.length !== spec.rows.length || cols.length !== oldCols.length) removeKids(pr, 'cnfStyle')
    if (!same || !at || at.span !== span || (said !== vm && !(said === 'restart' && !vm && at.rows === 1))) {
      removeKids(pr, (l) => l === 'gridSpan' || l === 'vMerge')
      if (span > 1) setOrdered(pr, el(W + 'gridSpan', { [val]: String(span) }), 'gridSpan', TCPR_ORDER)
      if (vm) setOrdered(pr, el(W + 'vMerge', vm === 'restart' ? { [val]: 'restart' } : {}), 'vMerge', TCPR_ORDER)
    }
    // (a cell past the last column of the grid keeps the width it has)
    // (a new cell says its width, though what it is made like says none)
    if (g < cols.length && !(cellsAnew && ownWidth(pr, W, widthOf(cols, g, span), now))) cellWidth(pr, W, at && !placeholders && (same || kidOf(pr, 'tcW')) ? widthOf(hadCols, at.g, at.span) : undefined, widthOf(cols, g, span))
    const { shd } = cell
    if (shd !== undefined) setOrdered(pr, shd ? el(W + 'shd', { [val]: 'clear', [W + 'color']: 'auto', [W + 'fill']: officeHex(shd) ?? 'auto' }) : undefined, 'shd', TCPR_ORDER)
    if (cell.borders) {
      const lines = (['t', 'l', 'b', 'r'] as const).map((k) => [{ t: 'top', l: 'left', b: 'bottom', r: 'right' }[k], cell.borders![k]] as const)
      // (the lines across the cell are none of those: they stay as the file has them)
      const across = kidsOf(kidOf(pr, 'tcBorders')).filter((c) => /^t[lr]2b[lr]$/.test(local(c.q))).map(serialize)
      const xml = lines.filter(([, css]) => css !== undefined).map(([side, css]) => borderXml(W, side, css!)).join('') + across.join('')
      setOrdered(pr, xml ? (parseRaw(`<${W}tcBorders>${xml}</${W}tcBorders>`)[0] as RNode) : undefined, 'tcBorders', TCPR_ORDER)
    }
    const mark = cell.made || !cell.src ? kidOf(pr, 'src') : undefined
    if (mark?.q === 'oeo:src') setAttr(mark, 'oeo:made', '1')
    if (cell.vAlign) setOrdered(pr, el(W + 'vAlign', { [val]: cell.vAlign === 'middle' ? 'center' : cell.vAlign }), 'vAlign', TCPR_ORDER)
    return pr
  }
  /** the tracked changes of the cell of the file that another one now stands in the place of: what is written there keeps them */
  const keepChanges = (pr: RNode, of: RNode | undefined) => {
    for (const x of kidsOf(kidOf(of, 'tcPr'))) if (CELL_CHANGES.has(local(x.q)) && !kidOf(pr, local(x.q))) setOrdered(pr, clone(x), local(x.q), TCPR_ORDER)
  }
  const ids: TrackIds = { keep: true, used: new Set() }
  /** the tracked change of a row or cell put in its properties, in place of what they had (undefined: that stays) */
  const setChange = (pr: RNode, tc: TrackMark | null | undefined, [ins, del]: [string, string]) => {
    if (tc === undefined) return
    const want = tc ? [...(tc.ins ? [tc.ins] : []), tc] : []
    const had = kidsOf(pr).filter((c) => local(c.q) === ins || local(c.q) === del)
    if (had.length === want.length && had.every((c, i) => local(c.q) === (want[i].k === 'ins' ? ins : del) && changeAttr(c, 'id') === want[i].id && changeAttr(c, 'author') === want[i].author && changeAttr(c, 'date') === want[i].date)) return
    removeKids(pr, (l) => l === ins || l === del)
    addChanges(pr, want.map((x) => changeEl(W, x.k === 'ins' ? ins : del, x, ids)))
  }
  const setCellChange = (pr: RNode, cell: CellSpec) => setChange(pr, cell.tc, ['cellIns', 'cellDel'])
  /** a cell of the file with the properties `pr` */
  const withPr = (tc: RNode, pr: RNode | undefined, rest?: RChild[]): RNode => {
    const at = tc.c.findIndex((c) => isNode(c) && local(c.q) === 'tcPr')
    const none = !pr || (at < 0 && !pr.c.length)
    return { ...tc, c: [...tc.c.slice(0, Math.max(0, at)), ...(none ? [] : [pr]), ...(rest ?? tc.c.slice(at + 1))] }
  }

  /** what a cell holds: its paragraphs and the tables of the file, in the source of the cells of the file they are from. `gone`: the change it is deleted by, those tables with it */
  const contentOf = async (cell: CellSpec, inRow: Scope, mine: RNode | undefined, gone: TrackMark | undefined): Promise<RChild[]> => {
    const fresh = cell.made || !cell.src
    const next: (Unit & { from?: RNode })[] = []
    const tableAt = (src: [number, number, number]) => {
      const tc = sourceAt([src[0], src[1]])
      return tc ? { tc, node: inCell(tc).tables[src[2]]?.node } : undefined
    }
    const kept = (at: number, last = false) => {
      for (const t of cell.tables ?? []) {
        if (last ? t.at < at : t.at !== at) continue
        const found = tableAt(t.src)
        if (!found?.node) continue
        all.push(...idsIn(found.node))
        next.push({ of: found.node, xml: found.node, from: found.tc })
      }
    }
    for (const [k, p] of cell.paras.entries()) {
      const x = await paraXml(doc, p)
      if (fresh && p.pid !== p.from) x.xml = freshPara(x.xml)
      const inBoxes = boxParas(doc, p, x.file)
      // (saved as the file's paragraph, it counts what that holds: the editor may have a box twice that is there once)
      const counted = x.read && !x.file ? boxParas(doc, p, true) : inBoxes
      if (counted !== inBoxes) for (const { id, of } of inBoxes) if (id !== of) doc.info.delete(id!)
      paras.push({ spec: p, ...x, inBoxes })
      keepPara(doc, p.pid, x)
      kept(k)
      const of = paraAt.get(p.pid)
      next.push({ of, xml: slot(p.pid), from: of && cellOfPara.get(of), by: of ? undefined : paraAt.get(p.from) })
      all.push(p.pid)
      for (const { id, of } of counted) {
        const inf = doc.info.get(of!)
        if (id === undefined || !inf) continue
        all.push(id)
        // (each is counted for itself, as the paragraph of the file it is)
        if (id !== of) doc.info.set(id, { ...inf, marker: doc.info.get(id)?.marker, lst: doc.info.get(id)?.lst })
      }
    }
    kept(cell.paras.length, true)
    // the cell's own source, and that of the cells whose content went into it
    const sources = mine ? [mine] : []
    for (const { from } of next) {
      if (!from || claimed.has(from)) continue
      claimed.add(from)
      gaveTo.set(from, cell)
      sources.push(from)
    }
    const units: RNode[] = []
    const nodes: RChild[] = []
    /** an element of another cell as it stands here: with the namespaces it uses */
    const as = new Map<RNode, RNode>()
    for (const tc of sources) {
      const scope = inside(scopeOf(doc, tc), tc.a)
      const at = tc.c.findIndex((c) => isNode(c) && local(c.q) === 'tcPr')
      for (const c of tc.c.slice(at + 1)) {
        const here = isNode(c) ? moved(c, scope, inRow) : c
        if (here !== c) as.set(c as RNode, here as RNode)
        nodes.push(here)
      }
      for (const n of inCell(tc).blocks) units.push(as.get(n) ?? n)
    }
    for (const x of next) {
      if (x.by) x.by = as.get(x.by) ?? x.by
      if (!x.of) continue
      const here = as.get(x.of)
      if (!here) {
        // (a table of the file that is not among these is copied here: with the namespaces it uses)
        if (x.xml === x.of) x.xml = moved(x.of, inside(scopeOf(doc, x.from!), x.from!.a), inRow)
        continue
      }
      if (x.xml === x.of) x.xml = here
      x.of = here
    }
    if (gone) for (const x of next) if (typeof x.xml !== 'string' && local(x.xml.q) === 'tbl') x.xml = struckTable(x.xml, gone, ids, W)
    const out = rewrite(nodes, units, next, () => [], true)
    // (a cell ends with a paragraph: Word does not open a file where one ends with a table)
    const last = next[next.length - 1]
    if (!last || typeof last.xml !== 'string') out.push(`<${W}p/>`)
    return out
  }

  /** the properties of each row as the file has them: a new row's are copied from there, the row itself may be written before it, changed */
  const rowPrs = rows.map((tr) => kidsOf(tr).filter((c) => local(c.q) === 'trPr' || local(c.q) === 'tblPrEx').map(clone))
  /** the rows of the file that are written as themselves */
  const usedRows = new Set<RNode>()
  const trs: Unit[] = []
  /** the header rows at the top (see `headerRows`) */
  let heads = 0
  // the merged cells by the column they start at, `end` the row after their last one
  const cont = new Map<number, { end: number; span: number; cell: CellSpec; tc?: RNode }>()
  for (const [ri, row] of spec.rows.entries()) {
    atRow = ri
    const like = row.src !== undefined ? rows[row.src] : undefined
    const kept = like && !copy && !row.made && !usedRows.has(like) ? like : undefined
    let tr: RNode
    if (kept) {
      usedRows.add(kept)
      tr = kept
    } else if (like) {
      // a new row: the properties of the one it was made beside, none of its ids, marks or changes
      tr = reopened({ ...like, c: rowPrs[row.src!].map((p) => unchanged(clone(p), ROW_CHANGES)), self: false }, W + 'tr', W, scopeOf(doc, like), inTable)
      tr.a = tr.a.replace(/\s+w14:(paraId|textId)="[^"]*"/g, '')
    } else tr = { q: W + 'tr', a: '', c: [], self: false }
    const inRow = inside(kept ? scopeOf(doc, kept) : inTable, tr.a)
    let trPr = kidOf(tr, 'trPr')
    if (row.tc && !trPr) tr.c.splice(kidOf(tr, 'tblPrEx') ? tr.c.indexOf(kidOf(tr, 'tblPrEx')!) + 1 : 0, 0, (trPr = el(W + 'trPr')))
    if (trPr) setChange(trPr, row.tc, ['ins', 'del'])
    if (trPr && (!kept || row.src !== ri || rows.length !== spec.rows.length)) removeKids(trPr, 'cnfStyle')
    if (trPr && row.hidden === false) removeKids(trPr, 'hidden')
    if (trPr && row.header === false) removeKids(trPr, 'tblHeader')
    const repeats = kidOf(trPr, 'tblHeader')
    if (repeats && heads === ri && !/^(0|false|off|none)$/.test(getAttr(repeats, 'val', true) ?? '')) heads++
    const tcs: Unit[] = []
    let k = 0
    for (const [at, c] of cont) if (ri >= c.end) cont.delete(at)
    // the columns the row of the file leaves out before its first cell, unless a cell was merged down into them since
    const before = kidOf(trPr, 'gridBefore')
    let g = before ? columnsBefore(getAttr(before, val, true), oldCols.length) : 0
    // (a damaged value goes: with another grid it might be one that counts)
    if (before && !g && count(getAttr(before, val, true))) removeKids(trPr!, (l) => l === 'wBefore' || l === 'gridBefore')
    const was = cellsAnew ? undefined : widthOf(hadCols, 0, g)
    if (before && g && row.before !== undefined && row.before !== g) {
      // (columns put in or taken out among them)
      g = Math.max(0, count(row.before))
      setAttr(before, W + 'val', String(g))
      if (!g) removeKids(trPr!, (l) => l === 'wBefore' || l === 'gridBefore')
    }
    // (their width follows the grid's columns, as a cell's does)
    const wide = g ? kidOf(trPr, 'wBefore') : undefined
    if (wide && widthOf(cols, 0, g) !== was) {
      setAttr(wide, W + 'w', String(widthOf(cols, 0, g)))
      setAttr(wide, W + 'type', 'dxa')
    }
    const left = g
    const intoLeft = [...cont].find(([at]) => at < g)?.[1]
    if (trPr && intoLeft) {
      removeKids(trPr, (l) => l === 'gridBefore' || l === 'wBefore')
      g = 0
    }
    /** the cells of this row of the file that go on from one above, by that one */
    const below = new Map<RNode, RNode>()
    /** those whose content went into a merged cell, by that one */
    const gave = new Map<CellSpec, RNode>()
    for (const tc of kept ? cellsOf[row.src!] : []) {
      const under = placed.get(tc)?.under
      if (under) below.set(under, tc)
      const to = gaveTo.get(tc)
      if (to && !gave.has(to)) gave.set(to, tc)
    }
    const taken = new Set<RNode>()
    const take = (tc: RNode | undefined) => (tc && !taken.has(tc) && (taken.add(tc), true) ? tc : undefined)
    /** an empty cell like the merged one `c`, or one that goes on from it: where the row of the file has a cell for that */
    const filler = (c: { span: number; cell: CellSpec; tc?: RNode }, at: number, span: number, vm?: 'continue') => {
      const down = take(vm && c.tc ? below.get(c.tc) : undefined)
      // (the cell of the file that went on from it is that still: with its own properties and what it holds)
      if (down && !claimed.has(down)) {
        all.push(...idsIn(down))
        const pr = cellPr(down, true, inRow, at, span, vm, c.cell)
        setCellChange(pr, c.cell)
        tcs.push({ of: down, xml: serialize(withPr(down, pr)) })
        return
      }
      const of = down ?? take(vm ? gave.get(c.cell) : undefined)
      // (the merged cell's properties: Word draws its sides and bottom from the continuation cells)
      const pr = cellPr(sourceAt(c.cell.src), false, inRow, at, span, vm, c.cell)
      keepChanges(pr, of)
      setCellChange(pr, c.cell)
      tcs.push({ of, xml: `<${W}tc>${serialize(pr)}<${W}p/></${W}tc>` })
    }
    // every cell of the row is written, also past the grid's last column (a file's grid may have fewer than its rows)
    for (;;) {
      const c = cont.get(g)
      if (c && ri < c.end) {
        filler(c, g, c.span, 'continue')
        g += c.span
        continue
      }
      if (intoLeft && !k && g < left) {
        // (the merged cell covers some of the columns left out: the others are an empty cell like it)
        const to = Math.min(left, ...[...cont.keys()].filter((at) => at > g))
        filler(intoLeft, g, to - g)
        g = to
        continue
      }
      const cell = row.cells[k++]
      if (!cell) {
        // a hole in the grid before a merged cell that goes on in this row: filled with an empty cell like that one, or
        // the merged cell would end here
        let to = Infinity
        for (const at of cont.keys()) if (at > g && at < to) to = at
        const next = cont.get(to)
        if (!next) break
        // (one cell however wide the hole is: a file may say it is of any width)
        filler(next, g, to - g)
        g = to
        continue
      }
      const span = Math.max(1, count(cell.colSpan))
      const mine = own.get(cell)
      if (mine && placed.get(mine)!.g !== g) shifted = true
      const vm = cell.rowSpan > 1 ? 'restart' : undefined
      // (the element of a cell that stays: what it declares, its content need not)
      const element = mine && moved(mine, scopeOf(doc, mine), inRow)
      // (deleted in the file already: its tables are as that has them)
      const had = kidOf(kidOf(mine, 'tcPr'), 'cellDel') || (mine && rowPrs[placed.get(mine)!.row].some((p) => kidOf(p, 'del')))
      const content = await contentOf(cell, element ? inside(inRow, element.a) : inRow, mine, had ? undefined : goneWith(spec.rows, ri, cell))
      const home = mine && rows[placed.get(mine)!.row]
      // (else a merged cell that moved down a row, or a new one: in the place of the one that went on from it)
      const down = home && home === kept ? undefined : take(below.get(mine ?? sourceAt(cell.src)!))
      const pr = cellPr(mine ?? sourceAt(cell.src), !!mine, inRow, g, span, vm, cell)
      keepChanges(pr, down)
      setCellChange(pr, cell)
      const tc = element ? withPr(element, pr, content) : el(W + 'tc', {}, [pr, ...content])
      let xml = serialize(tc)
      // A cell that moved keeps the controls that held it alone, and goes into none of the one it replaces (its text
      // would be under that one's binding): that one, which held nothing shown, goes with them
      let inPlace = home && home === kept ? take(mine) : down
      if (mine && down && parentsOf(kept!.c, new Set(cellsOf[row.src!])).get(down)) inPlace = undefined
      // (the marks of the cell written over stay; those of one that is taken out stay by that, see `rewrite`)
      if (down && inPlace === down && !claimed.has(down)) xml += serialize(marksOf(down))
      if (mine && home && home !== kept && !stay.has(home)) {
        const parents = parentsOf(home.c, new Set(cellsOf[placed.get(mine)!.row]))
        let top = mine
        for (let p = parents.get(top); p && BLOCK_WRAPS.has(local(p.q)) && p.c.every((c) => c === top || !hasBlock(c)); p = parents.get(top)) top = p
        if (top !== mine) {
          const list = parents.get(mine)!.c
          list[list.indexOf(mine)] = xml
          xml = serialize(moved(top, scopeOf(doc, top), inRow))
          // (gone from the row that is deleted, with the marks in it)
          const from = parents.get(top)?.c ?? home.c
          from.splice(from.indexOf(top), 1)
        }
      }
      tcs.push({ of: inPlace, xml })
      if (cell.rowSpan > 1) cont.set(g, { end: ri + cell.rowSpan, span, cell, tc: mine ?? sourceAt(cell.src) })
      g += span
    }
    // the columns it leaves out after its last cell: what the grid has beyond that cell now (their width, as above)
    const after = kidOf(trPr, 'gridAfter')
    const had = after ? columnsBefore(getAttr(after, val, true), oldCols.length) : 0
    if (had) {
      const n = Math.max(0, cols.length - g)
      const tail = kidOf(trPr, 'wAfter')
      if (!n) removeKids(trPr!, (l) => l === 'wAfter' || l === 'gridAfter')
      else {
        setAttr(after!, W + 'val', String(n))
        if (tail && (cellsAnew || widthOf(cols, g, n) !== widthOf(hadCols, hadCols.length - had, had))) {
          setAttr(tail, W + 'w', String(widthOf(cols, g, n)))
          setAttr(tail, W + 'type', 'dxa')
        }
      }
    }
    tr.c = rewrite(tr.c, kept ? cellsOf[row.src!] : [], tcs, (tc) => (claimed.has(tc) ? [] : marksOf(tc)))
    tr.self = false
    trs.push(kept ? { of: kept, xml: kept } : { xml: serialize(tr), item: like && items.get(like)?.item })
  }
  if (spec.item !== undefined) {
    let at = colsShifted.get(doc)
    if (!at) colsShifted.set(doc, (at = new Set()))
    if (shifted) at.add(spec.item)
    else at.delete(spec.item)
  }
  const xml = `<${tbl.q}${tbl.a}>${serialize(rewrite(tbl.c, copy ? [] : rows, trs, marksOf))}</${tbl.q}>`
  // (it may stand in a control that declares what it uses: the copy does not)
  return { xml: copy ? movedXml(xml, scopeOf(doc, copy), bodyScope(doc)) : xml, tblPr, heads }
}

/**
 * Writes a table regenerated by the editor (`spec` null: deletes it). Its paragraphs are converted as `applyEdit` does
 * and numbered with the document's lists: the answer is the same as an edit's (`op.want`: the blocks to return).
 */
export async function applyTable(doc: DocxDocument, op: TableOp): Promise<EditResult> {
  if (!doc.ready) throw new Error('Document is still loading')
  checkIds(op.spec?.rows.flatMap((r) => r.cells.flatMap((c) => c.paras.map((p) => p.pid))) ?? [], op.item === undefined && op.spec ? op.tid : undefined)
  doc.markEdited()
  const paras: CellPara[] = []
  const pids: number[] = []
  await pastedLists(doc, op.spec?.rows.flatMap((r) => r.cells.flatMap((c) => c.paras)) ?? [])
  const written = op.spec ? await genTable(doc, op.spec, paras, pids) : undefined
  const xml = written?.xml ?? ''
  const look = written && doc.styles.tableLook(parseXml(serialize(written.tblPr), undefined, DOCX_UNDERSTOOD))
  // what the table style gives the text of each cell, where it stands now
  const layers = new Map<number, PInfo['layer']>()
  if (written && look) {
    const styled = kidOf(written.tblPr, 'tblStyle')
    const styleId = styled && getAttr(styled, (prefixOf(written.tblPr.q) || 'w:') + 'val', true)
    const { rows } = op.spec!
    const cols = columnsOf(op.spec!.cols.length, rows)
    placeCells(rows, (cell, ri, _ci, g) => {
      const layer = doc.styles.tableLayer(styleId, partsAt(look, ri, g, cell.colSpan, rows.length, cols, written.heads).map((p) => p[0]))
      for (const p of cell.paras) layers.set(p.pid, layer)
    })
  }
  // (nothing is left from before: what a copy saves does not depend on what was done on it)
  if (!op.spec && op.item !== undefined) colsShifted.get(doc)?.delete(op.item)
  const boxes = new Map(paras.map((p) => [p.spec.pid, p.inBoxes]))
  const within = pids.filter((pid) => !boxes.has(pid))
  for (const pid of within) doc.within.add(pid)
  // the paragraphs it held, those put in with Enter too: a list among them numbered the lists after it
  const was = op.item !== undefined ? doc.tableHolds(op.item) : (doc.newTables.get(op.tid) ?? [])
  const listy = paras.some((p) => mayList(p.spec)) || was.some((pid) => doc.info.get(pid)?.num)
  const noted = notesIn(doc, was)
  if (op.item !== undefined) {
    const id = fileTable(op.item)
    const own = homeOf(doc, op.item)
    const at = own && placeOf(doc, id)
    if (at && !op.spec) {
      const g = groupFor(doc, at)
      g.splice(g.indexOf(id), 1)
    } else if (own && !at && op.spec) putBy(doc, [id], op, own)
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
      // next to the block it follows (or comes before): a table new to the file has its place in a paragraph group, as a
      // paragraph does, so one that follows another goes after it, not after the paragraph before them both (the one
      // before first; the one after when the worker has no place for that one)
      if (!key && !putBy(doc, [op.tid], op)) throw new Error('Table anchor paragraph not found')
      doc.genXml.set(op.tid, xml)
      doc.newTables.set(op.tid, pids)
    }
  }
  const want = new Set(op.want)
  const blocks: Record<number, Block[]> = {}
  for (const { spec, xml, map, file, typed, unasked } of paras) {
    made(doc, spec)
    if (turnsPrompt(doc, spec.pid, unasked)) want.add(spec.pid)
    const prev = doc.info.get(spec.pid)
    const tpl = doc.info.get(spec.from) ?? prev
    const inBoxes = boxes.get(spec.pid)!
    const layer = layers.has(spec.pid) ? layers.get(spec.pid) : tpl?.layer
    // (moved to another part of the table it can look another way, though it is written the same)
    if (prev && layers.has(spec.pid) && prev.layer !== layer) want.add(spec.pid)
    if (convertsBoxes(doc, spec.pid, inBoxes, want.has(spec.pid))) want.add(spec.pid)
    if (!tpl || (prev?.xml === xml && !want.has(spec.pid))) continue
    const { blocks: bl, rec } = doc.reconvert(spec.pid, xml, map, layer, prev?.marker, file, inBoxes.map((b) => b.id), typed)
    // (never an edit's anchor: the place kept is only there to have one)
    const { item, ord } = prev ?? tpl
    doc.info.set(spec.pid, { ...rec, item, ord, marker: prev?.marker, lst: prev?.lst, xml })
    if (want.has(spec.pid)) blocks[spec.pid] = bl
  }
  // (a table brought in, from the history or a collaborator, may show the paragraphs it is not asked about by id with the
  // numbers they had then)
  // (a table never changes its place without being taken out)
  return { ...(look && op.item === undefined ? { look } : {}), ...editResult(doc, blocks, listy || pids.some((pid) => doc.info.get(pid)?.num), want.size ? within : []), ...recounted(doc, noted, pids, true) }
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
  // (columns set here are equal: see `applyPageSet`)
  if (!page.cols || doc.pageSet?.cols !== undefined || doc.pageSet?.colGap !== undefined) delete page.colOwn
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

/** whether a section is landscape and `page` portrait, or the other way (a square page is neither) */
function turned(sect: RNode, page: PageSetup): boolean {
  const own = pageSetup(parseXml(serialize(sect), undefined, DOCX_UNDERSTOOD))
  return (own.w - own.h) * (page.w - page.h) < 0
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

export const RAW_TREE = {
  name: (n: RChild) => (isNode(n) ? local(n.q) : ''),
  attr: (n: RChild, k: string) => (isNode(n) ? getAttr(n, k, true) : undefined),
  // (the choices as the reader takes them: its tree and this one have the same text)
  kids: (n: RChild): readonly RChild[] => (isNode(n) ? kidsRead(n, DOCX_UNDERSTOOD) : []),
  text: (n: RChild) => (isNode(n) ? n.c.map((x) => (typeof x !== 'string' ? '' : x.startsWith('<![CDATA[') ? lineEnds(x.slice(9, -3)) : x.startsWith('<') ? '' : decodeEntities(x))).join('') : ''),
}

/**
 * The fields of a header / footer part as it was, each from its mark to its end (the runs, or the `w:fldSimple`), by
 * the token the dialog shows for it (see `partFieldList`)
 */
function partFields(was: string, doc: DocxDocument): Map<string, RNode[]> {
  const fields = partFieldList<RChild>(parseRaw(was), RAW_TREE, doc.styles).filter((f) => f.token)
  const cut = ({ run, from, to }: { run: RChild; from: number; to: number }): RNode => {
    const r = run as RNode
    const own = new Set(RAW_TREE.kids(r).slice(from, to + 1))
    return { ...r, c: r.c.filter((c) => (isNode(c) && local(c.q) === 'rPr') || own.has(c) || (isAlt(c) && RAW_TREE.kids(el('', {}, [c])).some((x) => own.has(x)))) }
  }
  return new Map(fields.map((f) => [f.token, f.pieces.map(cut)]))
}

/** a paragraph of a header / footer the document does not have yet; {PAGE} / {NUMPAGES} are fields Word updates */
function hfParaXml(doc: DocxDocument, k: HFKind, line: HFLine): string {
  const style = isFooter(k) ? 'Footer' : 'Header'
  // (the dialog's sides of the page; no alignment of its own is the start of the line)
  const jc = line.align && mirrored(line.align, doc.styles.para(doc.styles.has(style) ? style : undefined).ps.bidi ?? doc.styles.docPs.bidi)
  const ppr = (doc.styles.has(style) ? `<w:pStyle w:val="${style}"/>` : '') + (jc && jc !== 'left' ? `<w:jc w:val="${jc}"/>` : '')
  const rpr = (line.b ? '<w:b/><w:bCs/>' : '') + (line.sz ? `<w:sz w:val="${Math.round(line.sz * 2)}"/><w:szCs w:val="${Math.round(line.sz * 2)}"/>` : '')
  return `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${hfRunsXml(line.text, 'w:', rpr ? `<w:rPr>${rpr}</w:rPr>` : '', () => undefined)}</w:p>`
}

/**
 * Text typed in the dialog as runs of the properties `rPr`: a token of a field the part had (`field`) is that field,
 * {PAGE} / {NUMPAGES} without one a new one; anything else between braces is text
 */
function hfRunsXml(text: string, W: string, rPr: string, field: (token: string) => RNode[] | undefined): string {
  let runs = ''
  let plain = ''
  const flush = () => {
    if (plain) runs += `<${W}r>${rPr}${textContentXml(plain, W)}</${W}r>`
    plain = ''
  }
  // (split keeps the tokens: every other part)
  text.split(new RegExp(`(${FIELD_TOKEN})`)).forEach((part, i) => {
    const had = i % 2 ? field(part) : undefined
    if (!had && !PAGE_TOKEN.test(part)) return void (plain += part)
    flush()
    runs += had ? serialize(had) : `<${W}fldSimple ${W}instr=" ${part.slice(1, -1)} "><${W}r>${rPr}<${W}t>1</${W}t></${W}r></${W}fldSimple>`
  })
  flush()
  return runs
}
const PAGE_TOKEN = /^\{(PAGE|NUMPAGES)\}$/

type RawLine = PartLine<RChild>

const isAlt = (n: RChild): n is RNode => isNode(n) && local(n.q) === 'AlternateContent'

/** the outermost `mc:AlternateContent` below `top` that `n` stands in */
function altOf(n: RNode, up: Map<RNode, RNode>, top: RNode): RNode | undefined {
  let alt: RNode | undefined
  for (let x = up.get(n); x && x !== top; x = up.get(x)) if (isAlt(x)) alt = x
  return alt
}

/** puts what is read of `alt` in its place: an edit of that alone would not be seen by who reads another branch */
function settleAlt(alt: RNode, up: Map<RNode, RNode>): void {
  const list = up.get(alt)!
  const branch = takenBranch(alt, DOCX_UNDERSTOOD)
  const now = branch?.c ?? []
  // (the namespaces declared on what goes)
  const spaces = [alt, branch].flatMap((n) => [...(n?.a.matchAll(/\s(xmlns(?::[\w.-]+)?)\s*=\s*("[^"]*"|'[^']*')/g) ?? [])])
  for (const c of now) {
    if (!isNode(c)) continue
    up.set(c, list)
    for (const [text, name] of spaces.slice().reverse()) if (getAttr(c, name) === undefined) c.a += text
  }
  list.c.splice(list.c.indexOf(alt), 1, ...now)
  for (const c of now) if (isAlt(c)) settleAlt(c, up)
}

const parentMap = (root: RNode): Map<RNode, RNode> => {
  const up = new Map<RNode, RNode>()
  const rec = (n: RNode) => {
    for (const c of kidsOf(n)) up.set(c, n), rec(c)
  }
  rec(root)
  return up
}

/** the ends of ranges, which outlive the paragraph they stand in when the other end does not go with it */
const HF_RANGE = /^(commentRange|bookmark|perm|moveFromRange|moveToRange)(Start|End)$/

/** `n`, a copy that stands beside what it was made from: the tracked changes in it with ids of their own */
function renewed(n: RNode, id: () => number): RNode {
  if (/^(ins|del|moveFrom|moveTo)$|Change$/.test(local(n.q))) setAttr(n, `${prefixOf(n.q)}id`, String(id()))
  for (const c of kidsOf(n)) renewed(c, id)
  return n
}

/** whether nothing stands in `n` any more: an element of properties alone */
const hollow = (n: RNode): boolean => kidsOf(n).every((c) => /Pr$/.test(local(c.q)))

/** takes `n` out, and what then holds nothing more, up to its paragraph or `top` */
function takeOut(n: RNode, up: Map<RNode, RNode>, top: RNode): void {
  const at = up.get(n)!
  const i = at.c.indexOf(n)
  // (gone already, with what it was in)
  if (i < 0) return
  at.c.splice(i, 1)
  if (at !== top && local(at.q) !== 'p' && hollow(at)) takeOut(at, up, top)
}

/**
 * Takes the links of `line` off its text, and what makes it look like one, for `text`, which is not the one that was linked.
 * A link of a picture alone stays, and one that is a field whose token `text` has
 */
function unlink(line: RawLine, text: string): void {
  const runs = (n: RNode): RNode[] => (local(n.q) === 'r' ? [n] : kidsOf(n).flatMap(runs))
  const bare = (list: RNode[]) => {
    for (const r of list) for (const rPr of kidsOf(r, 'rPr')) removeKids(rPr, (l) => l === 'rStyle' || l === 'u' || l === 'color')
  }
  const shown = new Set(line.spots.flatMap((s) => s.nodes.map((x) => x.node)))
  const rec = (n: RNode) => {
    for (const c of kidsOf(n)) if (!/(Pr|^r)$/.test(local(c.q))) rec(c)
    n.c = n.c.flatMap((c) => {
      if (!isNode(c) || local(c.q) !== 'hyperlink' || !runs(c).some((r) => r.c.some((x) => shown.has(x)))) return [c]
      bare(runs(c))
      return c.c
    })
  }
  rec(line.p as RNode)
  for (const s of line.spots) {
    const token = line.text.slice(s.at, s.at + s.len)
    if (s.field && /^\{HYPERLINK\b/.test(token) && !text.includes(token)) bare(s.nodes.flatMap((x) => runs(x.run as RNode)))
  }
}

/**
 * A line made from `line`, to be typed over: the look of its paragraph and of the runs that show, without what is there
 * once (ranges, pictures, controls). `id`: that of a tracked change in it
 */
function hfCopy(was: RawLine, id: () => number): RawLine {
  const own = new Map<RChild, RNode>()
  const twin = (n: RNode): RNode => {
    const c: RNode = { ...n, c: n.c.map((x) => (isNode(x) ? twin(x) : x)) }
    own.set(n, c)
    return c
  }
  const line: RawLine = { ...was, p: twin(was.p as RNode), spots: was.spots.map((s) => ({ ...s, nodes: s.nodes.map((x) => ({ run: own.get(x.run)!, node: own.get(x.node)! })) })) }
  // (of the choices only the one that is read)
  const up = parentMap(line.p as RNode)
  for (const s of line.spots) for (const x of s.nodes) for (let alt; (alt = altOf(x.node as RNode, up, line.p as RNode)); ) settleAlt(alt, up)
  const now = new Map<RChild, RNode>()
  const shown = new Set(line.spots.flatMap((s) => s.nodes.map((x) => x.node)))
  const kept = (n: RNode): RNode => {
    const own = clone(n)
    now.set(n, own)
    return own
  }
  /** `all`: in a field that shows, of which all goes along; else only what shows does, and nothing that holds none of it */
  const rec = (n: RNode, all = false): RChild[] => {
    const l = local(n.q)
    if (/Pr$/.test(l)) return [clone(n)]
    if (HF_RANGE.test(l) || l === 'del' || l === 'moveFrom') return []
    if (l === 'sdt') return kidsOf(kidOf(n, 'sdtContent')).flatMap((c) => rec(c, all))
    all ||= shown.has(n)
    const own: RNode = { ...n, c: kidsOf(n).flatMap((c) => (l !== 'r' ? rec(c, all) : all || shown.has(c) ? [kept(c)] : local(c.q) === 'rPr' ? [clone(c)] : [])) }
    // (a field that does not show is none in the copy)
    if (l === 'fldSimple' && !all) return own.c
    if (l !== 'p' && !all && hollow(own)) return []
    now.set(n, own)
    return [own]
  }
  const [p] = rec(line.p as RNode) as RNode[]
  p.a = p.a.replace(/\s+[\w.-]+:(paraId|textId)\s*=\s*("[^"]*"|'[^']*')/g, '')
  const pPr = kidOf(p, 'pPr')
  for (const pr of [pPr, kidOf(pPr, 'rPr')]) if (pr) unchanged(pr, PARA_CHANGES)
  renewed(p, id)
  return { p, text: line.text, spots: line.spots.map((s) => ({ ...s, nodes: s.nodes.filter((x) => now.has(x.node)).map((x) => ({ run: now.get(x.run)!, node: now.get(x.node)! })) })), holds: false }
}

/** a `w:fldSimple` as the runs of a field with marks */
function complexField(n: RNode): RChild[] {
  const W = prefixOf(n.q)
  const rPr = kidOf(kidOf(n, 'r'), 'rPr')
  const mark = (c: RNode) => el(`${W}r`, {}, [...(rPr ? [unchanged(clone(rPr), PARA_CHANGES)] : []), c])
  const char = (type: string) => mark(el(`${W}fldChar`, { [`${W}fldCharType`]: type }))
  return [char('begin'), mark(el(`${W}instrText`, { 'xml:space': 'preserve' }, [escText(getAttr(n, 'instr', true) ?? '')])), char('separate'), ...n.c, char('end')]
}

/** where a run goes: before `list[i]` */
interface RunPlace {
  list: RNode
  i: number
}

/**
 * Types `text` over a line of the part: what is the same stays as the file has it; what is typed has the look of what it
 * takes the place of, else of what is before it, as in Word. `id`: that of a tracked change in a run cut in two
 */
function typeLine(line: RawLine, text: string, field: (token: string) => RNode[] | undefined, id: () => number): void {
  const p = line.p as RNode
  const W = prefixOf(p.q)
  const up = parentMap(p)
  const spots = line.spots.map((s) => ({ ...s, nodes: s.nodes as { run: RNode; node: RNode }[], now: line.text.slice(s.at, s.at + s.len) }))
  type Spot = (typeof spots)[number]
  const isText = (s: Spot) => /^(t|delText)$/.test(local(s.nodes[0].node.q))
  const alt = (n: RNode) => altOf(n, up, p)
  /** before or after `n`, and the choices it is one of */
  const besideAll = (n: RNode, after: boolean): RunPlace => {
    const top = alt(n) ?? n
    const list = up.get(top)!
    return { list, i: list.c.indexOf(top) + (after ? 1 : 0) }
  }
  const setText = (s: Spot, now: string) => {
    const t = s.nodes[0].node
    s.now = now
    t.c = [escText(now)]
    t.self = false
    if (now.trim() !== now) setAttr(t, 'xml:space', 'preserve')
  }
  const linkOf = (s: Spot | undefined): RNode | undefined => {
    for (let n = s && up.get(s.nodes[0].run); n; n = up.get(n)) if (local(n.q) === 'hyperlink') return n
  }
  /** the place beside `node` of a run, which is cut in two there where it goes on */
  const beside = ({ run, node }: { run: RNode; node: RNode }, after: boolean): RunPlace => {
    if (node === run || alt(run)) return besideAll(run, after)
    const list = up.get(run)!
    const at = list.c.indexOf(run)
    const i = run.c.indexOf(alt(node) ?? node) + (after ? 1 : 0)
    const content = (c: RChild) => isNode(c) && local(c.q) !== 'rPr'
    if (!run.c.slice(0, i).some(content)) return { list, i: at }
    if (run.c.slice(i).some(content)) {
      const rPr = kidOf(run, 'rPr')
      const rest: RNode = { ...run, c: [...(rPr ? [renewed(clone(rPr), id)] : []), ...run.c.slice(i)] }
      run.c.length = i
      for (const c of kidsOf(rest)) up.set(c, rest)
      up.set(rest, list)
      list.c.splice(at + 1, 0, rest)
      for (const s of spots) for (const x of s.nodes) if (x.run === run && rest.c.includes(x.node)) x.run = rest
    }
    return { list, i: at + 1 }
  }
  const lookOf = (s: Spot | undefined): string => {
    // (of a field, that of its result)
    const last = (s?.nodes.filter((x) => local(x.node.q) === 't').pop() ?? s?.nodes[s.nodes.length - 1])?.run
    const own = s ? kidOf(last && local(last.q) !== 'r' ? kidOf(last, 'r') : last, 'rPr') : kidOf(kidOf(p, 'pPr'), 'rPr')
    if (!own) return ''
    const rPr = unchanged(clone(own), PARA_CHANGES)
    // (what is typed is not hidden, as the text of a field here may be; one that says it is not, against its style, still says so)
    if (!/^(0|false|off)$/.test(getAttr(kidOf(rPr, 'vanish') ?? rPr, 'val', true) ?? '')) removeKids(rPr, (l) => l === 'vanish')
    return rPr.c.length ? serialize(rPr) : ''
  }
  const edits = lineEdits(line.text, text, spots.filter((s) => s.field), (token) => PAGE_TOKEN.test(token) || !!field(token))
  // (the last first: what is before an edit stands where it did)
  for (const { at, del, ins } of edits.reverse()) {
    const gone = spots.filter((s) => s.at < at + del && s.at + s.len > at)
    const before = spots.filter((s) => s.at + s.len <= at)
    const after = spots.filter((s) => s.at >= at + del)
    const prev = before[before.length - 1]
    const next = after[0]
    const from = gone[0] ?? prev ?? next
    for (const s of gone) for (const x of s.nodes) for (let a; (a = alt(x.node)); ) settleAlt(a, up)
    const around = ins && !gone.length && prev && next && alt(prev.nodes[0].node)
    if (around && around === alt(next.nodes[0].node)) settleAlt(around, up)
    // (typed beside a link, it is not of the link)
    const link = gone.length ? undefined : linkOf(from)
    const out = link && (from === next || linkOf(next) !== link) ? link : undefined
    for (let n = from && up.get(from.nodes[0].run); n && n !== p; n = up.get(n)) if (local(n.q) === 'sdt') for (const pr of kidsOf(n, 'sdtPr')) removeKids(pr, 'showingPlcHdr')
    const plain = !!from && !out && isText(from) && !alt(from.nodes[0].node) && !new RegExp(`[\\t\\n\u2011\u00AD]|${FIELD_TOKEN}`).test(ins)
    /** where in the first text the edit begins */
    const off = from === gone[0] ? at - (from?.at ?? 0) : from === prev ? from.now.length : 0
    for (const s of gone) if (isText(s)) setText(s, s.now.slice(0, Math.max(0, at - s.at)) + s.now.slice(Math.max(0, at + del - s.at)))
    if (ins && plain) setText(from, from.now.slice(0, off) + ins + from.now.slice(off))
    else if (ins) {
      let place: RunPlace
      if (out) place = besideAll(out, from !== next)
      else if (!from) place = { list: p, i: p.c.length }
      else if (from === prev) place = beside(from.nodes[from.nodes.length - 1], true)
      else if (isText(from) && off > 0) {
        const rest = from.now.slice(off)
        const { run, node } = from.nodes[0]
        setText(from, from.now.slice(0, off))
        if (rest) {
          const t: RNode = { ...node, c: [escText(rest)] }
          setAttr(t, 'xml:space', 'preserve')
          run.c.splice(run.c.indexOf(node) + 1, 0, t)
          up.set(t, run)
        }
        place = beside(from.nodes[0], true)
      } else place = beside(from.nodes[0], false)
      const look = out ? lookOf([...before.reverse(), ...after].find((s) => !linkOf(s))) : lookOf(from)
      const runs = parseRaw(hfRunsXml(ins, W, look, field))
      // (a tracked change does not hold a simple field)
      place.list.c.splice(place.i, 0, ...(CHANGES.has(local(place.list.q)) ? runs.flatMap((r) => (isNode(r) && local(r.q) === 'fldSimple' ? complexField(r) : [r])) : runs))
      place.list.self = false
    }
    for (const s of gone) if (!isText(s) || !s.now) for (const x of s.nodes) takeOut(x.node, up, p)
  }
}

/** the alignment, bold and size the dialog was told, put on a line of the part: of each only what differs is written */
function setLineLook(doc: DocxDocument, p: RNode, { align, b, sz }: HFLine): void {
  const W = prefixOf(p.q)
  let pPr = kidOf(p, 'pPr')
  const style = pPr && readStyle(pPr)
  if (align) {
    const jc = mirrored(align, rightToLeft(doc, pPr ?? el(W + 'pPr')))
    const own = kidOf(pPr, 'jc')
    const inherited = doc.styles.para(style).ps.align ?? doc.styles.docPs.align ?? 'left'
    if (own ? getAttr(own, 'val', true) !== jc : jc !== inherited) {
      if (!pPr) p.c.unshift((pPr = el(W + 'pPr')))
      setOrdered(pPr, jc === inherited ? undefined : jcEl(W, jc), 'jc', PPR_ORDER)
      if (!pPr.c.length) p.c.splice(p.c.indexOf(pPr), 1)
      p.self = !p.c.length
    }
  }
  if (b === undefined && sz === undefined) return
  // (the bold of complex scripts is a property of its own, which a style may give alone: text of one shows it, and the
  // dialog has it ticked, so unticked it is written as off, not taken out of the run)
  const { rs } = doc.styles.para(style)
  const styled = !!(rs.b ?? doc.styles.docRs.b) || !!(rs.bCs ?? doc.styles.docRs.bCs)
  const each = (n: RNode) => {
    // (not `m:b`: what an equation has of a run stands behind what it has of mathematics)
    if (/^oMath/.test(local(n.q))) return formatRuns(n, { ...(b === undefined ? {} : { b: b || (styled ? false : null) }), ...(sz === undefined ? {} : { sz: sz || null }) }, W, doc.styles)
    if (local(n.q) !== 'r') return kidsOf(n).forEach((c) => /Pr$/.test(local(c.q)) || each(c))
    let rPr = kidOf(n, 'rPr')
    const off = styled || !!kidOf(rPr, 'rStyle') ? false : null
    if (!rPr) n.c.unshift((rPr = el(prefixOf(n.q) + 'rPr')))
    applyRunSet(rPr, { ...(b === undefined ? {} : { b: b || off }), ...(sz === undefined ? {} : { sz: sz || null }) }, prefixOf(n.q))
    if (!rPr.c.length) n.c.splice(n.c.indexOf(rPr), 1)
    n.self = !n.c.length
  }
  each(p)
}

/** how much of a line that is not at its place is the same: from here on it is that line, moved (links and pictures go with it) */
const MOVED = 0.75

/**
 * The part `was` with the lines of the dialog: a line that is the same is the paragraph it was, a changed one is typed
 * over, a new one has the look of the line beside it that is most like it (the one it was split from). What the dialog
 * does not show (pictures, tables, shapes, hidden and deleted text, bookmarks, comments) stays where it is; a line taken
 * out goes with its hidden and deleted text. `said`: the lines as the dialog had them.
 */
function hfEdited(doc: DocxDocument, k: HFKind, lines: HFLine[], was: string, said: string[]): string {
  const nodes = parseRaw(was)
  const root = rootEl(nodes)
  if (!root || !/^(hdr|ftr)$/.test(local(root.q))) return hfXml(doc, k, lines)
  const had = partFields(was, doc)
  let lastId = Math.max(0, ...[...was.matchAll(/<[\w.-]+:(?:ins|del|moveTo|moveFrom|\w+Change)\s[^>]*?\bid\s*=\s*["'](\d{1,9})["']/g)].map((m) => Number(m[1])))
  const id = () => ++lastId
  const field = (token: string) => had.get(token)?.map((n) => renewed(clone(n), id))
  const all = partLines<RChild>([root], RAW_TREE, doc.styles)
  if (!all.length) {
    root.c.push(...parseRaw(lines.map((l) => hfParaXml(doc, k, l)).join('')))
    root.self = false
    return serialize(nodes)
  }
  // (a line that comes back as the dialog had it is not changed, whatever is read of it here)
  if (said.length === all.length) lines = lines.map((l, j) => ({ ...l, text: all[said[j] === l.text ? j : said.indexOf(l.text)]?.text ?? l.text }))
  const up = parentMap(root)
  const node = (l: RawLine) => l.p as RNode
  const endsInTable = () => {
    let last: RNode | undefined = root
    while (last && /^(hdr|ftr|sdt|sdtContent|customXml)$/.test(local(last.q))) last = [...kidsOf(last)].pop()
    return !!last && local(last.q) === 'tbl'
  }
  const tableEnd = endsInTable()
  // (the empty lines at the end, which the dialog does not show, stay)
  let n = all.length
  while (n > 1 && !all[n - 1].text.trim()) n--
  let old = all.slice(0, n)
  const from = pairLines(old.map((l) => l.text), lines.map((l) => l.text))
  // a line that is nearly another one, and more than the one at its place, was moved there, as it was or typed over
  const like = (i: number, j: number) => likeness(old[i].text, lines[j].text)
  const sure = from.map((i, j) => i >= 0 && like(i, j) >= MOVED)
  const taken = new Set(from.filter((_, j) => sure[j]))
  const moved = lines.flatMap((_, j) => (sure[j] ? [] : old.flatMap((_, i) => (taken.has(i) ? [] : [{ i, j, like: like(i, j) }]))))
  const inPlace = new Set(from.filter((i) => i >= 0))
  for (const { i, j } of moved.filter((m) => m.like >= MOVED).sort((a, b) => b.like - a.like)) {
    if (sure[j] || taken.has(i)) continue
    inPlace.delete(from[j])
    const other = from.indexOf(i)
    if (other >= 0) from[other] = -1
    inPlace.delete(i)
    from[j] = i
    sure[j] = true
    taken.add(i)
  }
  // a field over several paragraphs has no token. It stays if each line it is in does, with none put between them. Else its
  // result is text from here on: Word would work it out again, over what was typed, and what stands in its instruction is
  // not seen. (The fields in the result are the lines' own)
  const stays = (f: Pick<FarField<RChild>, 'from' | 'to'>): boolean => {
    const [first, last] = [Math.ceil(f.from), Math.min(Math.floor(f.to), n - 1)]
    if (first > last) return true
    const j = from.indexOf(first)
    for (let i = first; i <= last; i++) if (!inPlace.has(i) || from[j + i - first] !== i || lines[j + i - first].text !== old[i].text) return false
    // (from a table on: a line that comes before the first one that stays is put behind the table)
    if (f.from !== first && j && !from.slice(0, j).some((i) => inPlace.has(i))) return false
    const next = j + last - first + 1
    return last === f.to || next === lines.length || inPlace.has(from[next])
  }
  // lines that are one of several choices: as they are in all of them, or the one that is read alone
  const alts = new Map<RNode, { from: number; to: number }>()
  all.forEach((l, i) => {
    const alt = altOf(node(l), up, root)
    if (alt) alts.set(alt, { from: alts.get(alt)?.from ?? i, to: i })
  })
  const looks = lines.some((l) => l.align || l.b !== undefined || l.sz !== undefined)
  for (const [alt, f] of alts) if (looks || !stays(f)) settleAlt(alt, up)
  const changed = farFields<RChild>([root], RAW_TREE).far.filter((f) => !stays(f))
  if (changed.length) {
    for (const x of changed.flatMap((f) => f.own as RNode[])) {
      const alt = altOf(x, up, root)
      if (alt) settleAlt(alt, up)
      if (local(x.q) !== 'commentReference') takeOut(x, up, root)
    }
    old = partLines<RChild>([root], RAW_TREE, doc.styles).slice(0, n)
  }
  const left = new Set(old.keys())
  for (const i of from) left.delete(i)
  const kept = from.map((i) => old[i] as RawLine | undefined)
  const drop = (p: RNode) => takeOut(p, up, root)
  // lines put one behind the other: one paragraph, of the runs of all
  const into = new Map(from.flatMap((i, j) => (i < 0 ? [] : [[i, j]])))
  const join = (i: number): boolean =>
    !!old[i].text.trim() &&
    [-1, 1].some((by) => {
      let other = i + by
      while (left.has(other) && !old[other].text.trim()) other += by
      const j = into.get(other)
      const one = j === undefined ? undefined : kept[j]
      if (j === undefined || !one) return false
      const [a, b] = by < 0 ? [one, old[i]] : [old[i], one]
      if (!lines[j].text.includes(a.text + b.text) && likeness(`${a.text} ${b.text}`, lines[j].text) <= likeness(one.text, lines[j].text)) return false
      const [to, gone] = [node(one), node(old[i])]
      const more = gone.c.filter((c) => !isNode(c) || local(c.q) !== 'pPr')
      const pPr = kidOf(to, 'pPr')
      to.c.splice(by < 0 ? to.c.length : pPr ? to.c.indexOf(pPr) + 1 : 0, 0, ...more)
      kept[j] = { p: to, text: a.text + b.text, spots: [...a.spots, ...b.spots.map((s) => ({ ...s, at: s.at + a.text.length }))], holds: a.holds || b.holds }
      drop(gone)
      into.set(i, j)
      return left.delete(i)
    })
  // (one that has a joined one beside it only now, too)
  while ([...left].filter(join).length);
  // of the rest a new line is the old one at its place, else the one most like it, else the next: it has its look, not its links
  const rest = lines.flatMap((l, j) => (from[j] >= 0 || !l.text.trim() ? [] : [...left].flatMap((i) => (old[i].text.trim() ? [{ i, j, like: like(i, j) + (i === j ? 0.5 : 0) }] : []))))
  for (const { i, j } of rest.sort((a, b) => b.like - a.like)) {
    if (from[j] >= 0 || !left.delete(i)) continue
    from[j] = i
    unlink(old[i], lines[j].text)
    kept[j] = old[i]
  }
  if (!inPlace.size) inPlace.add(from.find((i) => i >= 0)!)
  const now = kept.map((l, j): RawLine => {
    if (l) return l
    const near = [from.slice(0, j).reverse(), from.slice(j)].flatMap((side) => side.find((x) => x >= 0) ?? [])
    const of = near.length > 1 && like(near[1], j) > like(near[0], j) ? near[1] : near[0]
    const copy = hfCopy(old[of], id)
    // (split from a link it is of the link, another text is not)
    if (!old[of].text.includes(lines[j].text.trim())) unlink(copy, lines[j].text)
    return copy
  })
  now.forEach((l, j) => typeLine(l, lines[j].text, field, id))
  // the lines taken out; the ends of ranges that go on elsewhere, and comments, go to the line next to them
  const stay = [...from.keys()].filter((j) => inPlace.has(from[j]))
  const first = new Map<RNode, RChild[]>()
  for (const i of [...left].sort((a, b) => a - b)) {
    if (old[i].holds) {
      typeLine(old[i], '', field, id)
      continue
    }
    const p = node(old[i])
    const marks: RNode[] = []
    const rec = (n: RNode) => {
      for (const c of kidsOf(n)) {
        if (HF_RANGE.test(local(c.q))) marks.push(c)
        else if (kidOf(c, 'commentReference')) marks.push({ ...c, c: c.c.filter((x) => isNode(x) && /^(rPr|commentReference)$/.test(local(x.q))) })
        else rec(c)
      }
    }
    rec(p)
    const name = (m: RNode) => local(m.q).replace(/(Start|End)$/, ' ') + getAttr(m, 'id', true)
    const more = marks.filter((m) => /^(commentRange|r$)/.test(local(m.q)) || marks.filter((x) => name(x) === name(m)).length < 2)
    const before = stay.filter((j) => from[j] < i).pop()
    const to = node(now[before ?? stay[0]])
    const alt = more.length ? altOf(to, up, root) : undefined
    if (alt) settleAlt(alt, up)
    if (before !== undefined) to.c.push(...more)
    else {
      first.set(to, [...(first.get(to) ?? []), ...more])
    }
    drop(p)
  }
  for (const [to, marks] of first) {
    const pPr = kidOf(to, 'pPr')
    to.c.splice(pPr ? to.c.indexOf(pPr) + 1 : 0, 0, ...marks)
  }
  // the new and the moved lines, each behind the one before it
  now.forEach((l, j) => {
    const p = node(l)
    if (!inPlace.has(from[j])) {
      if (from[j] >= 0) drop(p)
      const at = node(now[j ? j - 1 : stay[0]])
      const beside = altOf(at, up, root) ?? at
      const list = up.get(beside)!
      list.c.splice(list.c.indexOf(beside) + (j ? 1 : 0), 0, p)
      up.set(p, list)
    }
    // (an empty line that was one is as the file writes it)
    if (p.c.length || l.text) p.self = !p.c.length
    setLineLook(doc, p, lines[j])
  })
  // (the last paragraph taken from behind a table leaves an empty one: Word wants one there)
  if (!tableEnd && endsInTable()) {
    const last = node(old[n - 1])
    const pPr = kidsOf(last, 'pPr').map(clone)
    for (const pr of [...pPr, ...pPr.flatMap((c) => kidsOf(c, 'rPr'))]) unchanged(pr, PARA_CHANGES)
    root.c.push({ ...last, a: '', c: pPr, self: false })
  }
  return serialize(nodes)
}

/** the comments a header / footer part anchors */
const hfComments = (was: string): string[] => [...new Set([...was.matchAll(/<[\w.-]+:(?:commentRangeStart|commentReference)\b[^>]*?\bid\s*=\s*["']([^"']*)["']/g)].map((m) => m[1]))]

/** a part the document does not have yet, or (`was`) one that is emptied: its root element (namespaces) and its comments are kept */
function hfXml(doc: DocxDocument, k: HFKind, lines: HFLine[], was?: string): string {
  const tag = isFooter(k) ? 'w:ftr' : 'w:hdr'
  // an empty part may be a self-closing root: reopen it
  const head = was ? (/^[\s\S]*?<w:(hdr|ftr)\b[^>]*>/.exec(was)?.[0] ?? '').replace(/\s*\/>$/, '>') : ''
  const open = head || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<${tag} ${HF_NS}>`
  const end = head ? `</w:${/<w:(hdr|ftr)\b/.exec(head)![1]}>` : `</${tag}>`
  // (a comment without its anchor would be left in comments.xml for nothing)
  const ids = was ? hfComments(was) : []
  const marks = ids.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join('') + ids.map((id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`).join('')
  return open + (lines.length ? lines.map((l) => hfParaXml(doc, k, l)).join('') : marks ? `<w:p>${marks}</w:p>` : '<w:p/>') + end
}

/** Changes the headers / footers ("different first page" too); resolves to them converted again and the undo. */
export async function setHeaderFooter(doc: DocxDocument, set: HFSet): Promise<HFSetResult> {
  if (!doc.ready) throw new Error('Document is still loading')
  const kinds = new Set<HFKind>([...(Object.keys(set.parts ?? {}) as HFKind[]), ...(Object.keys(set.raw ?? {}) as HFKind[])])
  for (const k of kinds) if (!['header', 'footer', 'firstHeader', 'firstFooter'].includes(k)) throw new Error('Invalid header / footer')
  if (Object.values(set.raw ?? {}).some((xml) => typeof xml !== 'string')) throw new Error('Invalid header / footer')
  for (const lines of Object.values(set.parts ?? {}))
    if (!Array.isArray(lines) || lines.length > 20 || lines.some((l) => typeof l?.text !== 'string' || l.text.length > 2000 || (l.sz !== undefined && l.sz !== 0 && !(l.sz >= 4 && l.sz <= 96))))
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
    // (what the lines were changed from is what the part shows, with the values its bound controls have)
    const now = (rel && (await doc.bound?.part(doc.pkg, rel.target))) ?? was
    const lines = set.parts?.[k] ?? []
    const said = async () => ((await doc.headerFooter(rid)) ?? []).flatMap((b) => (b.t === 'p' && b.line !== undefined ? [b.line] : []))
    const xml = raw !== undefined ? raw : now !== undefined && lines.length ? hfEdited(doc, k, lines, now, await said()) : hfXml(doc, k, lines, now)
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
/** puts the header / footer reference `node` in `sect`, unless it has one of its kind */
function addRef(sect: RNode, tag: string, type: string, node: RNode) {
  const W = prefixOf(sect.q)
  if (sect.c.some((c) => isNode(c) && local(c.q) === tag && (getAttr(c, W + 'type') ?? 'default') === type)) return
  // references come first, headers before footers
  const at = sect.c.findIndex((c) => isNode(c) && (tag === 'headerReference' ? local(c.q) !== 'headerReference' : !['headerReference', 'footerReference'].includes(local(c.q))))
  if (at < 0) sect.c.push(node)
  else sect.c.splice(at, 0, node)
  sect.self = false
}

/**
 * A section without a header or footer of a kind has the one of the section before it. Where the breaks at the start of
 * the file were deleted, the section that is first now gets the ones it had from them.
 */
function keptHeaders(body: string, doc: DocxDocument): string {
  // the first break left, by the paragraph of the file it is from, as `sectionsOf` tells it
  let left: number | undefined
  for (const id of doc.order()) {
    left = doc.genXml.has(id) ? doc.genSect.get(id) : doc.sectFrom.has(id) ? doc.sectFrom.get(id) : ownSect(doc, id)
    if (left !== undefined) break
  }
  const refs = new Map<string, [tag: string, type: string, node: RNode]>()
  for (const pid of doc.sectPids) {
    if (pid === left) break
    for (const c of sectOf(doc, pid)?.c ?? [])
      if (isNode(c) && /^(header|footer)Reference$/.test(local(c.q))) {
        const type = getAttr(c, prefixOf(c.q) + 'type') ?? 'default'
        refs.set(`${local(c.q)} ${type}`, [local(c.q), type, c])
      }
  }
  if (!refs.size) return body
  let done = false
  return rewriteSects(body, (sect) => {
    if (done) return
    done = true
    for (const [tag, type, node] of refs.values()) addRef(sect, tag, type, clone(node))
  })
}

function applyHF(sect: RNode, doc: DocxDocument) {
  const W = prefixOf(sect.q)
  for (const [k, rid] of doc.hfNew) {
    const tag = isFooter(k) ? 'footerReference' : 'headerReference'
    const type = hfType(k)
    addRef(sect, tag, type, el(W + tag, { [W + 'type']: type, 'r:id': rid }))
  }
  if (doc.titlePgSet !== undefined) setOrdered(sect, doc.titlePgSet ? el(W + 'titlePg') : undefined, 'titlePg', SECT_ORDER)
}

/** what a save does to every section: the headers / footers and the page setup changed here */
function sectChanges(doc: DocxDocument): (sect: RNode) => void {
  const set = doc.pageSet
  const page: PageSetup = { ...doc.page, ...set }
  // another paper the same way round as the setup shown (the last section's): each section stays portrait or landscape
  const kept = page.w > page.h === doc.page.w > doc.page.h
  return (sect) => {
    applyHF(sect, doc)
    if (set) applyPageSet(sect, set, kept && turned(sect, page) ? { ...page, w: page.h, h: page.w } : page)
  }
}

/**
 * Each section break of the file as a save writes it, read as the file is read: what the pages on screen are laid out
 * by after a change. (The body's own section is `DocxMeta.page` and `titlePg`.)
 */
export function sectionSetups(doc: DocxDocument): SectSetups {
  const change = sectChanges(doc)
  const out: SectSetups = new Map()
  for (const pid of doc.sectPids) {
    const own = sectOf(doc, pid)
    if (!own) continue
    const sect = clone(own)
    change(sect)
    const read = parseXml(serialize(sect), undefined, DOCX_UNDERSTOOD)
    out.set(pid, { page: pageSetup(read, doc.margins), sx: sectExtra(read) })
  }
  return out
}

/** per document: the tables of the file (`Table.item`) whose columns moved when they were last written */
const colsShifted = new WeakMap<DocxDocument, Set<number>>()

/** the ends of the ranges a file marks; comment ranges are written by their threads (see `fixCommentMarks`) */
const RANGE_END = inTags(`<((?:[\\w.-]+:)?(bookmark|perm|moveFromRange|moveToRange)(Start|End))(?![\\w.-])((?:"[^"]*"|'[^']*'|[^"'>])*?)(?:\\/>|>\\s*<\\/\\1\\s*>)`)

/** the ranges marked in `xml`, by kind and id: where each first begins and ends, and whether more than one has the id */
function rangesIn(xml: string): Map<string, { start?: number; end?: number; many?: boolean }> {
  const out = new Map<string, { start?: number; end?: number; many?: boolean }>()
  for (const m of xml.matchAll(RANGE_END)) {
    const id = m[2] && /\s(?:[\w.-]+:)?id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(m[4])
    if (!id) continue
    const key = `${m[2]} ${id[1] ?? id[2]}`
    let r = out.get(key)
    if (!r) out.set(key, (r = {}))
    const side = m[3] === 'Start' ? 'start' : 'end'
    if (r[side] === undefined) r[side] = m.index
    else r.many = true
  }
  return out
}

/** `xml` with one start, the first, and one end, the last, of each range of `keys` */
function onceIn(xml: string, keys: Set<string>): string {
  const last = new Map<string, number>()
  const keyOf = (kind: string, attrs: string) => {
    const id = /\s(?:[\w.-]+:)?id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(attrs)
    return id ? `${kind} ${id[1] ?? id[2]}` : ''
  }
  for (const m of xml.matchAll(RANGE_END)) if (m[2] && m[3] === 'End') last.set(keyOf(m[2], m[4]), m.index)
  const begun = new Set<string>()
  return xml.replace(RANGE_END, (all: string, _q, kind: string | undefined, end: string | undefined, attrs: string | undefined, at: number) => {
    const key = kind ? keyOf(kind, attrs!) : ''
    if (!keys.has(key)) return all
    if (end === 'End') return last.get(key) === at ? all : ''
    return begun.has(key) ? '' : (begun.add(key), all)
  })
}

const HAS_TEXT = /<(?:[\w.-]+:)?(?:t|sym|drawing|pict|object)(?=[\s>/])/

/**
 * The body `xml` with those ends of the bookmarks `keys` that went with deleted rows put at what is left of their text: a
 * start before the first paragraph of the file that is still there after it, an end after the last one before it (Word). A
 * bookmark of no text by now is left as it is, with one end. Undefined: none is put.
 */
function endsPut(doc: DocxDocument, xml: string, keys: Set<string>, now: ReturnType<typeof rangesIn>): string | undefined {
  const nodes = parseRaw(xml)
  const order = doc.order()
  const paras = collectParasRaw(nodes)
  if (order.length !== paras.length || serialize(nodes) !== xml) return undefined
  const place = new Map(order.map((pid, i) => [pid, i]))
  const all = new Set([...doc.itemParas.values()].flat())
  const placed = new Map<number, { start: RNode; end: RNode }>()
  /**
   * The paragraph to put an end in that belongs to paragraph `pid` of the file: Enter in it makes more of them, the first
   * has its id. The first with text of it for a start, the last for an end; not one copied behind the next of the file
   */
  const placeOf = (pid: number, side: 'start' | 'end') => {
    const known = placed.get(pid)
    if (known) return known[side]
    const i = place.get(pid)!
    const parts = [i]
    const made = (at: number) => doc.genXml.has(order[at]) && madeOf.get(doc)?.get(order[at])?.has(pid)
    for (let k = i + 1; k < order.length && !all.has(order[k]); k++) if (made(k)) parts.push(k)
    const full = parts.filter((k) => HAS_TEXT.test(serialize(paras[k].node)))
    const [first, last] = [0, -1].map((n) => paras[(full.length ? full : parts).at(n)!].node)
    placed.set(pid, { start: first, end: last })
    return side === 'start' ? first : last
  }
  /** the paragraphs of the file, and the ends of these bookmarks in them */
  const file: number[] = []
  const ends = new Map<string, { at: number; node: RNode }>()
  for (const item of [...doc.itemParas.keys()].sort((a, b) => a - b)) {
    const locs = doc.items[item].includes('bookmark') && [...rangesIn(doc.items[item]).keys()].some((k) => keys.has(k)) ? collectParasRaw(parseItem(doc, item)) : []
    doc.itemParas.get(item)!.forEach((pid, ord) => {
      if (locs[ord])
        walkOoxml(locs[ord].node, (c) => {
          const m = /^bookmark(Start|End)$/.exec(local(c.q))
          const key = `bookmark ${getAttr(c, prefixOf(c.q) + 'id')} ${m?.[1]}`
          if (m && !ends.has(key)) ends.set(key, { at: file.length, node: c })
        }, DOCX_UNDERSTOOD)
      file.push(pid)
    })
  }
  const put: { key: string; list: RChild[]; mark: RNode }[] = []
  /** where the text of a paragraph begins, behind its properties */
  const first = new Map<RNode, number>()
  for (const key of keys) {
    const [start, end] = [ends.get(`${key} Start`), ends.get(`${key} End`)]
    if (!start || !end) continue
    for (const [gone, by, side] of [[start, 1, 'start'], [end, -1, 'end']] as const) {
      if (now.get(key)?.[side] !== undefined) continue
      let i = gone.at
      while (i >= start.at && i <= end.at && !place.has(file[i])) i += by
      const p = i >= start.at && i <= end.at ? placeOf(file[i], side) : undefined
      if (!p) break
      const mark = { ...gone.node }
      if (!first.has(p)) first.set(p, p.c.findIndex((c) => isNode(c) && local(c.q) === 'pPr') + 1)
      p.c.splice(side === 'start' ? first.get(p)! : p.c.length, 0, mark)
      p.self = false
      put.push({ key, list: p.c, mark })
    }
  }
  const text = serialize(nodes)
  const ranges = rangesIn(text)
  // (looked for once, not between the ends of each: thousands of bookmarks can be at one place)
  const texts = [...text.matchAll(new RegExp(HAS_TEXT, 'g'))].map((m) => m.index)
  const bare = put.filter(({ key }) => {
    const { start = 0, end = 0 } = ranges.get(key) ?? {}
    let [lo, hi] = [0, texts.length]
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (texts[mid] < start) lo = mid + 1
      else hi = mid
    }
    return !(texts[lo] < end)
  })
  if (bare.length === put.length) return undefined
  const none = new Set<RChild>(bare.map((b) => b.mark))
  for (const list of new Set(bare.map((b) => b.list))) {
    const kept = list.filter((c) => !none.has(c))
    list.length = 0
    for (const c of kept) list.push(c)
  }
  return serialize(nodes)
}

/**
 * The ranges of the tables the editor wrote again, or deleted, as the body `xml` can have them. Of a range the file has
 * whole, no end stands alone: one that went with what was deleted (in a paragraph, between cells) takes the other, wherever
 * that is, but for a bookmark some of whose text is left (see `endsPut`). One whose end came to stand before its start
 * (paragraphs moved into a merged cell) keeps its name, empty, where it starts. An id the file marks more than one range
 * with (some programs write that) does not say which end goes with which start: those are left as they are. And a bookmark
 * of some columns of a table (w:colFirst, w:colLast) covers its rows whole once columns moved: the numbers would name others.
 */
function fixRanges(doc: DocxDocument, xml: string): string {
  // (whichever paragraph is written anew: the one that had an end can be gone by now, and nothing of it says so)
  const cuts = doc.order().some((pid) => doc.genXml.has(pid))
  if (!doc.itemXml.size && !cuts) return xml
  const items = new Set<number>()
  const shifted = new Set<string>()
  for (const id of doc.itemXml.keys()) {
    const { item } = placeOfTable(id)
    items.add(item)
    if (colsShifted.get(doc)?.has(id)) for (const key of rangesIn(doc.items[item]).keys()) shifted.add(key)
  }
  const file = rangesIn(doc.items.join(''))
  const ours = new Set([...items].flatMap((i) => [...rangesIn(doc.items[i]).keys()]))
  if (cuts) for (const key of file.keys()) if (/^(bookmark|perm) /.test(key)) ours.add(key)
  if (!ours.size) return xml
  for (const [key, r] of file)
    if (r.many) {
      ours.delete(key)
      shifted.delete(key)
    }
  let now = rangesIn(xml)
  // (there twice, each half of a paragraph having it: around all of it)
  const twice = new Set([...ours].filter((k) => now.get(k)?.many))
  if (twice.size) now = rangesIn((xml = onceIn(xml, twice)))
  const whole = (r: { start?: number; end?: number } | undefined) => r?.start !== undefined && r.end !== undefined && r.start < r.end
  // (in the order of the file, not of `ours`: that one follows which table a copy wrote first, and `endsPut` writes
  // the ends it puts at one place in this order)
  const cut = new Set([...file.keys()].filter((k) => ours.has(k) && k.startsWith('bookmark ') && whole(file.get(k)) && (now.get(k)?.start === undefined || now.get(k)!.end === undefined)))
  const put = cut.size ? endsPut(doc, xml, cut, now) : undefined
  if (put !== undefined) now = rangesIn((xml = put))
  const broken = new Set([...ours].filter((k) => whole(file.get(k)) && now.has(k) && !whole(now.get(k))))
  if (!broken.size && !shifted.size) return xml
  /** the ends of the broken ranges that have both, to be put right after their starts */
  const turned = new Map<string, string>()
  for (const key of broken) {
    const r = now.get(key)!
    if (r.start === undefined || r.end === undefined) continue
    RANGE_END.lastIndex = r.end
    turned.set(key, RANGE_END.exec(xml)![0])
  }
  RANGE_END.lastIndex = 0
  return xml.replace(RANGE_END, (all: string, _q, kind?: string, end?: string, attrs?: string) => {
    const id = kind && /\s(?:[\w.-]+:)?id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(attrs!)
    if (!id) return all
    const key = `${kind} ${id[1] ?? id[2]}`
    const after = turned.get(key)
    if (broken.has(key) && (after === undefined || end === 'End')) return ''
    const start = end === 'Start' && shifted.has(key) ? all.replace(/\s+(?:[\w.-]+:)?col(?:First|Last)\s*=\s*(?:"[^"]*"|'[^']*')/g, '') : all
    return after === undefined ? start : start + after
  })
}

/**
 * The main part's XML with the body as the editor left it (undefined: it changed nothing). Every paragraph is written
 * as the document holds it now (see `paraXml`, `remarked`): the same document is written the same, whatever edits
 * made it, on whichever copy.
 */
/** the content controls and custom XML elements around blocks in `nodes` */
function heldControls(nodes: RChild[], into = new Set<RNode>()): Set<RNode> {
  for (const n of nodes) {
    if (!isNode(n) || local(n.q) === 'p') continue
    if ((local(n.q) === 'sdt' || local(n.q) === 'customXml') && hasBlock(n)) into.add(n)
    heldControls(n.c, into)
  }
  return into
}

/**
 * `nodes` without those of `controls` that have no block left (their paragraphs were deleted): an empty control is
 * nothing a user can see, fill or delete. The bookmarks and other marks in it stay.
 */
function withoutEmptied(nodes: RChild[], controls: Set<RNode>): RChild[] {
  if (!controls.size) return nodes
  return nodes.flatMap((n): RChild[] => {
    if (!isNode(n) || local(n.q) === 'p') return [n]
    n.c = withoutEmptied(n.c, controls)
    return controls.has(n) && !hasBlock(n) ? marksOf(n) : [n]
  })
}

/** `xml`, a table written again (its paragraphs are slots yet), whose controls show their prompt only where it still stands */
function answeredIn(doc: DocxDocument, xml: string): string {
  const nodes = parseRaw(xml)
  const visit = (n: RNode) => {
    if (!showsPrompt(n)) return
    const flows = flowsIn(n.c, inSlots)
    const pids = flows.flat().filter((x) => typeof x === 'number')
    if (!pids.length) return
    const all = [...new Set(pids.flatMap((pid) => promptsAt(doc, pid)))]
    const same = all.filter((x) => x.id === controlId(n))
    const was = same.length ? same : all
    if (!(was.length ? was.some((x) => promptStands(doc, x, flows)) : promptStands(doc, undefined, flows))) noPrompt(n)
  }
  for (const n of nodes) if (isNode(n)) walkOoxml(n, visit)
  return serialize(nodes)
}

async function bodyXml(doc: DocxDocument): Promise<string | undefined> {
  if (!doc.groups.size && !doc.itemXml.size) return undefined
  const regen = await remarked(doc, bodyOrder(doc))
  const body = bodyScope(doc)
  /** block `pid` as it is written where `to` holds */
  const written = async (pid: number, to: Scope): Promise<string> => {
    // (a table of the file, next to the block it stands by now)
    if (pid < 0) {
      const { item, nth } = placeOfTable(tableOf(pid))
      if (doc.tableItems.has(item)) return movedXml((await itemXml(item)).trimEnd(), body, to)
      const xml = doc.itemXml.get(tableOf(pid))
      const from = scopeOf(doc, rawTables(parseItem(doc, item))[nth].node)
      return xml !== undefined ? fill(movedXml(xml, from, to), to) : movedXml(await itemXml(item, nth), from, to)
    }
    const xml = doc.genXml.get(pid)
    // (a new table: the paragraphs of its cells go in their places)
    if (doc.newTables.has(pid)) return fill(movedXml(xml ?? '', body, to), to)
    // (one written otherwise than as read stands where the one it is made from does)
    const orig = origPara(doc, xml !== undefined ? (doc.madeFrom.get(pid) ?? pid) : pid)
    const from = orig ? scopeOf(doc, orig) : body
    if (xml !== undefined) return movedXml(xml, from, to)
    const p = regen.has(pid) ? rootEl(parseRaw(await writtenAsRead(doc, pid))) : orig
    return p ? serialize(moved(doc.sectFrom.has(pid) ? withSect(doc, p, doc.sectFrom.get(pid), from) : p, from, to)) : ''
  }
  /** a regenerated table that stands in the scope `at`, with its paragraphs */
  const fill = async (xml: string, at: Scope): Promise<string> => {
    if (!xml.includes('\u0001')) return xml
    if (xml.includes('showingPlcHdr')) xml = answeredIn(doc, xml)
    if (xml.includes('xmlns')) {
      const nodes = parseRaw(xml)
      const rec = async (list: RChild[], s: Scope) => {
        for (const [i, n] of list.entries()) {
          if (isNode(n)) await rec(n.c, inside(s, n.a))
          else if (n.includes('\u0001')) list[i] = await fill(n, s)
        }
      }
      await rec(nodes, at)
      return serialize(nodes)
    }
    const parts = xml.split(SLOT_RE)
    // (split keeps the ids caught: every other part)
    for (let k = 1; k < parts.length; k += 2) parts[k] = await written(Number(parts[k]), at)
    return parts.join('')
  }
  const touched = new Set<number>()
  const groups = settled(doc)
  /** the items that are a table, where something else than that table stands */
  const placed = new Set<number>()
  for (const key of groups.keys()) {
    const item = parseInt(key)
    ;(key.endsWith(':-1') && doc.tableItems.has(item) ? placed : touched).add(item)
  }
  for (const id of doc.itemXml.keys()) touched.add(placeOfTable(id).item)
  for (const pid of regen) {
    const at = doc.origLoc.get(pid)
    if (at) touched.add(at.item)
  }
  /** body item `i` with its paragraphs and tables as they are now; `only`: just that one of its tables, as the file has it but for its paragraphs (it stands elsewhere) */
  const itemXml = async (i: number, only?: number): Promise<string> => {
    if (only === undefined && !touched.has(i)) return doc.items[i]
    const nodes = parseItem(doc, i)
    const controls = heldControls(nodes)
    const tables = doc.tables.get(i) ?? []
    const locs = tables.length ? rawTables(nodes) : []
    // (the paragraphs of a regenerated table are written with it)
    const skipped = only === undefined ? tables.filter((t) => doc.itemXml.has(t.id)) : [{ from: 0, to: tables[only].from }, { from: tables[only].to, to: Infinity }]
    const paras = collectParasRaw(nodes)
    const prompts = promptsOf(doc, i).list
    if (prompts.length) {
      const list = [...controls]
      const ords = new Map(paras.map((loc, o) => [loc.node, o]))
      const places = new Map(locs.map((loc, nth) => [loc.node, nth]))
      const now = (x: RChild) => {
        if (!isNode(x)) return undefined
        const o = ords.get(x)
        if (o !== undefined) return { held: groups.get(`${i}:${o}`) ?? [doc.ordPid.get(`${i}:${o}`) ?? x] }
        const nth = places.get(x)
        const again = nth === undefined ? undefined : doc.itemXml.get(tables[nth].id)
        return again === undefined ? undefined : { nodes: parseRaw(again) }
      }
      for (const x of prompts) if (!promptStands(doc, x, flowsIn(list[x.control].c, (n) => now(n) ?? (isNode(n) ? undefined : inSlots(n))))) noPrompt(list[x.control])
    }
    let next = 0
    for (let o = 0; o < paras.length; o++) {
      while (next < skipped.length && o >= skipped[next].to) next++
      if (next < skipped.length && o >= skipped[next].from) continue
      const own = doc.ordPid.get(`${i}:${o}`)
      const g = groups.get(`${i}:${o}`) ?? (own !== undefined && regen.has(own) ? [own] : undefined)
      if (!g) continue
      const loc = paras[o]
      const xml: string[] = []
      for (const pid of g) xml.push(await written(pid, scopeOf(doc, loc.node)))
      loc.list[loc.index] = xml.join('')
    }
    if (only !== undefined) return serialize(locs[only].node)
    const xml: (string | undefined)[] = []
    for (const [nth, t] of tables.entries()) {
      const id = fileTable(t.id)
      // (what is put next to a table that is the whole item goes next to the item, see below)
      const g = (doc.tableItems.has(i) ? undefined : groups.get(`${i}:${-1 - nth}`)) ?? [id]
      const at = scopeOf(doc, locs[nth].node)
      const parts: string[] = []
      for (const x of g) parts.push(x !== id ? await written(x, at) : doc.itemXml.has(t.id) ? await fill(doc.itemXml.get(t.id)!, at) : serialize(locs[nth].node))
      xml.push(g.length === 1 && g[0] === id && !doc.itemXml.has(t.id) ? undefined : parts.join(''))
    }
    return serialize(withoutEmptied(tables.length ? putTables(nodes, locs, xml) : nodes, controls))
  }
  const out: string[] = [doc.prefix]
  for (let i = 0; i < doc.items.length; i++) {
    const g = placed.has(i) ? groups.get(`${i}:-1`) : undefined
    if (!g) {
      // (nearly every item of a long document: not waited for)
      out.push(touched.has(i) ? await itemXml(i) : doc.items[i])
      continue
    }
    // the place of a table that is the whole item: that item, and what was put next to it (of a deleted one, the marks beside it stay)
    if (doc.itemXml.get(i) === '') out.push((await itemXml(i)).trimEnd())
    for (const id of g) out.push(await written(id, body))
    out.push(/\s*$/.exec(doc.items[i])?.[0] ?? '')
  }
  out.push(doc.suffix)
  const others = () => Promise.all([...doc.rels.values()].filter((r) => !r.external && /\/(header|footer|footnotes|endnotes|comments)$/.test(r.type) && doc.pkg.has(r.target)).map((r) => doc.pkg.text(r.target)))
  const here = new Set(doc.order())
  // (a paragraph written as the file's own XML: its controls stand there)
  const standing = (pid: number) => here.has(pid) && !doc.genXml.has(pid) && !regen.has(pid)
  // (ranges first: that pass takes marks out and puts them elsewhere. The controls written again from one of the file
  // before those of new table rows, which take ids clear of every number there is by then)
  const numbered = numberDrawings(await numberControls(numberChanges(fixMoves(doc.items.some(hasMoves) ? doc.items.join('') : '', fixRanges(doc, out.join('')), doc.settled), doc.nextTrackId), standing, others), drawingBase(doc))
  return numberNewControls(numbered, others)
}

/**
 * A note has one reference: a further one (of a copy, or of a move that is tracked: there and here) is written with a
 * copy of the note under a free id, as Word writes it. References the file has itself to one note stay so. Taken in the
 * order they stand, so that every copy of a room writes the same. (A Markdown file names a note as often as it likes.)
 */
async function ownNotes(pkg: OpcPackage, doc: DocxDocument, xml: string): Promise<string> {
  if (doc.markdown) return xml
  for (const kind of ['footnote', 'endnote']) {
    const ref = () => inTags(`(<(?:[\\w.-]+:)?${kind}Reference(?:\\s+[\\w.:-]+\\s*=\\s*(?:"[^"]*"|'[^']*'))*?\\s+(?:[\\w.-]+:)?id\\s*=\\s*["'])(-?\\d+)`)
    const had = new Map<string, number>()
    for (const item of [doc.prefix, ...doc.items, doc.suffix]) for (const m of item.matchAll(ref())) if (m[2]) had.set(m[2], (had.get(m[2]) ?? 0) + 1)
    const met = new Map<string, number>()
    const further = (id: string) => {
      met.set(id, (met.get(id) ?? 0) + 1)
      return met.get(id)! > Math.max(1, had.get(id) ?? 0)
    }
    if (![...xml.matchAll(ref())].some((m) => m[2] && further(m[2]))) continue
    const part = [...(await pkg.rels(doc.mainPath)).values()].find((r) => !r.external && r.type.endsWith(`/${kind}s`) && pkg.has(r.target))?.target
    if (!part) continue
    const notes = await pkg.text(part)
    let next = Math.max(0, ...[...notes.matchAll(new RegExp(`<(?:[\\w.-]+:)?${kind}\\s[^>]*?\\bw:id\\s*=\\s*["'](\\d+)`, 'g'))].map((m) => Number(m[1]))) + 1
    const copies: string[] = []
    met.clear()
    xml = xml.replace(ref(), (all: string, head?: string, id?: string) => {
      if (!head || !further(id!)) return all
      const note = new RegExp(`<((?:[\\w.-]+:)?${kind})(?=\\s)[^>]*?\\bw:id\\s*=\\s*["']${id}["'][^>]*?(?<!/)>[^]*?</\\1>`).exec(notes)?.[0]
      if (!note) return all
      // (what has a name of its own stays with the first: comment ranges, bookmarks, the ids of paragraphs)
      copies.push(note.replace(/(\bw:id\s*=\s*["'])-?\d+/, `$1${next}`).replace(/<w:(?:commentRangeStart|commentRangeEnd|commentReference|bookmarkStart|bookmarkEnd)\b[^>]*\/>|\sw14:(?:paraId|textId)="[^"]*"/g, ''))
      return `${head}${next++}`
    })
    pkg.setPart(part, notes.replace(new RegExp(`</(?:[\\w.-]+:)?${kind}s>\\s*$`), (end) => copies.join('') + end))
  }
  return xml
}

/**
 * What a save writes of the document itself, worked out from the document and written nowhere: the main part's XML
 * (undefined: the file's, which no edit reached) and the comment parts (undefined: as they are). The save puts them
 * in the package (`saveDocx`); the document's fingerprint is made of them (`docxDigest`).
 */
export async function savedParts(doc: DocxDocument): Promise<{ body?: string; comments?: DocxCommentFile[] }> {
  const comments = doc.comments
  let body = await bodyXml(doc)
  let files: DocxCommentFile[] | undefined
  // comments: one range per thread in the body, then the comment parts when they changed
  if (body !== undefined || comments.dirty) {
    const num = commentNumbering(comments)
    // (the body as the file has it when no edit reached it: never the one a previous save left in the package, whose
    // new comments were numbered for that save's document)
    const fixed = fixCommentMarks(body ?? doc.prefix + doc.items.join('') + doc.suffix, comments, num, () => refsIn(doc.items))
    body = fixed.xml
    const lost = [...comments.inBody].some((id) => !fixed.found.has(id))
    if (comments.dirty || lost) files = docxCommentFiles(comments, num, fixed.found)
  }
  if (body !== undefined && doc.sectPids.size) body = keptHeaders(body, doc)
  // section properties are rebuilt from the file as opened on every save: the package's main part may hold a
  // previous save's, and a change undone since must not stay in it
  if (doc.sectTouched || doc.settled) body ??= doc.prefix + doc.items.join('') + doc.suffix
  // a body without a final sectPr (allowed: Word's defaults apply) gets one, or the changes below would be lost
  if (doc.hfNew.size || doc.titlePgSet !== undefined || doc.pageSet) body = withBodySect(body!)
  if (doc.hfNew.size || doc.titlePgSet !== undefined || doc.pageSet) body = rewriteSects(body!, sectChanges(doc))
  if (body) body = withoutGone(body)
  // an equation made from TeX (pasted): its TeX attributes are in a namespace Word must be told to ignore
  if (body?.includes(' oe:tex=') || (!!body && /<oe:md(Mark|Pic) /.test(body))) body = withMathNs(body)
  // (the same for the UTC time of a tracked change: a file from an older Word does not declare it)
  if (body?.includes(` ${UTC_ATTR}=`)) body = withIgnorable(body, 'w16du', W16DU_NS)
  // (last: comment marks are content of a control too)
  if (body !== undefined) body = fitControls(body, () => doc.prefix + doc.items.join('') + doc.suffix)
  return { body, comments: files }
}

/**
 * The package a save writes: a copy of the document's with the parts above in it. The document goes on as it was, and
 * what it saves later is what a copy that never saved does (comments whose text was gone at one save are in the next
 * one when an undo brought it back).
 */
async function savedPackage(doc: DocxDocument, keepUnused = false): Promise<OpcPackage> {
  if (!doc.ready) throw new Error('Document is still loading')
  const { body, comments } = await savedParts(doc)
  const pkg = doc.pkg.fork()
  if (comments) await writeDocxComments(pkg, doc.mainPath, doc.comments, comments)
  // (not for the .odt writer, which `keepUnused` is for: it tells a drawing, and a copy of one, by its id)
  if (body !== undefined) pkg.setPart(doc.mainPath, keepUnused ? body : await ownNotes(pkg, doc, await ownFrameParts(pkg, doc, ownCopies(doc, body))))
  const here = new Set(doc.bound ? doc.order() : [])
  if (body !== undefined && doc.bound) await doc.bound.save(pkg, doc.mainPath, doc.protection?.edit === 'trackedChanges', (pid) => here.has(pid) && !doc.genXml.has(pid))
  if (!keepUnused) await dropUnused(pkg, doc.mainPath)
  return pkg
}

/**
 * A fingerprint (32 hex digits) of the document: of the file a save would write, worked out on a copy of the package
 * (nothing is written). A save is a function of the document (see `paraXml`, `bodyXml`, `numberChanges`, the ids of
 * relationships, the names of pictures): two copies that hold the same document have the same fingerprint, whatever
 * edits made it and whatever they saved before; copies that differ in anything the file would hold do not.
 */
export async function docxDigest(doc: DocxDocument): Promise<string> {
  const pkg = await savedPackage(doc)
  // (one copy has a signature still, another was opened from a save that took it out)
  await pkg.unsign(true)
  const keys = await pkg.partKeys()
  const list = [...keys].map(([p, k]) => `${p.toLowerCase()}\u0000${k}`).sort()
  return hexOf(hash128(list.join('\n')), 32)
}

/** paragraph of the file → the ids of what stands in its place (see `DocxDocument.groups`), for those that are not there alone */
export function docxPlaces(doc: DocxDocument): Record<number, number[]> {
  const out: Record<number, number[]> = {}
  for (const [key, g] of doc.groups) {
    const own = doc.ordPid.get(key)
    if (own !== undefined && (g.length !== 1 || g[0] !== own)) out[own] = g.slice()
  }
  return out
}

/** `keepUnused`: with what was deleted still in its parts (see `dropUnused`): for a writer that compares the parts */
export async function saveDocx(doc: DocxDocument, keepUnused = false): Promise<Blob> {
  return (await savedPackage(doc, keepUnused)).save(DOCX_MIME)
}

/** a main part without the marks of a Markdown file (see `Run.mk` of markdown/held): they are the editor's alone */
export const withoutMdMarks = (xml: string): string => xml.replace(/<oe:md(?:Mark|Pic)(?: \w+="[^"]*")*\/>/g, '').replace(/<w:rPr><\/w:rPr>/g, '')

/** the root of the main part declares the TeX namespace */
export const withMathNs = (xml: string): string => withIgnorable(xml, 'oe', OE_NS)

/** the root of the main part declares the namespace `ns` as `prefix`, ignorable */
function withIgnorable(xml: string, prefix: string, ns: string): string {
  const m = /<(?:[\w.-]+:)?document\b[^>]*>/.exec(xml)
  return m ? xml.slice(0, m.index) + declareIgnorable(m[0], prefix, ns) + xml.slice(m.index + m[0].length) : xml
}
