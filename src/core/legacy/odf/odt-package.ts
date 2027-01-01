/** WordprocessingML pieces of the OpenDocument text converter: runs, notes, settings, document properties and the package. */
import { resolveBidi, RTL } from '../../bidi'
import { OoxmlPack, Part, WML_CT as WML, WML_NS as NS, wmlNotesXml, XML_HEAD } from '../../ooxml'
import { escText } from '../../raw'
import { addDocProps, type DocProps } from '../props'
import type { PartData } from '../../zipwrite'
import type { OdtMedia } from './odt-draw'
import { tw } from './odt-props'

export { NS, WML }

/** a piece of a paragraph: text with its properties, or what is written as it is */
interface Piece {
  text: string
  rPr?: string
  /** the XML of what is no text (`text` is what stands for it in the line), or of the field that shows the text */
  xml?: string | ((run: string) => string)
}

/** a letter: in text of an even level they all run from left to right */
const LETTER = /\p{L}/u

/** collects a paragraph's runs; adjacent text with the same properties shares a run */
export class Runs {
  private pieces: Piece[] = []
  private end: Piece | undefined
  /** white space collapsing: the last character was a space (true at the start: leading spaces go) */
  space = true
  inLink = false
  /** the last text added (what a word can go on from) */
  last = ''
  /** how much there is so far */
  length = 0

  text(t: string, rPr: string) {
    if (!t) return
    if (this.end?.rPr === rPr) this.end.text += t
    else this.pieces.push((this.end = { text: t, rPr }))
    this.length += t.length
    this.last = t
  }

  /** a field: `field` puts the element around the run with what it shows */
  field(shown: string, rPr: string, field: (run: string) => string) {
    this.pieces.push({ text: shown, rPr, xml: field })
    this.end = undefined
    this.length += shown.length
    this.last = shown
  }

  /** `shows`: it takes room in the line, as a picture does */
  raw(x: string, shows = false) {
    this.pieces.push({ text: shows ? '\ufffc' : '', xml: x })
    this.end = undefined
    this.length += x.length
  }

  /**
   * The runs, for a paragraph that is right to left or not. OpenDocument leaves it to the letters which way text runs;
   * in Word a run says it (w:rtl), and what does not is laid out as left to right text, its spaces and brackets too.
   */
  xml(bidi = false): string {
    const { pieces } = this
    const write = (p: Piece, text: string, rPr: string) => {
      const run = runXml(text, rPr)
      return typeof p.xml === 'function' ? p.xml(run) : run
    }
    if (!pieces.some((p) => p.rPr !== undefined && RTL.test(p.text))) return pieces.map((p) => (typeof p.xml === 'string' ? p.xml : write(p, p.text, p.rPr!))).join('')
    const line = pieces.map((p) => p.text).join('')
    const rtl = rtlParts(line, bidi)
    let out = ''
    let at = 0
    for (const p of pieces) {
      const end = at + p.text.length
      if (typeof p.xml === 'string') out += p.xml
      else if (p.xml) out += write(p, p.text, rtl[at] ? rtlRPr(p.rPr!) : p.rPr!)
      else
        for (let from = at; from < end; ) {
          let to = from + 1
          while (to < end && rtl[to] === rtl[from]) to++
          out += write(p, line.slice(from, to), rtl[from] ? rtlRPr(p.rPr!) : p.rPr!)
          from = to
        }
      at = end
    }
    return out
  }
}

/** which characters of a paragraph's text run from right to left (1), and the numbers that stand in such text */
function rtlParts(text: string, bidi: boolean): Uint8Array {
  const levels = resolveBidi(text, bidi ? 1 : 0)
  const out = new Uint8Array(text.length)
  for (let i = 0; i < text.length; ) {
    let j = i + 1
    while (j < text.length && levels[j] === levels[i]) j++
    // (of level 2 are numbers between right-to-left words, and in a right-to-left paragraph left-to-right words too)
    if (levels[i] & 1 || (levels[i] && !LETTER.test(text.slice(i, j)))) out.fill(1, i, j)
    i = j
  }
  return out
}

/** run properties that say right to left too, at their place: only the emphasis mark and the language come after it, and the mark of its element */
function rtlRPr(rPr: string): string {
  const at = rPr.search(/<w:em |<w:lang |<oeo:src |<\/w:rPr>/)
  return at < 0 ? '<w:rPr><w:rtl/></w:rPr>' : `${rPr.slice(0, at)}<w:rtl/>${rPr.slice(at)}`
}

const SPECIAL = /[\t\n\u00ad\u2011]/
/** carriage returns and lone surrogate halves (escText drops the other characters XML cannot hold) */
const DIRTY = /[\r\ud800-\udfff]/
const CLEAN = /\r|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g

const tText = (t: string) => {
  const x = escText(DIRTY.test(t) ? t.replace(CLEAN, '') : t)
  return x ? `<w:t xml:space="preserve">${x}</w:t>` : ''
}

/** a run of text: tabs, breaks and hyphens become their elements; characters XML cannot hold are dropped */
function runXml(t: string, rPr: string): string {
  let out = ''
  if (!SPECIAL.test(t)) out = tText(t)
  else
    for (const part of t.split(/([\t\n\u00ad\u2011])/)) {
      if (part === '\t') out += '<w:tab/>'
      else if (part === '\n') out += '<w:br/>'
      else if (part === '\u00ad') out += '<w:softHyphen/>'
      else if (part === '\u2011') out += '<w:noBreakHyphen/>'
      else if (part) out += tText(part)
    }
  return out ? `<w:r>${rPr}${out}</w:r>` : ''
}

/** puts runs at the start of the first paragraph of some blocks (a new paragraph when they start otherwise) */
export function prependRuns(xml: string, runs: string): string {
  if (!runs) return xml
  if (xml.startsWith('<w:p><w:pPr>')) {
    const i = xml.indexOf('</w:pPr>') + 8
    return xml.slice(0, i) + runs + xml.slice(i)
  }
  if (xml.startsWith('<w:p>')) return '<w:p>' + runs + xml.slice(5)
  return `<w:p>${runs}</w:p>${xml}`
}

/** a cell, text box or note ends with a paragraph */
export const endWithParagraph = (xml: string, last = '<w:p/>') => (/(<\/w:p>|<w:p\/>)$/.test(xml) ? xml : xml + last)

/** footnotes.xml / endnotes.xml: Word's separators, then the notes */
export function notesXml(cls: 'footnote' | 'endnote', notes: string[]): string {
  return wmlNotesXml(cls, notes.join(''))
}

export interface SettingsOpts {
  /** default tab stop distance, points */
  tab?: number
  background: boolean
  evenOdd: boolean
  /** `noteProps` of the footnotes and the endnotes */
  notePr: string
  /** the space below a paragraph and the space above the next are added up, not the larger of the two taken */
  addSpace?: boolean
}

/** settings.xml */
export function settingsXml(o: SettingsOpts): string {
  return (
    `${XML_HEAD}<w:settings ${NS}>` +
    (o.background ? '<w:displayBackgroundShape/>' : '') +
    `<w:defaultTabStop w:val="${tw(o.tab && o.tab > 1 ? o.tab : 36)}"/>` +
    (o.evenOdd ? '<w:evenAndOddHeaders/>' : '') +
    o.notePr +
    `<w:compat>${o.addSpace ? '<w:doNotUseHTMLParagraphAutoSpacing/>' : ''}` +
    '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' +
    '</w:settings>'
  )
}

/** a part of the package (besides document.xml) and how word/document.xml relates to it */
export interface PackPart {
  path: string
  xml: string
  type: string
  /** relationship type from the document (none: referenced otherwise, e.g. headers) */
  rel?: string
  /** the part's own relationships */
  part?: Part
}

/** The files of the DOCX package. */
export function docxFiles(documentXml: string, doc: Part, parts: PackPart[], media: OdtMedia, props: DocProps | undefined): Map<string, PartData> {
  const pack = new OoxmlPack('word/document.xml', `${WML}.document`)
  for (const p of parts) {
    pack.add(p.path, p.xml, p.type, p.part)
    if (p.rel) doc.rel(p.rel, p.path.slice(5))
  }
  pack.addMain(doc, documentXml)
  for (const [name, bytes] of media.files) pack.addMedia(name, bytes)
  addDocProps(pack, props)
  return pack.parts()
}
