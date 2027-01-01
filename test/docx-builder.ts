/**
 * The smallest Word documents for tests: document.xml from a body, styles.xml from style elements and document
 * defaults. Paragraphs and tables are written as WordprocessingML strings by the helpers below.
 */
import { writeZip } from '../src/core/zipwrite'

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'

export interface DocxParts {
  /** <w:style> elements */
  styles?: string
  /** the inside of <w:pPrDefault><w:pPr> */
  pPrDefault?: string
  /** the inside of <w:rPrDefault><w:rPr> */
  rPrDefault?: string
  /** the body's section properties (page size, margins): a letter page with 1 inch margins when absent */
  sectPr?: string
  /** more parts (headers, footers, notes, settings, pictures) by their path in the package */
  files?: Record<string, string | Uint8Array>
  /** more relationships of the document part (<Relationship> elements) */
  rels?: string
  /** more content types (<Override> / <Default> elements) */
  types?: string
  /** the inside of <w:settings>: the document has a settings part when given */
  settings?: string
}

/** a part of WordprocessingML: the root element named `root` around `body`, with the namespaces of the main part */
export const wordPart = (root: string, body: string) => `${XML}<w:${root} xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml">${body}</w:${root}>`

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

/** a paragraph: `pPr` is the inside of <w:pPr>, the text one run (`\n`: a line break) */
export const para = (text: string, pPr = '') =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${text ? `<w:r>${text.split('\n').map((t, i) => `${i ? '<w:br/>' : ''}<w:t xml:space="preserve">${esc(t)}</w:t>`).join('')}</w:r>` : ''}</w:p>`

/** a table with a grid line on every cell: `rows[r][c]` the text of a cell; `header` leading rows repeat on each page */
export function table(rows: string[][], opts: { widths?: number[]; header?: number; trPr?: (r: number) => string; tcPr?: (r: number, c: number) => string } = {}) {
  const n = rows[0]?.length ?? 1
  const widths = opts.widths ?? Array<number>(n).fill(Math.floor(9360 / n))
  const line = '<w:top w:val="single" w:sz="4" w:color="000000"/><w:left w:val="single" w:sz="4" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:color="000000"/><w:right w:val="single" w:sz="4" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:color="000000"/>'
  const trs = rows.map((cells, r) => {
    const trPr = `${r < (opts.header ?? 0) ? '<w:tblHeader/>' : ''}${opts.trPr?.(r) ?? ''}`
    const tcs = cells.map((t, c) => `<w:tc><w:tcPr><w:tcW w:w="${widths[c]}" w:type="dxa"/>${opts.tcPr?.(r, c) ?? ''}</w:tcPr>${para(t)}</w:tc>`)
    return `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${tcs.join('')}</w:tr>`
  })
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${line}</w:tblBorders></w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${trs.join('')}</w:tbl>`
}

/** the parts of a document with one list (w:numId 1): the inside of each <w:lvl> */
export const listParts = (...levels: string[]): Pick<DocxParts, 'files' | 'rels' | 'types'> => ({
  files: { 'word/numbering.xml': wordPart('numbering', `<w:abstractNum w:abstractNumId="0">${levels.map((l, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/>${l}</w:lvl>`).join('')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`) },
  rels: `<Relationship Id="rIdNum" Type="${R}/numbering" Target="numbering.xml"/>`,
  types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
})
/** an item of that list; `pPr`: more of its <w:pPr>, after w:numPr */
export const item = (text: string, ilvl = 0, pPr = '') => para(text, `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr>${pPr}`)

const LETTER = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

/** the settings of a document laid out as Word lays it out in the mode `n`: 15 from 2013 on, 14 and below (and none said) before */
export const mode = (n: number) => `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${n}"/></w:compat>`

/** Word's own table style, which the files it writes have: with it a table that says no indent has one of 0 */
export const NORMAL_TABLE = '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>'

/** a .docx holding `body` (paragraphs and tables) */
export function bareDocx(body: string, parts: DocxParts = {}): Promise<Blob> {
  const defaults = `<w:docDefaults><w:rPrDefault><w:rPr>${parts.rPrDefault ?? '<w:sz w:val="22"/>'}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>${parts.pPrDefault ?? ''}</w:pPr></w:pPrDefault></w:docDefaults>`
  const normal = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
  return writeZip(
    new Map(
      Object.entries({
        '[Content_Types].xml': `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>${parts.settings === undefined ? '' : '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'}${parts.types ?? ''}</Types>`,
        '_rels/.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
        'word/_rels/document.xml.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>${parts.settings === undefined ? '' : `<Relationship Id="rId2" Type="${R}/settings" Target="settings.xml"/>`}${parts.rels ?? ''}</Relationships>`,
        'word/styles.xml': `${XML}<w:styles xmlns:w="${W}">${defaults}${normal}${parts.styles ?? ''}</w:styles>`,
        'word/document.xml': wordPart('document', `<w:body>${body}<w:sectPr>${parts.sectPr ?? LETTER}</w:sectPr></w:body>`),
        ...(parts.settings === undefined ? {} : { 'word/settings.xml': wordPart('settings', parts.settings) }),
        ...parts.files,
      }),
    ),
    DOCX,
  )
}
