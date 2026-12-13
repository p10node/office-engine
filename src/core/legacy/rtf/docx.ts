/** The DOCX package of a read RTF document: document, styles, numbering, settings, headers / footers, notes, media. */
import { OoxmlPack, WML_CT as WML, WML_NS as NS, wmlDocumentXml, wmlNotesXml, XML_HEAD } from '../../ooxml'
import { rPrSet } from './props'
import type { RtfReader } from './reader'

export function packDocx(r: RtfReader, wrap?: { before: string; after: string }): Promise<Blob> {
  const pack = new OoxmlPack()
  const doc = r.docPart
  const add = (path: string, type: string, xml: string, part?: typeof doc) => pack.add(path, xml, `${WML}.${type}+xml`, part)

  // styles: the document defaults, then the stylesheet's styles
  const st = r.styles
  const dRPr = rPrSet(r.tables, st.defChp)
  // (an RTF paragraph has widow control only with \widowctrl (the document) or \widctlpar; OOXML without it means on)
  const dPPr = st.defPap.widctl ? '' : '<w:widowControl w:val="0"/>'
  add(
    'word/styles.xml',
    'styles',
    `${XML_HEAD}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr>${dRPr}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>${dPPr}</w:pPr></w:pPrDefault></w:docDefaults>${st.xml()}</w:styles>`,
  )
  doc.rel('styles', 'styles.xml')

  const numbering = r.num.xml()
  if (numbering) {
    add('word/numbering.xml', 'numbering', `${XML_HEAD}<w:numbering ${NS}>${numbering}</w:numbering>`)
    doc.rel('numbering', 'numbering.xml')
  }

  const d = r.doc
  const notes = r.footnotes.length > 0
  const ends = r.endnotes.length > 0
  add(
    'word/settings.xml',
    'settings',
    `${XML_HEAD}<w:settings ${NS}>${d.mirror ? '<w:mirrorMargins/>' : ''}<w:defaultTabStop w:val="${d.deftab}"/>${d.facing ? '<w:evenAndOddHeaders/>' : ''}` +
      '<w:characterSpacingControl w:val="doNotCompress"/>' +
      (notes ? '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>' : '') +
      (ends ? '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>' : '') +
      '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>',
  )
  doc.rel('settings', 'settings.xml')

  if (notes) {
    add('word/footnotes.xml', 'footnotes', wmlNotesXml('footnote', r.footnotes.join('')), r.notePart)
    doc.rel('footnotes', 'footnotes.xml')
  }
  if (ends) {
    add('word/endnotes.xml', 'endnotes', wmlNotesXml('endnote', r.endnotes.join('')), r.endPart)
    doc.rel('endnotes', 'endnotes.xml')
  }

  for (const [path, { part, xml }] of r.hfFiles) {
    const header = /\/header\d+\.xml$/.test(path)
    const tag = header ? 'hdr' : 'ftr'
    add(path, header ? 'header' : 'footer', `${XML_HEAD}<w:${tag} ${NS}>${xml}</w:${tag}>`, part)
  }

  for (const [path, bytes] of r.media.files) pack.addMedia(path, bytes)
  const body = (wrap?.before ?? '') + (r.body.blocks.join('') || '<w:p/>') + (wrap?.after ?? '')
  pack.addPart(doc, wmlDocumentXml(body, r.finalSect), `${WML}.document.main+xml`, true)
  return pack.pack('word/document.xml', `${WML}.document`)
}
