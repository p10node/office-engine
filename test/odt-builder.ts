/**
 * OpenDocument text files for tests: `odtFile` packs parts as LibreOffice does (the order of the entries, the manifest,
 * a folder entry); `RICH` is a document with what a text file can hold: lists that nest and go on, a table with header
 * rows, spans, a list and a table in it, comments, notes, fields, tracked changes, bookmarks, sections, an index,
 * frames, page styles.
 */
import { strToU8, zipSync } from 'fflate'

export const ODT = 'application/vnd.oasis.opendocument.text'

const NS = [
  ['office', 'office'], ['style', 'style'], ['text', 'text'], ['table', 'table'], ['draw', 'drawing'], ['fo', 'xsl-fo-compatible'], ['svg', 'svg-compatible'], ['meta', 'meta'], ['form', 'form'],
]
  .map(([p, n]) => `xmlns:${p}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`)
  .concat('xmlns:xlink="http://www.w3.org/1999/xlink"', 'xmlns:dc="http://purl.org/dc/elements/1.1/"', 'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"')
  .join(' ')
const HEAD = '<?xml version="1.0" encoding="UTF-8"?>\n'
export const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

export interface OdtParts {
  /** the content of office:text */
  body: string
  /** automatic styles of content.xml */
  auto?: string
  /** what office:document-styles holds */
  styles?: string
  /** more files, or others in place of those made here (null: left out) */
  files?: Record<string, string | Uint8Array | null>
  mime?: string
}

export async function odtFile(p: OdtParts): Promise<Blob> {
  const mime = p.mime ?? ODT
  const files = new Map<string, string | Uint8Array>([
    ['mimetype', mime],
    ['content.xml', `${HEAD}<office:document-content ${NS} office:version="1.3"><office:scripts/><office:font-face-decls><style:font-face style:name="Liberation Serif" svg:font-family="&apos;Liberation Serif&apos;" style:font-family-generic="roman"/></office:font-face-decls><office:automatic-styles>${p.auto ?? ''}</office:automatic-styles><office:body><office:text>${p.body}</office:text></office:body></office:document-content>`],
    ['styles.xml', `${HEAD}<office:document-styles ${NS} office:version="1.3">${p.styles ?? STYLES}</office:document-styles>`],
    ['meta.xml', `${HEAD}<office:document-meta ${NS} office:version="1.3"><office:meta><dc:title>Test</dc:title></office:meta></office:document-meta>`],
    ['settings.xml', `${HEAD}<office:document-settings ${NS} office:version="1.3"/>`],
  ])
  for (const [name, data] of Object.entries(p.files ?? {})) data === null ? files.delete(name) : files.set(name, data)
  const type = (n: string) => (n.endsWith('.png') ? 'image/png' : 'text/xml')
  if (!files.has('META-INF/manifest.xml'))
    files.set(
      'META-INF/manifest.xml',
      `${HEAD}<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${mime}"/>\n` +
        [...files.keys()].filter((n) => n !== 'mimetype').map((n) => ` <manifest:file-entry manifest:full-path="${n}" manifest:media-type="${type(n)}"/>\n`).join('') +
        '</manifest:manifest>',
    )
  // (the first entry, not compressed: as the format wants it)
  return new Blob([zipSync(Object.fromEntries([...files].map(([n, d]) => [n, [typeof d === 'string' ? strToU8(d) : d, { level: n === 'mimetype' ? 0 : 6 }]]))) as BlobPart], { type: mime })
}

/** a level of a list style, its text `36 * n` points in */
const level = (kind: 'bullet' | 'number', n: number, attrs: string) =>
  `<text:list-level-style-${kind} text:level="${n}" ${attrs}><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="${36 * n}pt" fo:text-indent="-18pt" fo:margin-left="${36 * n}pt"/></style:list-level-properties></text:list-level-style-${kind}>`
const layout = (name: string, w: number, h: number) =>
  `<style:page-layout style:name="${name}"><style:page-layout-properties fo:page-width="${w}pt" fo:page-height="${h}pt" fo:margin-top="56pt" fo:margin-bottom="56pt" fo:margin-left="56pt" fo:margin-right="56pt"/><style:header-style/><style:footer-style/></style:page-layout>`
const OUTLINE = [1, 2]
  .map((i) => `<text:outline-level-style text:level="${i}" style:num-format="1" text:display-levels="${i}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="space"/></style:list-level-properties></text:outline-level-style>`)
  .join('')

export const STYLES = `<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties style:tab-stop-distance="35pt"/><style:text-properties style:font-name="Liberation Serif" fo:font-size="12pt" fo:language="en" fo:country="US"/></style:default-style>
<style:style style:name="Standard" style:family="paragraph" style:class="text"/>
<style:style style:name="Text_20_body" style:display-name="Text body" style:family="paragraph" style:parent-style-name="Standard" style:class="text"><style:paragraph-properties fo:margin-top="0pt" fo:margin-bottom="7pt" fo:line-height="115%"/></style:style>
<style:style style:name="Heading_20_1" style:display-name="Heading 1" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Text_20_body" style:default-outline-level="1"><style:paragraph-properties fo:margin-top="12pt" fo:keep-with-next="always"/><style:text-properties fo:font-size="130%" fo:font-weight="bold"/></style:style>
<style:style style:name="Heading_20_2" style:display-name="Heading 2" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Text_20_body" style:default-outline-level="2"><style:text-properties fo:font-weight="bold"/></style:style>
<style:style style:name="Emphasis" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>
<style:style style:name="Internet_20_link" style:display-name="Internet link" style:family="text"><style:text-properties fo:color="#000080" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>
<style:style style:name="Graphics" style:family="graphic"/>
<text:outline-style style:name="Outline">${OUTLINE}</text:outline-style></office:styles>
<office:automatic-styles>${layout('pm1', 595, 842)}${layout('pm2', 842, 595)}</office:automatic-styles>
<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"><style:header><text:p text:style-name="Standard">Header</text:p></style:header><style:footer><text:p text:style-name="Standard"><text:page-number text:select-page="current">1</text:page-number></text:p></style:footer></style:master-page><style:master-page style:name="First" style:page-layout-name="pm1" style:next-style-name="Standard"/><style:master-page style:name="Landscape" style:page-layout-name="pm2"/></office:master-styles>`

export const AUTO = `<style:style style:name="P1" style:family="paragraph" style:parent-style-name="Standard" style:master-page-name="First"><style:paragraph-properties style:page-number="auto"/></style:style>
<style:style style:name="P2" style:family="paragraph" style:parent-style-name="Text_20_body" style:list-style-name="L1"/>
<style:style style:name="P3" style:family="paragraph" style:parent-style-name="Text_20_body" style:list-style-name="L2"/>
<style:style style:name="P4" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:text-align="center" style:justify-single-word="false" fo:margin="0.2in" fo:border="0.06pt solid #000000" fo:padding="0.05in" loext:contextual-spacing="false"/><style:text-properties fo:font-weight="bold" officeooo:rsid="0001" xmlns:officeooo="http://openoffice.org/2009/office"/></style:style>
<style:style style:name="P5" style:family="paragraph" style:parent-style-name="Standard" style:master-page-name="Landscape"><style:paragraph-properties style:page-number="auto"/></style:style>
<style:style style:name="P6" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:break-before="page"/></style:style>
<style:style style:name="P7" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties><style:tab-stops><style:tab-stop style:position="2in" style:type="right" style:leader-style="dotted" style:leader-text="."/></style:tab-stops></style:paragraph-properties></style:style>
<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold"/></style:style>
<style:style style:name="T2" style:family="text" style:parent-style-name="Emphasis"><style:text-properties fo:color="#ff0000"/></style:style>
<style:style style:name="T3" style:family="text"><style:text-properties fo:background-color="#ffff00"/></style:style>
<style:style style:name="fr1" style:family="graphic" style:parent-style-name="Graphics"><style:graphic-properties style:vertical-pos="top" style:vertical-rel="baseline"/></style:style>
<style:style style:name="fr2" style:family="graphic" style:parent-style-name="Graphics"><style:graphic-properties style:wrap="parallel" style:vertical-pos="from-top" style:vertical-rel="paragraph" style:horizontal-pos="from-left" style:horizontal-rel="paragraph"/></style:style>
<style:style style:name="Table1" style:family="table"><style:table-properties style:width="432pt" table:align="margins"/></style:style>
<style:style style:name="Table1.A" style:family="table-column"><style:table-column-properties style:column-width="144pt" style:rel-column-width="21845*"/></style:style>
<style:style style:name="Table1.A1" style:family="table-cell"><style:table-cell-properties fo:padding="0.04in" fo:border-left="0.5pt solid #000000" fo:border-right="none" fo:border-top="0.5pt solid #000000" fo:border-bottom="0.5pt solid #000000"/></style:style>
<style:style style:name="Sect1" style:family="section"><style:section-properties text:dont-balance-text-columns="false"><style:columns fo:column-count="2" fo:column-gap="0.2in"><style:column style:rel-width="1*" fo:start-indent="0in" fo:end-indent="0.1in"/><style:column style:rel-width="1*" fo:start-indent="0.1in" fo:end-indent="0in"/></style:columns></style:section-properties></style:style>
<style:style style:name="Sect2" style:family="section"><style:section-properties/></style:style>
<text:list-style style:name="L1">${level('bullet', 1, 'text:bullet-char="•"')}${level('bullet', 2, 'text:bullet-char="◦"')}${level('bullet', 3, 'text:bullet-char="▪"')}</text:list-style>
<text:list-style style:name="L2">${level('number', 1, 'style:num-suffix="." style:num-format="1"')}${level('number', 2, 'style:num-suffix=")" style:num-format="a" text:start-value="3"')}${level('number', 3, 'style:num-format="1" text:display-levels="3"')}</text:list-style>`

const BODY = `<office:forms form:automatic-focus="false" form:apply-design-mode="false"/>
<text:tracked-changes><text:changed-region xml:id="ct1" text:id="ct1"><text:insertion><office:change-info><dc:creator>Ann</dc:creator><dc:date>2026-01-02T03:04:05</dc:date></office:change-info></text:insertion></text:changed-region><text:changed-region xml:id="ct2" text:id="ct2"><text:deletion><office:change-info><dc:creator>Ann</dc:creator><dc:date>2026-01-02T03:04:05</dc:date></office:change-info><text:p text:style-name="Standard">gone</text:p></text:deletion></text:changed-region></text:tracked-changes>
<text:sequence-decls><text:sequence-decl text:display-outline-level="0" text:name="Figure"/></text:sequence-decls>
<draw:frame draw:style-name="fr2" draw:name="PageFrame" text:anchor-type="page" text:anchor-page-number="1" svg:x="1in" svg:y="1in" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/b.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>
<text:p text:style-name="P1">First page <text:span text:style-name="T1">bold <text:span text:style-name="T2">inner</text:span> tail</text:span> &amp; more&#160;text</text:p>
<text:h text:style-name="Heading_20_1" text:outline-level="1"><text:bookmark-start text:name="_Toc1"/>Chapter one<text:bookmark-end text:name="_Toc1"/></text:h>
<text:table-of-content text:style-name="Sect2" text:protected="true" text:name="Contents1"><text:table-of-content-source text:outline-level="3"><text:index-title-template text:style-name="Standard">Contents</text:index-title-template></text:table-of-content-source><text:index-body><text:index-title text:style-name="Sect2" text:name="Contents1_Head"><text:p text:style-name="Standard">Contents</text:p></text:index-title><text:p text:style-name="Standard"><text:a xlink:type="simple" xlink:href="#_Toc1" text:style-name="Internet_20_link">Chapter one<text:tab/>1</text:a></text:p></text:index-body></text:table-of-content>
<text:p text:style-name="Text_20_body">Commented <office:annotation office:name="__Annotation__1" loext:resolved="false"><dc:creator>Bob</dc:creator><dc:date>2026-02-03T04:05:06.789</dc:date><meta:creator-initials>B</meta:creator-initials><text:p text:style-name="P4">Is this <text:span text:style-name="T1">right</text:span>?</text:p></office:annotation>range of words<office:annotation-end office:name="__Annotation__1"/> here and a point<office:annotation><dc:creator>Bob</dc:creator><dc:date>2026-02-03T04:05:06</dc:date><text:p>Point</text:p></office:annotation> comment.</text:p>
<text:p text:style-name="Text_20_body">Notes<text:note text:id="ftn1" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p text:style-name="Standard">Foot <text:span text:style-name="T1">note</text:span></text:p></text:note-body></text:note> and end<text:note text:id="edn1" text:note-class="endnote"><text:note-citation>i</text:note-citation><text:note-body><text:p text:style-name="Standard">End</text:p></text:note-body></text:note> there.</text:p>
<text:p text:style-name="Text_20_body">Fields: page <text:page-number text:select-page="current">1</text:page-number> of <text:page-count>3</text:page-count>, on <text:date style:data-style-name="N37" text:date-value="2026-01-01">01/01/26</text:date> see <text:bookmark-ref text:reference-format="text" text:ref-name="_Toc1">Chapter one</text:bookmark-ref>, <text:sequence text:ref-name="refFigure0" text:name="Figure" text:formula="ooow:Figure+1" style:num-format="1">1</text:sequence>.</text:p>
<text:p text:style-name="Text_20_body">Tracked <text:change-start text:change-id="ct1"/>inserted words<text:change-end text:change-id="ct1"/> and <text:change text:change-id="ct2"/>deleted; a <text:reference-mark-start text:name="rm"/>marked<text:reference-mark-end text:name="rm"/> place<text:reference-mark text:name="pt"/>, <text:soft-page-break/>ruby <text:ruby text:style-name="Ru1"><text:ruby-base>base</text:ruby-base><text:ruby-text>top</text:ruby-text></text:ruby>.</text:p>
<text:list xml:id="list1" text:style-name="L1"><text:list-item><text:p text:style-name="P2">Bullet one</text:p><text:p text:style-name="Text_20_body">its second paragraph</text:p></text:list-item><text:list-item><text:p text:style-name="P2">Bullet two</text:p><text:list><text:list-item><text:p text:style-name="P2">Nested a</text:p></text:list-item><text:list-item><text:p text:style-name="P2">Nested b</text:p><text:list><text:list-item><text:p text:style-name="P2">Deep</text:p></text:list-item></text:list></text:list-item></text:list></text:list-item></text:list>
<text:p text:style-name="Text_20_body">Between lists</text:p>
<text:list xml:id="list2" text:style-name="L2"><text:list-item><text:p text:style-name="P3">Number one</text:p></text:list-item><text:list-item><text:p text:style-name="P3">Number two</text:p></text:list-item></text:list>
<text:p text:style-name="Text_20_body">Interrupting</text:p>
<text:list text:continue-list="list2" text:style-name="L2"><text:list-item><text:p text:style-name="P3">Number three</text:p></text:list-item><text:list-item text:start-value="9"><text:p text:style-name="P3">Number nine</text:p></text:list-item></text:list>
<text:p text:style-name="P4">Bordered   with	white
space and <text:span text:style-name="T3">marker</text:span><text:s text:c="3"/>spaces<text:line-break/>broken</text:p>
<table:table table:name="Table1" table:style-name="Table1"><table:table-column table:style-name="Table1.A" table:number-columns-repeated="3"/><table:table-header-rows><table:table-row><table:table-cell table:style-name="Table1.A1" office:value-type="string"><text:p text:style-name="Standard">Head A</text:p></table:table-cell><table:table-cell table:style-name="Table1.A1" table:number-columns-spanned="2" office:value-type="string"><text:p text:style-name="Standard">Head BC</text:p></table:table-cell><table:covered-table-cell/></table:table-row></table:table-header-rows><table:table-row><table:table-cell table:style-name="Table1.A1" table:number-rows-spanned="2" office:value-type="string"><text:p text:style-name="Standard">Tall</text:p></table:table-cell><table:table-cell table:style-name="Table1.A1" office:value-type="float" office:value="3.5"><text:p text:style-name="Standard">3.5</text:p></table:table-cell><table:table-cell table:style-name="Table1.A1" office:value-type="string"><text:list text:style-name="L1"><text:list-item><text:p text:style-name="P2">In cell</text:p></text:list-item></text:list><text:p text:style-name="Standard">After</text:p></table:table-cell></table:table-row><table:table-row><table:covered-table-cell/><table:table-cell table:style-name="Table1.A1" office:value-type="string"><table:table table:name="Inner" table:style-name="Table1"><table:table-column table:style-name="Table1.A"/><table:table-row><table:table-cell office:value-type="string"><text:p text:style-name="Standard">Nested table</text:p></table:table-cell></table:table-row></table:table><text:p text:style-name="Standard"/></table:table-cell><table:table-cell table:style-name="Table1.A1" office:value-type="string"><text:p text:style-name="Standard">Last</text:p></table:table-cell></table:table-row></table:table>
<text:p text:style-name="Standard"><draw:frame draw:style-name="fr1" draw:name="Image1" text:anchor-type="as-char" svg:width="1in" svg:height="0.5in" draw:z-index="0"><draw:image xlink:href="Pictures/a.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/><svg:title>T</svg:title><svg:desc>D</svg:desc></draw:frame> picture <draw:frame draw:style-name="fr2" draw:name="Image2" text:anchor-type="paragraph" svg:x="1in" svg:y="0in" svg:width="1in" svg:height="1in"><draw:text-box><text:p text:style-name="Standard">Box text</text:p></draw:text-box></draw:frame>and box</text:p>
<text:section text:style-name="Sect1" text:name="Columns"><text:p text:style-name="Standard">Column text one</text:p><text:p text:style-name="Standard">Column text two</text:p></text:section>
<text:p text:style-name="P6">After a break</text:p>
<text:p text:style-name="P7">Tab<text:tab/>stop</text:p>
<text:section text:style-name="Sect2" text:name="Plain" text:protected="true"><text:h text:style-name="Heading_20_2" text:outline-level="2">Sub</text:h><text:p text:style-name="Standard">In plain section</text:p></text:section>
<text:p text:style-name="P5">Landscape page</text:p>
<text:p text:style-name="Standard"/>
<text:p text:style-name="Standard">The end with <text:a xlink:type="simple" xlink:href="https://example.com/a?b=1&amp;c=2" text:style-name="Internet_20_link" text:visited-style-name="Visited_20_Internet_20_Link">a link</text:a>.</text:p>
`

export const RICH: OdtParts = { body: BODY, auto: AUTO, styles: STYLES, files: { 'Pictures/a.png': PNG, 'Pictures/b.png': new Uint8Array([...PNG, 1]) } }
