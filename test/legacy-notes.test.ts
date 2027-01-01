/** The numbers of the notes of an .odt: Word goes by what each section says of them, not by the settings. */
import { expect, test } from 'bun:test'
import { openDoc } from './legacy-open'
import { odtFile, STYLES } from './odt-builder'

const note = (cls: string, k: string) => `<text:note text:note-class="${cls}"><text:note-citation>${k}</text:note-citation><text:note-body><text:p>note ${k}</text:p></text:note-body></text:note>`
const SECTION = '<style:style style:name="S" style:family="section"><style:section-properties><style:columns fo:column-count="2" fo:column-gap="10pt"/></style:section-properties></style:style>'
const BODY = `<text:p>one${note('footnote', 'c')}${note('endnote', 'I')}</text:p><text:section text:style-name="S" text:name="s"><text:p>two${note('footnote', 'd')}</text:p></text:section><text:p>three</text:p>`
const odt = (foot: string, end: string) =>
  odtFile({ body: BODY, auto: SECTION, styles: STYLES.replace('</office:styles>', `<text:notes-configuration text:note-class="footnote" ${foot}/><text:notes-configuration text:note-class="endnote" ${end}/></office:styles>`) })
/** what each section says of the notes, and what stands after it */
const said = (xml: string) => [...xml.matchAll(/<w:sectPr>(.*?)<w:pgSz/g)].map((m) => m[1].replace(/<w:(header|footer)Reference [^>]*>|<w:type [^>]*>/g, ''))

test('letters, the first number and a restart on each page are in every section', async () => {
  const d = await openDoc(await odt('style:num-format="a" text:start-value="2" text:start-numbering-at="page"', 'style:num-format="I" text:start-value="0" text:start-numbering-at="document"'), 'a.odt')
  const all = said(d.xml)
  expect(all.length).toBe(3)
  for (const x of all) expect(x).toBe('<w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numStart w:val="3"/><w:numRestart w:val="eachPage"/></w:footnotePr><w:endnotePr><w:numFmt w:val="upperRoman"/></w:endnotePr>')
  // (before the kind of break and the size of the page)
  expect(d.xml).toMatch(/<\/w:endnotePr><w:type w:val="continuous"\/><w:pgSz/)
  expect(await d.part('word/settings.xml')).toContain('<w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numStart w:val="3"/><w:numRestart w:val="eachPage"/><w:footnote w:id="-1"/>')
  const foot = { fmt: 'lowerLetter', start: 3, restart: 'eachPage' }
  expect(d.blocks.flatMap((b) => (b.t === 'sect' ? [b.sx?.footnotePr] : [])).concat(d.meta.sx?.footnotePr)).toEqual([foot, foot, foot] as never)
  expect(d.paras[0].runs.flatMap((r) => (r.t === 'ref' ? [r.text] : []))).toEqual(['c', 'I'])
})

test('a restart at each chapter is one at each section; what Word does anyway is not said', async () => {
  const d = await openDoc(await odt('style:num-format="1" text:start-value="0" text:start-numbering-at="chapter"', 'style:num-format="i" text:start-value="0"'), 'a.odt')
  expect(said(d.xml)).toEqual(Array(3).fill('<w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr>'))
  const plain = await openDoc(await odt('style:num-format="1" text:start-value="0" text:start-numbering-at="document"', 'style:num-format="i"'), 'a.odt')
  expect(said(plain.xml)).toEqual(['', '', ''])
})
