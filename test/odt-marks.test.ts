/** What the OpenDocument text converter notes about where things came from (`OdtRecord`), and that it changes nothing else. */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { OdfPackage, textContent } from '../src/core/legacy/odf/common'
import { odtToDocx } from '../src/core/legacy/odf/odt'
import { OdtRecord, unmarked } from '../src/core/legacy/odf/odt-record'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { AUTO, odtFile, RICH, STYLES } from './odt-builder'

const zipOf = (b: Blob) => ZipArchive.open(new BlobSource(b))
const fixture = (name: string) => new Blob([readFileSync(new URL(`./fixtures/legacy/${name}`, import.meta.url))])
const CASED = {
  auto: `${AUTO}<style:style style:name="C" style:family="paragraph"><style:text-properties fo:text-transform="capitalize"/></style:style><style:style style:name="L" style:family="text"><style:text-properties fo:text-transform="lowercase"/></style:style>`,
  body: '<text:p text:style-name="C">one Two <text:span text:style-name="L">THREE four</text:span></text:p>',
}

/** what the converter makes of its own beside the elements of the text, also in notes, headers and text boxes: no marks belong there */
const box = (x: string) => `<draw:frame text:anchor-type="paragraph" svg:width="1in" svg:height="1in"><draw:text-box>${x}</draw:text-box></draw:frame>`
const table = '<table:table><table:table-column/><table:table-row><table:table-cell><text:p>c</text:p></table:table-cell></table:table-row></table:table>'
const INSIDE = `<text:p text:style-name="Col">x</text:p>${table}${table}${box('<text:p text:style-name="Col">y</text:p>')}<text:p>z</text:p>`
const PARTS = {
  auto: `${AUTO}<style:style style:name="Col" style:family="paragraph"><style:paragraph-properties fo:break-before="column"/></style:style>`,
  styles: STYLES.replace('<office:automatic-styles>', '<office:automatic-styles><style:style style:name="Col" style:family="paragraph"><style:paragraph-properties fo:break-before="column"/></style:style>').replace('<style:header>', `<style:header>${INSIDE}`),
  body: `<text:p>a<text:note text:id="n1" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body>${INSIDE}</text:note-body></text:note>b${box(INSIDE)}<office:annotation>${INSIDE}</office:annotation></text:p>`,
}

async function convert(file: Blob, marked: boolean) {
  const pkg = await OdfPackage.open(await zipOf(file), marked)
  const rec = marked ? new OdtRecord() : undefined
  const zip = await zipOf(await odtToDocx(pkg, rec))
  const parts = new Map<string, string>()
  for (const e of zip.list()) if (/\.(xml|rels)$/.test(e.name)) parts.set(e.name, await zip.text(e.name))
  return { pkg, rec: rec!, parts, document: parts.get('word/document.xml')! }
}
/** runs that differ in their marks only are one run without them */
const joined = (xml: string): string => {
  const out = xml.replace(/<w:r>(<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?((?:(?!<\/?w:r[ >]).)*)<\/w:r><w:r>(<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?((?:(?!<\/?w:r[ >]).)*)<\/w:r>/g, (m, p = '', a, q = '', b) => (p === q && !/<w:(drawing|\w+Reference)/.test(a + b) ? `<w:r>${p}${a}${b}</w:r>` : m))
  return out === xml ? xml.replaceAll('</w:t><w:t xml:space="preserve">', '') : joined(out)
}

describe('a converted .odt', () => {
  const files: [string, () => Promise<Blob> | Blob][] = [
    ['with all a text can hold', () => odtFile(RICH)],
    ['with words in another case', () => odtFile(CASED)],
    ['with breaks, tables and drawings in its notes, headers and boxes', () => odtFile(PARTS)],
    ...['sample.odt', 'pandoc.odt', 'textutil.odt'].map((n): [string, () => Blob] => [n, () => fixture(n)]),
  ]
  for (const [name, file] of files) {
    test(`${name}: has marks only when they are asked for, and is the same without them`, async () => {
      const plain = await convert(await file(), false)
      const marked = await convert(await file(), true)
      expect([...plain.parts].filter(([, xml]) => xml.includes('oeo')).map(([n]) => n)).toEqual([])
      expect(marked.document).toMatch(/<oeo:src oeo:n="[1-9]/)
      expect(joined(unmarked(marked.document))).toBe(joined(plain.document))
      for (const [n, xml] of plain.parts) if (n !== 'word/document.xml') expect([n, marked.parts.get(n)]).toEqual([n, xml])
    })
  }

  test('a picture that is not in the file is nothing in the document, but ends a run', async () => {
    const { document } = await convert(await odtFile({ body: `<text:p>A<draw:frame svg:width="1in" svg:height="1in"><draw:image xlink:href="https://example.com/x.png" xlink:type="simple"/></draw:frame>B</text:p>` }), false)
    expect([...document.matchAll(/<w:t [^>]*>([^<]*)</g)].map((m) => m[1])).toEqual(['A', 'B'])
  })

  test('its paragraphs, tables, objects and links are marked with their elements', async () => {
    const { pkg, rec, document } = await convert(await odtFile(RICH), true)
    /** the elements something in the DOCX is marked with */
    const of = (pattern: RegExp) => [...document.matchAll(pattern)].map((m) => rec.nodes[Number(m[1])]!)
    expect(new Set(of(/<w:pPr><oeo:src oeo:n="([1-9]\d*)"/g).map((n) => n.name))).toEqual(new Set(['text:p', 'text:h']))
    expect(of(/<oeo:src oeo:n="(\d+)"\/><\/w:tblPr>/g).map((n) => n.attrs['table:name'])).toEqual(['Table1', 'Inner'])
    expect(of(/<w:hyperlink [^>]*oeo:n="(\d+)"/g).map(textContent)).toEqual(['Chapter one\t1', 'a link'])
    expect(of(/<w:r oeo:n="([1-9]\d*)"/g).map((n) => n.name)).toEqual(expect.arrayContaining(['draw:frame', 'text:note']))
    expect(of(/<w:permEnd [^>]*oeo:n="(\d+)"/g).map((n) => n.name.replace(/.*-/, ''))).toEqual(expect.arrayContaining(['end']))
    expect(of(/<w:permStart [^>]*oeo:n="(\d+)"/g).filter((n) => n.name.endsWith('-end'))).toEqual([])
    // and each is where the text of the file has it
    const link = of(/<w:hyperlink [^>]*oeo:n="(\d+)"/g)[1]
    expect(pkg.source!.content.slice(link)).toMatch(/^<text:a [^>]*example\.com[^>]*>a link<\/text:a>$/)
  })

  test('letters their style shows in another case are marked with those the file has', async () => {
    const { rec, document } = await convert(await odtFile(CASED), true)
    expect(rec.cased).toEqual([
      { text: 'o', shown: 'O', transform: 'capitalize' },
      { text: 'THREE', shown: 'three', transform: 'lowercase' },
    ])
    expect(document).toMatch(/<oeo:src oeo:n="0" oeo:t="0"\/><\/w:rPr><w:t[^>]*>O<\/w:t>/)
    expect(document).toMatch(/oeo:t="1"\/><\/w:rPr><w:t[^>]*>three<\/w:t>/)
  })
})
