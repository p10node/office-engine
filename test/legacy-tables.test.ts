/** Tables of older formats: the lines of their cells, turned text, the space between cells. */
import { afterEach, describe, expect, test } from 'bun:test'
import { type Cell, DocBuilder, sprm } from './doc-builder'
import { bytesOf, openDoc } from './legacy-open'
import { closeAll, open } from './odt-check'
import { odtFile } from './odt-builder'

afterEach(closeAll)

const CELL = 'fo:border="0.5pt solid #000000" fo:padding="5pt"'
/** a table of one row, a cell for each set of properties */
const odt = (...cells: string[]) =>
  odtFile({
    auto: cells.map((c, i) => `<style:style style:name="C${i}" style:family="table-cell"><style:table-cell-properties ${c}/></style:style>`).join(''),
    body: `<table:table><table:table-column table:number-columns-repeated="${cells.length}"/><table:table-row>${cells.map((_, i) => `<table:table-cell table:style-name="C${i}"><text:p>cell ${i}</text:p></table:table-cell>`).join('')}</table:table-row></table:table><text:p/>`,
  })

describe('ODT', () => {
  test('the padding of a cell is its own, not the distance of its lines too', async () => {
    const d = await openDoc(await odt(CELL, `${CELL} style:border-line-width="0.5pt 0.5pt 0.5pt" fo:border-left="1.5pt double #ff0000"`), 'a.odt')
    const lines = [...d.xml.matchAll(/<w:tcBorders>.*?<\/w:tcBorders>/g)].flatMap((m) => [...m[0].matchAll(/w:space="(\d+)"/g)].map((x) => x[1]))
    expect(lines).toEqual(Array(8).fill('0'))
    expect(d.xml).toContain('<w:tcMar><w:top w:w="100" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>')
    expect(d.tables[0].rows[0].cells[0].pad).toEqual([5, 5, 5, 5])
    // (a paragraph has no such place: there the distance is the line's)
    const p = await openDoc(await odtFile({ body: '<text:p text:style-name="B">x</text:p>', auto: '<style:style style:name="B" style:family="paragraph"><style:paragraph-properties fo:border="0.5pt solid #000000" fo:padding="5pt"/></style:style>' }), 'a.odt')
    expect(p.xml).toMatch(/<w:pBdr><w:top w:val="single" w:sz="4" w:space="5"/)
  })

  test('diagonal lines', async () => {
    const d = await openDoc(await odt(`${CELL} style:diagonal-tl-br="1pt solid #ff0000"`, 'style:diagonal-bl-tr="1pt solid #ff0000"'), 'a.odt')
    expect([...d.xml.matchAll(/<w:t[lr]2b[lr] [^>]*>/g)].map((m) => m[0])).toEqual(['<w:tl2br w:val="single" w:sz="8" w:space="0" w:color="FF0000"/>', '<w:tr2bl w:val="single" w:sz="8" w:space="0" w:color="FF0000"/>'])
  })

  test('turned text, by the names LibreOffice and Word write', async () => {
    const d = await openDoc(
      await odt('style:writing-mode="page" loext:writing-mode="bt-lr"', 'style:writing-mode="sideways-lr"', 'style:writing-mode="sideways-rl"', 'style:writing-mode="tb-rl"', 'style:writing-mode="page" loext:writing-mode="tb-rl90"', 'style:writing-mode="tb-lr"', 'style:writing-mode="lr-tb"', 'style:writing-mode="page"'),
      'a.odt',
    )
    expect(d.xml.split('<w:tc>').slice(1).map((c) => /<w:textDirection w:val="(\w+)"/.exec(c)?.[1])).toEqual(['btLr', 'btLr', 'tbRl', 'tbRl', 'tbRl', 'tbLrV', undefined, undefined])
    expect(d.tables[0].rows[0].cells.map((c) => c.turn)).toEqual(['lr', 'lr', 'rl', 'rl', 'rl', 'rl', undefined, undefined])
  })

  test('text boxes and shapes turn theirs by the same names', async () => {
    const style = (name: string, mode: string) => `<style:style style:name="${name}" style:family="graphic"><style:graphic-properties ${mode} draw:fill="solid" draw:fill-color="#ffff00"/></style:style>`
    const frame = (name: string) => `<text:p><draw:frame draw:style-name="${name}" text:anchor-type="as-char" svg:width="40pt" svg:height="120pt"><draw:text-box><text:p>box</text:p></draw:text-box></draw:frame></text:p>`
    const shape = (name: string) => `<text:p><draw:custom-shape draw:style-name="${name}" text:anchor-type="as-char" svg:width="40pt" svg:height="120pt"><text:p>shape</text:p><draw:enhanced-geometry draw:type="rectangle"/></draw:custom-shape></text:p>`
    const d = await openDoc(await odtFile({ auto: style('A', 'style:writing-mode="page" loext:writing-mode="bt-lr"') + style('B', 'style:writing-mode="sideways-rl"') + style('C', ''), body: frame('A') + shape('B') + frame('C') }), 'a.odt')
    expect([...d.xml.matchAll(/<wps:bodyPr [^>]*?vert="(\w+)"/g)].map((m) => m[1])).toEqual(['vert270', 'vert', 'horz'])
  })

  test('a file with turned cells, edited and saved as .odt, keeps them as they are', async () => {
    const d = await open(await odt('style:writing-mode="page" loext:writing-mode="bt-lr"', `style:writing-mode="sideways-lr" ${CELL}`))
    d.select('cell 1', 0)
    d.ed.insertText('a ')
    await d.settle()
    const { content } = await d.save()
    expect(content).toContain('a cell 1')
    expect(content).toContain('style:writing-mode="page" loext:writing-mode="bt-lr"')
    expect(content).toContain(`style:writing-mode="sideways-lr" ${CELL}`)
    expect(d.warnings).toEqual([])
  })
})

describe('DOC and RTF: diagonal lines and the space between cells', () => {
  /** what a table says of the room between its cells, and its first cell of diagonals */
  const shown = (d: Awaited<ReturnType<typeof openDoc>>) => ({
    xml: [...d.xml.matchAll(/<w:tblCellSpacing [^>]*>/g)].map((m) => m[0]),
    gap: d.tables[0].look?.gap,
    cross: d.tables[0].rows[0].cells.map((c) => Object.entries(c.cross ?? {}).map(([way, css]) => `${way} ${String(css)}`)),
  })
  const SPACED = ['<w:tblCellSpacing w:w="60" w:type="dxa"/>']

  const doc = async (rows: Cell[][], tap: number[]) => {
    const b = new DocBuilder()
    b.table({ widths: rows[0].map(() => 1500), rows, tap })
    b.p('after')
    return openDoc(b.build(), 'a.doc')
  }
  const cells = (...t: string[]): Cell[] => t.map((x) => ({ paras: [x] }))

  test('.doc', async () => {
    const red = [0xff, 0, 0, 0, 8, 1, 0, 0]
    const d = await doc([cells('a', 'b', 'c')], [
      ...sprm(0xd62f, [0, 1, 0x10, ...red]),
      ...sprm(0xd62f, [1, 2, 0x20, ...red]),
      ...sprm(0xd633, [0, 1, 0x0f, 3, 60, 0]),
    ])
    expect(d.xml).toMatch(/<w:right [^>]*><w:tl2br w:val="single" w:sz="8" w:space="0" w:color="FF0000"\/><\/w:tcBorders>/)
    expect(shown(d)).toEqual({ xml: SPACED, gap: 6, cross: [['down 1pt solid #ff0000'], ['up 1pt solid #ff0000'], []] })
    // (a width that is not in twips is none)
    expect(shown(await doc([cells('a')], sprm(0xd633, [0, 1, 0x0f, 0, 60, 0]))).xml).toEqual([])
  })

  test('.rtf', async () => {
    const rtf = (row: string) => openDoc(bytesOf(String.raw`{\rtf1\ansi{\colortbl;\red255\green0\blue0;}\trowd${row}\cldglu\brdrs\brdrw20\brdrcf1\cellx1500\cellx3000\pard\intbl a\cell b\cell\row\pard c\par}`), 'a.rtf')
    const d = await rtf(String.raw`\trspdl60\trspdt60\trspdr60\trspdb60\trspdfl3\trspdft3\trspdfr3\trspdfb3`)
    expect(shown(d).xml).toEqual(SPACED)
    expect(shown(d).gap).toBe(6)
    expect(d.xml).toMatch(/<w:tblW [^>]*><w:tblCellSpacing [^>]*><w:tblInd /)
    // (the unit 0 says to pass it over)
    expect(shown(await rtf(String.raw`\trspdl60\trspdfl0`)).xml).toEqual([])
  })

  test('a row that has another distance than the first says it, none too', async () => {
    const row = (sp: string) => String.raw`\trowd${sp}\cellx1500\pard\intbl a\cell\row`
    const d = await openDoc(bytesOf(String.raw`{\rtf1\ansi${row(String.raw`\trspdl60\trspdfl3`)}${row(String.raw`\trspdl60\trspdfl3`)}${row('')}\pard c\par}`), 'a.rtf')
    expect(d.xml.split('<w:tr>').map((r) => /<w:trPr>.*?w:tblCellSpacing w:w="(\d+)".*?<\/w:trPr>/.exec(r)?.[1])).toEqual([undefined, undefined, undefined, '0'])
  })
})
