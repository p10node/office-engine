// Where the tables of a document of Word 2010 or earlier stand (compatibilityMode below 15, or none): the text of the
// first cell in line with the text around the table, its margin outside. Places measured in PDFs of Word (#1620)
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DocxMeta } from '../src/core/docx/types'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import type { PortablePages } from '../src/core/draw/portable'
import { ZipArchive } from '../src/core/zip'
import { NORMAL_TABLE, bareDocx, mode, para, wordPart, type DocxParts } from './docx-builder'
import { caret, load, tableAt } from './docx-table-harness'
import { testFont } from './font-builder'
import { samplePages } from './iwork-builder'

const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em" w:eastAsia="Test Em"/><w:sz w:val="24"/>'
type Text = Extract<DrawItem, { t: 'text' }>
const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))

async function layout(body: string, settings: string | undefined, parts: DocxParts = {}): Promise<Page> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: RPR, styles: NORMAL_TABLE, ...(settings === undefined ? {} : { settings }), ...parts }))))
  const pages = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 1000, space: 500 }) }]), part: async () => null })
  return pages[0]
}
/** where a text begins: pt from the left margin (the text of the page is 468 pt wide) */
const x = (p: Page, text: string) => Math.round((texts(p.items).find((t) => t.text === text)!.x - 96) * 7.5) / 10

const mar = (tag: string, left: number, right: number) => `<w:${tag}><w:left w:w="${left * 20}" w:type="dxa"/><w:right w:w="${right * 20}" w:type="dxa"/></w:${tag}>`
const cell = (text: string, pr = '') => `<w:tc><w:tcPr>${pr}</w:tcPr>${text.startsWith('<') ? text : para(text)}</w:tc>`
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
/** two columns of 100 pt, or `cols` */
const tbl = (tblPr = '', rows = [row(cell('a'), cell('b'))], cols = [100, 100]) => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${cols.map((w) => `<w:gridCol w:w="${w * 20}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`
const ind = (pt: number) => `<w:tblInd w:w="${pt * 20}" w:type="dxa"/>`
/** where `a` begins in the modes 14 and 15 */
const both = async (body: string, text = 'a', parts?: DocxParts) => [x(await layout(body, mode(14), parts), text), x(await layout(body, mode(15), parts), text)]

describe('in a PDF', () => {
  test('modes below 15, one not said, and a file without settings; not 15 and above', async () => {
    for (const settings of [mode(14), mode(12), mode(11), '<w:compat/>', '', undefined]) expect([settings, x(await layout(tbl(), settings), 'a')]).toEqual([settings, 0])
    for (const n of [15, 16]) expect(x(await layout(tbl(), mode(n)), 'a')).toBe(5.4)
  })

  test('by the margin of the first cell of the first row: the table’s or its own, no other cell’s', async () => {
    expect(await both(tbl(mar('tblCellMar', 20, 8)))).toEqual([0, 20])
    const own = (first: string, second: string) => tbl('', [row(cell('a', first), cell('b')), row(cell('c', second), cell('d'))])
    const wide = mar('tcMar', 15, 5.4)
    const [p, q] = [await layout(own(wide, ''), mode(14)), await layout(own('', wide), mode(14))]
    expect([x(p, 'a'), x(p, 'c')]).toEqual([0, -9.6])
    expect([x(q, 'a'), x(q, 'c')]).toEqual([0, 9.6])
    // (the room around cells that stand apart is outside as well)
    expect(await both(tbl('<w:tblCellSpacing w:w="60" w:type="dxa"/>'))).toEqual([0, 11.4])
  })

  test('with an indent it begins there; in the middle it stays; from the right it goes out at the right', async () => {
    expect(await both(tbl(ind(20)))).toEqual([20, 25.4])
    expect(await both(tbl(ind(-10)))).toEqual([-10, -4.6])
    expect(await both(tbl('<w:jc w:val="center"/>'))).toEqual([139.4, 139.4])
    expect(await both(tbl(`<w:jc w:val="right"/>${mar('tblCellMar', 20, 8)}`))).toEqual([308, 288])
    // (a right-to-left one: at the right, and at the left when it says right)
    expect(await both(tbl('<w:bidiVisual/>'))).toEqual([378.8, 373.4])
    expect(await both(tbl('<w:bidiVisual/><w:jc w:val="right"/>'))).toEqual([100, 105.4])
  })

  test('where no indent is said, by it or its style, it begins at the text itself; Word’s own table style says one of 0', async () => {
    const M = mar('tblCellMar', 20, 8)
    const style = (id: string, inner = '') => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>${inner}</w:style>`
    const based = (on: string) => `<w:basedOn w:val="${on}"/>`
    const own = style('Own') + style('Zero', `<w:tblPr>${ind(0)}</w:tblPr>`) + style('Based', based('TableNormal')) + style('Auto', `${based('TableNormal')}<w:tblPr><w:tblInd w:w="0" w:type="auto"/></w:tblPr>`)
    const at = async (pr: string, styles: string, text = 'a') => x(await layout(tbl(pr + M), mode(14), { styles }), text)
    const named = (id: string) => `<w:tblStyle w:val="${id}"/>`
    const auto = '<w:tblInd w:w="0" w:type="auto"/>'
    // (with Word's own style, and without it)
    const two = async (pr: string) => [await at(pr, NORMAL_TABLE + own), await at(pr, own)]
    expect(await two('')).toEqual([0, 20])
    expect(await two(ind(0))).toEqual([0, 0])
    expect(await two(ind(30))).toEqual([30, 30])
    expect(await two(auto)).toEqual([20, 20])
    expect(await two(named('Own'))).toEqual([20, 20])
    expect(await two(named('Zero'))).toEqual([0, 0])
    expect(await two(named('Based'))).toEqual([0, 20])
    expect(await two(named('Auto'))).toEqual([20, 20])
    expect(await two(named('Missing'))).toEqual([0, 20])
    // (what that style says itself is of no account; one of another name has to say it)
    expect(await at('', NORMAL_TABLE.replace('</w:style>', `<w:tblPr>${auto}</w:tblPr></w:style>`))).toBe(0)
    expect(await at('', NORMAL_TABLE.replace('Normal Table', 'Other'))).toBe(20)
    // (one in the middle or at the right is where it is, and a share of the width still has the margins in it)
    expect(await two('<w:jc w:val="center"/>')).toEqual([154, 154])
    expect(await two('<w:jc w:val="right"/>')).toEqual([308, 308])
    expect(await two('<w:bidiVisual/>')).toEqual([408, 388])
    const all = tbl(`<w:tblW w:w="5000" w:type="pct"/>${M}`, undefined, [5, 5])
    expect(x(await layout(all, mode(14), { styles: '' }), 'b')).toBe(268)
  })

  test('in a text box one put to the other side stands at the edge of the text, as in a new document', async () => {
    // (a box of 300 pt with 10 before and after its text; places from the edge of that)
    const boxed = (pr: string) =>
      `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="3810000" cy="1270000"/><wp:docPr id="1" name="o"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${tbl(pr)}<w:p/></w:txbxContent></wps:txbx><wps:bodyPr lIns="127000" rIns="127000"/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    const at = async (pr: string) => (await both(boxed(pr))).map((v) => Math.round((v + 72) * 10) / 10)
    expect(await at('')).toEqual([0, 5.4])
    expect(await at('<w:jc w:val="right"/>')).toEqual([85.4, 85.4])
    expect(await at('<w:bidiVisual/>')).toEqual([190.8, 185.4])
    expect(await at('<w:bidiVisual/><w:jc w:val="right"/>')).toEqual([105.4, 105.4])
    // (its width still has the margins in it)
    expect(await at('<w:tblW w:w="5000" w:type="pct"/><w:jc w:val="right"/>')).toEqual([-5.4, 5.4])
  })

  test('the indent of its style, where it says none itself', async () => {
    const styles = `${NORMAL_TABLE}<w:style w:type="table" w:styleId="In"><w:name w:val="In"/><w:tblPr>${ind(30)}</w:tblPr></w:style><w:style w:type="table" w:styleId="On"><w:name w:val="On"/><w:basedOn w:val="In"/></w:style>`
    const at = (pr: string) => both(tbl(pr), 'a', { styles })
    for (const id of ['In', 'On']) {
      expect(await at(`<w:tblStyle w:val="${id}"/>`)).toEqual([30, 35.4])
      expect(await at(`<w:tblStyle w:val="${id}"/>${ind(-10)}`)).toEqual([-10, -4.6])
      expect(await at(`<w:tblStyle w:val="${id}"/><w:tblInd w:w="0" w:type="auto"/>`)).toEqual([5.4, 5.4])
      expect(await at(`<w:tblStyle w:val="${id}"/><w:jc w:val="right"/>`)).toEqual([278.8, 273.4])
    }
  })

  test('the margins of a right-to-left table are left and right as they are said, in every document', async () => {
    const rtl = '<w:bidiVisual/>'
    // (the first cell begins 100 pt before the right edge of the text)
    expect(await both(tbl(rtl + mar('tblCellMar', 20, 8)))).toEqual([408, 388])
    const named = (tag: string) => `<w:${tag}><w:start w:w="400" w:type="dxa"/><w:end w:w="160" w:type="dxa"/></w:${tag}>`
    expect(await both(tbl(rtl + named('tblCellMar')))).toEqual([408, 388])
    for (const own of [mar('tcMar', 20, 8), named('tcMar')]) expect(await both(tbl(rtl, [row(cell('a', own), cell('b'))]))).toEqual([408, 388])
    expect(await both(tbl(`${rtl}<w:jc w:val="right"/>${mar('tblCellMar', 20, 8)}`))).toEqual([100, 120])
  })

  test('a width that is a share of the text’s is one of the text with the margins of the first and the last cell', async () => {
    const share = (pct: number, pr = '') => tbl(`<w:tblW w:w="${pct * 50}" w:type="pct"/>${pr}`, undefined, [5, 5])
    const M = mar('tblCellMar', 20, 8)
    // (the second column begins half the width after the first)
    expect(await both(share(100, M), 'b')).toEqual([248, 254])
    expect(await both(share(50, M), 'b')).toEqual([124, 137])
    const own = tbl('<w:tblW w:w="5000" w:type="pct"/>', [row(cell('a'), cell('b', mar('tcMar', 5.4, 30))), row(cell('c', mar('tcMar', 5.4, 60)), cell('d'))], [5, 5])
    expect(await both(own, 'b')).toEqual([251.7, 239.4])
    // (so it is where the file has a grid, of another width)
    const wider = (pct: number, cols: number[]) => tbl(`<w:tblW w:w="${pct * 50}" w:type="pct"/>`, undefined, cols)
    expect(await both(wider(50, [150, 150]), 'b')).toEqual([119.7, 122.4])
    expect(await both(wider(100, [100, 100]), 'b')).toEqual([239.4, 239.4])
    // (also where the grid leaves the margins out, which in a new document is about the same width)
    expect(await both(wider(100, [300, 168]), 'b')).toEqual([306.9, 305.4])
    // (one in a cell has a share of the cell's text: 189.2 pt)
    expect(await both(tbl('', [row(cell(wider(50, [75, 75]) + para('z')), cell('y'))], [200, 100]), 'b')).toEqual([52.7, 58.1])
    expect(await both(share(100, `<w:jc w:val="center"/>${M}`))).toEqual([6, 20])
  })

  test('not a table in a cell; one in a header is as one of the text', async () => {
    const inner = tbl('', [row(cell('a'), cell('b'))], [40, 40])
    expect(await both(tbl('', [row(cell(inner + para('z')), cell('y'))]))).toEqual([5.4, 10.8])
    const header: DocxParts = {
      files: { 'word/header1.xml': wordPart('hdr', tbl('', [row(cell('h'), cell('i'))]) + para('')) },
      rels: '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
    }
    expect(await both(para('z'), 'h', header)).toEqual([0, 5.4])
  })

  test('a floating table: out at the left by the first cell’s margin, at the right by the table’s, and its indent counts', async () => {
    const M = mar('tblCellMar', 20, 8)
    const at = (place: string, more = '') => tbl(`<w:tblpPr w:vertAnchor="page" w:horzAnchor="margin" ${place} w:tblpY="3000"/>${more}${M}`) + para('z')
    expect(await both(at('w:tblpX="400"'))).toEqual([20, 40])
    expect(await both(at('w:tblpXSpec="left"'))).toEqual([0, 20])
    expect(await both(at('w:tblpXSpec="right"'))).toEqual([296, 288])
    expect(await both(at('w:tblpXSpec="center"'))).toEqual([148, 154])
    expect(await both(at('w:tblpX="400"', ind(30)))).toEqual([50, 40])
    expect(await both(at('w:tblpXSpec="center"', ind(30)))).toEqual([163, 154])
    expect(await both(at('w:tblpXSpec="center"', '<w:jc w:val="center"/>' + ind(30)))).toEqual([163, 154])
    // (at the right not by a margin of the cell's own)
    const own = (pr: string, parts?: DocxParts) => both(tbl(`${pr}<w:tblpPr w:vertAnchor="page" w:horzAnchor="margin" w:tblpXSpec="right" w:tblpY="3000"/>`, [row(cell('a'), cell('b', mar('tcMar', 5.4, 30)))]) + para('z'), 'a', parts)
    expect(await own('')).toEqual([278.8, 273.4])
    expect(await own('<w:tblStyle w:val="T"/>', { styles: `${NORMAL_TABLE}<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblPr>${mar('tblCellMar', 5.4, 10)}</w:tblPr></w:style>` })).toEqual([283.4, 273.4])
    // (it is held on the paper, as before)
    expect(await both(at('w:tblpX="-1440"'))).toEqual([-52, -52])
    // (a right-to-left one keeps its left edge)
    const rtl = (place: string) => both(at(place, '<w:bidiVisual/>'), 'b')
    const [l14, l15] = await rtl('w:tblpX="400"')
    expect(l14).toBe(l15)
    const [r14, r15] = await rtl('w:tblpXSpec="right"')
    expect(r14 - r15).toBe(8)
  })
})

const metaOf = async (blob: Blob, name = 'a.docx') => {
  const client = await DocumentClient.open(blob, { worker: false, name })
  let meta: DocxMeta | undefined
  client.on('docx:meta', (m) => (meta = m as DocxMeta))
  await client.call('docx.start')
  const pages = (await client.call('pages', {} as never)) as unknown as PortablePages
  const saved = (await client.call('save')) as Blob
  client.destroy()
  return { old: !!meta?.oldTables, pages: pages.pages as Page[], saved }
}

test('a page of HTML, Markdown, mail or Pages opened as a document is no old one: on the screen, in its PDF, and saved', async () => {
  const sent = 'From: ann@example.com\r\nSubject: s\r\nMIME-Version: 1.0\r\nContent-Type: text/html; charset=utf-8\r\n\r\n'
  const page = '<p>x</p><table><tr><td>a</td><td>b</td></tr></table>'
  for (const [name, text] of [['a.html', page], ['a.md', 'x\n\n| a | b |\n|---|---|\n| c | d |\n'], ['a.eml', sent + page]]) {
    const own = await metaOf(new Blob([text]), name)
    const at = (pages: Page[], s: string) => texts(pages[0].items).find((t) => t.text.trim() === s)!.x
    // (the document it is saved as, opened again, is the same)
    for (const { old, pages } of [own, await metaOf(own.saved)]) {
      expect([name, old]).toEqual([name, false])
      expect(at(pages, 'a')).toBeGreaterThan(at(pages, 'x') + 5)
    }
  }
  expect((await metaOf(new Blob([(await samplePages()) as BlobPart]), 'a.pages')).old).toBe(false)
  expect((await metaOf(await bareDocx(tbl()))).old).toBe(true)
  expect((await metaOf(await bareDocx(tbl(), { settings: mode(15) }))).old).toBe(false)
})

test('a table put into such a document is wider than the text by the margins of its cells, as Word makes it', async () => {
  const width = async (old: boolean, put: (ed: Awaited<ReturnType<typeof load>>['ed']) => unknown) => {
    const d = await load(await bareDocx(para('x') + para('z')))
    d.ed.oldTables = old
    d.ed.input.lastSel = caret('0')
    await put(d.ed)
    await d.settle()
    const { cols } = tableAt(d.st.blocks)
    d.close()
    return Math.round(cols.reduce((a, b) => a + b, 0) * 10) / 10
  }
  const pasted = { runs: [], table: [[0, 1].map(() => ({ colSpan: 1, rowSpan: 1, paras: [{ runs: [] }] }))] }
  for (const put of [(ed: any) => ed.insertTable(1, 2), (ed: any) => ed.pasteItems(caret('0'), [pasted])]) expect([await width(true, put), await width(false, put)]).toEqual([478.8, 468])
})
