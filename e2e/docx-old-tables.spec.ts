/** The tables of a document of Word 2010 or earlier stand on the screen where its PDF has them (#1620; places: test/docx-old-tables.test.ts) */
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Table } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { NORMAL_TABLE, bareDocx, mode, para } from '../test/docx-builder'
import { testFont } from '../test/font-builder'
import { docxBlocks, useBrowser, viewer } from './harness'

useBrowser()

const lines = (sz: number) => `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="${sz}" w:color="444444"/>`).join('')}</w:tblBorders>`
const LINES = lines(4)
const mar = (left: number, right: number) => `<w:tblCellMar><w:left w:w="${left * 20}" w:type="dxa"/><w:right w:w="${right * 20}" w:type="dxa"/></w:tblCellMar>`
const cell = (text: string) => `<w:tc><w:tcPr/>${text.startsWith('<') ? text : para(text)}</w:tc>`
/** a table of the cells `k`1 and `k`2 */
const tbl = (k: string, tblPr = '', cols = [100, 100], first = `${k}1`) => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${cols.map((w) => `<w:gridCol w:w="${w * 20}"/>`).join('')}</w:tblGrid><w:tr>${cell(first)}${cell(`${k}2`)}</w:tr></w:tbl>`
const jc = (v: string) => `<w:jc w:val="${v}"/>`
const share = (pct: number, pr = '') => `<w:tblW w:w="${pct * 50}" w:type="pct"/>${pr}${LINES}${mar(20, 8)}`
const place = (at: string, pr = '') => `<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="page" w:horzAnchor="margin" ${at}/>${pr}${LINES}${mar(20, 8)}`
const BODY = [
  tbl('plain', LINES), tbl('ind', `<w:tblInd w:w="400" w:type="dxa"/>${LINES}`), tbl('wide', LINES + mar(20, 8)), tbl('gap', `<w:tblCellSpacing w:w="60" w:type="dxa"/>${LINES}`),
  tbl('center', jc('center') + LINES), tbl('broad', jc('center') + LINES, [240, 240]), tbl('right', jc('right') + LINES), tbl('rtl', `<w:bidiVisual/>${LINES}`), tbl('rtlleft', `<w:bidiVisual/>${jc('right')}${LINES}`),
  tbl('all', share(100), [5, 5]), tbl('half', share(50, jc('right')), [5, 5]), tbl('mid', share(100, jc('center')), [5, 5]),
  tbl('outer', LINES, [200, 100], tbl('inner', LINES, [50, 50]) + para('end')),
  // (floating: the text below each goes round it)
  tbl('fleft', place('w:tblpX="400" w:tblpY="11000"')), tbl('fright', place('w:tblpXSpec="right" w:tblpY="11000"')), para('beside '.repeat(40)),
  tbl('fhalf', place('w:tblpXSpec="right" w:tblpY="12000"', share(50)).replace(/(<w:tblW[^>]*>)(.*?)<w:tblBorders>.*?<\/w:tblCellMar>/, '$1$2'), [5, 5]), para('to'),
  tbl('fmid', place('w:tblpXSpec="center" w:tblpY="13000"', '<w:tblInd w:w="600" w:type="dxa"/>')), para('last'),
].join(para('-'))
/** tables with a grid that is not as wide as they say, and some more */
const GRIDS = [
  tbl('rtlmar', `<w:bidiVisual/>${LINES}${mar(20, 8)}`), tbl('styled', `<w:tblStyle w:val="In"/>${LINES}`),
  tbl('gridall', share(100), [100, 100]), tbl('gridnear', share(100), [300, 190]), tbl('gridhalf', share(50), [150, 150]), tbl('gridgap', share(50).replace(LINES, `<w:tblCellSpacing w:w="60" w:type="dxa"/>${LINES}`), [150, 150]), tbl('said', `<w:tblW w:w="4000" w:type="dxa"/>${LINES}`, [150, 150]),
  tbl('around', share(100), [100, 100], tbl('in', share(50), [150, 150]) + para('end')),
].join(para('-')) + para('last')

const file = async (n: number, body = BODY, styles = NORMAL_TABLE) => bareDocx(body, { settings: mode(n), styles: `${styles}<w:style w:type="table" w:styleId="In"><w:name w:val="In"/><w:tblPr><w:tblInd w:w="600" w:type="dxa"/></w:tblPr></w:style>` })
const open = async (blob: Blob, params = {}) => viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'case.docx', zoom: 1, ...params })

type Text = Extract<DrawItem, { t: 'text' }>
const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
/** where the text of each cell begins in the PDF, pt from the edge of the page */
async function printed(blob: Blob) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const pages = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Test', src: testFont({ family: 'Test', advance: 500, space: 250 }) }]), part: async () => null })
  return Object.fromEntries(texts(pages[0].items).filter((t) => /^[a-z]+[12]$/.test(t.text)).map((t) => [t.text, t.x * 0.75]))
}
const shown = (v: Awaited<ReturnType<typeof viewer>>) =>
  v.page.evaluate(() => {
    const page = document.querySelector('.de-page')!.getBoundingClientRect()
    return Object.fromEntries([...document.querySelectorAll('.de-page td .de-p')].filter((p) => /^[a-z]+[12]$/.test(p.textContent!)).map((p) => {
      const r = document.createRange()
      r.selectNodeContents(p)
      return [p.textContent!, (r.getBoundingClientRect().left - page.left) * (612 / page.width)]
    }))
  })

test('each table where the PDF has it, in old documents and in new ones', async () => {
  // (the last: a file without Word's own table style, in which a table begins at the text)
  for (const [n, body, styles] of [[14, BODY], [15, BODY], [14, GRIDS], [15, GRIDS], [14, BODY, '']] as const) {
    const blob = await file(n, body, styles)
    const pdf = await printed(blob)
    const v = await open(blob)
    const at = await shown(v)
    expect(Object.keys(at).sort()).toEqual(Object.keys(pdf).sort())
    // (a line in CSS takes its room beside the margin, in the PDF half of it stands in the margin; a wide table in the
    // middle of a new document begins with the text)
    const off = Object.keys(pdf).filter((k) => Math.abs(at[k] - pdf[k]) > 1.6 && !(n === 15 && k.startsWith('broad')))
    expect(off.map((k) => [n, k, at[k], pdf[k]])).toEqual([])
    expect(v.errors).toEqual([])
    if (body === GRIDS) {
      await v.ctx.close()
      continue
    }
    if (n === 14) expect([at.plain1, at.wide1, at.ind1].map((x) => Math.round(x))).toEqual(styles === '' ? [78, 92, 92] : [72, 72, 92])
    // (what floats is beside the text, not over it)
    const over = await v.page.evaluate(() => {
      const [a, b] = ['fleft1', 'fright1'].map((k) => [...document.querySelectorAll('.de-float-tbl table')].find((t) => t.textContent!.includes(k))!.getBoundingClientRect())
      const p = [...document.querySelectorAll('.de-page .de-p')].find((x) => x.textContent!.startsWith('beside'))!
      const r = document.createRange()
      r.selectNodeContents(p)
      return [...r.getClientRects()].some((q) => q.width > 1 && [a, b].some((t) => q.left < t.right - 1 && q.right > t.left + 1 && q.top < t.bottom - 1 && q.bottom > t.top + 1))
    })
    expect(over).toBe(false)
    await v.ctx.close()
  }
})

test('a table in a text box in a cell stands as one in a text box', async () => {
  const shape = (blocks: string) =>
    `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2540000" cy="635000"/><wp:docPr id="1" name="o"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${blocks}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const boxed = (k: string) => shape(tbl(k, LINES, [50, 50]) + para('end'))
  const v = await open(await file(14, [boxed('own'), tbl('outer', LINES, [300, 100], boxed('inner')), para('z')].join(para('-'))))
  const at = await shown(v)
  // (the text of the page and that of the outer table begin at 72 pt, and the box has 7.2 before its own)
  expect(Math.abs(at.own1 - 79.2)).toBeLessThan(1)
  expect(Math.abs(at.inner1 - 79.2)).toBeLessThan(1.6)
  await v.ctx.close()
  // (at its right edge as the PDF has it, thick lines too, and one wider than its text goes out at the left)
  const right = (k: string, pr = '', cols = [50, 50]) => shape(tbl(k, `${pr}${jc('right')}${lines(48)}`, cols) + para('end'))
  for (const n of [14, 15]) {
    const blob = await file(n, [right('own'), right('rtl', '<w:bidiVisual/>'), tbl('outer', LINES, [300, 100], right('inner')), ...(n === 14 ? [right('whole', '<w:tblW w:w="5000" w:type="pct"/>', [5, 5])] : []), para('z')].join(para('-')))
    // (the PDF has what a box holds by the corner of its text; in a new document the text of the outer table begins later)
    const pdf = Object.fromEntries(Object.entries(await printed(blob)).map(([k, x]) => [k, k.startsWith('outer') ? x : x + 79.2 + (n === 15 && k.startsWith('inner') ? 5.4 : 0)]))
    const w = await open(blob)
    const got = await shown(w)
    // (the text of cells that begin with a thick line is half of it further in on the screen)
    expect(Object.keys(pdf).filter((k) => !(Math.abs(got[k] - pdf[k]) < (k.startsWith('rtl') ? 6.1 : 3.1))).map((k) => [n, k, got[k], pdf[k]])).toEqual([])
    expect(Math.abs(got.own1 - pdf.own1)).toBeLessThan(1)
    await w.ctx.close()
  }
})

test('thick lines: the text of cells that stand apart is in line, and a table at the right goes out by half of its line more', async () => {
  const at: Record<string, number>[] = []
  for (const n of [14, 15]) {
    const v = await open(await file(n, [tbl('apart', `<w:tblCellSpacing w:w="60" w:type="dxa"/>${lines(48)}`), tbl('right', jc('right') + lines(48)), para('z')].join(para('-'))))
    at.push(await shown(v))
    await v.ctx.close()
  }
  expect(at[0].apart1).toBeCloseTo(72, 0)
  // (in PDFs of Word: 5.4 + 3 pt)
  expect(Math.abs(at[0].right1 - at[1].right1 - 8.4)).toBeLessThan(0.8)
})

test('a table begins below a floating one that only its margins reach', async () => {
  // (the first ends 2 pt before the text at the left, the second begins 2 pt after it at the right)
  const beside = (x: number) => `<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="text" w:horzAnchor="page" w:tblpX="${x * 20}" w:tblpY="1"/>${LINES}${mar(0, 0)}</w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1600"/></w:trPr>${cell('float')}</w:tr></w:tbl>`
  for (const [x, table] of [[20, tbl('a', LINES)], [542, tbl('a', `<w:tblW w:w="5000" w:type="pct"/><w:jc w:val="center"/>${LINES}`, [5, 5])]] as const) {
    const below: boolean[] = []
    for (const n of [14, 15]) {
      const v = await open(await file(n, beside(x) + para('x') + table + para('z')))
      below.push(await v.page.evaluate(() => {
        const [float, own] = ['float', 'a1'].map((k) => [...document.querySelectorAll('.de-page td')].find((c) => c.textContent === k)!.getBoundingClientRect())
        return own.top > float.bottom - 1
      }))
      await v.ctx.close()
    }
    expect([x, ...below]).toEqual([x, true, false])
  }
})

test('the handles of the columns are at their edges, and dragging one leaves the table where it is', async () => {
  const blob = await file(14, tbl('a', LINES) + para('-') + tbl('b', jc('right') + LINES) + para('-') + tbl('c', share(100), [5, 5]) + para('z'))
  const v = await open(blob, { editable: true, onSave: true })
  const edges = () => v.page.evaluate(() => [...document.querySelectorAll('.de-page td')].map((td, i) => Math.abs(td.getBoundingClientRect().right - document.querySelectorAll('.de-col-resize')[i].getBoundingClientRect().left - 3)))
  expect(Math.max(...(await edges()))).toBeLessThan(2.5)
  const was = await shown(v)
  expect([was.a1, was.b1, was.c1].map((x) => Math.round(x * 2) / 2)).toEqual([72.5, 351, 72.5])
  const box = (await v.page.locator('.de-col-resize').first().boundingBox())!
  await v.page.mouse.move(box.x + 3, box.y + 5)
  await v.page.mouse.down()
  const by = (30 * (await v.page.locator('.de-page').first().boundingBox())!.width) / 612
  await v.page.mouse.move(box.x + 3 + by, box.y + 5, { steps: 4 })
  await v.page.mouse.up()
  await v.page.waitForFunction((x) => Math.abs(document.querySelector('.de-page td')!.getBoundingClientRect().right - x) < 3, box.x + 3 + by)
  const now = await shown(v)
  expect(now.a1).toBeCloseTo(was.a1, 0)
  expect(now.a2 - was.a2).toBeCloseTo(30, 0)
  // (one whose width is a share of the text's gets the widths it is shown in when a column is put in)
  await v.selectText('c1', 'end')
  await v.page.locator('.de-page td', { hasText: 'c1' }).click({ button: 'right' })
  await v.page.getByText('Insert column right').click()
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page td').length === 7)
  expect((await shown(v)).c1).toBeCloseTo(was.c1, 0)
  const [a, , c] = (await docxBlocks((await v.save()).bytes)).filter((b): b is Table => b.t === 'tbl')
  expect([a.indL, a.cols.map(Math.round)]).toEqual([0, [130, 70]])
  expect(c.cols.reduce((x, y) => x + y, 0)).toBeCloseTo(468 + 28, 0)
  await v.ctx.close()
})

test('in the web page saved of it, which reflows, the tables stay within the text', async () => {
  const v = await open(await file(14, [tbl('a', LINES), tbl('b', share(100), [5, 5]), tbl('c', jc('right') + LINES)].join(para('-')) + para('z')))
  const { text } = await v.downloadAs('Web page')
  const page = await v.ctx.newPage()
  await page.setContent(text)
  const out = await page.evaluate(() => {
    const text = [...document.querySelectorAll('.de-p')].find((p) => !p.closest('table'))!.getBoundingClientRect()
    return [...document.querySelectorAll('table')].map((t) => t.getBoundingClientRect()).filter((t) => t.left < text.left - 0.5 || t.right > text.right + 0.5).length
  })
  expect(await page.locator('table').count()).toBe(3)
  expect(out).toBe(0)
  await v.ctx.close()
})
