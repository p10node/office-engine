// Lines of Chinese, Japanese and Korean text in the PDF of a document, as Word has them: how high they are, the line grid
// of a section, where they end, the gaps beside Latin letters, and how a full line is filled (`src/core/docx/east-asian.ts`).
// Measured in PDFs of Word: #1614, #1542, #1615, #1616, #1617
import { describe, expect, test } from 'bun:test'
import { eaFont, gapsIn, gapWidth, lineParts } from '../src/core/docx/east-asian'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { sameWidths } from '../src/react/docx/paginate'
import { bareDocx, listParts, wordPart, type DocxParts } from './docx-builder'
import { buildFont } from './font-tables'

const LATIN = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const EAST = [...new Set([...'国年月火水木金土日本語東京都市社会学々〇ーっ。、「」…年가나다라마바사아자차카타파하'])].map((c) => c.codePointAt(0)!).sort((a, b) => a - b)
/** letters of half an em, spaces of a quarter, East Asian characters of a whole one; lines of 1.6, which no line of East Asian text has */
const font = (family: string, chars: number[], own: { hhea: [number, number, number] }) =>
  buildFont({ family, advances: [500, ...chars.map((c) => (c === 32 ? 250 : c < 0x80 ? 500 : 1000))], chars: chars.map((c, i): [number, number] => [c, i + 1]), win: [own.hhea[0], -own.hhea[1]], typo: own.hhea, ...own })
const FONTS = new FontBook([
  { family: 'Latin Test', src: font('Latin Test', LATIN, { hhea: [800, -200, 0] }) },
  { family: 'High Test', src: font('High Test', LATIN, { hhea: [800, -200, 400] }) },
  { family: 'MS Mincho', src: font('MS Mincho', [...LATIN, ...EAST], { hhea: [1200, -400, 0] }) },
  { family: 'Malgun Gothic', src: font('Malgun Gothic', [...LATIN, ...EAST], { hhea: [1200, -400, 0] }) },
])
/** 15 pt: 20 px */
const RPR = '<w:rFonts w:ascii="Latin Test" w:hAnsi="Latin Test" w:eastAsia="MS Mincho"/><w:sz w:val="30"/>'
const KO = '<w:rFonts w:ascii="Latin Test" w:hAnsi="Latin Test" w:eastAsia="Malgun Gothic"/><w:lang w:eastAsia="ko-KR"/>'
const EM = 20
/** a page with `w` × `h` px of text and margins of 96 px */
const sect = (w: number, h: number, extra = '') =>
  `<w:sectPr><w:pgSz w:w="${w * 15 + 2880}" w:h="${h * 15 + 2880}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${extra}</w:sectPr>`
const grid = (pitch: number, type = 'lines', extra = '') => `<w:docGrid${type ? ` w:type="${type}"` : ''} w:linePitch="${pitch * 15}"${extra}/>`
const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr>${text.split('\n').map((t) => `<w:t xml:space="preserve">${t}</w:t>`).join('<w:br/>')}</w:r>`
const p = (runs: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`

async function layout(body: string, parts: DocxParts = {}): Promise<Page[]> {
  // (the body as in a file: its section at its end)
  const [, blocks, sectPr] = /^(.*)<w:sectPr>(.*)<\/w:sectPr>$/s.exec(body)!
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(blocks, { rPrDefault: RPR, sectPr, ...parts }))))
  return docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: FONTS, part: async () => null })
}

type Text = Extract<DrawItem, { t: 'text' }>
const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
const near = (v: number) => Math.round(v * 100) / 100
/** the lines of a page: their text (its spaces are not drawn), the baseline from the top of its text, px */
function linesOf(page: Page): { s: string; y: number }[] {
  const by = new Map<number, Text[]>()
  for (const t of texts(page.items)) by.set(near(t.y - 96), [...(by.get(near(t.y - 96)) ?? []), t])
  return [...by].sort((a, b) => a[0] - b[0]).map(([y, ts]) => ({ y, s: ts.sort((a, b) => a.x - b.x).map((t) => t.text).join('').trim() }))
}
const words = async (body: string, parts?: DocxParts) => (await layout(body, parts)).map((page) => linesOf(page).map((l) => l.s))
/** how far each line of the first page is below the one before */
const steps = async (body: string, parts?: DocxParts) => {
  const ys = linesOf((await layout(body, parts))[0]).map((l) => l.y)
  return ys.slice(1).map((y, i) => near(y - ys[i]))
}
const WIDE = sect(600, 900)

describe('the height of a line of East Asian text (#1614)', () => {
  test('1.3 of the ascent and descent of its font, by the name of the font', async () => {
    expect(await steps(p(r('国\n国\n国')) + WIDE)).toEqual([26, 26])
    expect(await steps(p(r('가\n가', KO)) + WIDE)).toEqual([near(1.3 * (1.0884 + 0.2417) * EM)])
    // (the first line's baseline: half of what is added is above it)
    expect(linesOf((await layout(p(r('国')) + WIDE))[0])[0].y).toBe(near((0.8594 + 0.15) * EM))
  })

  test('a font for East Asian text gives it to Latin letters, the Latin font of the same run does not', async () => {
    expect(await steps(p(r('a\na\na')) + WIDE)).toEqual([20, 20])
    expect(await steps(p(r('a\na', '<w:rFonts w:ascii="MS Mincho" w:hAnsi="MS Mincho"/>')) + WIDE)).toEqual([26])
    // (only the line with such a character is so high)
    expect(await steps(p(r('a\na国\na\na')) + WIDE)).toEqual([near(4 + (0.8594 + 0.15) * EM), near((0.1406 + 0.15) * EM + 16), 20])
  })

  test('the line gap of the Latin font beside it is not added on top', async () => {
    const high = '<w:rFonts w:ascii="High Test" w:hAnsi="High Test"/>'
    expect(await steps(p(r('a\na', high)) + WIDE)).toEqual([28])
    // (0.8 and a gap of 0.4 above, the East Asian font below)
    expect(await steps(p(r('a国\na国', high)) + WIDE)).toEqual([near((0.8 + 0.4 + 0.1406 + 0.15) * EM)])
  })

  test('a character the font has not is set in another one: Hangul has the lines of that', async () => {
    const latin = '<w:rFonts w:ascii="Latin Test" w:hAnsi="Latin Test" w:eastAsia="Latin Test"/>'
    expect(await steps(p(r('国\n国', latin)) + WIDE)).toEqual([26])
    expect(await steps(p(r('가\n가', latin)) + WIDE)).toEqual([near(1.3 * (1.0884 + 0.2417) * EM)])
  })

  test('an empty paragraph, by the font of its mark; in a line of an exact height the baseline is at 4/5 of it', async () => {
    const mark = '<w:rPr><w:rFonts w:ascii="MS Mincho" w:hAnsi="MS Mincho"/></w:rPr>'
    expect(await steps(p(r('a')) + p('', mark) + p(r('a')) + WIDE)).toEqual([46])
    expect(linesOf((await layout(p(r('国'), '<w:spacing w:line="600" w:lineRule="exact"/>') + WIDE))[0])[0].y).toBe(32)
  })

  test('in a line of an exact height Latin and East Asian text have one baseline', async () => {
    const exact = '<w:spacing w:line="600" w:lineRule="exact"/>'
    expect(await steps(p(r('国\na\n国'), exact) + WIDE)).toEqual([40, 40])
    for (const text of ['a', 'a国']) expect(linesOf((await layout(p(r(text), exact) + WIDE))[0])[0].y).toBe(32)
    // (emphasis marks leave it there)
    expect(linesOf((await layout(p(r('a国', '<w:em w:val="dot"/>'), exact) + WIDE))[0])[0].y).toBe(32)
  })

  test('emphasis marks take a quarter of the height of the text, over it or under it', async () => {
    const marked = (em: string, text = '国') => p(r(text, `<w:em w:val="${em}"/>`))
    const first = async (body: string) => linesOf((await layout(body + WIDE))[0])[0].y
    for (const em of ['dot', 'comma', 'circle', 'underDot']) expect([em, await steps(marked(em, '国\n国') + WIDE)]).toEqual([em, [32.5]])
    expect(await steps(marked('dot', 'a\na') + WIDE)).toEqual([25])
    expect(near((await first(marked('dot'))) - (await first(p(r('国')))))).toBe(6.5)
    expect(near((await first(marked('underDot'))) - (await first(p(r('国')))))).toBe(0)
    // (a multiple has room for them below its text: 39 px, and they are in it)
    const wide = '<w:spacing w:line="360" w:lineRule="auto"/>'
    expect(await steps(p(r('国\n国', '<w:em w:val="dot"/>'), wide) + WIDE)).toEqual([39])
  })

  test('a box around it has room above and below, the marker of a list above', async () => {
    const box = '<w:bdr w:val="single" w:sz="12" w:space="3"/>'
    expect(await steps(p(r('国\n国', box)) + WIDE)).toEqual([26 + 12])
    expect(await steps(p(r('a国\na国', box)) + WIDE)).toEqual([26 + 12])
    const first = async (font: string) => linesOf((await layout(p(r('国'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + p(r('国')) + WIDE, listParts(`<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:sz w:val="60"/></w:rPr>`)))[0]).map((l) => l.y)
    // (twice as large as the text, which has the line from its baseline down)
    for (const [font, up] of [['Latin Test', 0.8], ['MS Mincho', 0.8594 + 0.15]] as const) expect(await first(font)).toEqual([near(up * 2 * EM), near(up * 2 * EM + 26)])
  })

  test('an equation has lines of its own', async () => {
    const math = (text: string) => `<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><w:rPr><w:rFonts w:ascii="MS Mincho" w:hAnsi="MS Mincho" w:eastAsia="MS Mincho"/></w:rPr><m:t>${text}</m:t></m:r></m:oMath></w:p>`
    expect(await steps(math('国') + math('年') + WIDE)).toEqual([25])
  })

  test('the guide text of a ruby stands on the letters', async () => {
    const ruby = `<w:r><w:ruby><w:rubyPr/><w:rt>${r('水水', '<w:sz w:val="15"/>')}</w:rt><w:rubyBase>${r('国')}</w:rubyBase></w:ruby></w:r>`
    // (0.8594 of the letters below it, and what of its own is below its baseline)
    expect((await steps(p(ruby) + WIDE))[0]).toBeCloseTo(0.8594 * EM + (0.1406 * EM) / 2, 1)
  })

  test('which fonts are for East Asian text: by any of their names', () => {
    for (const name of ['MS Mincho', 'ＭＳ 明朝', '宋体', 'SimSun', 'Batang', '"Yu Gothic Light", serif', 'Noto Serif CJK JP', '方正书宋']) expect([name, !!eaFont(name)]).toEqual([name, true])
    for (const name of ['Arial', 'Times New Roman', 'Calibri', '', undefined]) expect([name, eaFont(name)]).toEqual([name, undefined])
    // (text of Latin letters in a Latin font is not taken apart: it costs nothing)
    expect(lineParts('The quick fox', { font: 'Arial' })).toBeUndefined()
  })
})

describe('the line grid of a section (#1542)', () => {
  const lines = p(r('国\n国\n国'))
  test('each line takes whole steps of it; without a type it says nothing', async () => {
    expect(await steps(lines + sect(600, 900, grid(30)))).toEqual([30, 30])
    expect(await steps(lines + sect(600, 900, grid(30, 'linesAndChars')))).toEqual([30, 30])
    expect(await steps(lines + sect(600, 900, grid(30, 'snapToChars')))).toEqual([30, 30])
    expect(await steps(lines + sect(600, 900, grid(20)))).toEqual([40, 40])
    expect(await steps(p(r('a\na')) + sect(600, 900, grid(30)))).toEqual([30])
    for (const type of ['', 'default']) expect(await steps(lines + sect(600, 900, grid(30, type)))).toEqual([26, 26])
  })

  test('a multiple, "at least" and an exact height', async () => {
    const at = async (spacing: string) => steps(p(r('国\n国'), `<w:spacing ${spacing}/>`) + sect(600, 900, grid(30)))
    expect(await at('w:line="360" w:lineRule="auto"')).toEqual([45])
    expect(await at('w:line="600" w:lineRule="atLeast"')).toEqual([40])
    expect(await at('w:line="300" w:lineRule="atLeast"')).toEqual([30])
    expect(await at('w:line="330" w:lineRule="exact"')).toEqual([22])
  })

  test('a line that needs a step to the hair takes one', async () => {
    // (9 pt: 15.6 px, of which a computer makes a little more; 12 pt: 20.8)
    expect(await steps(p(r('国\n国', '<w:sz w:val="18"/>')) + sect(600, 900, grid(15.6)))).toEqual([15.6])
    expect(await steps(p(r('国\n国', '<w:sz w:val="24"/>')) + sect(600, 900, grid(20.8)))).toEqual([20.8])
  })

  test('emphasis marks take no step: they are in the room the line has, else it is higher by them', async () => {
    const marked = async (em: string, pitch: number) => {
      const body = p(r('国\n国', `<w:em w:val="${em}"/>`)) + sect(600, 900, grid(pitch))
      return [linesOf((await layout(body))[0])[0].y, ...(await steps(body))]
    }
    // (the text is 26 px high, and they want 6.5: 34 is enough for both)
    const asc = (0.8594 + 0.15) * EM
    expect(await marked('dot', 34)).toEqual([near(6.5 + asc), 34])
    expect(await marked('underDot', 34)).toEqual([near(asc), 34])
    expect(await marked('underDot', 44)).toEqual([near(9 - 6.5 + asc), 44])
    expect(await marked('dot', 44)).toEqual([near(9 + asc), 44])
    expect(await marked('dot', 30)).toEqual([near(2 + 6.5 + asc), 36.5])
  })

  test('a box takes steps, and the marker of a list, with what is below the text', async () => {
    const grown = (rPr: string) => p(r('国')) + p(r('国', rPr)) + p(r('国')) + sect(600, 900, grid(30))
    // (26 px and 2, and 26 and 12)
    expect(await steps(grown('<w:bdr w:val="single" w:sz="6" w:space="0"/>'))).toEqual([30, 30])
    expect(await steps(grown('<w:bdr w:val="single" w:sz="12" w:space="3"/>'))).toEqual([45, 45])
    const list = (sz: number) => listParts(`<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:rPr><w:sz w:val="${sz}"/></w:rPr>`)
    const item = p(r('国\n国'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + sect(600, 900, grid(30))
    const asc = (0.8594 + 0.15) * EM
    // (0.8 of 30 px and of 40 above the baseline, 5.8 px below it: 29.8 and 37.8, in the middle of one step and of two)
    for (const [sz, h] of [[45, 30], [60, 60]]) expect(linesOf((await layout(item, list(sz)))[0]).map((l) => l.y)).toEqual([near((h - (26 - asc) + 0.4 * sz * (4 / 3)) / 2), near(h + 2 + asc)])
  })

  test('a pitch out of bounds says nothing', async () => {
    for (const pitch of [0, 31700]) expect(await steps(p(r('国\n国')) + sect(600, 2900, `<w:docGrid w:type="lines" w:linePitch="${pitch}"/>`))).toEqual([26])
  })

  test('the text stands in the middle of its steps', async () => {
    const [first] = linesOf((await layout(p(r('国')) + sect(600, 900, grid(30))))[0])
    expect(first.y).toBe(near(2 + (0.8594 + 0.15) * EM))
  })

  test('a paragraph that says so is not on it, nor a table cell, but for documents that ask for it', async () => {
    expect(await steps(p(r('国\n国'), '<w:snapToGrid w:val="0"/>') + sect(600, 900, grid(30)))).toEqual([26])
    const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${p(r('国\n国'))}</w:tc></w:tr></w:tbl>${p('')}`
    expect(await steps(cell + sect(600, 900, grid(30)))).toEqual([26])
    expect(await steps(cell + sect(600, 900, grid(30)), { settings: '<w:compat><w:adjustLineHeightInTable/></w:compat>' })).toEqual([30])
  })

  test('headers are not on it, footnotes are', async () => {
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const parts: DocxParts = {
      files: { 'word/header1.xml': wordPart('hdr', p(r('木\n木'))), 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${p(r('水\n水'))}</w:footnote>`) },
      rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
    }
    const end = sect(600, 900, grid(30)).replace('<w:pgSz', '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz')
    const [page] = await layout(p(`${r('国')}<w:r><w:footnoteReference w:id="1"/></w:r>`) + end, parts)
    const of = (s: string) => linesOf(page).filter((l) => l.s.includes(s)).map((l) => l.y)
    expect(near(of('木')[1] - of('木')[0])).toBe(26)
    expect(near(of('水')[1] - of('水')[0])).toBe(30)
  })

  test('the text of a text box is on it, a picture alone in its line takes no room below for letters', async () => {
    const pict = (h: number, inner = '') => `<w:r><w:pict><v:rect style="width:150pt;height:${h}pt" stroked="f">${inner}</v:rect></w:pict></w:r>`
    const box = pict(100, `<v:textbox inset="0,0,0,0"><w:txbxContent>${p(r('木\n木'))}</w:txbxContent></v:textbox>`)
    expect(await steps(p(box) + sect(600, 900, grid(30)))).toEqual([30])
    // (a box in a table cell too, where the lines of the cell are not)
    const inCell = `<w:tbl><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${p(r('水\n水'))}${p(box)}</w:tc></w:tr></w:tbl>${p('')}`
    const ys = (s: string, lines: { s: string; y: number }[]) => lines.filter((l) => l.s === s).map((l) => l.y)
    const cell = linesOf((await layout(inCell + sect(600, 900, grid(30))))[0])
    expect([ys('水', cell), ys('木', cell)].map(([a, b]) => near(b - a))).toEqual([26, 30])
    // (22.5 pt: one step)
    expect(linesOf((await layout(p(pict(22.5)) + p(r('国')) + sect(600, 900, grid(30))))[0])[0].y).toBe(near(30 + 2 + (0.8594 + 0.15) * EM))
  })

  test('text measured for one grid is not right for another', () => {
    const at = (sx?: object) => ({ width: 400, sx }) as unknown as Parameters<typeof sameWidths>[0]
    expect([sameWidths(at(), at({})), sameWidths(at({ grid: 18 }), at({ grid: 18 })), sameWidths(at({ grid: 18 }), at()), sameWidths(at({ grid: 18, chars: 1 }), at({ grid: 18 }))]).toEqual([true, true, false, false])
  })

  test('what of the last line is empty below its text may be past the foot of the page', async () => {
    // (lines of 30 px with 2 px below their text)
    const many = Array.from({ length: 6 }, () => p(r('国'))).join('')
    const on = async (h: number) => (await layout(many + sect(600, h, grid(30)))).map((page) => linesOf(page).length)
    expect(await on(148)).toEqual([5, 1])
    expect(await on(147)).toEqual([4, 2])
  })

  test('characters are wider by what it says (w:charSpace), Latin ones too', async () => {
    const x = async (extra: string, type = 'linesAndChars') => {
      const [page] = await layout(p(r('国国a') + r('木')) + sect(600, 900, grid(30, type, extra)))
      return near(texts(page.items).find((t) => t.text.includes('木'))!.x - 96)
    }
    // (4096: a point)
    const gap = 0.25 * EM + 0.25 * EM
    expect(await x('')).toBe(50 + gap)
    expect(await x(' w:charSpace="4096"')).toBe(near(50 + gap + 4))
    expect(await x(' w:charSpace="-2048"')).toBe(near(50 + gap - 2))
    expect(await x(' w:charSpace="4096"', 'lines')).toBe(50 + gap)
    // (out of bounds)
    expect(await x(' w:charSpace="9000000"')).toBe(50 + gap)
  })

  test('in table cells too', async () => {
    const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${p(r('aa') + r('bb', '<w:b/>'))}</w:tc></w:tr></w:tbl>${p('')}`
    const [a, b] = texts((await layout(cell + sect(600, 900, grid(30, 'linesAndChars', ' w:charSpace="8192"'))))[0].items)
    expect(b.x - a.x).toBeCloseTo(2 * (10 + 8 / 3), 1)
  })

  test('a paragraph that goes on on a page of another number keeps it there', async () => {
    // (its page number is measured again on the next page, and is wider there)
    const body = p(r('国\n国\n国\n国') + '<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>' + r('\n国\n国')) + sect(600, 95, `<w:pgNumType w:start="9"/>${grid(30)}`)
    const pages = (await layout(body)).map((page) => linesOf(page))
    expect(pages.map((lines) => lines.map((l) => l.s))).toEqual([['国', '国', '国'], ['国10', '国', '国']])
    expect(pages.map((lines) => lines.slice(1).map((l, i) => near(l.y - lines[i].y)))).toEqual([[30, 30], [30, 30]])
  })
})

describe('where a line of East Asian text ends (#1615)', () => {
  test('a Korean one at a space, one of the other two between any two characters', async () => {
    expect(await words(p(r('가나다라 마바사아', KO)) + sect(130, 900))).toEqual([['가나다라', '마바사아']])
    expect(await words(p(r('国国国国 国国国国')) + sect(130, 900))).toEqual([['国国国国国国', '国国']])
    // (Hangul in text that says nothing of its language is Korean too)
    expect(await words(p(r('가나다라 마바사아')) + sect(130, 900))).toEqual([['가나다라', '마바사아']])
    // (and ideographs in Korean text are)
    expect(await words(p(r('東京都市 東京都市', KO)) + sect(130, 900))).toEqual([['東京都市', '東京都市']])
  })

  test('a word longer than the line is cut, and one that says so (w:wordWrap 0)', async () => {
    expect(await words(p(r('가나다라마바사아', KO)) + sect(130, 900))).toEqual([['가나다라마바', '사아']])
    expect(await words(p(r('가나다라 마바사아', KO), '<w:wordWrap w:val="0"/>') + sect(130, 900))).toEqual([['가나다라마바', '사아']])
    // (the language of the text is another: Latin words are cut as well; not in a paragraph of Latin text alone)
    expect(await words(p(r('国 water water'), '<w:wordWrap w:val="0"/>') + sect(100, 900))).toEqual([['国 water wa', 'ter']])
    expect(await words(p(r('国 water water')) + sect(100, 900))).toEqual([['国 water', 'water']])
    expect(await words(p(r('가 water water', KO), '<w:wordWrap w:val="0"/>') + sect(100, 900))).toEqual([['가 water', 'water']])
    expect(await words(p(r('a water water'), '<w:wordWrap w:val="0"/>') + sect(100, 900))).toEqual([['a water', 'water']])
  })

  test('after a hyphen between syllables too', async () => {
    expect(await words(p(r('가나-다라마', KO)) + sect(95, 900))).toEqual([['가나-', '다라마']])
  })

  test('a small kana begins a line, but not in a document that forbids it', async () => {
    const text = p(r('国国国国国国っ国')) + sect(125, 900)
    expect(await words(text)).toEqual([['国国国国国国', 'っ国']])
    expect(await words(text, { settings: '<w:strictFirstAndLastChars/>' })).toEqual([['国国国国国', '国っ国']])
    expect(await words(p(r('国国国国国国。国')) + sect(125, 900))).toEqual([['国国国国国', '国。国']])
  })
})

describe('the gap between East Asian and other text (#1616)', () => {
  /** where the texts of the first line stand, by the character each begins with */
  const at = async (runs: string, pPr = '', width = 600) => {
    const [page] = await layout(p(runs, pPr) + sect(width, 900))
    return (ch: string) => near(texts(page.items).find((t) => t.text.startsWith(ch))!.x - 96)
  }

  test('beside letters and digits, a quarter of the size; off for each by itself', async () => {
    const runs = r('国') + r('a') + r('水') + r('1') + r('木')
    const on = await at(runs)
    expect(['a', '水', '1', '木'].map(on)).toEqual([25, 40, 65, 80])
    const de = await at(runs, '<w:autoSpaceDE w:val="0"/>')
    expect(['a', '水', '1', '木'].map(de)).toEqual([20, 30, 55, 70])
    const dn = await at(runs, '<w:autoSpaceDN w:val="0"/>')
    expect(['a', '水', '1', '木'].map(dn)).toEqual([25, 40, 60, 70])
    const off = await at(runs, '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>')
    expect(['a', '水', '1', '木'].map(off)).toEqual([20, 30, 50, 60])
  })

  test('before a tab as well', async () => {
    const on = await at(r('国') + r('a') + '<w:r><w:tab/></w:r>' + r('木') + r('b'))
    expect(['a', '木', 'b'].map(on)).toEqual([25, 48, 73])
  })

  test('text at a tab stop is so much wider', async () => {
    const on = await at('<w:r><w:tab/></w:r>' + r('国') + r('a'), '<w:tabs><w:tab w:val="right" w:pos="6000"/></w:tabs>')
    expect(['国', 'a'].map(on)).toEqual([365, 390])
  })

  test('none beside a sign, punctuation, a space or a full-width letter', () => {
    const count = (...texts: (string | undefined)[]) => gapsIn(texts, {})?.length ?? 0
    expect(count('国a国1国')).toBe(4)
    expect(count('国', 'a')).toBe(1)
    expect(count('가a')).toBe(1)
    for (const t of ['国。a', '「a」', '国 a', '国%', '国(a', 'ーa', '々a', '国Ａ', '国①', 'a1', 'plain text']) expect([t, count(t)]).toEqual([t, 0])
    // (nor beside an object)
    expect(count('国', undefined, 'a')).toBe(0)
  })

  test('which characters have one, as in Word', () => {
    const count = (text: string) => gapsIn([text], {})?.length ?? 0
    // (units in one square stand for ideographs; kana, half-width ones too, but not their signs of repetition)
    for (const t of ['100㎡', '5㎏', '㍿a', '1㌔', 'かa', 'ヿa', 'ｶa', '가a', '〱a', '𠀀a']) expect([t, count(t)]).toEqual([t, 1])
    for (const t of ['ゝa', 'ゞa', 'ヽa', 'ヾa', '゛a', '・a', '〇a', '㈱a', '㊤a', '⼀a', 'ㇰa', '㐀a']) expect([t, count(t)]).toEqual([t, 0])
    // (on the other side letters of the three scripts, and as signs)
    for (const t of ['国α', '国й', '国é', '国º', '国ª', '国µ', '国ⁿ', '国ℓ', '国Ω']) expect([t, count(t)]).toEqual([t, 1])
    for (const t of ['国²', '国½', '国℃', '国№', '国Ⅳ', '国×', '国€', '国ʰ', '国ℵ', '国１', '国♀']) expect([t, count(t)]).toEqual([t, 0])
  })

  test('a letter keeps its combining marks before it', () => {
    expect(gapsIn(['e\u0301国', undefined, 'か\u3099a'], {})).toEqual([{ part: 0, at: 0, next: [0, 2] }, { part: 2, at: 0, next: [2, 2] }])
  })

  test('half of the average width of a character of the font, a quarter of the size in one not known', () => {
    expect([gapWidth('Arial'), gapWidth('"Times New Roman", serif'), gapWidth('Nothing'), gapWidth(undefined)]).toEqual([0.2207, 0.2004, 0.25, 0.25])
  })

  test("none after the number of a list, nor beside a note's mark", async () => {
    const list = listParts('<w:numFmt w:val="decimal"/><w:suff w:val="nothing"/><w:lvlText w:val="%1"/><w:lvlJc w:val="left"/>')
    const [page] = await layout(p(r('国'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + WIDE, list)
    expect(texts(page.items).map((t) => [t.text, near(t.x - 96)])).toEqual([['1', 0], ['国', 10]])
    const notes: DocxParts = {
      files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${p(r('水'))}</w:footnote>`) },
      rels: '<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
      types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
    }
    const [noted] = await layout(p(`${r('国')}<w:r><w:footnoteReference w:id="1"/></w:r>${r('木')}`) + WIDE, notes)
    // (the mark is a digit of two thirds of the size)
    expect(near(texts(noted.items).find((t) => t.text === '木')!.x - 96)).toBe(near(20 + 10 * (2 / 3)))
  })

  test('it is no character, and takes no room where a line ends at it', async () => {
    const [page] = await layout(p(r('国国国国国abc')) + sect(103, 900))
    expect(linesOf(page).map((l) => l.s)).toEqual(['国国国国国', 'abc'])
    expect(near(texts(page.items).find((t) => t.text.startsWith('a'))!.x - 96)).toBe(0)
  })
})

describe('full lines of East Asian text (#1617)', () => {
  /** the characters of a line with what stands after each besides its own width, and where the line ends */
  const line = async (text: string, jc: string, width: number, n = 0, rPr = '', parts?: DocxParts) => {
    const [page] = await layout(p(r(text, rPr), `<w:jc w:val="${jc}"/>`) + sect(width, 900), parts)
    const ys = [...new Set(texts(page.items).map((t) => t.y))].sort((a, b) => a - b)
    const chars = texts(page.items)
      .filter((t) => t.y === ys[n])
      .flatMap((t) => {
        let x = t.x
        return t.glyphs.map((_, i) => ({ ch: t.text[t.clusters[i]], x: (x += t.advances[i]) - t.advances[i], w: t.text[t.clusters[i]] === ' ' ? 5 : t.text[t.clusters[i]] < '\u0100' ? 10 : 20 }))
      })
      .sort((a, b) => a.x - b.x)
    while (chars.at(-1)?.ch === ' ') chars.pop()
    const last = chars.at(-1)!
    return { s: chars.map((c) => c.ch).join(''), start: near(chars[0].x - 96), end: near(last.x + last.w - 96), more: chars.slice(1).map((c, i) => near(c.x - chars[i].x - chars[i].w)) }
  }

  test('a line of ideographs ends at the margin, its room shared by all of them; the last one is not stretched', async () => {
    expect(await line('国国国国国国国国', 'both', 125)).toEqual({ s: '国国国国国国', start: 0, end: 125, more: [1, 1, 1, 1, 1] })
    expect(await line('国国国国国国国国', 'both', 125, 1)).toEqual({ s: '国国', start: 0, end: 40, more: [0] })
    expect((await line('国国国国国国国国', 'left', 125)).end).toBe(120)
  })

  test('spaces take up to half of their width, then the gaps grow to twice theirs, then all have the same', async () => {
    // (a space of 5, with the 1 that is left, then with 2.5 and its share)
    expect((await line('国国国 国国国国国国', 'both', 126)).more).toEqual([0, 0, 6, 0, 0])
    expect((await line('国国国 国国国国国国', 'both', 133.5)).more).toEqual([1, 1, 9.5, 1, 1])
    // (two gaps of 5 beside the letter: 100 + 10 + 10, then 6 more, 5 each, and 1 for each of 5 places)
    expect((await line('国国a国国国国国', 'both', 126)).more).toEqual([0, 8, 8, 0, 0])
    expect((await line('国国a国国国国国', 'both', 135)).more).toEqual([1, 11, 11, 1, 1])
  })

  test('a Korean line stretches its spaces only', async () => {
    const { more, end } = await line('가나 다라 마바사아', 'both', 100, 0, KO)
    expect([more, end]).toEqual([[0, 20, 0], 100])
  })

  test('a distributed paragraph: every character has its share, in its last line too; one alone is in the middle', async () => {
    expect((await line('国ab', 'distribute', 65)).more).toEqual([17.5, 7.5])
    expect((await line('가나다', 'distribute', 80, 0, KO)).more).toEqual([10, 10])
    expect((await line('国', 'distribute', 80)).start).toBe(30)
    // (one of Latin text alone has its spaces stretched, as before)
    expect((await line('ab ab', 'distribute', 80)).more).toEqual([0, 0, 35, 0])
  })

  describe('where Word makes the spaces of a line narrower for one more word', () => {
    const NEW: DocxParts = { settings: '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' }
    const full = (text: string, width: number, parts: DocxParts | undefined = NEW) => line(text, 'both', width, 0, '', parts)

    test('an ideograph is taken as a word is: a space gives a quarter, a gap half', async () => {
      // (6 ideographs and a space of 5: 125)
      expect((await full('国国 国国国国国', 124)).s).toBe('国国国国国国')
      expect((await full('国国 国国国国国', 123.5)).s).toBe('国国国国国')
      // (5 ideographs, a letter and two gaps of 5: 120, and 115 at the least)
      expect(await full('国国a国国国国', 116)).toEqual({ s: '国国a国国国', start: 0, end: 116, more: [0, 3, 3, 0, 0] })
      expect((await full('国国a国国国国', 114)).s).toBe('国国a国国')
      // (not in a document of Word 2010, nor one aligned left)
      expect((await line('国国a国国国国', 'both', 116)).s).toBe('国国a国国')
      expect((await line('国国a国国国国', 'left', 116, 0, '', NEW)).s).toBe('国国a国国')
    })

    test('a distributed paragraph has such lines too, and room beside every character', async () => {
      const spread = (text: string, width: number) => line(text, 'distribute', width, 0, '', NEW)
      expect(await spread('国国a国国国国', 116)).toEqual({ s: '国国a国国国', start: 0, end: 116, more: [0, 3, 3, 0, 0] })
      // (8 letters are 115, 7 are 100: the line with 8 asks for 5.35 of the 8.75 its spaces can give, the one with 7 has 9.65
      // to fill, where its spaces take 15; the letters of a distributed one take a little too)
      expect((await full('a a a a a a a a a a', 109.65)).s).toBe('a a a a a a a a')
      expect((await spread('a a a a a a a a a a', 109.65)).s).toBe('a a a a a a a')
      expect((await spread('a a a a a a a a a a', 110)).s).toBe('a a a a a a a a')
    })

    test('the spaces give first', async () => {
      // (from a space of 5 and two gaps of 5: 105)
      expect((await full('国 国a国国国国', 104)).more).toEqual([4, 5, 5, 0])
      expect((await full('国 国a国国国国', 101.75)).more).toEqual([3.75, 4, 4, 0])
    })

    test('the gap that the end of the line takes away counts', async () => {
      // (two ideographs, a gap and the letter: 55. The gap gives 4, which is half of both gaps and not of the one)
      expect(await full('国国a国国', 51)).toEqual({ s: '国国a', start: 0, end: 51, more: [0, 1] })
      expect((await full('国国a国国', 49)).s).toBe('国国')
      expect((await full('国国a', 51)).s).toBe('国国')
    })

    test('not where the line without it has the room in its gaps', async () => {
      // (160 with the last ideograph, its six gaps giving up to 15; 140 without it, and they take up to 30)
      expect((await full('国a国a国a国国国', 155)).s).toBe('国a国a国a国国')
      expect((await full('国a国a国a国国国', 150)).s).toBe('国a国a国a国')
    })
  })
})
