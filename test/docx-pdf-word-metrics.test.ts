// The heights and breaks of lines and rows in the PDF of a document, as Word has them: superscript, the space of a line
// spacing, the borders of a table, the spaces of a justified line, the marker of a list. Measured in PDFs of Word: #1323
// to #1326, #1623
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, wordPart, type DocxParts } from './docx-builder'
import { testFont } from './font-builder'
import { buildFont } from './font-tables'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
/** at 12 pt: a character 16 px wide, a space 8 px, a line 16 px high */
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em" w:eastAsia="Test Em"/><w:sz w:val="24"/>'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** a page with `w` × `h` px of text and margins of 96 px */
const sect = (w: number, h: number, extra = '') =>
  `<w:pgSz w:w="${w * 15 + 2880}" w:h="${h * 15 + 2880}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${extra}`

async function layout(body: string, parts: DocxParts = {}, more: { family: string; src: Uint8Array<ArrayBuffer> }[] = []): Promise<Page[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: RPR, ...parts }))))
  return docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Test Em', src: EM }, ...more]), part: async () => null })
}

type Text = Extract<DrawItem, { t: 'text' }>
const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
/** where each text stands: its baseline from the top of the page's text */
const ys = (p: Page) => new Map(texts(p.items).map((t) => [t.text.trim(), Math.round((t.y - 96) * 100) / 100]))
const y = (p: Page, text: string) => ys(p).get(text)!
/** the horizontal lines of a page: [top, bottom, left, right], from the top of its text */
const rules = (p: Page) =>
  p.items.flatMap((i) => {
    if (i.t !== 'path' || !i.stroke || i.d.length !== 2) return []
    const [a, b] = i.d as { x: number; y: number }[]
    return a.y === b.y ? [[a.y - i.stroke.width / 2 - 96, a.y + i.stroke.width / 2 - 96, a.x - 96, b.x - 96].map((v) => Math.round(v * 100) / 100)] : []
  })
const names = (n: number, prefix = 'p') => Array.from({ length: n }, (_, i) => `${prefix}${i + 1}`)
const pages = async (body: string, parts: DocxParts) => (await layout(body, parts)).map((p) => [...ys(p).keys()])
const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const notes = (n: number): DocxParts => ({
  files: { 'word/footnotes.xml': wordPart('footnotes', names(n, 'n').map((t, i) => `<w:footnote w:id="${i + 1}">${para(t)}</w:footnote>`).join('')) },
  rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
  types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
})
const noteRef = (id: number) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`

describe('superscript and subscript leave the height of a line (#1323)', () => {
  const sup = '<w:vertAlign w:val="superscript"/>'
  const sub = '<w:vertAlign w:val="subscript"/>'

  test('superscript, subscript and a note mark: as high as a line of plain text; w:position still takes its room', async () => {
    const at = async (run: string, spacing = '', parts: DocxParts = {}) => {
      const [p] = await layout(`<w:p><w:pPr>${spacing}</w:pPr>${r('a')}${run}</w:p>${para('b')}`, parts)
      return [y(p, 'a'), y(p, 'b')]
    }
    for (const spacing of ['', '<w:spacing w:line="360" w:lineRule="auto"/>', '<w:spacing w:line="400" w:lineRule="exact"/>', '<w:spacing w:line="500" w:lineRule="atLeast"/>']) {
      const plain = await at('', spacing)
      for (const run of [r('x', sup), r('x', sub), r('x', sup) + r('z', sub)]) expect([spacing, ...(await at(run, spacing))]).toEqual([spacing, ...plain])
      expect(await at(noteRef(1), spacing, notes(1))).toEqual(plain)
    }
    const plain = await at('')
    expect(await at(r('x', '<w:position w:val="12"/>'))).toEqual(plain.map((v) => v + 8))
    // (raised, and superscript too: only what w:position says)
    expect(await at(r('x', `${sup}<w:position w:val="12"/>`))).toEqual(plain.map((v) => v + 8))
    expect(await at(r('x', '<w:position w:val="-12"/>'))).toEqual([plain[0], plain[1] + 8])
  })

  test('a page holds as many lines with it as without', async () => {
    const body = names(12).map((t) => `<w:p>${r(t)}${r('2', sup)}</w:p>`).join('')
    const got = await layout(body, { sectPr: sect(300, 160) })
    expect(got.map((p) => [...ys(p).keys()].filter((t) => t !== '2'))).toEqual([names(12).slice(0, 10), names(12).slice(10)])
  })
})

describe('the fonts of a line and its height (#1623)', () => {
  /** a font of boxes for `chars` that asks for these parts of an em above the baseline, below it and between lines */
  const file = (family: string, chars: string, asc: number, desc: number, gap = 0) => {
    const line: [number, number, number] = [asc * 1000, -desc * 1000, gap * 1000]
    return { family, src: buildFont({ family, advances: [500, ...[...chars].map(() => 500)], chars: [...chars].map((c, i) => [c.codePointAt(0)!, i + 1]), hhea: line, typo: line, win: [asc * 1000, desc * 1000] }) }
  }
  const TALL = file('Tall', 'xo1.\uf0b7', 1.5, 0.8)
  /** where a line of text, an item of a list (its text `item`) and a line after it stand; `font`, `sign`: of the marker */
  const list = async (font: string, sign: string, spacing = '', { item = 'x', fmt = 'bullet', files = [TALL], look = '', more = '' } = {}) => {
    const [p] = await layout(para('a', spacing) + `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${spacing}</w:pPr>${item && r(item)}${more}</w:p>` + para('b', spacing), {
      files: { 'word/numbering.xml': wordPart('numbering', `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${sign}"/><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/>${look}</w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`) },
      rels: `<Relationship Id="rN" Type="${R}/numbering" Target="numbering.xml"/>`,
      types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
    }, files)
    const drawn = texts(p.items)
    const at = (text: string) => drawn.find((t) => t.text.trim() === text)!.y
    const marker = drawn.find((t) => !['a', 'x', 'b'].includes(t.text.trim()))!
    const px = (v: number) => Math.round(v * 100) / 100
    return { heights: [px(marker.y - at('a')), px(at('b') - marker.y)], marker: [marker.text.trim(), typeof marker.font === 'string' || !('names' in marker.font) ? '' : marker.font.names.family] }
  }

  test('a marker asks for room above the text only', async () => {
    expect((await list('Test Em', 'o')).heights).toEqual([16, 16])
    // 1.5 em above the baseline where the text has 0.8; the 0.8 below it, where the text has 0.2, do not count
    expect(await list('Tall', 'o')).toEqual({ heights: [27.2, 16], marker: ['o', 'Tall'] })
    expect((await list('Tall', '%1.', '', { fmt: 'decimal' })).heights).toEqual([27.2, 16])
    expect((await list('Tall', 'o', '', { item: '' })).heights).toEqual([27.2, 16])
    // (a number is not a bullet: no other font of the document is looked for)
    expect((await list('Nothing', '%1.', '', { fmt: 'decimal', files: [] })).marker).toEqual(['1.', ''])
  })

  test('a line spacing is a multiple of the height of the text, without what the marker adds', async () => {
    const at = async (line: number, rule: string) => (await list('Tall', 'o', `<w:spacing w:line="${line}" w:lineRule="${rule}"/>`)).heights
    expect(await at(360, 'auto')).toEqual([24 + 11.2, 24])
    expect(await at(180, 'auto')).toEqual([12 + 11.2, 12])
    expect(await at(300, 'atLeast')).toEqual([27.2, 20])
    expect(await at(600, 'atLeast')).toEqual([40, 40])
    expect(await at(300, 'exact')).toEqual([20, 20])
  })

  test('an item without text: a line spacing is a multiple of all of its line, the marker included', async () => {
    // (1.5 em above and 0.2 below are 27.2 px, 40.8 and 20.4 with the spacing)
    for (const item of ['', ' ', '\t', '\u2003', '\u200b']) {
      const step = async (line: number) => (await list('Tall', 'o', `<w:spacing w:line="${line}" w:lineRule="auto"/>`, { item, files: [TALL, file('Test Em', 'ab \t\u2003', 0.8, 0.2)] })).heights
      expect([item, await step(360)]).toEqual([item, [35.2, 29.6]])
      expect([item, await step(180)]).toEqual([item, [20.4, 12]])
    }
    // text with a guide above it is text
    const ruby = `<w:r><w:ruby><w:rubyPr><w:hps w:val="2"/></w:rubyPr><w:rt>${r('c', '<w:sz w:val="2"/>')}</w:rt><w:rubyBase>${r('x')}</w:rubyBase></w:ruby></w:r>`
    expect((await list('Tall', 'o', '<w:spacing w:line="360" w:lineRule="auto"/>', { item: '', more: ruby })).heights).toEqual([35.2, 24])
    // a no-break space is text (drawn in the built-in font, which has more below the baseline)
    expect((await list('Tall', 'o', '<w:spacing w:line="360" w:lineRule="auto"/>', { item: '\u00a0' })).heights).toEqual([35.2, 25.39])
  })

  test('a raised marker asks for that much more, a lowered one for less', async () => {
    const at = async (half: number, item = 'x') => (await list('Tall', 'o', '', { look: `<w:position w:val="${half}"/>`, item })).heights
    // (6 pt are 8 px, which the marker itself stands off the baseline; without them the steps are 27.2 and 16)
    expect(await at(12)).toEqual([27.2, 24])
    expect(await at(-12)).toEqual([27.2, 8])
    expect(await at(-60)).toEqual([56, -24])
  })

  test('a bullet of Symbol: its own glyph where the file is given, copied as the sign; the height is Symbol\'s without the file as well', async () => {
    expect(await list('Symbol', '\uf0b7', '', { files: [file('Symbol', '\uf0b7', 1.2, 0.3)] })).toEqual({ heights: [22.4, 16], marker: ['•', 'Symbol'] })
    // (the code typed as a plain character)
    expect((await list('Symbol', '\u00b7', '', { files: [file('Symbol', '\uf0b7', 1.2, 0.3)] })).marker).toEqual(['•', 'Symbol'])
    // another font draws it, here one that asks for more
    expect(await list('Symbol', '\uf0b7', '', { files: [file('Other', '•', 1.5, 0.8, 0.5)] })).toEqual({ heights: [19.29, 16], marker: ['•', 'Other'] })
    expect((await list('Wingdings', '\uf0a7', '', { files: [] })).heights).toEqual([17.58, 16])
  })

  test('two fonts in one line: the most any asks for above the baseline, its line gap with it, and the most below it', async () => {
    const gap = '<w:rFonts w:ascii="Gap" w:hAnsi="Gap"/>'
    const at = async (line: string) => {
      const [p] = await layout(`<w:p>${r('a')}</w:p><w:p>${line}</w:p>${para('c')}`, {}, [file('Gap', 'x ', 0.7, 0.3, 0.4)])
      return Math.round((y(p, 'c') - y(p, 'a')) * 100) / 100
    }
    // 1.1 em above and 0.3 below (not 0.8, 0.3 and 0.4)
    const two = 38.4 // (0.2 + 1.1 + 0.3 + 0.8) em
    expect(await at(r('b') + r('x', gap))).toBe(two)
    // (the text under a guide, and the mark of an empty paragraph)
    expect(await at(`<w:r><w:rPr>${gap}</w:rPr><w:ruby><w:rubyPr><w:hps w:val="2"/></w:rubyPr><w:rt>${r('b', '<w:sz w:val="2"/>')}</w:rt><w:rubyBase>${r('x', gap)}</w:rubyBase></w:ruby></w:r>`)).toBe(two)
    expect(await at(`<w:pPr><w:rPr>${gap}</w:rPr></w:pPr>`)).toBe(two)
  })
})

describe('the space of a line spacing above 1 is below the text (#1325)', () => {
  const spaced = (line: number, rule = 'auto') => `<w:spacing w:line="${line}" w:lineRule="${rule}"/>`

  test('the first line of a page stands where one of single spacing does; other rules are as they were', async () => {
    const first = async (spacing: string) => {
      const [p] = await layout(para('a', spacing) + para('b', spacing))
      return [y(p, 'a'), Math.round((y(p, 'b') - y(p, 'a')) * 100) / 100]
    }
    const [base] = await first('')
    for (const k of [1, 1.15, 1.5, 2, 3]) expect([k, ...(await first(spaced(k * 240)))]).toEqual([k, base, k * 16])
    // (in points, and below 1: the text stands at the bottom of its line)
    expect(await first(spaced(480, 'exact'))).toEqual([base + 16, 32])
    expect(await first(spaced(480, 'atLeast'))).toEqual([base + 16, 32])
    expect(await first(spaced(192))).toEqual([Math.round((base - 3.2) * 100) / 100, 12.8])
  })

  test('at the foot of a page the text of a line has to fit, not the space below it', async () => {
    // lines of 24 px: ten of them, and one more of 16
    const own = names(12).map((t) => para(t, spaced(360))).join('')
    const one = para(names(12).join('\n'), spaced(360))
    const all = names(12)
    expect(await pages(own, { sectPr: sect(300, 256) })).toEqual([all.slice(0, 11), all.slice(11)])
    expect(await pages(own, { sectPr: sect(300, 255) })).toEqual([all.slice(0, 10), all.slice(10)])
    // (of one paragraph: not its last line alone on a page)
    expect(await pages(one, { sectPr: sect(300, 256) })).toEqual([all.slice(0, 10), all.slice(10)])
    expect(await pages(one, { sectPr: sect(300, 280) })).toEqual([all])
    expect(await pages(one, { sectPr: sect(300, 279) })).toEqual([all.slice(0, 10), all.slice(10)])
    // the first line of the next page stands at its top as well
    const second = (await layout(own, { sectPr: sect(300, 256) }))[1]
    expect(y(second, 'p12')).toBe(y((await layout(own))[0], 'p1'))
    // where a border is below the text, the space is above it: the line needs all of it
    const boxed = names(10).map((t) => para(t, spaced(360))).join('') + para('end', `<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/></w:pBdr>${spaced(360)}`)
    expect((await pages(boxed, { sectPr: sect(300, 256) })).map((p) => p.length)).toEqual([10, 1])
    expect((await pages(boxed, { sectPr: sect(300, 266) })).map((p) => p.length)).toEqual([11])
  })

  test('kept lines, notes and columns count it the same', async () => {
    const kept = names(10).map((t) => para(t, spaced(360))).join('')
    // two lines kept together, or with the next: 24 + 16
    for (const pair of [para('x\nz', `<w:keepLines/>${spaced(360)}`), para('x', `<w:keepNext/>${spaced(360)}`) + para('z', spaced(360))]) {
      expect((await pages(kept + pair, { sectPr: sect(300, 280) })).length).toBe(1)
      expect((await pages(kept + pair, { sectPr: sect(300, 279) })).map((p) => p.length)).toEqual([10, 2])
    }
    // the note stands under the text of its line: 24 + 16, what parts them, and 16
    const noted = para('a', spaced(360)) + `<w:p><w:pPr>${spaced(360)}</w:pPr>${r('b')}${noteRef(1)}</w:p>`
    const fits = async (h: number) => (await layout(noted, { ...notes(1), sectPr: sect(300, h) })).length
    let least = 56
    while ((await fits(least)) > 1) least++
    const single = para('a') + `<w:p>${r('b')}${noteRef(1)}</w:p>`
    let plain = 48
    while ((await layout(single, { ...notes(1), sectPr: sect(300, plain) })).length > 1) plain++
    expect(least - plain).toBe(8)
    // two columns of a section that ends on the page, as full as they can be
    const two = names(12).map((t) => para(t, spaced(360))).join('')
    const cols = two.replace(/<\/w:pPr>(?!.*<\/w:pPr>)/, `<w:sectPr><w:type w:val="continuous"/>${sect(400, 136, '<w:cols w:num="2" w:space="300"/>')}</w:sectPr></w:pPr>`)
    const got = await layout(cols, { sectPr: `<w:type w:val="nextPage"/>${sect(400, 136)}` })
    const xs = new Map(texts(got[0].items).map((t) => [t.text, t.x]))
    expect(names(12).map((t) => (xs.get(t)! > 200 ? 2 : 1))).toEqual([1, 1, 1, 1, 1, 1, 2, 2, 2, 2, 2, 2])
  })
})

describe('the rows of a table are as high as their text and the line above it (#1324)', () => {
  const cell = (text: string, o: { b?: string; pr?: string } = {}) =>
    `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/>${o.pr ?? ''}${o.b ? `<w:tcBorders>${o.b}</w:tcBorders>` : ''}</w:tcPr>${text.split('|').map((t) => para(t)).join('')}</w:tc>`
  const row = (cells: string[], trPr = '') => `<w:tr><w:trPr>${trPr}</w:trPr>${cells.join('')}</w:tr>`
  const SIDES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  const border = (side: string, eighths: number) => (eighths ? `<w:${side} w:val="single" w:sz="${eighths}" w:space="0" w:color="000000"/>` : `<w:${side} w:val="nil"/>`)
  const tbl = (rows: string[], eighths: number, tblPr = '', cols = 2) =>
    `<w:tbl><w:tblPr>${tblPr}<w:tblBorders>${SIDES.map((s) => border(s, eighths)).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`
  const PT = 96 / 72

  test('by the width of the border: each row its top one, the last its bottom one too', async () => {
    for (const pt of [0, 0.5, 1.5, 3, 6]) {
      const [p] = await layout(para('before') + tbl([row([cell('a'), cell('b')]), row([cell('c'), cell('d')]), row([cell('e'), cell('f')])], pt * 8) + para('after'))
      const w = pt * PT
      const at = ys(p)
      const [b, a, c, e, z] = ['before', 'a', 'c', 'e', 'after'].map((t) => at.get(t)!)
      for (const [got, want] of [[a - b, 16 + w], [c - a, 16 + w], [e - c, 16 + w], [z - e, 16 + w]]) expect(got).toBeCloseTo(want, 1)
      if (!pt) continue
      // each line is between the texts of its rows, touching none
      const tops = [...new Set(rules(p).map((l) => l[0]))].sort((m, n) => m - n)
      ;[16, 32 + w, 48 + 2 * w, 64 + 3 * w].forEach((top, i) => expect(tops[i]).toBeCloseTo(top, 1))
      expect(tops.length).toBe(4)
    }
  })

  test('a height the row says: an exact one has the border in it, one at least is that of the text alone (#1631)', async () => {
    const pitch = async (rule: string, twips: number, sz = 48) => {
      const [p] = await layout(tbl([row([cell('a')], `<w:trHeight w:val="${twips}"${rule}/>`), row([cell('b')])], sz, '', 1))
      return y(p, 'b') - y(p, 'a')
    }
    for (const rule of ['', ' w:hRule="atLeast"']) {
      expect(await pitch(rule, 600)).toBeCloseTo(48, 1)
      // (the text is 16 px high)
      expect(await pitch(rule, 300)).toBeCloseTo(28, 1)
      expect(await pitch(rule, 150)).toBeCloseTo(24, 1)
      expect(await pitch(rule, 600, 0)).toBeCloseTo(40, 1)
    }
    expect(await pitch(' w:hRule="exact"', 600)).toBeCloseTo(40, 1)
    expect(await pitch(' w:hRule="exact"', 300)).toBeCloseTo(20, 1)
  })

  test('rows at least so high: every line of the table comes on top, the margins of the cells too, as in Word (#1631)', async () => {
    const least = '<w:trHeight w:val="600"/>'
    const mar = (tag: string, top: number, bottom: number) => `<w:${tag}><w:top w:w="${top * 15}" w:type="dxa"/><w:bottom w:w="${bottom * 15}" w:type="dxa"/></w:${tag}>`
    /** the texts of the first column and what stands below the table, from where that would be without it (px) */
    const tops = async (rows: string[], sz: number, tblPr = '') => {
      const [p] = await layout(tbl(rows, sz, tblPr) + para('z'))
      const base = y(p, 'a') - 16
      return ['a', 'c', 'e', 'z'].map((t) => Math.round((y(p, t) - base) * 10) / 10)
    }
    const three = (c = '', d = '') => [row([cell('a'), cell('b')], least), row([cell('c', { pr: c }), cell('d', { pr: d })], least), row([cell('e'), cell('f')], least)]
    // (40 px and a line, and the last line below the last row)
    expect(await tops(three(), 0)).toEqual([16, 56, 96, 136])
    expect(await tops(three(), 24)).toEqual([16, 60, 104, 148])
    expect(await tops(three(), 48)).toEqual([16, 64, 112, 160])
    // a heavy line of one cell is on top of the row it is above
    const heavy = (side: string) => `<w:tcBorders>${border(side, 48)}</w:tcBorders>`
    expect(await tops(three(heavy('bottom')), 0)).toEqual([16, 56, 104, 144])
    // the margins of the table, and the most any cell of the row has at the top and at the bottom
    expect(await tops(three(), 0, mar('tblCellMar', 6, 5))).toEqual([16, 67, 118, 163])
    expect(await tops(three(mar('tcMar', 6, 0), mar('tcMar', 2, 9)), 0)).toEqual([16, 62, 111, 151])
    // cells that stand apart: the room between them (8 px) and the lines of each
    expect(await tops(three(), 24, '<w:tblCellSpacing w:w="60" w:type="dxa"/>')).toEqual([16, 72, 128, 184])
    // a merged cell has the room of its rows and of the line between them: 16 px of the last row are over it
    const merged = (text: string) => [row([cell(text, { pr: '<w:vMerge w:val="restart"/>' }), cell('b')], least), row([cell('', { pr: '<w:vMerge/>' }), cell('d')], least), row([cell('e'), cell('f')], least)]
    const under = async (n: number) => {
      const [p] = await layout(tbl(merged(['a', ...names(n - 1)].join('|')), 48) + para('z'))
      return y(p, 'e') - y(p, 'a')
    }
    expect([await under(1), await under(5), await under(6)]).toEqual([96, 96, 104])
  })

  test('turned text in a row at least so high gets the height the row says for its lines (#1631)', async () => {
    const turned = (text: string) => cell(text, { pr: '<w:textDirection w:val="btLr"/>' })
    // five characters are 80 px long: they go into 60 pt on one line
    const [p] = await layout(tbl([row([turned('aaaaa'), cell('b')], '<w:trHeight w:val="1200"/>'), row([cell('c'), cell('d')])], 48))
    expect(y(p, 'c') - y(p, 'b')).toBeCloseTo(88, 1)
    expect(ys(p).has('aaaaa')).toBe(true)
    // (the margins of the cell, 16 px above and below, and the lines take none of it: in Word as well)
    const mar = '<w:tblCellMar><w:top w:w="240" w:type="dxa"/><w:bottom w:w="240" w:type="dxa"/></w:tblCellMar>'
    const [q] = await layout(tbl([row([turned('aa bb cc dd'), cell('b')], '<w:trHeight w:val="1200"/>'), row([cell('c'), cell('d')])], 48, mar))
    expect(y(q, 'c') - y(q, 'b')).toBeCloseTo(120, 1)
    expect([...ys(q).keys()].filter((t) => t.length > 1).map((t) => t.trim())).toEqual(['aa bb', 'cc dd'])
  })

  test('over pages: a row at least so high, and repeated header rows, with their lines on each (#1631)', async () => {
    const least = '<w:trHeight w:val="600"/>'
    const rows = [row([cell('H')], `<w:tblHeader/>${least}`), ...names(5).map((t) => row([cell(t)], least))]
    // four rows of 48 px and the line below them
    const at = async (h: number) => (await layout(tbl(rows, 48, '', 1), { sectPr: sect(300, h) })).map((p) => [...ys(p).keys()])
    expect((await at(200))[0]).toEqual(['H', ...names(3)])
    expect((await at(200))[1]).toEqual(['H', 'p4', 'p5'])
    const got = await layout(tbl(rows, 48, '', 1), { sectPr: sect(300, 200) })
    expect(y(got[1], 'p4') - y(got[1], 'H')).toBeCloseTo(48, 1)
  })

  test('one heavy border makes room in the whole row; a merged cell spans that of the rows it covers', async () => {
    const heavy = tbl([row([cell('a'), cell('b')]), row([cell('c'), cell('d', { b: border('top', 48) })])], 4)
    const [p] = await layout(heavy)
    expect(y(p, 'c') - y(p, 'a')).toBeCloseTo(24, 1)
    expect(y(p, 'd')).toBe(y(p, 'c'))
    // the line under the cell above counts too
    const [q] = await layout(tbl([row([cell('a', { b: border('bottom', 48) }), cell('b')]), row([cell('c'), cell('d')])], 4))
    expect(y(q, 'd') - y(q, 'b')).toBeCloseTo(24, 1)
    const merged = (text: string) =>
      tbl([row([cell(text, { pr: '<w:vMerge w:val="restart"/>' }), cell('b')]), row([cell('', { pr: '<w:vMerge/>' }), cell('d')]), row([cell('e'), cell('f')])], 48)
    // two rows of 24 px and the border between: 40 px of text go into them, a line more makes the last one higher
    const [m] = await layout(merged('a|a2'))
    expect(y(m, 'e') - y(m, 'a')).toBeCloseTo(48, 1)
    const [n] = await layout(merged('a|a2|a3'))
    expect(y(n, 'e') - y(n, 'a')).toBeCloseTo(56, 1)
  })

  test('over pages: every page begins with the line above its first row, also of a row that is cut', async () => {
    // rows of 24 px
    const rows = names(8).map((t) => row([cell(t), cell(`${t}b`)]))
    const got = await layout(tbl(rows, 48), { sectPr: sect(300, 100) })
    expect(got.map((p) => [...ys(p).keys()].filter((t) => !t.endsWith('b')))).toEqual([names(8).slice(0, 4), names(8).slice(4)])
    expect(y(got[1], 'p5')).toBe(y(got[0], 'p1'))
    for (const p of got) expect(rules(p).map((l) => l[0]).sort((a, b) => a - b)[0]).toBe(0)
    // the line that ends the first page is below its last row
    expect(Math.max(...rules(got[0]).map((l) => l[0]))).toBeCloseTo(96, 1)

    // one row of ten lines: 8 px of border on both pages, and all of its lines once, none over a line
    const cut = await layout(tbl([row([cell(names(10).join('|')), cell('b')])], 48), { sectPr: sect(300, 104) })
    expect(cut.map((p) => [...ys(p).keys()].filter((t) => t !== 'b'))).toEqual([names(10).slice(0, 6), names(10).slice(6)])
    expect(y(cut[1], 'p7')).toBe(y(cut[0], 'p1'))
    const last = rules(cut[1])
    expect(Math.max(...last.map((l) => l[0]))).toBeCloseTo(8 + 4 * 16, 1)
  })

  test('the line that ends a table may go past the foot of a page: no strip of its last row goes on to the next', async () => {
    const rows = names(4).map((t) => row([cell(t)]))
    expect(await pages(tbl(rows, 48, '', 1), { sectPr: sect(300, 96) })).toEqual([names(4)])
    expect(await pages(tbl(rows, 48, '', 1), { sectPr: sect(300, 95) })).toEqual([names(3), ['p4']])
    // (a note called in the last row stands where its text ends)
    const noted = tbl([row([cell('a')]), row([cell('b').replace('</w:p>', `${noteRef(1)}</w:p>`)])], 48, '', 1)
    const text = para('a') + `<w:p>${r('b')}${noteRef(1)}</w:p>`
    const least = async (body: string) => {
      for (let h = 40; ; h++) if ((await layout(body, { ...notes(1), sectPr: sect(300, h) })).length === 1) return h
    }
    expect((await least(noted)) - (await least(text))).toBe(16)
  })

  test('a heavy line under repeated header rows has its room on every page', async () => {
    const head = row([cell('H', { b: border('bottom', 48) })], '<w:tblHeader/>')
    const got = await layout(tbl([head, ...names(8).map((t) => row([cell(t)]))], 0, '', 1), { sectPr: sect(300, 104) })
    expect(got.length).toBe(2)
    for (const [p, first] of [[got[0], 'p1'], [got[1], 'p6']] as const) {
      expect(y(p, first) - y(p, 'H')).toBeCloseTo(24, 1)
      expect(rules(p).map((l) => l.slice(0, 2))).toEqual([[16, 24]])
    }
  })

  test('the shading of cells one under the other has no gap in it, in columns either', async () => {
    const shaded = (text: string) => cell(text, { pr: '<w:shd w:val="clear" w:color="auto" w:fill="CCCCCC"/>' })
    const table = tbl(names(6).map((t) => row([shaded(t), cell(`${t}b`, { b: border('top', 48) })])), 0)
    const fills = (p: Page) =>
      p.items
        .flatMap((i) => (i.t === 'path' && i.fill ? [(i.d as { x: number; y: number }[]).filter((d) => 'y' in d)] : []))
        .map((d) => [Math.min(...d.map((q) => q.x)), Math.min(...d.map((q) => q.y)), Math.max(...d.map((q) => q.y))].map((v) => Math.round(v * 100) / 100))
    for (const cols of ['', '<w:cols w:num="2" w:space="300"/>']) {
      const [p] = await layout(table + para('z'), { sectPr: sect(500, 100, cols) })
      const got = fills(p)
      expect(got.length).toBeGreaterThan(3)
      for (const [i, [x, top]] of got.entries()) if (i && got[i - 1][0] === x) expect(top).toBeCloseTo(got[i - 1][2], 1)
    }
  })

  test('cells that stand apart are as they were: each has its own lines around it', async () => {
    const [p] = await layout(tbl([row([cell('a'), cell('b')]), row([cell('c'), cell('d')])], 48, '<w:tblCellSpacing w:w="60" w:type="dxa"/>'))
    expect(y(p, 'c') - y(p, 'a')).toBeCloseTo(16 + 8, 1)
  })
})

describe('the spaces of a justified line give way for one more word (#1326)', () => {
  const MODE = (n: number) => `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${n}"/></w:compat>`
  const both = '<w:jc w:val="both"/>'
  /** the lines of `body` in a column `w` px wide: their text, and where they begin and end */
  const lines = async (body: string, w: number, settings: string | undefined = MODE(15)) => {
    const [p] = await layout(body, { sectPr: sect(w, 800), ...(settings ? { settings } : {}) })
    const by = new Map<number, Text[]>()
    for (const t of texts(p.items)) by.set(t.y, [...(by.get(t.y) ?? []), t])
    return [...by.values()].map((ts) => {
      const last = ts[ts.length - 1]
      return { text: ts.map((t) => t.text).join('').trimEnd(), x: ts[0].x - 96, end: Math.round((last.x + last.advances.slice(0, last.text.trimEnd().length).reduce((a, b) => a + b, 0) - 96) * 100) / 100, spaces: ts.flatMap((t) => t.advances.filter((_, i) => t.text[t.clusters[i]] === ' ').map((v) => Math.round(v * 100) / 100)) }
    })
  }
  // "aa bb cc dd" is 152 px wide, 24 of them its spaces: a quarter of those is 6
  const TEXT = 'aa bb cc dd ee ff'

  const first = async (text: string, w: number) => (await lines(para(text, both), w))[0].text

  test('up to a quarter of their width, where the file is laid out as Word 2013 lays it out (#1544)', async () => {
    expect((await lines(para(TEXT, both), 146)).map((l) => l.text)).toEqual(['aa bb cc dd', 'ee ff'])
    expect((await lines(para(TEXT, both), 145)).map((l) => l.text)).toEqual(['aa bb cc', 'dd ee ff'])
    // (6.2 of 24 px)
    expect(await first(TEXT, 2187 / 15)).toBe('aa bb cc')
    // (older modes, none said, and text that is not justified)
    for (const settings of [MODE(14), MODE(12), '', undefined]) expect((await lines(para(TEXT, both), 148, settings ?? '')).map((l) => l.text)).toEqual(['aa bb cc', 'dd ee ff'])
    for (const jc of ['', '<w:jc w:val="left"/>', '<w:jc w:val="center"/>', '<w:jc w:val="right"/>', '<w:jc w:val="distribute"/>']) expect((await lines(para(TEXT, jc), 148)).map((l) => l.text)).toEqual(['aa bb cc', 'dd ee ff'])
  })

  const shape = (px: number) => `<w:r><w:drawing><wp:inline><wp:extent cx="${px * 9525}" cy="152400"/><wp:docPr id="2" name="S"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

  // "a b c d e f g h i" is 208 px wide with 64 of spaces, "a b c d e f g h" 184 with 56
  const LETTERS = 'a b c d e f g h i'

  test('only where they would get at least twice as much wider without the word (#1544)', async () => {
    // 8.67 / 64 narrower or 15.33 / 56 wider is 2.02 times as much, 8.8 / 64 or 15.2 / 56 is 1.97 times
    const [taken, left] = [2990 / 15, 2988 / 15]
    expect(await first(`${LETTERS} j k`, taken)).toBe(LETTERS)
    expect(await first(`${LETTERS} j k`, left)).toBe('a b c d e f g h')
    // the last word of a paragraph, with and without a space after it, and one before a line break
    for (const end of ['', ' ', '\n', '\nx']) {
      expect([end, await first(LETTERS + end, taken)]).toEqual([end, LETTERS])
      expect([end, await first(LETTERS + end, left)]).toEqual([end, 'a b c d e f g h'])
    }
    expect((await lines(para(LETTERS, both), left)).map((l) => l.text)).toEqual(['a b c d e f g h', 'i'])
    // a picture as wide as the "h" in its place
    const pic = `<w:p><w:pPr>${both}</w:pPr>${r('a b c d e f g ')}${shape(16)}${r(' i j k')}</w:p>`
    expect((await lines(pic, taken))[0].text.replace(/ +/g, ' ')).toBe('a b c d e f g i')
    expect((await lines(pic, left))[0].text).toBe('a b c d e f g')
  })

  test('the spaces that count are those before the word: not the ones after it, and not only the last (#1544)', async () => {
    // 104 px with one space: 2 / 8 (three spaces after it would make 3 / 32 of the next pixel)
    expect(await first('aaaa bb cc', 102)).toBe('aaaa bb')
    expect(await first('aaaa bb   cc', 101)).toBe('aaaa')
    // two spaces between words are both made narrower
    expect(await first('aaaa  bb cc', 108)).toBe('aaaa  bb')
    expect(await first('aaaa  bb cc', 107)).toBe('aaaa')
  })

  test('one word, not two (#1544)', async () => {
    // 13 letters are 304 px, 14 are 328 with 104 of spaces: 24.04 % for both
    const n = (k: number) => 'abcdefghijklmnop'.slice(0, k).split('').join(' ')
    expect(await first(n(16), 303)).toBe(n(13))
  })

  test('a word before a picture as well: the picture begins the next line (#1544)', async () => {
    const body = `<w:p><w:pPr>${both}</w:pPr>${r('aa bb cc dd ')}${shape(48)}${r('ee')}</w:p>`
    expect((await lines(body, 146)).map((l) => [l.text, l.x])).toEqual([['aa bb cc dd', 0], ['ee', 48]])
    expect((await lines(body, 145)).map((l) => l.text)).toEqual(['aa bb cc', 'dd ee'])
  })

  test('a part of a word before a hyphen or a soft hyphen is taken as a word is (#1544)', async () => {
    // "aa bb cc d-" is 152 px wide as "aa bb cc dd" is
    for (const [text, line] of [['aa bb cc d-eee ff', 'aa bb cc d-'], ['aa bb cc d\u00adeee ff', 'aa bb cc d-']]) {
      expect((await first(text, 146)).replace('\u00ad', '-')).toBe(line)
      expect(await first(text, 145)).toBe('aa bb cc')
    }
    // (a space after it stays at the end of the line)
    expect((await lines(para('aa bb cc d- eee', both), 146)).map((l) => l.text)).toEqual(['aa bb cc d-', 'eee'])
  })

  test('a word with soft hyphens: whole where it can be, else its first part that needs narrower spaces (#1544)', async () => {
    const line = async (text: string, w: number) => (await first(text, w)).replaceAll('\u00ad', '-')
    // "dd-" fits (168 px); "dddd" (184 px) asks for 5.47 of 24 px, and without all of it 66.53 of 16 would be added
    expect(await line('aa bb cc dd\u00addd ee', 2678 / 15)).toBe('aa bb cc dddd')
    // "i-" asks for 11 of 64 px, and without it 29 of 56 are added; or for 13, and 27 are: less than half of them
    expect(await line(`${LETTERS}\u00adjklm n`, 213)).toBe('a b c d e f g h i-')
    expect(await line(`${LETTERS}\u00adjklm n`, 211)).toBe('a b c d e f g h')
    // (where a part fits and one more asks for narrower spaces, twice as much is enough; not two more)
    const parts = 'a b c d e f g h i j k l m\u00adn\u00ado\u00adpqrs t'
    expect(await line(parts, 335)).toBe('a b c d e f g h i j k l mn-')
    expect(await line(parts, 330)).toBe('a b c d e f g h i j k l m-')
  })

  test('a word that fits is not cut at its soft hyphen for the width of the hyphen (#1544)', async () => {
    const chars = [...'ab-i ']
    const wide = (c: string) => (c === 'i' ? 250 : c === ' ' ? 500 : 1000)
    const src = buildFont({ family: 'Narrow', advances: [1000, ...chars.map(wide)], chars: chars.map((c, i) => [c.codePointAt(0)!, i + 1]), hhea: [800, -200, 0], typo: [800, -200, 0], win: [800, 200] })
    const line = async (text: string, w: number) => {
      const [p] = await layout(para(text, both), { rPrDefault: RPR.replaceAll('Test Em', 'Narrow'), settings: MODE(15), sectPr: sect(w, 800) }, [{ family: 'Narrow', src }])
      const drawn = texts(p.items)
      return drawn.filter((t) => t.y === drawn[0].y).map((t) => t.text).join('').trim().replaceAll('\u00ad', '')
    }
    // "aa bb aa bii" is 144 px wide and "aa bb aa bi-" 156; "aaaa bii" 96 and "aaaa bi-" 108
    expect(await line('aa bb aa bi\u00adi aa', 151)).toBe('aa bb aa bii')
    expect(await line('aaaa bi\u00adi aa', 106)).toBe('aaaa bii')
  })

  test('text in a box: the line needs room for the end of the box only where the box ends there (#1544)', async () => {
    // (4 px at each side of the box)
    const box = '<w:bdr w:val="single" w:sz="24" w:space="0" w:color="auto"/>'
    const at = async (body: string, w: number) => (await lines(`<w:p><w:pPr>${both}</w:pPr>${body}</w:p>`, w))[0]
    const on = r(TEXT, box)
    expect((await at(on, 150)).text).toBe('aa bb cc dd')
    expect((await at(on, 149)).text).toBe('aa bb cc')
    const ends = r('aa bb cc dd', box) + r(' ee ff')
    expect((await at(ends, 154)).text).toBe('aa bb cc dd')
    expect((await at(ends, 153)).text).toBe('aa bb cc')
    // the text ends at the margin where the box goes on, and the box where it does not
    expect([(await at(on, 150)).end, (await at(ends, 154)).end]).toEqual([150, 150])
  })

  test('the line fills its width: its spaces are narrower, all by the same part, and its letters are not', async () => {
    const [first, second] = await lines(para(TEXT, both), 148)
    expect([first.x, first.end]).toEqual([0, 148])
    expect(first.spaces.slice(0, 3)).toEqual([6.67, 6.67, 6.67])
    expect(second.spaces[0]).toBe(8)
    // a line that is stretched is as it was
    const [wide] = await lines(para(TEXT, both), 145)
    expect(wide.end).toBe(145)
  })

  test('the last word of a paragraph and one before a line break as well, and a line that begins with a tab', async () => {
    const [only, ...none] = await lines(para('aa bb cc dd', both), 148)
    expect([only.text, only.end, none.length]).toEqual(['aa bb cc dd', 148, 0])
    const broken = await lines(para('aa bb cc dd\nee', both), 148)
    expect(broken.map((l) => [l.text, l.end])).toEqual([['aa bb cc dd', 148], ['ee', 32]])
    const tab = `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="750"/></w:tabs>${both}</w:pPr><w:r><w:t>x y</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>${TEXT}</w:t></w:r></w:p>`
    // (only the spaces after the tab give way)
    const got = await lines(tab, 198)
    expect(got[0].text.replace(/\t/g, '')).toBe('x yaa bb cc dd')
    expect([got[0].end, ...got[0].spaces.slice(0, 4)]).toEqual([198, 8, 6.67, 6.67, 6.67])
    expect((await lines(tab, 196))[0].text).toContain('dd')
    expect((await lines(tab, 195))[0].text).not.toContain('dd')
  })

  test('text that needs its spaces narrower for its place ends the line before a tab whose stop is past the margin', async () => {
    const TAB = '</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>'
    const line = (tabs: string, text: string) => `<w:p><w:pPr>${tabs}${both}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
    const stop = (val: string) => `<w:tabs><w:tab w:val="${val}" w:pos="3000"/></w:tabs>`
    const ptab = '</w:t></w:r><w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r><w:r><w:t>'
    for (const body of [line(stop('right'), `aa bb cc dd${TAB}123456`), line(stop('center'), `aa bb cc dd${TAB}123456`), line(stop('decimal'), `aa bb cc dd${TAB}123456.5`), line(stop('center'), `aa bb cc dd${TAB}`), line('', `aa bb cc dd${ptab}(1)`)]) {
      const [first] = await lines(body, 148)
      expect([first.text.trimEnd(), first.end]).toEqual(['aa bb cc', 148])
    }
  })

  test('text at a right tab stop past the margin stays on its line with its spaces as they are', async () => {
    const body = `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="2400"/></w:tabs>${both}</w:pPr><w:r><w:t>aa bb</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>1 2 3</w:t></w:r></w:p>`
    const got = await lines(body, 148)
    expect(got.map((l) => [l.text.replace(/\t/g, ''), l.end])).toEqual([['aa bb1 2 3', 160]])
    expect(got[0].spaces).toEqual([8, 8, 8])
  })

  test('a line with no spaces, ideographs and a word cut by the width are as they were', async () => {
    // (at 110 px one more ideograph would ask for an eighth of the spaces)
    for (const [text, w] of [['aaaabbbbccccdddd', 100], ['漢字 漢字 漢字 漢字 漢字', 100], ['漢字 漢字 漢字 漢字 漢字', 110]] as const) {
      const get = async (mode: number) => (await lines(para(text, both), w, MODE(mode))).map((l) => [l.text, l.end])
      expect(await get(15)).toEqual(await get(14))
    }
  })
})
