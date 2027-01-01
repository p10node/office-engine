/**
 * Chinese, Japanese and Korean text on screen has the lines and the pages of the PDF (`src/core/docx/east-asian.ts`): how
 * high its lines are, the line grid of a section, where lines end, the gaps beside Latin letters. A gap is no character:
 * the caret, a search, what is copied and what is saved know nothing of it. Both set the text from the fonts made here.
 */
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, listParts, wordPart, type DocxParts } from '../test/docx-builder'
import { buildFont } from '../test/font-tables'
import { useBrowser, viewer, type Viewer } from './harness'

// (headless Chromium on Linux hints fonts, which sets each glyph on a whole pixel: the PDF does not)
useBrowser({ args: ['--font-render-hinting=none'] })

const JA = '私たちの会社は、来年度の予算について次のように報告します。水とエネルギーの使用量は昨年より少なくなりました。各部門は月末までに「詳しい説明」を提出してください。'
const KO = '우리 회사는 내년도 예산을 다음과 같이 보고합니다. 물과 에너지의 사용량은 지난해보다(약간) 감소하였습니다. 각 부서는 자세한 설명을 제출해 주십시오.'
const MIXED = ['2027年の計画はversion 3で始まり、', '12月にABC社が', 'Tokyoで会議を開く。']
const LATIN = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const EAST = [...new Set([...`${JA}${KO}${MIXED.join('')}番目報告会社`].map((c) => c.codePointAt(0)!).filter((c) => c > 0x7f))].sort((a, b) => a - b)
const CHARS = [...LATIN, ...EAST]
const font = (family: string, hhea: [number, number, number], chars: number[]) =>
  buildFont({ family, advances: [500, ...chars.map((c) => (c === 32 ? 250 : c < 0x80 ? 380 + ((c * 67) % 290) : 1000))], chars: chars.map((c, i): [number, number] => [c, i + 1]), hhea, win: [hhea[0], -hhea[1]], typo: hhea })
const FONTS: Record<string, Uint8Array<ArrayBuffer>> = {
  'Latin Test': font('Latin Test', [890, -216, 42], LATIN),
  'Tall Test': font('Tall Test', [1100, -250, 0], LATIN),
  'MS Mincho': font('MS Mincho', [859, -141, 0], CHARS),
  'Malgun Gothic': font('Malgun Gothic', [1088, -242, 0], CHARS),
}

const fonts = (ea: string) => `<w:rFonts w:ascii="Latin Test" w:hAnsi="Latin Test" w:eastAsia="${ea}"/>`
const RPR = `${fonts('MS Mincho')}<w:sz w:val="21"/>`
const KOREAN = `${fonts('Malgun Gothic')}<w:lang w:eastAsia="ko-KR"/>`
const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (runs: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`
const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1701" w:bottom="1440" w:left="1701" w:header="851" w:footer="992" w:gutter="0"/>'
const grid = (extra = '') => `<w:docGrid w:type="lines" w:linePitch="360"${extra}/>`
const sz = (pt: number) => `<w:sz w:val="${pt * 2}"/>`

const BLOCKS = Array.from({ length: 24 }, (_, i) => {
  const text = `${i + 1}番目の${MIXED[i % 3]}${JA}${i % 2 ? JA.slice(0, 40) : ''}`
  switch (i % 8) {
    case 0: return p(r(text, sz(16)) + r(JA, '<w:spacing w:val="8"/>'))
    case 1: return p(r(text) + r('Latin words between them ') + r(JA.slice(0, 30), sz(9)), '<w:spacing w:line="360" w:lineRule="auto"/>')
    case 2: return p(r(`${i} ${KO}${KO}`, KOREAN))
    case 3: return p(r(text), '<w:spacing w:before="120" w:after="120" w:line="400" w:lineRule="atLeast"/>')
    case 4: return p(r(text), '<w:snapToGrid w:val="0"/>')
    case 5: return p(r(text), '<w:spacing w:line="320" w:lineRule="exact"/><w:autoSpaceDE w:val="0"/>')
    case 6: return p(r('The first line of a paragraph of Latin words alone, which are on the grid as well as the others are, and go on.'))
    default: return p(r(text) + r(KO, KOREAN), '<w:wordWrap w:val="0"/>')
  }
}).join('')

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const HEADER: DocxParts = {
  files: { 'word/header1.xml': wordPart('hdr', p(r('報告')) + p(r('会社'))) },
  rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`,
  types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
}
const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${[JA, KO].map((t) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(r(t))}</w:tc>`).join('')}</w:tr></w:tbl>`

const files = async (body: string, sectPr: string, parts: DocxParts = {}) => bareDocx(body, { rPrDefault: RPR, sectPr, ...parts })

/** the text of the lines of each page of the PDF, without its spaces */
async function printed(blob: Blob): Promise<string[][]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const pages: Page[] = await docxPages(await readDocx(doc), { fonts: new FontBook(Object.entries(FONTS).map(([family, src]) => ({ family, src }))), part: async () => null })
  type Text = Extract<DrawItem, { t: 'text' }>
  const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
  return pages.map((page) => {
    const lines = new Map<number, Text[]>()
    for (const t of texts(page.items)) lines.set(Math.round(t.y * 10), [...(lines.get(Math.round(t.y * 10)) ?? []), t])
    return [...lines].sort((a, b) => a[0] - b[0]).map(([, ts]) => ts.sort((a, b) => a.x - b.x).map((t) => t.text).join('').replace(/\s/g, ''))
  })
}

/** the same of the pages on screen */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].map((page) => {
      const lines: string[] = []
      const range = document.createRange()
      for (const p of page.querySelectorAll('.de-p')) {
        let bottom = -Infinity
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
          for (let i = 0; i < n.length; i++) {
            range.setStart(n, i)
            range.setEnd(n, i + 1)
            const r = range.getClientRects()[0]
            if (!r) continue
            if (r.top + r.height / 2 > bottom) lines.push('')
            bottom = Math.max(r.top + r.height / 2 > bottom ? -Infinity : bottom, r.bottom)
            lines[lines.length - 1] += n.data[i]
          }
        }
      }
      return lines.map((l) => l.replace(/[\s\u200b]/g, '')).filter(Boolean)
    }),
  )

async function open(blob: Blob, params: Record<string, string | boolean> = {}) {
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer(
    { src: 'gen/lines.docx', editable: true, fonts: JSON.stringify(Object.keys(FONTS).map((family, i) => ({ family, src: `gen/${i}.ttf` }))), ...params },
    {
      viewport: { width: 1200, height: 9000 },
      setup: (v) =>
        v.ctx.route('**/gen/**', (route) => {
          const i = /(\d)\.ttf$/.exec(route.request().url())?.[1]
          return route.fulfill({ body: i ? Buffer.from(Object.values(FONTS)[Number(i)]) : bytes, contentType: 'application/octet-stream' })
        }),
    },
  )
  await v.page.waitForTimeout(500)
  return v
}

// (no character of the text stands so near the margin, and no line so near the foot of a page, that a rounding decides)
const ROOM = PAGE.replace('w:right="1701" w:bottom="1440"', 'w:right="1507" w:bottom="1360"')

describe('the pages on screen have the lines of the PDF', () => {
  for (const [name, sectPr] of [
    ['without a line grid', `${ROOM}<w:docGrid w:linePitch="360"/>`],
    ['on a line grid', ROOM + grid()],
    ['on a grid that makes characters wider', ROOM + grid(' w:charSpace="2048"').replace('"lines"', '"linesAndChars"')],
  ])
    test(name, async () => {
      const blob = await files(BLOCKS, `<w:headerReference w:type="default" r:id="rIdH"/>${sectPr}`, HEADER)
      const pdf = await printed(blob)
      expect(pdf.length).toBeGreaterThan(2)
      const v = await open(blob)
      expect(await shown(v)).toEqual(pdf)
      expect(v.errors).toEqual([])
    })
})

/** a page of one column of text so many px high */
const low = (h: number) => PAGE.replace('w:h="16838"', `w:h="${2880 + h * 15}"`)
const RULE = (h: number) => `<w:r><w:pict><v:rect style="width:40pt;height:${h}pt" fillcolor="red" stroked="f"/></w:pict></w:r>`
const RUBY = (text: number, guide: number) => `<w:r><w:ruby><w:rubyPr/><w:rt>${r('会社', sz(guide))}</w:rt><w:rubyBase>${r('報告', sz(text))}</w:rubyBase></w:ruby></w:r>`

/** px between the tops of the lines of paragraph `pa` */
const pitches = (v: Viewer, pa: string) =>
  v.page.evaluate((pa) => {
    const range = document.createRange()
    range.selectNodeContents(document.querySelector(`.de-pages [data-pa="${pa}"]`)!)
    const zoom = (document.querySelector('.de-page-inner') as unknown as { currentCSSZoom?: number }).currentCSSZoom ?? 1
    const mids = [...new Set([...range.getClientRects()].filter((r) => r.width > 5).map((r) => Math.round(((r.top + r.bottom) / 2 / zoom) * 10) / 10))].sort((a, b) => a - b)
    return mids.slice(1).map((m, i) => Math.round((m - mids[i]) * 10) / 10)
  }, pa)
const height = (v: Viewer, pa: string) =>
  v.page.evaluate((pa) => {
    const zoom = (document.querySelector('.de-page-inner') as unknown as { currentCSSZoom?: number }).currentCSSZoom ?? 1
    return Math.round((document.querySelector(`.de-pages [data-pa="${pa}"]`)!.getBoundingClientRect().height / zoom) * 10) / 10
  }, pa)

test('without a grid a line is as high as its text makes it: small text, a ruby, a picture beside text', async () => {
  const v = await open(await files([p(r('会社', fonts('MS Mincho').replaceAll('Latin', 'Tall') + sz(8))), p(RUBY(12, 6)), p(r('会社', fonts('Latin Test') + sz(20)) + RULE(30), '<w:spacing w:line="480" w:lineRule="auto"/>')].join(''), PAGE))
  // (1.3 of 8 pt; the letters of 12 pt with what is below them, and the guide text: a browser has its baseline on the letters)
  expect(await height(v, '0')).toBeCloseTo(13.9, 0)
  expect(await height(v, '1')).toBeCloseTo(24.6, 0)
  // (30 pt, 0.29 of the 20 pt below the baseline, and 1.3 of them for the spacing, though the font the text names has no such
  // characters: 61.8 pt)
  expect(Math.abs((await height(v, '2')) - 82.4)).toBeLessThan(0.7)
  expect(v.errors).toEqual([])
})

const BOX = '<w:bdr w:val="single" w:sz="8" w:space="2"/>'

test('a box around text of two fonts has its room above and below the higher one', async () => {
  const v = await open(await files([p(r('Plan会社', BOX)), p(r('会社', BOX)), p(r('Plan', BOX))].join(''), PAGE))
  // (1.3 and, in the Latin font, 1.17 of 10.5 pt, and 3 pt on each side)
  for (const [pa, pt] of [['0', 13.65], ['1', 13.65], ['2', 12.3]] as const) expect([pa, Math.abs((await height(v, pa)) - (pt + 6) * (96 / 72)) < 1]).toEqual([pa, true])
  expect(v.errors).toEqual([])
})

const DOTS = '<w:em w:val="dot"/>'
const marksAt = (v: Viewer, pa: string) => v.page.evaluate((pa) => document.querySelectorAll(`.de-pages [data-pa="${pa}"] .de-em`).length, pa)

test('emphasis marks make a line higher by a quarter of its text, and not one of an exact height', async () => {
  const marked = r('会社の報告', DOTS)
  const v = await open(await files([p(r('会社の報告')), p(marked), p(r('会社の報告', DOTS.replace('dot', 'underDot'))), p(marked, '<w:spacing w:line="400" w:lineRule="exact"/>'), p(marked, '<w:spacing w:line="360" w:lineRule="auto"/>')].join(''), PAGE))
  const [plain, over, under, exact, wide] = await Promise.all(['0', '1', '2', '3', '4'].map((pa) => height(v, pa)))
  // (1.3 of 10.5 pt: 18.2 px)
  expect(plain).toBeCloseTo(18.2, 0)
  for (const h of [over, under]) expect(Math.abs(h - plain * 1.25)).toBeLessThan(0.7)
  expect(exact).toBe(26.7)
  // (one and a half lines have the room for them)
  expect(Math.abs(wide - plain * 1.5)).toBeLessThan(0.7)
  expect(await Promise.all(['0', '1', '2', '3'].map((pa) => marksAt(v, pa)))).toEqual([0, 5, 5, 5])
  expect(v.errors).toEqual([])
})

test('each line takes whole steps of the grid: large text, an empty paragraph, a picture in a line; a cell is not on it', async () => {
  const v = await open(await files([p(r('会社の報告')), p(''), p(r('会社', sz(24))), p(r('会社') + RULE(30)), p(r('会社'), '<w:spacing w:line="360" w:lineRule="auto"/>'), TABLE, p(r('会社', sz(14)) + RULE(40))].join(''), PAGE + grid()))
  // (18 pt: 24 px)
  expect([await height(v, '0'), await height(v, '1'), await height(v, '2'), await height(v, '3'), await height(v, '4')]).toEqual([24, 24, 48, 48, 36])
  // (1.3 of 10.5 pt)
  expect((await pitches(v, '5.0.0.0'))[0]).toBeCloseTo(18.2, 0)
  // (the text takes two steps by itself, three with what stands beside it)
  expect(await height(v, '6')).toBe(72)
  expect(v.errors).toEqual([])
})

test('a picture beside spaces is alone in its line of the grid; a box and the marker of a list take steps', async () => {
  const list = listParts(`<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:rPr>${sz(24)}</w:rPr>`)
  const item = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
  const v = await open(await files([p(RULE(18) + r(' ')), p(r(' ') + RULE(17) + r('会社')), p(r('会社', BOX)), p(r('会社', BOX.replace('"2"', '"1"'))), p(r('会社'), item), p(r('会社'), item + '<w:spacing w:line="720" w:lineRule="auto"/>')].join(''), PAGE + grid(), list))
  // (18 pt: 24 px. The box takes 6 and 4 pt, the marker 19 above the text)
  expect(await Promise.all(['0', '1', '2', '3', '4', '5'].map((pa) => height(v, pa)))).toEqual([24, 48, 48, 24, 48, 72])
  expect(v.errors).toEqual([])
})

test('emphasis marks take no step of the grid: they are in the room the line has, else it is higher by them', async () => {
  const v = await open(await files([p(r('会社', DOTS)), p(r('会社', DOTS + sz(12)))].join(''), PAGE + grid()))
  // (12 pt: 15.6 of the 18 pt, and 3.9 for the marks)
  expect(await height(v, '0')).toBe(24)
  expect(Math.abs((await height(v, '1')) - (18 + 3.9) * (96 / 72))).toBeLessThan(0.7)
  expect(await Promise.all(['0', '1'].map((pa) => marksAt(v, pa)))).toEqual([2, 2])
  expect(v.errors).toEqual([])
})

test('a text box in a table cell is on the grid, the lines of the cell beside it are not', async () => {
  const box = `<w:r><w:pict><v:rect style="width:150pt;height:80pt" stroked="f"><v:textbox inset="0,0,0,0"><w:txbxContent>${p(r('報告'))}${p(r('報告'))}</w:txbxContent></v:textbox></v:rect></w:pict></w:r>`
  const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${p(r('会社'))}${p(box)}</w:tc></w:tr></w:tbl>${p('')}`
  const v = await open(await files(cell, PAGE + grid()))
  const high = (text: string) => v.page.evaluate((text) => {
    const zoom = (document.querySelector('.de-page-inner') as unknown as { currentCSSZoom?: number }).currentCSSZoom ?? 1
    return [...document.querySelectorAll('.de-pages .de-p')].filter((el) => el.textContent === text).map((el) => Math.round(el.getBoundingClientRect().height / zoom))
  }, text)
  expect([await high('会社'), await high('報告')]).toEqual([[18], [24, 24]])
  expect(v.errors).toEqual([])
})

test('so do a ruby, the empty line of a large mark, a cell where the document asks for it', async () => {
  const v = await open(await files([p(RUBY(12, 6)), p('', `<w:rPr>${sz(24)}</w:rPr>`), TABLE, p('')].join(''), PAGE + grid(), { settings: '<w:compat><w:adjustLineHeightInTable/></w:compat>' }))
  expect([await height(v, '0'), await height(v, '1')]).toEqual([48, 48])
  expect((await pitches(v, '2.0.0.0'))[0]).toBe(24)
  expect(v.errors).toEqual([])
})

test('footnotes are on it, and have that room on their page', async () => {
  const note = '<w:r><w:footnoteReference w:id="1"/></w:r>'
  const notes: DocxParts = {
    files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${p(r('会社'))}${p(r('報告'))}${p(r('会社'))}</w:footnote>`) },
    rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
    types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
  }
  const blob = await files(Array.from({ length: 12 }, (_, i) => p(r('会社の報告') + (i === 1 ? note : ''))).join(''), low(250) + grid(), notes)
  const v = await open(blob)
  const body = (pages: string[][]) => pages.map((page) => page.filter((l) => l.startsWith('会社の報告')).length)
  expect(body(await shown(v))).toEqual(body(await printed(blob)))
  const tops = await v.page.evaluate(() => {
    const zoom = (document.querySelector('.de-page-inner') as unknown as { currentCSSZoom?: number }).currentCSSZoom ?? 1
    return [...document.querySelectorAll('.de-pages .de-page-note .de-p')].map((el) => Math.round(el.getBoundingClientRect().height / zoom))
  })
  expect(tops).toEqual([24, 24, 24])
  expect(v.errors).toEqual([])
})

test('a footnote is on the grid of the section that calls it, not on that of the last one', async () => {
  const ids = [1, 2]
  const notes: DocxParts = {
    files: { 'word/footnotes.xml': wordPart('footnotes', ids.map((id) => `<w:footnote w:id="${id}">${p(r('会社'))}${p(r('報告'))}</w:footnote>`).join('')) },
    rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
    types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
  }
  const called = (id: number) => `${r('会社の報告')}<w:r><w:footnoteReference w:id="${id}"/></w:r>`
  const off = `${PAGE}<w:docGrid w:linePitch="360"/>`
  for (const [first, last, want] of [[off, PAGE + grid(), [18, 18, 24, 24]], [PAGE + grid(), off, [24, 24, 18, 18]]] as const) {
    const v = await open(await files(p(called(1), `<w:sectPr>${first}</w:sectPr>`) + p(called(2)), last, notes))
    await v.page.waitForFunction(() => document.querySelectorAll('.de-pages .de-page-note .de-p').length === 4)
    const highs = await v.page.evaluate(() => {
      const zoom = (document.querySelector('.de-page-inner') as unknown as { currentCSSZoom?: number }).currentCSSZoom ?? 1
      return [...document.querySelectorAll('.de-pages .de-page-note .de-p')].map((el) => Math.round(el.getBoundingClientRect().height / zoom))
    })
    expect(highs).toEqual([...want])
    expect(v.errors).toEqual([])
  }
})

test('the empty foot of a line is that of its highest text, line by line', async () => {
  // (the line with text of 14 pt takes two steps and leaves 11.9 px under it; that of 10.5 pt leaves 2.9)
  const body = Array.from({ length: 4 }, () => p(r('会社'))).join('') + p(`${r('会社')}${r('報告', sz(14))}<w:r><w:br/></w:r>${r('会社')}`, '<w:widowControl w:val="0"/>') + p(r('会社'))
  for (const [h, on] of [[134, [5, 2]], [130, [4, 3]], [167, [6, 1]], [163, [5, 2]]] as const) {
    const blob = await files(body, low(h) + grid())
    expect((await printed(blob)).map((page) => page.length)).toEqual([...on])
    const v = await open(blob)
    expect([h, (await shown(v)).map((page) => page.length)]).toEqual([h, [...on]])
    expect(v.errors).toEqual([])
  }
})

test('the empty foot of a line may be past the foot of the page; a picture that begins a page is on it', async () => {
  // (lines of 24 px with 2.9 px below their text)
  const lines = Array.from({ length: 6 }, () => p(r('会社'))).join('')
  for (const [h, on] of [[118, [5, 1]], [116, [4, 2]]] as const) {
    const blob = await files(lines, low(h) + grid())
    const v = await open(blob)
    expect((await shown(v)).map((page) => page.length)).toEqual([...on])
    expect((await printed(blob)).map((page) => page.length)).toEqual([...on])
  }
  const v = await open(await files(p(r('会社'.repeat(20)) + RULE(30) + r('会社'.repeat(30)), '<w:widowControl w:val="0"/>'), low(50) + grid()))
  const pictures = await v.page.evaluate(() => [...document.querySelectorAll('.de-pages .de-page-inner')].map((page) => page.querySelectorAll('.de-on-grid').length))
  expect(pictures.slice(0, 2)).toEqual([0, 1])
  expect(v.errors).toEqual([])
})

/** a paragraph `w` px wide */
const narrow = (text: string, w: number, rPr = '') => p(r(text, rPr), `<w:ind w:right="${8504 - w * 15}"/>`)

test('lines end between Korean words, not before a bracket in one; beside Chinese or Japanese ones too, which end anywhere', async () => {
  const body = narrow('우리 회사는 내년도', 100, KOREAN) + narrow('우리 사용량은(약간)', 110, KOREAN) + narrow('会社の報告会社の報告 회사는사용량', 100) + narrow('会社会社会社エー社', 100)
  const want = ['우리회사는', '내년도', '우리', '사용량은(약간)', '会社の報告会社', 'の報告', '회사는사용량', '会社会社会社エ', 'ー社']
  for (const strict of [false, true]) {
    const blob = await files(body, PAGE, strict ? { settings: '<w:strictFirstAndLastChars/>' } : {})
    const lines = strict ? [...want.slice(0, 7), '会社会社会社', 'エー社'] : want
    expect(await printed(blob)).toEqual([lines])
    const v = await open(blob)
    expect(await shown(v)).toEqual([lines])
    expect(v.errors).toEqual([])
  }
})

describe('a gap between East Asian and other text', () => {
  const TEXT = '会社abc会社12会社'
  const inText = () => {
    const s = getSelection()!
    const pa = (s.anchorNode!.nodeType === 1 ? (s.anchorNode as Element) : s.anchorNode!.parentElement!).closest('[data-pa]')!
    const range = document.createRange()
    range.setStart(pa, 0)
    range.setEnd(s.focusNode!, s.focusOffset)
    return range.toString().length
  }

  test('stands there, and is no character: for the caret, a search, the clipboard and the saved file', async () => {
    const v = await open(await files(p(r(TEXT)) + p(r(TEXT), '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>'), PAGE), { onSave: true })
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    const widths = await v.page.evaluate(() => {
      const zoom = (document.querySelector('.de-page-inner') as unknown as { currentCSSZoom?: number }).currentCSSZoom ?? 1
      return ['0', '1'].map((pa) => {
        const range = document.createRange()
        const walk = document.createTreeWalker(document.querySelector(`.de-pages [data-pa="${pa}"]`)!, NodeFilter.SHOW_TEXT)
        const xs: number[][] = []
        for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null)
          for (let i = 0; i < n.length; i++) {
            range.setStart(n, i)
            range.setEnd(n, i + 1)
            const b = range.getBoundingClientRect()
            xs.push([b.left / zoom, b.right / zoom])
          }
        return xs.slice(1).map(([left], i) => Math.round((left - xs[i][1]) * 10) / 10 + 0)
      })
    })
    // (a quarter of 14 px)
    expect(widths).toEqual([[0, 3.5, 0, 0, 3.5, 0, 3.5, 0, 3.5, 0], Array(10).fill(0)])
    expect(await v.page.locator('.de-pages [data-pa="0"]').evaluate((el) => el.textContent)).toBe(TEXT)

    // the caret goes on by one character with each press
    await v.selectText('会社', 'start')
    for (let i = 1; i <= TEXT.length; i++) {
      await v.page.keyboard.press('ArrowRight')
      expect(await v.page.evaluate(inText)).toBe(i)
    }
    await v.page.keyboard.press('Shift+Home')
    await v.page.keyboard.press('ControlOrMeta+c')
    expect(await v.page.evaluate(() => navigator.clipboard.readText())).toBe(TEXT)

    // typed at a gap, on either side of it
    await v.page.keyboard.press('Home')
    for (let i = 0; i < 2; i++) await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.type('x')
    expect(await v.page.locator('.de-pages [data-pa="0"]').evaluate((el) => el.textContent)).toBe('会社xabc会社12会社')

    await v.page.keyboard.press('ControlOrMeta+f')
    await v.page.locator('.de-find input[aria-label="Find"]').fill('社xa')
    await v.page.waitForTimeout(300)
    const marked = await v.page.evaluate(() => [...((CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get('de-find-cur') ?? [])].map((r) => r.toString()).join(''))
    expect(marked).toBe('社xa')

    const saved = await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes])))
    const xml = await saved.text('word/document.xml')
    expect([...xml.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([x]) => [...x.matchAll(/<w:t[^>]*>([^<]*)/g)].map((m) => m[1]).join(''))).toEqual(['会社xabc会社12会社', TEXT])
    expect(v.errors).toEqual([])
  })

  test('is not there at the top of a page', async () => {
    const v = await open(await files(p(r('会社会社会社会社会社abc'), `<w:widowControl w:val="0"/><w:ind w:right="${8504 - 2110}"/>`), low(20)))
    expect(await shown(v)).toEqual([['会社会社会社会社会社'], ['abc']])
    const left = await v.page.evaluate(() => {
      const p = [...document.querySelectorAll('.de-pages .de-p')].pop()!
      const range = document.createRange()
      range.selectNodeContents(document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode()!)
      return Math.round((range.getBoundingClientRect().left - p.getBoundingClientRect().left) * 10) / 10
    })
    expect(left).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('takes no room where a line ends at it, and the End key stays on the line', async () => {
    // (10 characters of 14 px: 105 pt, and the gap after them has no room)
    const v = await open(await files(p(r('会社会社会社会社会社abc')), PAGE.replace('w:right="1701"', `w:right="${11906 - 1701 - 2110}"`)))
    expect(await shown(v)).toEqual([['会社会社会社会社会社', 'abc']])
    const left = await v.page.evaluate(() => {
      const el = [...document.querySelectorAll('.de-autospace')].pop()!
      const range = document.createRange()
      range.selectNodeContents(el)
      const page = document.querySelector('.de-pages [data-pa="0"]')!.getBoundingClientRect()
      return Math.round((range.getBoundingClientRect().left - page.left) * 10) / 10
    })
    expect(left).toBe(0)
    await v.selectText('会社', 'start')
    await v.page.keyboard.press('End')
    expect(await v.page.evaluate(inText)).toBe(10)
    expect(v.errors).toEqual([])
  })
})
