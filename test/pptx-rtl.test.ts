/** Right-to-left paragraphs and tables of a slide in its PDF: order, sides, bullets, tabs, columns (#648, #211) */
import { describe, expect, test } from 'bun:test'
import { multiply } from '../src/core/draw/path'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { buildFont } from './font-tables'
import { buildDeck } from './pptx-delete-deck'

/** ASCII and the Hebrew letters, each half an em wide */
const codes = [...Array.from({ length: 95 }, (_, i) => 0x20 + i), 0x2022, ...Array.from({ length: 27 }, (_, i) => 0x5d0 + i)]
const FONT = buildFont({ advances: [500, ...codes.map(() => 500)], chars: codes.map((c, i) => [c, i + 1] as [number, number]).sort((a, b) => a[0] - b[0]) })

/** 800 × 400 px, no insets */
const WIDE = 800
const shape = (paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="7620000" cy="3810000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>${paras}</p:txBody></p:sp>`
const para = (text: string, pPr = '') => `<a:p>${pPr}<a:r><a:rPr lang="he-IL" sz="1500"><a:latin typeface="Body"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`
/** (as PowerPoint writes it: the deck's default text style says left, so the side is named too) */
const RTL = '<a:pPr rtl="1" algn="r"/>'

async function draw(els: string) {
  const engine = new Engine(() => {})
  await engine.open(await buildDeck({ els: [[2, els]], rels: [], parts: {}, types: {} }), {})
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const page = await slidePage(model, { fonts: new FontBook([{ family: 'Body', src: FONT }]), part: async () => null })
  const glyphs: { ch: string; x: number; y: number }[] = []
  const paths: number[][] = []
  const walk = (items: DrawItem[], m: Matrix) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, it.transform ? multiply(it.transform, m) : m)
      else if (it.t === 'path') paths.push(it.d.flatMap((s) => ('x' in s ? [m[0] * s.x + m[4]] : [])))
      else if (it.t === 'text') {
        let x = it.x
        it.glyphs.forEach((_, i) => {
          if (it.text[it.clusters[i]] !== ' ') glyphs.push({ ch: it.text[it.clusters[i]], x: m[0] * x + m[4], y: Math.round(m[3] * it.y + m[5]) })
          x += it.advances[i]
        })
      }
    }
  }
  walk(page.items, [1, 0, 0, 1, 0, 0])
  const rows = [...new Set(glyphs.map((g) => g.y))].sort((a, b) => a - b)
  const lines = rows.map((y) => {
    const list = glyphs.filter((g) => g.y === y).sort((a, b) => a.x - b.x)
    return { text: list.map((g) => g.ch).join(''), left: list[0].x, right: list.at(-1)!.x + 10, at: (ch: string) => list.find((g) => g.ch === ch)!.x }
  })
  return { lines, model, paths }
}

describe('a right-to-left paragraph of a slide', () => {
  test('begins at the right, its words from there, numbers and Latin words in their order', async () => {
    const { lines } = await draw(shape(para('שלום abc 12.', RTL) + para('שלום abc 12.')))
    expect(lines[0].text).toBe('.abc12םולש')
    expect(lines[0].right).toBeCloseTo(WIDE, 0)
    // (a left-to-right one: its Hebrew word turned in place)
    expect(lines[1].text).toBe('םולשabc12.')
    expect(lines[1].left).toBeCloseTo(0, 0)
  })

  test('an alignment left or right is that side; the margin and the hanging indent are from the right, the bullet there', async () => {
    const { lines } = await draw(shape(para('אבג', '<a:pPr rtl="1" algn="l"/>') + para('אבג', '<a:pPr rtl="1" algn="r" marL="381000" indent="-190500"><a:buChar char="•"/></a:pPr>')))
    expect(lines[0].left).toBeCloseTo(0, 0)
    expect(lines[1].text).toBe('גבא•')
    // the text ends 40 px from the right, the bullet's hanging indent beyond it is 20 px
    expect(lines[1].at('•') + 10).toBeCloseTo(WIDE - 20, 0)
    expect(lines[1].at('א') + 10).toBeCloseTo(WIDE - 40, 0)
  })

  test('an alignment the paragraph inherits stays the side it names', async () => {
    const { lines } = await draw(shape(para('שלום abc', '<a:pPr rtl="1"/>')))
    expect(lines[0].text).toBe('abcםולש')
    expect(lines[0].left).toBeCloseTo(0, 0)
  })

  test('tab stops are counted from the right; wrapped lines begin there too', async () => {
    const tab = '<a:pPr rtl="1" algn="r"><a:tabLst><a:tab pos="952500" algn="l"/></a:tabLst></a:pPr>'
    const { lines } = await draw(shape(para('א\tב', tab) + para(Array(40).fill('אבגד').join(' '), RTL)))
    expect(lines[0].at('א')).toBeCloseTo(WIDE - 10, 0)
    expect(lines[0].at('ב')).toBeCloseTo(WIDE - 100 - 10, 0)
    expect(lines.length).toBeGreaterThan(2)
    for (const l of lines.slice(1)) expect(l.right).toBeCloseTo(WIDE, 0)
  })
})

describe('a bullet or number is where the viewer has it: with its line, at the start of its hanging indent', () => {
  // every glyph is 10 px wide; the hanging indent is 40 px
  const item = (algn: string, rtl = 0, mark = '<a:buChar char="•"/>', hang = ' marL="381000" indent="-381000"') => `<a:pPr algn="${algn}" rtl="${rtl}"${hang}>${mark}</a:pPr>`
  /** the left of the mark's first glyph, and of the text's leftmost, in each of the paragraphs */
  const places = async (text: string, ...items: string[]) => (await draw(shape(items.map((x) => para(text, x)).join('')))).lines.map((l) => [l.at(/•/.test(l.text) ? '•' : '1'), Math.min(...[...text].filter((c) => c !== ' ').map((c) => l.at(c)))].map(Math.round))

  test('left to right', async () => {
    expect(await places('abc', item('l'), item('ctr'), item('r'), item('just'))).toEqual([[0, 40], [365, 405], [730, 770], [0, 40]])
  })
  test('right to left', async () => {
    expect(await places('אבג', item('l', 1), item('ctr', 1), item('r', 1), item('just', 1))).toEqual([[60, 0], [425, 365], [790, 730], [790, 730]])
  })
  test('a number, one wider than its indent, and a bullet without one', async () => {
    const num = '<a:buAutoNum type="arabicPeriod"/>'
    expect(await places('abc', item('ctr', 0, num))).toEqual([[365, 405]])
    expect(await places('abc', item('r', 0, num))).toEqual([[730, 770]])
    // (20 px of number in an indent of 10)
    expect(await places('abc', item('r', 0, num, ' marL="95250" indent="-95250"'))).toEqual([[750, 770]])
    // (the text right behind it, as PowerPoint has it)
    expect(await places('abc', item('ctr', 0, undefined, ''), item('r', 0, undefined, ''))).toEqual([[380, 390], [760, 770]])
  })
  test('of lines that wrap it goes with the first', async () => {
    const words = Array(12).fill('abcdefghi').join(' ')
    // (seven words of 9 letters and their spaces are 690 px of the 760)
    for (const [algn, mark, text] of [['ctr', 35, 75], ['r', 70, 110], ['just', 0, 40]] as const) {
      const { lines } = await draw(shape(para(words, item(algn))))
      expect(lines.length).toBe(2)
      expect([lines[0].at('•'), lines[0].at('a')].map(Math.round)).toEqual([mark, text])
    }
  })
})

describe('a right-to-left table of a slide', () => {
  const cell = (text: string, tcPr = '') => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para(text, RTL)}</a:txBody><a:tcPr marL="0" marR="0">${tcPr}</a:tcPr></a:tc>`
  const table = (attrs: string, cells: string) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="t"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2857500" cy="381000"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr${attrs}/><a:tblGrid><a:gridCol w="952500"/><a:gridCol w="1905000"/></a:tblGrid><a:tr h="381000">${cells}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  const line = '<a:lnL w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:lnL>'

  test('has its first column at the right, and the left of a cell there too', async () => {
    const { lines, model, paths } = await draw(table(' rtl="1"', cell('א', line) + cell('ב')))
    // columns of 100 and 200 px: the first from 200 to 300, the second from 0 to 200
    expect(lines[0].at('א')).toBeCloseTo(290, 0)
    expect(lines[0].at('ב')).toBeCloseTo(190, 0)
    expect(paths.filter((p) => p.length === 2 && p[0] === p[1]).map((p) => Math.round(p[0]))).toContain(300)
    const el = model.els.find((e) => e.t === 'table')
    expect(el?.t === 'table' && el.rtl).toBe(true)
  })

  test('the diagonal line of a cell is mirrored with it', async () => {
    const falling = '<a:lnTlToBr w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:lnTlToBr>'
    const drawn = async (attrs: string) => {
      const { model } = await draw(table(attrs, cell('א', falling) + cell('ב')))
      const el = model.els.find((e) => e.t === 'table')
      const first = el?.t === 'table' ? el.rows[0].cells[0] : undefined
      return [!!first?.tlbr, !!first?.bltr]
    }
    expect(await drawn('')).toEqual([true, false])
    expect(await drawn(' rtl="1"')).toEqual([false, true])
  })

  test('one that is not has it at the left', async () => {
    const { lines } = await draw(table('', cell('א') + cell('ב')))
    expect(lines[0].at('א')).toBeCloseTo(90, 0)
    expect(lines[0].at('ב')).toBeCloseTo(290, 0)
  })
})
