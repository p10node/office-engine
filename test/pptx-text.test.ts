/**
 * The text of a slide: tab stops (#262), equations (#263), and letter spacing, capitals, underlines, bullet sizes,
 * symbol characters, centred and turned text, compound lines and the table styles PowerPoint has built in (#267).
 */
import { said } from './_gradient'
import { describe, expect, test } from 'bun:test'
import { strFromU8, strToU8, unzipSync, unzlibSync, zipSync } from 'fflate'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { pageToSvg } from '../src/core/draw/svg'
import { writePdf } from '../src/core/pdf/writer'
import { png } from '../src/core/pptx/shadow'
import { multiply } from '../src/core/draw/path'
import { FontBook } from '../src/core/font/book'
import { stdWidth } from '../src/core/draw/stdfont'
import type { MNode } from '../src/core/math/tex'
import { slidePage } from '../src/core/pptx/draw'
import { frameOfText } from '../src/core/pptx/textframe'
import type { SlideEl, SlideModel, TextBody, TRun } from '../src/core/pptx/types'
import { buildFont } from './font-tables'
import { symbolShown, symbolToUnicode } from '../src/core/symbol'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { unzipBlob } from './package-closed'
import { buildDeck, frame } from './pptx-delete-deck'

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

const XFRM = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="7620000" cy="3810000"/></a:xfrm>'
const shape = (paras: string, { body = '', lst = '', ln = '', id = 2 } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln}</p:spPr>` +
  `<p:txBody><a:bodyPr${body}/><a:lstStyle>${lst}</a:lstStyle>${paras}</p:txBody></p:sp>`
const run = (text: string, attrs = '', kids = '') => `<a:r><a:rPr lang="en-US"${attrs}>${kids}</a:rPr><a:t>${text}</a:t></a:r>`
const para = (runs: string, pPr = '') => `<a:p>${pPr}${runs}</a:p>`
const stops = (...t: [number, string?][]) => `<a:tabLst>${t.map(([pos, a]) => `<a:tab pos="${pos}"${a ? ` algn="${a}"` : ''}/>`).join('')}</a:tabLst>`

async function open(els: string | Blob) {
  const file = els instanceof Blob ? els : await buildDeck({ els: [[2, els]], rels: [], parts: {}, types: {} })
  const engine = new Engine(() => {})
  await engine.open(file, {})
  const client = { call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient
  const slide = () => engine.call('pptx.slide', [0]) as Promise<SlideModel>
  const save = async () => (await engine.call('save', [])) as Blob
  const xml = async () => new TextDecoder().decode((await unzipBlob(await save()))['ppt/slides/slide1.xml'])
  return { engine, client, slide, save, xml }
}
const textOf = (m: SlideModel): TextBody => {
  const el = m.els.find((e) => e.t === 'shape' && e.sid === 2)
  if (el?.t !== 'shape' || !el.text) throw new Error('no text')
  return el.text
}
const read = async (els: string) => textOf(await (await open(els)).slide())
const runsOf = async (runs: string) => (await read(shape(para(runs)))).paras[0].runs

/** the advance of a glyph of the built-in font */
const std = (size: number, code: number) => (stdWidth(code, false) * size) / 1000

/** the drawn text of a slide, each piece where it starts on the page, and the other drawing commands */
async function drawn(els: string, fonts = new FontBook([])) {
  const page = await slidePage(await (await open(els)).slide(), { fonts, part: async () => null })
  const text: { s: string; x: number; y: number; w: number; size: number; m: Matrix }[] = []
  const paths: Extract<DrawItem, { t: 'path' }>[] = []
  const walk = (items: DrawItem[], m: Matrix) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, it.transform ? multiply(it.transform, m) : m)
      else if (it.t === 'path') paths.push(it)
      else if (it.t === 'text') {
        // a tab moves the pen inside one piece of text: each part between tabs is taken on its own
        let x = it.x
        let from = 0
        let i = 0
        // (leading tabs are behind the pen already: the piece starts after them)
        const lead = /^\t*/.exec(it.text)![0].length
        from = lead
        const parts = it.text.slice(lead).split('\t')
        for (const part of parts) {
          const to = from + part.length
          let w = 0
          let gap = 0
          for (; i < it.glyphs.length && it.clusters![i] < to; i++) {
            // (the last glyph before a tab carries the tab's width)
            const last = i + 1 >= it.glyphs.length || it.clusters![i + 1] > to
            const own = last && to < it.text.length ? (std(it.size, it.glyphs[i]) as number) : it.advances[i]
            w += own
            gap += it.advances[i] - own
          }
          if (part) text.push({ s: part, x: m[0] * x + m[2] * it.y + m[4], y: m[1] * x + m[3] * it.y + m[5], w, size: it.size, m })
          x += w + gap
          from = to + 1
        }
      }
    }
  }
  walk(page.items, [1, 0, 0, 1, 0, 0])
  const at = (s: string) => {
    const t = text.find((x) => x.s.trim() === s)
    if (!t) throw new Error(`no ${s} in ${text.map((x) => x.s)}`)
    return t
  }
  return { text, paths, at }
}

/** the left inset of a text box, px */
const L = 9.6

describe('#262: tab stops', () => {
  const COLUMNS = `<a:pPr>${stops([2743200], [5486400, 'r'])}</a:pPr>`

  test('read by position with their alignment, inherited by level, replaced by the nearest list, and clamped', async () => {
    const lst = `<a:lvl1pPr defTabSz="457200">${stops([914400, 'ctr'])}</a:lvl1pPr><a:lvl2pPr>${stops([1828800, 'dec'])}</a:lvl2pPr>`
    const many = stops(...Array.from({ length: 100 }, (_, i): [number] => [(100 - i) * 9525]))
    const t = await read(shape(para(run('a\tb')) + para(run('a\tb'), '<a:pPr lvl="1"/>') + para(run('a'), `<a:pPr>${stops([2743200], [1828800, 'r'])}</a:pPr>`) + para(run('a'), `<a:pPr defTabSz="99999999999">${many}</a:pPr>`), { lst }))
    expect(t.paras.map((p) => [p.tabs?.slice(0, 2), p.tabDef])).toEqual([
      [[{ pos: 96, a: 'center' }], 48],
      // (the spacing this deck's own text style gives: half an inch)
      [[{ pos: 192, a: 'decimal' }], 48],
      // (the default spacing is the level's still)
      [[{ pos: 192, a: 'right' }, { pos: 288, a: 'left' }], 48],
      [[{ pos: 69, a: 'left' }, { pos: 70, a: 'left' }], 5376],
    ])
    expect(t.paras[3].tabs).toHaveLength(32)
  })

  test('the PDF puts the text after each tab at its stop, left and right', async () => {
    const d = await drawn(shape(para(run('Name\tQty\tPrice'), COLUMNS) + para(run('Apple\t12\t3.50'), COLUMNS)))
    for (const s of ['Qty', '12']) expect(d.at(s).x).toBeCloseTo(L + 288, 1)
    for (const s of ['Price', '3.50']) expect(d.at(s).x + d.at(s).w).toBeCloseTo(L + 576, 1)
  })

  test('centred and decimal stops, several runs between two tabs, a hanging indent, and the default stops', async () => {
    const d = await drawn(
      shape(
        para(run('\t') + run('ce') + run('nt', ' b="1"') + run('\tz'), `<a:pPr defTabSz="914400">${stops([1905000, 'ctr'])}</a:pPr>`) +
          para(run('\t12.5\tq'), `<a:pPr defTabSz="952500">${stops([1905000, 'dec'])}</a:pPr>`) +
          para(run('•\tat\tnext'), '<a:pPr marL="476250" indent="-476250" defTabSz="914400"/>'),
      ),
    )
    const [ce, nt] = [d.at('ce'), d.at('nt')]
    expect((ce.x + nt.x + nt.w) / 2).toBeCloseTo(L + 200, 1)
    // past the last stop: the next of the default ones, counted from the text margin
    expect(d.at('z').x).toBeCloseTo(L + 288, 1)
    // the decimal point stands on the stop
    const n = d.at('12.5')
    expect(n.x).toBeLessThan(L + 200)
    expect(n.x + n.w).toBeGreaterThan(L + 200)
    expect(d.at('at').x).toBeCloseTo(L + 50, 1)
    expect(d.at('next').x).toBeCloseTo(L + 96, 1)
  })

  test('the stops stay where they are when the text shrinks to fit, and in a table cell', async () => {
    const lines = Array.from({ length: 30 }, () => para(run('a\tb', ' sz="2400"'), COLUMNS)).join('')
    const d = await drawn(shape(lines, { body: '><a:normAutofit/></a:bodyPr><a:bodyPr' }).replace('><a:normAutofit/></a:bodyPr><a:bodyPr/>', '><a:normAutofit/></a:bodyPr>'))
    expect(d.at('b').size).toBeLessThan(32)
    expect(d.at('b').x).toBeCloseTo(L + 288, 1)
    const cell = `<a:tc><a:txBody><a:bodyPr/>${para(run('a\tb'), COLUMNS)}</a:txBody><a:tcPr/></a:tc>`
    const table = frame(2, 'http://schemas.openxmlformats.org/drawingml/2006/table', `<a:tbl><a:tblGrid><a:gridCol w="5715000"/></a:tblGrid><a:tr h="370840">${cell}</a:tr></a:tbl>`)
    const t = await drawn(table)
    expect(t.at('b').x - t.at('a').x).toBeCloseTo(288, 1)
  })
})

describe('the text of a table cell in the PDF (#835)', () => {
  const cell = (t: string, tcPr = '', attrs = '') => `<a:tc${attrs}><a:txBody><a:bodyPr/>${para(run(t))}</a:txBody><a:tcPr${tcPr}/></a:tc>`
  const row = (h: number, ...cells: string[]) => `<a:tr h="${h * 9525}">${cells.join('')}</a:tr>`
  const table = (...rows: string[]) => frame(2, 'http://schemas.openxmlformats.org/drawingml/2006/table', `<a:tbl><a:tblGrid>${'<a:gridCol w="1905000"/>'.repeat(3)}</a:tblGrid>${rows.join('')}</a:tbl>`)

  test('is at the top, in the middle or at the bottom of the cell, inside its margins', async () => {
    const t = await drawn(table(row(200, cell('top'), cell('mid', ' anchor="ctr"'), cell('low', ' anchor="b"'))))
    const [top, mid, low] = ['top', 'mid', 'low'].map((s) => t.at(s).y)
    expect(low - mid).toBeCloseTo(mid - top, 1)
    // (as far from the lower margin as the first is from the upper one)
    const m = await drawn(table(row(200, cell('top', ' marT="0" marB="0"'), cell('mid', ' anchor="ctr" marT="381000" marB="0"'), cell('low', ' anchor="b" marT="0" marB="381000"'))))
    expect(m.at('mid').y - m.at('top').y).toBeCloseTo((low - top + 9.6) / 2 + 20, 1)
    expect(m.at('low').y - m.at('top').y).toBeCloseTo(low - top + 9.6 - 40, 1)
  })

  test('goes by the height the row has: grown to its tallest text, and of all the rows a cell is merged over', async () => {
    const tall = cell('one').replace('</a:txBody>', `${para(run('two'))}${para(run('three'))}</a:txBody>`)
    const t = await drawn(table(row(10, tall, cell('mid', ' anchor="ctr"'), cell('low', ' anchor="b"'))))
    expect(t.at('mid').y).toBeCloseTo(t.at('two').y, 1)
    expect(t.at('low').y).toBeCloseTo(t.at('three').y, 1)
    const over = (h: number) => drawn(table(row(h, cell('mid', ' anchor="ctr"', ' rowSpan="2"'), cell('a', ' anchor="ctr"'), cell('')), row(h, cell('', '', ' vMerge="1"'), cell('b', ' anchor="ctr"'), cell(''))))
    const m = await over(100)
    expect(m.at('mid').y).toBeCloseTo((m.at('a').y + m.at('b').y) / 2, 1)
  })

  test('taller than the rows it is merged over: it starts at their top', async () => {
    const lines = cell('first', ' anchor="b"', ' rowSpan="2"').replace('</a:txBody>', `${para(run('x')).repeat(9)}</a:txBody>`)
    const t = await drawn(table(row(50, lines, cell('top'), cell('')), row(50, cell('', '', ' vMerge="1"'), cell('b'), cell(''))))
    expect(t.at('first').y).toBeCloseTo(t.at('top').y, 1)
  })
})

const mr = (t: string, sty = '') => `<m:r>${sty ? `<m:rPr><m:sty m:val="${sty}"/></m:rPr>` : ''}<a:rPr lang="en-US" sz="2800"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Cambria Math"/></a:rPr><m:t>${t}</m:t></m:r>`
const equation = (body: string, para_ = false) =>
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:a14="${A14}" Requires="a14"><a14:m>${para_ ? `<m:oMathPara xmlns:m="${M}"><m:oMath>${body}</m:oMath></m:oMathPara>` : `<m:oMath xmlns:m="${M}">${body}</m:oMath>`}</a14:m></mc:Choice><mc:Fallback><a:r><a:t>picture</a:t></a:r></mc:Fallback></mc:AlternateContent>`
const E_MC2 = `${mr('E')}${mr('=')}${mr('m')}<m:sSup><m:e>${mr('c')}</m:e><m:sup>${mr('2')}</m:sup></m:sSup>`
/** a MathML tree written out, to compare */
const ml = (n: MNode): string => `<${n.t}${Object.entries(n.a ?? {}).map(([k, v]) => ` ${k}="${v}"`).join('')}>${n.x ?? n.k?.map(ml).join('') ?? ''}</${n.t}>`

describe('#263: equations are typeset', () => {
  test('an equation is MathML, in the size and color of its own run, its linear text beside it', async () => {
    for (const alone of [false, true]) {
      const [, eq] = await runsOf(run('Equation: ') + equation(E_MC2, alone))
      expect(eq).toMatchObject({ fld: true, text: 'E=mc²', sz: 28, color: '#ff0000' })
      expect(ml(eq.math!)).toBe(`<math${alone ? ' displaystyle="true"' : ''}><mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup></math>`)
    }
  })

  test('the structures of Office Math', async () => {
    const e = (t: string) => `<m:e>${mr(t)}</m:e>`
    const cases: [string, string][] = [
      [`<m:f><m:num>${mr('1')}</m:num><m:den>${mr('x')}</m:den></m:f>`, '<mfrac><mn>1</mn><mi>x</mi></mfrac>'],
      [`<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>${e('x')}</m:rad>`, '<msqrt><mi>x</mi></msqrt>'],
      [`<m:rad><m:deg>${mr('3')}</m:deg>${e('x')}</m:rad>`, '<mroot><mi>x</mi><mn>3</mn></mroot>'],
      [`<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr><m:sub>${mr('i')}</m:sub><m:sup>${mr('n')}</m:sup>${e('i')}</m:nary>`, '<mrow><munderover><mo largeop="true">∑</mo><mi>i</mi><mi>n</mi></munderover><mi>i</mi></mrow>'],
      [`<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr>${e('a')}${e('b')}</m:d>`, '<mrow><mo fence="true" stretchy="true">[</mo><mi>a</mi><mo separator="true">|</mo><mi>b</mi><mo fence="true" stretchy="true">]</mo></mrow>'],
      [`<m:func><m:fName>${mr('sin', 'p')}</m:fName>${e('x')}</m:func>`, '<mrow><mi mathvariant="normal">sin</mi><mo>\u2061</mo><mi>x</mi></mrow>'],
      [`<m:m><m:mr>${e('1')}${e('2')}</m:mr></m:m>`, '<mtable><mtr><mtd><mn>1</mn></mtd><mtd><mn>2</mn></mtd></mtr></mtable>'],
      [`<m:acc><m:accPr><m:chr m:val="\u20d7"/></m:accPr>${e('v')}</m:acc>`, '<mover accent="true"><mi>v</mi><mo>→</mo></mover>'],
      [mr('&lt;img&gt;'), '<mo><</mo><mi>i</mi><mi>m</mi><mi>g</mi><mo>></mo>'],
    ]
    for (const [omml, want] of cases) expect(ml((await runsOf(equation(omml)))[0].math!)).toBe(`<math>${want}</math>`)
  })
})

describe('#263: alignment marks, alphabets, boxes and limits', () => {
  const r = (t: string, pr = '') => `<m:r>${pr ? `<m:rPr>${pr}</m:rPr>` : ''}<m:t>${t}</m:t></m:r>`
  const sty = (v: string) => `<m:sty m:val="${v}"/>`
  const scr = (v: string) => `<m:scr m:val="${v}"/>`
  const drawnAs = async (omml: string) => ml((await runsOf(equation(omml)))[0].math!).slice('<math>'.length, -'</math>'.length).replace(/ class="tex-[^"]*"/g, '') // (the classes beside the styles: math.test.ts)

  test('the rows of an equation array are split at "&", right and left in turn', async () => {
    const got = await drawnAs(`<m:eqArr><m:e>${r('a&amp;=b')}</m:e><m:e>${r('&amp;=d&amp;e&amp;=f')}</m:e></m:eqArr>`)
    expect(got).not.toContain('&')
    expect(got).toStartWith('<mtable columnalign="right left right left" columnspacing="0em 2em">')
    expect(got.match(/<mtd columnalign="right"/g)).toHaveLength(4)
    // (the sides and the room between pairs are CSS too: Chromium reads no `columnalign`)
    expect(got).toContain('<mtr><mtd columnalign="right" style="text-align:right;padding-left:0;padding-right:0"><mi>a</mi></mtd><mtd columnalign="left" style="text-align:left;padding-left:0;padding-right:0"><mrow><mo>=</mo><mi>b</mi></mrow></mtd>')
    // without a mark it is one column, and a literal "&" is a character
    expect(await drawnAs(`<m:eqArr><m:e>${r('a')}</m:e></m:eqArr>`)).toBe('<mtable><mtr><mtd><mi>a</mi></mtd></mtr></mtable>')
    expect(await drawnAs(r('&amp;', '<m:lit/>'))).toContain('&')
  })

  test('bold and other alphabets are their own characters, a box is drawn, and limits stand by their operator', async () => {
    expect(await drawnAs(r('v', sty('b')) + r('x', sty('bi')))).toBe('<mi>𝐯</mi><mi>𝒙</mi>')
    expect(await drawnAs(r('R', scr('double-struck')) + r('B', scr('script')) + r('g', scr('fraktur')) + r('1', sty('b')))).toBe('<mi>ℝ</mi><mi>ℬ</mi><mi>𝔤</mi><mn>𝟏</mn>')
    expect(await drawnAs(`<m:borderBox><m:e>${r('b')}</m:e></m:borderBox>`)).toBe('<mrow style="border:0.06em solid;padding:0.15em"><mi>b</mi></mrow>')
    expect(await drawnAs(`<m:borderBox><m:borderBoxPr><m:hideTop m:val="1"/><m:hideLeft m:val="1"/><m:hideRight m:val="1"/></m:borderBoxPr><m:e>${r('b')}</m:e></m:borderBox>`)).toBe('<mrow style="border-bottom:0.06em solid;padding-bottom:0.15em"><mi>b</mi></mrow>')
    const nary = (chr: string, loc = '') => `<m:nary><m:naryPr><m:chr m:val="${chr}"/>${loc ? `<m:limLoc m:val="${loc}"/>` : ''}</m:naryPr><m:sub>${r('0')}</m:sub><m:sup>${r('1')}</m:sup><m:e>${r('x')}</m:e></m:nary>`
    expect(await drawnAs(nary('∫'))).toContain('<msubsup>')
    expect(await drawnAs(nary('∮'))).toContain('<msubsup>')
    expect(await drawnAs(nary('∑'))).toContain('<munderover>')
    expect(await drawnAs(nary('∫', 'undOvr'))).toContain('<munderover>')
    expect(await drawnAs(nary('∑', 'subSup'))).toContain('<msubsup>')
  })
})

describe('#267: smaller properties of text and lines', () => {
  const list = (attrs: string, kids = '') => `<a:lvl1pPr><a:defRPr${attrs}>${kids}</a:defRPr></a:lvl1pPr>`
  const looks = (r: TRun) => ({ spc: r.spc, caps: r.caps, smallCaps: r.smallCaps, u: r.u, uStyle: r.uStyle, sym: r.sym })

  test('spacing, capitals, underline kinds and symbol fonts, inherited and overridden alike', async () => {
    const lst = list(' spc="600" cap="small" u="wavy"', '<a:sym typeface="Wingdings"/>')
    const t = await read(shape(para(run('a') + run('b', ' spc="0" cap="none" u="none"') + run('c', ' spc="-999999" cap="all" u="sng"')), { lst }))
    expect(t.paras[0].runs.map(looks)).toEqual([
      { spc: 6, caps: false, smallCaps: true, u: true, uStyle: 'wavy', sym: 'Wingdings' },
      { spc: undefined, caps: false, smallCaps: undefined, u: false, uStyle: undefined, sym: 'Wingdings' },
      { spc: -4000, caps: true, smallCaps: undefined, u: true, uStyle: undefined, sym: 'Wingdings' },
    ])
  })

  test('private-use characters show as their Unicode picture, the model keeps them', async () => {
    const [sym, latin, plain] = await runsOf(run('\uf0e0\uf0fc', '', '<a:sym typeface="Wingdings"/>') + run('\uf0b7', '', '<a:latin typeface="Symbol"/>') + run('\uf0e0'))
    expect([sym.text, sym.sym, latin.sym, plain.sym]).toEqual(['\uf0e0\uf0fc', 'Wingdings', 'Symbol', undefined])
    expect(symbolShown(sym.text, sym.sym!)).toBe('➔✓')
    expect(symbolShown(latin.text, latin.sym!)).toBe('•')
    expect(symbolShown('\uf034\uf050\uf075', 'Webdings')).toBe('►\uf050\uf075')
    expect(symbolShown('\uf050', 'Wingdings 2')).toBe('✓')
    expect(symbolShown('\uf075', 'Wingdings 3')).toBe('►')
    // one UTF-16 unit each: the editor counts the same characters as the file has
    for (const f of ['Symbol', 'Webdings', 'Wingdings', 'Wingdings 2', 'Wingdings 3']) {
      expect(symbolShown(String.fromCharCode(...Array.from({ length: 224 }, (_, i) => 0xf020 + i)), f)).toHaveLength(224)
    }
    // what the converters take stays what it was
    expect(symbolToUnicode('\uf034', 'Webdings')).toBe('\uf034')
    const d = await drawn(shape(para(run('\uf0fc', '', '<a:sym typeface="Wingdings"/>'))))
    expect(d.text.map((x) => x.s)).toEqual(['✓'])
  })

  test('ordinary letters of a run whose own font is Symbol are its Greek letters and signs, in the PDF too (#829)', async () => {
    const own = '<a:latin typeface="Symbol" pitchFamily="18" charset="2"/>'
    const slide = shape(
      para(run('a b £ S p', '', own)) +
        para(run('\uf061 \uf062 \uf0a3 \uf053 \uf070', '', own)) +
        // Greek and signs typed as such stay; `a:sym` over a text font says nothing of its letters
        para(run('α ≤ 10', '', own)) +
        para(run('a \uf061', '', '<a:latin typeface="Body"/><a:sym typeface="Symbol"/>')) +
        para(run('b', '', '<a:latin typeface="Body"/>'), '<a:pPr><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:pPr>') +
        para(run('l x', '', '<a:latin typeface="Wingdings"/>')),
    )
    const t = await read(slide)
    expect(t.paras.map((p) => p.runs[0].symText)).toEqual([true, true, true, undefined, undefined, true])
    // (the model keeps the file's characters)
    expect(t.paras[0].runs[0].text).toBe('a b £ S p')
    expect(t.paras[4].bullet?.text).toBe('▪')
    const d = await drawn(slide)
    expect(d.text.map((x) => x.s).join('|')).toBe('α β ≤ Σ π|α β ≤ Σ π|α ≤ 10|a α|▪|b|● ⌧')
  })

  test('a PDF given the symbol font has its glyphs, of the text and of bullets; else those of a font that shows them', async () => {
    const family = (name: string, chars: string) => ({ family: name, src: buildFont({ family: name, advances: [1000, ...[...chars].map(() => 1000)], chars: [...chars].map((c, i) => [c.codePointAt(0)!, i + 1] as [number, number]) }) })
    const SYM = '<a:sym typeface="Wingdings"/>'
    const slide = shape(para(run('a\uf047\uf0fc\uf020b', '', SYM)) + para(run('b', '', '<a:latin typeface="Body"/>'), '<a:pPr><a:buFont typeface="Wingdings"/><a:buChar char="&#xF048;"/></a:pPr>'))
    const texts = async (...fonts: ReturnType<typeof family>[]) => (await drawn(slide, new FontBook(fonts))).text.map((x) => x.s).join('')
    expect(await texts(family('Wingdings', '\uf047\uf0fc\uf048'))).toBe('a\uf047\uf0fc b\uf048b')
    // (one of them in the file)
    expect(await texts(family('Wingdings', '\uf0fc'), family('Other', '☝☟'))).toBe('a☝\uf0fc b☟b')
    // every code read as Unicode, the font given
    const all = Array.from({ length: 223 }, (_, i) => String.fromCharCode(0xf021 + i)).join('')
    for (const f of ['Symbol', 'Webdings', 'Wingdings', 'Wingdings 2', 'Wingdings 3']) {
      const d = await drawn(shape(para(run(all, '', `<a:sym typeface="${f}"/>`))), new FontBook([family(f, all)]))
      expect([f, d.text.map((x) => x.s).join('')]).toEqual([f, all])
    }
  })

  test('Wingdings pointing hand, cancer and star keep their glyphs', () => {
    // the pointing hand is 0x46, the cancer sign 0x61, the star 0xAC
    expect(symbolShown('\uf046\uf061\uf0ac', 'Wingdings')).toBe('☞♋✶')
    expect(symbolToUnicode('\uf046 \uf0ac \uf061', 'Wingdings')).toBe('☞ ✶ ♋')
  })

  test('the PDF spaces letters, draws small capitals smaller and the underline kinds', async () => {
    const d = await drawn(shape(para(run('abc', ' sz="2000"')) + para(run('abc', ' sz="2000" spc="600"')) + para(run('Ab', ' sz="2000" cap="small"'))))
    const [plain, spaced] = d.text.filter((t) => t.s === 'abc')
    expect(spaced.w - plain.w).toBeCloseTo(3 * 8, 3)
    expect([d.at('A').size, d.at('B').size]).toEqual([(20 * 4) / 3, (15 * 4) / 3].map((v) => expect.closeTo(v, 3)) as unknown as number[])
    // (a line of small capitals is as high as its run)
    expect(d.at('B').y).toBe(d.at('A').y)
    const lines = async (u: string) => (await drawn(shape(para(run('abc', ` u="${u}"`))))).paths.slice(2)
    expect(await lines('sng')).toHaveLength(1)
    expect(await lines('dbl')).toHaveLength(2)
    expect((await lines('wavy'))[0].d.some((s) => s.k === 'C')).toBe(true)
    expect((await lines('dotted'))[0].stroke!.dash).toHaveLength(2)
    expect((await lines('dashHeavy'))[0].stroke!.width).toBeCloseTo(2 * (await lines('dash'))[0].stroke!.width, 3)
  })

  test('a bullet of its own size in points, inherited, and replaced by a nearer one of another kind', async () => {
    const lst = '<a:lvl1pPr><a:buSzPts val="4000"/><a:buChar char="•"/></a:lvl1pPr>'
    const t = await read(shape(para(run('a', ' sz="1000"')) + para(run('a', ' sz="1000"'), '<a:pPr><a:buSzPct val="200000"/></a:pPr>') + para(run('a', ' sz="1000"'), '<a:pPr><a:buSzTx/></a:pPr>'), { lst }))
    expect(t.paras.map((p) => p.bullet!.sz)).toEqual([40, 20, 10])
    const s = await read(shape(para(run('a'), '<a:pPr><a:buFont typeface="Wingdings"/><a:buChar char="&#xF0FC;"/></a:pPr>')))
    expect(s.paras[0].bullet!.text).toBe('✓')
  })

  test('a centred block and turned text', async () => {
    const paras = para(run('a much longer first line')) + para(run('ab'))
    const t = await read(shape(paras, { body: ' anchorCtr="1" rot="5400000"' }))
    expect([t.anchorCtr, t.rot]).toEqual([true, 90])
    const d = await drawn(shape(paras, { body: ' anchorCtr="1"' }))
    const [long, short] = [d.at('a much longer first line'), d.at('ab')]
    // the block in the middle of the 800 px box, its lines still from one left edge
    expect(long.x + long.w / 2).toBeCloseTo(400, 0)
    expect(short.x).toBeCloseTo(long.x, 1)
    const turned = await drawn(shape(paras, { body: ' rot="5400000"' }))
    expect(turned.at('ab').m.slice(0, 2).map((v) => Math.round(v))).toEqual([0, 1])
  })

  test('a double line is two thin ones, a thick and thin pair two of their widths', async () => {
    const line = (cmpd: string) => `<a:ln w="114300"${cmpd ? ` cmpd="${cmpd}"` : ''}><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>`
    const strokes = async (cmpd: string) => (await drawn(shape(para(''), { ln: line(cmpd) }))).paths.filter((p) => p.stroke)
    expect((await strokes('')).map((p) => p.stroke!.width)).toEqual([12])
    expect((await strokes('dbl')).map((p) => [p.stroke!.width, (p.d[0] as { y: number }).y])).toEqual([[4, -4], [4, 4]])
    expect((await strokes('thickThin')).map((p) => p.stroke!.width)).toEqual([expect.closeTo(7.2, 3), expect.closeTo(2.4, 3)])
    expect(await strokes('tri')).toHaveLength(3)
  })

  test('the two table styles with no style are known by their ids', async () => {
    const tc = `<a:tc><a:txBody><a:bodyPr/>${para(run('x'))}</a:txBody><a:tcPr/></a:tc>`
    const table = async (id: string) => {
      const d = await open(frame(2, 'http://schemas.openxmlformats.org/drawingml/2006/table', `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${id}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="952500"/><a:gridCol w="952500"/></a:tblGrid><a:tr h="370840">${tc}${tc}</a:tr></a:tbl>`))
      return ((await d.slide()).els.find((e) => e.t === 'table') as Extract<SlideEl, { t: 'table' }>).rows[0].cells[0]
    }
    const grid = await table('{5940675A-B579-460E-94D1-54222C63F5DA}')
    expect([grid.fill, grid.bl?.c, grid.br?.c, grid.bt?.c, grid.bb?.c]).toEqual([undefined, '#000000', '#000000', '#000000', '#000000'])
    const none = await table('{2D5ABB26-0587-4C30-8999-92F81FD0307C}')
    expect([none.fill, none.bl, none.br, none.bt, none.bb]).toEqual([undefined, undefined, undefined, undefined, undefined])
    // another id the file does not define keeps the look it had
    expect((await table('{00000000-0000-0000-0000-000000000000}')).fill).toBeDefined()
  })
})

describe('editing keeps what the source says and writes nothing inherited', () => {
  const PPR = `<a:pPr defTabSz="457200">${stops([2743200], [5486400, 'r'])}</a:pPr>`
  const RPR = 'lang="en-US" spc="600" cap="small" u="wavy" dirty="0"'
  const SYM = '<a:sym typeface="Wingdings"/>'
  const rich = `<a:p>${PPR}<a:r><a:rPr ${RPR}>${SYM}</a:rPr><a:t>ab\t\uf0fc\tcd</a:t></a:r>${equation(E_MC2)}<a:r><a:rPr lang="en-US"/><a:t> end</a:t></a:r></a:p>`
  const lst = '<a:lvl1pPr algn="l"><a:buSzPts val="4000"/><a:defRPr kern="1200" spc="100"/></a:lvl1pPr>'

  async function editor() {
    const d = await open(shape(rich, { lst, body: ' anchorCtr="1" rot="60000"' }))
    const e = new PptxEditor(d.client)
    e.begin(0, 2, textOf(await d.slide()))
    const at = (p: number, o: number, p2 = p, o2 = o): Sel => ({ a: { pa: String(p), o }, f: { pa: String(p2), o: o2 } })
    const set = (s: Sel) => (e.input.lastSel = s)
    const paras = async () => {
      await e.flush()
      return (await d.xml()).match(/<a:p>[\s\S]*?<\/a:p>/g)!
    }
    return { d, e, at, set, paras }
  }
  /** nothing the list style gives is written on a run or a paragraph */
  const clean = (paras: string[]) => {
    for (const p of paras) expect(p).not.toMatch(/spc="100"|kern=|buSz|algn="l"|anchorCtr/)
  }

  test('typing, splitting, joining, undo and redo', async () => {
    const t = await editor()
    const [before] = await t.paras()
    opInsert(t.e, t.set(t.at(0, 1))!, 'X')
    let now = await t.paras()
    expect(now[0]).toBe(before.replace('<a:t>ab\t', '<a:t>aXb\t'))
    clean(now)
    opEnter(t.e, t.set(t.at(0, 4))!)
    now = await t.paras()
    expect(now).toHaveLength(2)
    for (const p of now) expect(p).toContain(PPR)
    expect(now[0]).toContain(`<a:rPr ${RPR}>${SYM}</a:rPr><a:t>aXb\t</a:t>`)
    expect(now[1]).toContain(`<a:rPr ${RPR}>${SYM}</a:rPr><a:t>\uf0fc\tcd</a:t>`)
    expect(now[1]).toContain(equation(E_MC2))
    clean(now)
    opBackspace(t.e, t.set(t.at(1, 0))!)
    now = await t.paras()
    expect(now).toEqual([before.replace('<a:t>ab\t', '<a:t>aXb\t')])
    for (let i = 0; i < 3; i++) t.e.undo()
    expect(await t.paras()).toEqual([before])
    for (let i = 0; i < 3; i++) t.e.redo()
    expect(await t.paras()).toEqual(now)
  })

  test('formatting a word changes that word only, and the level changes only the paragraph', async () => {
    const t = await editor()
    t.set(t.at(0, 0, 0, 2))
    t.e.format({ b: true }, { b: true })
    let [p] = await t.paras()
    expect(p).toContain(`<a:rPr ${RPR} b="1">${SYM}</a:rPr><a:t>ab</a:t>`)
    expect(p).toContain(`<a:rPr ${RPR}>${SYM}</a:rPr><a:t>\t\uf0fc\tcd</a:t>`)
    expect(p).toContain(equation(E_MC2))
    t.set(t.at(0, 1))
    t.e.indentLevel(1)
    ;[p] = await t.paras()
    expect(p).toContain('lvl="1"')
    expect(p).toContain(stops([2743200], [5486400, 'r']))
    expect(p).toContain(equation(E_MC2))
    clean([p])
  })

  test('the underline button on a wavy underline is on; off and on again is a single line, undone to wavy', async () => {
    const t = await editor()
    t.set(t.at(0, 0, 0, 2))
    expect(t.e.state(t.at(0, 0, 0, 2))!.u).toBe(true)
    const shown = () => t.e.text()!.paras[0].runs[0]
    t.e.toggle('u')
    expect((await t.paras())[0]).toContain('u="none"')
    t.set(t.at(0, 0, 0, 2))
    t.e.toggle('u')
    expect(shown()).toMatchObject({ u: true, uStyle: undefined, smallCaps: true, spc: 6, sym: 'Wingdings' })
    expect((await t.paras())[0]).toContain('u="sng" dirty="0">' + SYM + '</a:rPr><a:t>ab</a:t>')
    t.e.undo()
    t.e.undo()
    expect(shown()).toMatchObject({ u: true, uStyle: 'wavy' })
    expect((await t.paras())[0]).toContain(`${RPR}>${SYM}</a:rPr><a:t>ab\t\uf0fc\tcd</a:t>`)
  })

  test('the equation is one thing the caret steps over, and the editor draws it typeset', async () => {
    const t = await editor()
    const eq = () => t.e.text()!.paras[0].runs.find((r) => r.fld)
    expect(eq()!.math!.t).toBe('math')
    // (ab, tab, symbol, tab, cd: seven characters, then the equation)
    opBackspace(t.e, t.set(t.at(0, 8))!)
    expect(eq()).toBeUndefined()
    expect((await t.paras())[0]).not.toContain('a14:m')
    t.e.undo()
    expect((await t.paras())[0]).toContain(equation(E_MC2))
  })
})

describe('outlines, gradients and underline colors of text (#886)', () => {
  const grad = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'
  const red = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
  const lst = `<a:lvl1pPr><a:defRPr><a:ln w="19050">${red}</a:ln><a:noFill/></a:defRPr></a:lvl1pPr>`
  const slide = shape(
    para(
      run('open', '', `<a:ln w="19050">${red}</a:ln><a:noFill/>`) +
        run('grad', '', grad) +
        run('under', ' u="sng"', `<a:uFill>${red}</a:uFill>`) +
        run('line', ' u="sng"', `<a:uLn w="12700">${red}</a:uLn>`) +
        run('text', ' u="sng"', `<a:uFillTx/>`) +
        run('plain'),
    ),
  )

  test('are read, what a run says taking the place of what it inherits', async () => {
    const runs = (await read(slide)).paras[0].runs
    expect(runs.map((r) => [r.line, r.hollow, r.grad && said(r.grad), r.uColor, r.color])).toEqual([
      [{ w: 2, c: '#c00000' }, true, undefined, undefined, '#000000'],
      [undefined, undefined, 'linear-gradient(90deg, #ff0000 0%, #0000ff 100%)', undefined, '#ff0000'],
      [undefined, undefined, undefined, '#c00000', '#000000'],
      [undefined, undefined, undefined, '#c00000', '#000000'],
      [undefined, undefined, undefined, undefined, '#000000'],
      [undefined, undefined, undefined, undefined, '#000000'],
    ])
    const inherited = (await read(shape(para(run('a') + run('b', '', red) + run('c', '', `${grad}<a:uFillTx/>`) + run('d', '', '<a:ln><a:noFill/></a:ln>')), { lst }))).paras[0].runs
    expect(inherited.map((r) => [!!r.line, r.hollow, !!r.grad])).toEqual([
      [true, true, false],
      [true, undefined, false],
      [true, undefined, true],
      [false, true, false],
    ])
  })

  test('are drawn in the PDF', async () => {
    const family = { family: 'Body', src: buildFont({ family: 'Body', advances: [1000, ...[...'abcdefghijklmnopqrstuvwxyz'].map(() => 1000)], chars: [...'abcdefghijklmnopqrstuvwxyz'].map((c, i) => [c.codePointAt(0)!, i + 1] as [number, number]) }) }
    const page = await slidePage(await (await open(slide)).slide(), { fonts: new FontBook([family]), part: async () => null })
    const texts: Extract<DrawItem, { t: 'text' }>[] = []
    const unders: unknown[] = []
    const walk = (items: DrawItem[]) => {
      for (const it of items) {
        if (it.t === 'group') walk(it.items)
        else if (it.t === 'text') texts.push(it)
        else if (it.t === 'path' && it.fill?.t === 'color' && it.fill.color.r === 192) unders.push(it)
      }
    }
    walk(page.items)
    expect(texts[0]).toMatchObject({ text: 'open', fill: { a: 0 }, outline: { width: 2, color: { r: 192 } } })
    expect(texts[1]).toMatchObject({ text: 'grad', paint: { t: 'linear' } })
    expect(unders).toHaveLength(2)
    const pdf = new TextDecoder('latin1').decode(await writePdf([page]))
    // (the page's content is deflated: inflate it)
    const bytes = await writePdf([page])
    const at = (s: string, from: number) => pdf.indexOf(s, from)
    let content = ''
    for (let i = at('stream\n', 0); i >= 0; i = at('stream\n', at('endstream', i) + 9)) {
      try {
        content += new TextDecoder('latin1').decode(unzlibSync(bytes.subarray(i + 7, at('\nendstream', i))))
      } catch {}
    }
    expect(content).toContain('1 Tr')
    // (a font that is not in the file: its letters are filled with the gradient, not a clip for it)
    expect(content).toMatch(/\/Pattern cs \/P\d+ scn\nBT/)
    expect(pageToSvg(page)).toContain('stroke-width="2"')
  })
})

describe('picture bullets (#887)', () => {
  const blip = '<a:buBlip><a:blip r:embed="rIdB"/></a:buBlip>'
  const hung = 'marL="457200" indent="-457200"'
  const rows = (w: number, h: number) => png(w, h, new Uint8Array(h * (1 + w * 4)).fill(255).map((v, i) => (i % (1 + w * 4) ? v : 0)))

  /** the deck, the master's body text bulleted with its own `rIdB`: another picture than the slide's */
  async function deck(shapes: string) {
    const built = await buildDeck({ els: [[2, shapes]], rels: [['rIdB', 'image', '../media/b.png']], parts: {}, types: {} })
    const z = unzipSync(new Uint8Array(await built.arrayBuffer()))
    const master = 'ppt/slideMasters/slideMaster1.xml'
    z[master] = strToU8(strFromU8(z[master]).replace(/(<p:bodyStyle>\s*<a:lvl1pPr[^>]*>.*?)<a:bu(Char|None)[^>]*\/>/s, `$1${blip}`))
    const rels = 'ppt/slideMasters/_rels/slideMaster1.xml.rels'
    z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdB" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/m.png"/></Relationships>'))
    z['ppt/media/b.png'] = (await rows(10, 10)) as Uint8Array<ArrayBuffer>
    z['ppt/media/m.png'] = (await rows(20, 10)) as Uint8Array<ArrayBuffer>
    return { file: new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), parts: z }
  }

  const own = shape(para(run('Picture', ' sz="2800"'), `<a:pPr ${hung}>${blip}</a:pPr>`) + para(run('Text', ' sz="2800"'), `<a:pPr ${hung}><a:buChar char="•"/></a:pPr>`))
  const inherited = `<p:sp><p:nvSpPr><p:cNvPr id="3" name="body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="99"/></p:nvPr></p:nvSpPr><p:spPr>${XFRM}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${para(run('Inherited'))}</p:txBody></p:sp>`

  test('are the picture of the part that names it, and the paragraph is a bulleted one', async () => {
    const m = await (await open((await deck(own + inherited)).file)).slide()
    const paras = m.els.flatMap((e) => (e.t === 'shape' && e.sid && e.text ? e.text.paras : []))
    expect(paras.map((p) => [p.buKind, p.bullet?.text, p.bullet?.img])).toEqual([
      ['bullet', '•', 'ppt/media/b.png'],
      ['bullet', '•', undefined],
      ['bullet', '•', 'ppt/media/m.png'],
    ])
  })

  test('are drawn in the PDF where the bullet is, the text in line with that after a text bullet', async () => {
    const { file, parts } = await deck(own)
    const page = await slidePage(await (await open(file)).slide(), { fonts: new FontBook([]), part: async (n) => parts[n] ?? null })
    const images: Extract<DrawItem, { t: 'image' }>[] = []
    const texts: Extract<DrawItem, { t: 'text' }>[] = []
    const walk = (items: DrawItem[]) => {
      for (const it of items) {
        if (it.t === 'group') walk(it.items)
        else if (it.t === 'image') images.push(it)
        else if (it.t === 'text') texts.push(it)
      }
    }
    walk(page.items)
    const [first, second] = ['Picture', 'Text'].map((s) => texts.find((t) => t.text === s)!)
    expect(first.x).toBeCloseTo(second.x, 5)
    expect(images.length).toBe(1)
    // 0.7 of the text's size high (28 pt), square as its picture is, on the text's baseline
    const h = (0.7 * 28 * 4) / 3
    expect([images[0].w, images[0].h, images[0].x].map(Math.round)).toEqual([h, h, first.x - 48].map(Math.round))
    expect(images[0].y + images[0].h).toBeCloseTo(first.y, 1)
    expect(texts.filter((t) => t.text === '•').length).toBe(1)
  })

  test('go with a centred or right-aligned line, at the start of their hanging indent as the viewer has them', async () => {
    const item = (algn: string) => para(run('Picture', ' sz="2800"'), `<a:pPr algn="${algn}" ${hung}>${blip}</a:pPr>`)
    const { file, parts } = await deck(shape(['l', 'ctr', 'r'].map(item).join('')))
    const page = await slidePage(await (await open(file)).slide(), { fonts: new FontBook([]), part: async (n) => parts[n] ?? null })
    const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? flat(i.items) : [i]))
    const images = flat(page.items).filter((i) => i.t === 'image')
    const texts = flat(page.items).filter((i) => i.t === 'text')
    // the room between the picture and the text: 48 px of indent, less the picture's own width
    const spare = 48 - images[0].w
    expect(texts.map((t, i) => t.x - images[i].x - images[i].w)).toEqual([spare, spare, spare].map((v) => expect.closeTo(v, 3)))
  })
})

describe('auto-numbered lists (#691)', () => {
  const num = (type: string, lvl = 0, attrs = '') => `<a:pPr lvl="${lvl}"><a:buAutoNum type="${type}"${attrs}/></a:pPr>`
  const bullet = (lvl = 0) => `<a:pPr lvl="${lvl}"><a:buChar char="•"/></a:pPr>`
  const numbers = async (...list: string[]) =>
    (await read(shape(list.map((pPr) => para(run('x'), pPr)).join('')))).paras.map((p) => p.bullet?.text)

  test('start again under a new bullet, and with another scheme or start number', async () => {
    const two = [num('arabicPeriod', 1), num('arabicPeriod', 1)]
    expect(await numbers(bullet(), ...two, bullet(), ...two)).toEqual(['•', '1.', '2.', '•', '1.', '2.'])
    expect(await numbers(num('arabicPeriod'), num('arabicPeriod'), num('alphaLcPeriod'), num('alphaLcPeriod'))).toEqual(['1.', '2.', 'a.', 'b.'])
    const five = num('arabicPeriod', 0, ' startAt="5"')
    expect(await numbers(num('arabicPeriod'), num('arabicPeriod'), five, five)).toEqual(['1.', '2.', '5.', '6.'])
    // a bullet deeper down is no end of the list above it, and an empty paragraph with a bullet ends none
    expect(await numbers(num('arabicPeriod'), bullet(1), num('arabicPeriod'))).toEqual(['1.', '•', '2.'])
    const paras = (await read(shape(para(run('a'), num('arabicPeriod')) + para('', bullet()) + para(run('b'), num('arabicPeriod'))))).paras
    expect(paras[2].bullet?.text).toBe('2.')
  })

  test('are written in the digits of their scheme, and in plain ones in a PDF no font serves', async () => {
    const types = ['circleNumDbPlain', 'circleNumWdBlackPlain', 'arabicDbPeriod', 'thaiNumPeriod', 'hindiNumParenR', 'ea1JpnChsDbPeriod', 'ea1ChsPlain']
    expect(await numbers(...types.map((t) => num(t, 0, ' startAt="11"')))).toEqual(['⑪', '❶', '１１．', '๑๑.', '११)', '一一．', '十一'])
    expect(await numbers(num('circleNumDbPlain', 0, ' startAt="21"'), num('ea1ChsPlain', 0, ' startAt="120"'), num('ea1ChsPlain', 0, ' startAt="20"'))).toEqual(['21', '一二○', '二十'])
    const { text } = await drawn(shape(['circleNumDbPlain', 'circleNumWdBlackPlain', 'arabicDbPeriod', 'thaiNumPeriod'].map((t) => para(run('x'), num(t, 0, ' startAt="12"'))).join('')))
    expect(text.map((t) => t.s).filter((s) => s !== 'x')).toEqual(['12', '2', '12.', '12.'])
  })
})

describe('the text rectangle of a shape (#827)', () => {
  const sp = (geom: string, { flip = '', body = '' } = {}) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${flip}><a:off x="0" y="0"/><a:ext cx="3810000" cy="1905000"/></a:xfrm>${geom}</p:spPr>` +
    `<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"${body}/><a:lstStyle/>${para(run('x', ' sz="1500"'))}</p:txBody></p:sp>`
  const prst = (name: string) => `<a:prstGeom prst="${name}"><a:avLst/></a:prstGeom>`
  const custom = (rect: string) => `<a:custGeom><a:avLst/><a:gdLst/>${rect}<a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo></a:path></a:pathLst></a:custGeom>`
  const margins = async (xml: string) => {
    const el = (await (await open(xml)).slide()).els.find((e) => e.t === 'shape' && e.sid === 2) as Extract<SlideEl, { t: 'shape' }>
    return frameOfText(el)?.map(Math.round)
  }

  test('is that of its preset or its own, mirrored with the outline', async () => {
    // (a box 400 × 200; the right triangle keeps its text low on the left)
    expect(await margins(sp(prst('rect')))).toBeUndefined()
    expect(await margins(sp(prst('ellipse')))).toEqual([59, 29, 59, 29])
    expect(await margins(sp(prst('rtTriangle')))).toEqual([33, 117, 167, 17])
    // either flip swaps the sides (a vertical one turns the text round too), both swap them back
    expect(await margins(sp(prst('rtTriangle'), { flip: ' flipH="1"' }))).toEqual([167, 117, 33, 17])
    expect(await margins(sp(prst('rtTriangle'), { flip: ' flipV="1"' }))).toEqual([167, 117, 33, 17])
    expect(await margins(sp(prst('rtTriangle'), { flip: ' flipH="1" flipV="1"' }))).toEqual([33, 117, 167, 17])
    expect(await margins(sp(custom('<a:rect l="381000" t="190500" r="r" b="b"/>')))).toEqual([40, 20, 0, 0])
    // what is no rectangle inside the box is the whole box
    for (const bad of ['<a:rect l="r" t="0" r="0" b="b"/>', '<a:rect l="9999999999" t="0" r="1e308" b="b"/>', '<a:rect l="nonsense" t="t" r="r" b="b"/>', ''])
      expect(await margins(sp(custom(bad)))).toBeUndefined()
  })

  test('is where the PDF sets the text, also turned on its side', async () => {
    const at = async (geom: string, body = '') => {
      const { text } = await drawn(sp(geom, { body }))
      return [Math.round(text[0].x), Math.round(text[0].y)]
    }
    const rect = '<a:rect l="381000" t="190500" r="r" b="b"/>'
    const [x0, y0] = await at(custom('<a:rect l="0" t="0" r="r" b="b"/>'))
    expect(await at(custom(rect))).toEqual([x0 + 40, y0 + 20])
    // vertical text starts at the top right: the margin above moves it down, one on the right would move it left
    for (const [vert, dx, dy] of [['vert', 0, 20], ['vert270', 40, 0]] as const) {
      const [x, y] = await at(custom('<a:rect l="0" t="0" r="r" b="b"/>'), ` vert="${vert}"`)
      expect(await at(custom(rect), ` vert="${vert}"`)).toEqual([x + dx, y + dy])
    }
  })
})
