/** Where PowerPoint puts the lines of a text with another line spacing than single (#1747), and a first line that hangs further than its margin (#1754) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => Math.round(px * 9525)
interface Para {
  text: string
  /** percent of single spacing, or points */
  pct?: number
  pts?: number
  sz?: number
  ppr?: string
  bullet?: string
  rpr?: string
}
const para = ({ text, pct, pts, sz = 44, ppr = '', bullet = '', rpr = '' }: Para) =>
  `<a:p><a:pPr ${ppr}>${pct ? `<a:lnSpc><a:spcPct val="${pct * 1000}"/></a:lnSpc>` : pts ? `<a:lnSpc><a:spcPts val="${pts * 100}"/></a:lnSpc>` : ''}<a:spcBef><a:spcPts val="0"/></a:spcBef>${bullet ? `<a:buChar char="${bullet}"/>` : '<a:buNone/>'}</a:pPr>${text.split('|').map((t) => `<a:r><a:rPr lang="en-US" sz="${sz * 100}" ${rpr}><a:latin typeface="Arial"/></a:rPr><a:t>${t}</a:t></a:r>`).join('<a:br><a:rPr lang="en-US" sz="' + sz * 100 + '"/></a:br>')}</a:p>`
const box = (paras: Para[], o: { h?: number; w?: number; body?: string; fit?: string } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="10" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(o.w ?? 600)}" cy="${e(o.h ?? 170)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" ${o.body ?? ''}>${o.fit ?? ''}</a:bodyPr><a:lstStyle/>${paras.map(para).join('')}</p:txBody></p:sp>`
const table = (paras: Para[]) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${e(400)}" cy="${e(20)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${e(400)}"/></a:tblGrid><a:tr h="${e(20)}"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paras.map(para).join('')}</a:txBody><a:tcPr marT="0" marB="0" marL="0"><a:lnB w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:lnB></a:tcPr></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

async function slide(xml: string): Promise<SlideModel> {
  const z = { ...SAMPLE }
  const s = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(s.slice(0, s.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + xml + s.slice(s.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  return (await engine.call('pptx.slide', [0])) as SlideModel
}
interface At {
  x: number
  /** the baseline */
  y: number
}
/** where each text of the page begins, and the lowest line drawn */
async function pdf(xml: string): Promise<{ at: Record<string, At>; paths: number[][] }> {
  const page = await slidePage(await slide(xml), { fonts: new FontBook([]), part: async () => null, onWarning: () => undefined })
  const at: Record<string, At> = {}
  const paths: number[][] = []
  const walk = (items: DrawItem[], dx = 0, dy = 0) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, dx + (it.transform?.[4] ?? 0), dy + (it.transform?.[5] ?? 0))
      else if (it.t === 'text') at[it.text] = { x: dx + it.x, y: dy + it.y }
      else if (it.t === 'path') paths.push(it.d.flatMap((p) => ('y' in p ? [p.y + dy] : [])))
    }
  }
  walk(page.items)
  return { at, paths }
}
const base = async (paras: Para[], o?: Parameters<typeof box>[1]) => (await pdf(box(paras, o))).at
/** what the screen sets on each paragraph */
async function screen(xml: string): Promise<Record<string, string | undefined>[]> {
  const html = renderToStaticMarkup(<SlideView model={await slide(xml)} client={{} as DocumentClient} scale={1} live={false} />)
  return [...html.matchAll(/<div style="([^"]*line-height[^"]*)"/g)].map((m) => Object.fromEntries(m[1].split(';').map((d) => d.split(':') as [string, string])))
}
const px = (v: string | undefined) => parseFloat(v ?? '0')

/** the distance of the letters' feet from the top of a box of 170 px, text of 44 pt: measured in PowerPoint */
const TOP: [number, number][] = [[70, 37], [90, 49], [150, 79], [200, 106]]
/** the same with the text at the bottom, whatever the spacing */
const BOTTOM = 156

describe('line spacing, as measured in PowerPoint (#1747)', () => {
  test('text at the top, at the bottom and in the middle of its box, in a PDF', async () => {
    for (const [pct, want] of TOP) {
      const top = (await base([{ text: 'Budget', pct }])).Budget.y
      expect(Math.abs(top - want), `${pct} % at the top: ${top}`).toBeLessThan(2)
      const bottom = (await base([{ text: 'Budget', pct }], { body: 'anchor="b"' })).Budget.y
      expect(Math.abs(bottom - BOTTOM), `${pct} % at the bottom: ${bottom}`).toBeLessThan(2)
      const middle = (await base([{ text: 'Budget', pct }], { body: 'anchor="ctr"' })).Budget.y
      expect(middle).toBeCloseTo((top + bottom) / 2, 1)
    }
  })

  test('the screen moves the lines by the same amounts', async () => {
    const size = (44 * 4) / 3
    // (the baseline of a line of CSS: half of what the line is higher than Arial's letters above them)
    const css = (s: Record<string, string | undefined>) => px(s['margin-block-start']) + (Number(s['line-height']) * size - (0.905 + 0.212) * size) / 2 + 0.905 * size + px(s['inset-block-start'])
    for (const [pct, want] of TOP) {
      const [s] = await screen(box([{ text: 'Budget', pct }]))
      expect(Math.abs(css(s) - want), `${pct} %: ${css(s)}`).toBeLessThan(2)
      expect(css(s)).toBeCloseTo((await base([{ text: 'Budget', pct }])).Budget.y, 1)
      // at the bottom: what is under the baseline
      const high = px(s['margin-block-start']) + Number(s['line-height']) * size
      expect(Math.abs(170 - (high - css(s)) - BOTTOM)).toBeLessThan(2)
    }
    // single spacing, said or not: nothing is set
    for (const pct of [undefined, 100]) {
      const [s] = await screen(box([{ text: 'Budget', pct }]))
      expect([s.position, s['inset-block-start'], s['margin-block-start']]).toEqual([undefined, undefined, undefined])
    }
  })

  test('from line to line it is the spacing of the lower one, in a paragraph and from one to the next', async () => {
    const line = (44 * 4 * 1.2) / 3
    const at = await base([{ text: 'a|b', pct: 80 }, { text: 'c|d', pct: 150 }, { text: 'f' }], { h: 600 })
    expect([at.b.y - at.a.y, at.c.y - at.b.y, at.d.y - at.c.y, at.f.y - at.d.y].map((v) => +(v / line).toFixed(3))).toEqual([0.8, 1.5, 1.5, 1])
    // (on the screen: lines of these heights, moved so that what is under each is the same; more above the first alone)
    const s = await screen(box([{ text: 'a|b', pct: 80 }, { text: 'c|d', pct: 150 }, { text: 'f' }], { h: 600 }))
    expect(s.map((x) => px(x['inset-block-start']) / line).map((v) => +v.toFixed(3))).toEqual([-0.1, 0.25, 0])
    expect(s.map((x) => px(x['margin-block-start']) > 0)).toEqual([true, false, false])
  })

  test('spacing in points is that height, above the text as well', async () => {
    const at = await base([{ text: 'a|b', pts: 66 }], { h: 400, body: 'anchor="b"' })
    expect(at.b.y - at.a.y).toBeCloseTo(88)
    expect(at.b.y).toBeCloseTo((await base([{ text: 'b' }], { h: 400, body: 'anchor="b"' })).b.y, 5)
    const [s] = await screen(box([{ text: 'a|b', pts: 66 }]))
    expect(s['line-height']).toBe('88px')
    expect(px(s['inset-block-start'])).toBeCloseTo((88 - 70.4) / 2, 1)
    // (a text that begins with a line break: its first line has nothing in it, and is where one with text would be)
    for (const pts of [40, 66]) expect((await base([{ text: '|b', pts }], { h: 400 })).b.y).toBeCloseTo((await base([{ text: 'a|b', pts }], { h: 400 })).b.y, 1)
  })

  test('lines of text of two sizes go by the larger one, a bullet stands on its line', async () => {
    const mixed = box([{ text: 'big', pct: 80 }]).replace('</a:p>', '<a:r><a:rPr lang="en-US" sz="2000"><a:latin typeface="Arial"/></a:rPr><a:t>small</a:t></a:r></a:p>')
    const at = (await pdf(mixed)).at
    expect(at.small.y).toBe(at.big.y)
    expect(at.big.y).toBeCloseTo((await base([{ text: 'big', pct: 80 }])).big.y, 5)
    const list = await base([{ text: 'one', pct: 80, bullet: '*', ppr: `marL="${e(40)}" indent="${e(-40)}"` }])
    expect(list['*'].y).toBe(list.one.y)
  })

  test('columns: the lines in each are as far apart, the first at one height with that of a text without', async () => {
    const texts = ['a', 'b', 'c', 'd'].map((text) => ({ text, pct: 80 }))
    const at = await base(texts, { h: 130, body: 'numCol="2"' })
    expect(at.a.y).toBeCloseTo((await base(texts, { h: 600 })).a.y, 5)
    expect(at.b.y - at.a.y).toBeCloseTo(at.d.y - at.c.y, 5)
    expect(at.c.x).toBeGreaterThan(at.a.x + 100)
  })

  test('the height of the text: of a shape sized to it, of a table row, of text that is shrunk', async () => {
    const size = (44 * 4) / 3
    // (80 %: the first line has a little more above it than its share)
    const high = size * (0.8 * 1.2 + 0.2 * (1.2 - 1.06))
    const grown = await pdf(box([{ text: 'a', pct: 80 }], { h: 20, fit: '<a:spAutoFit/>' }).replace('</p:spPr>', '<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr>'))
    expect(Math.max(...grown.paths.at(-1)!)).toBeCloseTo(high, 1)
    const row = await pdf(table([{ text: 'a', pct: 80 }]))
    expect(Math.max(...row.paths.at(-1)!)).toBeCloseTo(high, 1)
    expect(row.at.a.y).toBeCloseTo((await base([{ text: 'a', pct: 80 }])).a.y, 1)
    const [cell] = await screen(table([{ text: 'a', pct: 80 }]))
    expect(px(cell['margin-block-start'])).toBeCloseTo(0.2 * (1.2 - 1.06) * size, 1)
    // two lines at 100 % need 2.4 of the size: in less they are brought closer, and stand where that spacing puts them
    const shrunk = await base([{ text: 'a|b' }], { h: size * 2.3, fit: '<a:normAutofit/>' })
    expect(shrunk.b.y - shrunk.a.y).toBeCloseTo(size * 1.2 * 0.9, 5)
    expect(shrunk.a.y).toBeCloseTo((await base([{ text: 'a|b', pct: 90 }], { h: 400 })).a.y, 5)
  })

  test('the mark of a list goes with its line, and a large one moves none', async () => {
    const lines = async (pct: number, more: Partial<Para> = {}) => pdf(box([{ text: 'one|two', pct, ppr: `marL="${e(40)}" indent="${e(-40)}"`, ...more }]))
    for (const pct of [70, 100, 150]) {
      const [plain, listed] = [await lines(pct), await lines(pct, { bullet: '*' })]
      expect([listed.at.one.y, listed.at.two.y]).toEqual([plain.at.one.y, plain.at.two.y])
      expect(listed.at['*']).toEqual({ x: 0, y: plain.at.one.y })
    }
  })
})

describe('a first line that hangs further than its margin (#1754)', () => {
  const hang = (marL: number, indent: number, more: Partial<Para> = {}) => box([{ text: 'one|two', sz: 15, ppr: `marL="${e(marL)}" indent="${e(indent)}"`, ...more }])
  test('starts at the side of the text area, on the screen and in a PDF', async () => {
    for (const [marL, indent, first] of [[0, -80, 0], [80, -80, 0], [30, -80, 0], [80, -30, 50], [0, 40, 40]]) {
      const { at } = await pdf(hang(marL, indent))
      expect([at.one.x, at.two.x]).toEqual([first, marL])
      const [s] = await screen(hang(marL, indent))
      expect(px(s['padding-inline-start']) + px(s['text-indent'])).toBe(first)
    }
  })
  test('with a bullet too: the mark at the side, the text behind the room the indent gives it', async () => {
    const { at } = await pdf(hang(30, -80, { bullet: '*' }))
    expect([at['*'].x, at.one.x, at.two.x]).toEqual([0, 80, 30])
    const html = renderToStaticMarkup(<SlideView model={await slide(hang(30, -80, { bullet: '*' }))} client={{} as DocumentClient} scale={1} live={false} />)
    expect(html).toContain('text-indent:-30px')
    expect(html).toMatch(/class="de-bul" style="min-inline-size:80px/)
  })
})
