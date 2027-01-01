/** What a table stands on: a background of its own (a fill in `a:tblPr`) or that of its style (`a:tblBg`), one for all of it, under the fills of its cells */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { elementItems } from '../src/core/pptx/draw'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const ID = '{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}'
const e = (px: number) => px * 9525
const solid = (hex: string, alpha?: number) => `<a:solidFill><a:srgbClr val="${hex}">${alpha === undefined ? '' : `<a:alpha val="${alpha}"/>`}</a:srgbClr></a:solidFill>`
const grad = (from: string, to: string) => `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${from}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${to}"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>`
const part = (name: string, fill: string) => `<a:${name}><a:tcStyle><a:tcBdr/><a:fill>${fill}</a:fill></a:tcStyle></a:${name}>`
/** as PowerPoint writes "Themed Style 2 - Accent 1": cells without a fill, every second row a veil, on a fill of the theme */
const themed = (idx: number) => `<a:tblBg><a:fillRef idx="${idx}"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="${idx}"><a:schemeClr val="accent1"/></a:effectRef></a:tblBg>${part('wholeTbl', '<a:noFill/>')}${part('band1H', solid('FFFFFF', 20000))}`

const cell = (o: { text?: string; attrs?: string; fill?: string } = {}) => `<a:tc ${o.attrs ?? ''}><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${o.text ? `<a:r><a:rPr lang="en-US" sz="6000"/><a:t>${o.text}</a:t></a:r>` : ''}</a:p></a:txBody><a:tcPr>${o.fill ?? ''}</a:tcPr></a:tc>`
const two = [[cell(), cell()], [cell(), cell()]]

/** a table of columns of 100 px and rows of 50 px at (40, 60) in a style of these parts; `props`: what stands in its `a:tblPr` */
async function open(style: string, { flags = 'bandRow="1"', props = '', rows = two } = {}) {
  const z = { ...SAMPLE }
  z['ppt/tableStyles.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${ID}"><a:tblStyle styleId="${ID}" styleName="Themed Style 2 - Accent 1">${style}</a:tblStyle></a:tblStyleLst>`)
  const table =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${e(40)}" y="${e(60)}"/><a:ext cx="${e(200)}" cy="${e(100)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
    `<a:tbl><a:tblPr ${flags}>${props}<a:tableStyleId>${ID}</a:tableStyleId></a:tblPr><a:tblGrid>${`<a:gridCol w="${e(100)}"/>`.repeat(2)}</a:tblGrid>${rows.map((r) => `<a:tr h="${e(50)}">${r.join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + table + xml.slice(xml.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const all = (await engine.call('pptx.slide', [0])) as SlideModel
  const el = all.els.find((x): x is Extract<SlideEl, { t: 'table' }> => x.t === 'table')!
  const [drawnTable] = await elementItems(el, { fonts: new FontBook([]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
  const drawn = (drawnTable as Extract<DrawItem, { t: 'group' }>).items
  const areas = drawn.flatMap((it) => (it.t === 'path' && it.fill ? [{ fill: it.fill, box: [it.d[0], it.d[2]].flatMap((p) => (p.k === 'L' || p.k === 'M' ? [p.x, p.y] : [])) }] : []))
  const html = renderToStaticMarkup(<SlideView model={{ ...all, els: [el] }} client={{} as DocumentClient} scale={1} live={false} />)
  return { el, fills: el.rows.map((r) => r.cells.map((c) => c.fill)), drawn, areas, style: /<table [^>]*?style="([^"]*)"/.exec(html)?.[1] }
}

const veil = { t: 'solid' as const, c: 'rgba(255,255,255,0.2)' }

test('the background of a table style is under all of the table as one, seen through cells with no fill and with a half-transparent one', async () => {
  const d = await open(themed(1))
  expect(d.el.fill).toEqual({ t: 'solid', c: '#4f81bd' })
  expect(d.fills).toEqual([[veil, veil], [{ t: 'none' }, { t: 'none' }]])
  expect(d.style).toBe('background:#4f81bd')
  // (the two cells of the first row over it, none for the others)
  expect(d.areas.map((a) => a.box)).toEqual([[0, 0, 200, 100], [0, 0, 100, 50], [100, 0, 200, 50]])
  expect(d.areas[0].fill).toMatchObject({ t: 'color', color: { r: 0x4f, g: 0x81, b: 0xbd, a: 1 } })

  // the third fill of the theme is a gradient: one, from the top of the table to its bottom
  const g = await open(themed(3))
  expect(g.el.fill).toMatchObject({ t: 'grad' })
  expect(g.style).toStartWith('background:linear-gradient(')
  expect(g.areas).toHaveLength(3)
  expect(g.areas[0].box).toEqual([0, 0, 200, 100])
  expect(g.areas[0].fill.t).not.toBe('color')

  // a fill written in the style itself
  expect((await open(`<a:tblBg><a:fill>${solid('112233')}</a:fill></a:tblBg>`)).el.fill).toEqual({ t: 'solid', c: '#112233' })
})

test("a table's own background comes before that of its style, and is under cells that say they have no fill too", async () => {
  const own = await open(part('wholeTbl', '<a:noFill/>'), { props: solid('FFC000') })
  expect(own.el.fill).toEqual({ t: 'solid', c: '#ffc000' })
  expect(own.fills.flat()).toEqual(Array(4).fill({ t: 'none' }))
  expect(own.style).toBe('background:#ffc000')
  expect(own.areas.map((a) => a.box)).toEqual([[0, 0, 200, 100]])

  expect((await open(themed(3), { props: solid('FFC000') })).el.fill).toEqual({ t: 'solid', c: '#ffc000' })
  // (no background, said by the table: none of its style)
  const none = await open(themed(3), { props: '<a:noFill/>' })
  expect('fill' in none.el).toBe(false)
  expect(none.style).toBeUndefined()

  // one gradient for the table, not one for each cell that says nothing of a fill
  const g = await open('', { props: grad('FF0000', '0000FF') })
  expect(g.fills.flat()).toEqual(Array(4).fill(undefined))
  expect(g.areas.map((a) => a.box)).toEqual([[0, 0, 200, 100]])
  // the fill of a cell covers it
  const filled = await open('', { props: solid('FFC000'), rows: [[cell({ fill: solid('00FF00') }), cell()], two[1]] })
  expect(filled.fills[0]).toEqual([{ t: 'solid', c: '#00ff00' }, undefined])
  expect(filled.areas.map((a) => a.box)).toEqual([[0, 0, 200, 100], [0, 0, 100, 50]])
  expect(filled.style).toBe('background:#ffc000')
  // (under cells that all cover it the page does not paint it: it would shine through the lines of a scaled slide)
  const covered = await open(part('wholeTbl', solid('00FF00')), { props: solid('FFC000') })
  expect(covered.el.fill).toEqual({ t: 'solid', c: '#ffc000' })
  expect(covered.style).toBeUndefined()
})

test('it is as high as the rows come to be, in a right-to-left table and under merged cells too', async () => {
  const rows = [[cell({ attrs: 'gridSpan="2"', text: 'Tall' }), cell({ attrs: 'hMerge="1"' })], two[1]]
  const d = await open(themed(1), { rows, flags: 'bandRow="1" rtl="1"' })
  const [ground, first] = d.areas
  // (60 pt of text do not fit into the 50 px the file says)
  expect(ground.box[3]).toBeGreaterThan(120)
  expect(ground.box.slice(0, 3)).toEqual([0, 0, 200])
  expect(first.box).toEqual([0, 0, 200, ground.box[3] - 50])
})

test('nothing is seen through a table on an opaque background: it casts its shadow as one box', async () => {
  const shadow = `<a:effectLst><a:outerShdw dist="${e(5)}" dir="0"><a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst>`
  const cast = async (fill: string) => {
    const { drawn } = await open(part('wholeTbl', '<a:noFill/>'), { props: fill + shadow, rows: [[cell({ text: 'A' }), cell({ text: 'B' })], two[1]] })
    const group = drawn[0] as Extract<DrawItem, { t: 'group' }>
    expect([group.t, group.opacity]).toEqual(['group', 0.6])
    return group.items.map((i) => i.t)
  }
  expect(await cast(solid('FFC000'))).toEqual(['path'])
  // (half-transparent, or none: that of its background, its lines and letters)
  expect(await cast(solid('FFC000', 50000))).toEqual(['path', 'group', 'group'])
  expect(await cast('')).toEqual(['group', 'group'])
})
