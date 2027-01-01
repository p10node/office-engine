/**
 * The commands on the shapes of a slide do what they say to what they are given to: a group, a table and its cells,
 * a shape without an outline, a placeholder that inherits its place.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { takes } from '../src/core/pptx/targets'
import type { ShapeOp, SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

const xfrm = (x: number, y: number, cx: number, cy: number) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`
const geom = (prst: string) => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`
const txt = (t: string) => `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p></p:txBody>`
const sp = (id: number, extra = '', style = '', body = txt(`S${id}`)) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(id * 100000, 0, 900000, 900000)}${geom('rect')}${extra}</p:spPr>${style}${body}</p:sp>`
const cxn = (id: number) => `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="C"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(0, 0, 900000, 900000)}${geom('line')}<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`
const group = (id: number, kids: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="4000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="4000000"/></a:xfrm></p:grpSpPr>${kids}</p:grpSp>`
const cell = (t: string, attrs = '', tcPr = '<a:tcPr/>') => `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p></a:txBody>${tcPr}</a:tc>`
const table = (id: number, rows: string[], cols = [1828800, 1828800, 1828800], h = 457200) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="${cols.reduce((a, b) => a + b)}" cy="${h * rows.length}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${cols.map((w) => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>${rows.map((r) => `<a:tr h="${h}">${r}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
const ROWS = [cell('A') + cell('B') + cell('C'), cell('D') + cell('E') + cell('F'), cell('G') + cell('H') + cell('I')]

/** slide 1 of the sample with `tree` for its shapes, opened */
async function open(tree: string) {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
  const model = async () => (await engine.call('pptx.slide', [0])) as SlideModel
  const run = async (...ops: ShapeOp[]) => (await engine.call('pptx.shapes', [0, ops])) as SlideModel
  const saved = async () => (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('ppt/slides/slide1.xml')
  const history = async () => (await engine.call('pptx.history', [])) as { undo: number; redo: number }
  const undo = (redo = false) => engine.call('pptx.undo', [redo])
  return { engine, model, run, saved, history, undo }
}
/** the XML of the element with the id `id` */
const part = (xml: string, id: number, tag = 'p:sp') => xml.slice(xml.lastIndexOf(`<${tag}>`, xml.indexOf(`<p:cNvPr id="${id}"`)), xml.indexOf(`</${tag}>`, xml.indexOf(`<p:cNvPr id="${id}"`)))
const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0)
const attrs = (xml: string, re: RegExp) => [...xml.matchAll(re)].map((m) => Number(m[1]))

describe('fill and outline (#825)', () => {
  test('a group gives them to every shape it holds, those of a group in it too, in one step', async () => {
    const d = await open(group(10, sp(2) + group(11, sp(3) + cxn(4))))
    await d.run({ op: 'fill', top: 10, color: '#ff0000' })
    await d.run({ op: 'line', top: 10, color: '#00ff00' })
    const xml = await d.saved()
    for (const [id, tag] of [[2, 'p:sp'], [3, 'p:sp'], [4, 'p:cxnSp']] as const) {
      expect(part(xml, id, tag)).toContain('<a:ln><a:solidFill><a:srgbClr val="00FF00"/>')
      expect(part(xml, id, tag)).toContain('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:ln>')
    }
    expect((await d.history()).undo).toBe(2)
    await d.undo()
    await d.undo()
    expect(await d.saved()).not.toContain('FF0000')
  })

  test('a weight and a dash bring back a line that says "no line": its style’s color, else the text color', async () => {
    const styled = '<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
    const none = '<a:ln><a:noFill/></a:ln>'
    const d = await open(sp(2, none) + sp(3, none, styled) + group(10, sp(4, none)))
    await d.run({ op: 'line', top: 2, w: 3 }, { op: 'line', top: 3, dash: 'dash' }, { op: 'line', top: 10, w: 3 })
    const xml = await d.saved()
    expect(part(xml, 2)).toContain('<a:ln w="38100"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln>')
    expect(part(xml, 3)).toContain('<a:ln><a:prstDash val="dash"/></a:ln>')
    expect(part(xml, 4)).toContain('<a:ln w="38100"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln>')
    const m = await d.model()
    expect(m.els.filter((e) => e.t === 'shape' && e.stroke)).toHaveLength(3)
  })

  test('what takes them is what the commands change: not a table, a chart, or (a fill) a line', async () => {
    const d = await open(sp(2) + cxn(3) + table(4, ROWS) + group(10, cxn(5)) + group(11, table(6, ROWS)))
    const m = await d.model()
    expect(takes(m, 2)).toEqual({ fill: true, line: true, turn: true, texts: [2] })
    expect(takes(m, 3)).toMatchObject({ fill: false, line: true })
    expect(takes(m, 4)).toEqual({ fill: false, line: false, turn: false, texts: [] })
    expect(takes(m, 10)).toMatchObject({ fill: false, line: true, texts: [] })
    expect(takes(m, 11)).toMatchObject({ fill: false, line: false })
    const before = await d.saved()
    await d.run({ op: 'fill', top: 4, color: '#ff0000' }, { op: 'line', top: 11, w: 3 })
    expect(await d.saved()).toBe(before)
    expect((await d.history()).undo).toBe(0)
  })

  test('an embedded object’s preview in a group takes none either: the commands write nothing to it', async () => {
    const ole = (id: number) =>
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="O"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm>` +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="x" progId="x"><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip/></p:blipFill><p:spPr/></p:pic></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>'
    const d = await open(group(10, ole(11)) + group(12, ole(13) + sp(14)))
    const m = await d.model()
    expect(m.els.filter((e) => e.top === 10).map((e) => e.t)).toEqual(['pic'])
    expect(takes(m, 10)).toMatchObject({ fill: false, line: false, turn: true })
    // (a shape beside it in the group takes them)
    expect(takes(m, 12)).toMatchObject({ fill: true, line: true })
    const before = await d.saved()
    await d.run({ op: 'fill', top: 10, color: '#ff0000' }, { op: 'line', top: 10, w: 3 })
    expect(await d.saved()).toBe(before)
  })
})

describe('vertical alignment of a table cell (#817)', () => {
  const top = async (d: Awaited<ReturnType<typeof open>>, r: number, c: number) => {
    const t = (await d.model()).els.find((e) => e.t === 'table')
    return t?.t === 'table' ? t.rows[r].cells[c].text?.anchor : undefined
  }

  test('is written to that cell’s properties, made where there are none, in one step', async () => {
    const d = await open(table(2, [cell('A', '', '') + cell('B', '', '<a:tcPr marL="0"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:tcPr>') + cell('C', '', '<a:extLst/>')]))
    const before = await d.saved()
    await d.run({ op: 'anchor', sid: 2, anchor: 'b', cell: [0, 0] })
    await d.run({ op: 'anchor', sid: 2, anchor: 'ctr', cell: [0, 1] })
    await d.run({ op: 'anchor', sid: 2, anchor: 'b', cell: [0, 2] })
    const xml = await d.saved()
    expect(xml).toContain('</a:txBody><a:tcPr anchor="b"/></a:tc>')
    expect(xml).toContain('<a:tcPr marL="0" anchor="ctr">')
    expect(xml).toContain('</a:txBody><a:tcPr anchor="b"/><a:extLst/></a:tc>')
    expect([await top(d, 0, 0), await top(d, 0, 1), await top(d, 0, 2)]).toEqual(['b', 'ctr', 'b'])
    expect((await d.history()).undo).toBe(3)
    for (let i = 0; i < 3; i++) await d.undo()
    expect(await d.saved()).toBe(before)
  })

  test('what a cell already has, and a cell that is not there, write nothing', async () => {
    const d = await open(table(2, ROWS))
    await d.run({ op: 'anchor', sid: 2, anchor: 't', cell: [0, 0] }, { op: 'anchor', sid: 2, anchor: 'b', cell: [9, 0] }, { op: 'anchor', sid: 9, anchor: 'b', cell: [0, 0] })
    expect((await d.history()).undo).toBe(0)
  })
})

describe('resizing a table (#816)', () => {
  const sizes = async (d: Awaited<ReturnType<typeof open>>) => {
    const xml = await d.saved()
    return { cols: attrs(xml, /<a:gridCol w="(\d+)"/g), rows: attrs(xml, /<a:tr h="(\d+)"/g), frame: attrs(part(xml, 2, 'p:graphicFrame'), /<a:ext c[xy]="(\d+)"|cy="(\d+)"/g), xml }
  }
  const px = (emu: number) => emu / 9525
  const BOX = { x: 96, y: 96, w: px(5486400), h: px(1371600) }

  test('scales the columns and rows with the frame: their sums are its size', async () => {
    const d = await open(table(2, ROWS))
    const before = await d.saved()
    await d.run({ op: 'xfrm', top: 2, box: { ...BOX, w: 707.3, h: 341 } })
    const s = await sizes(d)
    expect(sum(s.cols)).toBe(Math.round(707.3 * 9525))
    expect(sum(s.rows)).toBe(341 * 9525)
    expect(s.xml).toContain(`cx="${sum(s.cols)}" cy="${sum(s.rows)}"`)
    expect(Math.max(...s.cols) - Math.min(...s.cols)).toBeLessThanOrEqual(1)
    const t = (await d.model()).els.find((e) => e.t === 'table')
    expect(t?.t === 'table' && t.rows.every((r) => Math.abs(r.h - 341 / 3) < 1)).toBe(true)
    await d.undo()
    expect(await d.saved()).toBe(before)
  })

  test('keeps the proportions of columns that differ, and merged cells', async () => {
    const merged = [cell('A', ' gridSpan="2"') + cell('', ' hMerge="1"') + cell('C'), cell('D') + cell('E') + cell('F')]
    const d = await open(table(2, merged, [914400, 1828800, 2743200]))
    await d.run({ op: 'xfrm', top: 2, box: { x: 96, y: 96, w: px(11000000), h: px(457200) } })
    const s = await sizes(d)
    expect(s.cols).toEqual([1833333, 3666667, 5500000])
    expect(s.rows).toEqual([228600, 228600])
    expect(s.xml).toContain('gridSpan="2"')
  })

  test('no row gets lower than its text, and the frame is as high as the rows then are', async () => {
    const d = await open(table(2, ROWS))
    await d.run({ op: 'xfrm', top: 2, box: { ...BOX, h: 60 }, rows: [40, 10, Number.NaN] })
    const s = await sizes(d)
    expect(s.rows).toEqual([40 * 9525, 20 * 9525, 20 * 9525])
    expect(s.xml).toContain(`cy="${80 * 9525}"`)
    // (a width alone: the rows stay, but for one whose text now needs more)
    await d.run({ op: 'xfrm', top: 2, box: { ...BOX, w: 200, h: 80 }, rows: [40, 50, 20] })
    expect((await sizes(d)).rows).toEqual([40 * 9525, 50 * 9525, 20 * 9525])
  })

  test('a move changes neither', async () => {
    const d = await open(table(2, ROWS, [1000000, 1000000, 1000000], 400001))
    await d.run({ op: 'xfrm', top: 2, box: { x: 200, y: 200, w: px(3000000), h: px(1200003) } })
    const s = await sizes(d)
    expect(s.cols).toEqual([1000000, 1000000, 1000000])
    expect(s.rows).toEqual([400001, 400001, 400001])
  })
})

describe('duplicate of a placeholder that takes its place from the layout (#881)', () => {
  test('lies beside the original, with the inherited size, and one undo takes it away', async () => {
    const title = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:spPr/>' + txt('Agenda') + '</p:sp>'
    const d = await open(title)
    const [was] = (await d.model()).els.filter((e) => e.top === 2)
    expect(was).toBeDefined()
    const before = await d.saved()
    const m = await d.run({ op: 'duplicate', top: 2 })
    const copy = m.els.find((e) => e.top !== 2 && e.t === 'shape' && e.text?.paras[0].runs[0]?.text === 'Agenda')!
    for (const k of ['x', 'y'] as const) expect(copy.box[k]).toBeCloseTo(was.box[k] + 16, 3)
    for (const k of ['w', 'h'] as const) expect(copy.box[k]).toBeCloseTo(was.box[k], 3)
    expect(part(await d.saved(), 2)).toContain('<p:spPr/>')
    await d.undo()
    expect(await d.saved()).toBe(before)
  })
})

test('an operation that names no shape changes nothing: not the header of the shape tree', async () => {
  const d = await open(sp(2))
  const before = await d.saved()
  const box = { x: 10, y: 20, w: 30, h: 40 }
  // (as a room could send it)
  await d.run({ op: 'xfrm', box } as ShapeOp, { op: 'delete' } as ShapeOp, { op: 'order', to: 'front' } as ShapeOp, { op: 'duplicate' } as ShapeOp)
  expect(await d.saved()).toBe(before)
})

test('a level line stays level, an upright one upright, when it is put in, moved and made longer (#1744)', async () => {
  const line = (id: number, w: number, h: number) => cxn(id).replace(/cx="900000" cy="900000"/, `cx="${w}" cy="${h}"`)
  const d = await open(line(2, 900000, 0) + line(3, 0, 900000) + line(4, 900000, 4000) + sp(5))
  const ext = async (id: number, tag?: string) => /<a:ext cx="(\d+)" cy="(\d+)"/.exec(part(await d.saved(), id, tag))!.slice(1).map(Number)
  const box = (m: SlideModel, id: number) => m.els.find((e) => e.top === id)!.box
  const was = await d.model()
  await d.run(...[2, 3, 4, 5].map((id): ShapeOp => ({ op: 'xfrm', top: id, box: { ...box(was, id), x: 50, y: 60 } })))
  expect(await Promise.all([ext(2, 'p:cxnSp'), ext(3, 'p:cxnSp'), ext(4, 'p:cxnSp'), ext(5)])).toEqual([[900000, 0], [0, 900000], [900000, 4000], [900000, 900000]])
  await d.run({ op: 'xfrm', top: 2, box: { x: 50, y: 60, w: 200, h: 0 } }, { op: 'xfrm', top: 3, box: { x: 50, y: 60, w: 0, h: 200, rot: 90 } })
  expect(await Promise.all([ext(2, 'p:cxnSp'), ext(3, 'p:cxnSp')])).toEqual([[1905000, 0], [0, 1905000]])
  // (it can be given a height, and any other shape is not made to vanish)
  await d.run({ op: 'xfrm', top: 2, box: { x: 50, y: 60, w: 200, h: 30 } }, { op: 'xfrm', top: 5, box: { x: 50, y: 60, w: 0, h: -4 } })
  expect(await Promise.all([ext(2, 'p:cxnSp'), ext(5)])).toEqual([[1905000, 285750], [9525, 9525]])
  const m = await d.run({ op: 'insert', kind: 'line', box: { x: 10, y: 20, w: 300, h: 0 } })
  expect(m.els.at(-1)!.box).toMatchObject({ x: 10, y: 20, w: 300, h: 0 })
})
