/**
 * PPTX → PDF (#46) and PDF output (#44), what was still missing: shadows, text columns, autofit, line ends, tiled and
 * pattern fills, turned and flipped groups, links between slides, notes pages, a nested outline, pages for a host's own
 * backend.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync, zlibSync } from 'fflate'
import { FontBook } from '../src/core/font'
import { fromPortable, toPortable, type PortablePages } from '../src/core/draw/portable'
import { pageToSvg } from '../src/core/draw/svg'
import { rectPath } from '../src/core/draw/path'
import type { DrawItem, Page } from '../src/core/draw/types'
import { writePdf } from '../src/core/pdf/writer'
import { lineEnd, notesPage, slidePage, slideShare } from '../src/core/pptx/draw'
import { shapeParts } from '../src/core/pptx/geometry'
import { pictureShadow } from '../src/core/pptx/shadow'
import { decodePng } from '../src/core/draw/image'
import { parsePath } from '../src/core/draw/path'
import type { SlideEl, SlideModel, TextBody } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { crc32 } from '../src/core/zipwrite'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const book = () => new FontBook([{ family: 'Test Em', src: EM }])
const opts = { fonts: book(), part: async () => null }

const latin1 = (b: Uint8Array) => {
  let s = ''
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000))
  return s
}
const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? flat(i.items) : [i]))
type Group = Extract<DrawItem, { t: 'group' }>
type Path = Extract<DrawItem, { t: 'path' }>
type Text = Extract<DrawItem, { t: 'text' }>

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SAMPLE = () => unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

/** the sample deck with `xml` added to slide `n`'s shapes (and relationships of that slide) */
function deck(xml: string, n = 1, rels = ''): Uint8Array {
  const z = SAMPLE()
  const p = `ppt/slides/slide${n}.xml`
  z[p] = strToU8(strFromU8(z[p]).replace('</p:spTree>', xml + '</p:spTree>'))
  if (rels) {
    const rp = `ppt/slides/_rels/slide${n}.xml.rels`
    z[rp] = strToU8(strFromU8(z[rp]).replace('</Relationships>', rels + '</Relationships>'))
  }
  return zipSync(z)
}

async function open(src: Uint8Array) {
  const warnings: string[] = []
  const engine = new Engine((e, d) => e === 'warning' && warnings.push((d as { text: string }).text))
  await engine.open(new Blob([src as BlobPart]), { name: 'deck.pptx' })
  await engine.call('fonts.set', [[{ family: 'Calibri', src: EM }]])
  return { engine, warnings, slide: (i: number) => engine.call('pptx.slide', [i]) as Promise<SlideModel> }
}

const emu = (px: number) => Math.round(px * 9525)
const sp = (id: number, x: number, y: number, w: number, h: number, inner = '', body = '', attrs = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${attrs}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${inner}</p:spPr>${body}</p:sp>`
const own = (els: SlideEl[], id: number) => els.find((e) => e.t === 'shape' && e.top === id) as Extract<SlideEl, { t: 'shape' }>

describe('the slide model: what the file says', () => {
  test('a turned, flipped group moves and turns its shapes about its centre', async () => {
    // a group 200 × 100 at (100, 100), its child the left half; turned 90°: the child's centre (150, 150) goes to (200, 100)
    const child = sp(11, 0, 0, 100, 100, '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
    const grp = (attrs: string) =>
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm${attrs}><a:off x="${emu(100)}" y="${emu(100)}"/><a:ext cx="${emu(200)}" cy="${emu(100)}"/><a:chOff x="0" y="0"/><a:chExt cx="${emu(200)}" cy="${emu(100)}"/></a:xfrm></p:grpSpPr>${child}</p:grpSp>`
    const turned = (await (await open(deck(grp(' rot="5400000"')))).slide(0)).els.find((e) => e.top === 10)!
    expect(turned.box.x + turned.box.w / 2).toBeCloseTo(200)
    expect(turned.box.y + turned.box.h / 2).toBeCloseTo(100)
    expect(turned.box.rot).toBe(90)
    const flipped = (await (await open(deck(grp(' flipH="1"')))).slide(0)).els.find((e) => e.top === 10)!
    expect(flipped.box.x).toBeCloseTo(200)
    expect(flipped.box.flipH).toBe(true)
    // a child turned a quarter in a group stretched twice as wide: its sides scaled along their own directions
    const turnedChild = sp(13, 0, 0, 100, 50, '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', '', ' rot="5400000"')
    const stretched = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="12" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(200)}" cy="${emu(50)}"/><a:chOff x="0" y="0"/><a:chExt cx="${emu(100)}" cy="${emu(50)}"/></a:xfrm></p:grpSpPr>${turnedChild}</p:grpSp>`
    const inner = (await (await open(deck(stretched))).slide(0)).els.find((e) => e.top === 12)!
    expect([inner.box.w, inner.box.h, inner.box.rot]).toEqual([100, 100, 90])
    expect(inner.box.x + inner.box.w / 2).toBeCloseTo(100)
  })

  test('shadows: the shape\'s own, the theme\'s by its style, none from an empty list; one that does not turn is turned back', async () => {
    const shadow = '<a:effectLst><a:outerShdw blurRad="76200" dist="38100" dir="2700000" algn="tl" sx="90000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>'
    const fill = '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>'
    const styled = (id: number, extra = '') => sp(id, 300, 0, 100, 50, fill + extra, '<p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="2"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"/></p:style>')
    const { slide } = await open(deck(sp(20, 0, 0, 100, 50, fill + shadow) + sp(21, 0, 100, 100, 50, fill + shadow, '', ' rot="5400000"') + styled(22) + styled(23, '<a:effectLst/>')))
    const els = (await slide(0)).els
    const s = own(els, 20).shadow!
    expect(s).toMatchObject({ c: 'rgba(0,0,0,0.4)', blur: 8, sx: 0.9, algn: 'tl' })
    // 4 px at 45°
    expect(s.dx).toBeCloseTo(2.828, 2)
    expect(s.dy).toBeCloseTo(2.828, 2)
    // turned 90° with a shadow that does not turn: drawn in its own space at 45° - 90°
    expect(own(els, 21).shadow!.dx).toBeCloseTo(2.828, 2)
    expect(own(els, 21).shadow!.dy).toBeCloseTo(-2.828, 2)
    // the sample's theme (Office 2007) has a shadow in effect style 2: 23000 EMU straight down
    expect(own(els, 22).shadow).toMatchObject({ c: 'rgba(0,0,0,0.35)' })
    expect(own(els, 22).shadow!.dy).toBeCloseTo(2.415, 2)
    expect(own(els, 23).shadow).toBeUndefined()
  })

  test('text columns, how text fits, line ends and their sizes, tiles, patterns', async () => {
    const body = (bodyPr: string) => `<p:txBody>${bodyPr}<a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>x</a:t></a:r></a:p></p:txBody>`
    const line = '<a:ln w="25400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:headEnd type="oval" w="sm" len="lg"/><a:tailEnd type="stealth"/></a:ln>'
    const tile = '<a:blipFill><a:blip r:embed="rIdT"/><a:tile tx="95250" ty="0" sx="50000" sy="50000" flip="xy" algn="ctr"/></a:blipFill>'
    const patt = '<a:pattFill prst="pct25"><a:fgClr><a:srgbClr val="000000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>'
    const { slide } = await open(
      deck(
        sp(30, 0, 0, 200, 100, '', body('<a:bodyPr numCol="2" spcCol="190500"><a:normAutofit fontScale="90000"/></a:bodyPr>')) +
          sp(31, 0, 0, 200, 100, '', body('<a:bodyPr><a:spAutoFit/></a:bodyPr>')) +
          sp(32, 0, 0, 200, 100, line) +
          sp(33, 0, 0, 200, 100, tile) +
          sp(34, 0, 0, 200, 100, patt),
        1,
        `<Relationship Id="rIdT" Type="${R}/image" Target="../media/tile.png"/>`,
      ),
    )
    const els = (await slide(0)).els
    expect(own(els, 30).text).toMatchObject({ cols: { n: 2, spc: 20 }, autofit: 'norm' })
    expect(own(els, 30).text!.paras[0].runs[0].sz).toBeCloseTo(9)
    expect(own(els, 31).text!.autofit).toBe('shape')
    expect(own(els, 32).stroke).toMatchObject({ head: 'oval', headW: 'sm', headLen: 'lg', tail: 'stealth' })
    expect(own(els, 32).stroke!.tailW).toBeUndefined()
    expect(own(els, 33).fill).toEqual({ t: 'img', target: 'ppt/media/tile.png', tile: true, tiling: { tx: 10, ty: 0, sx: 0.5, sy: 0.5, flip: 'xy', algn: 'ctr' } })
    expect(own(els, 34).fill).toEqual({ t: 'solid', c: '#000000', patt: { prst: 'pct25', bg: '#ffffff' } })
  })

  test('links to slides are jumps, not addresses; the notes pages\' size', async () => {
    const run = (text: string, link: string) => `<a:r><a:rPr lang="en-US">${link}</a:rPr><a:t>${text}</a:t></a:r>`
    const body = `<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${run('third', '<a:hlinkClick r:id="rIdS" action="ppaction://hlinksldjump"/>')}${run('next', '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>')}${run('last', '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=lastslide"/>')}${run('web', '<a:hlinkClick r:id="rIdW"/>')}</a:p></p:txBody>`
    const { engine, slide } = await open(deck(sp(40, 0, 0, 400, 100, '', body), 1, `<Relationship Id="rIdS" Type="${R}/slide" Target="slide3.xml"/><Relationship Id="rIdW" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/>`))
    const runs = own((await slide(0)).els, 40).text!.paras[0].runs
    expect(runs.map((r) => [r.text, r.jump, r.href])).toEqual([
      ['third', 2, undefined],
      ['next', 1, undefined],
      ['last', 4, undefined],
      ['web', undefined, 'https://example.com/'],
    ])
    // a slide link looks like a link, as an address does
    expect(runs.map((r) => [r.u, r.color])).toEqual(runs.map(() => [true, runs[3].color]))
    expect(runs[3].color).toBeDefined()
    const info = (engine as unknown as { pptx: { meta: { notesW: number; notesH: number } } }).pptx.meta
    expect([info.notesW, info.notesH]).toEqual([720, 960])
  })
})

describe('what a click does in a slide show', () => {
  const link = (action: string, id = '') => `<a:hlinkClick r:id="${id}" action="${action}"/>`
  const show = (to: string) => link(`ppaction://hlinkshowjump?jump=${to}`)
  const act = (id: number, click: string) => sp(id, 0, 0, 50, 50, '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>').replace(`name="S${id}"/>`, `name="S${id}">${click}</p:cNvPr>`)
  const rels = `<Relationship Id="rIdS" Type="${R}/slide" Target="slide3.xml"/><Relationship Id="rIdW" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/>`

  test('moves of the show are read as such, on runs too', async () => {
    const run = (to: string) => `<a:r><a:rPr lang="en-US">${show(to)}</a:rPr><a:t>${to}</a:t></a:r>`
    const body = `<p:txBody><a:bodyPr/><a:lstStyle/><a:p>${['nextslide', 'previousslide', 'firstslide', 'lastslide', 'lastslideviewed', 'endshow'].map(run).join('')}</a:p></p:txBody>`
    const { slide } = await open(deck(sp(40, 0, 0, 400, 100, '', body)))
    const runs = own((await slide(0)).els, 40).text!.paras[0].runs
    expect(runs.map((r) => r.show)).toEqual(['next', 'previous', 'first', 'last', 'lastviewed', 'end'])
    expect(runs.every((r) => r.u)).toBe(true)
  })

  test('a shape\'s action, a group\'s for what it holds, and a hot spot that draws nothing', async () => {
    const jump = link('ppaction://hlinksldjump', 'rIdS')
    const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="60" name="G">${show('endshow')}</p:cNvPr><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${act(61, '') + act(62, jump)}</p:grpSp>`
    const spot = sp(52, 0, 0, 50, 50).replace('name="S52"/>', `name="S52">${jump}</p:cNvPr>`)
    const { slide } = await open(deck(act(50, jump) + act(51, link('', 'rIdW')) + spot + act(53, link('ppaction://media')) + group, 1, rels))
    const els = (await slide(0)).els
    expect(own(els, 50).action).toEqual({ jump: 2 })
    expect(own(els, 51).action).toEqual({ href: 'https://example.com/' })
    expect(own(els, 52).action).toEqual({ jump: 2 })
    expect(own(els, 53).action).toBeUndefined()
    expect(els.filter((e) => e.top === 60).map((e) => e.action)).toEqual([{ show: 'end' }, { jump: 2 }])
  })

  test('a shape that draws nothing is kept for its own or its group\'s action, and is not in the picture of the slide', async () => {
    const jump = link('ppaction://hlinksldjump', 'rIdS')
    const bare = (id: number, click = '') => sp(id, 0, 0, 50, 50).replace(`name="S${id}"/>`, `name="S${id}">${click}</p:cNvPr>`)
    const group = (id: number, click: string, kids: string) => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G">${click}</p:cNvPr><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${kids}</p:grpSp>`
    const xml = group(70, show('nextslide'), group(71, '', bare(72))) + group(73, '', bare(74)) + bare(75, jump)
    const { slide } = await open(deck(xml, 1, rels))
    const model = await slide(0)
    expect(model.els.filter((e) => e.t === 'shape' && e.unseen).map((e) => [e.top, e.action])).toEqual([[70, { show: 'next', jump: 1 }], [75, { jump: 2 }]])
    const without = await (await open(deck('', 1, rels))).slide(0)
    expect((await slidePage(model, opts)).items).toEqual((await slidePage(without, opts)).items)
  })
})

describe('slides drawn', () => {
  const slide = (els: SlideModel['els']): SlideModel => ({ index: 0, w: 400, h: 300, els })
  const para = (text: string, sz = 7.5) => ({ algn: 'left' as const, marL: 0, indent: 0, spcBef: 0, spcAft: 0, runs: [{ text, sz, font: 'Test Em' }], endSz: sz })
  const body = (over: Partial<TextBody>, ...paras: ReturnType<typeof para>[]): TextBody => ({ anchor: 't', ins: [0, 0, 0, 0], wrap: true, paras, ...over })
  const texts = async (el: SlideEl) => flat((await slidePage(slide([el]), opts)).items).filter((i): i is Text => i.t === 'text')
  /** where a text item is on the page: its groups' translations applied */
  const placed = (items: DrawItem[], m: [number, number] = [0, 0]): { text: string; x: number; y: number; size: number }[] =>
    items.flatMap((i) => (i.t === 'group' ? placed(i.items, [m[0] + (i.transform?.[4] ?? 0), m[1] + (i.transform?.[5] ?? 0)]) : i.t === 'text' ? [{ text: i.text, x: m[0] + i.x, y: m[1] + i.y, size: i.size }] : []))

  test('text columns: lines flow into the next column when one is full', async () => {
    // two columns of 40 px (100 less a gap of 20), 25 px high: two 12 px lines each
    const page = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 25 }, geom: 'rect', text: body({ cols: { n: 2, spc: 20 } }, para('a'), para('b'), para('c'), para('d')) }]), opts)
    const at = placed(page.items)
    expect(at.map((t) => t.text)).toEqual(['a', 'b', 'c', 'd'])
    expect(at.map((t) => t.x)).toEqual([0, 0, 60, 60])
    expect(at[2].y).toBeCloseTo(at[0].y)
    // the space before the first paragraph is left out, in columns too
    const spaced = { ...para('a'), spcBef: 20 }
    const one = placed((await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 200 }, geom: 'rect', text: body({ cols: { n: 2, spc: 20 } }, spaced) }]), opts)).items)
    const plain = placed((await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 200 }, geom: 'rect', text: body({}, spaced) }]), opts)).items)
    expect(one[0].y).toBeCloseTo(plain[0].y)
    // and its space after stays at the bottom: anchored at the bottom, columns move nothing
    const after = { ...para('a'), spcAft: 24 }
    const bottomCols = placed((await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 200 }, geom: 'rect', text: body({ anchor: 'b', cols: { n: 2, spc: 20 } }, after) }]), opts)).items)
    const bottomOne = placed((await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 200 }, geom: 'rect', text: body({ anchor: 'b' }, after) }]), opts)).items)
    expect(bottomCols[0].y).toBeCloseTo(bottomOne[0].y)
  })

  test('autofit: text that overflows shrinks to fit; a shape that grows to its text grows', async () => {
    const lines = ['a', 'b', 'c', 'd', 'e', 'f'].map((t) => para(t))
    // six 12 px lines in a box 36 high
    const shrunk = await texts({ t: 'shape', box: { x: 0, y: 0, w: 100, h: 36 }, geom: 'rect', text: body({ autofit: 'norm' }, ...lines) })
    expect(shrunk.length).toBe(6)
    expect(shrunk[0].size).toBeLessThan(10)
    expect(shrunk[0].size).toBeGreaterThan(5)
    const fitting = await texts({ t: 'shape', box: { x: 0, y: 0, w: 100, h: 80 }, geom: 'rect', text: body({ autofit: 'norm' }, ...lines) })
    expect(fitting[0].size).toBe(10)
    // grows: the fill as high as the text (72 px), from the same top; anchored at the bottom, upwards
    const fill = async (anchor: 't' | 'b') => {
      const page = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 100, w: 100, h: 36 }, geom: 'rect', fill: { t: 'solid', c: '#ff0000' }, text: body({ autofit: 'shape', anchor }, ...lines) }]), opts)
      const shape = (page.items[0] as Group).items[1] as Group
      const p = flat(shape.items).find((i): i is Path => i.t === 'path')!
      return { y: shape.transform![5], h: Math.max(...p.d.map((s) => ('y' in s ? s.y : 0))) }
    }
    expect(await fill('t')).toEqual({ y: 100, h: 72 })
    expect(await fill('b')).toEqual({ y: 64, h: 72 })
    // turned a quarter, a shape grows along its own height: its anchored top edge (on the right of the page) stays
    const turned = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 100, w: 100, h: 36, rot: 90 }, geom: 'rect', fill: { t: 'solid', c: '#ff0000' }, text: body({ autofit: 'shape' }, ...lines) }]), opts)
    const tm = ((turned.items[0] as Group).items[1] as Group).transform!
    // the top edge's middle, (50, 0) in the shape, before growing at (50 + 18, 100 + 18) on the page
    expect([tm[0] * 50 + tm[2] * 0 + tm[4], tm[1] * 50 + tm[3] * 0 + tm[5]].map((v) => Math.round(v))).toEqual([68, 118])
    // a custom outline grows with it
    const custom = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 36 }, geom: 'custom', path: 'M0 0 L100 0 L100 36 L0 36 Z', fill: { t: 'solid', c: '#ff0000' }, text: body({ autofit: 'shape' }, ...lines) }]), opts)
    const outline = flat(custom.items).filter((i): i is Path => i.t === 'path')[1]
    expect(Math.max(...outline.d.map((s) => ('y' in s ? s.y : 0)))).toBeCloseTo(72)
    // a glyph wider than its line (which cannot be broken) shrinks too, though lines wrap: 10 px in 5
    const glyph = await texts({ t: 'shape', box: { x: 0, y: 0, w: 5, h: 200 }, geom: 'rect', text: body({ autofit: 'norm' }, para('a')) })
    expect(glyph[0].size).toBeLessThanOrEqual(6)
    // a line that does not wrap shrinks to the box's width (16 characters of 10 px in 100 px)
    const wide = await texts({ t: 'shape', box: { x: 0, y: 0, w: 100, h: 200 }, geom: 'rect', text: body({ autofit: 'norm', wrap: false }, para('abcdefghijklmnop')) })
    expect(wide[0].size * 16).toBeLessThanOrEqual(101)
    // far too much text: shrunk past a quarter as far as it takes
    const many = await texts({ t: 'shape', box: { x: 0, y: 0, w: 100, h: 50 }, geom: 'rect', text: body({ autofit: 'norm' }, ...Array.from({ length: 20 }, () => para('a', 15))) })
    expect(many[0].size).toBeLessThan(20 * 0.25)
  })

  test('a shadow is drawn under its shape: moved, made transparent, its blur as rings', async () => {
    const page = await slidePage(slide([{ t: 'shape', box: { x: 10, y: 10, w: 100, h: 50 }, geom: 'rect', fill: { t: 'solid', c: '#4472c4' }, shadow: { c: 'rgba(0,0,0,0.4)', blur: 8, dx: 3, dy: 4 } }]), opts)
    const shape = (page.items[0] as Group).items[1] as Group
    const shadow = shape.items[0] as Group
    expect(shadow.opacity).toBe(0.4)
    expect(shadow.transform).toEqual([1, 0, 0, 1, 3, 4])
    const rings = flat(shadow.items).filter((i): i is Path => i.t === 'path' && !!i.stroke)
    // 8 px of blur: 4 rings, the widest 8 px across (4 outside the shape), fading outwards
    expect(rings.length).toBe(4)
    expect(rings[0].stroke!.width).toBe(8)
    expect((rings[0].fill as { color: { a: number } }).color.a).toBeLessThan((rings[3].fill as { color: { a: number } }).color.a)
    // a shape that cannot be seen casts no shadow; a half transparent one half of it
    const unseen = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 50 }, geom: 'rect', fill: { t: 'solid', c: 'rgba(255,0,0,0)' }, shadow: { c: '#000000', blur: 4, dx: 3, dy: 4 } }]), opts)
    expect(flat(unseen.items).filter((i) => i.t === 'path').length).toBe(2)
    const halfSeen = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 50 }, geom: 'rect', fill: { t: 'solid', c: 'rgba(255,0,0,0.5)' }, shadow: { c: '#000000', blur: 0, dx: 3, dy: 4 } }]), opts)
    const castHalf = (((halfSeen.items[0] as Group).items[1] as Group).items[0] as Group).items
    expect((flat(castHalf)[0] as Path).fill).toEqual({ t: 'color', color: { r: 0, g: 0, b: 0, a: 0.5 } })
    // the shape itself after its shadow, in its own color
    expect((flat([shape.items[1]])[0] as Path).fill).toEqual({ t: 'color', color: { r: 0x44, g: 0x72, b: 0xc4, a: 1 } })
    // a text box of no fill: its text casts the shadow, as an echo (it is not copied twice out of the PDF)
    const text = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 50 }, geom: 'rect', text: body({}, para('ab')), shadow: { c: '#ff0000', blur: 0, dx: 2, dy: 2 } }]), opts)
    expect(flat(text.items).filter((i): i is Text => i.t === 'text').map((t) => [t.fill.r, !!t.echo])).toEqual([[255, true], [0, false]])
    // (in an SVG too the copy is no text to select or to be read)
    expect(pageToSvg(text).split('fill="rgb(255,0,0)"')).toHaveLength(2)
    expect(pageToSvg(text)).toMatch(/<g aria-hidden="true" style="user-select:none"><text [^>]*rgb\(255,0,0\)/)
  })

  test('line ends: their kinds and sizes; the line stops under a pointed one', () => {
    // a line of 2 px along x to (100, 0): med is 3 × the width of at least 2 pt (8/3 px), so 8 px long, 8 px across
    const tri = lineEnd('triangle', 100, 0, 1, 0, 2)!
    expect(tri.d.slice(0, 3).map((s) => ('x' in s ? [Math.round(s.x), Math.round(s.y)] : null))).toEqual([[100, 0], [92, 4], [92, -4]])
    expect(tri.inset).toBeCloseTo(7.2)
    expect(lineEnd('triangle', 100, 0, 1, 0, 10, 'lg', 'sm')!.d.slice(0, 2).map((s) => ('x' in s ? [s.x, s.y] : null))).toEqual([[100, 0], [80, 25]])
    expect(lineEnd('arrow', 100, 0, 1, 0, 2)!.open).toBe(true)
    expect(lineEnd('oval', 100, 0, 1, 0, 2)!.inset).toBe(0)
    expect(lineEnd('none', 100, 0, 1, 0, 2)).toBeNull()
  })

  test('line ends drawn: the line shortened under the head, an open arrow stroked; a closed outline has none', async () => {
    const page = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 0 }, geom: 'line', stroke: { c: '#000000', w: 2, tail: 'triangle', head: 'arrow' } }]), opts)
    // (the page's white first)
    const [line, tail, head] = flat(page.items).filter((i): i is Path => i.t === 'path').slice(1)
    expect((line.d[1] as { x: number }).x).toBeCloseTo(100 - 7.2)
    expect(tail.fill).toBeDefined()
    expect(head.stroke).toBeDefined()
    expect(head.fill).toBeUndefined()
    const closed = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 50 }, geom: 'rect', stroke: { c: '#000000', w: 2, tail: 'triangle' } }]), opts)
    expect(flat(closed.items).filter((i) => i.t === 'path').length).toBe(2)
  })

  test('a tiled picture is drawn as tiles of its own size, mirrored as asked; a pattern as its colors mixed', async () => {
    // a PNG header of 20 × 10 pixels (only the size is read for the tiles) and no resolution: 72 dpi
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 20, 0, 0, 0, 10, 8, 2, 0, 0, 0])
    const page = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 40, h: 20 }, geom: 'rect', fill: { t: 'img', target: 'a.png', tile: true, tiling: { tx: 0, ty: 0, sx: 0.75, sy: 0.75, flip: 'x' } } }]), { fonts: book(), part: async () => png })
    const images = flat(page.items).filter((i) => i.t === 'image')
    expect(images.length).toBe(4)
    const tiles = (((page.items[0] as Group).items[1] as Group).items[0] as Group).items[0] as Group
    expect(tiles.items.map((g) => (g as Group).transform)).toEqual([
      [1, 0, 0, 1, 0, 0],
      [-1, 0, 0, 1, 40, 0],
      [1, 0, 0, 1, 0, 10],
      [-1, 0, 0, 1, 40, 10],
    ])
    // an offset far away is whole periods away: the same tiles, at once
    const far = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 40, h: 20 }, geom: 'rect', fill: { t: 'img', target: 'a.png', tile: true, tiling: { tx: 1e18, ty: -1e18, sx: 0.75, sy: 0.75 } } }]), { fonts: book(), part: async () => png })
    expect(flat(far.items).filter((i) => i.t === 'image').length).toBeLessThanOrEqual(9)
    const patt = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 40, h: 20 }, geom: 'rect', fill: { t: 'solid', c: '#000000', patt: { prst: 'pct25', bg: '#ffffff' } } }]), opts)
    expect((flat(patt.items)[1] as Path).fill).toEqual({ t: 'color', color: { r: 191, g: 191, b: 191, a: 1 } })
  })

  test('presets that were rectangles: an arc is open (its line ends drawn), a pie and a chord closed, brackets and braces', async () => {
    /** a preset's outline: the path of it that is stroked and no other */
    const outline = (geom: string, w: number, h: number, adj?: Record<string, number>) => shapeParts({ geom, adj }, w, h).filter((p) => p.stroke !== false).map((p) => p.d).join(' ')
    // a quarter from the top (270°) to the right (0°) of a circle of 100
    const arc = parsePath(outline('arc', 100, 100))
    expect(arc[0]).toEqual({ k: 'M', x: 50, y: 0 })
    expect(arc.at(-1)).toMatchObject({ x: 100, y: 50 })
    expect(arc.some((s) => s.k === 'Z')).toBe(false)
    // an ellipse's angles are seen from its centre: 45° on a 200 × 100 ellipse is on the diagonal
    const chord = parsePath(outline('chord', 200, 100, { adj1: 2700000, adj2: 5400000 }))
    expect((chord[0] as { x: number }).x - 100).toBeCloseTo((chord[0] as { y: number }).y - 50, 1)
    expect(outline('pie', 100, 100)).toMatch(/^M100 50 A50 50 0 1 1 50 0 L50 50 Z$/)
    expect(outline('frame', 100, 100)).toContain('M12.5 12.5')
    // an arc filled: its pie, under its open outline
    const filledArc = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 100, h: 100 }, geom: 'arc', fill: { t: 'solid', c: '#ff0000' }, stroke: { c: '#000000', w: 1 } }]), opts)
    const [, pie, line] = flat(filledArc.items).filter((i): i is Path => i.t === 'path')
    expect(pie.d.some((s) => s.k === 'L' && s.x === 50 && s.y === 50)).toBe(true)
    expect(pie.fill).toBeDefined()
    expect(line.d.some((s) => s.k === 'Z')).toBe(false)
    for (const g of ['leftBracket', 'rightBracket', 'leftBrace', 'rightBrace', 'bracketPair', 'blockArc']) expect([g, outline(g, 40, 100)]).not.toEqual([g, outline('rect', 40, 100)])
    // a right brace is a left one mirrored
    const points = (d: string, x: (v: number) => number) => parsePath(d).flatMap((s) => ('x' in s ? [`${x(s.x).toFixed(1)} ${s.y.toFixed(1)}`] : [])).sort()
    expect(points(outline('rightBrace', 40, 100), (x) => 40 - x)).toEqual(points(outline('leftBrace', 40, 100), (x) => x))
  })

  test('a transparent picture casts the shadow of what it shows, blurred; an opaque one that of its frame', async () => {
    // 4 × 2 pixels: the left half opaque red, the right half transparent
    const rgba = (px: number[][]) => {
      const raw: number[] = []
      for (const row of px) raw.push(0, ...row)
      return new Uint8Array(raw)
    }
    const png = async (w: number, h: number, raw: Uint8Array) => {
      const { crc32 } = await import('../src/core/zipwrite')
      const z = new Uint8Array(await new Response(new Blob([raw as Uint8Array<ArrayBuffer>]).stream().pipeThrough(new CompressionStream('deflate') as unknown as TransformStream<Uint8Array, Uint8Array>)).arrayBuffer())
      const chunk = (t: string, d: Uint8Array) => {
        const o = new Uint8Array(12 + d.length)
        const v = new DataView(o.buffer)
        v.setUint32(0, d.length)
        for (let i = 0; i < 4; i++) o[4 + i] = t.charCodeAt(i)
        o.set(d, 8)
        v.setUint32(8 + d.length, crc32(o.subarray(4, 8 + d.length)))
        return o
      }
      const head = new Uint8Array(13)
      new DataView(head.buffer).setUint32(0, w)
      new DataView(head.buffer).setUint32(4, h)
      head.set([8, 6, 0, 0, 0], 8)
      return new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...chunk('IHDR', head), ...chunk('IDAT', z), ...chunk('IEND', new Uint8Array(0))])
    }
    const red = [255, 0, 0, 255]
    const none = [0, 0, 0, 0]
    const half = await png(4, 2, rgba([[...red, ...red, ...none, ...none], [...red, ...red, ...none, ...none]]))
    const sh = await pictureShadow({ bytes: half, type: 'image/png' }, { r: 0, g: 0, b: 0, a: 0.5 }, 0, 40, 20)
    if (!sh || sh === 'opaque') throw new Error('no shadow')
    expect(sh).toMatchObject({ x: 0, y: 0, w: 40, h: 20 })
    const px = await decodePng(sh.image.bytes)
    // black where the picture is, at half the alpha; nothing where it is transparent (drawn 40 × 20: a pixel a px)
    expect([px.w, px.h]).toEqual([40, 20])
    expect([px.alpha![0], px.alpha![39]]).toEqual([128, 0])
    // blurred: it spreads past the picture
    const blurred = await pictureShadow({ bytes: half, type: 'image/png' }, { r: 0, g: 0, b: 0, a: 1 }, 10, 40, 20)
    if (!blurred || blurred === 'opaque') throw new Error('no shadow')
    expect(blurred.x).toBeLessThan(0)
    expect(blurred.w).toBeGreaterThan(40)
    // the same picture at another size: another shadow, under another key
    const wide = await pictureShadow({ bytes: half, type: 'image/png', key: 'p' }, { r: 0, g: 0, b: 0, a: 1 }, 10, 80, 20)
    const narrow = await pictureShadow({ bytes: half, type: 'image/png', key: 'p' }, { r: 0, g: 0, b: 0, a: 1 }, 10, 8, 4)
    if (!wide || wide === 'opaque' || !narrow || narrow === 'opaque') throw new Error('no shadow')
    expect(wide.image.key).not.toBe(narrow.image.key)
    // sizes and blurs that pad to the same pixels are other shadows all the same
    const a1 = await pictureShadow({ bytes: half, type: 'image/png', key: 'p' }, { r: 0, g: 0, b: 0, a: 1 }, 10, 40, 20)
    const a2 = await pictureShadow({ bytes: half, type: 'image/png', key: 'p' }, { r: 0, g: 0, b: 0, a: 1 }, 9, 42, 22)
    if (!a1 || a1 === 'opaque' || !a2 || a2 === 'opaque') throw new Error('no shadow')
    expect(a1.image.key).not.toBe(a2.image.key)
    // a blur far past the picture is bounded work
    const t0 = performance.now()
    expect(await pictureShadow({ bytes: half, type: 'image/png' }, { r: 0, g: 0, b: 0, a: 1 }, 1e9, 0.001, 0.001)).not.toBeNull()
    expect(performance.now() - t0).toBeLessThan(2000)
    // cut to an ellipse: its corners cast nothing
    // (one pixel transparent: an opaque picture casts its frame's shadow, cut as the frame is)
    const full = await png(4, 4, rgba([0, 1, 2, 3].map((r) => (r === 3 ? [...red, ...red, ...red, ...none] : [...red, ...red, ...red, ...red]))))
    const ellipse = { name: 'ellipse', inside: (u: number, v: number) => (u - 0.5) ** 2 + (v - 0.5) ** 2 <= 0.25 }
    const round = await pictureShadow({ bytes: full, type: 'image/png', key: 'f' }, { r: 0, g: 0, b: 0, a: 1 }, 0, 4, 4, ellipse)
    if (!round || round === 'opaque') throw new Error('no shadow')
    const rp = await decodePng(round.image.bytes)
    expect([rp.alpha![0], rp.alpha![5]]).toEqual([0, 255])
    // another cut, another key
    const square = await pictureShadow({ bytes: full, type: 'image/png', key: 'f' }, { r: 0, g: 0, b: 0, a: 1 }, 0, 4, 4, { name: 'roundRect', inside: () => true })
    if (!square || square === 'opaque') throw new Error('no shadow')
    expect(square.image.key).not.toBe(round.image.key)
    // stretched to 80 × 8: as far past the picture down as across
    const stretched = await pictureShadow({ bytes: half, type: 'image/png' }, { r: 0, g: 0, b: 0, a: 1 }, 10, 80, 8)
    if (!stretched || stretched === 'opaque') throw new Error('no shadow')
    expect(stretched.x).toBeCloseTo(-10, 0)
    expect(stretched.y).toBeCloseTo(-10, 0)
    const opaque = await png(1, 1, rgba([[...red]]))
    expect(await pictureShadow({ bytes: opaque, type: 'image/png' }, { r: 0, g: 0, b: 0, a: 1 }, 4, 10, 10)).toBe('opaque')
    // drawn: the opaque one's frame as rings under it, the transparent one's own shadow as a picture
    const pic = (bytes: Uint8Array) => slidePage(slide([{ t: 'pic', box: { x: 0, y: 0, w: 40, h: 20 }, target: 'p.png', shadow: { c: '#000000', blur: 4, dx: 2, dy: 2 } }]), { fonts: book(), part: async () => bytes })
    const framed = flat((await pic(opaque)).items)
    expect(framed.filter((i) => i.t === 'image').length).toBe(1)
    expect(framed.filter((i) => i.t === 'path' && !!i.stroke).length).toBeGreaterThan(0)
    const cast = flat((await pic(half)).items).filter((i): i is Extract<DrawItem, { t: 'image' }> => i.t === 'image')
    expect(cast.length).toBe(2)
    expect(cast[0].image.type).toBe('image/png')
    // cropped: an RGBA picture whose pixels are all opaque still casts its frame's shadow
    const rgbaOpaque = await png(1, 1, rgba([[...red]]))
    const cropped = flat((await slidePage(slide([{ t: 'pic', box: { x: 0, y: 0, w: 40, h: 20 }, target: 'p.png', crop: [0.1, 0, 0, 0], shadow: { c: '#000000', blur: 4, dx: 2, dy: 2 } }]), { fonts: book(), part: async () => rgbaOpaque })).items)
    expect(cropped.filter((i) => i.t === 'path' && !!i.stroke).length).toBeGreaterThan(0)
    // a shape filled with a picture: its shadow's rings grow past its outline (not clipped to it)
    const filled = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 40, h: 20 }, geom: 'ellipse', fill: { t: 'img', target: 'p.png' }, shadow: { c: '#000000', blur: 8, dx: 0, dy: 0 } }]), { fonts: book(), part: async () => rgbaOpaque })
    const shadowGroup = ((filled.items[0] as Group).items[1] as Group).items[0] as Group
    const clipped = (items: DrawItem[]): boolean => items.some((i) => i.t === 'group' && (!!i.clip || clipped(i.items)))
    expect(clipped(shadowGroup.items)).toBe(false)
    expect(flat(shadowGroup.items).some((i) => i.t === 'path' && (i.stroke?.width ?? 0) > 0)).toBe(true)
  })

  test('a notes page: the slide smaller, framed, its notes under it in 12 pt', async () => {
    const page: Page = { w: 400, h: 300, items: [{ t: 'path', d: rectPath(0, 0, 400, 300), fill: { t: 'color', color: { r: 0, g: 0, b: 255, a: 1 } } }, { t: 'link', x: 0, y: 0, w: 10, h: 10, url: 'https://example.com/' }], title: 'One' }
    const notes = await notesPage(page, 'first\nsecond', { fonts: new FontBook([{ family: 'Calibri', src: EM }]) })
    expect(notes).toMatchObject({ w: 720, h: 960, title: 'One' })
    const slideGroup = notes.items[1] as Group
    // fitted to the top 576 × 360 px (0.8 of the page across, 0.375 down): 4:3 is as high as that
    expect(slideGroup.transform![0]).toBeCloseTo(360 / 300)
    expect(slideGroup.transform![4]).toBeCloseTo(72 + (576 - 480) / 2)
    expect(flat(notes.items).some((i) => i.t === 'link')).toBe(false)
    const lines = flat(notes.items).filter((i): i is Text => i.t === 'text')
    expect(lines.map((t) => [t.text, t.size])).toEqual([
      ['first', 16],
      ['second', 16],
    ])
    // notes longer than their place are made smaller to fit it (under the slide, 0.45 of the page high)
    const long = await notesPage(page, Array.from({ length: 60 }, (_, i) => `line ${i}`).join('\n'), { fonts: new FontBook([{ family: 'Calibri', src: EM }]) })
    const set = flat(long.items).filter((i): i is Text => i.t === 'text')
    expect(set.length).toBe(60)
    expect(set[0].size).toBeLessThan(16)
    expect(Math.max(...set.map((t) => t.y))).toBeLessThan(960 * 0.45 + 1)
  })
})

describe('PDF files: outline, links between pages, notes pages, a host\'s backend', () => {
  const page = (items: DrawItem[] = [], over: Partial<Page> = {}): Page => ({ w: 100, h: 200, items, ...over })

  test('a nested outline from the pages\' headings; a page with a title only is one bookmark', async () => {
    const pdf = latin1(
      await writePdf([
        page([], { outline: [{ title: 'Chapter', level: 0 }, { title: 'Part', level: 1, y: 100 }, { title: 'Deep', level: 2 }] }),
        page([], { outline: [{ title: 'Part two', level: 1 }] }),
        page([], { title: 'Appendix' }),
      ]),
    )
    const entry = (t: string) => new RegExp(`(\\d+) 0 obj\\n<<\\/Title \\(${t}\\)([^\\n]*)>>`).exec(pdf)!
    const [chapter, part, deep, part2, appendix] = ['Chapter', 'Part', 'Deep', 'Part two', 'Appendix'].map(entry)
    expect(chapter[2]).toContain(`/First ${part[1]} 0 R/Last ${part2[1]} 0 R/Count 3`)
    expect(part[2]).toContain(`/Next ${part2[1]} 0 R/First ${deep[1]} 0 R`)
    expect(deep[2]).toContain(`/Parent ${part[1]} 0 R`)
    // 100 px from the top of a 200 px page: 75 pt from its bottom
    expect(part[2]).toMatch(/\/XYZ null 75 null\]$/)
    expect(appendix[2]).toContain(`/Prev ${chapter[1]} 0 R`)
    expect(/\/Type\/Outlines\/First (\d+) 0 R\/Last (\d+) 0 R\/Count 5/.exec(pdf)!.slice(1)).toEqual([chapter[1], appendix[1]])
  })

  test('a link to a page of the file goes there; one to no page is left out', async () => {
    const link = (p: number): DrawItem => ({ t: 'link', x: 0, y: 0, w: 10, h: 10, url: '', dest: { page: p, y: 40 } })
    const pdf = latin1(await writePdf([page([link(1), link(5)]), page()]))
    const second = /\/Kids\[(\d+) 0 R (\d+) 0 R\]/.exec(pdf)![2]
    expect(pdf).toContain(`/Dest[${second} 0 R/XYZ null 120 null]`)
    expect(pdf.match(/\/Subtype\/Link/g)?.length).toBe(1)
  })

  test('the engine: notes pages after the slides or instead, links between slides kept as links between pages', async () => {
    const body = '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rIdS" action="ppaction://hlinksldjump"/></a:rPr><a:t>to the fourth</a:t></a:r></a:p></p:txBody>'
    const { engine } = await open(deck(sp(50, 0, 0, 400, 100, '', body), 1, `<Relationship Id="rIdS" Type="${R}/slide" Target="slide4.xml"/>`))
    const pdf = async (o: object) => latin1(new Uint8Array(await ((await engine.call('pdf', [o])) as Blob).arrayBuffer()))
    const kids = (s: string) => /\/Kids\[([^\]]*)\]/.exec(s)![1].split(' 0 R').map((k) => k.trim()).filter(Boolean)
    const all = await pdf({})
    expect(kids(all).length).toBe(5)
    expect(all).toContain(`/Dest[${kids(all)[3]} 0 R/XYZ`)
    // the fourth slide not written: the link goes nowhere
    expect(await pdf({ slides: [0, 1] })).not.toContain('/Subtype/Link')
    const withNotes = await pdf({ notes: true })
    expect(kids(withNotes).length).toBe(10)
    // a bookmark per slide title, on the slide's page: its notes page after the slides is no second one
    const marks = (s: string) => [...s.matchAll(/<<\/Title [^\n]*\/Dest\[(\d+) 0 R/g)].map((m) => m[1])
    expect(marks(all).length).toBeGreaterThan(0)
    expect(marks(withNotes).length).toBe(marks(all).length)
    expect(marks(withNotes).every((ref) => kids(withNotes).indexOf(ref) < 5)).toBe(true)
    // a notes page is 720 × 960 px: 540 × 720 pt
    expect(withNotes.match(/\/MediaBox\[0 0 540 720\]/g)?.length).toBe(5)
    const only = await pdf({ notes: 'only', slides: [0] })
    expect(kids(only).length).toBe(1)
    // instead of the slides, the notes pages are what the bookmarks go to
    expect(marks(await pdf({ notes: 'only' })).length).toBe(marks(all).length)
    expect(only).toContain('/MediaBox[0 0 540 720]')
    expect(only).not.toContain('/Subtype/Link')
  })

  test('pages for a host\'s backend: plain objects with each font once, read back and written alike; the engine\'s PDF backend', async () => {
    const { engine } = await open(zipSync(SAMPLE()))
    const portable = (await engine.call('pages', [{ slides: [0, 1] }])) as PortablePages
    expect(portable.pages.length).toBe(2)
    expect(portable.fonts.length).toBe(1)
    expect(portable.fonts[0]).toMatchObject({ family: 'Test Em', weight: 400, italic: false })
    // structured clone: what crosses from a worker to its host
    const cloned = structuredClone(portable)
    const text = flat(cloned.pages[0].items as DrawItem[]).find((i) => i.t === 'text') as unknown as { font: number }
    expect(text.font).toBe(0)
    const pages = await fromPortable(cloned)
    const pdf = latin1(await writePdf(pages))
    expect(pdf).toContain('/FontFile2')
    expect(pageToSvg(pages[0])).toContain("font-family=\"'Test Em'\"")
    expect(toPortable(pages).fonts.length).toBe(1)
    // a backend of the host's own writes the engine's PDF
    let seen = 0
    engine.pdfBackend = (p, info) => {
      seen = p.length
      return new TextEncoder().encode(`%PDF-host ${info.title}`)
    }
    const blob = (await engine.call('pdf', [{ slides: [2], title: 'T' }])) as Blob
    expect(seen).toBe(1)
    expect(blob.type).toBe('application/pdf')
    expect(await blob.text()).toBe('%PDF-host T')
  })
})

describe('what a file may ask for: names that are no names, tiles and shadows without end', () => {
  const slide = (els: SlideModel['els']): SlideModel => ({ index: 0, w: 400, h: 300, els })
  // a PNG header of 1 × 1 pixels (only the size is read for the tiles) and no resolution: 72 dpi
  const dot = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1, 8, 2, 0, 0, 0])
  const tiled = (w: number, h: number, algn?: string): SlideEl => ({ t: 'shape', box: { x: 0, y: 0, w, h }, geom: 'rect', fill: { t: 'img', target: 'a.png', tile: true, tiling: { tx: 0, ty: 0, sx: 0.75, sy: 0.75, ...(algn ? { algn } : {}) } } })
  const images = (page: Page) => flat(page.items).filter((i): i is Extract<DrawItem, { t: 'image' }> => i.t === 'image')
  const STRETCHED = 'A tiled picture of too many tiles is stretched over its shape'

  test('an alignment or a pattern named as what every object has (constructor, __proto__) is one that is not known', async () => {
    const shadowed = (algn?: string): SlideEl => ({ t: 'shape', box: { x: 10, y: 10, w: 40, h: 20 }, geom: 'rect', fill: { t: 'solid', c: '#ff0000' }, shadow: { c: '#000000', blur: 0, dx: 0, dy: 0, sx: 2, sy: 2, ...(algn ? { algn } : {}) } })
    const plain = await slidePage(slide([shadowed()]), opts)
    for (const name of ['constructor', '__proto__', 'toString', 'hasOwnProperty']) {
      // tiles: from the top left corner
      expect(images(await slidePage(slide([tiled(4, 2, name)]), { fonts: book(), part: async () => dot })).length).toBe(8)
      // a shadow: scaled about the bottom, as one that names no point
      expect(await slidePage(slide([shadowed(name)]), opts)).toEqual(plain)
      // a pattern: half of each color
      const patt = await slidePage(slide([{ t: 'shape', box: { x: 0, y: 0, w: 40, h: 20 }, geom: 'rect', fill: { t: 'solid', c: '#000000', patt: { prst: name, bg: '#ffffff' } } }]), opts)
      expect((flat(patt.items)[1] as Path).fill).toEqual({ t: 'color', color: { r: 128, g: 128, b: 128, a: 1 } })
    }
  })

  test('tiles are counted over a slide, and over the slides of an export: past what they may be, a picture is stretched', async () => {
    const warnings: string[] = []
    const o = { fonts: book(), part: async () => dot, onWarning: (w: string) => warnings.push(w) }
    // 64 × 64 tiles of a pixel: as many as one shape may have; a slide may have four times that
    const five = await slidePage(slide(Array.from({ length: 5 }, () => tiled(64, 64))), o)
    expect(images(five).length).toBe(4 * 4096 + 1)
    expect(warnings).toEqual([STRETCHED])
    // the slides of an export share the count: 4096 are left of it here
    const share = slideShare()
    share.tiles = 63 * 4096
    const last = await slidePage(slide([tiled(64, 64), tiled(4, 2)]), { ...o, share })
    expect(images(last).length).toBe(4096 + 1)
    expect(share.tiles).toBe(64 * 4096)
    // a slide drawn on its own counts from nothing
    expect(images(await slidePage(slide([tiled(4, 2)]), o)).length).toBe(8)
  })

  test('the shadow of a picture drawn the same way again is worked out once, on a slide and over an export', async () => {
    // 4 × 2 pixels of RGBA, the right half transparent
    const rows = new Uint8Array([0, 255, 0, 0, 255, 255, 0, 0, 255, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 0, 0, 255, 255, 0, 0, 255, 0, 0, 0, 0, 0, 0, 0, 0])
    const chunk = (t: string, d: Uint8Array) => {
      const o = new Uint8Array(12 + d.length)
      const v = new DataView(o.buffer)
      v.setUint32(0, d.length)
      for (let i = 0; i < 4; i++) o[4 + i] = t.charCodeAt(i)
      o.set(d, 8)
      v.setUint32(8 + d.length, crc32(o.subarray(4, 8 + d.length)) >>> 0)
      return o
    }
    const half = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...chunk('IHDR', new Uint8Array([0, 0, 0, 4, 0, 0, 0, 2, 8, 6, 0, 0, 0])), ...chunk('IDAT', zlibSync(rows)), ...chunk('IEND', new Uint8Array(0))])
    const pic = (x: number, w = 40): SlideEl => ({ t: 'pic', box: { x, y: 0, w, h: 20 }, target: 'p.png', shadow: { c: '#000000', blur: 4, dx: 2, dy: 2 } })
    const share = slideShare()
    const o = { fonts: book(), part: async () => half, share }
    const cast = (page: Page) => images(page).filter((i) => i.image.key?.includes('#shadow'))
    const twice = cast(await slidePage(slide([pic(0), pic(100)]), o))
    expect(twice.length).toBe(2)
    expect(twice[1].image).toBe(twice[0].image)
    expect(share.shadows.size).toBe(1)
    // on the next slide of the export
    expect(cast(await slidePage(slide([pic(50)]), o))[0].image).toBe(twice[0].image)
    // at another size it is another shadow
    expect(cast(await slidePage(slide([pic(0, 80)]), o))[0].image).not.toBe(twice[0].image)
    expect(share.shadows.size).toBe(2)
    // slides drawn on their own share nothing
    const alone = { fonts: book(), part: async () => half }
    expect(cast(await slidePage(slide([pic(0)]), alone))[0].image).not.toBe(cast(await slidePage(slide([pic(0)]), alone))[0].image)
  })
})
