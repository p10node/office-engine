/** Shapes, pictures and cells of a slide as the browser paints them: colors, fills, hidden objects, effects, paths. */
import { describe, expect, test } from 'bun:test'
import { readFileSync, writeFileSync } from 'node:fs'
import type { Locator } from 'playwright-core'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { png } from '../test/iwork-builder'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const xfrm = (x: number, y: number, w = 160, h = 110) => `<a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`
const rgb = (hex: string) => `<a:srgbClr val="${hex}"/>`
const solid = (hex: string) => `<a:solidFill>${rgb(hex)}</a:solidFill>`
const prst = (name: string) => `<a:prstGeom prst="${name}"><a:avLst/></a:prstGeom>`
const patt = (p: string) => `<a:pattFill prst="${p}"><a:fgClr>${rgb('000000')}</a:fgClr><a:bgClr>${rgb('FFFFFF')}</a:bgClr></a:pattFill>`
const text = (t: string) => `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" b="1"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:rPr><a:t>${t}</a:t></a:r></a:p></p:txBody>`
const sp = (id: number, at: string, spPr: string, extra = '', attrs = '', geom = prst('rect'), style = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"${attrs}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${at}${geom}${spPr}</p:spPr>${style}${extra}</p:sp>`
const pic = (id: number, at: string, blip = '', geom = prst('rect'), line = '') =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="P${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdP">${blip}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${at}${geom}${line}</p:spPr></p:pic>`
const pt = (x: number, y: number) => `<a:pt x="${x}" y="${y}"/>`
const CHEVRON =
  `<a:custGeom><a:avLst/><a:gdLst/><a:pathLst><a:path w="200" h="120" stroke="0"><a:moveTo>${pt(0, 0)}</a:moveTo><a:lnTo>${pt(200, 0)}</a:lnTo><a:lnTo>${pt(200, 120)}</a:lnTo><a:lnTo>${pt(0, 120)}</a:lnTo><a:close/></a:path>` +
  `<a:path w="200" h="120" fill="none"><a:moveTo>${pt(20, 100)}</a:moveTo><a:lnTo>${pt(100, 20)}</a:lnTo><a:lnTo>${pt(180, 100)}</a:lnTo></a:path></a:pathLst></a:custGeom>`
const square = (at: number) => `<a:path w="100" h="100"><a:moveTo>${pt(at, at)}</a:moveTo><a:lnTo>${pt(at + 60, at)}</a:lnTo><a:lnTo>${pt(at + 60, at + 60)}</a:lnTo><a:lnTo>${pt(at, at + 60)}</a:lnTo><a:close/></a:path>`
const SQUARES = `<a:custGeom><a:pathLst>${square(0)}${square(40)}</a:pathLst></a:custGeom>`
const STYLE = '<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
const cell = (t: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${t}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`
const TABLE =
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="40" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${emu(40)}" y="${emu(560)}"/><a:ext cx="${emu(480)}" cy="${emu(90)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="${emu(240)}"/><a:gridCol w="${emu(240)}"/></a:tblGrid>` +
  `<a:tr h="${emu(30)}">${cell('Header')}${cell('row')}</a:tr><a:tr h="${emu(30)}">${cell('band 1')}${cell('x')}</a:tr><a:tr h="${emu(30)}">${cell('band 2')}${cell('y')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

const SLIDE =
  sp(10, xfrm(40, 30), solid('4472C4'), text('HIDDEN SHAPE'), ' hidden="1"') +
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${solid('00B050')}</p:grpSpPr>${sp(21, xfrm(220, 30), '<a:grpFill/>', text('grpFill'))}</p:grpSp>` +
  sp(30, xfrm(400, 30), '', text('default style'), '', prst('rect'), STYLE) +
  sp(31, xfrm(580, 30), patt('wdUpDiag'), text('wdUpDiag')) +
  sp(32, xfrm(760, 30), patt('smCheck'), '', '', prst('ellipse')) +
  sp(33, xfrm(940, 30), patt('horzBrick'), '', '', prst('triangle')) +
  pic(50, xfrm(40, 180)) +
  pic(51, xfrm(220, 180), '<a:grayscl/>') +
  pic(52, xfrm(400, 180), '<a:alphaModFix amt="20000"/>') +
  pic(53, xfrm(580, 180), `<a:duotone><a:prstClr val="black"/>${rgb('FFC000')}</a:duotone>`) +
  pic(54, xfrm(760, 180), '<a:biLevel thresh="50000"/>') +
  pic(55, xfrm(940, 180), '<a:lum bright="70000" contrast="-70000"/>') +
  pic(56, xfrm(40, 310), '', prst('triangle'), `<a:ln w="38100">${solid('000000')}</a:ln>`) +
  pic(57, xfrm(220, 310), '', prst('hexagon')) +
  pic(58, xfrm(400, 310), '', prst('snip1Rect')) +
  pic(59, xfrm(580, 310), '', CHEVRON) +
  sp(60, xfrm(40, 440, 200, 100), `${solid('FFFF00')}<a:ln w="38100">${solid('000000')}</a:ln>`, '', '', CHEVRON) +
  sp(61, xfrm(260, 440), solid('4472C4'), '', '', prst('can')) +
  pic(62, xfrm(440, 440), '', prst('can')) +
  pic(63, xfrm(620, 440), '', SQUARES) +
  pic(64, xfrm(800, 440), '<a:alphaModFix amt="20000"/>', prst('rect'), '<a:effectLst><a:outerShdw dist="95250" dir="2700000"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>') +
  TABLE

const open = async (shapes = SLIDE, change?: (z: Record<string, Uint8Array<ArrayBuffer>>) => void) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const s = 'ppt/slides/slide1.xml'
  z[s] = strToU8(strFromU8(z[s]).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${shapes}</p:spTree>`))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/p.png"/></Relationships>'))
  z['ppt/media/p.png'] = png(64, 44, [220, 40, 40], [30, 90, 220]) as Uint8Array<ArrayBuffer>
  change?.(z)
  const file = Buffer.from(zipSync(z))
  return viewer({ src: 'gen/paint.pptx' }, { setup: (v) => v.page.route('**/gen/paint.pptx', (r) => r.fulfill({ body: file })) })
}

/** the color of a place of a slide drawn in `frame` (px of the slide), from a screenshot of it */
async function colors(frame: Locator, file?: string) {
  const shot = await frame.screenshot()
  if (file) writeFileSync(file, shot)
  const px = await decodePng(new Uint8Array(shot))
  const inner = frame.locator('.de-slide-inner')
  const slide = (await inner.boundingBox())!
  const f = (await frame.boundingBox())!
  const k = slide.width / (await inner.evaluate((e) => (e as HTMLElement).offsetWidth))
  return (x: number, y: number) => {
    const i = (Math.round(y * k + slide.y - f.y) * px.w + Math.round(x * k + slide.x - f.x)) * px.channels
    return [px.color[i], px.color[i + 1], px.color[i + 2]]
  }
}

describe('the paint of a slide', () => {
  test('each row shows as the file says it', async () => {
    const v = await open()
    const frame = v.page.locator('.de-slide-frame').first()
    await frame.locator('[data-top="59"] img').waitFor()
    await v.page.waitForTimeout(300)
    expect(await frame.textContent()).not.toContain('HIDDEN SHAPE')
    expect(await frame.locator('[data-top="10"]').count()).toBe(0)
    const at = await colors(frame, process.env.PAINT_SHOT)
    // grpFill: the group's green
    expect(at(230, 40)).toEqual([0, 176, 80])
    // gray; transparent (nearly the white under it); cut to a triangle (white beside its top)
    const [r, g, b] = at(300, 235)
    expect(r === g && g === b).toBe(true)
    expect(at(480, 235)[1]).toBeGreaterThan(200)
    expect(at(50, 320)).toEqual([255, 255, 255])
    expect(at(120, 390)).not.toEqual([255, 255, 255])
    // the custom shape: yellow to its edge without an outline, nothing cut out under the chevron
    expect(at(41, 500)).toEqual([255, 255, 0])
    expect(at(140, 500)).toEqual([255, 255, 0])
    // a cylinder has no hole under its lid, as a shape or as a picture; the lid is lighter
    expect(at(340, 461)).toEqual([143, 170, 220])
    expect(at(340, 500)).toEqual([68, 114, 196])
    expect(at(480, 461)).not.toEqual([255, 255, 255])
    // two paths cut to what both enclose: where they overlap too, and nothing outside
    expect(at(700, 495)).not.toEqual([255, 255, 255])
    expect(at(765, 450)).toEqual([255, 255, 255])
    // the shadow of a see-through picture is as faint as it
    expect(at(965, 555)[0]).toBeGreaterThan(180)
    // the pattern has both its colors
    const stripe = Array.from({ length: 16 }, (_, i) => at(600 + i, 45)[0])
    expect(Math.min(...stripe)).toBeLessThan(80)
    expect(Math.max(...stripe)).toBeGreaterThan(180)
    expect(await frame.locator('[data-top="40"] .de-txt span').first().evaluate((e) => getComputedStyle(e).color)).toBe('rgb(255, 255, 255)')
    // one filter for each recolored picture drawn, under ids of their own (the thumbnail repeats them)
    const ids = await v.page.evaluate(() => [...document.querySelectorAll('filter')].map((e) => e.id))
    expect(ids.length).toBeGreaterThanOrEqual(4)
    expect(new Set(ids).size).toBe(ids.length)
    expect(v.errors).toEqual([])
  })

  test('a brighter or darker picture has the brightness added, with a contrast too, in a shape and as the background (#1790)', async () => {
    // what PowerPoint makes of the grays 54, 103, 152 and 201 of a picture that runs from 5 to 250
    const LUM: [attrs: string, grays: number[]][] = [
      ['bright="20000"', [105, 154, 203, 252]],
      ['bright="-50000"', [0, 0, 25, 74]],
      ['bright="70000" contrast="-70000"', [221, 236, 251, 255]],
      ['bright="20000" contrast="40000"', [73, 155, 236, 255]],
    ]
    const fill = (lum: string) => `<a:blipFill><a:blip r:embed="rIdP"><a:lum ${lum}/></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
    const shapes = LUM.map(([lum], i) => pic(50 + i, xfrm(40, 40 + i * 120, 480, 80), `<a:lum ${lum}/>`) + sp(60 + i, xfrm(640, 40 + i * 120, 480, 80), fill(lum))).join('')
    const v = await open(shapes, (z) => {
      z['ppt/media/p.png'] = png(480, 8, [5, 5, 5], [250, 250, 250]) as Uint8Array<ArrayBuffer>
      const s = 'ppt/slides/slide1.xml'
      z[s] = strToU8(strFromU8(z[s]).replace(/<p:cSld([^>]*)>(<p:bg>.*?<\/p:bg>)?/s, `<p:cSld$1><p:bg><p:bgPr>${fill('bright="-20000"')}<a:effectLst/></p:bgPr></p:bg>`))
    })
    const frame = v.page.locator('.de-slide-frame').first()
    await frame.locator('[data-top="53"] img').waitFor()
    await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame [data-de-painting]'))
    await v.page.waitForTimeout(300)
    const at = await colors(frame, process.env.LUM_SHOT)
    const off = (seen: number[][], office: number[]) => Math.max(...seen.flatMap((c, i) => c.map((x) => Math.abs(x - office[i]))))
    LUM.forEach(([lum, grays], i) => {
      for (const x of [40, 640]) expect([lum, x, off(grays.map((_, k) => at(x + (k + 1) * 96, 80 + i * 120)), grays) <= 3]).toEqual([lum, x, true])
    })
    // the background, under the shapes
    expect(off([1, 2, 3, 4].map((k) => at(k * 256, 600)), [3, 52, 101, 150])).toBeLessThanOrEqual(3)
    expect(v.errors).toEqual([])
  })

  test('a flipped rectangle without an outline is filled as one that has it (#833)', async () => {
    const flips = ['', ' flipH="1"', ' flipV="1"', ' flipH="1" flipV="1"']
    // red to blue, across or down
    const lin = (ang: number, attr: string) => `<a:gradFill${attr}><a:gsLst><a:gs pos="0">${rgb('FF0000')}</a:gs><a:gs pos="100000">${rgb('0000FF')}</a:gs></a:gsLst><a:lin ang="${ang}"/></a:gradFill>`
    const img = (attr: string) => `<a:blipFill${attr}><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
    const rows = [lin(0, ' rotWithShape="1"'), lin(0, ' rotWithShape="0"'), lin(5400000, ''), lin(5400000, ' rotWithShape="0"'), img(' rotWithShape="1"'), img(' rotWithShape="0"')]
    const line = `<a:ln w="9525">${solid('000000')}</a:ln>`
    const put = (id: number, x: number, y: number, flip: string, spPr: string) => sp(id, xfrm(x, y, 100, 60).replace('<a:xfrm', `<a:xfrm${flip}`), spPr, id === 101 ? text('ABC') : '')
    const v = await open(rows.flatMap((f, i) => flips.flatMap((flip, j) => [put(100 + i * 10 + j, 20 + j * 260, 20 + i * 90, flip, f), put(200 + i * 10 + j, 140 + j * 260, 20 + i * 90, flip, f + line)])).join(''))
    const frame = v.page.locator('.de-slide-frame').first()
    await frame.locator('[data-top="253"]').waitFor()
    await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame [data-de-painting]'))
    await v.page.waitForTimeout(300)
    /** where the red is: the corners, from the top left, with more red than blue */
    const corners = (at: (x: number, y: number) => number[], x: number, y: number) => [[10, 8], [90, 8], [10, 52], [90, 52]].map(([dx, dy]) => (at(x + dx, y + dy)[0] > at(x + dx, y + dy)[2] ? 'R' : 'B')).join('')
    // (the thumbnail is drawn the same way)
    for (const [k, at] of [await colors(frame, process.env.FLIP_SHOT), await colors(v.page.locator('.de-thumb').first())].entries()) {
      const seen = rows.map((_, i) => flips.map((_, j) => corners(at, 20 + j * 260, 20 + i * 90)))
      expect([k, seen]).toEqual([k, [
        ['RBRB', 'BRBR', 'RBRB', 'BRBR'],
        ['RBRB', 'RBRB', 'RBRB', 'RBRB'],
        ['RRBB', 'RRBB', 'BBRR', 'BBRR'],
        ['RRBB', 'RRBB', 'RRBB', 'RRBB'],
        ['RBRB', 'BRBR', 'RBRB', 'BRBR'],
        ['RBRB', 'RBRB', 'RBRB', 'RBRB'],
      ]])
      // with an outline: the same
      for (const i of [0, 1, 2, 3, 4, 5]) expect(flips.map((_, j) => corners(at, 140 + j * 260, 20 + i * 90))).toEqual(seen[i])
    }
    // its text is not mirrored
    const mirrored = await frame.locator('[data-top="101"] .de-txt span').first().evaluate((e) => {
      let m = new DOMMatrix()
      for (let x: Element | null = e; x && !x.matches('.de-slide-frame'); x = x.parentElement) m = new DOMMatrix(getComputedStyle(x).transform).multiply(m)
      return m.a * m.d - m.b * m.c < 0
    })
    expect(mirrored).toBe(false)
    expect(v.errors).toEqual([])
  })
})
