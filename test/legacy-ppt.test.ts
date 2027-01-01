import { said } from './_gradient'
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'fs'
import { deflateSync } from 'node:zlib'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import { Cfb } from '../src/core/legacy/cfb'
import { pptToPptx } from '../src/core/legacy/ppt'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeCfb } from './cfb-writer'
import { cat, comment10, defaultMaster, filled, fixed, group, lined, oa, oaScheme, P, png, PptBuilder, progTag, rec, samplePpt, shape, TX, u16, u32 } from './ppt-builder'

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/legacy/${name}`, import.meta.url)))

async function openPpt(bytes: Uint8Array<ArrayBuffer>) {
  const engine = new Engine(() => {})
  const info = await engine.open(new Blob([bytes]), { name: 'deck.ppt' })
  const slides: SlideModel[] = []
  for (let i = 0; i < (info.pptx?.count ?? 0); i++) slides.push((await engine.call('pptx.slide', [i])) as SlideModel)
  return { engine, info, slides }
}

/** the converted package */
async function pptx(bytes: Uint8Array) {
  return ZipArchive.open(new BlobSource(await pptToPptx(Cfb.open(bytes))))
}

type Shape = Extract<SlideEl, { t: 'shape' }>
const shapes = (s: SlideModel) => s.els.filter((e): e is Shape => e.t === 'shape')
const textOf = (e: SlideEl | undefined) => (e && e.t === 'shape' ? (e.text?.paras.map((p) => p.runs.map((r) => r.text).join('')).join('\n') ?? '') : '')
const withText = (s: SlideModel, t: string) => shapes(s).find((e) => textOf(e) === t || textOf(e).startsWith(t))!
/** master units (576 per inch) → slide px (96 per inch) */
const px = (mu: number) => mu / 6

/** a deck with the default master and one slide of these shapes */
function oneSlide(shapesOf: (b: PptBuilder) => Uint8Array[], opts: { texts?: Parameters<PptBuilder['slide']>[0]['texts'] } = {}) {
  const b = new PptBuilder()
  b.master(defaultMaster())
  b.slide({ shapes: shapesOf(b), texts: opts.texts })
  return b
}

describe('PowerPoint 97-2003', () => {
  test('the sample deck: title master, bullets, numbering, link, shapes, picture, table, hidden slide, footers', async () => {
    const { info, slides } = await openPpt(samplePpt())
    expect(info.kind).toBe('pptx')
    expect(info.converted).toBe('ppt')
    expect(info.pptx).toMatchObject({ w: 960, h: 720, count: 5 })
    expect(slides.map((s) => !!s.hidden)).toEqual([false, false, false, false, true])

    // 1: the title master's gradient background and look; its main master's band is not drawn
    expect(slides[0].bg?.t).toBe('grad')
    expect(withText(slides[0], 'office-engine').text!.paras[0]).toMatchObject({ algn: 'center', runs: [{ text: 'office-engine', b: true, sz: 54, color: '#ffffff' }] })
    expect(textOf(shapes(slides[0])[1])).toBe('Progressive Office viewer for the browser')
    expect(shapes(slides[0]).some((e) => e.fill?.t === 'solid' && e.fill.c === '#2563eb')).toBe(false)

    // 2: bullets by level (master style, a Wingdings bullet), bold / colored / linked runs, numbering
    const s2 = slides[1]
    expect(shapes(s2)[0]).toMatchObject({ fill: { t: 'solid', c: '#2563eb' }, box: { y: px(4176), h: px(144) } })
    expect(textOf(withText(s2, 'Why'))).toBe('Why it is fast')
    const body = withText(s2, 'Lazy ZIP').text!
    expect(body.paras.map((p) => [p.bullet?.text, p.lvl ?? 0])).toEqual([
      ['•', 0],
      ['–', 1],
      ['•', 0],
      ['■', 1],
      ['•', 0],
    ])
    expect(body.paras[0]).toMatchObject({ marL: px(270), indent: -px(270) })
    expect(body.paras[1]).toMatchObject({ marL: px(558), indent: -px(270) })
    expect(body.paras[3].bullet?.color).toBe('#2563eb')
    expect(body.paras[0].runs.map((r) => [r.text, !!r.b, r.sz])).toEqual([
      ['Lazy ZIP: only the ', false, 28],
      ['central directory', true, 28],
      [' is read up front', false, 28],
    ])
    expect(body.paras[1].runs[0]).toMatchObject({ i: true, sz: 24 })
    expect(body.paras[2].runs[1]).toMatchObject({ text: 'Web Worker', color: '#c00000', u: true })
    expect(body.paras[4].runs[1]).toMatchObject({ text: 'example.com', href: 'https://example.com/office-engine', u: true })
    expect(withText(s2, 'Open').text!.paras.map((p) => p.bullet?.text)).toEqual(['1.', '2.', '3.'])
    // footers: the master's placeholders with this slide's values
    expect(textOf(withText(s2, 'office-engine sample'))).toBe('office-engine sample')
    expect(shapes(s2).map(textOf)).toContain('2')

    // 3: shapes
    const s3 = shapes(slides[2])
    expect(withText(slides[2], 'Rounded')).toMatchObject({ geom: 'roundRect', adj: { adj: 16667 }, fill: { t: 'solid', c: '#2563eb' } })
    expect(withText(slides[2], 'Rounded').text!.paras[0].runs[0]).toMatchObject({ b: true, color: '#ffffff' })
    expect(withText(slides[2], 'Oval')).toMatchObject({ geom: 'ellipse', fill: { c: '#10b981' }, stroke: { c: '#065f46', w: 25400 / 9525 } })
    const arrow = withText(slides[2], 'Arrow')
    expect(arrow.geom).toBe('rightArrow')
    expect(said(arrow.fill)).toBe('linear-gradient(180deg, #f59e0b 0%, #fef3c7 100%)')
    expect(withText(slides[2], 'A free text box').text!.paras[0].runs[1]).toMatchObject({ b: true, color: '#7c3aed', font: expect.stringContaining('Georgia') })
    const line = s3.find((e) => e.geom === 'line')!
    expect(line.stroke).toMatchObject({ c: '#dc2626', tail: 'triangle' })
    expect(line.stroke?.dash).toBeDefined()
    expect(s3.filter((e) => e.geom === 'custom').map((e) => e.fill?.t)).toEqual(['solid', 'none'])
    expect(s3.find((e) => e.geom === 'custom' && e.fill?.t === 'none')?.path).toContain('A')
    expect(withText(slides[2], 'Rotated').box.rot).toBe(345)
    const pic = slides[2].els.find((e) => e.t === 'pic')!
    expect(pic).toMatchObject({ t: 'pic', box: { x: px(3312), y: px(2160), w: px(1440), h: px(864) } })
    expect(pic.t === 'pic' && pic.crop?.map((v) => Math.round(v * 1000) / 1000)).toEqual([0.1, 0, 0, 0])
    expect(pic.t === 'pic' && pic.target).toMatch(/^ppt\/media\/image1\.png$/)

    // 4: a table stored as a group of cells: the group's coordinates scale them
    const cells = shapes(slides[3]).filter((e) => /^(Metric|20\d\d|Users|Revenue|Latency|\d+)$/.test(textOf(e)) && e.fill?.t === 'solid')
    expect(cells).toHaveLength(16)
    const users = withText(slides[3], 'Users')
    expect(users.box.x).toBeCloseTo(px(720), 5)
    expect(users.box.y).toBeCloseTo(px(1152 + (400 * 1728) / 1600), 5)
    expect(users.box.w).toBeCloseTo(px((1000 * 4320) / 4000), 5)
    expect(withText(slides[3], 'Metric').fill).toEqual({ t: 'solid', c: '#1d4ed8' })
    expect(withText(slides[3], '380').text!.paras[0].algn).toBe('right')

    // 5: hidden, its own background and color scheme (the master's band takes the slide's fill color)
    expect(slides[4].bg).toEqual({ t: 'solid', c: '#fef3c7' })
    expect(shapes(slides[4])[0].fill).toEqual({ t: 'solid', c: '#f59e0b' })
    expect(withText(slides[4], 'Hidden').text!.paras[0].runs[0].color).toBe('#92400e')
  })

  test('the package: masters with layouts and themes, notes, placeholders, content types', async () => {
    const zip = await pptx(samplePpt())
    const names = zip.list().map((e) => e.name)
    expect(names).toEqual(expect.arrayContaining(['ppt/notesMasters/notesMaster1.xml', 'ppt/notesSlides/notesSlide2.xml', 'ppt/media/image1.png', 'ppt/theme/theme1.xml']))
    expect(await zip.text('ppt/notesSlides/notesSlide2.xml')).toContain('Speaker notes: mention the worker and the lazy ZIP reader.')
    expect(await zip.text('ppt/slides/_rels/slide2.xml.rels')).toContain('notesSlide2.xml')
    const types = await zip.text('[Content_Types].xml')
    for (const n of names.filter((n) => /^ppt\/(slides|slideLayouts|slideMasters|notesSlides|notesMasters|theme)\/[^/]+\.xml$/.test(n))) expect(types).toContain(`PartName="/${n}"`)
    expect(types).toContain('Extension="png" ContentType="image/png"')
    // the theme takes the master's color scheme and fonts
    const theme = await zip.text('ppt/theme/theme1.xml')
    expect(theme).toContain('<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>')
    expect(theme).toContain('<a:accent1><a:srgbClr val="2563EB"/></a:accent1>')
    // placeholders keep their kind; the title master is a "Title Slide" layout hiding the master's shapes
    const s1 = await zip.text('ppt/slides/slide1.xml')
    expect(s1).toContain('<p:ph type="ctrTitle"/>')
    expect(s1).toContain('<p:ph type="subTitle" idx="1"/>')
    const layout = await zip.text((await zip.text('ppt/slides/_rels/slide1.xml.rels')).match(/slideLayouts\/(slideLayout\d+\.xml)/)![0].replace(/^/, 'ppt/'))
    expect(layout).toContain('type="title"')
    expect(layout).toContain('showMasterSp="0"')
    const master = await zip.text('ppt/slideMasters/slideMaster1.xml')
    expect(master).toMatch(/<p:titleStyle><a:lvl1pPr[^>]* algn="ctr"/)
    expect(master).toContain('<p:ph type="sldNum" idx="12"/>')
    expect(await zip.text('ppt/presentation.xml')).toContain('<p:sldSz cx="9144000" cy="6858000"/>')
  })

  test('saving gives a PowerPoint file', async () => {
    const { engine } = await openPpt(samplePpt())
    const saved = (await engine.call('save', [])) as Blob
    const again = new Engine(() => {})
    const info = await again.open(saved, { name: 'deck.pptx' })
    expect(info.converted).toBeUndefined()
    expect(info.pptx?.count).toBe(5)
    expect(textOf(withText((await again.call('pptx.slide', [1])) as SlideModel, 'Why'))).toBe('Why it is fast')
  })

  test('the committed sample opens', async () => {
    const { slides } = await openPpt(fixture('sample.ppt'))
    expect(slides).toHaveLength(5)
    expect(textOf(withText(slides[0], 'office-engine'))).toBe('office-engine')
  })

  test('the latest edit wins; without a Current User stream the last edit is found', async () => {
    const b = oneSlide(() => [shape({ spt: 1, at: [432, 173, 4896, 720], ph: [0x0d, 0], outline: 0 })], { texts: [{ type: TX.title, paras: ['First save'] }] })
    const ids = b.ids
    // a second save rewrites the slide with another title
    const first = b.build()
    const other = oneSlide(() => [shape({ spt: 1, at: [432, 173, 4896, 720], ph: [0x0d, 0], outline: 0 })], { texts: [{ type: TX.title, paras: ['Second save'] }] })
    b.edit(new Map([[ids.slides[0], other.slideRecord(0)]]))
    // the slide's text lives in the document's slide list: the document record is saved again too
    const otherDoc = Cfb.open(other.build()).stream('PowerPoint Document')!
    const docLen = (otherDoc[4] | (otherDoc[5] << 8) | (otherDoc[6] << 16)) + 8
    b.edit(new Map([[1, otherDoc.subarray(0, docLen)]]))
    const second = b.build()
    expect(textOf(shapes((await openPpt(first)).slides[0])[0])).toBe('First save')
    expect(textOf(shapes((await openPpt(second)).slides[0])[0])).toBe('Second save')

    const cfb = Cfb.open(second)
    const noUser = writeCfb({ 'PowerPoint Document': cfb.stream('PowerPoint Document')! })
    expect(textOf(shapes((await openPpt(noUser)).slides[0])[0])).toBe('Second save')
  })

  test('encrypted, PowerPoint 95 and damaged files say what is wrong', async () => {
    const fail = (streams: Record<string, Uint8Array>) => new Engine(() => {}).open(new Blob([writeCfb(streams)]), { name: 'x.ppt' })
    const doc = Cfb.open(samplePpt()).stream('PowerPoint Document')!
    const user = (token: number) => rec(0x0ff6, cat(u32(0x14), u32(token), u32(0), u16(1), u16(0x03f4), [3, 0], u16(0), [65], u32(8)))
    await expect(fail({ 'PowerPoint Document': doc, 'Current User': user(0xf3d1c4df) })).rejects.toThrow('password-protected')
    await expect(fail({ 'PowerPoint Document': doc, 'Current User': user(0xe391c05f), EncryptedSummary: new Uint8Array(8) })).rejects.toThrow('password-protected')
    // PowerPoint 95: a 4-byte size before the user name in Current User
    const user95 = cat(u32(4), [65, 66, 67, 68])
    await expect(fail({ 'PowerPoint Document': new Uint8Array(64), 'Current User': user95 })).rejects.toThrow('PowerPoint 95')
    await expect(fail({ 'PowerPoint Document': new Uint8Array(64), 'Current User': user(0xe391c05f) })).rejects.toThrow('damaged')
  })

  test('damaged files fail with an error or open, never hang', async () => {
    const good = samplePpt()
    const cfb = Cfb.open(good)
    const doc = cfb.stream('PowerPoint Document')!
    const pictures = cfb.stream('Pictures')!
    const user = cfb.stream('Current User')!
    let seed = 7
    const rand = (n: number) => ((seed = (seed * 1103515245 + 12345) >>> 0) % n)
    const started = Date.now()
    for (let k = 0; k < 120; k++) {
      const d = doc.slice()
      if (k % 3 === 0) {
        for (let i = 0; i < 20; i++) d[rand(d.length)] = rand(256)
      } else if (k % 3 === 1) {
        // a record length or offset made huge
        const at = rand(d.length - 4)
        d.set([0xff, 0xff, 0xff, rand(2) ? 0x7f : 0xff], at)
      }
      const streams = { 'PowerPoint Document': k % 3 === 2 ? d.subarray(0, rand(d.length)) : d, 'Current User': user, Pictures: pictures }
      try {
        await pptToPptx(Cfb.open(writeCfb(streams)))
      } catch (e) {
        expect(e).toBeInstanceOf(Error)
      }
    }
    expect(Date.now() - started).toBeLessThan(20000)
  })

  test('text: 8-bit characters, line breaks, tabs, superscript, fields, symbol bullets, alignment, spacing', async () => {
    const b = oneSlide(() => [
      shape({
        spt: 202,
        at: [432, 432, 4000, 2000],
        props: [[P.fillBooleans, filled(false)], [P.lineBooleans, lined(false)], [0x0081, 0], [P.anchorText, 2]],
        text: {
          type: TX.other,
          bytes: true,
          paras: [
            { pf: { align: 2, spaceBefore: -144, lineSpacing: 150 }, runs: [{ text: 'Café\u000bE=mc' }, { text: '2', cf: { position: 30 } }, { text: '\tend' }] },
            { pf: { bullet: true, bulletChar: '§', bulletFont: 1, bulletSize: 120 }, runs: [{ text: 'Symbol bullet' }] },
            { runs: [{ text: 'Slide ' }, { text: '*', field: 'slidenum' }] },
          ],
        },
      }),
    ])
    b.font('Wingdings')
    const { slides } = await openPpt(b.build())
    const t = shapes(slides[0]).find((e) => textOf(e).startsWith('Café'))!.text!
    expect(t.anchor).toBe('b')
    expect(t.ins[0]).toBe(0)
    expect(t.paras[0]).toMatchObject({ algn: 'right', lnPct: 1.5, spcBef: 24 })
    expect(t.paras[0].runs.map((r) => [r.text, !!r.br, r.baseline])).toEqual([
      ['Café', false, undefined],
      ['', true, undefined],
      ['E=mc', false, undefined],
      ['2', false, 30],
      ['\tend', false, undefined],
    ])
    expect(t.paras[1].bullet).toMatchObject({ text: '▪', sz: 18 * 1.2 })
    expect(t.paras[2].runs.map((r) => r.text).join('')).toBe('Slide 1')
  })

  test('pictures: JPEG and DIB in the Pictures stream, EMF kept as a file, missing ones left out', async () => {
    const b = new PptBuilder()
    b.master(defaultMaster())
    const jpeg = new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0, 0x10, 74, 70, 73, 70, 0, 0xff, 0xd9])
    // 2 x 2, 24-bit, rows padded to 4 bytes
    const dib = cat(u32(40), u32(2), u32(2), u16(1), u16(24), u32(0), u32(16), u32(2835), u32(2835), u32(0), u32(0), new Uint8Array(16).fill(0x80))
    const emf = cat([1, 0, 0, 0], u32(108), new Uint8Array(32), [0x20, 0x45, 0x4d, 0x46], new Uint8Array(64))
    const packed = deflateSync(emf)
    const emfBlip = rec(0xf01a, cat(new Uint8Array(16).fill(9), u32(emf.length), u32(0), u32(0), u32(100), u32(100), u32(914400), u32(914400), u32(packed.length), [0, 0xfe], packed), 0x3d4)
    const pics = [b.picture(jpeg, 'jpg'), b.picture(dib, 'dib'), b.rawBlip(emfBlip)]
    b.slide({ shapes: [...pics, 99].map((pib, i) => shape({ spt: 75, at: [432 + i * 1200, 432, 1000, 800], props: [[P.pib, pib]] })) })
    const bytes = b.build()
    const { slides } = await openPpt(bytes)
    expect(slides[0].els.map((e) => e.t === 'pic' && e.target)).toEqual(['ppt/media/image1.jpg', 'ppt/media/image2.bmp', 'ppt/media/image3.emf'])
    const zip = await pptx(bytes)
    expect(await zip.bytes('ppt/media/image1.jpg')).toEqual(jpeg)
    const bmp = await zip.bytes('ppt/media/image2.bmp')
    expect([bmp[0], bmp[1], bmp[10]]).toEqual([0x42, 0x4d, 54])
    expect(bmp.subarray(14)).toEqual(dib)
    expect(await zip.bytes('ppt/media/image3.emf')).toEqual(emf)
    expect(await zip.text('[Content_Types].xml')).toContain('Extension="emf" ContentType="image/x-emf"')
  })

  test('a delayed picture whose FBSE gives its size as 0 is still shown', async () => {
    const b = new PptBuilder()
    b.master(defaultMaster())
    const data = png(8, 8)
    const pib = b.picture(data, 'png', { zeroSize: true })
    b.slide({ shapes: [shape({ spt: 75, at: [432, 432, 1000, 800], props: [[P.pib, pib]] })] })
    const bytes = b.build()
    const { slides } = await openPpt(bytes)
    expect(slides[0].els.map((e) => e.t === 'pic' && e.target)).toEqual(['ppt/media/image1.png'])
    expect(await (await pptx(bytes)).bytes('ppt/media/image1.png')).toEqual(data)
  })

  test('a delayed picture whose FBSE id differs from its record is still shown', async () => {
    const b = new PptBuilder()
    b.master(defaultMaster())
    const data = png(8, 8)
    const pib = b.picture(data, 'png', { fbseId: new Uint8Array(16).fill(0x5a) })
    b.slide({ shapes: [shape({ spt: 75, at: [432, 432, 1000, 800], props: [[P.pib, pib]] })] })
    const bytes = b.build()
    const { slides } = await openPpt(bytes)
    expect(slides[0].els.map((e) => e.t === 'pic' && e.target)).toEqual(['ppt/media/image1.png'])
    expect(await (await pptx(bytes)).bytes('ppt/media/image1.png')).toEqual(data)
  })

  test('shapes: flips, rotated frames, connectors, shadows, picture fills, master shapes, hidden shapes', async () => {
    const b = new PptBuilder()
    const dm = defaultMaster()
    b.master(dm)
    const pib = b.picture(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]))
    b.slide({
      shapes: [
        // turned by 90 degrees: the anchor is the turned box, the frame swaps width and height around the center
        shape({ spt: 1, at: [1000, 1000, 600, 200], props: [[P.rotation, fixed(90)], [P.fillColor, oa('FF0000')]], flags: 0x40 }),
        shape({ spt: 32, at: [100, 100, 500, 300], props: [[P.lineColor, oaScheme(1)], [P.lineEndArrowhead, 2]], flags: 0x80 }),
        shape({ spt: 1, at: [2000, 2000, 300, 300], props: [[P.fillType, 3], [P.fillBlip, pib], [0x023f, 0x00020002], [P.lineBooleans, lined(false)]] }),
        shape({ spt: 1, at: [3000, 2000, 300, 300], props: [[P.fillColor, oa('00FF00')], [P.groupBooleans, 0x00020002]] }),
        shape({ spt: 3, at: [3500, 3000, 300, 300], master: dm.ph.title }),
        group([4000, 100, 1000, 1000], [0, 0, 100, 100], [group([0, 0, 50, 50], [0, 0, 10, 10], [shape({ spt: 1, child: true, at: [5, 5, 5, 5], props: [[P.fillColor, oa('0000FF')]] })], true)]),
      ],
    })
    const { slides } = await openPpt(b.build())
    // the hidden shape is left out; the master title has no fill and no line, so a shape following it has neither
    const [turned, connector, picture, nested, ...rest] = shapes(slides[0])
    expect(rest).toHaveLength(0)
    expect(turned.box).toMatchObject({ x: px(1200), y: px(800), w: px(200), h: px(600), rot: 270, flipH: true })
    expect(connector).toMatchObject({ geom: 'straightConnector1', box: { flipV: true }, stroke: { c: '#000000', tail: 'stealth' } })
    expect(picture.fill).toEqual({ t: 'img', target: 'ppt/media/image1.png', tile: false })
    // groups in groups: each scales its children into its frame
    expect(nested.box.x).toBeCloseTo(px(4250), 1)
    expect(nested.box.y).toBeCloseTo(px(350), 1)
    expect(nested.box.w).toBeCloseTo(px(250), 1)
    const zip = await pptx(b.build())
    expect(await zip.text('ppt/slides/slide1.xml')).toContain('<a:outerShdw')
  })

  /** the frames of a drawing part as the file has them, in its order: off and ext, of a group chOff and chExt too */
  const frames = async (b: PptBuilder, part = 'ppt/slides/slide1.xml') => {
    const xml = (await (await pptx(b.build())).text(part))!
    return [...xml.matchAll(/<a:xfrm[^>]*>(.*?)<\/a:xfrm>/g)].slice(1).map((m) => [...m[1].matchAll(/"(-?\d+)"/g)].map((v) => Number(v[1])))
  }
  /** where the first slide's shapes are seen, in master units */
  const boxes = async (b: PptBuilder) => shapes((await openPpt(b.build())).slides[0]).map(({ box: { x, y, w, h } }) => [x, y, w, h].map((v) => Math.round(v * 6)))
  const MAX = 2147483647

  test('a group whose own units are EMU: its numbers are written as they are, what is in it stands where it stood (#1521)', async () => {
    const red: [number, number][] = [[P.fillColor, oa('FF0000')]]
    const b = oneSlide(() => [
      group([756, 1449, 6000, 1500], [1200000, -2300000, 9600000, 2400000], [
        shape({ spt: 3, child: true, at: [1200000, -2300000, 2400000, 2400000], props: red }),
        // (a group in it, in small units again, and one shape out of the frame)
        group([3600000, -2300000, 4800000, 1200000], [0, 0, 400, 100], [shape({ spt: 1, child: true, at: [100, 0, 300, 100], props: red })], true),
        shape({ spt: 1, child: true, at: [13200000, 100000, 2400000, 2400000], props: red }),
      ]),
    ])
    expect(await frames(b)).toEqual([
      [1200150, 2300288, 9525000, 2381250, 1200000, -2300000, 9600000, 2400000],
      [1200000, -2300000, 2400000, 2400000],
      [3600000, -2300000, 4800000, 1200000, 0, 0, 635000, 158750],
      [158750, 0, 476250, 158750],
      [13200000, 100000, 2400000, 2400000],
    ])
    expect(await boxes(b)).toEqual([[756, 1449, 1500, 1500], [756 + 2250, 1449, 2250, 750], [756 + 7500, 1449 + 1500, 1500, 1500]])
  })

  test('a group in small units keeps the half unit of a turned shape in it', async () => {
    const b = oneSlide(() => [group([600, 900, 1000, 1000], [0, 0, 10, 10], [shape({ spt: 1, child: true, at: [1, 1, 3, 2], props: [[P.rotation, fixed(90)]] })])])
    // (the anchor holds the turned box: the shape is 2 by 3 about the same middle)
    expect(await boxes(b)).toEqual([[600 + 150, 900 + 50, 200, 300]])
  })

  test('no frame has a number of more than 32 bits, whatever a group counts in (#1521)', async () => {
    const at = 2000000000
    const b = oneSlide(() => [
      group([600, 900, 3000, 1500], [at, -at, 100000000, 50000000], [shape({ spt: 1, child: true, at: [at + 50000000, -at, 50000000, 50000000] })]),
      group([600, 900, 3000, 1500], [-at, -at, 2 * at, 2 * at], [shape({ spt: 1, child: true, at: [0, 0, at, at], props: [[P.rotation, fixed(90)]] })]),
      group([600, 900, 3000, 1500], [0, 0, 1300000, 650000], [shape({ spt: 1, child: true, at: [650000, 0, 650000, 1300000], props: [[P.rotation, fixed(90)]] })]),
    ])
    for (const f of await frames(b)) {
      for (const v of f) expect(Math.abs(v)).toBeLessThanOrEqual(MAX)
      // (nor its far side)
      expect(f[0] + f[2]).toBeLessThanOrEqual(MAX)
      expect(f[1] + f[3]).toBeLessThanOrEqual(MAX)
    }
    expect(await boxes(b)).toEqual([[2100, 900, 1500, 1500], [2475, 1275, 750, 1500], [1350, 1650, 3000, 1500]])
  })

  test('a shape far off the slide is written near enough to be grouped with the others (#1521)', async () => {
    // (PowerPoint takes a chart out of its group and writes where it was in EMU; the last one has no position)
    const b = oneSlide(() => [
      shape({ spt: 1, at: [600, 900, 1500, 300] }),
      shape({ spt: 1, at: [863600, 3000000, 3759200, 2100000] }),
      shape({ spt: 1, at: [3000, -4000000, 300, 8000000], props: [[P.rotation, fixed(90)]] }),
      shape({ spt: 1, at: [0, 0, 0, 0], nowhere: true }),
    ])
    const [near, ...far] = await frames(b)
    expect(near).toEqual([952500, 1428750, 2381250, 476250])
    // (turned any way: a shape reaches at most half its two sides from its middle)
    const reach = far.flatMap(([x, y, w, h]) => [x + w / 2, y + h / 2].flatMap((c) => [c - (w + h) / 2, c + (w + h) / 2]))
    expect(Math.max(...reach) - Math.min(...reach)).toBeLessThanOrEqual(MAX)
    // (the chart is off the slide, which is 51206400 wide at most)
    expect(far[0][0]).toBeGreaterThan(51206400)
  })

  test('a group of one upright or level line, in units of its own: the line stands where the group does', async () => {
    const line = (at: [number, number, number, number]) => [shape({ spt: 20, child: true, at })]
    const b = oneSlide(() => [
      group([600, 900, 0, 1500], [1000000, 2000000, 0, 5000000], line([1000000, 2000000, 0, 5000000])),
      group([1200, 900, 1500, 0], [77, 88, 400, 0], line([77, 88, 400, 0])),
    ])
    expect(await boxes(b)).toEqual([[600, 900, 0, 1500], [1200, 900, 1500, 0]])
  })

  test('WordArt in a group is as large as the group shows it, whatever units the group counts in', async () => {
    const text: [number, Uint8Array][] = [[0x00c0, new Uint8Array(Buffer.from('Hello\0', 'utf16le'))]]
    const b = oneSlide(() => [
      shape({ spt: 136, at: [600, 900, 1600, 400], complex: text }),
      group([600, 1500, 1600, 400], [6000000, 3000000, 4000000, 1000000], [shape({ spt: 136, child: true, at: [6000000, 3000000, 4000000, 1000000], complex: text })]),
      group([600, 2100, 1600, 400], [0, 0, 16, 4], [shape({ spt: 136, child: true, at: [0, 0, 16, 4], complex: text })]),
    ])
    const [alone, ...grouped] = shapes((await openPpt(b.build())).slides[0]).map((e) => e.text!.paras[0].runs[0].sz)
    expect(alone).toBe(40)
    expect(grouped).toEqual([alone, alone])
  })

  test('a note whose shapes have no position is saved in the place of the notes master, all of its text with it (#1522)', async () => {
    const paras = ['Greet the guests', 'Show the numbers', 'Ask for questions']
    const deck = (master?: Uint8Array[]) => {
      const b = new PptBuilder()
      b.master(defaultMaster())
      b.notesMaster = master
      b.slide({
        shapes: [],
        notes: { type: TX.notes, paras },
        notesShapes: [
          shape({ spt: 1, at: [0, 0, 0, 0], nowhere: true, ph: [0x0b, 2] }),
          shape({ spt: 1, at: [0, 0, 0, 0], nowhere: true, ph: [0x0c, 3], text: { type: TX.notes, paras } }),
          shape({ spt: 1, at: [0, 0, 0, 0], nowhere: true, ph: [0x08, 4], text: { type: TX.other, paras: ['7'] } }),
        ],
      })
      return b
    }
    // PowerPoint writes such shapes where the notes master has no placeholders: the ones the saved master has are meant
    const bare = deck([])
    const on = await frames(bare, 'ppt/notesMasters/notesMaster1.xml')
    const [picture, body, number] = await frames(bare, 'ppt/notesSlides/notesSlide1.xml')
    expect([picture, body]).toEqual(on)
    expect(body[2]).toBeGreaterThan(5000000)
    // (nothing says where the number is: out of sight, as PowerPoint has it, in numbers it can read)
    expect(number).toEqual([-(2 ** 28), -(2 ** 28), 0, 0])
    const xml = (await (await pptx(bare.build())).text('ppt/notesSlides/notesSlide1.xml'))!
    expect([...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1])).toEqual([...paras, '7'])

    const own = deck([shape({ spt: 1, at: [1000, 300, 2000, 1500], ph: [5, 0] }), shape({ spt: 1, at: [300, 2000, 3500, 3000], ph: [6, 1] }), shape({ spt: 1, at: [2500, 5400, 1500, 200], ph: [8, 5] })])
    const wanted = [[1587500, 476250, 3175000, 2381250], [476250, 3175000, 5556250, 4762500]]
    expect(await frames(own, 'ppt/notesMasters/notesMaster1.xml')).toEqual(wanted)
    expect(await frames(own, 'ppt/notesSlides/notesSlide1.xml')).toEqual([...wanted, [3968750, 8572500, 2381250, 317500]])
  })

  test('a placeholder of a slide with no position stands where the master has it; another shape is out of sight (#1522)', async () => {
    const text = (t: string) => ({ type: TX.other, paras: [t] })
    const at: [number, number, number, number] = [0, 0, 0, 0]
    const b = oneSlide(() => [
      shape({ spt: 1, at, nowhere: true, ph: [0x0d, 0], text: text('Title') }),
      shape({ spt: 1, at, nowhere: true, ph: [0x0e, 1], text: text('Body') }),
      shape({ spt: 1, at, nowhere: true, ph: [0x09, 3], text: text('Footer') }),
      shape({ spt: 202, at, nowhere: true, text: text('A box') }),
      group(at, [0, 0, 100, 100], [shape({ spt: 3, child: true, at: [0, 0, 100, 100] })], false, { nowhere: true }),
    ])
    const [title, body, footer, ...others] = await boxes(b)
    expect([title, body, footer]).toEqual([[432, 173, 4896, 720], [432, 1008, 4896, 2851], [1968, 3936, 1824, 288]])
    expect(others.map(([, , w, h]) => [w, h])).toEqual([[0, 0], [0, 0]])
    for (const f of await frames(b)) for (const v of f) expect(Math.abs(v)).toBeLessThanOrEqual(MAX)
  })

  test('very many placeholders with no position, over a master of very many shapes, cost what placed ones do', async () => {
    const n = 4000
    const deck = (nowhere: boolean) => {
      const b = new PptBuilder()
      b.master({ ...defaultMaster(), shapes: Array.from({ length: n }, () => shape({ spt: 1, at: [1, 1, 5, 5] })) })
      b.slide({ shapes: Array.from({ length: n }, () => shape({ spt: 1, at: [0, 0, 5, 5], nowhere, ph: [0x0e, 1] })) })
      return b.build()
    }
    const time = async (bytes: Uint8Array) => {
      let best = Infinity
      for (let i = 0; i < 3; i++) {
        const t = performance.now()
        await pptx(bytes)
        best = Math.min(best, performance.now() - t)
      }
      return best
    }
    const placed = await time(deck(false))
    // (15 to 20 times as long when the master is read for each)
    expect(await time(deck(true))).toBeLessThan(placed * 5)
  }, 60_000)

  test('a shape with one flip is turned the other way: the file turns it first (#833)', async () => {
    const [H, V] = [0x40, 0x80]
    const pib = (b: PptBuilder) => b.picture(png(1, 1, [255, 0, 0]))
    const turn = (deg: number): [number, number][] => [[P.rotation, fixed(deg)]]
    const red: [number, number] = [P.fillColor, oa('FF0000')]
    // the turn in the file, its flips, and the turn on the slide (90°, one flip and both: as PowerPoint wrote the same shapes)
    const rows: [number, number, number | undefined][] = [[90, 0, 90], [90, H, 270], [45, H, 315], [30, V, 330], [30, H | V, 30], [-51.25, H, 51.25], [180, H, 180], [0, H, undefined]]
    const b = oneSlide((b) => [
      ...rows.map(([deg, flags], i) => shape({ spt: 13, at: [100 + 400 * i, 100, 300, 300], props: [...turn(deg), red], flags })),
      shape({ spt: 75, at: [100, 1000, 300, 300], props: [...turn(30), [P.pib | 0x4000, pib(b)]], flags: V }),
      shape({ spt: 20, at: [100, 2000, 300, 200], props: turn(30), flags: H }),
      group([1000, 2000, 300, 300], [0, 0, 100, 100], [shape({ spt: 1, child: true, at: [0, 0, 100, 100], props: [red] })], false, { props: turn(30), flags: H }),
    ])
    const { slides } = await openPpt(b.build())
    const turns = slides[0].els.map((e) => [e.box.rot || undefined, !!e.box.flipH, !!e.box.flipV])
    expect(turns).toEqual([...rows.map(([, flags, rot]) => [rot, !!(flags & H), !!(flags & V)]), [330, false, true], [330, true, false], [330, true, false]])
    // the anchor of a shape turned by about 90 degrees is the turned box, whichever way it is flipped
    const wide = oneSlide(() => [shape({ spt: 13, at: [1000, 1000, 200, 600], props: [...turn(50), red], flags: H })])
    expect(shapes((await openPpt(wide.build())).slides[0])[0].box).toMatchObject({ x: px(800), y: px(1200), w: px(600), h: px(200), rot: 310 })
    // (at 45 degrees it is, at 315 it is not: the angle of the file counts, as in PowerPoint's own files)
    const edge = oneSlide(() => [45, 315].map((deg) => shape({ spt: 13, at: [1000, 1000, 200, 600], props: [...turn(deg), red], flags: H })))
    expect(shapes((await openPpt(edge.build())).slides[0]).map((e) => [e.box.rot, e.box.w > e.box.h])).toEqual([[315, true], [45, false]])
  })

  /** the fills of rectangles with these properties, red the fill color and blue the back one */
  async function fillsOf(rows: { props: [number, number][]; complex?: [number, Uint8Array][]; flags?: number }[]) {
    const b = oneSlide(() => rows.map((r, i) => shape({ spt: 1, at: [100 + 400 * i, 100, 300, 300], props: [[P.fillColor, oa('FF0000')], [P.fillBackColor, oa('0000FF')], ...r.props], complex: r.complex, flags: r.flags })))
    return shapes((await openPpt(b.build())).slides[0]).map((e) => e.fill)
  }

  test('a gradient runs the way its angle and focus say (#833)', async () => {
    const [R, B] = ['#ff0000', '#0000ff']
    const two = (deg: number, a: string, z: string) => `linear-gradient(${deg}deg, ${a} 0%, ${z} 100%)`
    const there = (deg: number, a: string, z: string) => `linear-gradient(${deg}deg, ${a} 0%, ${z} 50%, ${a} 100%)`
    const rows: [number, number, string][] = [
      // (these as PowerPoint wrote the same shapes in DrawingML)
      [0, 100, two(180, R, B)], [90, 100, two(90, R, B)], [135, 100, two(45, R, B)], [0, 50, there(180, R, B)], [90, 50, there(90, R, B)], [180, 100, two(0, R, B)],
      [0, 0, two(180, B, R)], [0, -50, there(180, B, R)],
      // below 0 the first color is the one within the shape, so far from its end
      [0, -20, `linear-gradient(180deg, ${B} 0%, ${R} 80%, ${B} 100%)`], [0, -80, `linear-gradient(180deg, ${B} 0%, ${R} 20%, ${B} 100%)`], [0, -100, two(180, R, B)],
      // (a place beyond the shape is its edge)
      [0, 150, two(180, R, B)], [0, -150, two(180, R, B)],
      // below 0, the colors change places
      [-90, 100, two(270, B, R)], [-90, 0, two(270, R, B)], [-45, -50, there(225, R, B)],
      // (0°, 45° and 135° in a:lin, as LibreOffice writes them)
      [-270, 0, two(90, R, B)], [-315, 0, two(135, R, B)], [-45, 0, two(225, R, B)],
    ]
    const fills = await fillsOf(rows.map(([angle, focus]) => ({ props: [[P.fillType, 7], [P.fillAngle, fixed(angle)], [P.fillFocus, focus >>> 0]] })))
    expect(fills.map(said)).toEqual(rows.map((r) => r[2]))
  })

  test('a gradient of several colors, its focus anywhere, and its transparency (#833)', async () => {
    // red, yellow at a quarter, blue
    const colors = cat(u16(3), u16(3), u16(8), ...([['FF0000', 0], ['FFFF00', 0.25], ['0000FF', 1]] as const).flatMap(([c, at]) => [u32(oa(c)), u32(fixed(at))]))
    const preset = (focus: number, more: [number, number][] = []) => ({ props: [[P.fillType, 7], [P.fillFocus, focus >>> 0], ...more] as [number, number][], complex: [[0x0197, colors]] as [number, Uint8Array][] })
    const fills = await fillsOf([preset(100), preset(0), preset(50), { props: [[P.fillType, 7], [P.fillFocus, 20]] }, { props: [[P.fillType, 7], [P.fillFocus, 100], [0x0182, fixed(0.5)]] }, preset(100, [[0x0182, fixed(0.2)]]), preset(-20), { props: [[P.fillType, 7], [P.fillFocus, 100]], complex: [[0x0197, cat(u16(1), u16(1), u16(8), u32(oa('00FF00')), u32(0))]] }])
    expect(fills.map((f) => said(f))).toEqual([
      'linear-gradient(180deg, #ff0000 0%, #ffff00 25%, #0000ff 100%)',
      'linear-gradient(180deg, #0000ff 0%, #ffff00 75%, #ff0000 100%)',
      'linear-gradient(180deg, #ff0000 0%, #ffff00 12.5%, #0000ff 50%, #ffff00 87.5%, #ff0000 100%)',
      'linear-gradient(180deg, #ff0000 0%, #0000ff 20%, #ff0000 100%)',
      'linear-gradient(180deg, rgba(255,0,0,0.5) 0%, #0000ff 100%)',
      // (from the opacity of the first to that of the last)
      'linear-gradient(180deg, rgba(255,0,0,0.2) 0%, rgba(255,255,0,0.4) 25%, #0000ff 100%)',
      'linear-gradient(180deg, #0000ff 0%, #ffff00 60%, #ff0000 80%, #ffff00 85%, #0000ff 100%)',
      // (one color alone is no gradient: the fill's two)
      'linear-gradient(180deg, #ff0000 0%, #0000ff 100%)',
    ])
  })

  test('a gradient to a darker or lighter fill color', async () => {
    const b = oneSlide(() => [0x10cc01f0, 0x104602f0, 0x100000f0].map((v, i) => shape({ spt: 1, at: [100 + 400 * i, 100, 300, 300], props: [[P.fillType, 7], [P.fillFocus, 100], [P.fillColor, oa('FF0000')], [P.fillBackColor, v]] })))
    const fills = shapes((await openPpt(b.build())).slides[0]).map((e) => e.fill)
    expect(fills.map((f) => said(f))).toEqual(['cc0000', 'ffb9b9', 'ff0000'].map((c) => `linear-gradient(180deg, #ff0000 0%, #${c} 100%)`))
  })

  test('a gradient around a rectangle has it where the file says (#833)', async () => {
    const to = (l: number, t: number, r: number, b: number): [number, number][] => [[0x018d, fixed(l)], [0x018e, fixed(t)], [0x018f, fixed(r)], [0x0190, fixed(b)]]
    const fills = await fillsOf([
      { props: [[P.fillType, 6], [P.fillFocus, 100], ...to(0.5, 0.5, 0.5, 0.5)] },
      { props: [[P.fillType, 6]] },
      { props: [[P.fillType, 5], [P.fillFocus, 100]] },
      { props: [[P.fillType, 5], ...to(1, 0, 1, 0)] },
      // (an angle says nothing here)
      { props: [[P.fillType, 5], [P.fillAngle, fixed(-90)], [P.fillFocus, 100]] },
    ])
    expect(fills.map(said)).toEqual([
      'radial-gradient(circle, #ff0000 0%, #0000ff 100%)',
      'radial-gradient(circle, #0000ff 0%, #ff0000 100%)',
      'radial-gradient(circle at 0% 0%, #ff0000 0%, #0000ff 100%) rect 0 0 1 1',
      'radial-gradient(circle at 100% 0%, #0000ff 0%, #ff0000 100%) rect 1 0 0 1',
      'radial-gradient(circle at 0% 0%, #ff0000 0%, #0000ff 100%) rect 0 0 1 1',
    ])
  })

  test('a gradient stays as it is when its shape is turned, unless the file says it turns along (#833)', async () => {
    const grad: [number, number][] = [[P.fillType, 7], [P.fillAngle, fixed(90)], [P.fillFocus, 100], [P.rotation, fixed(30)]]
    const fills = await fillsOf([{ props: grad }, { props: grad, flags: 0x40 }, { props: [...grad, [P.fillBooleans, 0x00300030]] }])
    // (in the shape's own space: red is on the left of the slide in the first two)
    expect(fills.map((f) => said(f).slice(0, 24))).toEqual(['linear-gradient(60deg, #', 'linear-gradient(240deg, ', 'linear-gradient(90deg, #'])
  })

  test('a picture keeps its grayscale, black and white, brightness and contrast (#833)', async () => {
    const looks: [number, number][][] = [
      [],
      [[0x013f, 0x00040004]],
      [[0x013f, 0x00060006]],
      // (said to be neither)
      [[0x013f, 0x00060000], [0x0108, 0x10000], [0x0109, 0]],
      [[0x0109, 13107]],
      [[0x0109, -9830 >>> 0], [0x013f, 0x00040004]],
      // the washout, and contrast added: 50 of the 100 there are
      [[0x0108, 0x4ccd], [0x0109, 0x599a]],
      [[0x0108, 0x20000]],
      [[0x0108, 0x7fffffff], [0x0109, 0x7fffffff]],
      [[0x0108, 0]],
    ]
    const b = oneSlide((b) => {
      const pib = b.picture(png(1, 1, [255, 0, 0]))
      return looks.map((l, i) => shape({ spt: 75, at: [100 + 300 * i, 100, 200, 200], props: [[P.pib | 0x4000, pib], ...l] }))
    })
    const { slides } = await openPpt(b.build())
    expect(slides[0].els.map((e) => (e.t === 'pic' ? e.fx : null))).toEqual([
      undefined,
      { gray: true },
      { biLevel: 0.5 },
      undefined,
      { lum: { bright: 0.4, contrast: 0 } },
      { gray: true, lum: { bright: -0.3, contrast: 0 } },
      { lum: { bright: 0.7, contrast: -0.7 } },
      { lum: { bright: 0, contrast: 0.5 } },
      { lum: { bright: 1, contrast: 1 } },
      { lum: { bright: 0, contrast: -1 } },
    ])
  })

  test('the color of a picture that is made transparent is (#830)', async () => {
    const looks: [number, number][][] = [
      [[0x0107, oa('FFFFFF')]],
      [[0x0107, oa('12AB34')], [0x013f, 0x00040004]],
      // a color of the scheme, and one with a value of its own for newer programs: the flattened one is here
      [[0x0107, oaScheme(4)]],
      [[0x0107, oa('0000FF')], [0x0115, oaScheme(5)]],
      // none: the default, said
      [[0x0107, 0xffffffff]],
      [],
    ]
    const b = oneSlide((b) => {
      const pib = b.picture(png(1, 1, [255, 255, 255]))
      return looks.map((l, i) => shape({ spt: 75, at: [100 + 300 * i, 100, 200, 200], props: [[P.pib | 0x4000, pib], ...l] }))
    })
    const { slides } = await openPpt(b.build())
    const change = (hex: string) => ({ from: `#${hex}`, to: expect.stringMatching(/^rgba\(.*, ?0\)$/) })
    expect(slides[0].els.map((e) => (e.t === 'pic' ? e.fx : null))).toEqual([
      { change: change('ffffff') },
      { change: change('12ab34'), gray: true },
      { change: change('2563eb') },
      { change: change('0000ff') },
      undefined,
      undefined,
    ])
  })

  test("a master's date, footer and number boxes without a text: the slide's values are shown in them", async () => {
    const b = new PptBuilder()
    const m = defaultMaster()
    const box = (type: number, x: number) => shape({ spt: 1, at: [x, 3936, 1344, 288], ph: [type, type - 5] })
    m.shapes.splice(2, 3, box(7, 432), box(9, 1968), box(8, 3984))
    b.master(m)
    b.headersFooters = { flags: 1 | 4 | 8 | 0x20, date: 'May 2004', footer: 'Quarterly review' }
    b.slide({ layout: 16, shapes: [] })
    const { slides } = await openPpt(b.build())
    expect(shapes(slides[0]).map((e) => [textOf(e), e.box.x])).toEqual([['May 2004', px(432)], ['Quarterly review', px(1968)], ['1', px(3984)]])
    // an automatic date is a field, not today's text
    b.headersFooters = { flags: 1 | 2 }
    const xml = await (await pptx(b.build())).text('ppt/slides/slide1.xml')
    expect(xml).toMatch(/<p:ph type="dt"[^>]*>.*<a:fld id="[^"]+" type="datetime1">/)
    expect(xml.match(/<p:sp>/g)).toHaveLength(1)

    // WordArt has its text elsewhere: it stays
    const art = (type: number, x: number) => shape({ spt: 136, at: [x, 3936, 1344, 288], ph: [type, type - 5], complex: [[0x00c0, new Uint8Array(Buffer.from('Logo\0', 'utf16le'))]] })
    m.shapes.splice(2, 3, art(7, 432), art(9, 1968), art(8, 3984))
    b.headersFooters = { flags: 1 | 2 | 8 | 0x20, footer: 'Quarterly review' }
    expect(shapes((await openPpt(b.build())).slides[0]).map(textOf)).toEqual(['Logo', 'Logo', 'Logo'])
  })

  test('comments become PPTX comments with their author, date, text and place', async () => {
    const b = new PptBuilder()
    b.master(defaultMaster())
    b.slide({ shapes: [], extra: [progTag('___PPT10', [comment10('Ann Lee', 'AL', 'Check the numbers\r\nbefore Friday', [2007, 3, 9, 14, 5, 30], [576, 288])])] })
    const { engine } = await openPpt(b.build())
    const list = (await engine.call('comments.list', [])) as { author: { name: string; initials?: string }; time: string; text: string; at: { x: number; y: number } }[]
    expect(list).toHaveLength(1)
    expect(list[0]).toMatchObject({ author: { name: 'Ann Lee', initials: 'AL' }, time: '2007-03-09T14:05:30Z', text: 'Check the numbers\nbefore Friday', at: { x: 96, y: 48 } })
  })
})
