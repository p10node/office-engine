/**
 * What Word's own cover pages are made of: floats one over the other in the order the file says, boxes as high as their
 * text, and gradients that leave the direction to the theme. The numbers are what Word 16 draws of the same files.
 */
import { said } from './_gradient'
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { levelOf, PLACES } from '../src/core/docx/layout/place'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block, Float, Inline } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { FIT_LEAST } from '../src/core/ooxml'
import { OpcPackage } from '../src/core/opc'
import type { SlideEl } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, wordPart, type DocxParts } from './docx-builder'
import { floatBox, floatShape, type Anchor } from './floats-fixtures'
import { testFont } from './font-builder'
import { EMU_CM as CM, geom, shape, solid, txbx } from './shapes-fixtures'

// (lines of 16 px)
const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'
const PX = 96 / 2.54

async function open(body: string, parts: DocxParts = {}) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: RPR, ...parts }))))
  return { pkg, input: await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)) }
}

async function layout(body: string, parts: DocxParts = {}) {
  const { pkg, input } = await open(body, parts)
  return docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (n) => (pkg.has(n) ? new Uint8Array(await (await pkg.blob(n)).arrayBuffer()) : null) })
}

const flat = (items: DrawItem[]): Exclude<DrawItem, { t: 'group' }>[] => items.flatMap((i) => (i.t === 'group' ? flat(i.items) : [i]))
const NAMES: Record<string, string> = { '255,0,0': 'red', '0,0,255': 'blue', '0,128,0': 'green' }
/** the colored shapes of a page and its texts, from the bottom up */
const order = (items: DrawItem[]) =>
  flat(items).flatMap((i) => {
    if (i.t === 'text') return [i.text]
    const c = i.t === 'path' && i.fill?.t === 'color' ? i.fill.color : undefined
    return (c && NAMES[[c.r, c.g, c.b].map(Math.round).join()]) ?? []
  })
const p = (run: string) => `<w:p>${run}</w:p>`
const red = (a: Partial<Anchor>) => floatShape({ w: 3, h: 2, ...a }, 'rect', 'FF0000')
const blue = (a: Partial<Anchor>) => floatShape({ w: 3, h: 2, x: 1, y: 1, ...a }, 'rect', '0000FF')
const vml = (style: string) => `<w:r><w:pict><v:rect style="position:absolute;margin-left:0;margin-top:0;width:80pt;height:60pt;${style}" fillcolor="green"/></w:pict></w:r>`

/** a document with this header and footer */
const edges = (header: string, footer: string): DocxParts => ({
  files: { 'word/header1.xml': wordPart('hdr', header), 'word/footer1.xml': wordPart('ftr', footer) },
  rels: ['header', 'footer'].map((k) => `<Relationship Id="r${k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${k}" Target="${k}1.xml"/>`).join(''),
  types: ['header', 'footer'].map((k) => `<Override PartName="/word/${k}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`).join(''),
  sectPr: '<w:headerReference w:type="default" r:id="rheader"/><w:footerReference w:type="default" r:id="rfooter"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>',
})

describe('which float is over which', () => {
  const both = async (a: Partial<Anchor>, b: Partial<Anchor>) => order((await layout(p(red(a) + blue(b))))[0].items)

  test('the one of the higher relativeHeight, whatever the order of the file', async () => {
    expect(await both({ z: 300 }, { z: 100 })).toEqual(['blue', 'red'])
    expect(await both({ z: 100 }, { z: 300 })).toEqual(['red', 'blue'])
    expect(await both({ z: 251660288 }, { z: 251659264 })).toEqual(['blue', 'red'])
    // of two with one height, the later one; 0 is as good as 1, and all from 503316479 on are one
    expect(await both({ z: 100 }, { z: 100 })).toEqual(['red', 'blue'])
    expect(await both({ z: 1 }, { z: 0 })).toEqual(['red', 'blue'])
    expect(await both({ z: 4000000000 }, { z: 3000000000 })).toEqual(['red', 'blue'])
    expect(await both({ z: 600000000 }, { z: 100 })).toEqual(['blue', 'red'])
  })

  test('of two paragraphs, and with text round one of them', async () => {
    const [page] = await layout(p(red({ z: 300 })) + para('text') + p(blue({ z: 100, y: -1 })))
    expect(order(page.items)).toEqual(['text', 'blue', 'red'])
    expect(await both({ z: 300 }, { z: 100, wrap: '<wp:wrapSquare wrapText="bothSides"/>' })).toEqual(['blue', 'red'])
  })

  test('those behind the text are under it, however high', async () => {
    const [page] = await layout(p(red({ z: 900, behind: true }) + blue({ z: 1 }) + '<w:r><w:t>text</w:t></w:r>') + p(vml('z-index:-251658240')))
    // (the z-index of one behind counts from below 0: this one stands at 251658240)
    expect(order(page.items)).toEqual(['red', 'green', 'text', 'blue'])
  })

  test('the z-index of an old-style shape is the same measure', async () => {
    const of = async (style: string, z: number, behind = false) => order((await layout(p(vml(style) + red({ z, behind }))))[0].items)
    expect(await of('z-index:300', 100)).toEqual(['red', 'green'])
    expect(await of('z-index:100', 300)).toEqual(['green', 'red'])
    expect(await of('', 5)).toEqual(['green', 'red'])
    expect(await of('z-index:-251656192', 251658240, true)).toEqual(['red', 'green'])
    expect(await of('z-index:-251658240', 251660288, true)).toEqual(['green', 'red'])
  })

  test('those of the header and the footer are one pile, and with the text there under all of the body', async () => {
    const parts = edges(p(red({ z: 100, vRel: 'page' }) + '<w:r><w:t>head</w:t></w:r>'), p(floatShape({ w: 3, h: 2, vRel: 'page', z: 50 }, 'rect', '008000')))
    const [page] = await layout(p(blue({ z: 1, behind: true }) + '<w:r><w:t>text</w:t></w:r>'), parts)
    expect(order(page.items)).toEqual(['head', 'green', 'red', 'blue', 'text'])
  })

  describe('in a header or footer, whose text does not go round them', () => {
    const SQUARE = '<wp:wrapSquare wrapText="bothSides"/>'
    const text = (t: string) => `<w:r><w:t>${t}</w:t></w:r>`
    const shaded = (runs: string) => `<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="008000"/></w:pPr>${runs}</w:p>`
    const cell = (content: string, tcPr = '') => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc></w:tr></w:tbl>`
    const of = async (header: string, footer = p('')) => order((await layout(para('body'), edges(header, footer)))[0].items)

    test('one that text goes round is under the text and over its shading', async () => {
      for (const wrap of [SQUARE, '<wp:wrapTopAndBottom/>']) {
        const one = shaded(red({ wrap }) + text('edge'))
        expect(await of(one)).toEqual(['green', 'red', 'edge', 'body'])
        expect(await of(p(''), one)).toEqual(['green', 'red', 'edge', 'body'])
      }
      // of the paragraphs before and after it too, and in a cell, over what that is filled with
      expect(await of(para('before') + p(red({ wrap: SQUARE, y: -1 })) + para('after'))).toEqual(['red', 'before', 'after', 'body'])
      const fill = '<w:shd w:val="clear" w:color="auto" w:fill="008000"/>'
      expect(await of(cell(p(red({ wrap: SQUARE }) + text('edge')), fill) + p(''))).toEqual(['green', 'red', 'edge', 'body'])
      expect(await of(cell(cell(p(red({ wrap: SQUARE }) + text('edge')), fill) + p('')) + p(''))).toEqual(['green', 'red', 'edge', 'body'])
    })

    test('one in front of the text goes on covering it, but for one that is under such a float', async () => {
      expect(await of(shaded(red({}) + text('edge')))).toEqual(['green', 'edge', 'red', 'body'])
      const two = (a: Partial<Anchor>, b: Partial<Anchor>) => of(p(red(a) + blue(b) + text('edge')))
      expect(await two({ z: 100, wrap: SQUARE }, { z: 300 })).toEqual(['red', 'edge', 'blue', 'body'])
      expect(await two({ z: 300, wrap: SQUARE }, { z: 100 })).toEqual(['blue', 'red', 'edge', 'body'])
      // (they do not touch: nothing says which of them is over the other)
      expect(await two({ z: 300, wrap: SQUARE }, { z: 100, x: 8 })).toEqual(['red', 'edge', 'blue', 'body'])
      // and one behind the text is under all of it, the shading too
      expect(await of(shaded(red({ wrap: SQUARE, z: 1 }) + blue({ behind: true, z: 900 }) + text('edge')))).toEqual(['blue', 'green', 'red', 'edge', 'body'])
    })
  })

  test('the highest place behind the text is still under the shading of a paragraph', () => {
    // (which stands at -1 on screen)
    for (const z of [undefined, 1, PLACES - 1]) expect([levelOf({ behind: true, z } as Float) < -1, levelOf({ behind: false, z } as Float) > 0]).toEqual([true, true])
  })
})

/** the height (px) of the shape a page draws, and where its text starts below its top */
async function drawn(body: string) {
  const [page] = await layout(body)
  const items: { top: number; bottom: number }[] = []
  const texts: number[] = []
  const walk = (list: DrawItem[], dy: number) => {
    for (const i of list) {
      if (i.t === 'group') walk(i.items, dy + (i.transform?.[5] ?? 0))
      else if (i.t === 'text') texts.push(dy + i.y)
      else if (i.t === 'path' && i.fill) {
        const ys = i.d.flatMap((s) => ('y' in s ? [s.y] : []))
        items.push({ top: dy + Math.min(...ys), bottom: dy + Math.max(...ys) })
      }
    }
  }
  walk(page.items, 0)
  // (the first is the paper)
  const box = items[1]
  return { top: box.top, height: box.bottom - box.top, texts: texts.map((y) => y - box.top) }
}

describe('a box that fits its text', () => {
  const lines = (n: number) => Array.from({ length: n }, (_, i) => `l${i}`)
  const LINE = 16
  const INS = 9.6

  test('is as high as that, where the file says more or less', async () => {
    for (const h of [0.3, 5]) expect((await drawn(p(floatBox({ w: 4, h }, lines(3), true)))).height).toBeCloseTo(3 * LINE + INS, 1)
    // one that says no fit keeps its height
    expect((await drawn(p(floatBox({ w: 4, h: 5 }, lines(3))))).height).toBeCloseTo(5 * PX, 1)
    // the text of one that stands at the foot is where it was: the box is on it
    expect((await drawn(p(floatBox({ w: 4, h: 5 }, lines(1), '<a:spAutoFit/>')))).texts).toHaveLength(1)
  })

  test('takes no share of the page for its height', async () => {
    expect((await drawn(p(floatBox({ w: 4, h: 5, share: 0.36 }, lines(1), true)))).height).toBeCloseTo(LINE + INS, 1)
    expect((await drawn(p(floatBox({ w: 4, h: 5, share: 0.36 }, lines(1))))).height).toBeCloseTo(0.36 * 1056, 0)
    // nor for what its shape leaves above and below the text, which is of the height the file says
    const oval = async (a: Partial<Anchor>) => (await drawn(p(floatBox({ w: 4, h: 3, ...a }, lines(1), true, 'ellipse')))).height
    expect(await oval({ share: 0.36 })).toBeCloseTo(await oval({}), 1)
  })

  test('is placed by that height, and the text goes round that', async () => {
    const tall = await drawn(p(floatBox({ w: 4, h: 5, vRel: 'page', vAlign: 'bottom' }, lines(1), true)))
    expect(tall.top + tall.height).toBeCloseTo(1056, 0)
    const after = async (box: string) => {
      const [page] = await layout(p(box) + para('after'))
      return flat(page.items).flatMap((i) => (i.t === 'text' && i.text === 'after' ? [i.y] : []))[0]
    }
    const wrap = '<wp:wrapTopAndBottom/>'
    expect(await after(floatBox({ w: 4, h: 5, wrap }, lines(2), true))).toBeCloseTo(await after(floatBox({ w: 4, h: (2 * LINE + INS) / PX, wrap }, lines(2))), 0)
    // and in the line
    const inLine = (h: number, fit: string) => shape(4 * CM, h * CM, geom('rect') + solid('FFFFCC'), txbx('l'), `<wps:bodyPr>${fit}</wps:bodyPr>`)
    expect(await after(inLine(5, '<a:spAutoFit/>'))).toBeCloseTo(await after(inLine((LINE + INS) / PX, '')), 0)
  })

  test('keeps with the paragraph before it on the page that has room for it as it is drawn', async () => {
    // (22 lines and the box take 382 px of the 442 px of the page: as high as the file says it would not fit)
    const rows = Array.from({ length: 20 }, (_, i) => para(`row${i}`)).join('')
    const page = '<w:pgSz w:w="11906" w:h="8070"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="0" w:footer="0" w:gutter="0"/>'
    const texts = async (box: string) => (await layout(`${rows}<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>kept</w:t></w:r></w:p>${p(`${box}<w:r><w:t>its</w:t></w:r>`)}`, { sectPr: page })).map((g) => flat(g.items).flatMap((i) => (i.t === 'text' && /^(kept|its)$/.test(i.text) ? [i.text] : [])))
    const wrap = '<wp:wrapTopAndBottom/>'
    expect(await texts(floatBox({ w: 4, h: 8, wrap }, lines(1), true))).toEqual([['kept', 'its']])
    // one that is that high, or grows to it, takes both to the next page
    expect(await texts(floatBox({ w: 4, h: 8, wrap }, lines(1)))).toEqual([[], ['kept', 'its']])
    expect(await texts(floatBox({ w: 4, h: 0.5, wrap }, lines(18), true))).toEqual([[], ['kept', 'its']])
  })

  test('has the room its shape leaves at the height of the file, as in Word', async () => {
    // the text rectangle of an oval leaves 0.1464 of its height above and below it
    const side = (1 - Math.SQRT1_2) / 2
    for (const [n, h] of [[1, 3], [4, 1.5], [4, 0.5]]) {
      const text = n * LINE + INS
      const box = await drawn(p(floatBox({ w: 4, h }, lines(n), true, 'ellipse')))
      expect(box.height).toBeCloseTo(text + 2 * side * h * PX, 1)
      // the text begins where the oval that is drawn has it
      const [flatBox] = [await drawn(p(floatBox({ w: 4, h: 0.3 }, lines(n), true)))]
      expect(box.texts[0] - flatBox.texts[0]).toBeCloseTo(side * box.height, 1)
    }
    const round = await drawn(p(floatBox({ w: 4, h: 6 }, lines(1), true, 'roundRect')))
    expect(round.height).toBeCloseTo(LINE + INS + 2 * (1 / 6) * 4 * PX * (1 - Math.SQRT1_2), 1)
  })

  test('of another program: never lower than it says, and as high as its shape needs', async () => {
    expect((await drawn(p(floatBox({ w: 4, h: 5 }, lines(1), FIT_LEAST)))).height).toBeCloseTo(5 * PX, 1)
    expect((await drawn(p(floatBox({ w: 4, h: 0.3 }, lines(3), FIT_LEAST)))).height).toBeCloseTo(3 * LINE + INS, 1)
    expect((await drawn(p(floatBox({ w: 4, h: 0.3 }, lines(3), FIT_LEAST, 'ellipse')))).height).toBeCloseTo((3 * LINE + INS) / Math.SQRT1_2, 0)
  })

  test('of another program in a header too, whose part is read without the extensions of others', async () => {
    const least = p(floatBox({ w: 4, h: 5 }, lines(1), FIT_LEAST, 'rect', 'FF0000'))
    const [page] = await layout(para('body'), edges(least, p('')))
    const ys = flat(page.items).flatMap((i) => (i.t === 'path' && i.fill?.t === 'color' && i.fill.color.r === 255 && !i.fill.color.g ? i.d.flatMap((s) => ('y' in s ? [s.y] : [])) : []))
    expect(Math.max(...ys) - Math.min(...ys)).toBeCloseTo(5 * PX, 1)
  })

  test('an old-style one too', async () => {
    const box = (fit: string) => `<w:r><w:pict><v:shape type="#_x0000_t202" style="position:absolute;width:100pt;height:120pt"><v:textbox style="${fit}"><w:txbxContent>${para('l')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    expect((await drawn(p(box('mso-fit-shape-to-text:t')))).height).toBeCloseTo(LINE + INS, 1)
    expect((await drawn(p(box('')))).height).toBeCloseTo(160, 1)
  })
})

test('a gradient that says only its colors runs as the one of its style (the background of the Austin cover)', async () => {
  const stops = '<a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="1F4E79"/></a:gs></a:gsLst>'
  const style = (idx: number) => `<wps:style><a:lnRef idx="0"/><a:fillRef idx="${idx}"><a:schemeClr val="lt2"/></a:fillRef><a:effectRef idx="0"/><a:fontRef idx="minor"/></wps:style>`
  const theme = `<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="t"><a:themeElements><a:clrScheme name="c"/><a:fontScheme name="f"/><a:fmtScheme name="s"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill>${stops}<a:lin ang="5400000"/></a:gradFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`
  const parts: DocxParts = {
    files: { 'word/theme/theme1.xml': theme },
    rels: '<Relationship Id="rTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
    types: '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
  }
  const css = async (extra: string) => {
    const run = shape(4 * CM, 2 * CM, `${geom('rect')}<a:gradFill>${stops}</a:gradFill>`, extra)
    const { input } = await open(p(run), parts)
    const x = input.blocks.flatMap((b: Block) => (b.t === 'p' ? b.runs : [])).find((r): r is Extract<Inline, { t: 'shape' }> => r.t === 'shape')!
    return said((x.diagram!.els[0] as Extract<SlideEl, { t: 'shape' }>).fill)
  }
  expect(await css(style(1002))).toStartWith('linear-gradient(180deg, #ffffff 0%')
  // of a style without a gradient, and without a style: from left to right
  expect(await css(style(1))).toStartWith('linear-gradient(90deg')
  expect(await css('')).toStartWith('linear-gradient(90deg')
})
