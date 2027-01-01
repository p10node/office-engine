/**
 * Floating objects on the library's pages (the PDF): text goes around them on the side the file says, in a table cell
 * they are placed by the cell and its text goes around them, and one placed by the page that stands over lines before
 * its anchor moves those lines too.
 */
import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { bandsOf, lineRoom } from '../src/core/docx/wrap'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, mode, para } from './docx-builder'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const TINY_PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** 1 inch margins on a letter page: the text is 624 px wide from 96 px; a character of 12 pt is 16 px, a line 16 px */
const PT = 12700

interface Anchor {
  w: number
  h: number
  x?: number
  vRel?: string
  wrap?: string
  side?: string
  alignRight?: boolean
}

const anchor = ({ w, h, x = 0, vRel = 'paragraph', wrap = 'wrapSquare', side = 'bothSides', alignRight }: Anchor) =>
  `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" behindDoc="0"><wp:positionH relativeFrom="column">${alignRight ? '<wp:align>right</wp:align>' : `<wp:posOffset>${x * PT}</wp:posOffset>`}</wp:positionH><wp:positionV relativeFrom="${vRel}"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${w * PT}" cy="${h * PT}"/>${wrap === 'wrapSquare' ? `<wp:wrapSquare wrapText="${side}"/>` : `<wp:${wrap}/>`}<wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`

async function layout(body: string): Promise<Page[]> {
  const blob = await bareDocx(body, { settings: mode(15), rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>', files: { 'word/media/a.png': TINY_PNG }, rels: `<Relationship Id="rImg" Type="${R}/image" Target="media/a.png"/>`, types: '<Default Extension="png" ContentType="image/png"/>' })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
}

type Text = Extract<DrawItem, { t: 'text' }>
type Image = Extract<DrawItem, { t: 'image' }>
const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? [i, ...flat(i.items)] : [i]))
const texts = (p: Page) => flat(p.items).filter((i): i is Text => i.t === 'text')
const images = (p: Page) => flat(p.items).filter((i): i is Image => i.t === 'image')
const word = (p: Page, w: string) => texts(p).find((t) => t.text.startsWith(w))!
const words = (n: number) => 'aaa '.repeat(n).trim()
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const end = (t: Text) => t.x + t.advances.reduce((a, b) => a + b, 0)

describe('the side text goes on (wp:wrapSquare wrapText)', () => {
  // (the picture: 100 px wide, its left edge `x` pt from the column's)
  const at = (side: string, x: number) => layout(`<w:p>${anchor({ w: 75, h: 30, x, side })}${run(words(40))}</w:p>`)
  const firstX = async (side: string, x: number) => texts((await at(side, x))[0])[0].x

  test('both sides: the wider one', async () => {
    expect(await firstX('bothSides', 75)).toBeCloseTo(96 + 200, 0)
  })
  test('left only, right only', async () => {
    expect(await firstX('left', 150)).toBeCloseTo(96, 0)
    expect(await firstX('right', 150)).toBeCloseTo(96 + 300, 0)
  })
  test('left only where there is no room on the left: below', async () => {
    const [p] = await at('left', 0)
    expect(texts(p)[0].y).toBeGreaterThan(96 + 40)
  })
  test('largest: the side with more room', () => {
    const fl = { hRel: 'column', x: 0, vRel: 'paragraph', y: 0, wrap: 'square' as const, side: 'largest', dist: [0, 0, 0, 0] as [number, number, number, number] }
    expect(lineRoom([{ x: 100, y: 0, w: 100, h: 50, fl }], 0, 600, 0, 16)).toEqual({ x: 200, w: 400, top: 0 })
    expect(lineRoom([{ x: 400, y: 0, w: 100, h: 50, fl }], 0, 600, 0, 16)).toEqual({ x: 0, w: 400, top: 0 })
  })
})

describe('the strips the screen keeps free beside floats', () => {
  const fl = (side: string, wrap: 'square' | 'topAndBottom' = 'square') => ({ hRel: 'column', x: 0, vRel: 'paragraph', y: 0, wrap, side, dist: [0, 0, 0, 0] as [number, number, number, number] })

  test('a line at a time, as a line of the PDF asks for its room', () => {
    // (two on one line leave it the middle, then only the lower one is left)
    const two = [
      { x: 0, y: 0, w: 100, h: 20, fl: fl('bothSides') },
      { x: 500, y: 0, w: 100, h: 40, fl: fl('bothSides') },
    ]
    expect(bandsOf(two, 0, 600, 0, 16)).toEqual([
      { y: 0, h: 32, left: 100, right: 100 },
      { y: 32, h: 16, left: 0, right: 100 },
    ])
  })

  test('the whole width where no line stands, from the top of the block', () => {
    expect(bandsOf([{ x: 100, y: 200, w: 100, h: 30, fl: fl('bothSides', 'topAndBottom') }], 96, 600, 184, 16)).toEqual([{ y: 16, h: 30, left: 600, right: 0 }])
    expect(bandsOf([{ x: 0, y: 0, w: 100, h: 30, fl: fl('bothSides') }], 0, 600, 100, 16)).toEqual([])
  })
})

describe('a drop cap (w:framePr w:dropCap)', () => {
  // (a letter of 36 pt is 48 px wide, in a line 48 px high: three lines of the text; 144 twips between are 9.6 px)
  const cap = (kind: 'drop' | 'margin', text = 'Q') => `<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap="${kind}" w:lines="3" w:hSpace="144" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:line="720" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="72"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`
  const lines = (p: Page) => {
    const at = new Map<number, number>()
    for (const t of texts(p)) if (t.text.startsWith('aaa')) at.set(Math.round(t.y), Math.min(t.x, at.get(Math.round(t.y)) ?? Infinity))
    return [...at].sort((a, b) => a[0] - b[0]).map(([, x]) => x)
  }

  test('dropped: the next paragraph goes round it for its height', async () => {
    const [p] = await layout(cap('drop') + para(words(200)))
    expect(word(p, 'Q').x).toBeCloseTo(96, 0)
    const xs = lines(p)
    for (const x of xs.slice(0, 3)) expect(x).toBeCloseTo(96 + 48 + 9.6, 0)
    for (const x of xs.slice(3)) expect(x).toBeCloseTo(96, 0)
    // (it takes no height of its own)
    const [alone] = await layout(para(words(200)))
    expect(texts(p).find((t) => t.text.startsWith('aaa'))!.y).toBeCloseTo(texts(alone)[0].y, 0)
  })

  test('in the margin: left of the column, the text as it was', async () => {
    const [p] = await layout(cap('margin') + para(words(100)))
    expect(word(p, 'Q').x).toBeCloseTo(96 - 48 - 9.6, 0)
    for (const x of lines(p)) expect(x).toBeCloseTo(96, 0)
  })

  test('in a table cell', async () => {
    const [p] = await layout(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${cap('drop')}${para(words(80))}</w:tc></w:tr></w:tbl>${para('after')}`)
    const xs = lines(p)
    expect(xs[0]).toBeCloseTo(word(p, 'Q').x + 48 + 9.6, 0)
    expect(xs[3]).toBeCloseTo(word(p, 'Q').x, 0)
    // (it takes no height of its own, in a cell either)
    const [alone] = await layout(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${para(words(80))}</w:tc></w:tr></w:tbl>${para('after')}`)
    expect(word(p, 'aaa').y).toBeCloseTo(word(alone, 'aaa').y, 0)
  })

  test('in the margin of a table cell: left of the text of the cell', async () => {
    const [p] = await layout(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${cap('margin')}${para(words(80))}</w:tc></w:tr></w:tbl>${para('after')}`)
    expect(word(p, 'Q').x).toBeCloseTo(word(p, 'aaa').x - 48 - 9.6, 0)
  })

  test('a paragraph the body text was joined into is an ordinary one', async () => {
    const [p] = await layout(cap('drop', words(20)) + para('after'))
    expect(word(p, 'after').y).toBeGreaterThan(texts(p)[0].y + 40)
    expect(word(p, 'after').x).toBeCloseTo(96, 0)
  })
})

describe('the lines beside a float', () => {
  test('keep their pitch, in a paragraph with space before it too', async () => {
    const [p] = await layout(`${para('first')}<w:p><w:pPr><w:spacing w:before="480"/></w:pPr>${anchor({ w: 75, h: 90 })}${run(words(80))}</w:p>`)
    const ys = [...new Set(texts(p).filter((t) => t.text.startsWith('aaa')).map((t) => Math.round(t.y * 10) / 10))]
    expect(ys.length).toBeGreaterThan(3)
    // (lines of this font are 16 px; the space before is above the first one only)
    for (const [i, y] of ys.slice(1).entries()) expect(y - ys[i]).toBeCloseTo(16, 0)
  })
})

describe('a float anchored in a table cell', () => {
  const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
  const two = (first: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr>${cell(first)}${cell(para('other'))}</w:tr></w:tbl>${para('after')}`

  test('"column, right" is the cell\'s right, and the text goes around it', async () => {
    const [p] = await layout(two(`<w:p>${anchor({ w: 75, h: 30, alignRight: true })}${run(words(30))}</w:p>`))
    const [image] = images(p)
    const other = word(p, 'other')
    // (in the first cell: left of where the second one's text starts)
    expect(image.x + image.w).toBeLessThan(other.x)
    expect(image.x).toBeGreaterThan(96 + 100)
    const beside = texts(p).filter((t) => t.x < image.x + image.w && t.text !== 'other' && t.y > image.y && t.y - 12 < image.y + image.h)
    expect(beside.length).toBeGreaterThan(0)
    for (const t of beside) expect(end(t)).toBeLessThanOrEqual(image.x + 1)
  })

  test('the row is as high as the picture reaches', async () => {
    const [p] = await layout(two(`<w:p>${anchor({ w: 75, h: 150, wrap: 'wrapTopAndBottom' })}${run('under')}</w:p>`))
    const [image] = images(p)
    expect(word(p, 'under').y).toBeGreaterThan(image.y + image.h)
    expect(word(p, 'after').y).toBeGreaterThan(image.y + image.h)
    const [beside] = await layout(two(`<w:p>${anchor({ w: 75, h: 150 })}${run('short')}</w:p>`))
    expect(word(beside, 'after').y).toBeGreaterThan(images(beside)[0].y + images(beside)[0].h)
  })
})

describe('a float placed by the page over lines before its anchor', () => {
  const before = Array.from({ length: 4 }, (_, i) => para(`${i} ${words(30)}`)).join('')

  test('the lines before the anchor go around it too', async () => {
    // (at the top of the margin, anchored after four paragraphs)
    const [p] = await layout(before + `<w:p>${anchor({ w: 150, h: 60, vRel: 'margin' })}${run('anchor')}</w:p>`)
    const [image] = images(p)
    expect(images(p)).toHaveLength(1)
    expect(image.y).toBeCloseTo(96, 0)
    for (const t of texts(p)) if (t.y - 12 < image.y + image.h - 1) expect(t.x).toBeGreaterThanOrEqual(image.x + image.w - 1)
    expect(texts(p)[0].x).toBeCloseTo(96 + 200, 0)
  })

  test('one that would push its own anchor off the page is left where it is', async () => {
    // (the whole page, anchored after text: with it there first, no line of the page is free)
    const pages = await layout(before + `<w:p>${anchor({ w: 468, h: 648, vRel: 'margin', wrap: 'wrapTopAndBottom' })}${run('anchor')}</w:p>`)
    expect(word(pages[0], '0 ').y).toBeLessThan(130)
    expect(pages.flatMap(images).length).toBe(1)
    expect(pages.flatMap((p) => texts(p)).some((t) => t.text.startsWith('anchor'))).toBe(true)
  })
})

describe('a float in a cell whose text cannot go around it', () => {
  const cell = (body: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${body}</w:tc>`
  const table = (first: string, trPr = '') => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid><w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cell(first)}${cell(`<w:p>${run('other')}</w:p>`)}</w:tr></w:tbl>`
  const exact = '<w:trHeight w:val="600" w:hRule="exact"/>'
  const captioned = (a: Anchor, trPr?: string) => layout(table(`<w:p>${anchor(a)}${run('caption')}</w:p>`, trPr))

  test.each([
    ['as wide as the cell', { w: 230, h: 25 }],
    ['wide and higher than the row', { w: 200, h: 60 }],
    ['with text above and below only', { w: 60, h: 30, wrap: 'wrapTopAndBottom' }],
  ] as [string, Anchor][])('a row of exact height, a picture %s: both are drawn, the text where it would be without it', async (_name, a) => {
    const [p] = await captioned(a, exact)
    expect(images(p)).toHaveLength(1)
    expect(word(p, 'caption').y).toBeCloseTo(word(p, 'other').y, 0)
  })

  test('a row of exact height draws the pictures of the paragraphs that have no line in it', async () => {
    const [p] = await layout(table(`<w:p>${run('first')}</w:p><w:p>${run('second')}</w:p><w:p>${run('third')}</w:p><w:p>${anchor({ w: 60, h: 30 })}${run('fourth')}</w:p>`, exact))
    expect(images(p)).toHaveLength(1)
    expect(texts(p).some((t) => t.text.startsWith('fourth'))).toBe(false)
  })

  test('a picture higher than a page takes no text off it', async () => {
    const [p] = await captioned({ w: 230, h: 900 })
    expect(images(p)).toHaveLength(1)
    expect(word(p, 'caption').y).toBeLessThan(p.h)
  })
})

describe('tables in tables, in rows of exact height', () => {
  const tbl = (body: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${body}</w:tc></w:tr></w:tbl>`
  const nested = (depth: number, own: string): string => (depth ? tbl(`${nested(depth - 1, own)}<w:p>${own}${run('aaa')}</w:p>`) : `<w:p>${run('aaa')}</w:p>`)
  const taken = async (depth: number, own: string) => {
    const body = nested(depth, own).repeat(5)
    let least = Infinity
    for (let i = 0; i < 3; i++) {
      const start = performance.now()
      await layout(body)
      least = Math.min(least, performance.now() - start)
    }
    return least
  }

  // (laid out twice at every level, twice as deep would take 64 times as long)
  test.each([
    ['', ''],
    [' with a float in every cell', anchor({ w: 60, h: 30 })],
  ])('take no longer by the doubling of each level%s', async (_name, own) => {
    // (warmed up first: the first layouts of a process are slow whatever their depth)
    await taken(8, own)
    const shallow = Math.max(await taken(6, own), 2)
    expect((await taken(12, own)) / shallow).toBeLessThan(16)
  })
})

describe('a floating table (w:tblpPr)', () => {
  // (a table 200 px wide: one column of 150 pt)
  const table = (pos: string, rows = 3, text = 'cell') =>
    `<w:tbl><w:tblPr>${pos}<w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${Array.from({ length: rows }, () => `<w:tr><w:tc><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${run(text)}</w:p></w:tc></w:tr>`).join('')}</w:tbl>`
  const at = (attrs: string, extra = '') => `<w:tblpPr ${attrs}/>${extra}`
  const BESIDE = 'w:vertAnchor="text" w:horzAnchor="text" w:tblpY="1"'
  const left = (pos = BESIDE) => table(at(`${pos} w:tblpXSpec="left"`))

  test('stands where it says, the paragraph after it beside it', async () => {
    const [p] = await layout(left() + `<w:p>${run(words(60))}</w:p>`)
    const beside = texts(p).filter((t) => t.text.startsWith('aaa'))
    expect(word(p, 'cell').y).toBeLessThan(96 + 20)
    expect(beside[0].y).toBeLessThan(96 + 20)
    expect(beside[0].x).toBeCloseTo(96 + 200, 0)
    expect(beside.at(-1)!.x).toBeCloseTo(96, 0)
  })

  test('at the right, and at an offset', async () => {
    const [p] = await layout(table(at(`${BESIDE} w:tblpXSpec="right"`)) + `<w:p>${run(words(40))}</w:p>`)
    expect(word(p, 'aaa').x).toBeCloseTo(96, 0)
    expect(word(p, 'cell').x).toBeGreaterThan(96 + 400)
    const [q] = await layout(table(at('w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1440" w:tblpY="4320"')) + `<w:p>${run('after')}</w:p>`)
    expect(word(q, 'cell').x).toBeGreaterThan(95)
    expect(word(q, 'cell').x).toBeLessThan(110)
    expect(word(q, 'cell').y).toBeGreaterThan(288)
    expect(word(q, 'after').y).toBeLessThan(96 + 20)
  })

  test('several stand beside one paragraph; one in the flow that would lie over them begins below', async () => {
    const [p] = await layout(left() + table(at(`${BESIDE} w:tblpXSpec="right"`), 3, 'other') + `<w:p>${run('short')}</w:p>` + table('', 1, 'plain'))
    expect(word(p, 'other').y).toBeCloseTo(word(p, 'cell').y, 0)
    expect(word(p, 'short').x).toBeCloseTo(96 + 200, 0)
    expect(word(p, 'plain').y).toBeGreaterThan(texts(p).filter((t) => t.text === 'cell').at(-1)!.y + 8)
  })

  test('one as wide as the column has the text below it', async () => {
    const wide = `<w:tbl><w:tblPr>${at(BESIDE)}</w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:p>${run('wide')}</w:p></w:tc></w:tr></w:tbl>`
    const [p] = await layout(wide + `<w:p>${run('after')}</w:p>`)
    expect(word(p, 'after').x).toBeCloseTo(96, 0)
    expect(word(p, 'after').y).toBeGreaterThan(word(p, 'wide').y + 8)
  })

  test('one that does not fit below its paragraph goes to the next page with it', async () => {
    const fill = Array.from({ length: 50 }, () => '<w:p><w:r><w:t>fill</w:t></w:r></w:p>').join('')
    const pages = await layout(fill + table(at(BESIDE + ' w:tblpXSpec="left"'), 12) + `<w:p>${run('after')}</w:p>`)
    expect(pages.map((p) => !!word(p, 'cell'))).toEqual([false, true])
    expect(!!word(pages[1], 'after')).toBe(true)
  })

  test('one that says a place off the paper is held on it', async () => {
    for (const pos of ['w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1440" w:tblpY="15000"', 'w:vertAnchor="page" w:horzAnchor="page" w:tblpX="-99999" w:tblpY="-99999"', 'w:vertAnchor="margin" w:horzAnchor="margin" w:tblpX="99999" w:tblpY="99999"']) {
      const [p] = await layout(table(at(pos), 12) + `<w:p>${run('after')}</w:p>`)
      for (const t of texts(p).filter((t) => t.text === 'cell')) {
        expect(t.x >= 0 && t.x < 816).toBe(true)
        expect(t.y >= 0 && t.y < 1056).toBe(true)
      }
    }
  })

  test('a paragraph kept with the next one goes on with it, and a table before it', async () => {
    const fill = (n: number) => Array.from({ length: n }, () => '<w:p><w:r><w:t>fill</w:t></w:r></w:p>').join('')
    const caption = '<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>Caption</w:t></w:r></w:p>'
    // (the table floats; one higher than a page is in the flow, and kept with as any table)
    for (const [before, rows] of [[48, 8], [48, 70]] as const) {
      const pages = await layout(fill(before) + caption + left().replace(/<w:tr>[\s\S]*<\/w:tr>/, (r) => r.slice(0, r.indexOf('</w:tr>') + 7).repeat(rows)) + `<w:p>${run(words(30))}</w:p>`)
      const on = (w: string) => pages.findIndex((p) => !!word(p, w))
      expect([on('Caption'), on('cell')]).toEqual(rows === 8 ? [1, 1] : [0, 0])
    }
  })

  test('one Word takes for no floating table, and one higher than a page, are in the flow', async () => {
    for (const t of [table('<w:tblpPr w:horzAnchor="text" w:vertAnchor="margin"/>'), table('<w:tblpPr/>'), left().replace(/(<w:tr>[\s\S]*<\/w:tr>)/, (r) => r.repeat(30))]) {
      const [p] = await layout(t + `<w:p>${run('after')}</w:p>`)
      expect(word(p, 'cell').x).toBeLessThan(110)
      if (word(p, 'after')) expect(word(p, 'after').y).toBeGreaterThan(word(p, 'cell').y + 8)
    }
  })
})

describe('a paragraph kept with one below its own picture', () => {
  test('goes to the next page with it, where picture and first line do not fit', async () => {
    const fill = (n: number) => Array.from({ length: n }, () => '<w:p><w:r><w:t>fill</w:t></w:r></w:p>').join('')
    const caption = '<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>Caption</w:t></w:r></w:p>'
    const where = async (before: number, h: number) => {
      const pages = await layout(fill(before) + caption + `<w:p>${anchor({ w: 75, h, wrap: 'wrapTopAndBottom' })}${run('under')}</w:p>`)
      return [pages.findIndex((p) => !!word(p, 'Caption')), pages.findIndex((p) => images(p).length > 0), pages.findIndex((p) => !!word(p, 'under'))]
    }
    // (54 lines of 16 px on a page; the picture is 200 px, and higher than a page)
    expect(await where(39, 150)).toEqual([0, 0, 0])
    expect(await where(40, 150)).toEqual([1, 1, 1])
    expect(await where(50, 150)).toEqual([1, 1, 1])
    expect((await where(40, 900))[0]).toBe(0)
  })
})

describe('a drop cap goes with its paragraph', () => {
  const cap = '<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:line="720" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="96"/></w:rPr><w:t>Q</w:t></w:r></w:p>'
  const fill = (n: number) => Array.from({ length: n }, () => '<w:p><w:r><w:t>fill</w:t></w:r></w:p>').join('')

  test('to the next page, when that moves there whole', async () => {
    // (the letter fits at the foot of the page, the paragraph, kept together, does not)
    const pages = await layout(fill(48) + cap + `<w:p><w:pPr><w:keepLines/></w:pPr>${run(words(200))}</w:p>`)
    expect(pages.map((p) => !!word(p, 'Q'))).toEqual([false, true])
  })

  test('and a paragraph kept with the next one with them', async () => {
    // (heading and letter fit at the foot of the page by one line, the letter's three lines do not)
    const pages = await layout(fill(51) + '<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>Caption</w:t></w:r></w:p>' + cap + `<w:p>${run('short')}</w:p>`)
    expect(['Caption', 'Q'].map((w) => pages.findIndex((p) => !!word(p, w)))).toEqual([1, 1])
  })

  test('a table after a short paragraph beside it begins below it', async () => {
    const [p] = await layout(cap + `<w:p>${run('short')}</w:p><w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p>${run('plain')}</w:p></w:tc></w:tr></w:tbl><w:p/>`)
    expect(word(p, 'plain').y).toBeGreaterThan(96 + 48)
  })

  test('and so in a table cell', async () => {
    const inner = cap + `<w:p>${run('short')}</w:p><w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p>${run('plain')}</w:p></w:tc></w:tr></w:tbl><w:p/>`
    const [p] = await layout(`<w:tbl><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`)
    expect(word(p, 'plain').y).toBeGreaterThan(96 + 48)
  })
})
