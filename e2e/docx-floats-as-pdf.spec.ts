/**
 * A float that takes no room (behind or in front of the text, and any in a header or footer) stands on screen where the
 * PDF of the same file has it, and the lines of the text are those of the PDF.
 */
import { beforeEach, describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { artLines } from '../src/core/docx/wordart'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, type DocxParts } from '../test/docx-builder'
import { floatArt, floatBox, floatChart, floatGroup, floatParts, floatPicture, floatShape, type Anchor } from '../test/floats-fixtures'
import { buildFont } from '../test/font-tables'
import { docxBlocks, useBrowser, viewer, type Viewer } from './harness'

useBrowser({ args: ['--font-render-hinting=none'] })

const CODES = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const FONT = buildFont({ family: 'Line Test', advances: [500, ...CODES.map((c) => (c === 32 ? 250 : 380 + ((c * 67) % 290)))], chars: CODES.map((c, i) => [c, i + 1]), hhea: [930, -240, 90], win: [930, 240], typo: [930, -240, 90] })

const WORDS = 'the of a water average treaty voyage office file final define report answer latter yellow tone area early later count total note list page line same as'.split(' ')
let seed = 11
const random = (n: number) => (seed = (seed * 48271) % 2147483647) % n
const sentence = (words: number) => Array.from({ length: words }, () => WORDS[random(WORDS.length)]).join(' ')
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const para = (runs: string, pPr = '') => `<w:p><w:pPr><w:spacing w:before="120" w:after="80"/>${pPr}</w:pPr>${runs}</w:p>`
const text = (n: number) => Array.from({ length: n }, (_, i) => para(run(`${i + 1}. ${sentence(8 + random(30))}`))).join('')
/** a paragraph with the float in the middle of its text */
const holding = (float: string, pPr = '') => para(run(`${sentence(6)} `) + float + run(sentence(20)), pPr)

const A4 = (extra = '', w = 11906, h = 16838, left = 1134) => `<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="${left}" w:header="567" w:footer="567" w:gutter="0"/>${extra}`
const sect = (inner: string) => `<w:sectPr>${inner}</w:sectPr>`

interface Doc {
  body: string
  sectPr?: string
  settings?: string
  header?: string
  footer?: string
}

async function docx({ body, sectPr = A4(), settings, header, footer }: Doc): Promise<Blob> {
  const parts = await floatParts()
  const files = { ...parts.files } as Record<string, string | Uint8Array>
  let { rels, types } = parts as { rels: string; types: string }
  let refs = ''
  for (const [kind, tag, xml] of [['header', 'hdr', header], ['footer', 'ftr', footer]] as const) {
    if (xml === undefined) continue
    files[`word/${kind}1.xml`] = `<?xml version="1.0"?><w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:v="urn:schemas-microsoft-com:vml">${xml}</w:${tag}>`
    files[`word/_rels/${kind}1.xml.rels`] = `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${parts.rels}</Relationships>`
    rels += `<Relationship Id="r${kind}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${kind}1.xml"/>`
    types += `<Override PartName="/word/${kind}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`
    refs += `<w:${kind}Reference w:type="default" r:id="r${kind}"/>`
  }
  return bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Line Test" w:hAnsi="Line Test" w:cs="Line Test"/><w:sz w:val="22"/>', sectPr: refs + sectPr, settings, files, rels, types } as DocxParts)
}

async function pdfPages(blob: Blob): Promise<Page[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Line Test', src: FONT }]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
}

interface At {
  page: number
  x: number
  y: number
}

/** where the PDF draws what is no text, line or fill of a page: pictures, and the groups a float is drawn as */
function drawnAt(pages: Page[]): At[] {
  const out: At[] = []
  const walk = (items: DrawItem[], page: number) => {
    for (const i of items) {
      if (i.t === 'image') out.push({ page, x: i.x, y: i.y })
      else if (i.t === 'group') {
        const [a, b, c, d, e, f] = i.transform ?? [1, 0, 0, 1, 0, 0]
        if (i.transform && a === 1 && !b && !c && d === 1 && (e || f)) out.push({ page, x: e, y: f })
        else walk(i.items, page)
      }
    }
  }
  pages.forEach((p, n) => walk(p.items, n))
  return out
}

/** the text of each line of each page of the PDF: the body's */
function printed(pages: Page[], but = /^$/): string[][] {
  type Text = Extract<DrawItem, { t: 'text' }>
  return pages.map((p) => {
    const lines = new Map<number, Text[]>()
    // (top level only: the text of a float is in the group it is drawn as)
    for (const t of p.items) if (t.t === 'text' && !but.test(t.text)) lines.set(Math.round(t.y * 10), [...(lines.get(Math.round(t.y * 10)) ?? []), t])
    // (lines of two columns or cells whose baselines are near are one, as on screen)
    const merged: { y: number; ts: Text[] }[] = []
    for (const [y, ts] of [...lines].sort((a, b) => a[0] - b[0])) {
      const last = merged.at(-1)
      if (last && y / 10 - last.y < 4) last.ts.push(...ts)
      else merged.push({ y: y / 10, ts })
    }
    return merged.map(({ ts }) => ts.sort((a, b) => a.x - b.x).map((t) => t.text).join('').replace(/\s+/g, ''))
  })
}

/** the lines of each page on screen (not what floats hold), without their spaces */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].map((page) => {
      const lines: { y: number; x: number; t: string }[] = []
      const range = document.createRange()
      for (const p of page.querySelectorAll('.de-page-body [data-pa]')) {
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
          if (n.parentElement!.closest('.de-float, .de-float-of, .de-float-tbl')) continue
          for (let i = 0; i < n.length; i++) {
            range.setStart(n, i)
            range.setEnd(n, i + 1)
            const r = range.getClientRects()[0]
            if (r && /[^\s\u200b]/.test(n.data[i])) lines.push({ y: r.top + r.height / 2, x: r.left, t: n.data[i] })
          }
        }
      }
      // (by place: a line of two cells or columns is one, as in the PDF)
      lines.sort((a, b) => a.y - b.y)
      const out: { y: number; chars: typeof lines }[] = []
      for (const c of lines) {
        const last = out.at(-1)
        if (last && c.y - last.y < 4) last.chars.push(c)
        else out.push({ y: c.y, chars: [c] })
      }
      return out.map((l) => l.chars.sort((a, b) => a.x - b.x).map((c) => c.t).join(''))
    }),
  )

interface Box extends At {
  w: number
  h: number
}

/** the boxes of the floats on screen, in the px of their page: what is drawn in each */
const boxes = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].flatMap((page, n) => {
      const from = page.getBoundingClientRect()
      const z = from.width / (page as HTMLElement).offsetWidth || 1
      return [...page.querySelectorAll('.de-float:not(.de-float-mark)')].map((el) => {
        const drawn = el.querySelector('img, .de-pic, .de-tbox, .de-ddgm') ?? el
        const r = drawn.getBoundingClientRect()
        return { page: n, x: (r.left - from.left) / z, y: (r.top - from.top) / z, w: r.width / z, h: r.height / z }
      })
    }),
  ) as Promise<Box[]>

async function open(doc: Doc, params: Record<string, string | boolean> = {}) {
  const blob = await docx(doc)
  const bytes = Buffer.from(await blob.arrayBuffer())
  const pages = await pdfPages(blob)
  const v = await viewer(
    { src: 'gen/floats.docx', editable: true, fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]), ...params },
    {
      viewport: { width: 1600, height: 6000 },
      setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })),
    },
  )
  await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages .de-page-inner').length >= n, pages.length)
  await v.page.waitForTimeout(400)
  return { v, pages }
}

/** every float on screen is where the PDF draws one, and the text is set as there */
async function same(doc: Doc, floats: number, { zoom = false, lines = true } = {}) {
  const { v, pages } = await open(doc)
  if (zoom) {
    for (let i = 0; i < 8 && (await v.page.locator('.de-zoom span').innerText()) !== '150%'; i++) {
      const now = parseInt(await v.page.locator('.de-zoom span').innerText()) || 100
      await v.page.locator(`button[aria-label="Zoom ${now < 150 ? 'in' : 'out'}"]`).click()
    }
    await v.page.waitForTimeout(500)
  }
  const pdf = drawnAt(pages)
  const got = await boxes(v)
  expect(pdf.length).toBeGreaterThanOrEqual(floats)
  expect(got.length).toBe(floats)
  if (process.env.DBG) console.log('BOX', JSON.stringify({ pdf, got }))
  for (const box of got) {
    const near = pdf.filter((p) => p.page === box.page).sort((a, b) => Math.hypot(a.x - box.x, a.y - box.y) - Math.hypot(b.x - box.x, b.y - box.y))[0]
    expect({ float: got.indexOf(box), page: box.page, dx: Math.abs((near?.x ?? -1e6) - box.x) <= 1 ? 0 : (near?.x ?? -1e6) - box.x, dy: Math.abs((near?.y ?? -1e6) - box.y) <= 1 ? 0 : (near?.y ?? -1e6) - box.y }).toEqual({ float: got.indexOf(box), page: box.page, dx: 0, dy: 0 })
  }
  if (lines) expect(await shown(v)).toEqual(printed(pages))
  expect(v.errors).toEqual([])
  return { v, pages, got }
}

const MOD = process.platform === 'darwin' ? 'Meta' : 'Control'
const size = { w: 3, h: 2 }
const pictureAt = (a: Omit<Anchor, 'w' | 'h'>) => floatPicture({ ...size, ...a })

describe('a float over or behind the text stands where the PDF has it', () => {
  // (each test has a text of its own, whichever of them run)
  beforeEach(() => void (seed = 12))

  const frames: [string, Omit<Anchor, 'w' | 'h'>][] = [
    ['the page', { hRel: 'page', x: 4, vRel: 'page', y: 6, behind: true }],
    ['the margins', { hRel: 'margin', hAlign: 'right', vRel: 'margin', vAlign: 'bottom' }],
    ['the column and the paragraph', { hRel: 'column', x: 2.5, vRel: 'paragraph', y: 0.5 }],
    ['the middle of the page', { hRel: 'page', hAlign: 'center', vRel: 'page', vAlign: 'center', behind: true }],
    ['the margins beside', { hRel: 'rightMargin', x: 0.1, vRel: 'topMargin', y: 0.1 }],
    ['the line, to the left of the column', { hRel: 'character', x: -0.8, vRel: 'line', y: -0.3 }],
  ]
  for (const [name, a] of frames)
    test(`a picture placed by ${name}`, async () => {
      await same({ body: text(2) + holding(pictureAt(a)) + text(3) }, 1)
    })

  test('a paragraph with a border and shading', async () => {
    const boxed = '<w:pBdr><w:top w:val="single" w:sz="12" w:space="6"/><w:bottom w:val="single" w:sz="12" w:space="6"/></w:pBdr><w:shd w:val="clear" w:fill="EEEEEE"/>'
    await same({ body: text(2) + holding(pictureAt({ x: 2, y: 1 }), boxed) + text(2) }, 1)
  })

  test('paragraphs that hold nothing but their float are one empty line high', async () => {
    await same({ body: text(1) + para(pictureAt({ x: 8 })) + para(pictureAt({ x: 12, y: 1 }) + floatShape({ ...size, x: 1, y: 2 })) + text(3) }, 3)
  })

  test('inside and outside on facing pages', async () => {
    const two = holding(pictureAt({ hRel: 'margin', hAlign: 'inside', vRel: 'margin', vAlign: 'top' })) + text(30) + holding(pictureAt({ hRel: 'page', hAlign: 'outside', vRel: 'page', y: 2 }))
    const { got } = await same({ body: two, settings: '<w:mirrorMargins/>', sectPr: A4('', 11906, 16838, 2268) }, 2)
    expect(got.map((b) => b.page)).toEqual([0, 1])
  })

  test('the anchor far down a paragraph that a page cuts: the float is on the page the paragraph starts on', async () => {
    const long = para(run(sentence(300) + ' ') + pictureAt({ hRel: 'margin', x: 5, vRel: 'paragraph', y: 0.5, behind: true }) + run(sentence(20)))
    const { got, v } = await same({ body: text(19) + long + text(2) }, 1)
    expect(got[0].page).toBe(0)
    // (the object's character is on the next page, where its text is)
    expect(await v.page.locator('.de-page-inner').nth(1).locator('.de-float-mark, .de-float').count()).toBe(1)
    expect(await v.page.locator('.de-page-inner').nth(0).locator('.de-float-of').count()).toBe(1)
  })

  test('a turned picture and a cut one', async () => {
    await same({ body: text(1) + holding(floatPicture({ w: 4, h: 2, rot: 30, x: 2 })) + holding(floatPicture({ ...size, x: 9 }, '<a:srcRect r="50000"/>')) + text(2) }, 2)
  })

  test('text boxes: a kept size, and one that grows, aligned at the foot and the middle of the page', async () => {
    const words = ['one', 'two', 'three', 'four', 'five', 'six']
    await same({ body: text(1) + holding(floatBox({ w: 4, h: 3, hRel: 'page', x: 3, vRel: 'page', y: 8, behind: true }, words.slice(0, 2))) + holding(floatBox({ w: 4, h: 1, hRel: 'margin', hAlign: 'right', vRel: 'margin', vAlign: 'bottom' }, words, true)) + holding(floatBox({ w: 4, h: 1, hRel: 'margin', hAlign: 'center', vRel: 'page', vAlign: 'center' }, words, true)) + text(2) }, 3)
  })

  test('a drawn shape, a group and a chart', async () => {
    await same({ body: text(1) + holding(floatShape({ w: 4, h: 2, x: 1, y: 0.3 })) + holding(floatGroup({ w: 4, h: 2, x: 6 })) + holding(floatChart({ w: 5, h: 3, hRel: 'page', x: 10, vRel: 'page', y: 12, behind: true })) + text(2) }, 3)
  })

  test('WordArt behind the page', async () => {
    const { v, pages } = await open({ body: text(3), header: para(floatArt('DRAFT', 12, 4, 3, 10)) })
    const [box] = await boxes(v)
    const art = pages[0].items.filter((i): i is Extract<DrawItem, { t: 'group' }> => i.t === 'group' && !!i.transform && i.items.length > 0)[0]
    const [, , , , e, f] = art.transform!
    expect(Math.abs(e - box.x)).toBeLessThanOrEqual(1)
    expect(Math.abs(f - (box.y + box.h / 2 + artLines('DRAFT', box.h)[0].base))).toBeLessThanOrEqual(1)
    expect(await shown(v)).toEqual(printed(pages))
  })

  const cell = (inner: string, w = 4535) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
  const table = (a: string, b: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4535"/><w:gridCol w:w="4535"/></w:tblGrid><w:tr>${cell(a)}${cell(b)}</w:tr></w:tbl>`

  test('in a table cell: by the cell, by the page, and outside the cell', async () => {
    const inCell = holding(pictureAt({ x: 0.5, y: 0.5 }))
    const byPage = holding(floatPicture({ ...size, hRel: 'column', x: 1, vRel: 'page', y: 12 }))
    const out = holding(floatPicture({ ...size, hRel: 'column', x: 1, y: 1, inCell: false, behind: true }))
    await same({ body: text(2) + table(text(1) + inCell, byPage) + table(out, text(2)) + text(2) }, 3)
  })

  test('in the second column', async () => {
    const body = text(44) + holding(pictureAt({ x: 0.5, y: 0.2 })) + holding(floatPicture({ ...size, hRel: 'column', hAlign: 'right', vRel: 'margin', y: 1 })) + text(4)
    const { got } = await same({ body, sectPr: A4('<w:cols w:num="2" w:space="567"/>') }, 2)
    expect(got[0].x).toBeGreaterThan(400)
  })

  test('a section of another size', async () => {
    const first = text(3) + `<w:p><w:pPr>${sect(A4())}</w:pPr></w:p>`
    const body = first + text(2) + holding(pictureAt({ hRel: 'margin', hAlign: 'center', vRel: 'margin', y: 3 })) + holding(pictureAt({ hRel: 'page', hAlign: 'right', vRel: 'page', vAlign: 'bottom' })) + text(2)
    const { got } = await same({ body, sectPr: A4('', 16838, 11906, 2000) }, 2)
    expect(got[0].page).toBe(1)
  })

  test('zoomed to 150 %', async () => {
    const body = text(1) + holding(pictureAt({ hRel: 'margin', hAlign: 'right', y: 0.5 })) + holding(floatBox({ w: 4, h: 2, hRel: 'page', x: 3, vRel: 'page', y: 12 }, ['zoomed'])) + text(2)
    const { v } = await same({ body }, 2, { zoom: true })
    expect(await v.page.locator('.de-zoom span').innerText()).toBe('150%')
  })

  test('in a header and a footer, whatever their wrap', async () => {
    const header = para(floatPicture({ ...size, h: 1.5, hRel: 'margin', hAlign: 'right', vRel: 'page', y: 0.5, wrap: '<wp:wrapSquare wrapText="bothSides"/>' })) + para(floatShape({ w: 2, h: 2, hRel: 'page', x: 1, vRel: 'paragraph', y: 3, behind: true }))
    const footer = para(floatBox({ w: 4, h: 1, x: 1, y: -0.5, wrap: '<wp:wrapTopAndBottom/>' }, ['page foot'])) + para(floatPicture({ ...size, x: 9, y: -1 }))
    await same({ body: text(4), header, footer }, 4)
  })
})

const SQUARE = '<wp:wrapSquare wrapText="bothSides"/>'
const TOP_BOTTOM = '<wp:wrapTopAndBottom/>'
const wrapped = (a: Omit<Anchor, 'w' | 'h'> & Partial<Anchor>) => floatPicture({ ...size, wrap: SQUARE, ...a })

describe('text goes round what floats as in the PDF', () => {
  beforeEach(() => void (seed = 12))

  const cases: [string, Omit<Anchor, 'w' | 'h'> & Partial<Anchor>][] = [
    ['at the left of the column', { hRel: 'column', x: 0, y: 0.2 }],
    ['at the right of the margins', { hRel: 'margin', hAlign: 'right', y: 0 }],
    ['in the middle, text on the wider side', { hRel: 'column', x: 4, y: 0.6 }],
    ['text above and below only', { hRel: 'column', x: 4, y: 0.6, wrap: TOP_BOTTOM }],
    ['text on the left side only', { hRel: 'column', x: 6, y: 0.3, wrap: '<wp:wrapSquare wrapText="left"/>' }],
    ['tight', { hRel: 'column', x: 0.4, y: 0.4, wrap: '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="21600" y="0"/></wp:wrapPolygon></wp:wrapTight>' }],
    ['wider than the text, so that none is beside it', { w: 16, h: 2, hRel: 'column', x: 0.2, y: 0.4 }],
    ['higher than its paragraph, beside the ones after it', { h: 7, hRel: 'column', x: 0, y: 0.5 }],
    ['placed by the page, over lines before its paragraph', { hRel: 'page', x: 9, vRel: 'page', y: 2.8 }],
    ['placed by the margins below its paragraph', { hRel: 'margin', hAlign: 'left', vRel: 'margin', y: 8 }],
  ]
  for (const [name, a] of cases)
    test(`a picture ${name}`, async () => {
      await same({ body: text(3) + holding(wrapped(a)) + text(9) }, 1)
    })

  test('a heading kept with a paragraph below its own picture goes on with it', async () => {
    const caption = para(run('Caption'), '<w:keepNext/>')
    const pagesOf = new Set<number>()
    for (const fill of [14, 15, 16, 17, 18, 19]) {
      seed = 12
      const { v, pages } = await open({ body: text(fill) + caption + holding(wrapped({ w: 6, h: 6, hRel: 'column', x: 1, y: 0, wrap: TOP_BOTTOM })) + text(2) })
      expect(await shown(v)).toEqual(printed(pages))
      const at = (one: (i: DrawItem) => boolean) => pages.findIndex((p) => p.items.some(one))
      const heading = at((i) => i.t === 'text' && i.text.startsWith('Caption'))
      expect(heading).toBe(at((i) => i.t === 'image'))
      pagesOf.add(heading)
    }
    expect([...pagesOf].sort()).toEqual([0, 1])
  })

  test('a table that keeps its last row with a paragraph below its own picture goes on with it', async () => {
    const cell = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(run(`Row${i}`), '<w:keepNext/>')}</w:tc></w:tr>`
    const table = `<w:tbl><w:tblPr><w:tblW w:w="4500" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid>${cell(1)}${cell(2)}</w:tbl>`
    const pagesOf = new Set<number>()
    for (const fill of [12, 13, 14, 15, 16, 17]) {
      seed = 12
      const { v, pages } = await open({ body: text(fill) + table + holding(wrapped({ w: 6, h: 6, hRel: 'column', x: 1, y: 0, wrap: TOP_BOTTOM })) + text(2) })
      expect({ fill, lines: await shown(v) }).toEqual({ fill, lines: printed(pages) })
      pagesOf.add(pages.findIndex((p) => p.items.some((i) => i.t === 'text' && i.text.startsWith('Row2'))))
    }
    expect([...pagesOf].sort()).toEqual([0, 1])
  })

  test('a heading kept with a drop cap and a paragraph below its own picture stays where the PDF keeps it', async () => {
    const caption = para(run('Caption'), '<w:keepNext/>')
    const cap = `<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:line="720" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="96"/></w:rPr><w:t>Q</w:t></w:r></w:p>`
    seed = 12
    await same({ body: text(15) + caption + cap + para(wrapped({ w: 6, h: 6, hRel: 'column', x: 1, y: 0, wrap: TOP_BOTTOM }) + run('short line')) + text(2) }, 1)
  })

  test('two floats side by side, a justified text and a list beside them', async () => {
    const justified = (n: number) => Array.from({ length: n }, () => para(run(sentence(30)), '<w:jc w:val="both"/>')).join('')
    const indented = Array.from({ length: 3 }, () => para(run(sentence(30)), '<w:ind w:left="720" w:firstLine="360"/>')).join('') + Array.from({ length: 3 }, () => para(run(sentence(24)), '<w:ind w:left="1440" w:hanging="360"/>')).join('')
    await same({ body: justified(1) + holding(wrapped({ h: 4, x: 0 }) + wrapped({ h: 3, x: 11, y: 1 }), '<w:jc w:val="both"/>') + justified(3) + text(2) + holding(wrapped({ h: 6, x: 0 })) + indented }, 3)
  })

  test('paragraphs with borders and shading beside a float', async () => {
    const boxed = '<w:pBdr><w:top w:val="single" w:sz="12" w:space="6"/><w:bottom w:val="single" w:sz="12" w:space="6"/></w:pBdr><w:shd w:val="clear" w:fill="EEEEEE"/>'
    await same({ body: text(2) + holding(wrapped({ h: 4, hAlign: 'right' }), boxed) + para(run(sentence(40)), boxed) + text(3) }, 1)
  })

  test('a paragraph cut by a page end, and one pushed on with its float', async () => {
    const long = holding(wrapped({ h: 4, x: 0 })) + para(run(sentence(200))) + holding(wrapped({ h: 5, x: 9 }), '<w:keepLines/>') + text(12)
    const { got } = await same({ body: text(22) + long }, 2)
    expect(got.length).toBe(2)
  })

  test('in two columns', async () => {
    const body = text(10) + holding(wrapped({ w: 2, h: 3, x: 0 })) + text(30) + holding(wrapped({ w: 2, h: 3, hAlign: 'right' })) + text(8)
    await same({ body, sectPr: A4('<w:cols w:num="2" w:space="567"/>') }, 2)
  })

  test('in a table cell, and a table after a float', async () => {
    const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="4535" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
    const table = (a: string, b: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4535"/><w:gridCol w:w="4535"/></w:tblGrid><w:tr>${cell(a)}${cell(b)}</w:tr></w:tbl>`
    await same({ body: text(2) + table(holding(wrapped({ w: 2, h: 2, x: 0.2, y: 0.2 })) + text(1), text(2)) + table(holding(wrapped({ w: 2, h: 5, hAlign: 'right' })), text(1)) + text(3) }, 2)
  })

  test('a text box that grows, a drawn shape and a chart with text round them', async () => {
    const words = ['one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight']
    await same({ body: text(2) + holding(floatBox({ w: 4, h: 1, x: 0, wrap: SQUARE }, words, true)) + text(5) + holding(floatShape({ w: 4, h: 2, x: 10, wrap: SQUARE })) + text(2) + holding(floatChart({ w: 5, h: 3, x: 0, wrap: TOP_BOTTOM })) + text(2) }, 3)
  })

  test('zoomed to 150 %', async () => {
    await same({ body: text(2) + holding(wrapped({ h: 4, x: 3, y: 0.3 })) + text(5) }, 1, { zoom: true })
  })
})

/** documents of random floats with text round them, widths, places and spacing */
function randomDoc() {
  const pick = <T>(all: T[]) => all[random(all.length)]
  const one = () =>
    floatPicture({
      w: 1 + random(9), h: 0.5 + random(50) / 10, hRel: pick(['column', 'margin', 'column']), vRel: pick(['paragraph', 'paragraph', 'paragraph', 'margin', 'page']),
      ...(random(3) ? { x: random(120) / 10 } : { hAlign: pick(['left', 'right', 'center']) }), y: random(20) / 10,
      wrap: pick([SQUARE, SQUARE, TOP_BOTTOM, '<wp:wrapSquare wrapText="largest"/>', '<wp:wrapSquare wrapText="right"/>']),
    })
  let floats = 0
  const paragraph = () => {
    const pPr = pick(['', '', '<w:jc w:val="both"/>', '<w:ind w:left="567"/>', '<w:ind w:left="567" w:hanging="283"/>', '<w:spacing w:before="240" w:after="0"/>', '<w:keepNext/>'])
    const props = pPr.startsWith('<w:spacing') ? pPr : `<w:spacing w:before="120" w:after="80"/>${pPr}`
    if (floats < 4 && !random(4)) {
      floats++
      return `<w:p><w:pPr>${props}</w:pPr>${run(`${sentence(1 + random(10))} `)}${one()}${run(sentence(1 + random(40)))}</w:p>`
    }
    return `<w:p><w:pPr>${props}</w:pPr>${run(sentence(1 + random(40)))}</w:p>`
  }
  const body = Array.from({ length: 30 }, paragraph).join('')
  return { body, floats }
}

describe('random documents with text round floats', () => {
  for (const start of [1, 2, 3, 4, 5, 6, 7, 8])
    test(`document ${start} has the lines and boxes of its PDF`, async () => {
      seed = 100 + start * 977
      const { body, floats } = randomDoc()
      await same({ body }, floats)
    })

  for (const start of [1, 3, 5])
    test(`document ${start}, typed in, stands as its saved file opened anew`, async () => {
      seed = 100 + start * 977
      const { body } = randomDoc()
      const { v } = await open({ body }, { onSave: true })
      for (let i = 0; i < 12; i++) {
        const n = await v.page.locator('.de-page-body [data-pa]').count()
        await v.page.locator('.de-page-body [data-pa]').nth(random(n)).click({ position: { x: 5 + random(20), y: 8 } })
        await v.page.keyboard.press('End')
        if (random(3) === 0) await v.page.keyboard.press('Enter')
        if (random(3) === 0) for (let k = random(12); k >= 0; k--) await v.page.keyboard.press('Backspace')
        else await v.page.keyboard.type(` ${sentence(1 + random(12))}`)
      }
      await v.page.waitForTimeout(500)
      const look = async (w: Viewer) => ({ lines: await shown(w), boxes: (await boxes(w)).map((b) => [b.page, Math.round(b.x), Math.round(b.y)]) })
      const got = await look(v)
      const saved = Buffer.from((await v.save()).bytes)
      const fresh = await viewer(
        { src: 'gen/floats.docx', editable: true, fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]) },
        {
          viewport: { width: 1600, height: 6000 },
          setup: (w) => w.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : saved, contentType: 'application/octet-stream' })),
        },
      )
      await fresh.page.waitForTimeout(800)
      expect(got).toEqual(await look(fresh))
      expect(v.errors).toEqual([])
    })
})

describe('editing beside a float with text round it', () => {
  beforeEach(() => void (seed = 12))
  const doc = () => ({ body: text(1) + para(run('beside it: ') + wrapped({ h: 4, x: 0 }) + run(sentence(60))) + text(2) })

  test('the caret goes about the lines, and typing there is set beside it', async () => {
    const { v } = await open(doc(), { onSave: true })
    const p = v.page.locator('.de-page-body [data-pa="1"]')
    const before = (await boxes(v))[0]
    await p.locator('[data-o]').first().click({ position: { x: 3, y: 5 } })
    await v.page.keyboard.press('Home')
    await v.page.keyboard.type('X')
    await v.page.keyboard.press('End')
    await v.page.keyboard.type('Y')
    await v.page.keyboard.press('ArrowDown')
    await v.page.keyboard.type('Z')
    await v.page.waitForTimeout(400)
    const typed = await p.innerText()
    expect(typed.startsWith('Xbeside it')).toBe(true)
    expect(typed).toContain('Y')
    expect(typed).toContain('Z')
    expect((await boxes(v))[0]).toEqual(before)
    // no character stands where the picture is
    const over = await p.evaluate((el) => {
      const img = el.querySelector('img')!.getBoundingClientRect()
      const range = document.createRange()
      const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
      let n = 0
      for (let t = walk.nextNode() as Text | null; t; t = walk.nextNode() as Text | null)
        for (let i = 0; i < t.length; i++) {
          range.setStart(t, i)
          range.setEnd(t, i + 1)
          const r = range.getClientRects()[0]
          if (r && r.left + 1 < img.right && r.right - 1 > img.left && r.top + r.height / 2 > img.top && r.top + r.height / 2 < img.bottom) n++
        }
      return n
    })
    expect(over).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('Backspace against its character leaves the picture; selected and deleted, the lines close up', async () => {
    const { v } = await open(doc(), { onSave: true })
    const p = v.page.locator('.de-page-body [data-pa="1"]')
    await p.locator('[data-o]').first().click({ position: { x: 3, y: 5 } })
    await v.page.keyboard.press('Home')
    for (let i = 0; i < 'beside it: '.length + 1; i++) await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('Backspace')
    await v.page.waitForTimeout(300)
    expect(await p.locator('img').count()).toBe(1)
    await p.locator('img').click()
    await v.page.locator('.de-img-sel').waitFor()
    await v.page.keyboard.press('Delete')
    await v.page.waitForTimeout(400)
    expect(await p.locator('img').count()).toBe(0)
    expect(await p.locator('.de-wrap').count()).toBe(0)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(400)
    expect(await p.locator('img').count()).toBe(1)
    expect(await p.locator('.de-wrap').count()).toBeGreaterThan(0)
    expect(v.errors).toEqual([])
  })

  test('the web page has the text round it too', async () => {
    const { v } = await open(doc())
    const { text: html } = await v.downloadAs('Web page')
    // (a float of the browser: the page reflows, so the strips of the screen's width are of no use to it)
    const web = await v.ctx.newPage()
    await web.setContent(html)
    expect(await web.locator('.de-flow-side').evaluate((e) => getComputedStyle(e).float)).toBe('left')
    expect(v.errors).toEqual([])
  })

  const cap = '<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="3"/><w:spacing w:before="0" w:after="0" w:line="759" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="76"/></w:rPr><w:t>T</w:t></w:r></w:p>'

  test('the web page has the lines beside a drop cap and a picture, not under them', async () => {
    const { v } = await open({ body: text(1) + cap + para(run(sentence(60))) + holding(wrapped({ h: 4, x: 0 })) })
    const { text: html } = await v.downloadAs('Web page')
    const web = await v.ctx.newPage()
    await web.setContent(html)
    // how far right of the letter, and of the picture, the first lines of the text beside each begin
    const past = await web.evaluate(() => {
      const lines = (p: Element) => {
        const range = document.createRange()
        // (the first piece of each line of its text, the float's not among it)
        const found = new Map<number, DOMRect>()
        for (const span of p.querySelectorAll(':scope > span[data-o]:not([data-obj])')) {
          range.selectNodeContents(span)
          for (const r of range.getClientRects()) if (r.width > 8 && !found.has(Math.round(r.top))) found.set(Math.round(r.top), r)
        }
        return [...found.values()].slice(0, 3)
      }
      const paras = [...document.querySelectorAll('.de-p')]
      const right = (e: Element) => e.getBoundingClientRect().right
      return [lines(paras[2]).map((r) => r.left - right(document.querySelector('[data-cap]')!)), lines(paras[3]).map((r) => r.left - right(document.querySelector('.de-flow-side img')!))]
    })
    expect(Math.min(...past.map((x) => x.length))).toBeGreaterThanOrEqual(2)
    expect(Math.min(...past.flat())).toBeGreaterThan(-1)
    expect(Math.max(...past.flat())).toBeLessThan(12)
    expect(v.errors).toEqual([])
  })

  test('in columns of unequal width no text is under a float or a drop cap', async () => {
    const cols = '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="3000" w:space="567"/><w:col w:w="6071"/></w:cols>'
    const { v } = await open({ body: text(1) + cap + para(run(sentence(30))) + holding(wrapped({ x: 0 })) + text(3), sectPr: A4(cols) })
    const covered = await v.page.evaluate(() => {
      const range = document.createRange()
      const paras = [...document.querySelectorAll<HTMLElement>('.de-page-body [data-pa]')]
      // (the picture, and the glyph of the letter)
      const letter = paras[1].querySelector('[data-o]')!
      const over = [document.querySelector('.de-page-body img')!.getBoundingClientRect()]
      range.selectNodeContents(letter)
      const glyph = range.getBoundingClientRect()
      let n = 0
      for (const p of paras.filter((_, i) => i !== 1)) {
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let t = walk.nextNode() as Text | null; t; t = walk.nextNode() as Text | null)
          for (let i = 0; i < t.length; i++) {
            range.setStart(t, i)
            range.setEnd(t, i + 1)
            const r = range.getClientRects()[0]
            if (!r || !/[a-z]/.test(t.data[i])) continue
            const [x, y] = [r.left + r.width / 2, r.top + r.height / 2]
            if ([...over, glyph].some((m) => x > m.left + 1 && x < m.right - 1 && y > m.top + 1 && y < m.bottom - 1)) n++
          }
      }
      return n
    })
    expect(covered).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('a key press costs no more in a long document than in a short one', async () => {
    const press = async (n: number) => {
      const body = text(2) + para(run('start ') + wrapped({ h: 4, x: 0 }) + run(sentence(40))) + text(n)
      const bytes = Buffer.from(await (await docx({ body })).arrayBuffer())
      const v = await viewer(
        { src: 'gen/floats.docx', editable: true, fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]) },
        { setup: (w) => w.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })) },
      )
      await v.page.locator('.de-page-body .de-float').first().waitFor()
      await v.page.locator('.de-page-body [data-pa="2"] [data-o]').first().click({ position: { x: 3, y: 5 } })
      await v.page.keyboard.press('End')
      // (the whole document measured first)
      await v.page.waitForTimeout(n > 500 ? 4000 : 500)
      const times: number[] = []
      for (let i = 0; i < 15; i++) {
        const t = performance.now()
        await v.page.keyboard.type('a')
        await v.page.evaluate(() => new Promise((r) => requestAnimationFrame(() => setTimeout(r, 0))))
        times.push(performance.now() - t)
      }
      await v.ctx.close()
      return times.sort((a, b) => a - b)[7]
    }
    const short = await press(200)
    const long = await press(2000)
    console.log('key press, ms: 200 paragraphs', short.toFixed(1), '2000', long.toFixed(1))
    expect(long).toBeLessThan(short * 3 + 20)
  }, 120000)
})

describe('drop caps stand on screen as in the PDF', () => {
  // (a letter no other word of these documents has)
  const cap = (kind = 'drop') => `<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap="${kind}" w:lines="3" w:hSpace="144" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:before="0" w:after="0" w:line="900" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="72"/></w:rPr><w:t>Q</w:t></w:r></w:p>`
  const without = (pages: string[][]) => pages.map((p) => p.map((l) => l.replaceAll('Q', '')).filter(Boolean))
  /** where the letter is on screen and in the PDF, and the lines of both but for it */
  const compare = async (doc: Doc) => {
    const { v, pages } = await open(doc)
    expect(without(await shown(v))).toEqual(without(printed(pages)))
    const all = (items: DrawItem[]): DrawItem[] => items.flatMap((i) => (i.t === 'group' ? all(i.items) : [i]))
    const pdf = pages.flatMap((page, n) => all(page.items).flatMap((i) => (i.t === 'text' && i.text === 'Q' ? [{ page: n, x: i.x }] : [])))
    const got = await v.page.evaluate(() =>
      [...document.querySelectorAll('.de-pages .de-page-inner')].flatMap((page, n) => {
        const from = page.getBoundingClientRect()
        const z = from.width / (page as HTMLElement).offsetWidth || 1
        return [...page.querySelectorAll('.de-page-body [data-pa] [data-o]')].filter((el) => el.textContent === 'Q').map((el) => ({ page: n, x: (el.getBoundingClientRect().left - from.left) / z }))
      }),
    )
    expect(got.length).toBe(pdf.length)
    got.forEach((g, i) => {
      expect(g.page).toBe(pdf[i].page)
      expect(Math.abs(g.x - pdf[i].x)).toBeLessThan(1)
    })
    expect(v.errors).toEqual([])
    return v
  }

  test('dropped and in the margin, at the top of a page and near its foot', async () => {
    for (const [before, kind] of [[1, 'drop'], [3, 'margin'], [22, 'drop'], [25, 'drop']] as const) {
      const v = await compare({ body: text(before) + cap(kind) + para(run(sentence(90))) + text(3) })
      await v.ctx.close()
    }
  }, 120000)

  test('in a table cell, dropped and in the margin', async () => {
    for (const kind of ['drop', 'margin']) {
      // (the second column, so that there is a place left of it)
      const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
      const body = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(para(run('left')))}${cell(cap(kind) + para(run(sentence(60))))}</w:tr></w:tbl>${text(2)}`
      const v = await compare({ body })
      await v.ctx.close()
    }
  }, 120000)

  test('the letter is text: typed over, deleted and saved, the frame kept', async () => {
    const { v } = await open({ body: text(1) + cap() + para(run(sentence(60))) }, { onSave: true })
    const letter = v.page.locator('.de-page-body [data-pa="1"] [data-o]')
    const next = v.page.locator('.de-page-body [data-pa="2"]')
    await letter.click()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type('u')
    await v.page.waitForTimeout(400)
    expect(await letter.innerText()).toBe('Qu')
    const wide = await next.locator('.de-wrap').last().evaluate((el) => parseFloat((el as HTMLElement).style.width))
    await v.page.keyboard.press('Backspace')
    await v.page.waitForTimeout(400)
    expect(await letter.innerText()).toBe('Q')
    expect(await next.locator('.de-wrap').last().evaluate((el) => parseFloat((el as HTMLElement).style.width))).toBeLessThanOrEqual(wide)
    const { bytes } = await v.save()
    const zip = new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([new Uint8Array(bytes)]))))
    expect(await (await zip.blob('word/document.xml')).text()).toContain('w:dropCap="drop"')
    expect(v.errors).toEqual([])
  }, 60000)
})

/** a floating table (w:tblpPr) `w` twips wide, its cells named `Tab<n>` and counted */
function floating(n: number, pos: string, rows = 3, w = 2800, overlap = '', ruled = true) {
  const borders = !ruled ? '' : `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="single" w:sz="4"/>`).join('')}</w:tblBorders>`
  const cell = (text: string) => `<w:tc><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${run(text)}</w:p></w:tc>`
  return `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" ${pos}/>${overlap}<w:tblW w:w="${w}" w:type="dxa"/>${borders}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="${w}"/></w:tblGrid>${Array.from({ length: rows }, (_, r) => `<w:tr>${cell(`Tab${n}row${r}`)}</w:tr>`).join('')}</w:tbl>`
}
const TEXT = 'w:vertAnchor="text" w:horzAnchor="text"'

/** `same` of the text of the flow, and each cell of the floating tables has its word where the PDF has it */
async function sameTables(doc: Doc, tables: number) {
  const out = await same(doc, 0, { lines: false })
  expect(await shown(out.v)).toEqual(printed(out.pages, /^Tab\d/))
  const got = await out.v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].flatMap((page, n) => {
      const from = page.getBoundingClientRect()
      const z = from.width / (page as HTMLElement).offsetWidth || 1
      return [...page.querySelectorAll('.de-float-tbl [data-pa]')].map((el) => {
        const text = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode() as Text
        const range = document.createRange()
        range.setStart(text, 0)
        range.setEnd(text, 1)
        const r = range.getBoundingClientRect()
        return { word: text.data, page: n, x: (r.left - from.left) / z, y: (r.top + r.height / 2 - from.top) / z }
      })
    }),
  )
  expect(await out.v.page.locator('.de-float-tbl').count()).toBe(tables)
  for (const t of got) {
    const at = out.pages[t.page].items.find((i): i is Extract<DrawItem, { t: 'text' }> => i.t === 'text' && i.text.startsWith(t.word))
    // (the baseline of the PDF is a little below the middle of the letter on screen)
    const d = { dx: (at?.x ?? -1e6) - t.x, dy: (at?.y ?? -1e6) - t.y }
    expect({ word: t.word, ...d, ok: Math.abs(d.dx) <= 1.5 && d.dy > 0 && d.dy <= 8 }).toMatchObject({ ok: true })
  }
  return out
}

describe('a floating table stands where the PDF has it, text round it', () => {
  beforeEach(() => void (seed = 12))

  const cases: [string, string][] = [
    ['at the left of the column', `${TEXT} w:tblpXSpec="left" w:tblpY="1"`],
    ['at the right of the margins', 'w:vertAnchor="text" w:horzAnchor="margin" w:tblpXSpec="right" w:tblpY="200"'],
    ['in the middle, lower than its paragraph', `${TEXT} w:tblpXSpec="center" w:tblpY="600"`],
    ['at an offset', `${TEXT} w:tblpX="3000" w:tblpY="300"`],
    ['placed by the page, over lines before its paragraph', 'w:vertAnchor="page" w:horzAnchor="page" w:tblpX="6000" w:tblpY="2600"'],
    ['placed by the margins below its paragraph', 'w:vertAnchor="margin" w:horzAnchor="margin" w:tblpX="1" w:tblpY="8000"'],
  ]
  for (const [name, pos] of cases)
    test(`a table ${name}`, async () => {
      await sameTables({ body: text(3) + floating(1, pos) + text(9) }, 1)
    })

  test('two before one paragraph, one as wide as the column, and a table of the flow after a short paragraph', async () => {
    const left = floating(1, `${TEXT} w:tblpXSpec="left" w:tblpY="1"`)
    const right = floating(2, `${TEXT} w:tblpXSpec="right" w:tblpY="1"`)
    const plain = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${para(run('plain'))}</w:tc></w:tr></w:tbl>`
    await sameTables({ body: text(2) + left + right + text(4) + floating(3, `${TEXT} w:tblpY="1"`, 2, 9000) + text(3) + floating(4, `${TEXT} w:tblpXSpec="left" w:tblpY="1"`) + para(run('short')) + plain + text(2) }, 4)
  })

  test('a right-to-left one; a page break and keep with next before its paragraph; on facing pages', async () => {
    const rtl = floating(1, `${TEXT} w:tblpXSpec="right" w:tblpY="1"`, 3, 2800, '<w:bidiVisual/>')
    const broken = para(run(sentence(12)), '<w:keepNext/>') + floating(2, `${TEXT} w:tblpXSpec="left" w:tblpY="1"`) + para(run(sentence(40)), '<w:pageBreakBefore/>')
    const inside = floating(3, 'w:vertAnchor="text" w:horzAnchor="margin" w:tblpXSpec="inside" w:tblpY="1"')
    await sameTables({ body: text(2) + rtl + text(5) + broken + text(3) + inside + text(3), settings: '<w:mirrorMargins/>', sectPr: A4('', 11906, 16838, 2268) }, 3)
  })

  test('one that does not fit goes to the next page with its paragraph; in two columns', async () => {
    await sameTables({ body: text(21) + floating(1, `${TEXT} w:tblpXSpec="right" w:tblpY="1"`, 14) + text(9) }, 1)
    await sameTables({ body: text(10) + floating(2, `${TEXT} w:tblpXSpec="left" w:tblpY="1"`, 3, 1800) + text(30), sectPr: A4('<w:cols w:num="2" w:space="567"/>') }, 1)
  })

  test('a heading kept with the next goes with it and its table; a place off the paper is held on it', async () => {
    const caption = para(run('Caption'), '<w:keepNext/>')
    for (const fill of [18, 19]) {
      seed = 12
      const { v, pages } = await open({ body: text(fill) + caption + floating(1, `${TEXT} w:tblpXSpec="left" w:tblpY="1"`, 10, 2800, '', false) + para(run(sentence(30))) })
      expect(await shown(v)).toEqual(printed(pages, /^Tab\d/))
    }
    seed = 12
    await sameTables({ body: text(3) + floating(1, 'w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1440" w:tblpY="15000"', 20, 2800, '', false) + text(8) }, 1)
  })

  test('a drop cap goes to the next page with its paragraph, and a table begins below it', async () => {
    const cap = '<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:line="760" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="96"/></w:rPr><w:t>Q</w:t></w:r></w:p>'
    const plain = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${para(run('plain'))}</w:tc></w:tr></w:tbl>`
    for (const fill of [20, 21, 22]) {
      seed = 12
      const { v, pages } = await open({ body: text(fill) + cap + para(run(sentence(150)), '<w:keepLines/>') + cap + para(run('short')) + plain + text(1) })
      // (the letter itself is on no line of the text: where it stands beside them is not the same in both, its page is, see below)
      expect((await shown(v)).map((page) => page.map((l) => l.replace('Q', '')).filter(Boolean))).toEqual(printed(pages, /^Q$/))
      const where = await v.page.evaluate(() => [...document.querySelectorAll('.de-pages .de-page-inner')].map((p) => p.querySelectorAll('[data-cap]').length))
      expect(where).toEqual(pages.map((p) => p.items.filter((i) => i.t === 'text' && i.text === 'Q').length))
    }
  })

  test('typing in a cell moves the text round it, and arrows go in and out of it', async () => {
    const body = text(2) + floating(1, `${TEXT} w:tblpXSpec="left" w:tblpY="1"`) + text(6)
    const { v } = await sameTables({ body }, 1)
    const before = await shown(v)
    const cell = v.page.locator('.de-float-tbl [data-pa]').nth(2)
    await cell.click()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type(' more words that make this cell and the table much higher than it was')
    await v.page.waitForTimeout(400)
    expect((await v.page.locator('.de-float-tbl [data-pa]').nth(2).innerText()).includes('much higher')).toBe(true)
    expect(await shown(v)).not.toEqual(before)
    const caret = () => v.page.evaluate(() => (getSelection()!.anchorNode!.parentElement!.closest('[data-pa]') as HTMLElement).dataset.pa!)
    // the arrows go through it in document order, as through a table of the flow
    const above = v.page.locator('.de-page-body [data-pa="1"]')
    await above.click({ position: { x: 300, y: (await above.boundingBox())!.height - 6 } })
    /** the paragraphs the caret comes through, one key after the other (the last cell has several lines) */
    const through = async (key: string) => {
      const seen: string[] = []
      for (let i = 0; i < 12 && seen.length < 4; i++) {
        await v.page.keyboard.press(key)
        const at = await caret()
        if (at !== seen.at(-1) && at !== (seen.length ? '' : key === 'ArrowDown' ? '1' : '3')) seen.push(at)
      }
      return seen
    }
    expect(await through('ArrowDown')).toEqual(['2.0.0.0', '2.1.0.0', '2.2.0.0', '3'])
    expect(await through('ArrowUp')).toEqual(['2.2.0.0', '2.1.0.0', '2.0.0.0', '1'])
    // and Select all takes it out with the rest, Undo brings it back floating
    await v.page.keyboard.press(`${MOD}+a`)
    await v.page.keyboard.press('Delete')
    expect(await v.page.locator('.de-page-body table').count()).toBe(0)
    await v.page.keyboard.press(`${MOD}+z`)
    await v.page.waitForSelector('.de-float-tbl table')
    expect(v.errors).toEqual([])
  })

  test('its rows, columns and widths are edited as of any table, and saved floating; a copy of it is one of the flow', async () => {
    const pos = `${TEXT} w:tblpXSpec="right" w:tblpY="1"`
    const { v } = await open({ body: text(2) + floating(1, pos) + text(6) }, { onSave: true })
    const cells = v.page.locator('.de-float-tbl td')
    await cells.first().click({ button: 'right' })
    await v.page.getByText('Insert row below', { exact: true }).last().click()
    await v.page.waitForTimeout(400)
    expect(await cells.count()).toBe(4)
    const handle = (await v.page.locator('.de-float-tbl .de-col-resize').first().boundingBox())!
    const width = (await v.page.locator('.de-float-tbl table').boundingBox())!.width
    await v.page.mouse.move(handle.x + handle.width / 2, handle.y + 4)
    await v.page.mouse.down()
    await v.page.mouse.move(handle.x + 60, handle.y + 4, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(400)
    expect((await v.page.locator('.de-float-tbl table').boundingBox())!.width).toBeGreaterThan(width + 30)
    const saved = await docxBlocks(Buffer.from((await v.save()).bytes))
    const tables = saved.filter((b) => b.t === 'tbl')
    expect(tables.map((t) => [t.rows.length, t.fl?.hAlign, t.fl?.vRel])).toEqual([[4, 'right', 'paragraph']])
    // cut away with its paragraphs and pasted, it is that table again; copied, the copy is one of the flow
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    await v.page.locator('.de-page-body [data-pa="1"]').click()
    for (const key of [`${MOD}+a`, `${MOD}+c`, 'ArrowRight', 'Enter', `${MOD}+v`]) {
      await v.page.keyboard.press(key)
      await v.page.waitForTimeout(150)
    }
    await v.page.waitForTimeout(600)
    expect(await v.page.locator('.de-page-body table').count()).toBe(2)
    expect(await v.page.locator('.de-float-tbl').count()).toBe(1)
    const again = (await docxBlocks(Buffer.from((await v.save()).bytes))).filter((b) => b.t === 'tbl')
    expect(again.map((t) => !!t.fl)).toEqual([true, false])
    expect(v.errors).toEqual([])
  })

  test('in the web page it stands at its side, and a margin letter is a drop cap in the text', async () => {
    const cap = '<w:p><w:pPr><w:framePr w:dropCap="margin" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="page"/><w:spacing w:line="760" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="96"/></w:rPr><w:t>Q</w:t></w:r></w:p>'
    const { v } = await open({ body: text(2) + floating(1, `${TEXT} w:tblpXSpec="right" w:tblpY="1"`) + text(3) + cap + text(3) })
    const { text: html } = await v.downloadAs('Web page')
    const web = await v.ctx.newPage()
    await web.setContent(html)
    const at = await web.evaluate(() => {
      const table = document.querySelector('.de-flow-side table')!.getBoundingClientRect()
      const letter = document.querySelector('[data-cap]')!.getBoundingClientRect()
      const column = document.querySelector('.de-p')!.getBoundingClientRect()
      return { table: table.right - column.right, letter: letter.left - column.left }
    })
    expect(Math.abs(at.table)).toBeLessThanOrEqual(2)
    // (a page that reflows has no margin a letter is sure to have room in)
    expect(Math.abs(at.letter)).toBeLessThanOrEqual(1)
  })
})

// (without rules: a browser lays a table with them a part of a px a row higher than the PDF, and a line at its foot
// is then beside it on one and below it on the other)
describe('random documents with floating tables', () => {
  for (const start of [1, 2, 3, 4, 5, 6])
    test(`document ${start} has the lines and cells of its PDF`, async () => {
      seed = 500 + start * 977
      const pick = <T>(all: T[]) => all[random(all.length)]
      let tables = 0
      const body = Array.from({ length: 34 }, () => {
        const props = `<w:spacing w:before="120" w:after="80"/>${pick(['', '', '<w:jc w:val="both"/>', '<w:ind w:left="567"/>', '<w:keepNext/>'])}`
        const paragraph = `<w:p><w:pPr>${props}</w:pPr>${run(sentence(1 + random(40)))}</w:p>`
        if (tables >= 4 || random(5)) return paragraph
        const horz = pick(['text', 'margin', 'page'])
        const x = horz === 'page' ? `w:tblpX="${1440 + random(5000)}"` : random(2) ? `w:tblpXSpec="${pick(['left', 'center', 'right'])}"` : `w:tblpX="${1 + random(5000)}"`
        const vert = pick(['text', 'text', 'text', 'margin', 'page'])
        const y = vert === 'text' ? 1 + random(600) : 1440 + random(6000)
        return floating(++tables, `w:vertAnchor="${vert}" w:horzAnchor="${horz}" ${x} w:tblpY="${y}"`, 1 + random(8), 1500 + random(3000), random(3) ? '' : '<w:tblOverlap w:val="never"/>', false) + paragraph
      }).join('')
      await sameTables({ body }, tables)
    })
})
