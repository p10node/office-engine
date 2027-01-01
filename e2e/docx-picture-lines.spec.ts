/** Lines with a picture, a shape, a text box or a chart in them are as high on the screen as in the PDF, and the page ends agree (#1624) */
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, type DocxParts } from '../test/docx-builder'
import { LINE_FONT, objectParts, OBJECTS, spacing } from '../test/docx-line-objects'
import { useBrowser, viewer } from './harness'

useBrowser()

const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const br = '<w:r><w:br/></w:r>'
const { picture, shape } = OBJECTS
const file = (body: string, parts: DocxParts = {}) => bareDocx(body, { ...objectParts, ...parts })
const open = async (blob: Blob, props: Record<string, unknown> = {}, font = true) => {
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer(
    { src: 'gen/case.docx', name: 'case.docx', zoom: 1, fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]), ...props },
    { viewport: { width: 1200, height: 14000 }, setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(LINE_FONT) : bytes, contentType: 'application/octet-stream' })) },
  )
  await v.page.waitForFunction((font) => (!font || [...document.fonts].some((f) => /Line Test/.test(f.family) && f.status === 'loaded')) && !document.querySelector('.de-page-skeleton'), font)
  await v.page.waitForTimeout(400)
  return v
}
type Places = Record<string, [page: number, y: number]>
/** where each label (`a1`, `b1`…) stands: its page, and how far below the first of that page (pt) */
const labels = (all: [string, number, number][]): Places => {
  const out: Places = {}
  const top = new Map<number, number>()
  for (const [t, page, y] of all) if (/^[ab]\d+$/.test(t)) (top.has(page) || top.set(page, y)), (out[t] = [page, y - top.get(page)!])
  return out
}
async function printed(blob: Blob): Promise<Places> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const part = async (name: string) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null)
  const pages = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Line Test', src: LINE_FONT }]), part })
  const all: [string, number, number][] = []
  const walk = (items: DrawItem[], i: number) => items.forEach((it) => (it.t === 'group' ? walk(it.items, i) : it.t === 'text' && all.push([it.text.trim(), i, it.y * 0.75])))
  pages.forEach((page, i) => walk(page.items, i))
  return labels(all)
}
type Shown = Awaited<ReturnType<typeof open>>
const shown = async (v: Shown): Promise<Places> =>
  labels(await v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-page')].flatMap((page, i) =>
      [...page.querySelectorAll('.de-page-body .de-p')].map((e) => [e.textContent!.replace(/\u200b/g, ''), i, e.getBoundingClientRect().bottom * (612 / page.getBoundingClientRect().width)] as [string, number, number]),
    ),
  ))
/** what of the PDF is elsewhere on the screen */
const off = (pdf: Places, at: Places) => Object.keys(pdf).filter((k) => !at[k] || at[k][0] !== pdf[k][0] || Math.abs(at[k][1] - pdf[k][1]) > 0.8).map((k) => [k, at[k], pdf[k]])

const SPACINGS = [spacing(1), spacing(1.5), spacing(2), spacing(0.5), spacing(20, 'atLeast'), spacing(61, 'atLeast'), spacing(80, 'atLeast')]
/** a paragraph of each, between two labels */
const between = (cases: [runs: string, pPr: string][]) => cases.map(([runs, pPr], i) => `${para(`a${i}`)}<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>${para(`b${i}`)}`).join('')
const LINKED = `${objectParts.rels}<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>`
const PAGE = '<w:pgSz w:w="12240" w:h="31680"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

test('every line spacing, alone and with text, in a list, a cell and over line breaks: as high as in the PDF', async () => {
  const number = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
  const cases: [string, string][] = [
    ...Object.values(OBJECTS).flatMap((make) => SPACINGS.flatMap((s): [string, string][] => [[make(80, 60), s], [r('text ') + make(80, 60), s]])),
    ...[spacing(1), spacing(2)].flatMap((s): [string, string][] => [
      [picture(80, 60) + picture(40, 30), s],
      [r('  ') + picture(80, 60) + '<w:r><w:tab/></w:r>', s],
      [picture(80, 60), number + s],
      [r('large ', '<w:sz w:val="40"/>') + r('text') + picture(80, 60), s],
      [r('text ') + picture(80, 5), s],
      [picture(80, 60) + br + r('text'), s],
      [r('text') + br + picture(80, 60) + br + picture(80, 30), s],
      [picture(80, 60).replace('<w:r>', '<w:hyperlink r:id="rIdL"><w:r>') + '</w:hyperlink>', s],
    ]),
  ]
  const cell = SPACINGS.map((s, i) => `<w:p><w:pPr>${s}</w:pPr>${picture(80, 60)}</w:p>${para(`a${900 + i}`)}`).join('')
  const mark = `${para('a990')}<w:p><w:pPr>${spacing(2)}<w:rPr><w:sz w:val="40"/></w:rPr></w:pPr>${picture(80, 60)}</w:p>${para('b990')}`
  const blob = await file(`${between(cases)}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${cell}</w:tc></w:tr></w:tbl>${mark}`, {
    sectPr: PAGE,
    rels: LINKED,
  })
  const pdf = await printed(blob)
  expect(Object.keys(pdf).length).toBe(cases.length * 2 + SPACINGS.length + 2)
  for (const props of [{}, { editable: true, onSave: true }]) {
    const v = await open(blob, props)
    expect(off(pdf, await shown(v))).toEqual([])
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})

test('a picture lower than the line its spacing makes: in a cell too it is as high as in the PDF, and drawn where its place is', async () => {
  const low = picture(30, 20)
  const turned = low.replace('<a:xfrm>', '<a:xfrm rot="10800000">')
  const cases = [low, r('text ') + low, turned].flatMap((runs) => [spacing(1), spacing(2), spacing(3), spacing(30, 'atLeast')].map((s): [string, string] => [runs, s]))
  const cell = (runs: string, label: string) => `<w:tr><w:tc><w:tcPr/>${runs}</w:tc><w:tc><w:tcPr/>${para(label)}</w:tc></w:tr>`
  const rows = cases.map(([runs, s], i) => cell(`<w:p><w:pPr>${s}</w:pPr>${runs}</w:p>`, `a${100 + i}`)).join('')
  const blob = await file(`${between(cases)}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>${para('b200')}`, { sectPr: PAGE })
  const pdf = await printed(blob)
  const v = await open(blob)
  expect(off(pdf, await shown(v))).toEqual([])
  const out = await v.page.evaluate(() => [...document.querySelectorAll('.de-pages .de-pic')].map((e) => Math.round(e.querySelector('img')!.getBoundingClientRect().top - e.getBoundingClientRect().top)))
  // (every picture of the cells is in a box of its own, and the four turned ones of the text)
  expect(out.length).toBeGreaterThanOrEqual(16)
  expect(out.filter(Boolean)).toEqual([])
  await v.ctx.close()
})

test('a picture the text leaves alone on its line has the room of one alone', async () => {
  // (lines of 468 pt, and of 289 in the cells)
  const [wide, half] = [picture(460, 30), picture(250, 30)]
  const words = r('word '.repeat(12))
  const big = r('big ', '<w:sz w:val="40"/>')
  const center = '<w:jc w:val="center"/>'
  const rtl = '<w:bidi/>'
  const number = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
  const place = (axis: string) => `<wp:position${axis} relativeFrom="page"><wp:posOffset>127000</wp:posOffset></wp:position${axis}>`
  const afloat = picture(9, 9).replace(/<wp:inline[^>]*>/, `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${place('H')}${place('V')}`).replace('<wp:docPr', '<wp:wrapNone/><wp:docPr').replace('</wp:inline>', '</wp:anchor>')
  const cases: [string, string][] = [spacing(1), spacing(2), spacing(0.5)].flatMap((s): [string, string][] => [
    [r('text ') + wide + r(' text'), s], [r('text ') + wide, s], [wide + r(' text'), s], [big + wide + big, s], [r('text ') + wide + r(' text'), center + s],
    [r('text ') + half + r(' text'), s], [half + half + r(' text'), s], [r('text ') + half + half, s], [r('text') + br + half + wide + r(' text'), s],
    [words + half + words, s], [r('text ') + wide.replace('<w:r>', '<w:hyperlink r:id="rIdL"><w:r>') + '</w:hyperlink>' + r(' text'), s],
    [r('text ') + wide + r(' text'), rtl + s], [r('text ') + half + r(' text'), rtl + s], [half + picture(100, 30) + r(' ' + 'w'.repeat(40)), rtl + s],
    [half + picture(100, 30) + r(' ' + 'w'.repeat(40)), s], [shape(460, 30) + r(' text'), s], [r('text ') + OBJECTS.box(460, 30), s],
    [picture(428, 30) + r(' text'), number + s], [half + afloat + r(' text'), s], [r('text ') + afloat + half, s],
  ])
  const cell = (runs: string, label: string) => `<w:tr><w:tc><w:tcPr/>${runs}</w:tc><w:tc><w:tcPr/>${para(label)}</w:tc></w:tr>`
  const rows = [spacing(1), spacing(2)].map((s, i) => cell(`<w:p><w:pPr>${s}</w:pPr>${r('text ') + picture(280, 30) + r(' text')}</w:p>`, `a${900 + i}`)).join('')
  const blob = await file(`${between(cases)}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>${para('b999')}`, { sectPr: PAGE, rels: LINKED })
  const pdf = await printed(blob)
  const v = await open(blob)
  expect(off(pdf, await shown(v))).toEqual([])
  await v.ctx.close()
})

test('typing beside a picture takes it off its line and puts it back', async () => {
  const three = (runs: string) => `<w:p><w:pPr>${spacing(3)}</w:pPr>${runs}</w:p>`
  const v = await open(await file([para('a0'), three(r('w ') + shape(440, 30)), para('b0'), three(shape(440, 30) + r(' evenmore')), para('b1')].join('')), { editable: true, onSave: true })
  const high = async () => {
    await v.page.waitForTimeout(300)
    const at = await shown(v)
    return [at.b0[1] - 14, at.b1[1] - at.b0[1] - 14].map(Math.round)
  }
  // (beside text: 30 and 3 below the baseline, and the 28 that the spacing adds; alone 30 and 28, and a line of 42)
  const [beside, alone, line] = [61, 58, 42]
  expect(await high()).toEqual([beside, alone + line])
  await v.selectText('w ', 'end')
  await v.page.keyboard.type('more words ')
  expect(await high()).toEqual([alone + line, alone + line])
  await v.selectText('w more words ')
  await v.page.keyboard.press('Delete')
  expect(await high()).toEqual([alone, alone + line])
  await v.selectText(' evenmore', 'end')
  for (let i = 0; i < 4; i++) await v.page.keyboard.press('Backspace')
  expect(await high()).toEqual([alone, beside])
  await v.page.keyboard.type('more')
  expect(await high()).toEqual([alone, alone + line])
  await v.selectText(' evenmore')
  await v.page.keyboard.press('Delete')
  expect(await high()).toEqual([alone, alone])
  await v.ctx.close()
})

test('a picture alone is at the top of its line, one beside text on the baseline', async () => {
  const v = await open(await file(between([[picture(80, 60), spacing(2)], [r('text') + picture(80, 60), spacing(2)], [r('text') + shape(80, 60), spacing(2)], [r('text') + OBJECTS.box(80, 60), spacing(2)], [picture(80, 60), spacing(0.5)]])))
  const at = await v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-pages .de-p')]
      .filter((p) => p.querySelector(':scope > [data-drawn]'))
      .map((p) => {
        const o = p.querySelector<HTMLElement>(':scope > [data-drawn]')!
        const box = (o.querySelector('img, .de-pic') ?? o).getBoundingClientRect()
        const text = p.querySelector(':scope > [data-o]:not([data-obj])')?.getBoundingClientRect()
        // (the letters go 0.3 em below the baseline: 3 pt)
        return +((text ? text.bottom - box.bottom : box.top - p.getBoundingClientRect().top) * (612 / p.closest('.de-page')!.getBoundingClientRect().width)).toFixed(1)
      }),
  )
  expect(at.map(Math.round)).toEqual([0, 3, 3, 3, -7])
  await v.ctx.close()
})

test('at the end of a page the picture has to fit, not the room below it', async () => {
  // (120 pt of text: a picture of 60 has 64 left, and 50; with a line of text under it, both go on)
  const sectPr = '<w:pgSz w:w="12240" w:h="5280"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
  const lined = '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="000000"/></w:pBdr>'
  const body = (n: number, runs: string, pPr = '') => `${Array.from({ length: n }, (_, i) => para(`a${i}`)).join('')}<w:p><w:pPr>${pPr}${spacing(2)}</w:pPr>${runs}</w:p>${para('b1')}`
  const texts = { fits: [4, picture(80, 60)], beside: [4, r('text') + picture(80, 59)], not: [5, picture(80, 60)], lined: [4, picture(80, 60), lined], broken: [2, picture(80, 60) + br + r('text')], wrapped: [1, r('big', '<w:sz w:val="40"/>') + picture(460, 55)] } as const
  const got: Record<string, unknown> = {}
  for (const [name, [n, runs, pPr]] of Object.entries(texts)) {
    const blob = await file(body(n, runs, pPr), { sectPr })
    const v = await open(blob)
    const on = await v.page.evaluate(() => [...document.querySelectorAll('.de-pages .de-page')].findIndex((page) => page.querySelector('[data-drawn]')))
    got[name] = [on, off(await printed(blob), await shown(v))]
    await v.ctx.close()
  }
  expect(got).toEqual({ fits: [0, []], beside: [0, []], not: [1, []], lined: [1, []], broken: [1, []], wrapped: [1, []] })
})

test('the web page saved of the document has the room as well', async () => {
  const turned = OBJECTS.box(80, 60).replace('<a:xfrm>', '<a:xfrm rot="10800000">')
  const kinds = [...Object.values(OBJECTS).map((make) => make(80, 60)), turned]
  const v = await open(await file(kinds.map((runs) => `<w:p><w:pPr>${spacing(2)}</w:pPr>${runs}</w:p>`).join('')))
  const { text } = await v.downloadAs('Web page')
  const page = await v.ctx.newPage()
  await page.setContent(text)
  const high = await page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-p')].filter((p) => p.querySelector(':scope > [data-drawn]')).map((p) => Math.round(parseFloat(getComputedStyle(p).height) * 0.75)))
  expect(high).toEqual(kinds.map(() => 74))
  await v.ctx.close()
})

test('a font that arrives later is measured anew: the room below the letters beside a picture too', async () => {
  const blob = await file(between([[r('text ') + picture(80, 60), spacing(1)], [r('text ') + picture(80, 60), spacing(2)]]))
  const v = await open(blob, { fonts: '' }, false)
  await v.page.evaluate(async () => {
    const face = new FontFace('Line Test', 'url(/gen/line.ttf)')
    document.fonts.add(await face.load())
  })
  await v.page.waitForFunction(() => Math.abs(document.querySelector('.de-pages .de-p')!.getBoundingClientRect().height / document.querySelector('.de-page')!.getBoundingClientRect().width - 14 / 612) < 0.0002)
  await v.page.waitForTimeout(400)
  expect(off(await printed(blob), await shown(v))).toEqual([])
  await v.ctx.close()
})
