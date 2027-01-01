// How high a picture makes the line it stands in, in the PDF of a document, as measured in PDFs of Word (#1624)
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, type DocxParts } from './docx-builder'
import { LINE_FONT, objectParts, OBJECTS, spacing } from './docx-line-objects'

async function layout(body: string, parts: DocxParts = {}): Promise<Page[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { ...objectParts, ...parts }))))
  const part = async (name: string) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null)
  return docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Line Test', src: LINE_FONT }]), part })
}
type Text = Extract<DrawItem, { t: 'text' }>
const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
type Picture = Extract<DrawItem, { t: 'image' }>
const pictures = (items: DrawItem[]): Picture[] => items.flatMap((i) => (i.t === 'image' ? [i] : i.t === 'group' ? pictures(i.items) : []))
const pt = (px: number) => Math.round(px * 75) / 100
const y = (page: Page, text: string) => pt(texts(page.items).find((t) => t.text.trim() === text)!.y)

const { shape } = OBJECTS
const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const br = '<w:r><w:br/></w:r>'
/** how high the lines of a paragraph of these runs are (pt): what is between a line of text above it and one below, of 14 pt */
const high = async (runs: string, pPr = '') => {
  const [page] = await layout(`${para('above')}<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>${para('under')}`)
  return Math.round((y(page, 'under') - y(page, 'above') - 14) * 100) / 100
}

test('a picture, shape, text box or chart alone: its own height, and what the spacing adds to a line of the text', async () => {
  for (const make of Object.values(OBJECTS)) {
    const at = async (pPr: string) => high(make(80, 60), pPr)
    expect(await at('')).toBe(60)
    expect(await at(spacing(1))).toBe(60)
    expect(await at(spacing(1.5))).toBe(67)
    expect(await at(spacing(2))).toBe(74)
    expect(await at(spacing(0.5))).toBe(53)
    expect(await at(spacing(20, 'atLeast'))).toBe(60)
    expect(await at(spacing(61, 'atLeast'))).toBe(61)
    expect(await at(spacing(80, 'atLeast'))).toBe(80)
    expect(await at(spacing(20, 'exact'))).toBe(20)
  }
})

test('with text beside it: it stands on the baseline, with the room below that the letters have', async () => {
  for (const runs of [r('text ') + shape(80, 60), shape(80, 60) + r(' text'), r('\u00a0') + shape(80, 60)]) {
    expect(await high(runs)).toBe(63)
    expect(await high(runs, spacing(2))).toBe(77)
    expect(await high(runs, spacing(0.5))).toBe(56)
    expect(await high(runs, spacing(61, 'atLeast'))).toBe(63)
    expect(await high(runs, spacing(80, 'atLeast'))).toBe(80)
  }
  // (of the largest text: 28 pt a line, 6 below)
  expect(await high(r('text ', '<w:sz w:val="40"/>') + shape(80, 60), spacing(2))).toBe(94)
  // (a picture that is lower than the text leaves the line as it is)
  expect(await high(r('text ') + shape(80, 5), spacing(2))).toBe(28)
})

test('spaces, tabs and the number of a list are no text beside it', async () => {
  const number = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
  for (const [runs, pPr] of [[shape(80, 60) + shape(40, 30), ''], [r('  ', '<w:sz w:val="40"/>') + shape(80, 60), ''], [`<w:r><w:tab/></w:r>${shape(80, 60)}`, ''], [shape(80, 60), number]]) {
    expect(await high(runs, pPr)).toBe(60)
    expect(await high(runs, pPr + spacing(2))).toBe(74)
  }
  // (one lower than a line of text: that line)
  expect(await high(shape(80, 5))).toBe(14)
})

test('the number of a list that is larger than the text has its room above the baseline where there is text', async () => {
  // (30 pt: 33 above the baseline, and the 3 of the text below it)
  const number = (s = '') => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${s}<w:rPr><w:sz w:val="60"/></w:rPr>`
  for (const h of [5, 20]) {
    expect(await high(r('text ') + shape(80, h), number())).toBe(36)
    expect(await high(r('text ') + shape(80, h), number(spacing(2)))).toBe(50)
    expect(await high(r('text ') + shape(80, h), number(spacing(20, 'atLeast')))).toBe(36)
  }
  expect(await high(r('text ') + shape(80, 60), number())).toBe(63)
  expect(await high(r('text ') + shape(80, 60), number(spacing(2)))).toBe(77)
  expect(await high(shape(80, 60), number())).toBe(60)
  const [page] = await layout(`${para('above')}<w:p><w:pPr>${number(spacing(2))}</w:pPr>${r('text') + shape(80, 5)}</w:p>`)
  expect(pt(texts(page.items).find((t) => t.text === 'text')!.y) - y(page, 'above')).toBe(3 + 33)
})

test('a raised number of a list, a box around the text, and a spacing below 1, beside a picture', async () => {
  // (as in PDFs of Word: only the line of the text is multiplied, which has the box in it and not what the number asks for)
  const all = async (runs: string, pPr = '', mark = '') => {
    const out: number[] = []
    for (const s of ['', spacing(2), spacing(0.5)]) out.push(await high(runs, pPr + s + mark))
    return out
  }
  const number = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
  // (10 pt up: 21 above the baseline)
  const raised = '<w:rPr><w:position w:val="20"/></w:rPr>'
  expect(await all(r('text ') + shape(80, 5), number, raised)).toEqual([24, 38, 17])
  expect(await all(r('text ') + shape(80, 60), number, raised)).toEqual([63, 77, 56])
  // (one of 30 pt: 33 above it)
  expect(await all(r('text ') + shape(80, 5), number, '<w:rPr><w:sz w:val="60"/></w:rPr>')).toEqual([36, 50, 29])
  // (a line of 3 pt and 4 to the text, above and below it)
  const boxed = r('text ', '<w:bdr w:val="single" w:sz="24" w:space="4" w:color="FF0000"/>')
  expect(await all(boxed + shape(80, 5))).toEqual([28, 56, 14])
  expect(await all(boxed + shape(80, 60))).toEqual([70, 98, 56])
})

test('a line across the page leaves its line as it was', async () => {
  const rule = (h: number) => `<w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" style="width:0;height:${h}pt" o:hr="t" stroked="f"/></w:pict></w:r>`
  expect(await high(rule(1.5), spacing(2))).toBe(28)
  expect(await high(rule(30), spacing(2))).toBe(33)
})

test('each line by what is on it', async () => {
  expect(await high(shape(80, 60) + br + r('text'), spacing(2))).toBe(74 + 28)
  expect(await high(r('text') + br + shape(80, 60) + br + shape(80, 30), spacing(2))).toBe(28 + 74 + 44)
  expect(await high(shape(80, 60) + br + shape(80, 30) + r(' text'), spacing(2))).toBe(74 + 47)
})

test('the picture is at the top of its line, the room is below it; what a spacing below 1 takes away is above it', async () => {
  const top = async (pPr: string) => {
    const [page] = await layout(`${para('above')}<w:p><w:pPr>${pPr}</w:pPr>${OBJECTS.picture(80, 60)}</w:p>`)
    return Math.round((pt(pictures(page.items)[0].y) - y(page, 'above') - 3) * 100) / 100
  }
  expect(await top(spacing(1))).toBe(0)
  expect(await top(spacing(2))).toBe(0)
  expect(await top(spacing(0.5))).toBe(-7)
  expect(await top(spacing(80, 'atLeast'))).toBe(20)
  // (in a line of an exact height it stands where the text would: at 4/5 of it)
  expect(await top(spacing(80, 'exact'))).toBe(4)
})

test('at the end of a page the picture has to fit, not the room below it', async () => {
  const body = (n: number, room: number) => [...Array.from({ length: n }, (_, i) => para(`p${i}`)), `<w:p><w:pPr>${spacing(room)}</w:pPr>${OBJECTS.picture(80, 60)}</w:p>`, para('next')].join('')
  // (100 pt of text: two lines, and 72 for the picture, which has 74 with its room)
  const sectPr = '<w:pgSz w:w="8000" w:h="4880"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
  const on = async (n: number, room: number) => (await layout(body(n, room), { sectPr })).map((p) => [texts(p.items).map((t) => t.text.trim()), pictures(p.items).length])
  expect(await on(2, 2)).toEqual([[['p0', 'p1'], 1], [['next'], 0]])
  expect(await on(3, 2)).toEqual([[['p0', 'p1', 'p2'], 0], [['next'], 1]])
})
