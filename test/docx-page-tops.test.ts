/**
 * What stands at the top of a page or a column, in the PDF and on screen: the space above a paragraph (#1543), the mark
 * behind a column break (#1731), the empty paragraph that ends a section (#1541). The places are those Word gives them.
 */
import { expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { gone } from '../src/core/docx/hidden'
import { DocxDocument } from '../src/core/docx/parser'
import { flatEnd } from '../src/core/docx/sections'
import { beside, spaceOf } from '../src/core/docx/spacing'
import type { Block, DocxMeta } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { capOf } from '../src/core/docx/wrap'
import { ZipArchive } from '../src/core/zip'
import { Engine } from '../src/core/worker/engine'
import { decodeStrips } from '../src/react/docx/beside'
import { columnsOf, lineNumbers, paginate, pieceOf, viewSections, type Lines, type PageWraps } from '../src/react/docx/paginate'
import { bareDocx, table } from './docx-builder'
import { floatShape } from './floats-fixtures'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
/** 12 pt: a line is 16 px */
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'
/** a page with room for ten lines */
const sect = (kind = '', more = '') => `${kind && `<w:type w:val="${kind}"/>`}<w:pgSz w:w="6000" w:h="3840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/>${more}`
const BR = '<w:r><w:br w:type="page"/></w:r>'
const COL = '<w:r><w:br w:type="column"/></w:r>'
const TWO = '<w:cols w:num="2" w:space="400"/>'
const t = (s: string) => `<w:r><w:t>${s}</w:t></w:r>`
const p = (runs: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`
const space = (before: number, after = 0) => `<w:spacing w:before="${before * 15}" w:after="${after * 15}"/>`
const ends = (kind = 'nextPage', pPr = '', more = '') => p('', `${pPr}<w:sectPr>${sect(kind, more)}</w:sectPr>`)
const fill = (n: number) => Array.from({ length: n }, (_, i) => p(t(`f${i}`))).join('')
/** 24 px above */
const S = space(24)

const words = (items: DrawItem[]): { text: string; y: number }[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? words(i.items) : []))

/** where the text of a page's first line is: the test font has its letters 0.8 em above the base line */
const FIRST = 48 + 0.8 * 16

/** each page as its words: "word:how far below the top of the page, px" */
async function both(body: string, mode = 15, last = sect('continuous'), compat = '') {
  const settings = `<w:compat>${compat}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat>`
  const file = await bareDocx(body, { sectPr: last, settings, rPrDefault: RPR })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(file)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const made = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  const all = made.map((x) => words(x.items))
  const pdf = all.map((x) => x.filter((w) => w.text.trim()).map((w) => `${w.text}:${Math.round(w.y - FIRST)}`))
  // the view, each paragraph measured as high as its lines and its space
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(file, {})
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const meta = events.filter((e) => e.event === 'docx:meta').pop()!.data as DocxMeta
  const heights = new WeakMap<Block, number>()
  const lines = new WeakMap<Block, Lines>()
  blocks.forEach((b, i) => {
    if (b.t === 'tbl') return lines.set(b, { ys: Array.from({ length: b.rows.length + 1 }, (_, k) => k * 16) }), heights.set(b, b.rows.length * 16)
    if (b.t !== 'p' || b.mark || gone(blocks, i) || flatEnd(blocks, i, meta.modern)) return heights.set(b, 0)
    const n = 1 + b.runs.reduce((k, r) => k + (r.t === 'text' ? r.text.split('\n').length - 1 : 0), 0)
    const { before, after } = spaceOf(b, beside(blocks, i, -1), beside(blocks, i, 1), meta.addSpace)
    const ys = Array.from({ length: n + 1 }, (_, k) => (before * 4) / 3 + k * 16)
    lines.set(b, { ys, ...(capOf(b) ? { cap: 16 } : {}) })
    heights.set(b, ys[n] + (after * 4) / 3)
  })
  const secs = viewSections(blocks, meta)
  // (beside floats: every line is narrow enough for the room they leave, or goes below them)
  const measured = new Map(blocks.map((b) => [b, { h: heights.get(b)!, l: lines.get(b) }]))
  const wraps: PageWraps = {
    plain: (b) => measured.get(b),
    sized: (b, sig) => {
      const { h, l } = measured.get(b)!
      if (!l) return { h }
      const n = l.ys.length - 1
      let y = l.ys[0]
      const ys: number[] = []
      const { w, bands } = decodeStrips(sig)
      for (let k = 0; k < n; k++, y += 16) {
        for (const x of bands) if (x.left > w - 1 && x.y < y + 15.9 && x.y + x.h > y + 0.1) y = x.y + x.h
        ys.push(y)
      }
      return { h: h - l.ys[n] + y, l: { ...l, ys: [...ys, y] } }
    },
    want: () => {},
    beside: new WeakSet(),
  }
  // (a page that has an area of its own is one that has the header of even pages)
  const areas = { evenOdd: true, of: (_: number, kind: string, box: { mt: number; mb: number }) => ({ mt: box.mt + (kind === 'even' ? 1e-6 : 0), mb: box.mb }) }
  const pages = paginate(blocks, heights, blocks.length, secs[0].avail, secs[0].cols, undefined, lines, secs, undefined, undefined, areas, undefined, wraps, meta)
  const view = pages.map((page) =>
    columnsOf(page).flatMap((c) => {
      let y = 0
      const out: string[] = []
      for (let i = c.start; i < c.end; i++) {
        const b = blocks[i]
        const { from, to } = pieceOf(c, i)
        const ys = lines.get(b)?.ys ?? [0]
        if (!from) y -= page.bare?.[i] ?? 0
        const stand = page.stand?.[i]
        if (stand === undefined) y += page.down?.[i] ?? 0
        const top = from ? y - ys[from] : stand === undefined ? y : y + Number(stand.split(',')[1])
        const said = b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('').split('\n') : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((x) => (x.blocks[0].t === 'p' && x.blocks[0].runs[0]?.t === 'text' ? x.blocks[0].runs[0].text : '')).join('')) : []
        said.slice(from, to).forEach((s, k) => s.trim() && out.push(`${s}:${Math.round(top + ys[from + k])}`))
        // (what floats takes no height)
        if (stand !== undefined || (b.t === 'p' && capOf(b))) continue
        y = top + (to === undefined ? (heights.get(b) ?? 0) : ys[to])
      }
      return out
    }),
  )
  return { pdf, view, blocks, links: made.flatMap((x) => x.items.flatMap((i) => (i.t === 'link' ? [i.dest?.page] : []))), even: pages.map((x) => !!x.area), numbers: lineNumbers(pages, blocks, heights, lines, secs) }
}

/** what both have, the filling left out */
async function tops(body: string, mode = 15, last?: string, compat?: string) {
  const { pdf, view } = await both(body, mode, last, compat)
  expect(view).toEqual(pdf)
  return pdf.map((x) => x.filter((w) => !w.startsWith('f')).join(' '))
}

for (const mode of [14, 15])
  test(`the space above a paragraph is left out at the top of a page the text goes on to (compatibility mode ${mode})`, async () => {
    expect(await tops(fill(10) + p(t('a'), S) + p(t('b'), S), mode)).toEqual(['', 'a:0 b:40'])
    // behind a page break, in the paragraph before or in one of its own
    expect(await tops(p(t('x') + BR) + p(t('a'), S), mode)).toEqual(['x:0', 'a:0'])
    expect(await tops(p(t('x')) + p(BR) + p(t('a'), S), mode)).toEqual(['x:0', 'a:0'])
    // and in the next column
    expect(await tops(fill(10) + p(t('a'), S), mode, sect('', TWO))).toEqual(['a:0'])
    // not at the start of the document or of a section, nor in the middle of a page
    expect(await tops(p(t('a'), S) + p(t('b'), S), mode)).toEqual(['a:24 b:64'])
    expect(await tops(p(t('x')) + ends() + p(t('a'), S), mode, sect('nextPage'))).toEqual(['x:0', 'a:24'])
  })

test('a column that begins below another section, or in the middle of the page, has the space; one at the top of the page has none', async () => {
  const at = async (body: string, last: string) => (await both(body, 15, last)).pdf.map((x) => x.filter((w) => !w.startsWith('f')).join(' '))
  expect(await at(p(t('x')) + ends('continuous') + fill(9) + p(t('a'), S), sect('continuous', TWO))).toEqual(['x:0 a:40'])
  expect(await at(p(t('x')) + ends('continuous') + p(t('a')) + p(COL + t('b'), S), sect('continuous', TWO))).toEqual(['x:0 a:16 b:40'])
  // balanced: the second column at the top of the page, and below a line
  const four = p(t('a'), S) + p(t('b'), S) + p(t('c'), S) + p(t('d'), `${S}<w:sectPr>${sect('continuous', TWO)}</w:sectPr>`) + p(t('y'))
  expect(await at(four, sect('continuous'))).toEqual(['a:24 b:64 c:0 d:40 y:80'])
  expect(await at(p(t('x')) + ends('continuous') + four, sect('continuous'))).toEqual(['x:0 a:40 b:80 c:40 d:80 y:96'])
})

test('a break the paragraph has itself leaves the space out from Word 2013 on, and keeps it in documents of before', async () => {
  const own = p(t('x')) + p(t('a'), `<w:pageBreakBefore/>${S}`)
  const starts = p(t('x')) + p(BR + t('a'), S)
  for (const body of [own, starts]) {
    expect(await tops(body, 15)).toEqual(['x:0', 'a:0'])
    expect(await tops(body, 14)).toEqual(['x:0', 'a:24'])
  }
})

test('the mark behind a column break has the first line of the column', async () => {
  const two = sect('', TWO)
  expect(await tops(p(t('x')) + p(COL) + p(t('a')), 15, two)).toEqual(['x:0 a:16'])
  expect(await tops(p(t('x') + COL) + p(t('a'), S), 15, two)).toEqual(['x:0 a:40'])
  expect(await tops(p(t('x')) + p(COL + t('a')), 15, two)).toEqual(['x:0 a:0'])
})

test('an empty paragraph that ends a section takes no line', async () => {
  const go = (kind: string) => [p(t('x')) + ends(kind) + p(t('a')), sect(kind)] as const
  expect(await tops(go('continuous')[0], 15, go('continuous')[1])).toEqual(['x:0 a:16'])
  expect(await tops(go('nextPage')[0], 15, go('nextPage')[1])).toEqual(['x:0', 'a:0'])
  // a full page: no blank one comes after it
  expect((await both(fill(10) + ends() + p(t('a')), 15, sect('nextPage'))).pdf.length).toBe(2)
  expect(await tops(fill(10) + ends() + p(t('a')), 15, sect('nextPage'))).toEqual(['', 'a:0'])
  // nor behind a page break, which the section would begin a page of its own after
  expect(await tops(p(t('x')) + p(BR) + ends() + p(t('a')), 15, sect('nextPage'))).toEqual(['x:0', 'a:0'])
  // (the page is counted once: the second is an even one; a bookmark on it goes to the text that is there)
  const mark = '<w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/>'
  const once = await both(p(t('x')) + p(BR + mark) + ends() + p(t('a')) + p(BR) + p(`<w:hyperlink w:anchor="here">${t('b')}</w:hyperlink>`), 15, sect('nextPage'))
  expect(once.view).toEqual([['x:0'], ['a:0'], ['b:0']])
  expect(once.pdf).toEqual(once.view)
  expect(once.even).toEqual([false, true, false])
  expect(once.links).toEqual([1])
  // (behind a column break it has the mark's line, here on a page of its own)
  expect(await tops(p(t('x') + COL, `<w:sectPr>${sect('nextPage')}</w:sectPr>`) + p(t('a')), 15, sect('nextPage'))).toEqual(['x:0', '', 'a:0'])
  // the space of the paragraphs beside it stays
  expect(await tops(p(t('x'), space(0, 8)) + ends('continuous') + p(t('a'), S))).toEqual(['x:0 a:48'])
})

test('it has one where it is all of its section, holds something, or comes after a table (from Word 2013 on)', async () => {
  expect(await tops(ends('continuous') + p(t('a')) + ends('continuous') + ends('continuous') + p(t('b')))).toEqual(['a:16 b:48'])
  expect(await tops(p(t('x')) + p(t(' '), `<w:sectPr>${sect('continuous')}</w:sectPr>`) + p(t('a')))).toEqual(['x:0 a:32'])
  const table1 = table([['c']]).replace(/<w:tblBorders>.*<\/w:tblBorders>/, '')
  const after = p(t('x')) + table1 + ends('continuous') + p(t('a'))
  expect(await tops(after, 14)).toEqual(['x:0 c:16 a:32'])
  expect(await tops(after, 15)).toEqual(['x:0 c:16 a:48'])
  // (that line hangs below the text of a full page, it begins none)
  expect(await tops(fill(9) + table1 + ends() + p(t('a')), 15, sect('nextPage'))).toEqual(['c:144', 'a:0'])
})

const KEEP = '<w:keepNext/>'
const WHOLE = '<w:keepLines/>'
const HID = p('<w:r><w:rPr><w:vanish/></w:rPr><w:t>h</w:t></w:r>', '<w:rPr><w:vanish/></w:rPr>')
/** a paragraph of `n` lines */
const many = (pre: string, n: number, pPr = '') => p(Array.from({ length: n }, (_, i) => t(`${pre}${i}`)).join('<w:r><w:br/></w:r>'), pPr)
/** rows without lines around them */
const rows = (n: number, pPr = '') => table(Array.from({ length: n }, (_, i) => [`c${i}`]), { widths: [1200] }).replace(/<w:tblBorders>.*<\/w:tblBorders>/, '').replaceAll('<w:p>', `<w:p><w:pPr>${pPr}</w:pPr>`)

/** a table at the right that text goes around, and a drop cap */
const FLOATING = (n: number) => rows(n).replace('<w:tblPr>', '<w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="2400" w:tblpY="1"/>')
const CAP = p(t('Q'), '<w:keepNext/><w:framePr w:dropCap="drop" w:lines="2" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>')

test('a line of such a paragraph that does not fit hangs below the text, and the section after it begins the next page', async () => {
  for (const kind of ['continuous', 'nextPage']) {
    expect(await tops(fill(9) + rows(1) + ends(kind) + p(t('a')) + p(t('b')), 15, sect(kind))).toEqual(['c0:144', 'a:0 b:16'])
    expect(await tops(fill(10) + ends('continuous') + ends('continuous') + p(t('a')), 15, sect(kind))).toEqual(['', 'a:0'])
    // (all of its section, with more space than there is left)
    expect(await tops(fill(9) + ends('continuous') + ends('continuous', S) + p(t('a')) + p(t('b')), 15, sect(kind))).toEqual(['', 'a:0 b:16'])
  }
})

test('keep with next does not count the paragraph that ends a section', async () => {
  for (const kind of ['continuous', 'nextPage']) {
    expect(await tops(fill(9) + p(t('k'), KEEP) + ends(kind) + p(t('a')), 15, sect(kind))).toEqual(['k:144', 'a:0'])
    expect(await tops(fill(8) + many('k', 2, KEEP) + ends(kind) + p(t('a')), 14, sect(kind))).toEqual(['k0:128 k1:144', 'a:0'])
    expect(await tops(fill(8) + rows(2, KEEP) + p(t('a'), '<w:pageBreakBefore/>'), 15, sect(kind))).toEqual(['c0:128 c1:144', 'a:0'])
    // (nor its line, where it has one)
    expect(await tops(fill(8) + rows(2, KEEP) + ends(kind) + p(t('a')), 15, sect(kind))).toEqual(['c0:128 c1:144', 'a:0'])
  }
})

test('the last paragraph or table of a section, or before a page break, has nothing to be kept with', async () => {
  const own = p(t('a'), '<w:pageBreakBefore/>')
  const last = `${KEEP}<w:sectPr>${sect('nextPage')}</w:sectPr>`
  // (what is before it is kept with its first lines)
  for (const four of [many('m', 4, KEEP) + own, many('m', 4, last) + p(t('a'))])
    expect(await tops(fill(7) + p(t('k'), KEEP) + four, 15, sect('nextPage'))).toEqual(['k:112 m0:128 m1:144', 'm2:0 m3:16', 'a:0'])
  for (const next of [own, ends() + p(t('a'))])
    expect(await tops(fill(8) + p(t('k'), KEEP) + rows(2, KEEP) + next, 14, sect('nextPage'))).toEqual(['', 'k:0 c0:16 c1:32', 'a:0'])
})

test('behind a hidden paragraph it has a line: from Word 2013 on, and before that behind a page break', async () => {
  const last = sect('continuous')
  const mid = p(t('x')) + HID + ends('continuous') + p(t('a'))
  expect(await tops(mid, 15, last)).toEqual(['x:0 a:32'])
  expect(await tops(mid, 14, last)).toEqual(['x:0 a:16'])
  for (const mode of [14, 15]) expect(await tops(p(t('x')) + p(BR) + HID + ends('continuous') + p(t('a')), mode, last)).toEqual(['x:0', 'a:16'])
})

test('behind a hidden paragraph that begins a section, the next one is its first: it has its space, on a new page too', async () => {
  const last = sect('continuous')
  // (a break of its own is behind the hidden one, which needs no page of its own at the foot of a full one)
  expect(await tops(fill(9) + p(t('x'), `<w:sectPr>${sect('continuous')}</w:sectPr>`) + HID + p(t('a'), '<w:pageBreakBefore/>'), 15, last)).toEqual(['x:144', 'a:0'])
  expect(await tops(fill(10) + p(t('x')) + ends('continuous') + HID + p(t('a'), S), 15, last)).toEqual(['', 'x:0 a:40'])
  for (const mode of [14, 15]) expect(await tops(fill(8) + p(t('x'), `<w:sectPr>${sect('continuous')}</w:sectPr>`) + HID + p(t('a'), S) + p(t('b')), mode, last)).toEqual(['x:128', 'a:24 b:40'])
})

test('what is kept together goes to the next page from a section that begins in the middle of one too', async () => {
  const last = sect('continuous')
  const x = p(t('x'), `<w:sectPr>${sect('continuous')}</w:sectPr>`)
  expect(await tops(fill(6) + x + many('k', 5, WHOLE), 15, last)).toEqual(['x:96', 'k0:0 k1:16 k2:32 k3:48 k4:64'])
  expect(await tops(fill(6) + x + many('k', 2, KEEP) + many('m', 3, WHOLE), 15, last)).toEqual(['x:96', 'k0:0 k1:16 m0:32 m1:48 m2:64'])
  expect(await tops(fill(6) + x + rows(5, KEEP) + p(t('a')), 15, last)).toEqual(['x:96', 'c0:0 c1:16 c2:32 c3:48 c4:64 a:80'])
  // (but not what is higher than a page)
  const chain = Array.from({ length: 11 }, (_, i) => p(t(`k${i}`), KEEP)).join('')
  expect((await tops(fill(6) + x + chain + p(t('a')), 15, last))[0]).toBe('x:96 k0:112 k1:128 k2:144')
  // also past the columns that are left there
  const { pdf } = await both(fill(6) + x + many('k', 5, WHOLE), 15, sect('continuous', TWO))
  expect(pdf[1]).toEqual(['k0:0', 'k1:16', 'k2:32', 'k3:48', 'k4:64'])
})

test('what is kept together is measured without the space that is left out at the top of the next page', async () => {
  const lines = (from: string, n: number) => Array.from({ length: n }, (_, i) => `${from}${i}:${i * 16}`).join(' ')
  expect(await tops(fill(2) + many('k', 10, WHOLE + S))).toEqual(['', lines('k', 10)])
  const nine = Array.from({ length: 9 }, (_, i) => `m${i}:${i * 16 + 16}`)
  const k = fill(2) + p(t('k'), KEEP + S)
  expect(await tops(k + many('m', 9, WHOLE))).toEqual(['', `k:0 ${nine.join(' ')}`])
  expect(await tops(k + many('m', 9, KEEP) + ends() + p(t('a')), 15, sect('nextPage'))).toEqual(['', `k:0 ${nine.join(' ')}`, 'a:0'])
  expect(await tops(k + many('m', 8, KEEP) + p(t('n')))).toEqual(['', `k:0 ${nine.slice(0, 8).join(' ')} n:144`])
  // (a line more is too high for any page: it goes on where it is)
  expect((await tops(k + many('m', 9, KEEP) + p(t('n'))))[0]).toBe('k:56 m0:72 m1:88 m2:104 m3:120 m4:136')
})

test('on screen a column below a section has the space too, and one of the next page has none', async () => {
  const { view } = await both(p(t('x')) + ends('continuous', '', TWO) + fill(9) + p(t('a'), S) + fill(17) + p(t('b'), S), 15, sect('continuous', TWO))
  expect(view.map((x) => x.filter((w) => !w.startsWith('f')))).toEqual([['x:0', 'a:24'], ['b:0']])
})

test('line numbers stand beside the lines where the space above is left out', async () => {
  const { view, numbers } = await both(fill(10) + p(t('a'), S) + p(t('b')), 15, sect('', '<w:lnNumType w:countBy="1"/>'))
  expect(view[1]).toEqual(['a:0', 'b:16'])
  expect(numbers![1].map((x) => [x.n, Math.round(x.y)])).toEqual([[1, 0], [2, 16]])
})

test('settings of before Word 2013 count only in documents of before', async () => {
  const split = p(t('x')) + p(BR) + p(t('a'))
  expect(await tops(split, 14, undefined, '<w:splitPgBreakAndParaMark/>')).toEqual(['x:0', 'a:16'])
  expect(await tops(split, 15, undefined, '<w:splitPgBreakAndParaMark/>')).toEqual(['x:0', 'a:0'])
  const columns = p(t('a')) + p(t('b')) + ends('continuous', '', TWO) + p(t('c'))
  expect((await both(columns, 14, undefined, '<w:noColumnBalance/>')).pdf).toEqual([['a:0', 'b:16', 'c:32']])
  expect((await both(columns, 15, undefined, '<w:noColumnBalance/>')).pdf).toEqual([['a:0', 'b:0', 'c:16']])
})

test('a floating table that begins a section at the foot of a page stands beside the text of the next', async () => {
  for (const mode of [14, 15]) expect(await tops(fill(10) + ends('continuous') + FLOATING(2) + p(t('a')) + p(t('b')), mode)).toEqual(['', 'c0:0 c1:16 a:0 b:16'])
})

test('a table of the text stands below a drop cap at the top of a page', async () => {
  expect(await tops(fill(10) + many('Q', 3, '<w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>') + p(t('a'), S) + rows(1) + p(t('b')))).toEqual(['', 'Q0:0 Q1:16 Q2:32 a:0 c0:48 b:64'])
})

/** documents of `kinds` of blocks put together by chance, the same each time: the view and the PDF have the same pages */
async function agree(count: number, make: (pick: (n: number) => number, i: number) => string) {
  let seed = 11
  const pick = (n: number) => ((seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff) >> 8) % n
  let long = 0
  for (let k = 0; k < count; k++) {
    const body = Array.from({ length: 6 + pick(18) }, (_, i) => make(pick, i)).join('') + p(t('end'))
    const { pdf, view } = await both(body, pick(2) ? 15 : 14, sect(pick(2) ? 'nextPage' : 'continuous'))
    // (a float is drawn after the text of its page)
    const sorted = (pages: string[][]) => pages.map((x) => x.sort())
    expect({ k, body, pages: sorted(view) }).toEqual({ k, body, pages: sorted(pdf) })
    if (pdf.length > 2) long++
  }
  expect(long).toBeGreaterThan(count / 2)
}
const spaces = (pick: (n: number) => number) => (pick(3) ? '' : space(pick(3) * 12, pick(3) * 8))
const some = (pick: (n: number) => number, i: number, pPr: string) => many(`w${i}.`, 1 + pick(3), pPr)

test('the view and the PDF agree on documents of all these', async () => {
  await agree(300, (pick, i) => {
    const pPr = `${pick(9) ? '' : '<w:pageBreakBefore/>'}${pick(6) ? '' : KEEP}${pick(6) ? '' : WHOLE}${spaces(pick)}`
    const what = pick(15)
    if (what === 0) return ends(pick(2) ? 'nextPage' : 'continuous', pPr)
    if (what === 1) return p(BR, pPr)
    if (what === 2) return p(BR + t(`w${i}`), pPr)
    if (what === 3) return p(t(`w${i}`) + BR, pPr)
    if (what === 4) return p('', pPr)
    if (what === 5) return HID
    if (what === 6) return rows(1 + pick(3), pick(3) ? '' : KEEP)
    return some(pick, i, pPr)
  })
}, 60_000)

test('and where text goes around floats', async () => {
  await agree(300, (pick, i) => {
    const pPr = spaces(pick)
    const what = pick(12)
    if (what === 0) return ends(pick(2) ? 'nextPage' : 'continuous', pPr)
    if (what === 1) return p(floatShape({ w: 3, h: 0.5 + pick(4) / 2, wrap: '<wp:wrapTopAndBottom/>' }) + t(`w${i}`), pPr)
    if (what === 2) return FLOATING(1 + pick(3))
    if (what === 3) return CAP
    return some(pick, i, pPr)
  })
}, 60_000)
