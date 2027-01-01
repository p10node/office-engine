/**
 * DOCX → PDF (#48): the library's own line and page layout, checked with a test font whose characters are all one em
 * wide (the space half an em) and whose lines are one em high, so every position can be worked out by hand.
 */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { PortablePages } from '../src/core/draw/portable'
import type { DrawItem, Page } from '../src/core/draw/types'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { breakPara, measurePara, mixedDirections, type Line } from '../src/core/docx/layout/para'
import { NO_FIELDS, type Env } from '../src/core/docx/layout/env'
import { formatDate } from '../src/core/docx/layout/fields'
import { held } from '../src/core/docx/layout/flow'
import { tableBox } from '../src/core/docx/layout/blocks'
import type { Paragraph, Table, TableCell } from '../src/core/docx/types'
import { writePdf } from '../src/core/pdf/writer'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { bareDocx, item, listParts, para, table, wordPart, type DocxParts } from './docx-builder'
import { testFont } from './font-builder'
import { buildFont } from './font-tables'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const fonts = () => new FontBook([{ family: 'Test Em', src: EM }])
/** the body text: Test Em at 12 pt (16 px: a character 16 px wide, a space 8 px, a line 16 px high) */
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const TINY_PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

/** a page `w` × `h` twips with margins `m` (header and footer 720 from the edges) */
const sect = (w = 12240, h = 15840, m = 1440, extra = '') =>
  `<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="${m}" w:right="${m}" w:bottom="${m}" w:left="${m}" w:header="720" w:footer="720" w:gutter="0"/>${extra}`

async function open(body: string, parts: DocxParts = {}) {
  const blob = await bareDocx(body, { rPrDefault: RPR, ...parts })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return { pkg, input: await readDocx(doc), blob }
}

async function layout(body: string, parts: DocxParts = {}, now?: Date, timeZone?: string): Promise<Page[]> {
  const { pkg, input } = await open(body, parts)
  const warnings: string[] = []
  return docxPages(input, {
    fonts: fonts(),
    part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null),
    onWarning: (w) => warnings.push(w),
    ...(now ? { now } : {}),
    ...(timeZone ? { timeZone } : {}),
  })
}

type Text = Extract<DrawItem, { t: 'text' }>

/** the text commands of a page (groups looked into, their transforms left out) */
function texts(items: DrawItem[]): Text[] {
  const out: Text[] = []
  for (const it of items) {
    if (it.t === 'text') out.push(it)
    else if (it.t === 'group') out.push(...texts(it.items))
  }
  return out
}

/** the path commands of a page (groups looked into) */
function paths(items: DrawItem[]): Extract<DrawItem, { t: 'path' }>[] {
  return items.flatMap((it) => (it.t === 'path' ? [it] : it.t === 'group' ? paths(it.items) : []))
}

/** the page's text in lines (by baseline), each line's pieces joined left to right */
function lines(p: Page): { y: number; x: number; text: string; end: number }[] {
  // (a superscript is on its line: a few px above its baseline)
  const groups: [number, Text[]][] = []
  for (const t of [...texts(p.items)].sort((a, b) => a.y - b.y)) {
    const last = groups[groups.length - 1]
    if (last && t.y - last[1][0].y < 7 && Math.abs(t.y - last[0]) < 7) {
      last[1].push(t)
      last[0] = Math.max(last[0], Math.round(t.y * 1000) / 1000)
    } else groups.push([Math.round(t.y * 1000) / 1000, [t]])
  }
  return groups
    .map(([y, ts]) => {
      ts.sort((a, b) => a.x - b.x)
      const last = ts[ts.length - 1]
      return { y, x: ts[0].x, text: ts.map((t) => t.text).join(''), end: last.x + last.advances.reduce((a, b) => a + b, 0) }
    })
}

const pageText = (p: Page) => lines(p).map((l) => l.text).join('\n')

const fontEnv = (): Env => ({ fonts: fonts(), font: '"Test Em"', size: 12, missing: () => {}, warn: () => {}, authorColor: () => '#ff0000', object: async () => null })

const p0 = (runs: Paragraph['runs'], ps: Paragraph['ps'] = {}): Paragraph => ({ t: 'p', ps, runs })
const run = (text: string) => ({ t: 'text' as const, text, s: { font: '"Test Em"', sz: 12 } })

/** the lines of a paragraph laid out `width` px wide, as text */
async function broken(p: Paragraph, width: number): Promise<{ text: string[]; lines: Line[] }> {
  const m = await measurePara(fontEnv(), p, NO_FIELDS)
  const ls = breakPara(m, width)
  const text = ls.map((l) => {
    let s = ''
    for (let k = l.from.s; k <= l.to.s && k < m.segs.length; k++) {
      const seg = m.segs[k]
      if (seg.k !== 'text') continue
      s += seg.text.slice(k === l.from.s ? l.from.i : 0, k === l.to.s ? l.to.i : seg.text.length)
    }
    return s
  })
  return { text, lines: ls }
}

describe('rarer character formats (#326)', () => {
  const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
  const page = async (runs: string, parts: DocxParts = {}) => (await layout(`<w:p>${runs}</w:p>${para('next')}`, parts))[0]
  /** the paths drawn after the page itself: the box of each, with the color of its line or fill */
  const paths = (p: Page) =>
    p.items.slice(1).flatMap((it) => {
      if (it.t !== 'path') return []
      const [xs, ys] = [it.d.flatMap((s) => ('x' in s ? [s.x] : [])), it.d.flatMap((s) => ('y' in s ? [s.y] : []))]
      const paint = it.fill ?? it.stroke!.paint
      return [{ x: [Math.min(...xs), Math.max(...xs)], y: [Math.min(...ys), Math.max(...ys)], color: paint.t === 'color' ? [paint.color.r, paint.color.g, paint.color.b] : [] }]
    })
  const BOX = '<w:bdr w:val="single" w:sz="8" w:space="0" w:color="00FF00"/>'

  test('an underline has its own color, the line through the text that of the text', async () => {
    const p = await page(r('ab', '<w:u w:val="single" w:color="FF0000"/><w:strike/>') + r('cd', '<w:u w:val="single" w:color="auto"/>'))
    expect(paths(p).map((x) => x.color)).toEqual([[255, 0, 0], [0, 0, 0], [0, 0, 0]])
  })

  test('one box around neighbours that have the same; text stands where it does without it', async () => {
    const p = await page(r('a') + r('bc', BOX) + r('de', `${BOX}<w:b/>`) + r('f') + r('g', BOX))
    // (four lines each, half a line of 1 pt outside the text)
    const ps = paths(p)
    expect(ps.length).toBe(8)
    expect(ps[0].x.map((x) => Math.round(x))).toEqual([96 + 16 - 1, 96 + 5 * 16 + 1])
    expect(ps[4].x.map((x) => Math.round(x))).toEqual([96 + 6 * 16 - 1, 96 + 7 * 16 + 1])
    expect(ps.every((x) => x.color.join() === '0,255,0')).toBe(true)
    expect(lines(p)[0]).toMatchObject({ x: 96, text: 'abcdefg', end: 96 + 7 * 16 })
    // (not where a style's is taken off)
    const styles = `<w:style w:type="character" w:styleId="K"><w:name w:val="K"/><w:rPr>${BOX}</w:rPr></w:style>`
    expect(paths(await page(r('a', '<w:rStyle w:val="K"/>'), { styles })).length).toBe(4)
    expect(paths(await page(r('a', '<w:rStyle w:val="K"/><w:bdr w:val="nil"/>'), { styles })).length).toBe(0)
  })

  test('raised and lowered text make their line higher', async () => {
    const at = async (v: string) => {
      const p = await page(r('a') + r('b', `<w:position w:val="${v}"/>`))
      const y = (t: string) => texts(p.items).find((x) => x.text === t)!.y
      return [y('b') - y('a'), y('next') - y('a')].map((x) => Math.round(x * 10) / 10)
    }
    expect(await at('0')).toEqual([0, 16])
    expect(await at('12')).toEqual([-8, 16])
    expect(await at('-12')).toEqual([8, 24])
    // (not one of an exact height, whose text stands where it does without them: the same for marks)
    const exact = async (rPr: string) => {
      const p = (await layout(`<w:p><w:pPr><w:spacing w:line="400" w:lineRule="exact"/></w:pPr>${r('a')}${r('b', rPr)}</w:p>${para('next')}`))[0]
      return ['a', 'next'].map((t) => texts(p.items).find((x) => x.text.startsWith(t))!.y)
    }
    const plain = await exact('<w:b/>')
    for (const rPr of ['<w:position w:val="12"/>', '<w:position w:val="-12"/>', '<w:em w:val="dot"/>', '<w:em w:val="underDot"/>']) expect([rPr, ...(await exact(`<w:b/>${rPr}`))]).toEqual([rPr, ...plain])
    const p = await page(r('b', '<w:position w:val="12"/>'))
    expect(texts(p.items).find((x) => x.text === 'next')!.y - texts(p.items)[0].y).toBeCloseTo(24, 1)
  })

  test('an emphasis mark over each letter, none over spaces and punctuation', async () => {
    const p = await page(r('ab c,', '<w:em w:val="dot"/>'))
    expect(paths(p).map((x) => (x.x[0] + x.x[1]) / 2)).toEqual([96 + 8, 96 + 24, 96 + 32 + 8 + 8])
    expect(paths(p)[0].y[1]).toBeLessThan(lines(p)[0].y - 12)
    const under = await page(r('ab', '<w:em w:val="underDot"/>'))
    expect(paths(under)[0].y[0]).toBeGreaterThan(lines(under)[0].y)
    expect(paths(await page(r('ab', '<w:em w:val="none"/>'))).length).toBe(0)
  })

  test('the letters under an effect are no text to copy', async () => {
    const p = await page(r('ab', '<w:emboss/>') + r('cd', '<w:outline/>'))
    const ts = texts(p.items).filter((x) => x.text !== 'next')
    expect(ts.map((x) => [x.text, !!x.echo, !!x.outline])).toEqual([['ab', true, false], ['ab', true, false], ['ab', false, false], ['cd', false, true]])
    // (letters of the color of the paper, but not where they have one)
    expect(ts[2].fill).toMatchObject({ r: 255, g: 255, b: 255 })
    expect(texts((await page(r('ab', '<w:emboss/><w:color w:val="FF0000"/>'))).items)[2].fill).toMatchObject({ r: 255, g: 0, b: 0 })
  })

  for (const [kind, font] of [['a font in the file', undefined], ['a standard font', []]] as const)
    test(`who searches or copies the PDF finds text with an effect once: ${kind}`, async () => {
      const { input } = await open(['shadow', 'emboss', 'imprint', 'outline'].map((fx) => `<w:p>${r(`Secret ${fx}`, `<w:${fx}/>`)}</w:p>`).join(''))
      const pages = await docxPages(input, { fonts: font ? new FontBook([]) : fonts(), part: async () => null })
      expect(texts(pages[0].items).filter((x) => x.echo).length).toBeGreaterThanOrEqual(5)
      const pdf = await writePdf(pages)
      const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
      const doc = await pdfjs.getDocument({ data: pdf, useSystemFonts: false, isEvalSupported: false }).promise
      const page1 = await doc.getPage(1)
      const read = (await page1.getTextContent()).items.map((x) => ('str' in x ? x.str + (x.hasEOL ? '\n' : '') : '')).join('')
      // (what is under the letters is drawn all the same: a pattern each)
      const { fnArray, argsArray } = await page1.getOperatorList()
      const patterns = fnArray.filter((f, i) => f === pdfjs.OPS.setFillColorN && argsArray[i][0] === 'TilingPattern').length
      await doc.destroy()
      expect(read.split('\n').map((l) => l.trim())).toEqual(['Secret shadow', 'Secret emboss', 'Secret imprint', 'Secret outline'])
      expect(patterns).toBe(texts(pages[0].items).filter((x) => x.echo).length)
    })

  test('ruby: the guide text stands over the middle of its base, the wider one takes the room', async () => {
    const ruby = (base: string, rt: string) => `<w:r><w:ruby><w:rubyPr><w:hps w:val="12"/></w:rubyPr><w:rt><w:r><w:t>${rt}</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>${base}</w:t></w:r></w:rubyBase></w:ruby></w:r>`
    const p = await page(r('a') + ruby('BB', 'kk') + r('c') + ruby('D', 'kkkk') + r('e'))
    const at = Object.fromEntries(texts(p.items).map((x) => [x.text, x]))
    // (the guide text is 6 pt: 8 px a letter)
    expect([at.BB.x, at.kk.x, at.c.x, at.D.x, at.kkkk.x, at.e.x]).toEqual([112, 120, 144, 168, 160, 192])
    expect(at.kk.size).toBe(8)
    expect(at.kk.y).toBeLessThan(at.BB.y - 12)
    expect(at.next.y - at.a.y).toBeCloseTo(16, 3)
    expect(at.a.y - 96).toBeGreaterThan(16)
  })

  test('raised, lowered or small text has its guide with it, as far over it as over other text', async () => {
    // (Word sets a format on the runs of the guide too)
    const drawn = async (rPr: string, guide = rPr) => {
      const p = await page(r('a') + `<w:r><w:rPr>${rPr}</w:rPr><w:ruby><w:rubyPr><w:hps w:val="12"/></w:rubyPr><w:rt><w:r><w:rPr>${guide}</w:rPr><w:t>kk</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>BB</w:t></w:r></w:rubyBase></w:ruby></w:r>`)
      return Object.fromEntries(texts(p.items).map((x) => [x.text, x]))
    }
    const plain = await drawn('')
    const gap = plain.BB.y - plain.kk.y
    for (const [rPr, up] of [['<w:position w:val="12"/>', 8], ['<w:position w:val="-12"/>', -8]] as const) {
      const at = await drawn(rPr)
      expect((await drawn(rPr, '')).kk.y).toBeCloseTo(at.kk.y, 3)
      expect(at.a.y - at.BB.y).toBeCloseTo(up, 3)
      expect(at.BB.y - at.kk.y).toBeCloseTo(gap, 3)
      // (the line has the room for it, and no more)
      expect(at.a.y - plain.a.y).toBeCloseTo(up, 3)
      expect(at.next.y - at.a.y).toBeCloseTo(plain.next.y - plain.a.y + Math.max(0, -up), 3)
    }
    // (the guide of a superscript is no superscript of its own)
    const sup = await drawn('<w:vertAlign w:val="superscript"/>')
    expect(sup.kk.size).toBe(plain.kk.size)
    expect(sup.BB.y - sup.kk.y).toBeCloseTo(gap, 3)
  })
})

describe('the color of the pages (#763)', () => {
  const back = async (el: string, settings = '<w:displayBackgroundShape/>') => {
    const body = para('Invitation') + table([['cell']], { tcPr: () => '<w:shd w:val="clear" w:fill="FFFFFF"/>' })
    const parts = { settings, files: { 'word/document.xml': wordPart('document', `${el}<w:body>${body}<w:sectPr>${sect()}</w:sectPr></w:body>`) } }
    const { input } = await open('', parts)
    const [page] = await layout('', parts)
    const hex = (c: { r: number; g: number; b: number }) => [c.r, c.g, c.b].map((x) => Math.round(x).toString(16).padStart(2, '0')).join('')
    const first = page.items[0] as Extract<DrawItem, { t: 'path' }>
    const ink = (t: string) => texts(page.items).filter((x) => t.includes(x.text)).map((x) => hex(x.fill))[0]
    return [input.meta.back, hex((first.fill as { color: { r: number; g: number; b: number } }).color), ink('Invitation'), ink('cell')]
  }

  test('they are painted with it, and automatic text is white on a dark one', async () => {
    expect(await back('<w:background w:color="1F3864"/>')).toEqual(['#1f3864', '1f3864', 'ffffff', '000000'])
    expect(await back('<w:background w:color="FFF2CC"/>')).toEqual(['#fff2cc', 'fff2cc', '000000', '000000'])
  })

  test('a color of the theme, darker or lighter', async () => {
    expect((await back('<w:background w:themeColor="accent1"/>'))[0]).toBe('#4472c4')
    expect((await back('<w:background w:color="auto" w:themeColor="text1"/>'))[0]).toBe('#000000')
    expect((await back('<w:background w:themeColor="background1" w:themeShade="80"/>'))[0]).toBe('#808080')
    expect((await back('<w:background w:themeColor="text1" w:themeTint="33"/>'))[0]).toBe('#cccccc')
  })

  test('white when the settings do not have it shown, or it is no color', async () => {
    const white = [undefined, 'ffffff', '000000', '000000']
    expect(await back('<w:background w:color="1F3864"/>', '')).toEqual(white)
    expect(await back('<w:background w:color="1F3864"/>', '<w:displayBackgroundShape w:val="0"/>')).toEqual(white)
    for (const a of ['w:color="auto"', 'w:color="red;x"', 'w:themeColor="toString"', 'w:themeColor="none"', '']) expect(await back(`<w:background ${a}/>`)).toEqual(white)
  })
})

describe('line breaking', () => {
  test('a line ends at the last space that fits; the spaces stay on it', async () => {
    // "aaa bbb ccc" is 3 + 3 + 3 characters and two spaces: 152 px
    const { text } = await broken(p0([run('aaa bbb ccc ddd')]), 160)
    expect(text).toEqual(['aaa bbb ccc ', 'ddd'])
    expect((await broken(p0([run('aaa bbb ccc ddd')]), 151)).text).toEqual(['aaa bbb ', 'ccc ddd'])
  })

  test('a word longer than the line is cut where the line ends', async () => {
    expect((await broken(p0([run('abcdefghij')]), 80)).text).toEqual(['abcde', 'fghij'])
  })

  test('a word longer than a line begins beside the number of its list item; one that has room below the number goes there (#861)', async () => {
    const marker = { text: '1.', tab: true, s: { font: '"Test Em"', sz: 12 } }
    // (the number 32 px wide, the text of the lines after it from 48 px of 208 on: 10 characters a line)
    const listed = async (runs: string[], ps: Paragraph['ps'], width = 208, m: Paragraph['marker'] = marker) => (await broken({ ...p0(runs.map(run), ps), marker: m }, width)).text
    const hang = { indL: 36, indFirst: -36 }
    expect(await listed(['abcdefghijklmnop qr'], hang)).toEqual(['1.\tabcdefghij', 'klmnop qr'])
    // in runs, and with a space after the number instead of a tab
    expect(await listed(['abcdefg', 'hijklmnop'], hang)).toEqual(['1.\tabcdefghij', 'klmnop'])
    expect(await listed(['abcdefghijklmnop'], hang, 208, { ...marker, text: '1. ', tab: false })).toEqual(['1. abcdefghij', 'klmnop'])
    // beside another word a long one is not: it goes to the next line, as in a paragraph without a number
    expect(await listed(['ab cdefghijklmno'], hang)).toEqual(['1.\tab ', 'cdefghijkl', 'mno'])
    // the first line has less room than the others: a word with room on the next one goes there whole
    expect(await listed(['abcdefghijk'], { indL: 0, indFirst: 0 })).toEqual(['1.\t', 'abcdefghijk'])
    expect(await listed(['abcdefghijklmn'], { indL: 0, indFirst: 0 })).toEqual(['1.\tabcdefghij', 'klmn'])
    // a hyphen ends a word
    expect(await listed(['abcdefghijk-lmnopqrstuvw'], { indL: 0, indFirst: 0 })).toEqual(['1.\t', 'abcdefghijk-', 'lmnopqrstuvw'])
    // a number wider than the line is broken at its own space, as before
    expect(await listed(['abcdefghijklmnop'], { indL: 0, indFirst: 0 }, 80, { ...marker, text: 'No 12.' })).toEqual(['No ', '12.\t', 'abcde', 'fghij', 'klmno', 'p'])
  })

  test('runs of other styles in one word are not broken apart; a hyphen is a break', async () => {
    const { text } = await broken(p0([run('xx ab'), { ...run('cd'), s: { font: '"Test Em"', sz: 12, b: true } }, run(' well-known')]), 112)
    expect(text).toEqual(['xx abcd ', 'well-', 'known'])
  })

  describe('soft hyphens (#871)', () => {
    /** the lines, a hyphen a line ends with as `-` */
    const cut = async (runs: Paragraph['runs'], width: number, ps: Paragraph['ps'] = {}) => {
      const { text, lines } = await broken(p0(runs, ps), width)
      for (const l of lines) expect(l.inked).toBeLessThanOrEqual(Math.max(l.w, 16) + 0.01)
      return text.map((t, i) => t + (lines[i].hyphen ? '-' : ''))
    }

    test('a line ends at one, with a hyphen; those inside a line are not seen', async () => {
      const word = [run('Donau\u00addampf\u00adschiff\u00adfahrt')]
      expect(await cut(word, 16 * 11)).toEqual(['Donaudampf-', 'schifffahrt'])
      // (no room for the hyphen after "dampf": the line ends at the one before)
      expect(await cut(word, 16 * 10.5)).toEqual(['Donau-', 'dampf-', 'schiff-', 'fahrt'])
      expect(await cut(word, 16 * 30)).toEqual(['Donaudampfschifffahrt'])
      // a part longer than the line is cut as before
      expect(await cut(word, 16 * 5)).toEqual(['Donau', 'dampf', 'schif', 'f-', 'fahrt'])
      // after a word: the part that fits stays on its line
      expect(await cut([run('ab cdef\u00adghij kl')], 16 * 8)).toEqual(['ab cdef-', 'ghij kl'])
    })

    test('in runs of their own, at the start or end of a run, twice, at the ends of the text', async () => {
      const soft = run('\u00ad')
      const bold = (t: string) => ({ ...run(t), s: { font: '"Test Em"', sz: 12, b: true } })
      expect(await cut([run('abc'), soft, run('def')], 16 * 5)).toEqual(['abc-', 'def'])
      expect(await cut([run('abc'), soft, soft, bold('def')], 16 * 5)).toEqual(['abc-', 'def'])
      expect(await cut([run('abc\u00ad'), bold('def')], 16 * 5)).toEqual(['abc-', 'def'])
      expect(await cut([run('abc'), bold('\u00addef')], 16 * 5)).toEqual(['abc-', 'def'])
      expect(await cut([run('\u00adabc\u00ad'), run(' def\u00ad')], 16 * 5)).toEqual(['abc ', 'def'])
      // a hard hyphen before one is not doubled
      expect(await cut([run('abc-\u00addef')], 16 * 5)).toEqual(['abc-', 'def'])
      expect(await cut([soft], 16 * 5)).toEqual([''])
      // (many of them, in text of changing directions: one pass)
      const many = await cut([run('ab\u00adאב\u00ad'.repeat(20000))], 16 * 7)
      expect(many.slice(0, 2)).toEqual(['abאבab-', 'אבabאב-'])
    })

    test('in capitals (ß is two), small capitals, and right-to-left text', async () => {
      const with_ = (t: string, s: object) => ({ ...run(t), s: { font: '"Test Em"', sz: 12, ...s } })
      expect(await cut([with_('aß\u00adcd', { caps: true })], 16 * 4)).toEqual(['ASS-', 'CD'])
      expect(await cut([with_('Aß\u00adcd', { smallCaps: true })], 16 * 4)).toEqual(['ASS-', 'CD'])
      expect(await cut([run('אבג\u00adדהו')], 200, { bidi: true })).toEqual(['אבגדהו'])
    })

    /** the pieces of the line at each baseline, from the left: [text, x, end] */
    const drawnLines = async (body: string, parts: DocxParts = {}) => lines((await layout(body, parts))[0])

    test('drawn: the hyphen has the look of the letter before it, stands at the end of the text, and is part of a link', async () => {
      const cell = (body: string, w = 16 * 5.5 * 15) => `<w:tbl><w:tblPr><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${w}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${body}</w:tc></w:tr></w:tbl>`
      const word = (rPr: string, pPr = '') => cell(`<w:p>${pPr}<w:r><w:rPr>${rPr}</w:rPr><w:t>abc</w:t></w:r><w:r><w:rPr>${rPr}</w:rPr><w:softHyphen/><w:t>def</w:t></w:r></w:p>`)
      const [page] = await layout(word('<w:color w:val="FF0000"/><w:u w:val="single"/>'))
      const all = texts(page.items)
      expect(all.map((t) => t.text)).toEqual(['abc', '\u00ad', 'def'])
      expect(all[1]).toMatchObject({ y: all[0].y, fill: all[0].fill, size: all[0].size })
      expect(all[1].x).toBeCloseTo(all[0].x + 48, 5)
      expect(all[1].advances).toEqual([16])
      const link = word('').replace(/(<w:p>)(.*)(<\/w:p>)/, '$1<w:hyperlink r:id="rL">$2</w:hyperlink>$3')
      const [linked] = await layout(link, { rels: `<Relationship Id="rL" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/>` })
      const areas = linked.items.filter((i) => i.t === 'link') as Extract<DrawItem, { t: 'link' }>[]
      expect(areas.map((l) => l.w)).toEqual([48, 16, 48])
      expect(new Set(areas.map((l) => l.url)).size).toBe(1)
      // right-aligned and centred with its hyphen
      const at = async (jc: string) => (await drawnLines(word('', `<w:pPr><w:jc w:val="${jc}"/></w:pPr>`))).map((l) => [l.x, l.end])
      const [left] = await at('left')
      expect((await at('right'))[0][1]).toBeCloseTo(left[0] + 88, 3)
      expect((await at('center'))[0][0]).toBeCloseTo(left[0] + 12, 3)
    })

    test('a justified line is stretched to its hyphen', async () => {
      // "aa bbbb cc" and a hyphen: 8 spaces' worth short of 624 px
      const body = para(`${'aaaa '.repeat(8)}bb\u00adbbbbbbbbbb end`, '<w:jc w:val="both"/>')
      const [first] = await drawnLines(body)
      expect(first.text.endsWith('bb\u00ad')).toBe(true)
      expect(first.end).toBeCloseTo(720, 3)
    })

    test('a search and a copy of the PDF find the word: the hyphen is read as a soft one', async () => {
      const pages = await layout(para(`${'aaaa '.repeat(7)}Donau\u00addampfschiff a-b`))
      const text = lines(pages[0]).map((l) => l.text)
      expect(text).toEqual([`${'aaaa '.repeat(7)}Donau\u00ad`, 'dampfschiff a-b'])
      const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
      const pdf = await writePdf(pages)
      // the hyphen at the end of the line is said to be a soft one: a reader joins the word again
      const ops = await inflated(pdf)
      expect(ops.match(/ActualText ?<FEFF00AD>/gi)?.length).toBe(1)
      const doc = await pdfjs.getDocument({ data: pdf, useSystemFonts: false, isEvalSupported: false }).promise
      const tc = await (await doc.getPage(1)).getTextContent()
      await doc.destroy()
      const read = tc.items.map((x) => ('str' in x ? x.str + (x.hasEOL ? '\n' : '') : '')).join('')
      // (for a reader that does not know ActualText it is a hyphen; that of "a-b" is the same glyph, and read as one)
      expect(read).toBe(`${'aaaa '.repeat(7)}Donau-\ndampfschiff a-b`)
    })
  })

  test('a hyphen at the start of a direction run still lets the line break after it', async () => {
    // (in a right-to-left paragraph "abc-אבגדה" is "abc" and "-אבגדה": the letter before the hyphen is in the run before it)
    const w = 100
    const { text } = await broken(p0([run('abc-אבגדה')], { bidi: true }), w)
    expect(text).toEqual(['abc-', 'אבגדה'])
    // (the same in a paragraph that goes the other way, where the hyphen stays with "abc")
    expect((await broken(p0([run('abc-אבגדה')]), w)).text).toEqual(['abc-', 'אבגדה'])
  })

  test('a line break ends the line; ideographs break anywhere but before closing punctuation', async () => {
    expect((await broken(p0([run('ab\ncd')]), 500)).text).toEqual(['ab', 'cd'])
    // (no file serves them: Helvetica's question mark, 556 / 1000 em)
    const cjk = await broken(p0([run('一二三四。')]), 30)
    // (the full stop does not start a line: the ideograph before it goes with it)
    expect(cjk.text).toEqual(['一二三', '四。'])
  })

  test('indents: the first line from the first-line indent, the others from the left one; the right one shortens them', async () => {
    const { lines: ls } = await broken(p0([run('aaa bbb ccc ddd eee')], { indL: 12, indFirst: 12, indR: 6 }), 200)
    // 12 pt = 16 px; the first line from 32 px, the next from 16 px; each to 200 - 8
    expect(ls[0].x).toBe(32)
    expect(ls[1].x).toBe(16)
    expect(ls[0].w).toBe(200 - 8 - 32)
  })

  test('an indent below zero takes the lines out past the margin on its side (#784)', async () => {
    const at = async (ps: object) => (await broken(p0([run('aaaa bbbb cccc dddd eeee')], ps), 200)).lines.map((l) => [l.x, l.w])
    // 30 pt = 40 px: from 40 px before the left margin; to 40 px after the right one, on every line
    expect(await at({ indL: -30 })).toEqual([[-40, 240], [-40, 240]])
    expect(await at({ indR: -30 })).toEqual([[0, 240], [0, 240]])
    // (its start is at the right in a right-to-left paragraph)
    expect(await at({ indL: -30, bidi: true })).toEqual([[0, 240], [0, 240]])
    expect(await at({ indR: -30, bidi: true })).toEqual([[-40, 240], [-40, 240]])
  })
})

describe('lines on the page', () => {
  test('right to left: a paragraph from the right, its left-to-right runs in their order, right-to-left text drawn from its end', async () => {
    const [page] = await layout(`<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t xml:space="preserve">ab </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>cd</w:t></w:r><w:r><w:t xml:space="preserve"> אבג</w:t></w:r></w:p>`)
    const ts = texts(page.items)
    const ab = ts.find((t) => t.text === 'ab ')!
    const cd = ts.find((t) => t.text === 'cd')!
    const heb = ts.find((t) => t.text.includes('א'))!
    // the Hebrew run first from the left, then "ab cd" in its order, ending at the right margin
    expect(heb.x).toBeLessThan(ab.x)
    expect(ab.x).toBeLessThan(cd.x)
    expect(cd.x + 32).toBeCloseTo(96 + 624, 1)
    expect(heb.clusters).toEqual([2, 1, 0])
  })

  describe('right to left: alignment and indents are relative to the direction of the paragraph', () => {
    // (a page 96 px wide between its margins, 96 px from the page's left edge: the line spans 96 … 192)
    const narrow = { sectPr: sect(4320, 15840, 1440) }
    const rtl = (text: string, pPr: string) => `<w:p><w:pPr><w:bidi/>${pPr}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
    const first = async (body: string, parts: DocxParts = narrow) => lines((await layout(body, parts))[0])

    test('jc left (start) is the right edge and jc right (end) the left one; none is the right edge; center and both stay', async () => {
      expect((await first(rtl('ab', '<w:jc w:val="left"/>')))[0].end).toBe(192)
      expect((await first(rtl('ab', '<w:jc w:val="start"/>')))[0].end).toBe(192)
      expect((await first(rtl('ab', '')))[0].end).toBe(192)
      expect((await first(rtl('ab', '<w:jc w:val="right"/>')))[0].x).toBe(96)
      expect((await first(rtl('ab', '<w:jc w:val="end"/>')))[0].x).toBe(96)
      expect((await first(rtl('ab', '<w:jc w:val="center"/>')))[0].x).toBe(96 + (96 - 32) / 2)
      // (a left-to-right paragraph is as it was)
      expect((await first(para('ab', '<w:jc w:val="left"/>')))[0].x).toBe(96)
      expect((await first(para('ab', '<w:jc w:val="right"/>')))[0].end).toBe(192)
    })

    test('w:ind left (start) is taken from the right edge and w:ind right (end) from the left one', async () => {
      // 720 twips: 48 px
      expect((await first(rtl('ab', '<w:ind w:left="720"/>')))[0].end).toBe(192 - 48)
      expect((await first(rtl('ab', '<w:ind w:start="720"/>')))[0].end).toBe(192 - 48)
      expect((await first(rtl('ab', '<w:jc w:val="right"/><w:ind w:right="720"/>')))[0].x).toBe(96 + 48)
      expect((await first(rtl('ab', '<w:jc w:val="right"/><w:ind w:end="720"/>')))[0].x).toBe(96 + 48)
      // the other side does not move the text
      expect((await first(rtl('ab', '<w:ind w:right="720"/>')))[0].end).toBe(192)
      // (and in a left-to-right paragraph they are as they were)
      expect((await first(para('ab', '<w:ind w:left="720"/>')))[0].x).toBe(96 + 48)
      expect((await first(para('ab', '<w:jc w:val="right"/><w:ind w:right="720"/>')))[0].end).toBe(192 - 48)
    })

    test('a first-line indent and a hanging indent move the right end of the first line', async () => {
      // 360 twips: 24 px
      expect((await first(rtl('ab', '<w:ind w:firstLine="360"/>')))[0].end).toBe(192 - 24)
      // a hanging indent: the first line starts 24 px left of the others (those are 48 px from the right edge)
      const ls = await first(rtl('ab cde', '<w:ind w:left="720" w:hanging="360"/>'))
      expect(ls.map((l) => l.text.trimEnd())).toEqual(['ab', 'cde'])
      expect(ls[0].end).toBe(192 - 24)
      expect(ls[1].end).toBe(192 - 48)
      // the indents take room from the line on both sides
      // (144 px wide, 32 px from the right edge and 16 from the left one: 96 px)
      const both = await first(rtl('ab cd ef', '<w:jc w:val="right"/><w:ind w:left="480" w:right="240"/>'), { sectPr: sect(5040, 15840, 1440) })
      expect(both.map((l) => l.text.trimEnd())).toEqual(['ab cd', 'ef'])
      expect(both[0].x).toBe(96 + 16)
    })

    test('a numbered item\'s marker stands at the right and its text hangs to the left of it', async () => {
      const parts: DocxParts = {
        ...narrow,
        files: { 'word/numbering.xml': wordPart('numbering', '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>') },
        rels: `<Relationship Id="rN" Type="${R}/numbering" Target="numbering.xml"/>`,
        types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
      }
      const [page] = await layout(rtl('ab', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'), parts)
      const ts = texts(page.items).sort((a, b) => a.x - b.x)
      const end = (t: Text) => t.x + t.advances.reduce((a, b) => a + b, 0)
      // "1" 16 px at the right edge, a tab to 48 px from it, the text left of that
      expect(ts.map((t) => t.text).join('')).toBe('ab1')
      expect(end(ts[ts.length - 1])).toBe(192)
      expect(end(ts[0])).toBe(192 - 48)
    })

    test('a justified line fills the width between the indents', async () => {
      const ls = await first(rtl('aa bb cc dd', '<w:jc w:val="both"/>'))
      expect(ls[0].text.trimEnd()).toBe('aa bb')
      expect(ls[0].x).toBeCloseTo(96, 1)
      expect(ls[0].end).toBeCloseTo(192, 1)
      const ind = await first(rtl('aa bb cc dd', '<w:jc w:val="both"/><w:ind w:left="240" w:right="480"/>'), { sectPr: sect(5040, 15840, 1440) })
      // (144 px wide: 16 px from the right edge, 32 px from the left one)
      expect(ind[0].text.trimEnd()).toBe('aa bb')
      expect(ind[0].x).toBeCloseTo(96 + 32, 1)
      expect(ind[0].end).toBeCloseTo(96 + 144 - 16, 1)
    })
  })

  describe('mixed directions', () => {
    const rtlP = (text: string) => `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
    const ltrP = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
    const word = (ts: Text[], text: string) => ts.find((t) => t.text === text)!
    const width = (t: Text) => t.advances.reduce((a, b) => a + b, 0)

    test('a number after Hebrew in a right-to-left paragraph: its digits in order, to the left of the Hebrew', async () => {
      const [page] = await layout(rtlP('אבג 123'))
      const ts = texts(page.items)
      const heb = word(ts, 'אבג')
      const num = word(ts, '123')
      expect(ts.length).toBe(2)
      expect(num.clusters).toEqual([0, 1, 2])
      expect(heb.clusters).toEqual([2, 1, 0])
      // the number, a space, the Hebrew ending at the right margin
      expect(num.x + width(num) + 8).toBeCloseTo(heb.x, 1)
      expect(heb.x + width(heb)).toBeCloseTo(96 + 624, 1)
    })

    const parts: DocxParts = { files: { 'word/media/a.png': TINY_PNG }, rels: `<Relationship Id="rImg" Type="${R}/image" Target="media/a.png"/>`, types: '<Default Extension="png" ContentType="image/png"/>' }
    const pic = `<w:r><w:drawing><wp:inline><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

    test('a picture in the line stands with the text around it, whatever the paragraph\'s direction', async () => {
      const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
      const xs = (page: Page, a: string, b: string) => {
        const ts = texts(page.items)
        const im = page.items.find((i) => i.t === 'image') as Extract<DrawItem, { t: 'image' }>
        return [ts.find((t) => t.text.includes(a))!.x, im.x, ts.find((t) => t.text.includes(b))!.x]
      }
      // Latin words around it in a right-to-left paragraph: read from the left, the picture between them
      const [rtl] = await layout(`<w:p><w:pPr><w:bidi/></w:pPr>${run('abc ')}${pic}${run(' def')}</w:p>`, parts)
      const [abc, im, def] = xs(rtl, 'abc', 'def')
      expect(abc).toBeLessThan(im)
      expect(im).toBeLessThan(def)
      // Hebrew words around it in a left-to-right paragraph: one right-to-left stretch, the second word at its left
      const [ltr] = await layout(`<w:p>${run('אבג ')}${pic}${run(' דהו')}</w:p>`, parts)
      const [first, im2, second] = xs(ltr, 'אבג', 'דהו')
      expect(second).toBeLessThan(im2)
      expect(im2).toBeLessThan(first)
    })

    test('the options may be an object whose `part` reads from itself', async () => {
      const { pkg, input } = await open(`<w:p>${pic}</w:p>`, parts)
      const warnings: string[] = []
      const opts = {
        fonts: fonts(),
        pkg,
        async part(name: string) {
          return this.pkg.has(name) ? new Uint8Array(await (await this.pkg.blob(name)).arrayBuffer()) : null
        },
        onWarning: (w: string) => void warnings.push(w),
      }
      const [page] = await docxPages(input, opts)
      expect(warnings).toEqual([])
      expect(page.items.filter((i) => i.t === 'image')).toHaveLength(1)
    })

    test('a long paragraph of mixed directions with a page field: resolving it again on each page is work the layout bounds', async () => {
      const field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
      const SAYS = 'Page fields in long paragraphs or tables that go on over many pages show the number of an earlier page: laying them out again for each page would take too long'
      const warned = async (word: string) => {
        // 150,000 characters after the page's number: forty pages
        const { pkg, input } = await open(`<w:p>${field}<w:r><w:t xml:space="preserve"> ${`${word} `.repeat(30_000)}</w:t></w:r></w:p>`)
        const warnings: string[] = []
        const pages = await docxPages(input, { fonts: fonts(), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null), onWarning: (w) => warnings.push(w) })
        expect(pages.length).toBeGreaterThan(30)
        // (the test font has no Hebrew letters, which is said too: not what is looked at here)
        return warnings.filter((w) => w.startsWith('Page fields'))
      }
      // (its directions are resolved over all its text each time the number changes: counted in the layout's budget)
      expect(await warned('אבגד')).toEqual([SAYS])
      // a paragraph of one direction is measured again by its fields alone
      expect(await warned('abcd')).toEqual([])
    })

    test('a number inside Hebrew in a left-to-right paragraph: the Hebrew runs reversed around it, its digits in order', async () => {
      const [page] = await layout(ltrP('אבג 123 דהו'))
      const ts = texts(page.items)
      const [first, heb2] = [word(ts, 'דהו'), word(ts, 'אבג')]
      const num = word(ts, '123')
      expect(num.clusters).toEqual([0, 1, 2])
      expect(first.clusters).toEqual([2, 1, 0])
      expect(heb2.clusters).toEqual([2, 1, 0])
      // read from the left: the last Hebrew word, the number, the first Hebrew word, as a Hebrew reader goes through them
      expect(first.x).toBe(96)
      expect(first.x).toBeLessThan(num.x)
      expect(num.x).toBeLessThan(heb2.x)
    })

    test('a Latin word between Hebrew words: in a right-to-left paragraph it keeps its letters in order and stands between them', async () => {
      const [page] = await layout(rtlP('אבג abc דהו'))
      const ts = texts(page.items)
      const abc = word(ts, 'abc')
      expect(abc.clusters).toEqual([0, 1, 2])
      expect(word(ts, 'דהו').x).toBeLessThan(abc.x)
      expect(abc.x).toBeLessThan(word(ts, 'אבג').x)
      expect(word(ts, 'אבג').x + width(word(ts, 'אבג'))).toBeCloseTo(720, 1)
    })

    test('Hebrew inside a left-to-right paragraph is reversed in place; the text around it is not', async () => {
      const [page] = await layout(ltrP('abc אבג def'))
      const ts = texts(page.items).sort((a, b) => a.x - b.x)
      expect(ts.map((t) => t.text)).toEqual(['abc ', 'אבג', ' def'])
      expect(ts[0].x).toBe(96)
      expect(ts[1].clusters).toEqual([2, 1, 0])
      expect(ts[0].x + width(ts[0])).toBeCloseTo(ts[1].x, 1)
      expect(ts[1].x + width(ts[1])).toBeCloseTo(ts[2].x, 1)
    })

    test('a right-to-left script of the supplementary planes (Adlam) is reversed in place, its pairs whole', async () => {
      // three Adlam capital letters, each a surrogate pair (U+1E900 …)
      const adlam = String.fromCodePoint(0x1e900, 0x1e901, 0x1e902)
      const [page] = await layout(ltrP(`abc ${adlam} def`))
      const ts = texts(page.items).sort((a, b) => a.x - b.x)
      expect(ts.map((t) => t.text)).toEqual(['abc ', adlam, ' def'])
      // (a cluster for each letter, at the first unit of its pair, last letter first)
      expect(ts[1].clusters).toEqual([4, 2, 0])
      // lines that break inside it never cut a pair
      const long = Array.from({ length: 12 }, (_, i) => String.fromCodePoint(0x1e900 + i)).join('')
      const [narrowPage] = await layout(ltrP(long), { sectPr: sect(3600, 15840, 1440) })
      const drawn = texts(narrowPage.items).map((t) => t.text)
      expect(drawn.length).toBeGreaterThan(1)
      expect(drawn.join('')).toHaveLength(long.length)
      for (const t of drawn) expect([...t].every((c) => c.codePointAt(0)! > 0xffff)).toBe(true)
    })

    test('a paragraph whose only right-to-left character is a right-to-left mark is resolved as mixed', async () => {
      expect(mixedDirections(p0([run('ab 12')]))).toBe(false)
      for (const mark of ['\u200f', '\u061c', String.fromCodePoint(0x10800), String.fromCodePoint(0x1ee00)]) expect(mixedDirections(p0([run(`ab ${mark} 12`)]))).toBe(true)
      // (the left-to-right mark is strong too, but one of the paragraph's own direction decides nothing)
      expect(mixedDirections(p0([run('ab \u200e 12')]))).toBe(false)
      // the number after the mark is a number in right-to-left text, not left to right as after "ab"
      const m = await measurePara(fontEnv(), p0([run('ab \u200f12')]), NO_FIELDS)
      const levels = m.segs.map((s) => (s.k === 'text' ? [s.text, s.lvl] : []))
      expect(levels).toEqual([['ab ', 0], ['\u200f', 1], ['12', 2]])
    })

    test('a space between two runs of a right-to-left paragraph goes with the words around it', async () => {
      const body = `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t xml:space="preserve">Hello </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>world</w:t></w:r></w:p>`
      const [page] = await layout(body)
      const ts = texts(page.items)
      // the words in their reading order from the left
      expect(word(ts, 'Hello ').x).toBeLessThan(word(ts, 'world').x)
      expect(word(ts, 'world').x + width(word(ts, 'world'))).toBeCloseTo(720, 1)
    })

    test('lines break inside mixed text: each line ends at its edge, every character is drawn once, a surrogate pair stays whole', async () => {
      const text = 'אבג דהו abc 123 וזח טיכ 😀 חזק'
      const narrow = { sectPr: sect(4320, 15840, 1440) }
      for (const [name, body] of [['rtl', rtlP(text)], ['ltr', ltrP(text)]] as const) {
        const [page] = await layout(body, narrow)
        const ts = texts(page.items)
        const ys = [...new Set(ts.map((t) => t.y))]
        expect(ys.length).toBeGreaterThan(2)
        // every non-space character once
        const drawn = ts.flatMap((t) => [...t.text]).filter((c) => c !== ' ').sort()
        expect(drawn).toEqual([...text].filter((c) => c !== ' ').sort())
        if (name === 'rtl')
          for (const y of ys) {
            // (a right-to-left line ends at the right margin: 96 + 96)
            const line = ts.filter((t) => t.y === y)
            const right = Math.max(...line.map((t) => t.x + width(t)))
            expect(right).toBeCloseTo(192, 1)
          }
        else for (const y of ys) expect(Math.min(...ts.filter((t) => t.y === y).map((t) => t.x))).toBeCloseTo(96, 1)
      }
    })

    test('Arabic digits and decimal numbers are numbers too: their digits stay in order', async () => {
      const [page] = await layout(ltrP('مرحبا ١٢٣ 1.5'))
      const ts = texts(page.items)
      expect(word(ts, '١٢٣').clusters).toEqual([0, 1, 2])
      expect(word(ts, '1.5').clusters).toEqual([0, 1, 2])
      expect(word(ts, 'مرحبا').clusters).toEqual([4, 3, 2, 1, 0])
    })
  })

  test('alignment and justification: a justified line fills its width, the last line does not', async () => {
    const pages = await layout(para('aaa bbb ccc ddd eee fff', '<w:jc w:val="both"/>'), { sectPr: sect(5040, 15840, 1440) })
    // 2160 twips of text: 144 px; "aaa bbb ccc " fits (144 - 8: its spaces stretch to the right margin)
    const ls = lines(pages[0])
    // "aaa bbb " fits (104 px of ink): the space between the words takes the 40 px left, the one that ends the line none
    expect(ls[0].text).toBe('aaa bbb ')
    expect(ls[0].x).toBe(96)
    expect(ls[0].end).toBeCloseTo(96 + 144 + 8, 1)
    expect(ls[ls.length - 1].x).toBe(96)
    expect(ls[ls.length - 1].end).toBeLessThan(96 + 144)
    const centered = lines((await layout(para('ab', '<w:jc w:val="center"/>'), { sectPr: sect(5040, 15840, 1440) }))[0])
    expect(centered[0].x).toBe(96 + (144 - 32) / 2)
    // distributed (Word's scattered text): every line fills its width, the last one too
    const spread = lines((await layout(para('aaa bbb ccc ddd eee fff', '<w:jc w:val="distribute"/>'), { sectPr: sect(5040, 15840, 1440) }))[0])
    expect(spread[0].end).toBeCloseTo(96 + 144 + 8, 1)
    expect(spread[spread.length - 1].text).toBe('eee fff')
    expect(spread[spread.length - 1].x).toBe(96)
    expect(spread[spread.length - 1].end).toBeCloseTo(96 + 144, 1)
  })

  test('a justified line that ends with a line break is stretched, unless the document says not to (#863)', async () => {
    // 468 pt of text: 624 px from 96
    const both = (text: string, more = '') => para(text, `${more}<w:jc w:val="both"/>`)
    const ends = async (body: string, settings?: string) => lines((await layout(body, settings === undefined ? {} : { settings }))[0]).map((l) => [l.text, Math.round(l.x), Math.round(l.end)])
    const off = '<w:compat><w:doNotExpandShiftReturn/></w:compat>'
    expect(await ends(both('aa bb\ncc dd ee'))).toEqual([['aa bb', 96, 720], ['cc dd ee', 96, 96 + 112]])
    expect(await ends(both('aa bb\ncc dd ee'), off)).toEqual([['aa bb', 96, 96 + 72], ['cc dd ee', 96, 96 + 112]])
    for (const val of ['0', 'false', 'off']) expect((await ends(both('aa bb\ncc'), `<w:compat><w:doNotExpandShiftReturn w:val="${val}"/></w:compat>`))[0][2]).toBe(720)
    // a line the width ends is stretched all the same, also in a table cell; a distributed one before a break too, as its last line is
    const long = Array.from({ length: 30 }, () => 'aa').join(' ')
    const wrapped = await ends(both(`${long}\nbb cc`), off)
    // (the space the line ends with stands past the margin)
    expect(wrapped.map((l) => l[2])).toEqual([728, 96 + 15 * 32 + 14 * 8, 96 + 72])
    expect((await ends(para('aa bb\ncc', '<w:jc w:val="distribute"/>'), off))[0][2]).toBe(720)
    const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="4320"/></w:tblGrid><w:tr><w:tc>${both('aa bb\ncc')}</w:tc></w:tr></w:tbl>`
    expect((await ends(cell, off))[0].slice(1)).toEqual([(await ends(cell))[0][1], (await ends(cell))[0][1] as number + 72])
  })

  test('the lines of a justified right-to-left paragraph that are not stretched begin at the right (#863)', async () => {
    const rtl = para('אב גד\nהו זח', '<w:bidi/><w:jc w:val="both"/>')
    const edges = async (settings?: string) => {
      const ts = texts((await layout(rtl, { settings }))[0].items)
      return [...new Set(ts.map((t) => t.y))].map((y) => {
        const on = ts.filter((t) => t.y === y)
        return [Math.min(...on.map((t) => t.x)), Math.max(...on.map((t) => t.x + t.advances.reduce((a, b) => a + b, 0)))].map(Math.round)
      })
    }
    const [first, last] = await edges('<w:compat><w:doNotExpandShiftReturn/></w:compat>')
    expect([first[1], last[1]]).toEqual([720, 720])
    expect(first[0]).toBeGreaterThan(600)
    // (stretched without the setting)
    expect((await edges(''))[0]).toEqual([96, 720])
  })

  test('tab stops: a right stop with a dot leader, a centered one, a decimal one, the default stops', async () => {
    const tabs = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="4320"/></w:tabs>'
    const [page] = await layout(para('Intro\t7', tabs) + para('a\tb', '<w:tabs><w:tab w:val="center" w:pos="2880"/></w:tabs>') + para('x\t12.5', '<w:tabs><w:tab w:val="decimal" w:pos="2880"/></w:tabs>') + para('ab\tc'))
    const all = texts(page.items)
    // the 7 ends at the stop (4320 twips: 288 px from the margin)
    const seven = all.find((t) => t.text === '7')!
    expect(seven.x + 16).toBeCloseTo(96 + 288, 1)
    const leader = all.find((t) => /^\.+$/.test(t.text))!
    expect(leader.text.length).toBeGreaterThan(5)
    expect(leader.x + leader.text.length * 16).toBeLessThanOrEqual(seven.x + 0.01)
    // centered on 192 px
    const b = all.find((t) => t.text === 'b')!
    expect(b.x + 8).toBeCloseTo(96 + 192, 1)
    // the decimal point on the stop: "12" ends at it
    const num = all.find((t) => t.text === '12.5')!
    expect(num.x + 32).toBeCloseTo(96 + 192, 1)
    // past "ab" (32 px) the next default stop is half an inch (48 px)
    const c = all.find((t) => t.text === 'c')!
    expect(c.x).toBeCloseTo(96 + 48, 1)
  })

  test("a decimal tab aligns on the document's decimal symbol, not on a grouping character (#318)", async () => {
    const stop = '<w:tabs><w:tab w:val="decimal" w:pos="2880"/></w:tabs>'
    // (the digits before the symbol, from the stop at 2880 twips = 192 px back: a character is 16 px wide)
    const starts = async (texts: string[], settings?: string) => {
      const [page] = await layout(texts.map((t) => para('\t' + t, stop)).join(''), settings === undefined ? {} : { settings })
      return lines(page).map((l) => 96 + 192 - l.x)
    }
    expect(await starts(['1,234.50', '7.5', '100'], '<w:decimalSymbol w:val="."/>')).toEqual([5 * 16, 16, 3 * 16])
    expect(await starts(['1.234,5', '7,5', '1.234'], '<w:decimalSymbol w:val=","/>')).toEqual([5 * 16, 16, 5 * 16])
    expect(await starts(['1,234.50', '1.234,50', '3,5', '1,234'])).toEqual([5 * 16, 5 * 16, 16, 5 * 16])
    // a number in two runs, its symbol at the end of the first
    const [page] = await layout(`<w:p><w:pPr>${stop}</w:pPr><w:r><w:tab/><w:t>1,234.</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>50</w:t></w:r></w:p>`)
    expect(lines(page)[0].x).toBe(96 + 192 - 5 * 16)
  })

  test('a hanging indent is a tab stop: the text after a list marker starts where the next lines do', async () => {
    const [page] = await layout(para('1.\tItem text that is long enough to go on', '<w:ind w:left="1440" w:hanging="720"/>'), { sectPr: sect(6480, 15840, 1440) })
    const ls = lines(page)
    const item = texts(page.items).find((t) => t.text.startsWith('Item'))!
    expect(ls[0].x).toBe(96 + 48)
    expect(item.x).toBe(96 + 96)
    expect(ls[1].x).toBe(96 + 96)
  })

  test('a list number ends at, or is centred on, its place when the level says so; the text is where it was (#207)', async () => {
    // (from the text margin, px: where the number starts and ends, where the text starts)
    const at = async (lvl: string, text = 'text') => {
      const [page] = await layout(item(text), listParts(lvl))
      const ts = texts(page.items).sort((a, b) => a.x - b.x)
      const end = ts[0].x + ts[0].advances.reduce((a, b) => a + b, 0)
      return [ts[0].x - 96, end - 96, ts.find((t) => t.text.includes(text))!.x - 96]
    }
    const level = (text: string, jc: string, more = '', ind = 'w:left="1440" w:hanging="720"') => `<w:numFmt w:val="decimal"/>${more}<w:lvlText w:val="${text}"/><w:lvlJc w:val="${jc}"/><w:pPr><w:ind ${ind}/></w:pPr>`
    // the number's place is 48 px in, the text's 96 px; "1." is 32 px wide
    expect(await at(level('%1.', 'left'))).toEqual([48, 80, 96])
    expect(await at(level('%1.', 'right'))).toEqual([16, 48, 96])
    expect(await at(level('%1.', 'end'))).toEqual([16, 48, 96])
    expect(await at(level('%1.', 'center'))).toEqual([32, 64, 96])
    // wider than the indent: the next default stop (48 px apart) when it starts there; it fits when it ends there
    expect(await at(level('Art%1.', 'left'))).toEqual([48, 128, 144])
    expect(await at(level('Art%1.', 'right'))).toEqual([-32, 48, 96])
    // a space, or nothing, after it (w:suff)
    expect((await at(level('%1.', 'right', '<w:suff w:val="space"/>')))[2]).toBe(56)
    expect((await at(level('%1.', 'right', '<w:suff w:val="nothing"/>')))[2]).toBe(48)
    // right-to-left: the same from the right margin, also for a number that goes past it (the text's right edge, the number's left)
    const rtl = async (jc: string, ind: string) => {
      const [page] = await layout(item('\u05d0\u05d1').replace('</w:pPr>', '<w:bidi/></w:pPr>'), listParts(level('Art%1.', jc, '', ind)))
      const ts = texts(page.items).sort((a, b) => a.x - b.x)
      return [816 - 96 - (ts[0].x + ts[0].advances.reduce((a, b) => a + b, 0)), 816 - 96 - ts[1].x]
    }
    expect((await rtl('right', 'w:left="1440" w:hanging="720"'))[1]).toBeCloseTo(48)
    expect((await rtl('right', 'w:left="720" w:hanging="720"'))[1]).toBeCloseTo(0)
    expect((await rtl('right', 'w:left="720" w:hanging="720"'))[0]).toBeCloseTo(48)
  })

  test('the text after a list number ends at a right stop, is centred on a centre one, has its point at a decimal one (as in the view, #207)', async () => {
    const at = async (kind: string, text: string) => {
      const [page] = await layout(item(text), listParts(`<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:tabs><w:tab w:val="${kind}" w:pos="4000"/></w:tabs><w:ind w:firstLine="720"/></w:pPr>`))
      const t = texts(page.items).find((x) => x.text.includes(text))!
      return [t.x - 96, t.x - 96 + t.advances.reduce((a, b) => a + b, 0)]
    }
    const stop = (200 * 96) / 72
    expect((await at('right', 'ab'))[1]).toBeCloseTo(stop)
    const [a, b] = await at('center', 'ab')
    expect((a + b) / 2).toBeCloseTo(stop)
    expect((await at('decimal', '1.5'))[0]).toBeCloseTo(stop - 16)
  })

  test('line spacing: single from the font, multiples, exact and at least', async () => {
    const pitch = async (spacing: string) => {
      const ls = lines((await layout(para('a\nb', `<w:spacing ${spacing}/>`)))[0])
      return ls[1].y - ls[0].y
    }
    expect(await pitch('w:line="240" w:lineRule="auto"')).toBeCloseTo(16)
    expect(await pitch('w:line="480" w:lineRule="auto"')).toBeCloseTo(32)
    expect(await pitch('w:line="400" w:lineRule="exact"')).toBeCloseTo((20 * 96) / 72, 1)
    expect(await pitch('w:line="200" w:lineRule="atLeast"')).toBeCloseTo(16)
    expect(await pitch('w:line="480" w:lineRule="atLeast"')).toBeCloseTo(32)
  })

  test('contextual spacing drops the space between paragraphs of one style', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="L"><w:name w:val="L"/><w:pPr><w:spacing w:after="240"/><w:contextualSpacing/></w:pPr></w:style>'
    const [page] = await layout(para('a', '<w:pStyle w:val="L"/>') + para('b', '<w:pStyle w:val="L"/>'), { styles })
    const l = lines(page)
    expect(l[1].y - l[0].y).toBeCloseTo(16)
  })

  describe('the space between two paragraphs (#665)', () => {
    const ADD = '<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>'
    const space = (before: number | undefined, after?: number, more = '') => `<w:spacing${before === undefined ? '' : ` w:before="${before * 20}"`}${after === undefined ? '' : ` w:after="${after * 20}"`}/>${more}`
    const AUTO = '<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/>'
    const lines0 = 96 + 16 * 0.8
    /** the room above each line under the one before it (the first: under the top margin), pt; a line is 12 pt high */
    const gaps = async (body: string, parts: Parameters<typeof layout>[1] = {}) =>
      (await layout(body, parts)).map((page) => lines(page).map((l, i, all) => Math.round(((l.y - (i ? all[i - 1].y + 16 : lines0)) * 72) / 96)))
    const two = para('a', space(10, 15)) + para('b', space(20, 0))

    test('is the larger of the two, and both only where the document says so', async () => {
      expect(await gaps(two)).toEqual([[10, 20]])
      expect(await gaps(two, { settings: '' })).toEqual([[10, 20]])
      expect(await gaps(two, { settings: ADD })).toEqual([[10, 35]])
      expect(await gaps(two, { settings: ADD.replace('/></w:c', ' w:val="0"/></w:c') })).toEqual([[10, 20]])
      expect(await gaps(para('a', space(0, 15)) + para('b', space(6)) + para('c', space(15)))).toEqual([[0, 15, 15]])
    })

    test('a paragraph that starts a page or a section gives up what the one before it has; one after a table does not', async () => {
      expect(await gaps(para('a', space(0, 15)) + para('b', `<w:pageBreakBefore/>${space(20)}`))).toEqual([[0], [5]])
      expect(await gaps(para('a', space(0, 15)) + para('b', `<w:pageBreakBefore/>${space(20)}`), { settings: ADD })).toEqual([[0], [20]])
      const end = `<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
      expect(await gaps(para('a', space(0, 15) + end) + para('b', space(20)))).toEqual([[0], [5]])
      const [after] = await gaps(para('a', space(0, 15)) + table([['t']]) + para('b', space(20)))
      expect(after[2]).toBeGreaterThanOrEqual(20)
    })

    test('contextual spacing: a paragraph that leaves its space out has none to give or to take', async () => {
      const styles = '<w:style w:type="paragraph" w:styleId="L"><w:name w:val="L"/></w:style>'
      const L = '<w:pStyle w:val="L"/>'
      const ctx = '<w:contextualSpacing/>'
      expect(await gaps(para('a', L + space(0, 15, ctx)) + para('b', L + space(20)), { styles })).toEqual([[0, 20]])
      expect(await gaps(para('a', L + space(0, 15)) + para('b', L + space(20, 0, ctx)), { styles })).toEqual([[0, 15]])
      expect(await gaps(para('a', L + space(0, 15, ctx)) + para('b', space(20, 0, ctx)), { styles })).toEqual([[0, 20]])
    })

    test('automatic spacing: 14 pt as in HTML, none above the first paragraph and between the items of one list', async () => {
      expect(await gaps(para('a', AUTO) + para('b', AUTO) + para('c', space(20)))).toEqual([[0, 14, 20]])
      const parts = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>', '<w:numFmt w:val="decimal"/><w:lvlText w:val="%2)"/>')
      const files = { 'word/numbering.xml': String(parts.files!['word/numbering.xml']).replace('</w:numbering>', '<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num></w:numbering>') }
      const list = para('a', AUTO) + item('b', 0, AUTO) + item('c', 1, AUTO) + item('d', 0, AUTO)
      const other = item('e', 0, AUTO).replace('numId w:val="1"', 'numId w:val="2"')
      expect(await gaps(list + other + para('f', AUTO), { ...parts, files })).toEqual([[0, 14, 0, 0, 14, 14]])
      // (a space of its own is not automatic)
      expect(await gaps(item('b', 0, space(0, 6)) + item('c', 0, space(8)), parts)).toEqual([[0, 8]])
    })

    test('automatic spacing: 5 and 10 pt where the spaces are added up', async () => {
      expect(await gaps(para('a', AUTO) + para('b', AUTO), { settings: ADD })).toEqual([[5, 15]])
    })

    test('automatic spacing of a style switched off: the space is the paragraph\'s, else the style\'s own', async () => {
      const web = (own: string) => ({ styles: `<w:style w:type="paragraph" w:styleId="Web"><w:name w:val="Web"/><w:pPr><w:spacing ${own} w:beforeAutospacing="1" w:afterAutospacing="1"/></w:pPr></w:style>` })
      const p = (text: string, attrs: string) => para(text, `<w:pStyle w:val="Web"/><w:spacing ${attrs}/>`)
      const OFF = 'w:beforeAutospacing="0" w:afterAutospacing="false"'
      // (Word writes both: 5 pt is what it is without the automatic one)
      const both = web('w:before="100" w:after="140"')
      expect(await gaps(p('a', OFF) + p('b', OFF) + p('c', OFF), both)).toEqual([[5, 7, 7]])
      expect(await gaps(p('a', OFF) + p('b', OFF), web(''))).toEqual([[0, 0]])
      expect(await gaps(p('a', '') + p('b', '') + p('c', 'w:beforeAutospacing="0"'), both)).toEqual([[0, 14, 14]])
      expect(await gaps(p('a', 'w:afterAutospacing="off"') + p('b', 'w:beforeAutospacing="off"'), both)).toEqual([[0, 7]])
      expect(await gaps(p('a', OFF) + p('b', `w:before="600" ${OFF}`), both)).toEqual([[5, 30]])
      // (a space alone leaves it automatic: the two are inherited each by itself)
      expect(await gaps(p('a', '') + p('b', 'w:before="600"'), both)).toEqual([[0, 14]])
      expect(await gaps(p('a', OFF) + p('b', OFF), { ...both, settings: ADD })).toEqual([[5, 12]])
    })

    test('a page break inside a paragraph: no space above or below it', async () => {
      const cut = (...texts: string[]) => `<w:p><w:pPr>${space(24, 8)}</w:pPr>${texts.map((t) => `<w:r><w:t>${t}</w:t></w:r>`).join('<w:r><w:br w:type="page"/></w:r>')}</w:p>`
      for (const settings of ['', ADD]) {
        expect(await gaps(cut('a', 'b') + para('c', space(24)), { settings })).toEqual([[24], [0, settings ? 32 : 24]])
        expect(await gaps(para('x', space(0, 30)) + cut('a', 'b', 'c'), { settings })).toEqual([[0, settings ? 54 : 30], [0], [0]])
      }
      // (two paragraphs of one look are not one)
      expect(await gaps(para('a', space(24, 8)) + para('b', `<w:pageBreakBefore/>${space(24, 8)}`))).toEqual([[24], [16]])
    })

    test('in a table cell and in a header; an automatic space is left out at the top and the end of a cell', async () => {
      const cell = (inside: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${inside}</w:tc></w:tr></w:tbl>`
      expect(await gaps(cell(two) + para('c'))).toEqual([[10, 20, 0]])
      expect(await gaps(cell(two) + para('c'), { settings: ADD })).toEqual([[10, 35, 0]])
      expect(await gaps(cell(para('a', AUTO) + para('b', AUTO)) + para('c'))).toEqual([[0, 14, 0]])
      const [page] = await layout(para('body'), {
        files: { 'word/header1.xml': wordPart('hdr', two) },
        rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`,
        types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
        sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}`,
      })
      const [a, b] = lines(page)
      expect(((b.y - a.y) * 72) / 96 - 12).toBeCloseTo(20)
    })
  })
})

/** n paragraphs of one line each, "p1", "p2"… */
const many = (n: number, pPr = '') => Array.from({ length: n }, (_, i) => para(`p${i + 1}`, pPr)).join('')

/** a font of boxes, each one em wide, for exactly these characters */
const boxes = (chars: string) => buildFont({ advances: [1000, ...[...chars].map(() => 1000)], chars: [...chars].map((c, i) => [c.codePointAt(0)!, i + 1] as [number, number]) })

describe('decomposed text', () => {
  const run = (t: string, rPr = '') => `<w:p><w:r><w:rPr>${rPr}</w:rPr><w:t>${t}</w:t></w:r></w:p>`
  const set = async (body: string, fonts: FontBook) => {
    const { input } = await open(body)
    return texts((await docxPages(input, { fonts, part: async () => null }))[0].items)
  }

  test('its letters are the composed glyphs of the font, and the PDF\'s text is the text as written', async () => {
    const nfd = 'ệ ữ'.normalize('NFD')
    const [t] = await set(run(nfd), new FontBook([{ family: 'Test Em', src: boxes(' euệữ') }]))
    expect([t.text, t.glyphs, t.clusters]).toEqual([nfd, [4, 1, 5], [0, 3, 4]])
  })

  test('in small capitals a letter keeps its marks', async () => {
    const out = await set(run('é'.normalize('NFD'), '<w:smallCaps/>'), new FontBook([{ family: 'Test Em', src: boxes(' EÉ') }]))
    expect(out.map((t) => [t.text.normalize('NFC'), t.glyphs.length])).toEqual([['É', 1]])
  })

  test('with no font file, Helvetica\'s own accented letter, not a question mark', async () => {
    const [t] = await set(run('é'.normalize('NFD')), new FontBook([]))
    expect(t.glyphs).toEqual([0xe9])
  })
})

describe('list bullets', () => {
  /** Word's default bulleted list: Symbol, Courier New \"o\", two of Wingdings; and a bullet outside the basic plane */
  const LEVELS = [['Symbol', '\uF0B7'], ['Courier New', 'o'], ['Wingdings', '\uF0A7'], ['Wingdings', '\uF0D8'], ['Segoe UI Symbol', '\u{1F539}']]
  const parts: DocxParts = {
    files: {
      'word/numbering.xml': wordPart('numbering', `<w:abstractNum w:abstractNumId="0">${LEVELS.map(([font, t], i) => `<w:lvl w:ilvl="${i}"><w:numFmt w:val="bullet"/><w:lvlText w:val="${t}"/><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/></w:rPr></w:lvl>`).join('')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`),
    },
    rels: `<Relationship Id="rN" Type="${R}/numbering" Target="numbering.xml"/>`,
    types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
  }
  const list = LEVELS.map((_, i) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="${i}"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>`).join('')
  const markers = async (fonts: FontBook) => {
    const { input } = await open(list, parts)
    const pages = await docxPages(input, { fonts, part: async () => null })
    return texts(pages[0].items).filter((t) => !/^item|^\t/.test(t.text)).map((t) => [t.text.trim(), typeof t.font === 'string' ? 'built-in' : 'names' in t.font ? t.font.names.family : 'no file'])
  }
  const family = (name: string, chars: string) => ({ family: name, src: buildFont({ family: name, advances: [1000, ...[...chars].map(() => 1000)], chars: [...chars].map((c, i) => [c.codePointAt(0)!, i + 1] as [number, number]) }) })

  test('with no font that has them, bullets the built-in font has: never a question mark', async () => {
    // (the last is one character of two code units: one bullet, not two)
    expect(await markers(fonts())).toEqual([['•', 'built-in'], ['o', 'built-in'], ['•', 'built-in'], ['>', 'built-in'], ['•', 'built-in']])
  })

  test('the text\'s font serves them, and then any declared font', async () => {
    const body = family('Test Em', ' item•◦▪')
    expect(await markers(new FontBook([body, family('Other', '➢▪')]))).toEqual([['•', 'Test Em'], ['◦', 'Test Em'], ['▪', 'Test Em'], ['➢', 'Other'], ['•', 'built-in']])
  })

  test('a bullet no font has is looked for once, not again for every item of the list', async () => {
    const book = new FontBook(Array.from({ length: 30 }, (_, i) => family(`Family ${i}`, ' item')))
    let asked = 0
    const measure = book.measure.bind(book)
    book.measure = (spec) => {
      if (spec.text === '◦') asked++
      return measure(spec)
    }
    const item = '<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>'
    const { input } = await open(item.repeat(40), parts)
    await docxPages(input, { fonts: book, part: async () => null })
    // its own font, the text's fonts, each of the 30 families: once (it was all of that for each of the 40 items)
    expect(asked).toBeLessThan(40)
  })
})

describe('measuring', () => {
  test('a paragraph laid out again with other fonts is measured again', async () => {
    const { input } = await open(para('abc'))
    const wide = testFont({ family: 'Test Em', advance: 2000, space: 500 })
    const run = async (src: Uint8Array) => {
      const [page] = await docxPages(input, { fonts: new FontBook([{ family: 'Test Em', src }]), part: async () => null })
      return texts(page.items)[0].advances[0]
    }
    expect(await run(EM)).toBeCloseTo(16)
    expect(await run(wide)).toBeCloseTo(32)
  })

  test('crafted sizes are bounded: a span of a billion columns, character spacing past Word\'s', async () => {
    const big = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="1000000000"/></w:tcPr><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
    const wavy = '<w:p><w:r><w:rPr><w:u w:val="wave"/><w:spacing w:val="9000000"/></w:rPr><w:t>ab</w:t></w:r></w:p>'
    const [page] = await layout(big + wavy)
    expect(pageText(page)).toContain('x')
    const segs = page.items.filter((i) => i.t === 'path').reduce((a, i) => a + (i as Extract<DrawItem, { t: 'path' }>).d.length, 0)
    expect(segs).toBeLessThan(10_000)
  })
})

describe('pagination', () => {
  test('a letter page with 1 inch margins holds 54 lines of 16 px; the rest go on', async () => {
    const pages = await layout(many(60))
    expect(pages.length).toBe(2)
    expect(lines(pages[0]).length).toBe(54)
    expect(lines(pages[1])[0].text).toBe('p55')
    expect(lines(pages[1])[0].y).toBeCloseTo(96 + 16 * (800 / 1000))
    expect(pages[0].w).toBe(816)
    expect(pages[0].h).toBe(1056)
  })

  test('a paragraph is split between lines; widow / orphan control keeps two lines together', async () => {
    const three = para('a\nb\nc')
    // 52 lines, then three: two fit, but the last would be alone on the next page: the paragraph moves whole
    let pages = await layout(many(52) + three)
    expect(pageText(pages[1]).split('\n')).toEqual(['a', 'b', 'c'])
    // with the control off, two lines stay
    pages = await layout(many(52) + para('a\nb\nc', '<w:widowControl w:val="0"/>'))
    expect(pageText(pages[1]).split('\n')).toEqual(['c'])
    // four lines after 52: two and two
    pages = await layout(many(52) + para('a\nb\nc\nd'))
    expect(pageText(pages[1]).split('\n')).toEqual(['c', 'd'])
    // one line left on the page: the first would be alone, the paragraph moves
    pages = await layout(many(53) + para('a\nb\nc\nd'))
    expect(pageText(pages[1]).split('\n')).toEqual(['a', 'b', 'c', 'd'])
  })

  test('keep with next takes a heading to the next page with the paragraph after it; keep lines keeps one whole', async () => {
    let pages = await layout(many(53) + para('Heading', '<w:keepNext/>') + para('body'))
    expect(lines(pages[1])[0].text).toBe('Heading')
    pages = await layout(many(50) + para('a\nb\nc\nd\ne', '<w:keepLines/>'))
    expect(lines(pages[1])[0].text).toBe('a')
    // a chain longer than a page is cut as any other text
    pages = await layout(many(60, '<w:keepNext/>'))
    expect(lines(pages[0]).length).toBe(54)
  })

  test('page breaks: before a paragraph, and in the middle of one', async () => {
    const pages = await layout(para('one') + para('two', '<w:pageBreakBefore/>') + '<w:p><w:r><w:t>three</w:t><w:br w:type="page"/><w:t>four</w:t></w:r></w:p>')
    expect(pages.map(pageText)).toEqual(['one', 'twothree', 'four'].map((s) => s.replace('twothree', 'two\nthree')))
  })

  test('sections: a new page with its own size, a continuous one goes on on the page, an odd one skips a page', async () => {
    const body =
      para('first') +
      `<w:p><w:pPr><w:sectPr>${sect(12240, 15840)}</w:sectPr></w:pPr></w:p>` +
      para('landscape') +
      `<w:p><w:pPr><w:sectPr>${sect(15840, 12240)}</w:sectPr></w:pPr></w:p>` +
      para('same page')
    const pages = await layout(body, { sectPr: `<w:type w:val="continuous"/>${sect(15840, 12240)}` })
    expect(pages.length).toBe(2)
    expect(pages[1].w).toBe(1056)
    expect(pageText(pages[1])).toContain('same page')
    const odd = await layout(para('a') + `<w:p><w:pPr><w:sectPr>${sect()}</w:sectPr></w:pPr></w:p>` + para('b'), { sectPr: `<w:type w:val="oddPage"/>${sect()}` })
    expect(odd.length).toBe(3)
    expect(pageText(odd[2])).toBe('b')
  })

  test('a continuous section under a full page starts on the next page', async () => {
    const body = many(54) + `<w:p><w:pPr><w:sectPr>${sect()}</w:sectPr></w:pPr></w:p>` + para('next', '<w:spacing w:before="2000"/>')
    const pages = await layout(body, { sectPr: `<w:type w:val="continuous"/>${sect()}` })
    for (const p of pages) for (const t of texts(p.items)) expect(t.y).toBeLessThanOrEqual(1056)
    expect(pageText(pages[pages.length - 1])).toContain('next')
  })

  test('text columns: filled one after the other', async () => {
    const pages = await layout(many(60), { sectPr: sect(12240, 15840, 1440, '<w:cols w:num="2" w:space="720"/>') })
    expect(pages.length).toBe(1)
    const right = texts(pages[0].items).find((t) => t.text === 'p55')!
    const first = texts(pages[0].items).find((t) => t.text === 'p1')!
    // the second column from 96 + (624 - 48) / 2 + 48, at the top
    expect(right.x).toBeCloseTo(96 + 288 + 48)
    expect(right.y).toBeCloseTo(first.y)
  })
})

describe('gutter and facing pages (#752)', () => {
  /** left and right margin 1 in, gutter 1000 twips (50 pt), as in the issue; `mar` overrides */
  const setup = (mar: Record<string, number | string> = {}, more = '') => {
    const m = { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 720, footer: 720, gutter: 1000, ...mar }
    return `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar ${Object.entries(m).map(([k, v]) => `w:${k}="${v}"`).join(' ')}/>${more}`
  }
  const three = para('one') + para('two', '<w:pageBreakBefore/>') + para('three', '<w:pageBreakBefore/>')
  /** where the text of each page starts, pt */
  const starts = (pages: Page[]) => pages.map((p) => +(lines(p)[0].x * 0.75).toFixed(1))
  const at = async (parts: DocxParts, body = three) => starts(await layout(body, parts))

  test('the gutter is part of the left margin of every page, the right one with rtlGutter', async () => {
    expect(await at({ sectPr: setup() })).toEqual([122, 122, 122])
    expect(await at({ sectPr: setup({}, '<w:rtlGutter/>') })).toEqual([72, 72, 72])
    const wide = async (sectPr: string) => lines((await layout(para('a '.repeat(100)), { sectPr }))[0])[0].end * 0.75
    expect(await wide(setup())).toBeGreaterThan(540 - 18)
    expect(await wide(setup({}, '<w:rtlGutter/>'))).toBeLessThanOrEqual(490 + 6)
  })

  test('mirrored margins: left and right are exchanged on even pages, the gutter stays inside', async () => {
    const mirror = { settings: '<w:mirrorMargins/>' }
    expect(await at({ ...mirror, sectPr: setup({ right: 720 }) })).toEqual([122, 36, 122])
    expect(await at({ ...mirror, sectPr: setup({ right: 720, gutter: 0 }) })).toEqual([72, 36, 72])
    expect(await at({ ...mirror, sectPr: setup({ right: 720 }, '<w:rtlGutter/>') })).toEqual([72, 86, 72])
    // (even is the page's number, not its place)
    expect(await at({ ...mirror, sectPr: setup({ right: 720 }, '<w:pgNumType w:start="2"/>') })).toEqual([36, 122, 36])
    expect(await at({ settings: '<w:mirrorMargins w:val="0"/>', sectPr: setup({ right: 720 }) })).toEqual([122, 122, 122])
  })

  test('a gutter at the top is part of the top margin; facing pages have it between them', async () => {
    const top = async (settings: string) => {
      const [p] = await layout(three, { settings, sectPr: setup() })
      const [plain] = await layout(three, { sectPr: setup({ gutter: 0 }) })
      return [+(lines(p)[0].x * 0.75).toFixed(1), +((lines(p)[0].y - lines(plain)[0].y) * 0.75).toFixed(1)]
    }
    expect(await top('<w:gutterAtTop/>')).toEqual([72, 50])
    expect(await top('<w:mirrorMargins/><w:gutterAtTop/>')).toEqual([122, 0])
  })

  test('footer, text columns, a continuous section and one with a gutter of its own', async () => {
    const pages = await layout(three, { ...withFooter('<w:r><w:t>foot</w:t></w:r>'), settings: '<w:mirrorMargins/>', sectPr: `<w:footerReference w:type="default" r:id="rF1"/>${setup({ right: 720, gutter: 1000 }, '<w:cols w:num="2" w:space="720"/>')}` })
    expect(footers(pages)).toEqual(['foot', 'foot', 'foot'])
    expect(starts(pages)).toEqual([122, 36, 122])
    expect(pages.map((p) => +(lines(p).pop()!.x * 0.75).toFixed(1))).toEqual([122, 36, 122])
    const cont = para('one', `<w:sectPr>${setup()}</w:sectPr>`) + para('two')
    const [p] = await layout(cont, { sectPr: `<w:type w:val="continuous"/>${setup({ gutter: 0 })}` })
    expect(lines(p).map((l) => +(l.x * 0.75).toFixed(1))).toEqual([122, 72])
    const next = para('one', `<w:sectPr>${setup({ gutter: 200 })}</w:sectPr>`) + para('two')
    expect(await at({ sectPr: setup() }, next)).toEqual([82, 122])
  })

  test('a header keeps the gutter and the side its page began with when a continuous section starts on it', async () => {
    const refs = '<w:headerReference w:type="default" r:id="rH1"/>'
    const parts: DocxParts = {
      files: { 'word/header1.xml': HDR('header', para('HEAD')) },
      rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`,
      settings: '<w:mirrorMargins/>',
      sectPr: `<w:type w:val="continuous"/>${setup({ left: 2880, right: 720, gutter: 0 })}`,
    }
    const pages = await layout(para('one') + para('two', `<w:pageBreakBefore/><w:sectPr>${refs}${setup({ right: 720 })}</w:sectPr>`) + para('three') + para('four', '<w:pageBreakBefore/>'), parts)
    const at = (p: Page, text: string) => Math.round(texts(p.items).find((x) => x.text === text)!.x * 0.75)
    // page 2 is an even one: its outside margin (36 pt) is on the left; page 3 has the second section's inside one
    expect(pages.map((p) => at(p, 'HEAD'))).toEqual([122, 36, 144])
    expect([at(pages[0], 'one'), at(pages[1], 'two'), at(pages[1], 'three'), at(pages[2], 'four')]).toEqual([122, 36, 36, 144])
  })

  test('damaged gutters: none, or as wide as leaves room for text', async () => {
    for (const g of ['-1000', 'x', '', 'Infinity']) expect([g, await at({ sectPr: setup({ gutter: g }) })]).toEqual([g, [72, 72, 72]])
    // (an inch is left)
    expect(await at({ sectPr: setup({ gutter: 99999 }) }, para('a'))).toEqual([612 - 72 - 72])
    expect(await at({ sectPr: setup({ gutter: 9000, left: 6000, right: 6000 }) }, para('a'))).toEqual([300])
  })
})

describe('column breaks, and columns of different widths (#323)', () => {
  const COL = '<w:r><w:br w:type="column"/></w:r>'
  const r = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
  const two = sect(12240, 15840, 1440, '<w:cols w:num="2" w:space="720"/>')
  const own = (more = '', cols = [[2880, 720], [5760, 0]]) => sect(12240, 15840, 1440, `<w:cols w:num="${cols.length}" w:equalWidth="0"${more}>${cols.map(([w, s]) => `<w:col w:w="${w}" w:space="${s}"/>`).join('')}</w:cols>`)
  /** each page's lines: "x,line on the page:text" */
  const at = (pages: Page[]) => pages.map((p) => texts(p.items).map((t) => `${Math.round(t.x)},${Math.round(t.y)}:${t.text}`))
  const seps = (p: Page) => p.items.flatMap((i) => (i.t === 'path' && i.d.length === 2 && i.d[0].k === 'M' && i.d[1].k === 'L' && i.d[0].x === i.d[1].x ? [[Math.round(i.d[0].x), Math.round(i.d[0].y), Math.round(i.d[1].y)]] : []))

  test('what follows a column break starts the next column, or the next page behind the last one', async () => {
    const [top] = at(await layout(para('one'), { sectPr: two }))[0]
    const y = top.slice(top.indexOf(','), top.indexOf(':'))
    // in a paragraph: it goes on without a first line and without the space above it
    expect(at(await layout(`<w:p><w:pPr><w:spacing w:before="400"/><w:ind w:firstLine="720"/></w:pPr>${r('one')}${COL}${r('two')}${COL}${r('three')}</w:p>`, { sectPr: two })).map((p) => p.slice(-1)[0])).toEqual([`432${y}:two`, `96${y}:three`])
    // before its text, behind it, and alone in a paragraph: the paragraph mark behind it takes no line
    for (const body of [para('one') + `<w:p>${COL}${r('two')}</w:p>`, `<w:p>${r('one')}${COL}</w:p>${para('two')}`, para('one') + `<w:p>${COL}</w:p>${para('two')}`]) expect(at(await layout(body, { sectPr: two }))[0]).toEqual([`96${y}:one`, `432${y}:two`])
    // one column: the next page
    expect(at(await layout(`<w:p>${r('one')}${COL}${r('two')}</w:p>`))).toEqual([[`96${y}:one`], [`96${y}:two`]])
    // a break in a table's cell stays a line's
    const cell = texts((await layout(table([['a']]).replace('</w:p>', `${COL}${r('c')}</w:p>`), { sectPr: two }))[0].items)
    expect(cell.map((t) => t.text)).toEqual(['a', 'c'])
    expect(cell[0].x).toBe(cell[1].x)
  })

  test('columns with a column break in them are not balanced', async () => {
    const body = many(6) + `<w:p>${COL}${r('second')}</w:p><w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${two}</w:sectPr></w:pPr></w:p>` + para('after')
    const got = at(await layout(body, { sectPr: `<w:type w:val="continuous"/>${sect()}` }))[0]
    expect(got.filter((t) => t.startsWith('96,'))).toHaveLength(7)
    expect(got.filter((t) => t.startsWith('432,'))).toHaveLength(1)
  })

  test('columns of different widths: each text in its own, a paragraph cut between two broken again', async () => {
    const pages = await layout(`<w:p>${r('one')}${COL}${r('two')}</w:p>`, { sectPr: own() })
    expect(at(pages)[0].map((t) => t.split(',')[0])).toEqual(['96', '336'])
    // a letter is a fixed part of its size: a line of the second column holds twice as many
    const long = await layout(`<w:p>${r('ab '.repeat(3000))}</w:p>`, { sectPr: own() })
    const ends = (x: number) => Math.max(...texts(long[0].items).filter((t) => Math.round(t.x) >= x && t.x < x + 240).map((t) => t.x + t.advances.reduce((a, b) => a + b, 0)))
    expect(ends(96)).toBeLessThanOrEqual(96 + 192 + 8)
    expect(ends(336)).toBeGreaterThan(336 + 300)
    expect(ends(336)).toBeLessThanOrEqual(336 + 384 + 8)
    expect(long.flatMap((p) => texts(p.items)).map((t) => t.text).join('').replace(/\s/g, '')).toBe('ab'.repeat(3000))
    // (and back in the narrow one on the next page)
    expect(texts(long[1].items).filter((t) => t.x < 330).every((t) => t.x + t.advances.reduce((a, b) => a + b, 0) <= 296)).toBe(true)
  })

  test('the line between columns, as far as the text reaches; damaged widths are equal columns', async () => {
    const body = `<w:p>${r('one')}${COL}${r('two')}</w:p>` + many(4)
    const [line, ...more] = seps((await layout(body, { sectPr: own(' w:sep="1"') }))[0])
    expect(more).toEqual([])
    expect(line[0]).toBe(312)
    expect(line[1]).toBe(96)
    const last = Math.max(...texts((await layout(body, { sectPr: own() }))[0].items).map((t) => t.y))
    expect(line[2]).toBeGreaterThan(last)
    expect(line[2]).toBeLessThan(last + 12)
    expect(seps((await layout(body, { sectPr: own() }))[0])).toEqual([])
    // (nothing in the second column: no line)
    expect(seps((await layout(para('one'), { sectPr: own(' w:sep="1"') }))[0])).toEqual([])
    for (const cols of [[[0, 720], [5760, 0]], [[-1, 720], [NaN, 0]]]) expect(at(await layout(`<w:p>${r('one')}${COL}${r('two')}</w:p>`, { sectPr: own('', cols) }))[0].map((t) => t.split(',')[0])).toEqual(['96', '432'])
  })
})

describe('tab stops past the end of the line (#768)', () => {
  const stops = (...t: [string, number][]) => `<w:tabs>${t.map(([a, pos]) => `<w:tab w:val="${a}" w:pos="${pos * 20}"/>`).join('')}</w:tabs>`
  const tabbed = (pPr: string, ...parts: string[]) => `<w:p><w:pPr>${pPr}</w:pPr><w:r>${parts.map((t, i) => `${i ? '<w:tab/>' : ''}<w:t xml:space="preserve">${t}</w:t>`).join('')}</w:r></w:p>`
  /** the lines of the page: their text, and where the last piece of it ends (pt from the text margin) */
  const ends = async (body: string, parts: DocxParts = {}) => lines((await layout(body, parts))[0]).map((l) => [l.text, Math.round((l.end - 96) * 0.75)])
  const right = (pos: number) => stops(['right', pos])
  const indR = (pt: number) => `<w:ind w:right="${pt * 20}"/>`

  test('the text at a right stop past the right indent, or in the margin, stays on its line and ends there', async () => {
    const line = (pos: number, pt = 0) => tabbed(right(pos) + indR(pt), 'Chapter 1', '15')
    expect(await ends(line(468) + line(468, 36) + line(470) + line(500))).toEqual([['Chapter 115', 468], ['Chapter 115', 468], ['Chapter 115', 470], ['Chapter 115', 500]])
    // with a space in it, and in runs
    expect(await ends(tabbed(right(468) + indR(36), 'Chapter', 'page 15'))).toEqual([['Chapterpage 15', 468]])
    // a title longer than a line still ends at the indent: only its last line has the number
    const long = await ends(tabbed(right(468) + indR(60), 'aaaaaaaaa '.repeat(6).trim(), '15'))
    expect(long.length).toBe(2)
    expect(long[0][1]).toBeLessThanOrEqual(408)
    expect(long[1]).toEqual(['aaaaaaaaa aaaaaaaaa aaaaaaaaa15', 468])
  })

  test('a tab after such text that has no room ends the line: the text at the stop stays, what follows starts the next line', async () => {
    expect(await ends(tabbed(stops(['center', 490], ['right', 500]) + indR(36), 'a', 'b', 'c'))).toEqual([['ab', 496], ['c', 12]])
    expect(await ends(tabbed(right(468) + indR(36), 'a', 'bb', 'c'))).toEqual([['abb', 468], ['c', 12]])
  })

  test('a line full to its end, with a space before the tab: the tab on the next line goes to its stop, as without such text', async () => {
    const full = 'b'.repeat(39) + ' '
    expect(await ends(tabbed(right(468), full, '15'))).toEqual([[full, 474], ['15', 468]])
    expect(await ends(tabbed(stops(['left', 72]), full, '15'))).toEqual([[full, 474], ['15', 96]])
    expect(await ends(tabbed('', full, '15'))).toEqual([[full, 474], ['15', 60]])
  })

  test('a tab that has no room begins the next line, and the text before it stays whole (#1619)', async () => {
    const header = stops(['center', 234], ['right', 468])
    const date = '31 December 2026'
    expect(await ends(tabbed(header, 'Annual report', 'Draft', date, ''))).toEqual([[`Annual reportDraft${date}`, 468]])
    // what is behind the tab stands at the first stop of that line
    expect(await ends(tabbed(header, 'Annual report', 'Draft', date, 'ab'))).toEqual([[`Annual reportDraft${date}`, 468], ['ab', 246]])
    expect(await ends(tabbed(stops(['center', 234], ['center', 390]) + indR(10), 'a', 'b', date.slice(0, 11), 'c'))).toEqual([['ab31 December', 453], ['c', 240]])
    // in text with the stops every half inch, and with an indent (the line ends 10 pt before a stop)
    const words = 'aaaaaaaaa '.repeat(3) + 'bbbbbbb'
    const ind = (more = '') => `<w:ind w:right="200" ${more}/>`
    expect(await ends(tabbed(ind(), words + 'bb', 'c'))).toEqual([[words + 'bb', 450], ['c', 48]])
    expect(await ends(tabbed(ind('w:left="240"'), words + 'b', 'c'))).toEqual([[words + 'b', 450], ['c', 48]])
    expect(await ends(tabbed(ind('w:left="720" w:hanging="720"'), words + 'bb', 'c'))).toEqual([[words + 'bb', 450], ['c', 84]])
    // two tabs: both on the next line
    expect(await ends(tabbed(ind(), words + 'bb', '', 'c'))).toEqual([[words + 'bb', 450], ['c', 84]])
    // no room there either: the tab ends the line
    expect(await ends(tabbed(stops(['left', 500]), words, 'c'))).toEqual([[words, 426], ['c', 12]])
    // a stop at the end of the line has room
    expect(await ends(tabbed('', words + 'bbb', 'c'))).toEqual([[words + 'bbb', 462], ['c', 12]])
  })

  test('centre and decimal stops, and several stops after another', async () => {
    expect(await ends(tabbed(stops(['center', 440]) + indR(36), 'a', 'wxyz'))).toEqual([['awxyz', 464]])
    expect(await ends(tabbed(stops(['decimal', 432]) + indR(36), 'a', '1.25'))).toEqual([['a1.25', 468]])
    expect(await ends(tabbed(stops(['right', 440], ['right', 490]) + indR(36), 'a', '1', '2'))).toEqual([['a12', 490]])
  })

  test('as before: no room at the stop, a stop off the page, in a cell or beside a text column', async () => {
    // (the title reaches so far that the number has no room before the stop: it goes to the next line)
    expect((await ends(tabbed(right(440) + indR(36), 'a'.repeat(35), '12345'))).length).toBe(2)
    expect((await ends(tabbed(right(600), 'a', '15'))).length).toBe(2)
    expect((await ends(table([['x']], { widths: [4000] }).replace(para('x'), tabbed(right(230), 'a', '15')))).length).toBe(2)
    const cols = { sectPr: sect(12240, 15840, 1440, '<w:cols w:num="2" w:space="720"/>') }
    expect((await ends(tabbed(right(230), 'a', '15'), cols)).length).toBe(2)
    // past the indent of the cell or column only: on the line
    expect((await ends(tabbed(right(200) + indR(36), 'a', '15'), cols))).toEqual([['a15', 200]])
    // a left stop past the end: its text goes to the next line
    expect((await ends(tabbed(stops(['left', 460]) + indR(36), 'a', '15'))).length).toBe(2)
  })

  test('in a header, with the margin of its page', async () => {
    const header = `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${tabbed(right(500), 'left', '7')}</w:hdr>`
    const parts: DocxParts = { files: { 'word/header1.xml': header }, rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`, sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}` }
    expect((await ends(para('body'), parts))[0]).toEqual(['left7', 500])
  })
})

describe('a right tab stop past the right margin, in a document of Word 2013 and later (#1618)', () => {
  const mode = (n: number): DocxParts => ({ settings: `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${n}"/></w:compat>` })
  const right = (...pos: number[]) => `<w:tabs>${pos.map((p) => `<w:tab w:val="right" w:pos="${p * 20}"/>`).join('')}</w:tabs>`
  const tabbed = (pPr: string, ...parts: string[]) => `<w:p><w:pPr>${pPr}</w:pPr><w:r>${parts.map((t, i) => `${i ? '<w:tab/>' : ''}<w:t xml:space="preserve">${t}</w:t>`).join('')}</w:r></w:p>`
  const indR = (pt: number) => `<w:ind w:right="${pt * 20}"/>`
  const ends = async (body: string, parts: DocxParts = mode(15)) => lines((await layout(body, parts))[0]).map((l) => [l.text, Math.round((l.end - 96) * 0.75)])
  const long = (n: number) => 'a'.repeat(n)

  test('its text ends at the margin, also where the stop is off the page', async () => {
    expect(await ends(tabbed(right(500), 'Chapter 1', '15') + tabbed(right(600), 'Chapter 1', '15') + tabbed(right(468), 'Chapter 1', '15'))).toEqual(Array(3).fill(['Chapter 115', 468]))
    // the older modes, and a file that says none: where the stop is
    expect(await ends(tabbed(right(500), 'Chapter 1', '15'), mode(14))).toEqual([['Chapter 115', 500]])
    expect(await ends(tabbed(right(500), 'Chapter 1', '15'), {})).toEqual([['Chapter 115', 500]])
  })

  test('text too long for its room: the words that fit end at the margin, the others are on the next line', async () => {
    // (the space the line ends with stands past the margin)
    expect(await ends(tabbed(right(600), long(33), '31 December 2026'))).toEqual([[`${long(33)}31 `, 474], ['December 2026', 150]])
    expect(await ends(tabbed(right(500), long(33), '31 December 2026'))).toEqual([[`${long(33)}31 `, 474], ['December 2026', 150]])
    // no word fits
    expect(await ends(tabbed(right(500), long(36), '12345 x'))).toEqual([[long(36), 432], ['12345 x', 78]])
  })

  test('another tab after it, and two such stops: one stop, at the margin', async () => {
    expect(await ends(tabbed(right(500), 'a', 'b', 'c'))).toEqual([['ab', 468], ['c', 468]])
    expect(await ends(tabbed(right(480, 500), 'a', 'b', 'c'))).toEqual([['ab', 468], ['c', 468]])
  })

  test('past the indent but not the margin: where it is; an indent below zero is the margin of its lines', async () => {
    expect(await ends(tabbed(right(468) + indR(36), 'a', '15') + tabbed(right(450) + indR(36), 'a', '15') + tabbed(right(500) + indR(36), 'a', '15'))).toEqual([['a15', 468], ['a15', 450], ['a15', 468]])
    expect(await ends(tabbed(right(500) + indR(-48), 'a', '15') + tabbed(right(600) + indR(-48), 'a', '15'))).toEqual([['a15', 500], ['a15', 516]])
  })

  test('in a cell, a text column and a header', async () => {
    expect(await ends(table([['x']], { widths: [4000] }).replace(para('x'), tabbed(right(230), 'a', '15')))).toEqual([['a15', expect.any(Number)]])
    expect(await ends(tabbed(right(230), 'a', '15'), { ...mode(15), sectPr: sect(12240, 15840, 1440, '<w:cols w:num="2" w:space="720"/>') })).toEqual([['a15', 216]])
    const header = `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${tabbed(right(500), 'left', '7')}</w:hdr>`
    const parts: DocxParts = { ...mode(15), files: { 'word/header1.xml': header }, rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`, sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}` }
    expect((await ends(para('body'), parts))[0]).toEqual(['left7', 468])
  })

  test('the document says it of a file of Word 2013 and later, not of one converted from another format', async () => {
    const says = async (bytes: Uint8Array, name: string) => {
      let meta: { tabsEnd?: boolean } | undefined
      const engine = new Engine((event, data) => event === 'docx:meta' && (meta = data as never))
      await engine.open(bytes, { name })
      await engine.call('docx.start', [])
      return !!meta!.tabsEnd
    }
    const docx = async (parts: DocxParts) => new Uint8Array(await (await bareDocx(para('a'), parts)).arrayBuffer())
    expect(await says(await docx(mode(15)), 'a.docx')).toBe(true)
    expect(await says(await docx(mode(14)), 'a.docx')).toBe(false)
    expect(await says(await docx({}), 'a.docx')).toBe(false)
    for (const [text, name] of [['{\\rtf1\\ansi a\\par}', 'a.rtf'], ['# a', 'a.md'], ['<p>a</p>', 'a.html']]) expect(await says(new TextEncoder().encode(text), name)).toBe(false)
  })

  test('centre, decimal and left stops are as before', async () => {
    for (const a of ['center', 'decimal', 'left']) {
      const body = tabbed(right(480).replace('"right"', `"${a}"`), 'a', '15')
      expect(await ends(body)).toEqual(await ends(body, mode(14)))
    }
  })
})

describe('balanced columns', () => {
  test('columns that a continuous break ends are balanced; the next section starts below them', async () => {
    const body = many(10) + `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${sect(12240, 15840, 1440, '<w:cols w:num="2" w:space="720"/>')}</w:sectPr></w:pPr></w:p>` + para('after')
    const [page] = await layout(body, { sectPr: `<w:type w:val="continuous"/>${sect()}` })
    const t = (s: string) => texts(page.items).find((x) => x.text === s)!
    // ten lines and the empty paragraph holding the break: six in the first column, five in the second
    expect(t('p7').y).toBeCloseTo(t('p1').y)
    expect(t('p7').x).toBeCloseTo(96 + 288 + 48)
    expect(t('after').x).toBe(96)
    expect(t('after').y).toBeCloseTo(t('p6').y + 16)
  })

  /** a paragraph of `n` lines, "A1" to "An" */
  const lines = (name: string, n: number, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r>${Array.from({ length: n }, (_, i) => `${i ? '<w:br/>' : ''}<w:t>${name}${i + 1}</w:t>`).join('')}</w:r></w:p>`
  /** what each column holds, "A1-3 B1", of a section that ends with the empty paragraph of its continuous break */
  const columns = async (body: string, cols = 2) => {
    const pages = await layout(`${body}<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${sect(12240, 15840, 1440, `<w:cols w:num="${cols}" w:space="720"/>`)}</w:sectPr></w:pPr></w:p>` + para('after'), { sectPr: `<w:type w:val="continuous"/>${sect()}` })
    expect(pages.length).toBe(1)
    const all = texts(pages[0].items).filter((t) => t.text !== 'after')
    // (the text of a table cell stands a little to the right of its column's)
    const col = (x: number) => Math.floor((x - 95) / ((624 + 48) / cols))
    const xs = [...new Set(all.map((t) => col(t.x)))].sort((a, b) => a - b)
    const after = texts(pages[0].items).find((t) => t.text === 'after')!
    // (what follows starts below the longest column)
    for (const t of all) expect(t.y).toBeLessThan(after.y - 15)
    return xs.map((x) => {
      const out: string[] = []
      for (const t of all.filter((t) => col(t.x) === x).sort((a, b) => a.y - b.y)) {
        const [, name, n] = /^(\D+)(\d+)$/.exec(t.text)!
        const last = out[out.length - 1]
        if (last?.startsWith(name)) out[out.length - 1] = `${last.split('-')[0]}-${n}`
        else out.push(name + n)
      }
      return out.join(' ')
    })
  }

  test('no line of a paragraph stands alone in a balanced column (#862)', async () => {
    // a paragraph of three lines is not cut at all
    expect(await columns(lines('A', 3) + lines('B', 3) + lines('C', 3))).toEqual(['A1-3 B1-3', 'C1-3'])
    // neither its first line alone at the bottom, nor its last at the top
    expect(await columns(lines('A', 3) + lines('B', 4))).toEqual(['A1-3 B1-2', 'B3-4'])
    expect(await columns(lines('A', 1) + lines('B', 4) + lines('C', 1))).toEqual(['A1 B1-2', 'B3-4 C1'])
    expect(await columns(lines('A', 9), 3)).toEqual(['A1-4', 'A5-7', 'A8-9'])
    // without the rule every line goes where the columns are shortest
    const off = '<w:widowControl w:val="0"/>'
    expect(await columns(lines('A', 3) + lines('B', 3, off) + lines('C', 3))).toEqual(['A1-3 B1-2', 'B3 C1-3'])
  })

  test('a balanced column keeps lines together, and a heading with what comes after it (#862)', async () => {
    expect(await columns(lines('A', 2) + lines('B', 6, '<w:keepLines/>'))).toEqual(['A1-2', 'B1-6'])
    expect(await columns(lines('A', 3) + lines('H', 1, '<w:keepNext/>') + lines('B', 3))).toEqual(['A1-3', 'H1 B1-3'])
    expect(await columns(lines('A', 3) + lines('H', 1, '<w:keepNext/>') + table([['r1'], ['r2'], ['r3']]))).toEqual(['A1-3 H1 r1', 'r2-3'])
    expect(await columns(lines('A', 4) + lines('H', 1, '<w:keepNext/>') + table([['r1'], ['r2']]))).toEqual(['A1-4', 'H1 r1-2'])
    // (a page has room for 54 lines: what is longer than a column is cut, as between pages)
    expect(await columns(lines('A', 70, '<w:keepLines/>'))).toEqual(['A1-36', 'A37-70'])
    expect(await columns(Array.from({ length: 70 }, (_, i) => lines(`K${String.fromCharCode(65 + (i % 26))}`, 1, '<w:keepNext/>')).join('')).then((c) => c.length)).toBe(2)
  })
})

describe('tables', () => {
  test('cells are laid out in their columns, with their padding and borders', async () => {
    const [page] = await layout(table([['a', 'b'], ['c', 'd']], { widths: [2880, 2880] }))
    const b = texts(page.items).find((t) => t.text === 'b')!
    // the second column from 192 px, the cell's left padding 5.4 pt
    expect(b.x).toBeCloseTo(96 + 192 + 7.2)
    const strokes = page.items.filter((i) => i.t === 'path' && i.stroke)
    expect(strokes.length).toBeGreaterThanOrEqual(8)
  })

  test('a table whose grid holds placeholders is as wide as it says, in the text or in a cell (#317)', async () => {
    const cell = (text: string, w: number) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="pct"/></w:tcPr>${text}</w:tc>`
    const t = (a: string, b: string) => `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid><w:tr>${cell(a, 3750)}${cell(b, 1250)}</w:tr></w:tbl>`
    const page = (await layout(t(t(para('in'), para('out')) + para(''), para('last'))))[0]
    // the text is 624 px wide, a cell's margin 7.2 px: the table inside is as wide as the first cell less its margins
    const x = (s: string) => texts(page.items).find((c) => c.text === s)!.x
    expect(x('in')).toBeCloseTo(96 + 14.4, 1)
    expect(x('out')).toBeCloseTo(96 + 7.2 + (468 - 14.4) * 0.75 + 7.2, 1)
    expect(x('last')).toBeCloseTo(96 + 468 + 7.2, 1)
  })

  test('a table is split between rows, its header rows repeated on the next page', async () => {
    const rows = [['Head', 'H2'], ...Array.from({ length: 70 }, (_, i) => [`r${i + 1}`, 'x'])]
    const pages = await layout(table(rows, { header: 1 }))
    expect(pages.length).toBe(2)
    expect(pageText(pages[1]).startsWith('HeadH2')).toBe(true)
    // every row once
    const all = pages.flatMap((p) => texts(p.items).map((t) => t.text)).filter((t) => /^r\d+$/.test(t))
    expect(new Set(all).size).toBe(70)
    expect(all.length).toBe(70)
  })

  test('header rows are never left alone at the foot of a page: the table starts on the next page', async () => {
    const rows = [['H0'], ['H1'], ...Array.from({ length: 5 }, (_, i) => [`r${i}`])]
    // (a page holds 54 lines: after 52 or 53 only the first header row, or a part of it, is left; after 54 nothing)
    for (const before of [52, 53, 54]) {
      const pages = await layout(many(before) + table(rows, { header: 2 }))
      expect(pages.length).toBe(2)
      expect(pageText(pages[0])).not.toMatch(/H0|H1|r\d/)
      const cells = texts(pages[1].items).map((t) => t.text)
      expect(cells).toEqual(['H0', 'H1', 'r0', 'r1', 'r2', 'r3', 'r4'])
    }
  })

  test('header rows that fit but not the first body row after them: all go on the next page', async () => {
    const rows = [['H0'], ['H1'], ['a\nb\nc'], ['r1'], ['r2']]
    const pages = await layout(many(51) + table(rows, { header: 2, trPr: (r) => (r === 2 ? '<w:cantSplit/>' : '') }))
    expect(pageText(pages[0])).not.toMatch(/H0|H1|a/)
    expect(texts(pages[1].items).map((t) => t.text)).toEqual(['H0', 'H1', 'a', 'b', 'c', 'r1', 'r2'])
  })

  test('a table that splits after some body rows repeats its header rows on the next page', async () => {
    const rows = [['H0'], ['H1'], ...Array.from({ length: 5 }, (_, i) => [`r${i}`])]
    const pages = await layout(many(49) + table(rows, { header: 2 }))
    expect(pages.length).toBe(2)
    const cells = pages.map((p) => texts(p.items).map((t) => t.text).filter((t) => !/^p\d+$/.test(t)))
    expect(cells).toEqual([['H0', 'H1', 'r0', 'r1'], ['H0', 'H1', 'r2', 'r3', 'r4']])
  })

  test('w:tblHeader with a value that turns it off is no header row, and a table of header rows only is split like any other (#664)', async () => {
    const rows = Array.from({ length: 60 }, (_, i) => [`r${i}`])
    const all = rows.map(([t]) => t)
    const cells = (pages: Page[]) => pages.map((p) => texts(p.items).map((t) => t.text).filter((t) => t !== 'Intro'))
    for (const trPr of ['<w:tblHeader w:val="0"/>', '<w:tblHeader w:val="false"/>', '<w:tblHeader w:val="off"/>', '<w:tblHeader/>', '<w:tblHeader w:val="1"/>']) {
      const pages = cells(await layout(para('Intro') + table(rows, { trPr: () => trPr })))
      expect(pages).toEqual([all.slice(0, 50), all.slice(50)])
    }
    // the first row only: not shown again
    expect(cells(await layout(table(rows, { trPr: (r) => (r ? '' : '<w:tblHeader w:val="0"/>') })))[1][0]).toBe('r51')
    expect(cells(await layout(table(rows, { trPr: (r) => (r ? '<w:tblHeader w:val="0"/>' : '<w:tblHeader w:val="on"/>') })))[1].slice(0, 2)).toEqual(['r0', 'r51'])
  })

  test('header rows taller than the page: the table still ends, every row once', async () => {
    const tall = Array.from({ length: 60 }, (_, i) => `T${i}`).join('\n')
    const rows = [[tall], [tall], ['a'], ['b']]
    for (const before of [0, 30]) {
      const pages = await layout(many(before) + table(rows, { header: 2 }))
      expect(pages.length).toBeLessThan(10)
      const all = pages.flatMap((p) => texts(p.items).map((t) => t.text))
      expect(all.filter((t) => t === 'a').length).toBeGreaterThanOrEqual(1)
      expect(all.filter((t) => t === 'b').length).toBeGreaterThanOrEqual(1)
      // (each header line is drawn on its page; none is lost)
      for (const l of ['T0', 'T59']) expect(all.filter((t) => t === l).length).toBeGreaterThanOrEqual(2)
    }
  })

  test('a row taller than what is left of the page is cut between its lines (unless it may not be)', async () => {
    const tall = Array.from({ length: 30 }, (_, i) => `L${i + 1}`).join('\n')
    let pages = await layout(many(40) + table([[tall]]))
    expect(pages.length).toBe(2)
    expect(pageText(pages[0])).toContain('L1')
    expect(pageText(pages[1])).toContain('L30')
    // each line drawn on the page it shows on, once
    const drawn = pages.flatMap((p) => texts(p.items).map((t) => t.text)).filter((t) => /^L\d+$/.test(t))
    expect(drawn.length).toBe(30)
    pages = await layout(many(40) + table([[tall]], { trPr: () => '<w:cantSplit/>' }))
    expect(pageText(pages[0])).not.toContain('L1')
    expect(pageText(pages[1])).toContain('L1')
  })
})

const HDR = (kind: 'header' | 'footer', body: string) => wordPart(kind === 'header' ? 'hdr' : 'ftr', body)
const fld = (instr: string, cached = '1') => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${cached}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`

/** a document with a footer showing `footer` (paragraph content) */
function withFooter(footer: string, sectExtra = '', more: Partial<DocxParts> = {}): DocxParts {
  return {
    files: { 'word/footer1.xml': HDR('footer', `<w:p>${footer}</w:p>`), ...more.files },
    rels: `<Relationship Id="rF1" Type="${R}/footer" Target="footer1.xml"/>${more.rels ?? ''}`,
    sectPr: `<w:footerReference w:type="default" r:id="rF1"/>${sectExtra}${sect()}`,
    ...(more.types ? { types: more.types } : {}),
    ...(more.styles ? { styles: more.styles } : {}),
  }
}

/** the last line of each page (the footer) */
const footers = (pages: Page[]) => pages.map((p) => lines(p).pop()!.text)

describe('tables that do not fit', () => {
  test('a cell merged down the whole table is drawn once, and goes on empty on the next page', async () => {
    const rows = Array.from({ length: 70 }, (_, i) => `<w:tr><w:tc><w:tcPr><w:vMerge${i ? '' : ' w:val="restart"'}/></w:tcPr><w:p><w:r><w:t>${i ? '' : 'M'}</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>r${i}</w:t></w:r></w:p></w:tc></w:tr>`).join('')
    const tbl = `<w:tbl><w:tblPr><w:tblBorders><w:left w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`
    const pages = await layout(tbl)
    expect(pages.length).toBe(2)
    expect(pages.flatMap((p) => texts(p.items)).filter((t) => t.text === 'M').length).toBe(1)
    // its left border on both pages
    for (const p of pages) expect(p.items.some((i) => i.t === 'path' && i.stroke && i.d[0].k === 'M' && (i.d[0] as { x: number }).x === 96)).toBe(true)
  })

  test('a row that may not be split and is taller than a page, after repeated header rows: placed, the pages end', async () => {
    const tall = Array.from({ length: 80 }, (_, i) => `T${i}`).join('\n')
    const pages = await layout(table([['Head'], ['a'], [tall], ['after']], { header: 1, trPr: (r) => (r === 2 ? '<w:cantSplit/>' : '') }))
    expect(pages.length).toBeLessThan(5)
    expect(pages.some((p) => pageText(p).includes('after'))).toBe(true)
  })
})

/**
 * What a reader of the pages sees: each word of `expected` shown (not clipped away) exactly once, between the
 * page's margins, and no two on the same spot.
 */
function expectEachShown(pages: Page[], expected: string[], { top = 96, bottom = 1056 - 96 } = {}) {
  const seen = new Map<string, number>()
  pages.forEach((p, i) => {
    const spots = new Set<string>()
    const walk = (items: DrawItem[], clip: [number, number]) => {
      for (const it of items) {
        if (it.t === 'group') {
          const ys = it.clip?.flatMap((g) => (g.k === 'Z' ? [] : [g.y]))
          walk(it.items, ys ? [Math.max(clip[0], Math.min(...ys)), Math.min(clip[1], Math.max(...ys))] : clip)
        } else if (it.t === 'text' && it.y > clip[0] && it.y - it.size / 2 < clip[1]) {
          seen.set(it.text, (seen.get(it.text) ?? 0) + 1)
          expect([it.text, i, it.y > top && it.y <= bottom]).toEqual([it.text, i, true])
          const spot = `${Math.round(it.x)} ${Math.round(it.y)}`
          expect([it.text, i, spots.has(spot)]).toEqual([it.text, i, false])
          spots.add(spot)
        }
      }
    }
    walk(p.items, [-Infinity, Infinity])
  })
  expect(expected.filter((w) => seen.get(w) !== 1).map((w) => [w, seen.get(w) ?? 0])).toEqual([])
}

const names = (prefix: string, n: number) => Array.from({ length: n }, (_, i) => `${prefix}${i + 1}`)
const sized = (text: string, halfPoints = 24, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:rPr><w:sz w:val="${halfPoints}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`
const tc = (body: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${body || '<w:p/>'}</w:tc>`
const tr = (cells: string, trPr = '') => `<w:tr><w:trPr>${trPr}</w:trPr>${cells}</w:tr>`
const tbl = (rows: string, widths = [4000, 4000]) => `<w:tbl><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`
const restart = '<w:vMerge w:val="restart"/>'
const noteParts = (notes: string[]): DocxParts => ({
  files: { 'word/footnotes.xml': wordPart('footnotes', notes.map((body, i) => `<w:footnote w:id="${i + 1}">${body}</w:footnote>`).join('')) },
  rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>`,
})
const noteRef = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`
/** the words of a page, footnote numbers left out */
const words = (p: Page) => texts(p.items).map((t) => t.text).filter((t) => /^[A-Za-z]+\d*$/.test(t))

describe('what is higher than what is left of a page', () => {
  test('a cell merged over several rows goes on on the next page with the rows (#662)', async () => {
    const a = names('a', 20)
    const rows = names('row', 4).map((r, i) => tr(tc(i ? '' : a.map((t) => sized(t)).join(''), i ? '<w:vMerge/>' : restart) + tc(sized(r))))
    const before = names('p', 40)
    const pages = await layout(before.map((t) => para(t)).join('') + tbl(rows.join('')))
    expect(pages.length).toBe(2)
    expectEachShown(pages, [...before, ...a, ...names('row', 4)])
    expect(words(pages[1])).toContain('a20')
  })

  test('a merged cell cut between two of its rows, and one that ends above a row that moves on', async () => {
    const a = names('a', 30)
    const cant = '<w:cantSplit/>'
    const rows = [tr(tc(a.map((t) => sized(t)).join(''), restart) + tc(sized('r1')), cant), ...names('s', 3).map((r) => tr(tc('', '<w:vMerge/>') + tc(sized(r)), cant))]
    for (const n of [30, 45, 50, 53]) {
      const before = names('p', n)
      expectEachShown(await layout(before.map((t) => para(t)).join('') + tbl(rows.join(''))), [...before, ...a, 'r1', ...names('s', 3)])
    }
  })

  test('cells of different line heights are each cut at their own last line (#663)', async () => {
    const [a, b] = [names('a', 80), names('b', 80)]
    const space = '<w:spacing w:after="120"/>'
    const pages = await layout(tbl(tr(tc(a.map((t) => sized(t, 24, space)).join('')) + tc(b.map((t) => sized(t, 21, space)).join('')))))
    expectEachShown(pages, [...a, ...b])
    // both columns reach the foot of the first page
    const last = (re: RegExp) => Math.max(...texts(pages[0].items).filter((t) => re.test(t.text)).map((t) => t.y))
    expect(last(/^a/)).toBeGreaterThan(960 - 30)
    expect(last(/^b/)).toBeGreaterThan(960 - 30)
  })

  test('a table in a cell is cut inside its rows, at any depth (#663)', async () => {
    const a = names('a', 80)
    const inner = tbl(tr(tc(a.map((t) => sized(t)).join('')) + tc(sized('side'))) + tr(tc(sized('Total'))), [2000, 2000])
    for (const body of [tbl(tr(tc(inner + '<w:p/>') + tc(sized('out')))), tbl(tr(tc(tbl(tr(tc(inner + '<w:p/>')), [3000]) + '<w:p/>')))]) {
      const pages = await layout(body)
      expect(pages.length).toBe(2)
      expectEachShown(pages, [...a, 'side', 'Total'])
    }
  })

  test('a row that may not be split and is taller than a page starts a page and goes on (#672)', async () => {
    const point = names('Point', 60)
    const pages = await layout(many(5) + tbl(tr(tc(sized('h1'))) + tr(tc(sized('h2')) + tc(point.map((t) => sized(t)).join('')), '<w:cantSplit/>') + tr(tc(sized('next')))))
    expectEachShown(pages, [...names('p', 5), 'h1', 'h2', ...point, 'next'])
    expect(words(pages[0])).not.toContain('Point1')
    expect(words(pages[1])[1]).toBe('Point1')
  })

  test('a row of exact height shows what fits in it, clipped at its bottom (#778)', async () => {
    const inner = names('x', 6)
    const pages = await layout(tbl(tr(tc(sized('r1'))) + tr(tc(inner.map((t) => sized(t)).join('')), '<w:trHeight w:val="400" w:hRule="exact"/>') + tr(tc(sized('r3')))))
    const find = (items: DrawItem[], word: string): Extract<DrawItem, { t: 'group' }> | undefined => {
      for (const it of items) if (it.t === 'group' && texts(it.items).some((t) => t.text === word)) return it
      return undefined
    }
    const g = find(pages[0].items, 'x1')!
    const ys = g.clip!.flatMap((s) => (s.k === 'Z' ? [] : [s.y]))
    // 20 pt high, and the next row starts where it ends
    expect(Math.max(...ys) - Math.min(...ys)).toBeCloseTo((400 / 20) * (96 / 72), 1)
    expect(texts(pages[0].items).find((t) => t.text === 'r3')!.y).toBeGreaterThan(Math.max(...ys))
    // what starts below the row is not drawn at all
    expect(words(pages[0])).toEqual(['r1', 'x1', 'x2', 'r3'])
  })

  test('a footnote higher than the page starts under its line and goes on at the foot of the next (#670)', async () => {
    const note = names('n', 130)
    const body = `<w:p><w:r><w:t>Body</w:t></w:r>${noteRef(1)}</w:p>` + para('Second')
    const pages = await layout(body, noteParts([note.map((t) => sized(t)).join('')]))
    expect(pages.length).toBe(3)
    expectEachShown(pages, ['Body', 'Second', ...note])
    expect(words(pages[0]).slice(0, 2)).toEqual(['Body', 'n1'])
    expect(words(pages[2])[0]).toBe('Second')
    // a separator on each page that has a part of it
    expect(pages.map((p) => p.items.filter((i) => i.t === 'path' && i.stroke && i.d.length === 2).length)).toEqual([1, 1, 1])
  })

  test('a long footnote called low on a page, or after the last line: the rest has pages of its own', async () => {
    const note = names('n', 130)
    for (const n of [30, 52, 53]) {
      const before = names('p', n)
      const pages = await layout(before.map((t) => para(t)).join('') + `<w:p><w:r><w:t>Body</w:t></w:r>${noteRef(1)}</w:p>`, noteParts([note.map((t) => sized(t)).join('')]))
      expectEachShown(pages, [...before, 'Body', ...note])
    }
  })

  test('more notes under one line than a page holds: each shown once, those left over on the next pages (#670)', async () => {
    const notes = names('n', 20).map((n) => names(`${n}x`, 6))
    const body = `<w:p><w:r><w:t>Body</w:t></w:r>${notes.map((_, i) => noteRef(i + 1)).join('')}</w:p>` + para('Second')
    for (const inCell of [false, true]) {
      const pages = await layout(inCell ? tbl(tr(tc(body)), [8000]) : body, noteParts(notes.map((ls) => ls.map((t) => sized(t)).join(''))))
      expectEachShown(pages, ['Body', 'Second', ...notes.flat()])
    }
  })

  test('a header row with a cell merged past it: repeated, it shows no more than fits the header', async () => {
    const a = names('a', 90)
    const rows = tr(tc(a.map((t) => sized(t)).join(''), restart) + tc(sized('h')), '<w:tblHeader/>') + names('r', 80).map((r) => tr(tc('', '<w:vMerge/>') + tc(sized(r)))).join('')
    const pages = await layout(tbl(rows))
    for (const p of pages) for (const t of texts(p.items)) if (t.y > 960) expect(p.items.some((i) => i.t === 'group' && texts(i.items).includes(t))).toBe(true)
  })

  test('a row of exact height, higher than a page, with a table in it: every line once', async () => {
    const [a, b] = [names('a', 20), names('b', 60)]
    const inner = tbl(tr(tc(a.map((t) => sized(t)).join(''))) + tr(tc(b.map((t) => sized(t)).join(''))), [3000])
    const pages = await layout(tbl(tr(tc(inner + '<w:p/>'), '<w:trHeight w:val="28000" w:hRule="exact"/>')))
    expectEachShown(pages, [...a, ...b])
  })

  test('a long note called by the first line of a paragraph starts under it, on its page', async () => {
    const note = names('n', 80)
    const body = `<w:p><w:r><w:t>Body</w:t></w:r>${noteRef(1)}<w:r><w:br/><w:t>more</w:t></w:r></w:p>`
    const pages = await layout(body, noteParts([note.map((t) => sized(t)).join('')]))
    expect(words(pages[0]).slice(0, 2)).toEqual(['Body', 'n1'])
    expectEachShown(pages, ['Body', 'more', ...note])
  })

  test('a note that fits to the pixel stays on the page of its line; one half a pixel too high takes the line along', async () => {
    const parts = (height: number) => ({ ...noteParts([sized('note')]), sectPr: sect(12240, 960 + height, 480) })
    const line = (word: string, ref = '') => `<w:p><w:r><w:t>${word}</w:t></w:r>${ref}</w:p>`
    const on = (pages: Page[]) => pages.map((p) => words(p).join(' '))
    // a line of 16 px, one more with the raised mark, the separator's 18.4 and the note's 16: 996 twips; half a pixel is 8
    const below = line('a') + line('b', noteRef(1))
    const inCell = line('a') + tbl(tr(tc(line('b', noteRef(1))), '<w:cantSplit/>'))
    for (const body of [below, inCell]) {
      expect(on(await layout(body, parts(996)))).toEqual(['a b note'])
      expect(on(await layout(body, parts(988)))).toEqual(['a', 'b note'])
    }
    // at the top of a page there is nowhere to take the line: the note has the blank upper half of the separator's room
    for (const body of [line('b', noteRef(1)), tbl(tr(tc(line('b', noteRef(1)))))]) {
      for (const height of [756, 748, 620]) expect(on(await layout(body, parts(height)))).toEqual(['b note'])
      expect(on(await layout(body, parts(600)))).toEqual(['b', 'note'])
    }
    // the second line of a paragraph at the top of a page, whose note has no room: not put on the page without it
    const two = `<w:p><w:r><w:t>a</w:t></w:r><w:r><w:br/><w:t>b</w:t></w:r>${noteRef(1)}</w:p>`
    expect(on(await layout(two, parts(836)))).toEqual(['a', 'b note'])
  })

  test('random paragraphs on pages of every height, half a pixel apart: a short note is on the page of its line', async () => {
    let seed = 1
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let run = 0; run < 300; run++) {
      seed = run * 7919 + 1
      const calls: [string, string][] = []
      let id = 0
      let body = ''
      for (let i = rnd(8) + 2; i > 0; i--) {
        let runs = ''
        for (let k = 0, n = rnd(3) ? 1 : rnd(4) + 2; k < n; k++) {
          const word = `w${++id}`
          runs += `${k ? '<w:r><w:br/></w:r>' : ''}<w:r><w:t>${word}</w:t></w:r>`
          if (!rnd(4)) (calls.push([word, `n${calls.length + 1}`]), (runs += noteRef(calls.length)))
        }
        body += `<w:p>${runs}</w:p>`
      }
      // (a page holds at least a line and its note: 1076 twips; 8 twips are half a pixel)
      const height = 1076 + 8 * rnd(500)
      const pages = await layout(body, { ...noteParts(calls.map(([, n]) => sized(n))), sectPr: sect(12240, 960 + height, 480) })
      const pageOf = new Map<string, number>()
      pages.forEach((p, i) => words(p).forEach((w) => pageOf.set(w, i)))
      expect([run, height, calls.filter(([w, n]) => pageOf.get(w) !== pageOf.get(n))]).toEqual([run, height, []])
      for (const p of pages) {
        const ys = (re: RegExp) => texts(p.items).filter((t) => re.test(t.text)).map((t) => t.y)
        // (and no note is over the text)
        if (ys(/^n\d/).length) expect(Math.min(...ys(/^n\d/)) - Math.max(...ys(/^w/))).toBeGreaterThan(20)
      }
    }
  }, 60_000)

  test('a note mark broken over two lines, in a cell too narrow for it, prints its note once', async () => {
    const notes = Array.from({ length: 12 }, (_, i) => sized(`n${i + 1}`))
    const calls = notes.map((_, i) => noteRef(i + 1)).join('')
    const body = tbl(tr(tc(`<w:p><w:r><w:t>w</w:t></w:r>${calls}</w:p>`)), [700])
    const pages = await layout(body, noteParts(notes))
    expectEachShown(pages, names('n', 12))
  })

  test('a line higher than a page is drawn once and passed', async () => {
    const huge = '<w:p><w:pPr><w:spacing w:line="20000" w:lineRule="exact"/></w:pPr><w:r><w:t>Huge</w:t></w:r></w:p>'
    for (const body of [huge + para('z'), tbl(tr(tc(huge) + tc(sized('side'))) + tr(tc(sized('z')))), tbl(tr(tc(tbl(tr(tc(huge)), [3000]) + '<w:p/>')) + tr(tc(sized('z'))))]) {
      const pages = await layout(body)
      expect(pages.length).toBeLessThan(5)
      const all = pages.flatMap(words)
      expect(all.filter((w) => w === 'Huge').length).toBe(1)
      expect(all.filter((w) => w === 'z').length).toBe(1)
    }
  })

  test('a row said to be higher than many pages ends where its content and one page end', async () => {
    const pages = await layout(tbl(tr(tc(sized('a')), '<w:trHeight w:val="31680"/>') + tr(tc(sized('z')))))
    expect(pages.length).toBeLessThan(4)
    expectEachShown(pages, ['a', 'z'])
  })

  test('random tables: every line is shown once, within its page', async () => {
    let seed = 1
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let run = 0; run < 120; run++) {
      seed = run * 7919 + 1
      let id = 0
      const expected: string[] = []
      const notes: string[] = []
      /** each word that calls a note (not in a merged cell) and the note's first word */
      const calls: [string, string][] = []
      let merging = 0
      const word = (w = `w${++id}`) => (expected.push(w), w)
      const paragraphs = (depth: number): string => {
        let out = ''
        for (let i = rnd(rnd(6) ? 4 : 30) + 1; i > 0; i--) {
          const ref = !rnd(12) && notes.length < 40
          if (ref) notes.push(names(`n${notes.length}x`, rnd(8) || merging ? rnd(3) + 1 : 70).map((t) => sized(word(t))).join(''))
          const w = word()
          if (ref && !merging) calls.push([w, `n${notes.length - 1}x1`])
          out += `<w:p><w:pPr><w:spacing w:after="${rnd(3) * 60}"/></w:pPr><w:r><w:rPr><w:sz w:val="${depth > 1 ? 10 : 18 + rnd(5) * 3}"/></w:rPr><w:t>${w}</w:t></w:r>${ref ? noteRef(notes.length) : ''}</w:p>`
          if (depth < 2 && !rnd(14)) out += table(depth + 1, rnd(3) + 1) + '<w:p/>'
        }
        return out
      }
      const table = (depth: number, n: number): string => {
        // (each table inside its cell, and wide enough for a word and its note's number on one line)
        const cols = [[4600, 4600], [2200, 2200], [1000, 1000]][depth]
        const merged = cols.map(() => 0)
        let rows = ''
        for (let r = 0; r < n; r++) {
          let cells = ''
          for (let c = 0; c < cols.length; c++) {
            const vAlign = rnd(5) ? '' : `<w:vAlign w:val="${rnd(2) ? 'center' : 'bottom'}"/>`
            if (merged[c] > 0) (merged[c]--, (cells += tc('', '<w:vMerge/>')))
            else if (!rnd(6) && r + 1 < n) ((merged[c] = rnd(n - r - 1) + 1), merging++, (cells += tc(paragraphs(depth), restart + vAlign)), merging--)
            else cells += tc(rnd(8) ? paragraphs(depth) : '', vAlign)
          }
          rows += tr(cells, (rnd(5) ? '' : '<w:cantSplit/>') + (rnd(10) ? '' : `<w:trHeight w:val="${rnd(3000)}"/>`))
        }
        return tbl(rows, cols)
      }
      const before = rnd(55)
      let body = ''
      for (let i = 0; i < before; i++) body += para(word())
      body += table(0, rnd(7) + 1) + para(word())
      try {
        const pages = await layout(body, noteParts(notes))
        expectEachShown(pages, expected)
        const pageOf = new Map<string, number>()
        pages.forEach((p, i) => texts(p.items).forEach((t) => pageOf.set(t.text, i)))
        // (a short note starts on the page of the line that calls it; after a long one, others wait their turn)
        if (notes.every((n) => n.split('<w:p>').length < 10)) expect(calls.filter(([w, n]) => pageOf.get(w) !== pageOf.get(n))).toEqual([])
      } catch (e) {
        throw new Error(`run ${run}: ${(e as Error).message}`)
      }
    }
  }, 60_000)
})

describe('manual page breaks', () => {
  const br = '<w:r><w:br w:type="page"/></w:r>'

  test('a page break at the end of its paragraph leaves no empty line on the new page (#671)', async () => {
    const at = async (body: string, parts: DocxParts = {}) => (await layout(body, parts)).map((p) => lines(p).map((l) => [l.text, Math.round(l.y)]))
    const top = Math.round(lines((await layout(para('x')))[0])[0].y)
    for (const body of [para('one') + `<w:p>${br}</w:p>` + para('two'), `<w:p><w:r><w:t>one</w:t></w:r>${br}</w:p>` + para('two')]) {
      const pages = await at(body)
      expect(pages.map((p) => p.map((l) => l[0]))).toEqual([['one'], ['two']])
      expect(pages[1][0][1]).toBe(top)
    }
    // text after the break in its paragraph starts the page, two breaks leave a page empty
    expect((await at(`<w:p>${br}<w:r><w:t>two</w:t></w:r></w:p>`, {})).at(-1)![0]).toEqual(['two', top])
    expect((await at(para('one') + `<w:p>${br}${br}</w:p>` + para('two'))).map((p) => p.map((l) => l[0]))).toEqual([['one'], [], ['two']])
    // as the file asks (w:splitPgBreakAndParaMark), the mark has a line of its own
    const split = await at(para('one') + `<w:p>${br}</w:p>` + para('two'), { settings: '<w:compat><w:splitPgBreakAndParaMark/></w:compat>' })
    expect(split[1][0][1]).toBeGreaterThan(top + 10)
  })

  test('full pages with a break paragraph between them: no empty page', async () => {
    const block = names('l', 53).map((t) => para(t)).join('')
    expect((await layout([block, block, block].join(`<w:p>${br}</w:p>`))).length).toBe(3)
  })
})

describe('alignment tabs', () => {
  const ptab = (al: string, leader = 'none') => `<w:ptab w:relativeTo="margin" w:alignment="${al}" w:leader="${leader}"/>`
  const t = (s: string) => `<w:t xml:space="preserve">${s}</w:t>`

  test('text in the same run as an alignment tab is set where the tab says (#759)', async () => {
    const [page] = await layout(`<w:p><w:r>${t('No.')}${ptab('right')}${t('London')}</w:r></w:p>`)
    const [l] = lines(page)
    expect(texts(page.items).map((x) => x.text)).toEqual(['No.', 'London'])
    expect(Math.round(l.end)).toBe(720)
  })

  test('several tabs in one run: each does what it says (#759)', async () => {
    const [page] = await layout(`<w:p><w:r>${t('a')}<w:tab/>${t('b')}${ptab('center')}${t('mid')}${ptab('right', 'dot')}${t('end')}</w:r></w:p>`)
    const at = Object.fromEntries(texts(page.items).map((x) => [x.text, x.x]))
    expect([at.a, at.b]).toEqual([96, 96 + 48])
    expect(at.mid).toBeCloseTo((96 + 720) / 2 - 24, 1)
    expect(at.end).toBeCloseTo(720 - 48, 1)
    // the leader of the last one
    expect(texts(page.items).some((x) => /^\.+$/.test(x.text))).toBe(true)
  })

  test("the three columns of a header of Word stand at their places (#184)", async () => {
    const columns = `<w:p><w:r>${t('Left')}</w:r><w:r>${ptab('center')}</w:r><w:r>${t('mid')}</w:r><w:r>${ptab('right')}</w:r><w:r>${t('Page ')}</w:r>${fld('PAGE')}</w:p>`
    const [page] = await layout(para('body'), { files: { 'word/header1.xml': HDR('header', columns) }, rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`, sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}` })
    const at = Object.fromEntries(texts(page.items).map((x) => [x.text, x.x]))
    expect(at.Left).toBe(96)
    expect(at.mid).toBeCloseTo((96 + 720) / 2 - 24, 1)
    expect(at['Page ']).toBeCloseTo(720 - 16 - (4 * 16 + 8), 1)
    expect(Math.round(lines(page).find((l) => l.text.includes('mid'))!.end)).toBe(720)
  })
})

describe('lines under and through spaces', () => {
  test('underlined or struck spaces have their line when text follows them, not at the end of a line (#673)', async () => {
    const r = (t: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
    const blank = ' '.repeat(10)
    for (const [rPr, more] of [['<w:u w:val="single"/>', ''], ['<w:strike/>', ''], ['<w:u w:val="single"/>', '<w:r><w:tab/></w:r>']]) {
      const [page] = await layout(`<w:p>${r('a')}${r(blank, rPr)}${more || r('b')}${r(blank, rPr)}</w:p>`)
      const bars = page.items.slice(1).filter((i): i is Extract<DrawItem, { t: 'path' }> => i.t === 'path')
      expect(bars.length).toBe(1)
      const xs = bars[0].d.flatMap((g) => (g.k === 'Z' ? [] : [g.x]))
      // from the end of 'a', over the ten spaces
      expect([Math.min(...xs), Math.max(...xs)]).toEqual([96 + 16, 96 + 16 + 80])
    }
  })

  test('at the end of a line they have it where the document says so, as far as the line goes (#673)', async () => {
    const U = '<w:u w:val="single"/>'
    const r = (n: number, rPr: string, t = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t + ' '.repeat(n)}</w:t></w:r>`
    /** from where to where the lines under or through the text go */
    const bars = async (runs: string, pPr = '', settings = '<w:compat><w:ulTrailSpace/></w:compat>') => {
      const [page] = await layout(`<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`, { settings })
      return page.items.slice(1).flatMap((i) => {
        if (i.t !== 'path') return []
        const xs = i.d.flatMap((g) => (g.k === 'Z' ? [] : [g.x]))
        return [[Math.min(...xs), Math.max(...xs)]]
      })
    }
    const ab = r(0, '', 'ab')
    for (const rPr of [U, '<w:strike/>']) {
      expect(await bars(ab + r(10, rPr))).toEqual([[128, 208]])
      expect(await bars(r(10, rPr, 'ab'))).toEqual([[96, 208]])
      // the text's room ends at 720 px, whatever number of spaces hang past it
      expect(await bars(ab + r(100, rPr))).toEqual([[128, 720]])
      expect(await bars(ab + r(10, rPr), '<w:jc w:val="right"/>')).toEqual([])
      expect(await bars(ab + r(10, rPr), '', '')).toEqual([])
    }
    // (a line under words only has none there; in a right-to-left paragraph they end the line at its left)
    expect(await bars(ab + r(10, '<w:u w:val="words"/>'))).toEqual([])
    expect(await bars(ab + r(10, U), '<w:bidi/>')).toEqual([[720 - 32 - 80, 720 - 32]])
    expect(await bars(ab + r(100, U), '<w:bidi/>')).toEqual([[96, 720 - 32]])
  })
})

describe('headers, footers and fields', () => {
  test('PAGE and NUMPAGES in a footer: the page number and the page count', async () => {
    const pages = await layout(many(120), withFooter(`<w:r><w:t xml:space="preserve">Page </w:t></w:r>${fld('PAGE')}<w:r><w:t xml:space="preserve"> of </w:t></w:r>${fld('NUMPAGES')}`))
    expect(pages.length).toBe(3)
    expect(footers(pages)).toEqual(['Page 1 of 3', 'Page 2 of 3', 'Page 3 of 3'])
  })

  test('a page field in a text box of the footer shows each page\'s number', async () => {
    const box = `<w:r><w:pict><v:shape style="width:100pt;height:30pt"><v:textbox><w:txbxContent><w:p><w:r><w:t xml:space="preserve">No </w:t></w:r>${fld('PAGE')}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const pages = await layout(many(60), withFooter(box))
    expect(pages.map((p) => texts(p.items).filter((t) => /^No|^\d$/.test(t.text)).map((t) => t.text).join(''))).toEqual(['No 1', 'No 2'])
  })

  test('page numbers start again and take the section\'s format', async () => {
    const pages = await layout(many(60), withFooter(fld('PAGE'), '<w:pgNumType w:fmt="upperRoman" w:start="4"/>'))
    expect(footers(pages)).toEqual(['IV', 'V'])
    const sw = await layout(many(60), withFooter(fld('PAGE \\* alphabetic')))
    expect(footers(sw)).toEqual(['a', 'b'])
  })

  test('first page, even and odd headers', async () => {
    const parts: DocxParts = {
      files: {
        'word/header1.xml': HDR('header', para('ODD')),
        'word/header2.xml': HDR('header', para('EVEN')),
        'word/header3.xml': HDR('header', para('FIRST')),
        'word/settings.xml': wordPart('settings', '<w:evenAndOddHeaders/>'),
      },
      rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/><Relationship Id="rH2" Type="${R}/header" Target="header2.xml"/><Relationship Id="rH3" Type="${R}/header" Target="header3.xml"/><Relationship Id="rS" Type="${R}/settings" Target="settings.xml"/>`,
      sectPr: `<w:headerReference w:type="default" r:id="rH1"/><w:headerReference w:type="even" r:id="rH2"/><w:headerReference w:type="first" r:id="rH3"/><w:titlePg/>${sect()}`,
    }
    const pages = await layout(many(150), parts)
    expect(pages.map((p) => lines(p)[0].text)).toEqual(['FIRST', 'EVEN', 'ODD'])
  })

  test('a section on an odd page begins there: its first page header is on that page, and the page before is empty', async () => {
    const parts: DocxParts = {
      files: { 'word/header1.xml': HDR('header', para('HDR')), 'word/header3.xml': HDR('header', para('FIRST')) },
      rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/><Relationship Id="rH3" Type="${R}/header" Target="header3.xml"/>`,
      sectPr: `<w:headerReference w:type="first" r:id="rH3"/><w:type w:val="oddPage"/><w:titlePg/>${sect()}`,
    }
    const body = para('a') + `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rH1"/>${sect()}</w:sectPr></w:pPr></w:p>` + many(60)
    const pages = await layout(body, parts)
    expect(pages.map((p) => lines(p)[0]?.text ?? '')).toEqual(['HDR', '', 'FIRST', 'HDR'])
  })

  test('rows put in and deleted as tracked changes are tinted over the fill of their cells', async () => {
    const row = (t: string, pr = '') => `<w:tr>${pr}<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${t === 'b' ? '<w:shd w:val="clear" w:fill="FFFF00"/>' : ''}</w:tcPr>${para(t)}</w:tc></w:tr>`
    const change = (k: string, id: number) => `<w:trPr><w:${k} w:id="${id}" w:author="Ann"/></w:trPr>`
    const [page] = await layout(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${row('a')}${row('b', change('del', 1))}${row('c', change('ins', 2))}</w:tbl>${para('z')}`)
    const fills = page.items.flatMap((i) => (i.t === 'path' && i.fill?.t === 'color' ? [Object.values(i.fill.color).join()] : [])).slice(1)
    expect(fills).toEqual(['255,255,0,1', '217,48,37,0.13', '26,115,232,0.12'])
  })

  test('the empty page before a section on an odd page has no page border, even with borders on the first page only', async () => {
    const red = (side: string) => `<w:${side} w:val="single" w:sz="8" w:space="4" w:color="FF0000"/>`
    const borders = `<w:pgBorders w:display="firstPage">${red('top')}${red('left')}${red('bottom')}${red('right')}</w:pgBorders>`
    const parts: DocxParts = { sectPr: `<w:type w:val="oddPage"/>${sect()}${borders}` }
    const body = para('a') + `<w:p><w:pPr><w:sectPr>${sect()}</w:sectPr></w:pPr></w:p>` + many(60)
    const pages = await layout(body, parts)
    const drawn = pages.map((p) => p.items.filter((i) => i.t === 'path' && JSON.stringify(i).includes('"r":255,"g":0,"b":0')).length)
    expect(drawn).toEqual([0, 0, 4, 0])
  })

  test('a section without headers of its own shows those of the section before', async () => {
    const parts: DocxParts = {
      files: { 'word/header1.xml': HDR('header', para('HDR')) },
      rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`,
      sectPr: sect(),
    }
    const body = para('a') + `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rH1"/>${sect()}</w:sectPr></w:pPr></w:p>` + para('b')
    const pages = await layout(body, parts)
    expect(pages.map((p) => lines(p)[0].text)).toEqual(['HDR', 'HDR'])
  })

  test('a page\'s header, footer, borders and notes keep the margins they began with when a continuous section starts on it (#860)', async () => {
    // section 1 between 72 pt margins, section 2 from 144 pt to 216 pt before the right edge
    const other = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2000" w:right="4320" w:bottom="1440" w:left="2880" w:header="100" w:footer="100"/>'
    const hf = (text: string) => para('') + `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr><w:r><w:t>${text}</w:t></w:r><w:r><w:tab/><w:t>END</w:t></w:r></w:p>`
    const refs = '<w:headerReference w:type="default" r:id="rH1"/><w:footerReference w:type="default" r:id="rF1"/>'
    const line = (side: string) => `<w:${side} w:val="single" w:sz="8" w:space="0" w:color="FF0000"/>`
    const parts: DocxParts = {
      files: { 'word/header1.xml': HDR('header', hf('HEAD')), 'word/footer1.xml': HDR('footer', hf('FOOT')), 'word/footnotes.xml': wordPart('footnotes', [1, 2].map((n) => `<w:footnote w:id="${n}">${para(`N${n}`)}</w:footnote>`).join('')) },
      rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/><Relationship Id="rF1" Type="${R}/footer" Target="footer1.xml"/><Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>`,
      sectPr: `<w:type w:val="continuous"/>${other}`,
    }
    const first = `<w:p><w:pPr><w:sectPr>${refs}${sect()}<w:pgBorders w:offsetFrom="text">${line('left')}${line('right')}</w:pgBorders></w:sectPr></w:pPr><w:r><w:t>First</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`
    const pages = await layout(first + `<w:p><w:r><w:t>Second</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>` + many(60), parts)
    expect(pages.length).toBe(2)
    const at = (p: Page, text: string) => {
      const t = texts(p.items).find((x) => x.text === text)
      return t && Math.round(t.x)
    }
    // (the tab to the right margin ends there, the text on one line)
    expect(['HEAD', 'FOOT', 'First', 'N1'].map((t) => at(pages[0], t))).toEqual([96, 96, 96, 96])
    expect(texts(pages[0].items).filter((t) => t.text === 'END').map((t) => Math.round(t.x + 48))).toEqual([720, 720])
    expect(['Second', 'N2'].map((t) => at(pages[0], t))).toEqual([192, 192])
    // the page's borders are the first section's, at its margins
    const bars = pages[0].items.flatMap((i) => (i.t === 'path' && i.stroke && i.d[0].k === 'M' && i.d[1].k === 'L' && i.d[0].x === i.d[1].x ? [Math.round(i.d[0].x)] : []))
    expect(bars).toEqual([96, 720])
    // the next page begins in the second section: all of it has that one's
    expect(['HEAD', 'FOOT'].map((t) => at(pages[1], t))).toEqual([192, 192])
  })

  test('a header taller than the top margin pushes the text down', async () => {
    const parts: DocxParts = {
      files: { 'word/header1.xml': HDR('header', para('1\n2\n3\n4\n5')) },
      rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`,
      sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}`,
    }
    const [page] = await layout(para('body'), parts)
    const body = lines(page).find((l) => l.text === 'body')!
    // the header from 48 px, 5 lines: 128 px; the body's first baseline 12.8 px below
    expect(body.y).toBeCloseTo(48 + 80 + 12.8)
  })

  test('a header is laid out once for all the pages that show the same values, and once for a page that shows its own', async () => {
    // (counted by how often the first paragraph of the header is laid out (`paraBox` reads its properties, outside measuring it): once each time the header is)
    const header = (last: string) => ({
      files: { 'word/header1.xml': HDR('header', para('h0') + Array.from({ length: 19 }, (_, i) => para(`h${i + 1}`)).join('') + `<w:p>${last}</w:p>`) },
      rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`,
      sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}`,
    })
    const laid = async (last: string, paragraphs: number) => {
      const { pkg, input } = await open(many(paragraphs), header(last))
      let reads = 0
      const hf = input.hf
      input.hf = async (id) => {
        const blocks = await hf(id)
        const first = blocks?.[0]
        if (first?.t === 'p') {
          const ps = first.ps
          Object.defineProperty(first, 'ps', { get: () => (/paraBox/.test(new Error().stack ?? '') && !/measurePara/.test(new Error().stack ?? '') && reads++, ps) })
        }
        return blocks
      }
      const pages = await docxPages(input, { fonts: fonts(), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
      return { reads, pages }
    }
    const one = await laid('<w:r><w:t>x</w:t></w:r>', 3)
    const plain = await laid('<w:r><w:t>x</w:t></w:r>', 150)
    expect(one.pages.length).toBe(1)
    expect(plain.pages.length).toBeGreaterThan(3)
    // (a header of no fields is the same on every page: laid out once, as for a document of one page; it was twice for each page)
    expect(plain.reads).toBe(one.reads)
    expect(one.reads).toBeGreaterThan(0)
    // a page number: laid out for each page, once
    const paged = await laid(fld('PAGE'), 150)
    expect(paged.pages.length).toBe(plain.pages.length)
    expect(paged.reads).toBe(plain.reads * paged.pages.length)
    // (the header is drawn as ever)
    expect(pageText(paged.pages[2]).split('\n').slice(0, 21).pop()).toBe('3')
    expect(pageText(plain.pages[2]).split('\n')[0]).toBe('h0')
  })

  test('a field of a continuous section shows that section\'s page number format', async () => {
    const body = para('one') + `<w:p><w:pPr><w:sectPr>${sect()}</w:sectPr></w:pPr></w:p>` + `<w:p>${fld('PAGE')}</w:p>`
    const [page] = await layout(body, { sectPr: `<w:type w:val="continuous"/><w:pgNumType w:fmt="upperRoman"/>${sect()}` })
    expect(pageText(page).split('\n').pop()).toBe('I')
  })

  test('a section counts the pages its text is on', async () => {
    // a continuous section whose first paragraph starts a new page is on one page
    const body = para('one') + `<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rF1"/>${sect()}</w:sectPr></w:pPr></w:p>` + `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>two</w:t></w:r></w:p>`
    const pages = await layout(body, withFooter(fld('SECTIONPAGES'), '<w:type w:val="continuous"/>'))
    expect(pages.length).toBe(2)
    expect(footers(pages)).toEqual(['1', '1'])
  })

  test('SECTIONPAGES counts the pages of the section', async () => {
    const body = many(60) + `<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rF1"/>${sect()}</w:sectPr></w:pPr></w:p>` + many(10)
    const pages = await layout(body, withFooter(fld('SECTIONPAGES')))
    expect(footers(pages)).toEqual(['2', '2', '1'])
  })

  test('a relative target is no link of the PDF: an absolute one is', async () => {
    const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="${R}/hyperlink" Target="${target}" TargetMode="External"/>`
    const link = (id: string) => `<w:p><w:hyperlink r:id="${id}"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>`
    const pages = await layout(link('rIdA') + link('rIdB') + link('rIdC'), { rels: rel('rIdA', '/logout?all=1') + rel('rIdB', '#/route') + rel('rIdC', 'https://example.org/') })
    expect(pages[0].items.flatMap((i) => (i.t === 'link' ? [i.url] : []))).toEqual(['https://example.org/'])
  })

  test('PAGEREF shows the page of its bookmark (a table of contents), and its link goes there', async () => {
    const toc = `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs></w:pPr><w:hyperlink w:anchor="_Toc1"><w:r><w:t>Chapter</w:t></w:r><w:r><w:tab/></w:r>${fld('PAGEREF _Toc1 \\h', '9')}</w:hyperlink></w:p>`
    const target = '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t>Chapter</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
    const pages = await layout(toc + many(120) + target)
    expect(pages.length).toBe(3)
    expect(lines(pages[0])[0].text.endsWith('3')).toBe(true)
    expect(pages[2].outline?.[0].title).toBe('Chapter')
    const link = pages[0].items.find((i) => i.t === 'link')
    expect(link).toMatchObject({ url: '', dest: { page: 2, y: pages[2].outline![0].y } })
    // the PDF of some pages: a link to a page not written is left out
    const { pickPages } = await import('../src/core/docx/layout')
    expect(pickPages(pages, [0, 2])[0].items.find((i) => i.t === 'link')).toMatchObject({ dest: { page: 1 } })
    expect(pickPages(pages, [0, 1])[0].items.find((i) => i.t === 'link')).toBeUndefined()
    // in the PDF: a link to the page of the bookmark, and the heading in the outline
    const pdf = new TextDecoder('latin1').decode(await writePdf(pages))
    expect(pdf).toMatch(/\/Subtype\/Link\/Rect\[[^\]]*\]\/Border\[0 0 0\]\/Dest\[\d+ 0 R\/XYZ null /)
    expect(pdf).toContain('/Title (Chapter)')
  })

  test('a bookmark after a page or line break in its paragraph is on the page and line its text is', async () => {
    const link = (n: number) => `<w:p><w:hyperlink w:anchor="_Toc${n}">${fld(`PAGEREF _Toc${n} \\h`, '9')}</w:hyperlink></w:p>`
    const br = '<w:r><w:br w:type="page"/></w:r>'
    const mark = (n: number) => `<w:bookmarkStart w:id="${n}" w:name="_Toc${n}"/>`
    const text = '<w:r><w:t>Chapter</w:t></w:r>'
    // the bookmark after the break, before it, and before a line break
    const body = link(1) + link(2) + link(3) + `<w:p>${br}${mark(1)}${text}</w:p>` + `<w:p>${mark(2)}${br}${text}</w:p>` + `<w:p>${mark(3).replace('/>', '/>')}<w:r><w:br/></w:r>${text}</w:p>`
    const pages = await layout(body)
    expect(pages.map((p) => lines(p).map((l) => l.text))).toEqual([['2', '3', '3'], ['Chapter'], ['Chapter', 'Chapter']])
    const dests = pages[0].items.flatMap((i) => (i.t === 'link' ? [i.dest!] : []))
    expect(dests.map((d) => d.page)).toEqual([1, 2, 2])
    // (the last one at its text's line, below the empty line the break makes)
    expect(dests[2].y! - dests[1].y!).toBe(32)
  })

  test('a field result in several runs is shown once; a simple field is worked out too', async () => {
    const now = new Date(2026, 2, 5)
    const split = `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE \\@ "yyyy" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>19</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>99</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`
    const simple = '<w:p><w:fldSimple w:instr=" DATE \\@ &quot;MM&quot; "><w:r><w:t>01</w:t></w:r></w:fldSimple></w:p>'
    const twice = `<w:p>${fld('DATE \\@ "yyyy"', '1999')}${fld('DATE \\@ "yyyy"', '1999')}</w:p>`
    const [page] = await layout(split + simple + twice, {}, now)
    expect(pageText(page).split('\n')).toEqual(['2026', '03', '20262026'])
  })

  test('page fields inside one another are read in a time that grows with their number, not with its square', async () => {
    const k = 12_000
    const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    const t0 = performance.now()
    const { input } = await open(`<w:p>${begin.repeat(k)}<w:r><w:t>1</w:t></w:r>${'<w:r><w:fldChar w:fldCharType="end"/></w:r>'.repeat(k)}</w:p>` + para('after'))
    const ms = performance.now() - t0
    expect(input.blocks.length).toBe(2)
    // (every field put the runs of the fields in it in the set again: 3.5 s for 8,000 where this was measured, four
    // times that for twice as many)
    expect(ms).toBeLessThan(3000)
  })

  describe('a field the file never ends', () => {
    const now = new Date(2024, 0, 5)
    const open = (instr: string, cached: string) => `<w:r><w:t xml:space="preserve">head </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${cached}</w:t></w:r>`

    test('is not worked out: its result and all the text after it stay as written', async () => {
      for (const instr of ['DATE', 'TIME', 'PAGEREF nowhere']) {
        const body = `<w:p>${open(instr, 'cached')}<w:r><w:t xml:space="preserve"> tail one</w:t></w:r></w:p>` + para('second para')
        const [page] = await layout(body, {}, now)
        expect(pageText(page).split('\n')).toEqual(['head cached tail one', 'second para'])
      }
    })

    // (a field cut short at each place: no end; no separate and no end; a begin alone at the end of a paragraph)
    const BEGIN = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    const head = '<w:r><w:t xml:space="preserve">head </w:t></w:r>'
    const cut = (instr: string): Record<string, { runs: string; text: string[] }> => ({
      'no end': { runs: open(instr, 'cached') + '<w:r><w:t xml:space="preserve"> tail one</w:t></w:r>', text: ['head cached tail one', 'second para'] },
      'no separate and no end': { runs: `${head}${BEGIN}<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:t>cached tail one</w:t></w:r>`, text: ['head cached tail one', 'second para'] },
      'a begin alone': { runs: head + BEGIN, text: ['head', 'second para'] },
    })
    const pdfText = (page: Page) => pageText(page).split('\n').map((l) => l.trimEnd())

    test('a field of every kind cut short is not worked out: nothing after it is hidden or replaced', async () => {
      for (const instr of ['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'PAGE \\* roman', 'DATE', 'PAGEREF nowhere'])
        for (const [name, { runs, text }] of Object.entries(cut(instr))) {
          const [page] = await layout(`<w:p>${runs}</w:p>` + para('second para'), {}, now)
          expect([instr, name, pdfText(page)]).toEqual([instr, name, text])
        }
    })

    test('a PAGE field cut short in a table cell and in a header: the text after it stays', async () => {
      for (const [name, { runs }] of Object.entries(cut('PAGE'))) {
        const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:p>${runs}</w:p></w:tc></w:tr></w:tbl>`
        const [page] = await layout(cell + para('after'), {}, now)
        expect([name, pdfText(page).join('|').replace(/cached tail one/, 'X')]).toEqual([name, name === 'a begin alone' ? 'head|after' : 'head X|after'])
        const parts: DocxParts = {
          files: { 'word/header1.xml': HDR('header', `<w:p>${runs}</w:p>` + para('second header para')) },
          rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`,
          sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}`,
        }
        const [hp] = await layout(para('body'), parts, now)
        expect([name, pdfText(hp).join('|').replace(/cached tail one/, 'X')]).toEqual([name, name === 'a begin alone' ? 'head|second header para|body' : 'head X|second header para|body'])
      }
    })

    test('a PAGE field that ends is worked out, with a cut one before it and after it', async () => {
      const closed = `<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r>${fld('PAGE', '9')}<w:r><w:t xml:space="preserve"> b</w:t></w:r></w:p>`
      const [page] = await layout(closed + `<w:p>${open('PAGE', 'cached')}</w:p>` + closed + para('after'), {}, now)
      expect(pdfText(page)).toEqual(['a 1 b', 'head cached', 'a 1 b', 'after'])
      // in one paragraph: a field with no separate and no end, then one that ends (nothing makes it part of the first one's instruction)
      const [same] = await layout(`<w:p>${head}${BEGIN}<w:r><w:instrText> DATE </w:instrText></w:r><w:r><w:t xml:space="preserve">x </w:t></w:r>${fld('PAGE', '9')}<w:r><w:t xml:space="preserve"> y</w:t></w:r></w:p>`, {}, now)
      expect(pdfText(same)).toEqual(['head x 1 y'])
    })

    test('one in a table cell does not touch the text outside it', async () => {
      const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:p>${open('DATE', 'cached')}<w:r><w:t xml:space="preserve"> in cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
      const [page] = await layout(cell + para('after'), {}, now)
      expect(pageText(page).split('\n')).toEqual(['head cached in cell', 'after'])
    })

    test('a field that ends is worked out; one that does not, before or after it, does not change that', async () => {
      const closed = `<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r>${fld('DATE \\@ "yyyy"', '1999')}<w:r><w:t xml:space="preserve"> b</w:t></w:r></w:p>`
      const [page] = await layout(closed + `<w:p>${open('DATE', 'cached')}</w:p>` + para('after') + closed, {}, now)
      expect(pageText(page).split('\n')).toEqual(['a 2024 b', 'head cached', 'after', 'a 2024 b'])
    })

    test('a field that goes over several paragraphs (a table of contents) and holds fields: all are still worked out', async () => {
      const link = (n: number, page: string) => `<w:hyperlink w:anchor="_Toc${n}"><w:r><w:t>Chapter ${n}</w:t></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>${fld(`PAGEREF _Toc${n} \\h`, page)}</w:hyperlink>`
      const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
      const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
      const toc = `<w:p>${begin}${link(1, '9')}</w:p><w:p>${link(2, '9')}</w:p><w:p>${link(3, '9')}${end}</w:p>`
      const target = (n: number) => `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="${n}" w:name="_Toc${n}"/><w:r><w:t>Chapter ${n}</w:t></w:r><w:bookmarkEnd w:id="${n}"/></w:p>`
      const pages = await layout(toc + para('between') + target(1) + many(60) + target(2) + target(3))
      expect(pages.length).toBe(2)
      expect(pageText(pages[0]).split('\n').slice(0, 3)).toEqual(['Chapter 1 1', 'Chapter 2 2', 'Chapter 3 2'])
      // (the text after the field is its own)
      expect(pageText(pages[0])).toContain('between')
    })

    test('a header read a second time for a field it never ends numbers its list as the first time', async () => {
      const item = (t: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`
      const header = (stray: string) => ({
        files: {
          'word/numbering.xml': wordPart('numbering', '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'),
          'word/header1.xml': HDR('header', item('one') + item('two') + item('three') + stray),
        },
        rels: `<Relationship Id="rN" Type="${R}/numbering" Target="numbering.xml"/><Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`,
        types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
        sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}`,
      })
      const marks = async (stray: string) => texts((await layout(para('body'), header(stray)))[0].items).map((t) => t.text).filter((t) => /^\d+\.$/.test(t))
      expect(await marks('')).toEqual(['1.', '2.', '3.'])
      // (a `begin` alone: the header is read again, and its items are not numbered on from the first reading)
      expect(await marks('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>open</w:t></w:r></w:p>')).toEqual(['1.', '2.', '3.'])
    })

    test('a sound file is read by the rule for sound files: a field whose instruction goes over paragraphs hides what is in it', async () => {
      const r = (inner: string) => `<w:r>${inner}</w:r>`
      const ch = (t: string) => r(`<w:fldChar w:fldCharType="${t}"/>`)
      const instr = (t: string) => r(`<w:instrText xml:space="preserve">${t}</w:instrText>`)
      const text = (t: string) => r(`<w:t xml:space="preserve">${t}</w:t>`)
      // { IF { MERGEFIELD x } = "a" "first¶second" "no" }: the IF begins in one paragraph and ends in the next, and the
      // cached result of the field in its instruction ("nested") is part of the instruction, not text
      const iff = `<w:p>${text('before ')}${ch('begin')}${instr(' IF ')}${ch('begin')}${instr(' MERGEFIELD x ')}${ch('separate')}${text('nested')}${ch('end')}${instr(' = "a" "first')}</w:p>` + `<w:p>${instr('second" "no" ')}${ch('separate')}${text('shown')}${ch('end')}${text(' after')}</w:p>`
      const [page] = await layout(iff + para('last'))
      expect(pageText(page).split('\n')).toEqual(['before ', 'shown after', 'last'])
      // the same with the IF never ended: nothing is hidden for it, and the field in it is a field of its own
      const cut = iff.replace(`${ch('end')}${text(' after')}`, text(' after'))
      const [broken] = await layout(cut + para('last'))
      expect(pageText(broken).split('\n')).toEqual(['before nested', 'shown after', 'last'])
    })
  })

  test('PAGE in a paragraph going on on the next page shows that page there; in a table on each page its rows are on', async () => {
    const long = `<w:p><w:r><w:t>${Array.from({ length: 70 }, (_, i) => `L${i}`).join('\n').replace(/\n/g, '</w:t><w:br/><w:t>')}</w:t></w:r><w:r><w:t xml:space="preserve"> page </w:t></w:r>${fld('PAGE')}</w:p>`
    const pages = await layout(long)
    expect(pageText(pages[1])).toContain('page 2')
    // a field before the text that breaks: the lines after the break are laid out again from where it broke
    const both = `<w:p>${fld('PAGE')}<w:r><w:t>${Array.from({ length: 70 }, (_, i) => `M${i}`).join(' ')}</w:t></w:r><w:r><w:t xml:space="preserve"> at </w:t></w:r>${fld('PAGE')}</w:p>`
    const bp = await layout(both, { sectPr: sect(4320, 15840) })
    expect(pageText(bp[bp.length - 1])).toMatch(new RegExp(`at\\s+${bp.length}$`))
    const rows = Array.from({ length: 70 }, (_, i) => `<w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">r${i} </w:t></w:r>${fld('PAGE')}</w:p></w:tc></w:tr>`).join('')
    const tpages = await layout(`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>`)
    expect(pageText(tpages[0])).toContain('r0 1')
    expect(pageText(tpages[1])).toContain('r69 2')
  })

  test('DATE and TIME by the picture of their switch', async () => {
    const now = new Date(2026, 2, 5, 14, 7, 9)
    expect(formatDate(now, 'DATE \\@ "dd.MM.yyyy"')).toBe('05.03.2026')
    expect(formatDate(now, 'DATE \\@ "MMMM d, yyyy"')).toBe('March 5, 2026')
    expect(formatDate(now, 'TIME \\@ "h:mm am/pm"')).toBe('2:07 pm')
    expect(formatDate(now, "DATE \\@ \"dddd 'the' d\"")).toBe('Thursday the 5')
    expect(formatDate(now, 'DATE')).toBe('3/5/2026')
    const [page] = await layout(`<w:p>${fld('DATE \\@ "yyyy-MM-dd"', '2001-01-01')}</w:p>`, {}, now)
    expect(pageText(page)).toBe('2026-03-05')
  })

  test('DATE and TIME in the time zone asked for, the process\'s own without one', async () => {
    // 23:30 UTC on 5 March: the next morning in Tokyo, the afternoon before in Los Angeles (not yet on summer time)
    const now = new Date(Date.UTC(2026, 2, 5, 23, 30))
    const body = `<w:p>${fld('DATE \\@ "yyyy-MM-dd HH:mm dddd"', 'cached')}</w:p>`
    expect(pageText((await layout(body, {}, now, 'UTC'))[0])).toBe('2026-03-05 23:30 Thursday')
    expect(pageText((await layout(body, {}, now, 'Asia/Tokyo'))[0])).toBe('2026-03-06 08:30 Friday')
    expect(pageText((await layout(body, {}, now, 'America/Los_Angeles'))[0])).toBe('2026-03-05 15:30 Thursday')
    // without one: the machine's own, as before
    expect(pageText((await layout(body, {}, now))[0])).toBe(formatDate(now, 'DATE \\@ "yyyy-MM-dd HH:mm dddd"') ?? '')
    // a zone nobody knows is the request's mistake
    await expect(layout(body, {}, now, 'Mars/Olympus')).rejects.toThrow(/Unknown time zone/)
  })
})

describe('notes, floats, pictures', () => {
  const notes = (kind: 'foot' | 'end') =>
    wordPart(`${kind}notes`, `<w:${kind}note w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}note><w:${kind}note w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}noteRef/></w:r><w:r><w:t xml:space="preserve"> The note.</w:t></w:r></w:p></w:${kind}note>`)

  test('a footnote at the foot of the page of its reference, below a separator', async () => {
    const body = para('before') + `<w:p><w:r><w:t>Text</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:p>`
    const [page] = await layout(body, { files: { 'word/footnotes.xml': notes('foot') }, rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>` })
    const ls = lines(page)
    const note = ls.find((l) => l.text.includes('The note.'))!
    expect(note.text).toBe('1 The note.')
    // its line ends the text area (1056 - 96)
    expect(note.y).toBeGreaterThan(1056 - 96 - 16)
    expect(note.y).toBeLessThanOrEqual(1056 - 96)
    expect(ls.find((l) => l.text === 'Text1')).toBeTruthy()
    expect(page.items.some((i) => i.t === 'path' && i.stroke && i.d.length === 2)).toBe(true)
  })

  test('the lines of footnotes take room from the text: text goes on on the next page', async () => {
    const ref = `<w:r><w:footnoteReference w:id="1"/></w:r>`
    const pages = await layout(many(50) + `<w:p><w:r><w:t>last</w:t></w:r>${ref}</w:p>` + para('after'), { files: { 'word/footnotes.xml': notes('foot') }, rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>` })
    expect(pageText(pages[0])).toContain('The note.')
    expect(pageText(pages[1])).toBe('after')
  })

  test('a footnote called from a table cell is at the foot of the page', async () => {
    const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p></w:tc></w:tr></w:tbl>`
    const [page] = await layout(cell, { files: { 'word/footnotes.xml': notes('foot') }, rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>` })
    expect(pageText(page)).toContain('1 The note.')
  })

  test('a footnote called low in a row cut across pages is at the foot of the page that shows its line', async () => {
    const lines80 = Array.from({ length: 100 }, (_, i) => `<w:p><w:r><w:t>R${i}</w:t></w:r>${i === 80 ? '<w:r><w:footnoteReference w:id="1"/></w:r>' : ''}</w:p>`).join('')
    const tbl = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${lines80}</w:tc></w:tr></w:tbl>`
    const pages = await layout(tbl, { files: { 'word/footnotes.xml': notes('foot') }, rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>` })
    const at = pages.findIndex((p) => texts(p.items).some((t) => t.text === 'R80'))
    expect(at).toBe(1)
    expect(pageText(pages[0])).not.toContain('The note.')
    expect(pageText(pages[1])).toContain('1 The note.')
  })

  test('a row whose lines each call a footnote: cut where its lines and their notes fit, never over them', async () => {
    const many = wordPart('footnotes', Array.from({ length: 60 }, (_, i) => `<w:footnote w:id="${i + 1}"><w:p><w:r><w:t>N${i}</w:t></w:r></w:p></w:footnote>`).join(''))
    const cellParas = Array.from({ length: 60 }, (_, i) => `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="exact"/></w:pPr><w:r><w:t>P${i}</w:t></w:r><w:r><w:footnoteReference w:id="${i + 1}"/></w:r></w:p>`).join('')
    const tbl = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${cellParas}</w:tc></w:tr></w:tbl>`
    const pages = await layout(tbl, { files: { 'word/footnotes.xml': many }, rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>` })
    expect(pages.length).toBeGreaterThan(1)
    let seen = 0
    for (const p of pages) {
      const ts = texts(p.items)
      const body = ts.filter((t) => /^P\d+$/.test(t.text))
      const notes = ts.filter((t) => /^N\d+$/.test(t.text))
      seen += notes.length
      // every reference's note on its page, below the text, within the page
      expect(notes.length).toBe(body.length)
      if (notes.length) expect(Math.max(...body.map((t) => t.y))).toBeLessThan(Math.min(...notes.map((t) => t.y)) - 16)
      for (const t of ts) expect(t.y).toBeLessThanOrEqual(1056 - 96 + 0.01)
    }
    expect(seen).toBe(60)
  })

  test('endnotes after the body', async () => {
    const body = `<w:p><w:r><w:t>Text</w:t></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>` + para('last')
    const [page] = await layout(body, { files: { 'word/endnotes.xml': notes('end') }, rels: `<Relationship Id="rN" Type="${R}/endnotes" Target="endnotes.xml"/>` })
    const ls = lines(page).map((l) => l.text)
    expect(ls).toEqual(['Texti', 'last', 'i The note.'])
  })

  test('endnotes are listed in the order of their references, numbered as the references are; one no reference calls is not printed', async () => {
    const note = (id: number, text: string) => `<w:endnote w:id="${id}"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:endnote>`
    // (endnotes.xml lists 3, 9, 5; the text refers to 5, then 3; 9 is never called)
    const xml = wordPart('endnotes', note(3, 'three') + note(9, 'nine') + note(5, 'five'))
    const ref = (id: number) => `<w:r><w:endnoteReference w:id="${id}"/></w:r>`
    const body = `<w:p><w:r><w:t>one</w:t></w:r>${ref(5)}</w:p><w:p><w:r><w:t>two</w:t></w:r>${ref(3)}</w:p>`
    const [page] = await layout(body, { files: { 'word/endnotes.xml': xml }, rels: `<Relationship Id="rN" Type="${R}/endnotes" Target="endnotes.xml"/>` })
    expect(lines(page).map((l) => l.text)).toEqual(['onei', 'twoii', 'i five', 'ii three'])
  })

  test('a note with a mark of its own: the mark alone, in the text and at the foot; the numbers go on without it (#314)', async () => {
    const t = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
    const ref = (id: number, own = '', on = '1') => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference${own ? ` w:customMarkFollows="${on}"` : ''} w:id="${id}"/>${own ? `<w:t>${own}</w:t>` : ''}</w:r>`
    const note = (id: number, mark: string, text: string) => `<w:footnote w:id="${id}"><w:p><w:r>${mark}</w:r>${t(` ${text}`)}</w:p></w:footnote>`
    // (the last as a converted file had it: the number's place in a note that has a mark)
    const xml = wordPart('footnotes', note(1, '<w:footnoteRef/>', 'first') + note(2, '<w:t>*</w:t>', 'starred') + note(3, '<w:footnoteRef/>', 'second') + note(4, '<w:footnoteRef/>', 'lettered'))
    const parts = { files: { 'word/footnotes.xml': xml }, rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>` }
    const [page] = await layout(`<w:p>${t('A')}${ref(1)}${t(' B')}${ref(2, '*')}${t(' C')}${ref(3)}${t(' D')}${ref(4, 'a', 'true')}</w:p>`, parts)
    const ls = lines(page).map((l) => l.text)
    expect(ls).toEqual(['A1 B* C2 Da', '1 first', '* starred', '2 second', 'a lettered'])
    // the mark in a run of its own, or a symbol: the note is at the foot all the same
    const apart = `<w:r><w:footnoteReference w:customMarkFollows="1" w:id="2"/></w:r>`
    expect(lines((await layout(`<w:p>${t('A')}${apart}${t('*')}${ref(1)}</w:p>`, parts))[0]).map((l) => l.text)).toEqual(['A*1', '* starred', '1 first'])
    const sym = `<w:r><w:footnoteReference w:customMarkFollows="1" w:id="2"/><w:sym w:font="Test Em" w:char="F02A"/></w:r>`
    expect(lines((await layout(`<w:p>${t('A')}${sym}${ref(1)}</w:p>`, parts))[0]).map((l) => l.text)).toEqual(['A*1', '* starred', '1 first'])
    // (off: the number, and the text after it)
    expect(lines((await layout(`<w:p>${t('A')}${ref(1, 'x', '0')}</w:p>`, parts))[0])[0].text).toBe('A1x')
    // the mark stays with its word at the end of a line (ten characters wide), its note on the page of the mark
    const narrow = { ...parts, sectPr: sect(2880 + 2400, 2880 + 480 * 2) }
    const cut = await layout(para('one\ntwo') + `<w:p>${t('abcd efghi')}${ref(2, '*')}</w:p>`, narrow)
    const at = cut.findIndex((p) => pageText(p).includes('efghi*'))
    expect(at).toBeGreaterThanOrEqual(0)
    expect(cut.map((p) => pageText(p).includes('starred'))).toEqual(cut.map((_, i) => i === at))
    // in a right-to-left paragraph too
    const heb = '\u05d0\u05d1'
    const [rtl] = await layout(`<w:p><w:pPr><w:bidi/></w:pPr>${t(heb)}${ref(2, '*')}${t(heb)}</w:p>`, parts)
    expect(pageText(rtl)).toContain('starred')
  })

  test('footnotes are numbered by their references too, however footnotes.xml lists them', async () => {
    const note = (id: number, text: string) => `<w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:footnote>`
    const xml = wordPart('footnotes', note(3, 'three') + note(5, 'five'))
    const ref = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`
    const body = `<w:p><w:r><w:t>one</w:t></w:r>${ref(5)}</w:p><w:p><w:r><w:t>two</w:t></w:r>${ref(3)}</w:p>`
    const [page] = await layout(body, { files: { 'word/footnotes.xml': xml }, rels: `<Relationship Id="rN" Type="${R}/footnotes" Target="footnotes.xml"/>` })
    expect(lines(page).map((l) => l.text)).toEqual(['one1', 'two2', '1 five', '2 three'])
  })

  const anchor = (wrap: string, pos: string, cx = 914400, cy = 914400) =>
    `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${pos}<wp:extent cx="${cx}" cy="${cy}"/>${wrap}<wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
  const img: DocxParts = { files: { 'word/media/a.png': TINY_PNG }, rels: `<Relationship Id="rImg" Type="${R}/image" Target="media/a.png"/>`, types: '<Default Extension="png" ContentType="image/png"/>' }

  test('a floating picture: placed by the page, the lines beside it go around it', async () => {
    const pos = '<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    const words = Array.from({ length: 60 }, () => 'word').join(' ')
    const [page] = await layout(`<w:p>${anchor('<wp:wrapSquare wrapText="bothSides"/>', pos)}<w:r><w:t>${words}</w:t></w:r></w:p>`, img)
    const im = page.items.find((i) => i.t === 'image') as Extract<DrawItem, { t: 'image' }>
    expect(im).toMatchObject({ x: 96, y: 96, w: 96, h: 96 })
    const ls = lines(page)
    // beside the picture (96 px high: six lines) the text starts right of it; below it, at the margin
    expect(ls[0].x).toBeCloseTo(96 + 96)
    expect(ls[5].x).toBeCloseTo(96 + 96)
    expect(ls[6].x).toBeCloseTo(96)
    // top and bottom: no text beside it
    const [tb] = await layout(`<w:p>${anchor('<wp:wrapTopAndBottom/>', pos)}<w:r><w:t>${words}</w:t></w:r></w:p>`, img)
    expect(lines(tb)[0].y).toBeGreaterThan(96 + 96)
  })

  test('lines that go out past the right margin go around a picture that stands there (#784)', async () => {
    // (in the margin, half an inch past the text: lines 1 to 6 are beside it)
    const pos = '<wp:positionH relativeFrom="rightMargin"><wp:posOffset>457200</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    const [page] = await layout(`<w:p><w:pPr><w:ind w:right="-1200"/></w:pPr>${anchor('<wp:wrapSquare wrapText="bothSides"/>', pos, 457200)}<w:r><w:t>${'a '.repeat(260)}</w:t></w:r></w:p>`, img)
    const ends = lines(page).map((l) => l.end)
    expect(Math.max(...ends.slice(0, 6))).toBeLessThanOrEqual(96 + 624 + 48 + 8)
    expect(Math.max(...ends.slice(0, 6))).toBeGreaterThan(96 + 624 + 8)
    expect(Math.max(...ends.slice(6))).toBeGreaterThan(96 + 624 + 48 + 8)
  })

  test('a picture in line stands on the baseline and makes its line as high', async () => {
    const inline = `<w:r><w:drawing><wp:inline><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const [page] = await layout(`<w:p><w:r><w:t>ab</w:t></w:r>${inline}</w:p>` + para('next'), img)
    const im = page.items.find((i) => i.t === 'image') as Extract<DrawItem, { t: 'image' }>
    expect(im.x).toBeCloseTo(96 + 32)
    expect(im.h).toBeCloseTo(48)
    const ab = texts(page.items).find((t) => t.text === 'ab')!
    expect(im.y + im.h).toBeCloseTo(ab.y)
    const next = texts(page.items).find((t) => t.text === 'next')!
    // the line: 48 px of picture and the descent below the baseline
    expect(next.y - ab.y).toBeCloseTo(3.2 + 12.8)
  })

  test('a drawing shape of no text: its outline, fill and line', async () => {
    const shape = `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="2" name="S"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:prstGeom prst="ellipse"/><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const [page] = await layout(`<w:p>${shape}</w:p>`)
    const g = page.items.find((i) => i.t === 'group') as Extract<DrawItem, { t: 'group' }>
    expect(g.transform).toEqual([1, 0, 0, 1, 96, 96])
    const [filled, outline] = paths(g.items)
    expect(filled.fill).toEqual({ t: 'color', color: { r: 0, g: 255, b: 0, a: 1 } })
    expect(outline.stroke?.width).toBeCloseTo((2 * 96) / 72)
    expect(filled.d.filter((s) => s.k === 'C').length).toBe(4)
  })

  test('a drawing shape has the outline of its preset, with its adjust values and its lighter and darker faces (#225)', async () => {
    const shape = (prst: string, av = '') => `<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="2" name="S"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:prstGeom prst="${prst}"><a:avLst>${av}</a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const [page] = await layout(`<w:p>${shape('cube', '<a:gd name="adj" fmla="val 40000"/>')}</w:p>`)
    const g = page.items.find((i) => i.t === 'group') as Extract<DrawItem, { t: 'group' }>
    const faces = paths(g.items)
    expect(faces.map((p) => (p.fill?.t === 'color' ? p.fill.color.g : null))).toEqual([255, 204, 255])
    expect(faces[2].fill).toEqual({ t: 'color', color: { r: 51, g: 255, b: 51, a: 1 } })
    // the front face starts 40 px of the 100 down
    expect(faces[0].d[0]).toEqual({ k: 'M', x: 0, y: 40 })
  })

  test('a WordArt watermark of the header: across the middle of the page, turned and faded', async () => {
    const wm = `<w:p><w:r><w:pict><v:shape id="W" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:300pt;height:75pt;rotation:315;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" fillcolor="silver" stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Test Em&quot;;font-size:1pt" string="DRAFT"/></v:shape></w:pict></w:r></w:p>`
    const parts: DocxParts = { files: { 'word/header1.xml': HDR('header', wm) }, rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`, sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect()}` }
    const [page] = await layout(para('body'), parts)
    const g = page.items.find((i) => i.t === 'group' && i.opacity !== undefined) as Extract<DrawItem, { t: 'group' }>
    expect(g.opacity).toBe(0.5)
    expect((g.items[0] as Text).text).toBe('DRAFT')
    expect((g.items[0] as Text).fill).toEqual({ r: 192, g: 192, b: 192, a: 1 })
    // turned 315°, the middle of its text at the middle of the text area (408, 528)
    const [a, b, c, d, e, f] = g.transform!
    expect((Math.atan2(b, a) * 180) / Math.PI).toBeCloseTo(-45)
    const k = Math.hypot(a, b)
    // (the text's middle, in its own space: half its width along the baseline, a third of its size above it)
    expect(a * 250 + c * -35 + e).toBeCloseTo(408)
    expect(b * 250 + d * -35 + f).toBeCloseTo(528)
    // the text (5 × 100 px wide at its size 100) scaled to the shape's width: 400 px
    expect(k * 500).toBeCloseTo(400)
    // drawn behind the body's text
    expect(page.items.indexOf(g)).toBeLessThan(page.items.findIndex((i) => i.t === 'text' && i.text === 'body'))
  })

  test('a section that centers its text between the margins', async () => {
    const [page] = await layout(para('middle'), { sectPr: sect(12240, 15840, 1440, '<w:vAlign w:val="center"/>') })
    const g = page.items.find((i) => i.t === 'group') as Extract<DrawItem, { t: 'group' }>
    // one line of 16 px in 864: moved down by half of what is left
    expect(g.transform![5]).toBeCloseTo((864 - 16) / 2)
  })

  test('page borders around the text, and paragraph borders', async () => {
    const borders = '<w:pgBorders w:offsetFrom="text"><w:top w:val="single" w:sz="8" w:space="4" w:color="FF0000"/><w:left w:val="single" w:sz="8" w:space="4" w:color="FF0000"/><w:bottom w:val="single" w:sz="8" w:space="4" w:color="FF0000"/><w:right w:val="single" w:sz="8" w:space="4" w:color="FF0000"/></w:pgBorders>'
    const [page] = await layout(para('boxed', '<w:pBdr><w:bottom w:val="double" w:sz="6" w:color="0000FF"/></w:pBdr>'), { sectPr: sect(12240, 15840, 1440, borders) })
    const red = page.items.filter((i) => i.t === 'path' && i.stroke?.paint.t === 'color' && i.stroke.paint.color.r === 255 && i.stroke.paint.color.b === 0)
    expect(red.length).toBe(4)
    const blue = page.items.filter((i) => i.t === 'path' && i.stroke?.paint.t === 'color' && i.stroke.paint.color.b === 255 && i.stroke.paint.color.r === 0)
    expect(blue.length).toBe(2)
  })
})

/** the streams of a PDF inflated and joined, as text (its ToUnicode maps are in them) */
async function inflated(pdf: Uint8Array): Promise<string> {
  const binary = (b: Uint8Array) => Array.from(b, (x) => String.fromCharCode(x)).join('')
  let out = ''
  for (const m of binary(pdf).matchAll(/stream\r?\n([\s\S]*?)\r?\nendstream/g)) {
    const bytes = Uint8Array.from(m[1], (c) => c.charCodeAt(0))
    try {
      out += binary(new Uint8Array(await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate'))).arrayBuffer()))
    } catch {
      // (not a deflated stream)
    }
  }
  return out
}

describe('the PDF of a document', () => {
  test('pages with fonts embedded, text a reader can copy, the headings as an outline', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
    const pages = await layout(para('One', '<w:pStyle w:val="H1"/>') + para('Sub', '<w:pStyle w:val="H2"/>') + many(70) + para('Two', '<w:pStyle w:val="H1"/>'), { styles })
    const pdf = await writePdf(pages, { title: 'Doc' })
    const s = new TextDecoder('latin1').decode(pdf)
    expect(s.startsWith('%PDF-1.7')).toBe(true)
    expect(s).toMatch(/\/Type\/Pages\/Kids\[[^\]]+\]\/Count 2/)
    expect(s).toContain('/FontFile2')
    expect(s).toContain('/ToUnicode')
    // the outline: One with Sub below it, then Two
    expect(s).toMatch(/\/Title \(Sub\)\/Parent \d+ 0 R/)
    expect(s).toMatch(/\/Type\/Outlines\/First \d+ 0 R\/Last \d+ 0 R\/Count 3/)
  })

  test('the engine writes a document\'s PDF, all its pages or those asked for', async () => {
    const blob = await bareDocx(many(60), { rPrDefault: RPR })
    const warnings: string[] = []
    const engine = new Engine((e, d) => e === 'warning' && warnings.push((d as { text: string }).text))
    await engine.open(blob, { name: 'doc.docx' })
    await engine.call('fonts.set', [[{ family: 'Test Em', src: EM }]])
    await engine.call('docx.start', [])
    const pdf = (await engine.call('pdf', [{ title: 'Doc' }])) as Blob
    expect(pdf.type).toBe('application/pdf')
    const all = new TextDecoder('latin1').decode(new Uint8Array(await pdf.arrayBuffer()))
    expect(/\/Count (\d+)/.exec(all)![1]).toBe('2')
    const one = new TextDecoder('latin1').decode(new Uint8Array(await ((await engine.call('pdf', [{ pages: [1] }])) as Blob).arrayBuffer()))
    expect(/\/Type\/Pages\/Kids\[[^\]]+\]\/Count (\d+)/.exec(one)![1]).toBe('1')
    await expect(engine.call('pdf', [{ pages: [5] }])).rejects.toThrow('No page 6: the document has 2')
    expect(warnings).toEqual([])
    // the same pages as drawing commands for a backend of the host's own, and that backend writing the engine's PDF
    const portable = (await engine.call('pages', [{ pages: [1] }])) as PortablePages
    expect(portable.pages.length).toBe(1)
    expect(portable.fonts.map((f) => f.family)).toEqual(['Test Em'])
    let seen = 0
    engine.pdfBackend = (p, info) => {
      seen = p.length
      return new TextEncoder().encode(`%PDF-host ${info.title}`)
    }
    const hosted = (await engine.call('pdf', [{ title: 'Doc' }])) as Blob
    expect(seen).toBe(2)
    expect(await hosted.text()).toBe('%PDF-host Doc')
  })

  test('an edited document is written as it would be saved', async () => {
    const blob = await bareDocx(para('before'), { rPrDefault: RPR })
    const engine = new Engine(() => {})
    await engine.open(blob, { name: 'doc.docx' })
    await engine.call('fonts.set', [[{ family: 'Test Em', src: EM }]])
    const blocks: Paragraph[] = []
    // (the view's blocks, to edit the first paragraph)
    const e2 = new Engine((e, d) => e === 'docx:blocks' && blocks.push(...(d as Paragraph[])))
    await e2.open(blob, { name: 'doc.docx' })
    await e2.call('docx.start', [])
    await e2.call('fonts.set', [[{ family: 'Test Em', src: EM }]])
    const pid = blocks[0].pid!
    await e2.call('docx.edit', [{ anchor: pid, list: [{ pid, from: pid, parts: [[{ text: 'after' }]] }] }])
    const pdf = new Uint8Array(await ((await e2.call('pdf', [{}])) as Blob).arrayBuffer())
    expect(new TextDecoder('latin1').decode(pdf)).toContain('/Count 1')
    // (the glyphs are the subset's: the edit shows in the ToUnicode map of the font, whose characters are those drawn)
    const map = await inflated(pdf)
    for (const ch of 'after') expect(map).toContain(`<${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}>`)
    // ("before" has a b and an o that "after" has not)
    expect(map).not.toContain('<0062>')
    expect(map).not.toContain('<006F>')
    // the document opened as it was is not changed by the edit
    const unedited = await engine.call('pdf', [{}])
    expect(await inflated(new Uint8Array(await (unedited as Blob).arrayBuffer()))).not.toContain('<0061>')
  })
})

describe('what a layout holds is bounded', () => {
  /** like `layout`, with a lower limit of what the pages may hold */
  async function layoutLimited(body: string, parts: DocxParts, limit: number): Promise<Page[]> {
    const { pkg, input } = await open(body, parts)
    return docxPages(input, { fonts: fonts(), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null), limit })
  }

  // a page 40,000 twips wide: a dot leader of 1 pt text between the margins is about 1,800 glyphs
  const WIDE = 40000
  const leaderLine = (tabs = 1) => `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${WIDE - 2980}"/></w:tabs><w:spacing w:before="0" w:after="0"/></w:pPr>${'<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t>a</w:t></w:r><w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:tab/></w:r>'.repeat(tabs)}<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t>b</w:t></w:r></w:p>`
  const wideHeader = (lines: number): DocxParts => ({
    files: { 'word/header1.xml': HDR('header', leaderLine().repeat(lines)) },
    rels: `<Relationship Id="rH1" Type="${R}/header" Target="header1.xml"/>`,
    sectPr: `<w:headerReference w:type="default" r:id="rH1"/>${sect(WIDE)}`,
  })
  const breaks = (n: number) => '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'.repeat(n)
  const unitsOf = (pages: Page[]) => pages.reduce((a, p) => a + held(p.items), 0)

  test('page breaks and a big header end in an error during the layout, not in all the pages', async () => {
    // 20 header lines of about 1,800 glyphs on each of 40 pages: 1.5M units, over a limit of 300,000
    const parts = wideHeader(20)
    const all = await layoutLimited(breaks(39), parts, 1e9)
    expect(all.length).toBe(40)
    expect(unitsOf(all)).toBeGreaterThan(1_000_000)
    await expect(layoutLimited(breaks(39), parts, 300_000)).rejects.toThrow(/more than 300000 drawing units/)
  })

  test('an ordinary document is far below the default limit', async () => {
    const pages = await layout(many(300) + table(Array.from({ length: 30 }, (_, i) => [`a${i}`, 'b', 'c'])))
    expect(pages.length).toBeGreaterThan(5)
    expect(unitsOf(pages)).toBeLessThan(100_000)
  })

  test('the limit is counted in each pass, not over the passes', async () => {
    const body = para('pages: ') + `<w:p>${fld('NUMPAGES')}</w:p>` + breaks(15)
    const parts = wideHeader(10)
    const total = unitsOf(await layoutLimited(body, parts, 1e9))
    // (NUMPAGES is shown by a second pass: the two passes together are twice what the pages hold)
    expect((await layoutLimited(body, parts, Math.ceil(total * 1.3))).length).toBe(16)
    await expect(layoutLimited(body, parts, Math.floor(total * 0.8))).rejects.toThrow('drawing units')
  })

  test('the glyphs of tab leaders are counted', async () => {
    const [page] = await layoutLimited(leaderLine(), {}, 1e9)
    const leader = texts(page.items).find((t) => /^\.+$/.test(t.text))!
    expect(leader.glyphs.length).toBeGreaterThan(1000)
    expect(held(page.items)).toBeGreaterThanOrEqual(24 * texts(page.items).length + leader.glyphs.length)
    // many lines of leaders end in the error
    await expect(layoutLimited(leaderLine().repeat(300), {}, 200_000)).rejects.toThrow('drawing units')
  })

  test('a table of contents leader is as it was', async () => {
    const [page] = await layout(para('Intro\t7', '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="4320"/></w:tabs>'))
    const leader = texts(page.items).find((t) => /^\.+$/.test(t.text))!
    // the tab is 192 px wide (from 80 to 272, then "7" up to the stop at 288): 11 dots of 16 px, the last half a dot short of the 7
    expect(leader.text).toBe('.'.repeat(11))
    expect(leader.glyphs.length).toBe(11)
    expect(leader.advances).toEqual(Array(11).fill(16))
    expect(leader.clusters).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10])
    expect(leader.x).toBeCloseTo(96 + 80 + 192 - 8 - 176, 5)
  })

  test('a table of many rows and wide spans: cells are placed by the merges above them, and no grid of rows × columns is built', async () => {
    const cell = (colSpan: number, rowSpan = 1): TableCell => ({ blocks: [], colSpan, rowSpan, borders: {}, pad: [0, 0, 0, 0] })
    // row 0: a cell of 2 columns merged down 2 rows, and one of 1; row 1: the cells left of it start after the merge
    const small: Table = { t: 'tbl', cols: [100, 100, 100, 100], rows: [{ cells: [cell(2, 2), cell(1)] }, { cells: [cell(1), cell(1)] }] }
    const tb = await tableBox(fontEnv(), small, 1000, NO_FIELDS)
    expect(tb.rows[1].cells.map((c) => c.g)).toEqual([2, 3])
    // a row that starts after the first column (w:gridBefore), and one whose columns left out are covered by that merge
    const late = await tableBox(fontEnv(), { ...small, rows: [...small.rows, { before: 2, cells: [cell(1), cell(1)] }] }, 1000, NO_FIELDS)
    expect(late.rows[2].cells.map((c) => [c.g, c.x, c.w])).toEqual([2, 3].map((g) => [g, late.rows[0].cells[0].w * (g / 2), late.rows[0].cells[1].w]))
    const under = await tableBox(fontEnv(), { ...small, rows: [small.rows[0], { before: 1, cells: [cell(1)] }] }, 1000, NO_FIELDS)
    expect(under.rows[1].cells.map((c) => c.g)).toEqual([2])
    // 25,000 rows of a cell 1,000 columns wide, every other one merged down 2 rows: while the last row is laid out (its
    // text asks for a font the host does not have) the live heap holds no rows × columns grid (that is 200 MB)
    let live = -1
    Bun.gc(true)
    const base = process.memoryUsage().heapUsed
    const env: Env = { ...fontEnv(), missing: () => (Bun.gc(true), (live = process.memoryUsage().heapUsed - base)) }
    const odd = p0([{ t: 'text', text: 'x', s: { font: '"No Such Font"', sz: 12 } }])
    const rows = Array.from({ length: 25_000 }, (_, i) => ({ cells: [{ ...cell(1000, i % 2 ? 1 : 2), blocks: i === 24_999 ? [odd] : [] }] }))
    const big = await tableBox(env, { t: 'tbl', cols: [], rows }, 1000, NO_FIELDS)
    expect(big.rows.length).toBe(25_000)
    expect(live).toBeGreaterThan(0)
    expect(live).toBeLessThan(100e6)
    // (the cell below a merge starts after the columns it covers: none are left in the 1,000, so past the grid)
    expect(big.rows[0].cells[0].g).toBe(0)
    expect(big.rows[1].cells[0].g).toBe(1000)
  })

  test('a row that starts after the first column, and a damaged number of those left out (#213)', async () => {
    const at = async (v: string) => {
      const cells = (t: string) => t.split('').map((x) => `<w:tc>${para(x)}</w:tc>`).join('')
      const [page] = await layout(`<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid><w:tr>${cells('abc')}</w:tr><w:tr><w:trPr><w:gridBefore w:val="${v}"/></w:trPr>${cells('f')}</w:tr></w:tbl>${para('')}`)
      const x = (t: string) => texts(page.items).find((i) => i.text === t)!.x
      return 'abc'.split('').find((t) => x(t) === x('f'))
    }
    for (const [v, under] of [['1', 'b'], ['2.7', 'c'], ['0.5', 'a'], ['-1', 'a'], ['1000', 'a']]) expect([v, await at(v)]).toEqual([v, under])
  })

  test('a long chain of keep-with-next paragraphs is laid out once, not once for each paragraph of it', async () => {
    const tiny = (i: number) => `<w:p><w:pPr><w:keepNext/><w:spacing w:before="0" w:after="0" w:line="1" w:lineRule="exact"/></w:pPr><w:r><w:t>k${i}</w:t></w:r></w:p>`
    // 3,000 chained lines of 1/20 pt (about 210 px) after a line: the chain fits the page, and so does the rest
    const body = para('first') + Array.from({ length: 3000 }, (_, i) => tiny(i)).join('') + para('end')
    const t0 = performance.now()
    const pages = await layout(body)
    const ms = performance.now() - t0
    expect(pages.length).toBe(1)
    expect(texts(pages[0].items).length).toBe(3002)
    // (each paragraph measuring the rest of the chain again took 2.7 s for 1,000 of them and 10 s for 2,000 where this
    // was measured: more than 20 s for these; walked once, well under a second)
    expect(ms).toBeLessThan(5000)
  })

  test('a chain that does not fit a page is cut as before, and a short one goes to the next page with what follows it', async () => {
    // 60 chained lines are more than a page (54 lines): the first page is full
    let pages = await layout(many(60, '<w:keepNext/>'))
    expect(lines(pages[0]).length).toBe(54)
    // a chain of 3 after 52 lines needs 3 lines of 2 left: all go on the next page
    pages = await layout(many(52) + para('c1', '<w:keepNext/>') + para('c2', '<w:keepNext/>') + para('c3', '<w:keepNext/>') + para('after'))
    expect(lines(pages[1]).map((l) => l.text).slice(0, 4)).toEqual(['c1', 'c2', 'c3', 'after'])
  })
})

test('text of the automatic color is white on a dark fill: its own, the paragraph\'s, the cell\'s (#319)', async () => {
  const shd = (f: string) => `<w:shd w:val="clear" w:color="auto" w:fill="${f}"/>`
  const run = (t: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t>${t}</w:t></w:r>`
  const pages = await layout(
    para('plain') +
      para('black', shd('000000')) +
      `<w:p><w:pPr>${shd('000000')}</w:pPr>${run('light', shd('FFF2CC'))}</w:p>` +
      `<w:p>${run('own', shd('1F3864'))}</w:p><w:p>${run('hidden', '<w:highlight w:val="black"/>')}</w:p>` +
      table([['head', 'cell']], { tcPr: (_r: number, c: number) => (c === 0 ? shd('1F3864') : '') }) +
      para('end'),
  )
  const inks = Object.fromEntries(texts(pages[0].items).map((t) => [t.text, `${t.fill.r},${t.fill.g},${t.fill.b}`]))
  expect(inks).toMatchObject({ plain: '0,0,0', black: '255,255,255', light: '0,0,0', own: '255,255,255', hidden: '0,0,0', head: '255,255,255', cell: '0,0,0', end: '0,0,0' })
})

test('automatic text of a dark paragraph is over its shading: also the number that hangs out of it, and not a box that floats elsewhere (#319)', async () => {
  const black = '<w:shd w:val="clear" w:color="auto" w:fill="000000"/>'
  const box = (anchor: boolean) => {
    const inner = `<wp:extent cx="1270000" cy="635000"/>${anchor ? '<wp:wrapNone/>' : ''}<wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr><wps:txbx><w:txbxContent>${para(anchor ? 'floats' : 'inline')}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>`
    const wp = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
    return `<w:r><w:drawing>${anchor ? `<wp:anchor ${wp} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>3810000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>6350000</wp:posOffset></wp:positionV>${inner}</wp:anchor>` : `<wp:inline ${wp}>${inner}</wp:inline>`}</w:drawing></w:r>`
  }
  const pages = await layout(para('Term here', `${black}<w:ind w:left="720" w:hanging="720"/>`) + `<w:p><w:pPr>${black}</w:pPr><w:r><w:t>text</w:t></w:r>${box(true)}</w:p>` + `<w:p><w:pPr>${black}</w:pPr>${box(false)}</w:p>`)
  const all = texts(pages[0].items)
  const ink = (t: string) => all.find((x) => x.text.startsWith(t))!.fill
  const white = { r: 255, g: 255, b: 255, a: 1 }
  expect(ink('Term')).toEqual(white)
  // the shading starts where the line that hangs out does
  const shade = pages[0].items.find((x) => x.t === 'path' && x.fill?.t === 'color' && x.fill.color.r === 0) as Extract<DrawItem, { t: 'path' }>
  expect(Math.min(...shade.d.flatMap((s) => ('x' in s ? [s.x] : [])))).toBeCloseTo(all.find((x) => x.text.startsWith('Term'))!.x, 3)
  expect(ink('text')).toEqual(white)
  expect(ink('inline')).toEqual(white)
  expect(ink('floats')).toEqual({ r: 0, g: 0, b: 0, a: 1 })
})

test('the paragraphs of one box have one straight edge, where the first line of any of them hangs out to (#319)', async () => {
  const shd = '<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>'
  const side = (s: string) => `<w:${s} w:val="single" w:sz="8" w:space="4" w:color="0000FF"/>`
  const bdr = `<w:pBdr>${['top', 'left', 'bottom', 'right'].map(side).join('')}</w:pBdr>`
  const plain = '<w:ind w:left="720" w:right="720"/>'
  const hung = '<w:ind w:left="720" w:right="720" w:hanging="360"/>'
  /** the sides (px) of the boxes filled, and of the lines down their left, for paragraphs of these properties */
  const edges = async (...pPr: string[]) => {
    const [page] = await layout(pPr.map((x, i) => para(`p${i}`, x)).join(''))
    const paths = page.items.filter((x) => x.t === 'path') as Extract<DrawItem, { t: 'path' }>[]
    const xs = (d: (typeof paths)[number]['d']) => d.flatMap((s) => ('x' in s ? [s.x] : []))
    // (the first is the page)
    const fills = paths.filter((x) => x.fill).slice(1)
    const lefts = paths.filter((x) => x.stroke && new Set(xs(x.d)).size === 1).map((x) => xs(x.d)[0])
    return { left: fills.map((x) => Math.round(Math.min(...xs(x.d)))), right: fills.map((x) => Math.round(Math.max(...xs(x.d)))), lines: [...new Set(lefts.map(Math.round))].length }
  }
  const [l, r] = [96 + 48, 816 - 96 - 48]
  // a callout with a list item in it: before, between and after
  const box = await edges(bdr + shd + plain, bdr + shd + hung, bdr + shd + plain)
  expect(new Set(box.left).size).toBe(1)
  expect(box.left[0]).toBeLessThan(l - 24)
  expect(new Set(box.right).size).toBe(1)
  // (one line down each side)
  expect(box.lines).toBe(2)
  // shading alone
  expect(await edges(shd + plain, shd + hung, shd + plain)).toMatchObject({ left: [l - 24, l - 24, l - 24], right: [r, r, r] })
  // right to left they hang out on the right
  expect(await edges(shd + '<w:bidi/>' + plain, shd + '<w:bidi/>' + hung)).toMatchObject({ left: [l, l], right: [r + 24, r + 24] })
  // of another box, or beside none: each its own
  const other = shd.replace('FFF2CC', 'DDEEFF')
  expect(await edges(shd + plain, other + hung, shd + plain)).toMatchObject({ left: [l, l - 24, l] })
})

test('paragraphs with the same borders are one box: a line between them only when the file asks for one (#324)', async () => {
  const side = (s: string) => `<w:${s} w:val="single" w:sz="16" w:space="6" w:color="0000FF"/>`
  const box = (more = '') => `<w:pBdr>${['top', 'left', 'bottom', 'right'].map(side).join('')}${more}</w:pBdr><w:spacing w:before="0" w:after="240"/>`
  /** where the lines across are, and the texts' baselines, px from the first line */
  const read = async (pPr: string) => {
    const [page] = await layout([para('one', pPr), para('two', pPr), para('behind')].join(''))
    const ys = page.items.flatMap((x) => (x.t === 'path' && x.stroke && x.d.length === 2 && x.d[0].k === 'M' && x.d[1].k === 'L' && x.d[0].y === x.d[1].y ? [x.d[0].y] : []))
    return { ys: ys.map((y) => Math.round(y - ys[0])), text: texts(page.items).map((t) => t.y - ys[0]) }
  }
  const [plain, between] = [await read(box()), await read(box(side('between')))]
  expect(plain.ys).toHaveLength(2)
  expect(between.ys).toHaveLength(3)
  // (its distance of 6 pt above it, 2 pt of line and 6 pt below it)
  expect(between.text[1] - between.text[0] - (plain.text[1] - plain.text[0])).toBeCloseTo((14 * 96) / 72, 3)
  // the 12 pt after the first are above the line between, those after the last behind the box
  const down = (a: { ys: number[]; text: number[] }) => a.text[2] - a.text[1]
  expect(down(between)).toBeCloseTo(down(plain), 3)
  expect(Math.abs(between.ys[2] - between.text[1] - (plain.ys[1] - plain.text[1]))).toBeLessThanOrEqual(1)
  expect(between.ys[1] - between.text[0]).toBeGreaterThan(between.ys[2] - between.text[1] + 14)
})

test('a run that says its color is automatic does not take that of its style (#319)', async () => {
  const styles = '<w:style w:type="paragraph" w:styleId="Dark"><w:name w:val="Dark"/><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="000000"/></w:pPr><w:rPr><w:color w:val="000000"/></w:rPr></w:style>'
  const pages = await layout('<w:p><w:pPr><w:pStyle w:val="Dark"/></w:pPr><w:r><w:rPr><w:color w:val="auto"/></w:rPr><w:t>auto</w:t></w:r><w:r><w:t>styled</w:t></w:r></w:p>', { styles })
  const inks = Object.fromEntries(texts(pages[0].items).map((t) => [t.text, t.fill.r]))
  expect(inks).toEqual({ auto: 255, styled: 0 })
})

describe('a table in text columns', () => {
  const sectPr = sect(12240, 15840, 1440, '<w:cols w:num="2" w:space="720"/>')
  const rows = (a: string[], side: string[], rowPr = '') =>
    tbl(side.map((r, i) => tr(tc(i ? '' : a.map((t) => sized(t)).join(''), i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>') + tc(sized(r)), rowPr)).join(''), [2000, 2000])

  test('a merged cell keeps all its text: the rows it joins stand together', async () => {
    for (const [before, a, side, rowPr] of [
      [0, 80, 40, ''],
      [0, 80, 4, ''],
      [45, 12, 12, ''],
      [45, 12, 12, '<w:cantSplit/>'],
      [45, 3, 3, ''],
    ] as const) {
      const [p, m, s] = [names('p', before), names('a', a), names('row', side)]
      const pages = await layout(p.map((t) => para(t)).join('') + rows(m, s, rowPr), { sectPr })
      expectEachShown(pages, [...p, ...m, ...s])
    }
  })

  test('a plain table, a row taller than a column, and a note in a cell', async () => {
    const p = names('p', 30)
    const tall = names('t', 100)
    const noted = tbl(tr(tc('<w:p><w:r><w:t>cell</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>') + tc(sized('other'))), [2000, 2000])
    const body = p.map((t) => para(t)).join('') + tbl(names('r', 40).map((r) => tr(tc(sized(r)))).join(''), [2000]) + noted + tbl(tr(tc(tall.map((t) => sized(t)).join(''))), [2000])
    const parts: DocxParts = {
      sectPr,
      files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${para('footed')}</w:footnote>`) },
      rels: `<Relationship Id="rN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>`,
    }
    expectEachShown(await layout(body, parts), [...p, ...names('r', 40), 'other', ...tall, 'footed'])
  })
})

test('a merged cell with a note on each line reserves the notes of the lines a page takes, no more', async () => {
  const n = 120
  const a = names('a', n)
  const note = (t: string, i: number) => `<w:p><w:r><w:t>${t}</w:t></w:r><w:r><w:footnoteReference w:id="${i + 1}"/></w:r></w:p>`
  const body = tbl(a.map((_, i) => tr(tc(i ? '' : a.map(note).join(''), i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>') + tc(sized(`row${i}`)))).join(''))
  const parts: DocxParts = {
    files: { 'word/footnotes.xml': wordPart('footnotes', a.map((_, i) => `<w:footnote w:id="${i + 1}">${para(`n${i + 1}`)}</w:footnote>`).join('')) },
    rels: `<Relationship Id="rN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>`,
  }
  const pages = await layout(body, parts)
  // every page but the last is full to within two lines and their notes
  for (const page of pages.slice(0, -1)) {
    const ys = texts(page.items).filter((t) => t.y <= 961).map((t) => t.y).sort((x, y) => x - y)
    expect(Math.max(...ys.slice(1).map((y, i) => y - ys[i]))).toBeLessThan(60)
    expect(ys[ys.length - 1]).toBeGreaterThan(960 - 60)
  }
})

test('a long paragraph with page fields in a cell cut over pages: every word once, whatever its lines on each page', async () => {
  const words = names('w', 900)
  const field = '<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> </w:t></w:r>'
  const text = (t: string) => `<w:r><w:t xml:space="preserve">${t} </w:t></w:r>`
  const body = tbl(tr(tc(`<w:p>${words.map((w, i) => text(w) + (i < 60 && !(i % 3) ? field : '')).join('')}</w:p>`)), [4000])
  const pages = await layout(body, { sectPr: sect(12240, 15840, 1440, '<w:pgNumType w:fmt="lowerRoman"/>') })
  expect(pages.length).toBeGreaterThan(3)
  const seen = pages.flatMap((p) => texts(p.items).flatMap((t) => t.text.split(/\s+/))).filter((w) => /^w\d+$/.test(w))
  expect(seen).toEqual(words)
})

test('the mark behind a page break takes no line in the body, and keeps it in a table cell (#671)', async () => {
  const br = '<w:r><w:br w:type="page"/></w:r>'
  const y = (pages: Page[], word: string) => pages.flatMap((p) => texts(p.items)).find((t) => t.text === word)!.y
  const body = await layout(`${para('one')}<w:p>${br}</w:p>${para('two')}`)
  expect(y(body, 'two')).toBeCloseTo(y(body, 'one'), 1)
  const cell = await layout(tbl(tr(tc(`<w:p><w:r><w:t>one</w:t></w:r>${br}</w:p>${para('two')}`))))
  const plain = await layout(tbl(tr(tc(para('one') + para('two')))))
  expect(y(cell, 'two') - y(cell, 'one')).toBeCloseTo(2 * (y(plain, 'two') - y(plain, 'one')), 1)
})

describe('a picture wider than its table cell (#777)', () => {
  const parts: DocxParts = { files: { 'word/media/a.png': TINY_PNG }, rels: `<Relationship Id="rImg" Type="${R}/image" Target="media/a.png"/>`, types: '<Default Extension="png" ContentType="image/png"/>' }
  const pic = (pt: number) => `<w:r><w:drawing><wp:inline><wp:extent cx="${pt * 12700}" cy="457200"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  // two cells 100 pt wide, margins 5.4 pt
  const two = (first: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${first}</w:tc><w:tc><w:tcPr/>${para('1,250')}</w:tc></w:tr></w:tbl>${para('')}`
  const found = async (body: string) => {
    const [page] = await layout(body, parts)
    const group = page.items.find((i): i is Extract<DrawItem, { t: 'group' }> => i.t === 'group' && i.items.some((x) => x.t === 'image'))
    const image = (group?.items ?? page.items).find((i): i is Extract<DrawItem, { t: 'image' }> => i.t === 'image')!
    return { group, image }
  }
  const clipped = (g: Extract<DrawItem, { t: 'group' }>) => {
    const xs = (g.clip as { x?: number }[]).flatMap((s) => (s.x === undefined ? [] : [s.x]))
    return Math.max(...xs) - Math.min(...xs)
  }

  test('is cut at the inner edge of the cell, and keeps its size', async () => {
    const { group, image } = await found(two(`<w:p>${pic(255)}</w:p>`))
    expect(image.w).toBeCloseTo(255 * (96 / 72), 0)
    expect(clipped(group!)).toBeCloseTo((100 - 10.8) * (96 / 72), 1)
  })

  test('the indents of its paragraph are not its room; one that fits is not cut', async () => {
    const { group } = await found(two(`<w:p><w:pPr><w:ind w:left="200" w:right="200"/></w:pPr>${pic(255)}</w:p>`))
    expect(clipped(group!)).toBeCloseTo((100 - 10.8 - 20) * (96 / 72), 1)
    expect((await found(two(`<w:p>${pic(80)}</w:p>`))).group).toBeUndefined()
    expect((await found(`<w:p>${pic(700)}</w:p>`)).group).toBeUndefined()
  })
})
