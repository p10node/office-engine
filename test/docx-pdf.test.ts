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
import { bareDocx, para, table, wordPart, type DocxParts } from './docx-builder'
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

  test('runs of other styles in one word are not broken apart; a hyphen is a break', async () => {
    const { text } = await broken(p0([run('xx ab'), { ...run('cd'), s: { font: '"Test Em"', sz: 12, b: true } }, run(' well-known')]), 112)
    expect(text).toEqual(['xx abcd ', 'well-', 'known'])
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

  test('a hanging indent is a tab stop: the text after a list marker starts where the next lines do', async () => {
    const [page] = await layout(para('1.\tItem text that is long enough to go on', '<w:ind w:left="1440" w:hanging="720"/>'), { sectPr: sect(6480, 15840, 1440) })
    const ls = lines(page)
    const item = texts(page.items).find((t) => t.text.startsWith('Item'))!
    expect(ls[0].x).toBe(96 + 48)
    expect(item.x).toBe(96 + 96)
    expect(ls[1].x).toBe(96 + 96)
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

  test('spacing before and after add up between paragraphs; contextual spacing drops it between paragraphs of one style', async () => {
    const [page] = await layout(para('a', '<w:spacing w:after="240"/>') + para('b', '<w:spacing w:before="120"/>'))
    const ls = lines(page)
    expect(ls[1].y - ls[0].y).toBeCloseTo(16 + 16 + 8)
    const styles = '<w:style w:type="paragraph" w:styleId="L"><w:name w:val="L"/><w:pPr><w:spacing w:after="240"/><w:contextualSpacing/></w:pPr></w:style>'
    const [p2] = await layout(para('a', '<w:pStyle w:val="L"/>') + para('b', '<w:pStyle w:val="L"/>'), { styles })
    const l2 = lines(p2)
    expect(l2[1].y - l2[0].y).toBeCloseTo(16)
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
    const pages = await layout(many(50) + table(rows, { header: 2 }))
    expect(pages.length).toBe(2)
    const cells = pages.map((p) => texts(p.items).map((t) => t.text).filter((t) => !/^p\d+$/.test(t)))
    expect(cells).toEqual([['H0', 'H1', 'r0', 'r1'], ['H0', 'H1', 'r2', 'r3', 'r4']])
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
    const path = g.items[0] as Extract<DrawItem, { t: 'path' }>
    expect(path.fill).toEqual({ t: 'color', color: { r: 0, g: 255, b: 0, a: 1 } })
    expect(path.stroke?.width).toBeCloseTo((2 * 96) / 72)
    expect(path.d.filter((s) => s.k === 'C').length).toBe(4)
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
