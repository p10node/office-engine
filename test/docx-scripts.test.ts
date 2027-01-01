/** The fonts, sizes, bold and italic a run has for East Asian text and for complex scripts (#327) */
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { everyScript, scriptParts, wholeLook } from '../src/core/docx/scripts'
import type { Paragraph, RunStyle } from '../src/core/docx/types'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { docxFonts } from '../src/core/fonts'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'
import { buildFont } from './font-tables'

/** a font of boxes, each one em wide, for exactly these characters */
const boxes = (chars: string) => buildFont({ advances: [1000, ...[...chars].map(() => 1000)], chars: [...chars].map((c, i) => [c.codePointAt(0)!, i + 1] as [number, number]) })
const LATIN = ' abcdefghijklmnopqrstuvwxyz0123456789“”'
const files = { Latin: boxes(LATIN), Chinese: boxes(`${LATIN}中文字`), Hebrew: boxes(`${LATIN}שלום`), Other: boxes('中文字שלום') }
const RPR = '<w:rFonts w:ascii="Latin" w:hAnsi="Latin"/><w:sz w:val="24"/>'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function open(body: string, parts: DocxParts = {}) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: RPR, ...parts }))))
  return readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
}
/** the text of the first page: what is set in one font and size, the font's name, and the size in px */
async function drawn(body: string, parts: DocxParts = {}, names: (keyof typeof files)[] = ['Latin', 'Chinese', 'Hebrew', 'Other']) {
  const fonts = new FontBook(names.map((family) => ({ family, src: files[family] })))
  const [page] = await docxPages(await open(body, parts), { fonts, part: async () => null })
  const faces = new Map<unknown, string>()
  for (const family of names) faces.set((await fonts.measure({ text: family === 'Other' ? '中' : 'a', font: `"${family}"`, size: 1 })).pieces[0].font, family)
  return page.items.filter((x): x is Extract<DrawItem, { t: 'text' }> => x.t === 'text').map((t) => [t.text, faces.get(t.font) ?? 'none', Math.round(t.size * 0.75)])
}
const run = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const FONTS = '<w:rFonts w:ascii="Latin" w:hAnsi="Latin" w:eastAsia="Chinese" w:cs="Hebrew"/>'

describe('in the PDF', () => {
  test('each character in the font of its script, and complex scripts in their size', async () => {
    expect(await drawn(p(run('ab 中文 cd', FONTS)))).toEqual([['ab ', 'Latin', 12], ['中文', 'Chinese', 12], [' cd', 'Latin', 12]])
    expect(await drawn(p(run('שלום', `${FONTS}<w:sz w:val="20"/><w:szCs w:val="56"/>`)))).toEqual([['שלום', 'Hebrew', 28]])
    // (a run marked as right-to-left has them for all of its text)
    expect(await drawn(p(run('abc', `${FONTS}<w:sz w:val="20"/><w:szCs w:val="56"/><w:rtl/>`)))).toEqual([['abc', 'Hebrew', 28]])
  })

  test('a font no file serves: the one of the Latin text, then none, as before', async () => {
    expect(await drawn(p(run('中', '<w:rFonts w:ascii="Other" w:eastAsia="Missing"/>')))).toEqual([['中', 'Other', 12]])
  })

  test('what an element leaves out is that of the style: a font for one script is none for the others', async () => {
    const styles = '<w:style w:type="character" w:styleId="S"><w:name w:val="S"/><w:rPr><w:rFonts w:ascii="Latin" w:hAnsi="Latin" w:eastAsia="Chinese"/></w:rPr></w:style>'
    expect(await drawn(p(run('ab中', '<w:rStyle w:val="S"/><w:rFonts w:cs="Hebrew"/>')), { styles })).toEqual([['ab', 'Latin', 12], ['中', 'Chinese', 12]])
    expect(await drawn(p(run('ab中', '<w:rFonts w:eastAsia="Chinese"/>')))).toEqual([['ab', 'Latin', 12], ['中', 'Chinese', 12]])
  })

  test('the fonts of the theme, by the language of the document where it lists them', async () => {
    const theme = (ea: string) => ({
      files: { 'word/theme/theme1.xml': `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="x"><a:majorFont><a:latin typeface="Latin"/></a:majorFont><a:minorFont><a:latin typeface="Latin"/><a:ea typeface="${ea}"/><a:cs typeface=""/><a:font script="Jpan" typeface="Nope"/><a:font script="Hans" typeface="Chinese"/><a:font script="Hebr" typeface="Hebrew"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>` },
      rels: `<Relationship Id="rT" Type="${R}/theme" Target="theme/theme1.xml"/>`,
      settings: '<w:themeFontLang w:val="en-US" w:eastAsia="zh-CN" w:bidi="he-IL"/>',
    })
    const body = p(run('a中ש', '<w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>'))
    expect(await drawn(body, theme(''))).toEqual([['a', 'Latin', 12], ['中', 'Chinese', 12], ['ש', 'Hebrew', 12]])
    expect((await drawn(body, theme('Other')))[1]).toEqual(['中', 'Other', 12])
  })

  test('a list number of another script', async () => {
    const parts: DocxParts = {
      files: { 'word/numbering.xml': wordPart('numbering', `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="中%1"/><w:rPr>${FONTS}</w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`) },
      rels: `<Relationship Id="rN" Type="${R}/numbering" Target="numbering.xml"/>`,
      types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
    }
    expect((await drawn(`<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run('a')}</w:p>`, parts)).slice(0, 2)).toEqual([['中', 'Chinese', 12], ['1', 'Latin', 12]])
  })
})

describe('the parts of a run', () => {
  const s: RunStyle = { font: '"L", serif', fontEa: '"E", sans-serif', fontCs: '"C", sans-serif', sz: 10, szCs: 20, b: true, bCs: false }
  const parts = (text: string, look = s) => scriptParts(text, look)?.map((x) => [text.slice(x.from, x.to), x.s.font, x.s.sz, x.s.b])

  test('none for plain text, and for a run that says nothing of other scripts', () => {
    expect(scriptParts('plain “text”', s)).toBeUndefined()
    expect(scriptParts('中文 שלום', { font: '"L", serif', sz: 10, b: true })).toBeUndefined()
    // (the same font for both: nothing looks different)
    expect(scriptParts('中文', { font: '"L", serif', fontEa: '"L", serif' })).toBeUndefined()
  })

  test('marks and spaces stay with the character before them, a letter outside the basic plane is whole; a space between East Asian words is the Latin font’s', () => {
    expect(parts('a\u0301中\u3000𠀀b')).toEqual([['a\u0301', '"L", serif', 10, true], ['中\u3000𠀀', '"E", "L", sans-serif', 10, true], ['b', '"L", serif', 10, true]])
    expect(parts('中 𠀀')).toEqual([['中', '"E", "L", sans-serif', 10, true], [' ', '"L", serif', 10, true], ['𠀀', '"E", "L", sans-serif', 10, true]])
    expect(parts('שלום עולם abc')).toEqual([['שלום עולם ', '"C", "L", sans-serif', 20, false], ['abc', '"L", serif', 10, true]])
  })

  test('signs of both are East Asian in a run that says so', () => {
    expect(parts('“中”')).toEqual([['“', '"L", serif', 10, true], ['中', '"E", "L", sans-serif', 10, true], ['”', '"L", serif', 10, true]])
    expect(parts('“中”', { ...s, hintEa: true })).toEqual([['“中”', '"E", "L", sans-serif', 10, true]])
  })

  test('every part of random text is there once, in order', () => {
    const pool = ['a', '1', ' ', '\t', '\u0301', '“', '中', '。', '𠀀', 'ש', 'ب', '\u05b0', '\u200f', 'ก', '한', '😀', '\n']
    let seed = 7
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let i = 0; i < 2000; i++) {
      const text = Array.from({ length: 1 + rnd(12) }, () => pool[rnd(pool.length)]).join('')
      const got = scriptParts(text, { ...s, ...(rnd(2) ? { hintEa: true } : {}), ...(rnd(5) ? {} : { rtl: true }) })
      if (!got) continue
      expect(got.map((x) => text.slice(x.from, x.to)).join('')).toBe(text)
      expect(got.every((x, k) => x.to > x.from && x.from === (k ? got[k - 1].to : 0))).toBe(true)
    }
  })

  test('a run of a complex script: its look, and what is set by hand is set for all scripts', () => {
    expect(wholeLook({ ...s, rtl: true })).toMatchObject({ sz: 20, b: false })
    expect(wholeLook(s)).toBe(s)
    expect(everyScript({ sz: 12, b: true })).toEqual({ sz: 12, szCs: 12, b: true, bCs: true })
    expect(everyScript({ color: '#ff0000' })).toEqual({ color: '#ff0000' })
  })
})

test('the fonts a page asks for: those of the scripts its text has', async () => {
  const { blocks } = await open(p(run('a中', FONTS)) + p(run('a', FONTS)))
  expect([...docxFonts([blocks[1]])].join()).not.toContain('Chinese')
  expect([...docxFonts(blocks)].join()).toContain('"Chinese"')
  expect([...docxFonts(blocks)].join()).not.toContain('Hebrew')
  expect((blocks[0] as Paragraph).runs).toHaveLength(1)
})

test('the guide text over a ruby: each letter in the font of its script, in its own size, and those fonts are asked for (#326)', async () => {
  const ruby = (guide: string, rPr = '') => `<w:r><w:rPr>${FONTS}${rPr}</w:rPr><w:ruby><w:rubyPr><w:hps w:val="12"/></w:rubyPr><w:rt><w:r><w:t>${guide}</w:t></w:r></w:rt><w:rubyBase>${run('ab', FONTS)}</w:rubyBase></w:ruby></w:r>`
  expect(await drawn(p(ruby('c中')))).toEqual([['ab', 'Latin', 12], ['c', 'Latin', 6], ['中', 'Chinese', 6]])
  expect(await drawn(p(ruby('שלום', '<w:szCs w:val="56"/>')))).toEqual([['ab', 'Latin', 12], ['שלום', 'Hebrew', 6]])
  const { blocks } = await open(p(ruby('中')))
  expect([...docxFonts(blocks)].join()).toContain('"Chinese"')
})
