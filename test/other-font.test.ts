/**
 * Characters the font of a text does not have (#1630): set in another of the declared files that has them, in the PDFs
 * of documents, sheets and slides. The fonts are boxes one em wide, for just the characters a test names.
 */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { FontSource } from '../src/core/fonts'
import { otherFonts, undrawn } from '../src/core/draw/otherfont'
import { layoutParagraphs } from '../src/core/draw/text'
import type { DrawItem } from '../src/core/draw/types'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { buildFont, layoutTable, singleSubst, type FontSpec } from './font-tables'

const file = (family: string, chars: string, over: Partial<FontSpec> = {}): FontSource => {
  const all = [...chars]
  return { family, src: buildFont({ family, advances: [1000, ...all.map(() => 1000)], chars: all.map((c, i) => [c.codePointAt(0)!, i + 1]), cmap12: true, ...over }) }
}

/** the parts of `text` (in the font list `font`) with the family each is set in; its own font as '' */
async function parts(sources: FontSource[], text: string, font = '"Own", sans-serif', look = {}): Promise<[string, string][]> {
  const book = new FontBook(sources)
  const m = await book.measure({ text, font, size: 10 })
  const got = (await otherFonts(book, m, text, font, look)) ?? [{ from: 0, to: text.length, font }]
  return got.map((p) => [text.slice(p.from, p.to), p.font === font ? '' : p.font.slice(1, p.font.indexOf('"', 1)).toLowerCase()])
}

describe('which font', () => {
  test('the letters the text\'s font has stay in it; the missing ones of a word go to one font that has them all', async () => {
    const own = file('Own', 'ab ')
    expect(await parts([own, file('One', 'ก'), file('Two', 'กข')], 'ab กข aกbข')).toEqual([['ab ', ''], ['กข', 'two'], [' a', ''], ['ก', 'two'], ['b', ''], ['ข', 'two']])
    // where no font has all of them, those side by side; else each goes to the first that has it, and what none has stays
    expect(await parts([own, file('One', 'ก'), file('Two', 'ข')], 'กขค')).toEqual([['ก', 'one'], ['ข', 'two'], ['ค', '']])
    expect(await parts([own, file('One', 'ก'), file('Two', 'กข')], 'กขaค')).toEqual([['กข', 'two'], ['aค', '']])
    expect(await parts([own, file('One', 'xy')], 'a ก')).toEqual([['a ก', '']])
  })

  test('the font Word takes comes first, by the kind of the text\'s font; a font of signs comes last', async () => {
    const all = [file('Own', 'a'), file('Wingdings', 'กЖ'), file('Other', 'กЖ'), file('Angsana New', 'ก'), file('Leelawadee UI', 'ก'), file('Cambria', 'Ж'), file('Calibri', 'Ж')]
    expect(await parts(all, 'กЖ', '"Own", serif')).toEqual([['กЖ', 'other']])
    expect(await parts(all, 'ก Ж', '"Own", serif')).toEqual([['ก', 'angsana new'], [' ', ''], ['Ж', 'cambria']])
    expect(await parts(all, 'ก Ж', '"Own", sans-serif')).toEqual([['ก', 'leelawadee ui'], [' ', ''], ['Ж', 'calibri']])
    expect(await parts(all.slice(0, 3), 'ก')).toEqual([['ก', 'other']])
    expect(await parts(all.slice(0, 2), 'ก')).toEqual([['ก', 'wingdings']])
  })

  test('what is drawn as one is not taken apart: marks, joined emoji, skin tones, flags', async () => {
    const own = file('Own', 'eกv\u0301')
    // (the letter is in the text's font, its mark is not)
    expect(await parts([own, file('Two', 'ก\u0e49')], 'eก\u0e49')).toEqual([['e', ''], ['ก\u0e49', 'two']])
    // typed apart, set as the one character fonts have for it; but a sign that Unicode takes for another is itself
    expect(await parts([own, file('Two', 'ế')], 'e' + 'ế'.normalize('NFD'))).toEqual([['e', ''], ['ế'.normalize('NFD'), 'two']])
    expect(await parts([own, file('Two', 'Å')], 'e\u212b')).toEqual([['e\u212b', '']])
    const family = '\u{1f469}\u200d\u{1f467}'
    expect(await parts([own, file('One', '\u{1f469}'), file('Two', '\u{1f467}\u{1f469}')], `${family}Ж`)).toEqual([[family, 'two'], ['Ж', '']])
    const hand = '\u{1f44b}\u{1f3fd}'
    expect(await parts([own, file('One', '\u{1f44b}'), file('Two', hand)], `${hand}Ж`)).toEqual([[hand, 'two'], ['Ж', '']])
    const [f, r, d, e] = ['\u{1f1eb}', '\u{1f1f7}', '\u{1f1e9}', '\u{1f1ea}']
    expect(await parts([own, file('One', f + r + d), file('Two', d + e)], f + r + d + e)).toEqual([[f + r, 'one'], [d + e, 'two']])
  })

  test('a font that has only an empty glyph for a sign (its picture is in another table) is passed over', async () => {
    const own = file('Own', 'a')
    const empty = file('Pictures', '☺', { advances: [1000, 50] })
    expect(await parts([own, empty, file('Two', '☺')], 'a☺')).toEqual([['a', ''], ['☺', 'two']])
    expect(await parts([own, empty], 'a☺')).toEqual([['a☺', '']])
    // (PostScript outlines are not asked)
    expect(await parts([own, file('Two', '☺', { cff: true })], 'a☺')).toEqual([['a', ''], ['☺', 'two']])
  })

  test('not looked for: codes of a symbol font, spaces, characters that are not drawn, a hyphen the built-in font has', async () => {
    const all = [file('Own', 'a'), file('Two', '\uf0b7 \u2009\u200b\u200e\u2011')]
    const text = 'a \uf0b7\u2009\u200b\u200ea\u2011a'
    expect(await parts(all, text)).toEqual([[text, '']])
  })

  test('text in a font of no file: the built-in font keeps what it has; a word with letters it has not goes whole', async () => {
    const all = [file('Other', 'Tiếng Việt☺'), file('Calibri', 'Tiếng Việt')]
    expect(await parts(all, 'plain é ☺')).toEqual([['plain é ', ''], ['☺', 'other']])
    expect(await parts(all, 'Tiếng Việt')).toEqual([['Tiếng Việt', 'calibri']])
    // (a font has the word but not the ones around it)
    expect(await parts(all, 'x Việt x')).toEqual([['x ', ''], ['Việt', 'calibri'], [' x', '']])
  })

  test('files of the look asked for are searched; a file declared for other characters is not fetched', async () => {
    const asked: string[] = []
    const at = (name: string, chars: string, over: Partial<FontSource>) => ({ ...file(name, chars), src: name, ...over })
    const files = [at('Own', 'a', {}), at('Latin', 'b☺', { unicodeRange: 'U+0-7F' }), at('Two', 'b', { weight: 400 }), at('Two', '☺', { weight: 700 }), at('Late', '☺', {})]
    const bytes = new Map([['Own', 'a'], ['Latin', 'b☺'], ['Two', 'a☺'], ['Late', '☺']].map(([n, c]) => [n, file(n, c).src as Uint8Array]))
    const book = new FontBook(files, { fetch: async (url) => (asked.push(url), bytes.get(url)!) })
    const m = await book.measure({ text: '☺', font: '"Own"', size: 10 })
    expect((await otherFonts(book, m, '☺', '"Own"', { bold: true }))?.[0].font).toBe('"two", "Own"')
    expect(asked).toEqual(['Own', 'Two'])
    // the bold file has it, the regular one has not
    const looks = [file('Own', 'a'), { ...file('Two', 'b'), weight: 400 }, { ...file('Two', '☺'), weight: 700 }]
    expect(await parts(looks, '☺', '"Own"', { bold: true })).toEqual([['☺', 'two']])
    expect(await parts(looks, '☺', '"Own"')).toEqual([['☺', '']])
  })

  test('a character no font has is looked for once, not again in each word it is in', async () => {
    const book = new FontBook([file('Own', 'abc ')])
    let asked = 0
    const drawing = book.drawing.bind(book)
    book.drawing = (...a) => (asked++, drawing(...a))
    const lay = async (text: string) => otherFonts(book, await book.measure({ text, font: '"Own"', size: 10 }), text, '"Own"', {})
    await lay('☺')
    await lay('☺☻')
    await lay('☻☺ ☺☻☺')
    expect(asked).toBe(2)
  })

  test('the characters drawn as question marks', () => {
    expect(undrawn('aé ‑?☺ก\u200b\uf0b7')).toEqual(['☺', 'ก'])
    expect(undrawn('e\u0301')).toEqual([])
    expect(undrawn('\u2000\u2003\u200a\u202f\u205f\u3000')).toEqual([])
    expect(undrawn('\u212b')).toEqual(['\u212b'])
  })
})

/** beh with its initial form (glyph 2), and no peh, which joins it from another file */
const JOINING = [file('Own', 'ب', { advances: [1000, 1000, 1000], gsub: layoutTable(false, [['init', [0]]], [{ type: 1, subtables: [singleSubst([[1, 2]])] }], ['arab']) }), file('Two', 'پ')]

type Text = Extract<DrawItem, { t: 'text' }>
const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
const nameOf = (t: Text) => (typeof t.font === 'string' ? t.font : 'names' in t.font ? t.font.names.family : 'platform')

describe('in the PDF of a document', () => {
  const draw = async (runs: string, sources: FontSource[]) => {
    const blob = await bareDocx(runs.split('|').map((r) => `<w:p>${r}</w:p>`).join(''), { rPrDefault: '<w:rFonts w:ascii="Own" w:hAnsi="Own" w:cs="Own"/><w:sz w:val="24"/>' })
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
    const warnings: string[] = []
    const pages = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook(sources), part: async () => null, onWarning: (w) => warnings.push(w) })
    return { items: texts(pages[0].items), warnings }
  }
  const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`

  test('each part in its font, side by side, the text whole; no warning', async () => {
    const { items, warnings } = await draw(r('ab☺b'), [file('Own', 'ab'), file('Two', '☺', { advances: [1000, 2000] })])
    expect(items.map((t) => [t.text, nameOf(t), t.x])).toEqual([['ab', 'Own', 96], ['☺', 'Two', 128], ['b', 'Own', 160]])
    expect(items.every((t) => !t.glyphs.includes(0))).toBe(true)
    expect(warnings).toEqual([])
  })

  test('bold and italic are kept, drawn where the font has no such file; capitals too', async () => {
    const own = file('Own', 'AÉ')
    const [t] = (await draw(r('é', '<w:b/><w:i/><w:caps/>'), [file('Own', 'A'), file('Two', 'É')])).items
    const [plain] = (await draw(r('é', '<w:b/><w:i/><w:caps/>'), [own])).items
    expect([t.text, nameOf(t)]).toEqual(['É', 'Two'])
    expect(t.synthetic).toEqual({ bold: true, italic: true })
    expect(plain.synthetic).toEqual(t.synthetic)
    // (the bold file is asked, not the regular one)
    const files = [file('Own', 'A'), { ...file('Two', 'b'), weight: 400 }, { ...file('Two', '☺'), weight: 700 }, file('Three', '☺')]
    expect((await draw(r('☺', '<w:b/>'), files)).items.map(nameOf)).toEqual(['Two'])
    expect((await draw(r('☺'), files)).items.map(nameOf)).toEqual(['Three'])
  })

  test('a letter joins the one beside it that is in another font', async () => {
    const { items } = await draw(r('بپ', '<w:rtl/>'), JOINING)
    expect(items.map((t) => [t.text, nameOf(t), t.glyphs]).sort()).toEqual([['ب', 'Own', [2]], ['پ', 'Two', [1]]])
  })

  test('a space that the font does not have is as wide as in Word, drawn as nothing and not warned of', async () => {
    const wide: [string, number][] = [['\u2000', 8], ['\u2001', 16], ['\u2002', 8.9], ['\u2003', 16], ['\u2004', 5.33], ['\u2005', 4], ['\u2006', 2.67], ['\u2007', 8.9], ['\u2008', 4.45], ['\u2009', 3.2], ['\u200a', 1.33], ['\u202f', 3.2], ['\u205f', 3.55], ['\u3000', 16]]
    for (const [space, px] of wide) {
      const { items, warnings } = await draw(r(`a${space}b`), [file('Own', 'ab')])
      const [a, b] = ['a', 'b'].map((t) => items.find((i) => i.text === t)!)
      expect([space, Math.round((b.x - a.x - 16) * 100) / 100, warnings]).toEqual([space, px, []])
      // (in text of no file, where the built-in font sets all of it)
      const bare = (await draw(r(`a${space}b`), [])).items
      expect([space, bare.flatMap((t) => t.glyphs).includes(0x3f)]).toEqual([space, false])
    }
  })

  test('a warning names the characters that are drawn as question marks, and no others', async () => {
    const sources = [file('Own', 'ab'), file('Two', '☺')]
    const { warnings } = await draw(`${r('a☺☻b')}|${r('☻ก')}`, sources)
    expect(warnings).toEqual(['No font file has the characters ☻ ก: a question mark stands for each'])
    // text in a font without a file: that font is named, once, beside them
    const named = await draw(`${r('no file')}|${r('ก')}`, [])
    expect(named.warnings.length).toBe(2)
    expect(named.warnings[0]).toStartWith('No font file serves the text set in')
    const many = Array.from({ length: 23 }, (_, i) => String.fromCodePoint(0x5d0 + i)).join('')
    expect((await draw(r(many), sources)).warnings[0]).toEndWith(' and 3 more: a question mark stands for each')
  })
})

describe('in the text of sheets and slides', () => {
  const lay = (text: string, sources: FontSource[], book = new FontBook(sources)) => {
    const missing: string[] = []
    const style = { font: '"Own"', size: 10, color: { r: 0, g: 0, b: 0, a: 1 } }
    return layoutParagraphs(book, [{ runs: [{ text: `${text}\na`, style }], align: 'left', marL: 0, indent: 0, before: 0, after: 0, emptySize: 10 }], 500, { onMissing: (f) => missing.push(f) }).then((out) => ({ items: texts(out.items), height: out.height, missing }))
  }

  test('each part in its font; the lines as high as the text\'s own font makes them', async () => {
    const own = file('Own', 'ab')
    const tall = file('Two', '☺', { hhea: [2000, -900, 0], typo: [2000, -900, 0], win: [2000, 900] })
    const out = await lay('b☺', [own, tall])
    expect(out.items.map((t) => [t.text, nameOf(t), t.x])).toEqual([['b', 'Own', 0], ['☺', 'Two', 10], ['a', 'Own', 0]])
    expect(out.height).toBe((await lay('bb', [own])).height)
    expect(out.missing).toEqual([])
  })

  test('a space that the font does not have is as wide as in Word', async () => {
    expect((await lay('a\u3000b\u2009b', [file('Own', 'ab')])).items.filter((t) => t.text.trim()).map((t) => [t.text, t.x])).toEqual([['a', 0], ['b', 20], ['b', 32], ['a', 0]])
  })

  test('a letter joins the one beside it that is in another font', async () => {
    const { items } = await lay('بپ', JOINING)
    expect(items.map((t) => [t.text, nameOf(t), t.glyphs]).filter(([, f]) => f !== 'Helvetica').sort()).toEqual([['ب', 'Own', [2]], ['پ', 'Two', [1]]])
  })

  test('not where the platform draws what no file has: it finds a font by itself', async () => {
    const measure = (t: { text: string }) => Promise.resolve({ clusters: [...t.text].map((_, i) => i), advances: [...t.text].map(() => 10), ascent: 8, descent: 2 })
    const out = await lay('b☺', [], new FontBook([file('Own', 'ab'), file('Two', '☺')]).forPlatform(measure))
    expect(out.items.map(nameOf)).toEqual(['Own', 'platform', 'Own'])
  })
})
