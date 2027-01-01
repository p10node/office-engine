// OpenDocument lists: numbering that goes on, the numbers items and levels start at, and the kinds of number.
import { describe, expect, test } from 'bun:test'
import { convertFlatOdf, convertOdfZip } from '../src/core/legacy'
import { autoNumType, NUM_FORMAT, numFmt } from '../src/core/legacy/odf/number-kinds'
import { formatNumber } from '../src/core/docx/numbering'
import type { SlideModel } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { odtFile } from './odt-builder'

const NS = ['office:office', 'style:style', 'text:text', 'draw:drawing', 'svg:svg-compatible', 'fo:xsl-fo-compatible', 'presentation:presentation']
  .map((n) => `xmlns:${n.split(':')[0]}="urn:oasis:names:tc:opendocument:xmlns:${n.split(':')[1]}:1.0"`)
  .join(' ')

const level = (n: number, format: string, more = '') =>
  `<text:list-level-style-number text:level="${n}" style:num-format="${format}" style:num-suffix="." ${more}><style:list-level-properties text:space-before="${n}cm" text:min-label-width="1cm"/></text:list-level-style-number>`
const listStyle = (name: string, levels: string) => `<text:list-style style:name="${name}">${levels}</text:list-style>`
const L1 = listStyle('L1', level(1, '1') + level(2, 'a'))

/** a flat presentation with one text box */
const fodp = (box: string, styles = L1) =>
  `<?xml version="1.0"?><office:document ${NS} office:mimetype="application/vnd.oasis.opendocument.presentation"><office:automatic-styles>${styles}</office:automatic-styles>` +
  `<office:body><office:presentation><draw:page><draw:frame svg:x="1cm" svg:y="1cm" svg:width="20cm" svg:height="15cm"><draw:text-box>${box}</draw:text-box></draw:frame></draw:page></office:presentation></office:body></office:document>`

const item = (text: string, attrs = '', after = '') => `<text:list-item${attrs}><text:p>${text}</text:p>${after}</text:list-item>`
const list = (items: string, attrs = '') => `<text:list text:style-name="L1"${attrs}>${items}</text:list>`
const goesOn = ' text:continue-numbering="true"'

/** each paragraph of the slide: its number and its text */
async function shown(src: string) {
  const engine = new Engine(() => {})
  await engine.open(new Blob([src]), { name: 'a.fodp' })
  const slide = (await engine.call('pptx.slide', [0])) as SlideModel
  return slide.els
    .flatMap((e) => (e.t === 'shape' ? (e.text?.paras ?? []) : []))
    .map((p) => `${p.bullet?.text ?? ''} ${p.runs.map((r) => r.text).join('')}`.trim())
}

describe('odp: numbering goes on (#1266)', () => {
  test('after a note and after an empty line', async () => {
    expect(await shown(fodp(list(item('one')) + '<text:p>note</text:p>' + list(item('two'), goesOn) + '<text:p/>' + list(item('three'), goesOn)))).toEqual(['1. one', 'note', '2. two', '', '3. three'])
  })

  test('a list that does not say it goes on starts again', async () => {
    expect(await shown(fodp(list(item('one') + item('two')) + '<text:p>note</text:p>' + list(item('again'))))).toEqual(['1. one', '2. two', 'note', '1. again'])
  })

  test('continue-list names the list it goes on from', async () => {
    const box = list(item('one'), ' xml:id="a"') + '<text:p>x</text:p>' + list(item('other'), ' xml:id="b"') + '<text:p>y</text:p>' + list(item('two'), ' text:continue-list="a"')
    expect(await shown(fodp(box))).toEqual(['1. one', 'x', '1. other', 'y', '2. two'])
  })

  test('the start of a level, of an item, and a header', async () => {
    const styles = listStyle('L1', level(1, '1', 'text:start-value="4"'))
    const box = list(`<text:list-header><text:p>head</text:p></text:list-header>` + item('four') + item('ten', ' text:start-value="10"') + item('eleven'))
    expect(await shown(fodp(box, styles))).toEqual(['head', '4. four', '10. ten', '11. eleven'])
  })

  test('a level goes on after a deeper one; the deeper one starts again', async () => {
    const sub = (t: string) => list(item(t))
    const box = list(item('one', '', sub('a')) + item('two', '', sub('again'))) + '<text:p>note</text:p>' + list(item('three'), goesOn)
    expect(await shown(fodp(box))).toEqual(['1. one', 'a. a', '2. two', 'a. again', 'note', '3. three'])
  })

  test('an empty item has no number and is not counted', async () => {
    expect(await shown(fodp(list(item('one') + '<text:list-item><text:p/></text:list-item>' + item('two'))))).toEqual(['1. one', '', '2. two'])
  })
})

describe('the kinds of number (#1390)', () => {
  // what LibreOffice writes, the first two numbers drawn in a slide
  for (const [format, one, two] of [
    ['①, ②, ③, ...', '①.', '②.'],
    ['１, ２, ３, ...', '１.', '２.'],
    ['一, 二, 三, ...', '一.', '二.'],
    ['ก, ข, ค, ...', 'ก.', 'ข.'],
    ['А, Б, .., Аа, Аб, ... (ru)', '1.', '2.'],
    ['a kind nobody knows', '1.', '2.'],
  ]) {
    test(`${format} is numbered`, async () => {
      const got = await shown(fodp(list(item('x') + item('y')), listStyle('L1', level(1, format))))
      // (circled numbers have no punctuation in DrawingML)
      expect(got.map((s) => s.split(' ')[0].replace(/[.．]/, ''))).toEqual([one, two].map((s) => s.replace(/[.．]/, '')))
    })
  }

  test('prefix and suffix', () => {
    expect(autoNumType('a kind nobody knows', '(', ')')).toBe('arabicParenBoth')
    expect(autoNumType('א, ב, ג, ...', '', '-')).toBe('hebrew2Minus')
    expect(autoNumType('一, 二, 三, ... (ko)', '', '.')).toBe('ea1JpnKorPeriod')
    expect(autoNumType('1', '', '')).toBe('arabicPlain')
  })

  test('w:numFmt, and back to the same kind', () => {
    for (const [format, word] of [
      ['①, ②, ③, ...', 'decimalEnclosedCircle'],
      ['ア, イ, ウ, ...', 'aiueoFullWidth'],
      ['ｱ, ｲ, ｳ, ...', 'aiueo'],
      ['일, 이, 삼, ...', 'koreanCounting'],
      ['일, 이, 삼, ... (ko-x-digital)', 'koreanDigital'],
      ['壹, 貳, 參, ...', 'ideographLegalTraditional'],
      ['壹, 贰, 叁, ...', 'chineseLegalSimplified'],
      ['א, י, ק, ...', 'hebrew1'],
      ['*, †, ‡, §, **, ††, ...', 'chicago'],
      ['А, Б, .., Аа, Аб, ... (ru)', 'russianUpper'],
    ]) {
      expect(numFmt(format)).toBe(word)
      expect(numFmt(NUM_FORMAT.get(word))).toBe(word)
      expect(formatNumber(2, word)).not.toBe('')
    }
    expect(formatNumber(5, 'chicago')).toBe('**')
    expect(numFmt('')).toBe('none')
    expect(numFmt(undefined)).toBe('decimal')
  })

  test('a text document: lists and page numbers', async () => {
    const file = await odtFile({
      body: '<text:list text:style-name="C"><text:list-item><text:p>x</text:p></text:list-item></text:list>',
      auto: listStyle('C', level(1, '①, ②, ③, ...')),
    })
    const zip = await ZipArchive.open(new BlobSource((await convertOdfZip(await ZipArchive.open(new BlobSource(file))))!.file))
    expect(await zip.text('word/numbering.xml')).toContain('<w:numFmt w:val="decimalEnclosedCircle"/>')
  })
})

describe('hostile lists', () => {
  test('100,000 list levels and numbers of 1e308', async () => {
    const levels = Array.from({ length: 100_000 }, (_, i) => level(i + 1, '1', 'text:start-value="1e308"')).join('')
    const box = list(item('x', ' text:start-value="1e308"') + item('y').repeat(5000)) + '<text:list text:continue-numbering="true">'.repeat(30) + '</text:list>'.repeat(30)
    const started = performance.now()
    const got = await convertFlatOdf(new TextEncoder().encode(fodp(box, listStyle('L1', levels))))
    expect(got).toBeTruthy()
    expect(performance.now() - started).toBeLessThan(20_000)
  })

  test('100,000 levels in a text document with headings', async () => {
    const levels = Array.from({ length: 100_000 }, (_, i) => level(i + 1, '1')).join('')
    const file = await odtFile({ body: '<text:h text:outline-level="3">x</text:h>'.repeat(3000), styles: `<office:styles><text:outline-style>${levels}</text:outline-style>${listStyle('C', levels)}</office:styles>` })
    const started = performance.now()
    expect(await convertOdfZip(await ZipArchive.open(new BlobSource(file)))).toBeTruthy()
    expect(performance.now() - started).toBeLessThan(20_000)
  })
})
