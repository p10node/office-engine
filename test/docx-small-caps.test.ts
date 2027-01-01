/** Small caps (w:smallCaps) and All caps (w:caps) in the PDF: the size of the capitals, the spaces, and what has no capital of one character (#1733) */
import { describe, expect, test } from 'bun:test'
import { capitals, formParts, smallCapParts, smallCapSize } from '../src/core/docx/capitals'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { buildFont } from './font-tables'

const CHARS = [...Array.from({ length: 95 }, (_, i) => 0x20 + i), ...[...'\u00a0ßŉǰﬁéÉΐאבגדה一二'].map((c) => c.charCodeAt(0))]
// (every character half an em, a space a quarter)
const FONT = buildFont({ family: 'Caps Test', advances: [500, ...CHARS.map((c) => (c === 32 || c === 0xa0 ? 250 : 500))], chars: CHARS.map((c, i) => [c, i + 1]), hhea: [900, -300, 0], win: [900, 300], typo: [900, -300, 0] })
const RPR = '<w:rFonts w:ascii="Caps Test" w:hAnsi="Caps Test" w:cs="Caps Test" w:eastAsia="Caps Test"/>'
type Text = Extract<DrawItem, { t: 'text' }>

const items = async (body: string, wide = 11906): Promise<DrawItem[]> => {
  const blob = await bareDocx(body, { rPrDefault: `${RPR}<w:sz w:val="24"/>`, sectPr: `<w:pgSz w:w="${wide}" w:h="16838"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/>` })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return (await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Caps Test', src: FONT }]), part: async () => null }))[0].items
}
const texts = async (body: string, wide?: number) => (await items(body, wide)).filter((i): i is Text => i.t === 'text')
const r = (t: string, rPr = '<w:smallCaps/>') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
/** each character drawn (no spaces), with its size (pt) and where it is (pt from the margin) */
const chars = (ts: Text[]) =>
  ts.flatMap((t) => {
    let x = t.x - 48
    return t.clusters!.map((c, i) => {
      const at = x
      x += t.advances![i]
      return { ch: t.text[c], size: +(t.size * 0.75).toFixed(2), x: +(at * 0.75).toFixed(1) }
    })
  }).filter((c) => c.ch.trim())

test('capitals, one character at a time', () => {
  expect(capitals('Straße groß')).toBe('STRAßE GROß')
  expect(capitals('ŉ ǰ ﬁ ΐ é ﬃx')).toBe('ŉ ǰ ﬁ ΐ É ﬃX')
  expect(capitals('ab cd')).toBe('AB CD')
  expect(formParts('Straße')).toEqual([{ text: 'Stra', kept: false }, { text: 'ß', kept: true }, { text: 'e', kept: false }])
  expect(formParts('ß')).toEqual([{ text: 'ß', kept: true }])
  expect(formParts('')).toEqual([{ text: '', kept: false }])
})

test('what is set smaller: the small letters with their marks, and spaces', () => {
  const small = (t: string) => smallCapParts(t).map((x) => (x.small ? `(${t.slice(x.from, x.to)})` : t.slice(x.from, x.to))).join('')
  expect(small('Water small, 12 of it. The')).toBe('W(ater small),( )12( of it).( )T(he)')
  expect(small(`E${'é'.normalize('NFD')}a\u00a0b`)).toBe(`E(${'é'.normalize('NFD')}a\u00a0b)`)
  expect(small('ab\tc\u00add')).toBe('(ab)\t(c)\u00ad(d)')
  // (scripts without capitals keep their spaces)
  expect(small('אב גד')).toBe('אב גד')
  expect(small('')).toBe('')
  expect([8, 10, 10.5, 11, 12, 14, 0.5].map(smallCapSize)).toEqual([6.5, 8, 8.5, 9, 9.5, 11, 0.5])
})

describe('in the PDF', () => {
  test('small letters and every space at 9.5 of 12, capitals, digits and signs at 12', async () => {
    const got = chars(await texts(p(r('Ab cd, E 1f'))))
    expect(got.map((c) => `${c.ch}${c.size}`)).toEqual(['A12', 'B9.5', 'C9.5', 'D9.5', ',12', 'E12', '112', 'F9.5'])
    // (6 + 4.75, a space of 2.375, 2 x 4.75, 6, a space, 6, a space, 6)
    expect(got.map((c) => c.x)).toEqual([0, 6, 13.1, 17.9, 22.6, 31, 39.4, 45.4])
  })

  test('ß, ŉ and ǰ stay, in all caps and in small caps', async () => {
    const all = await texts(p(r('Straße ŉ ǰ', '<w:caps/>')) + p(r('Straße ŉ ǰ')))
    expect(chars(all).map((c) => c.ch + c.size).join(' ')).toBe('S12 T12 R12 A12 ß12 E12 ŉ12 ǰ12 S12 T9.5 R9.5 A9.5 ß9.5 E9.5 ŉ9.5 ǰ9.5')
  })

  test('a run of one space between two in small caps is as wide as a space in them', async () => {
    const [a, b] = [await texts(p(r('ab cd'))), await texts(p(r('ab'), r(' '), r('cd')))]
    expect(chars(b)).toEqual(chars(a))
  })

  test('every line is as high as with the same text in capitals', async () => {
    const after = async (t: string, rPr: string) => (await texts(p(r(t, rPr)) + p(r('x', '')))).at(-1)!.y
    for (const t of ['word', 'some words', 'A b', '1, 2']) expect([t, +(await after(t, '<w:smallCaps/>')).toFixed(2)]).toEqual([t, +(await after(t, '')).toFixed(2)])
  })

  test('the line under it, and the one through it, are one line', async () => {
    for (const look of ['<w:u w:val="single"/>', '<w:strike/>']) {
      const bars = async (rPr: string) => [...new Set((await items(p(r('Ab cd Ef', rPr)))).filter((i) => i.t === 'path').map((i) => JSON.stringify(i.t === 'path' && i.d.map((s) => ('y' in s ? +s.y.toFixed(2) : 0)))))]
      const own = await bars(`<w:smallCaps/>${look}`)
      // (the page itself, and one line)
      expect(own.length).toBe(2)
      expect(own).toEqual(await bars(look))
    }
  })

  test('raised text in small caps: all of it equally high', async () => {
    const ts = await texts(p(r('x', ''), r('Ab c', '<w:smallCaps/><w:vertAlign w:val="superscript"/>')))
    expect(new Set(ts.slice(1).map((t) => t.y.toFixed(3))).size).toBe(1)
  })

  test('all caps wins over small caps; text without letters in cases is as it was', async () => {
    expect(chars(await texts(p(r('ab c', '<w:caps/><w:smallCaps/>')))).map((c) => [c.ch, c.size, c.x])).toEqual([['A', 12, 0], ['B', 12, 6], ['C', 12, 15]])
    for (const t of ['一二 一二', '12']) expect(chars(await texts(p(r(t))))).toEqual(chars(await texts(p(r(t, '')))))
  })

  test('a soft hyphen after ß', async () => {
    const ts = await texts(p(r('aß\u00adcd', '<w:caps/>')), 1440 + 20 * 20)
    expect(new Set(ts.map((t) => t.y)).size).toBe(2)
    expect(chars(ts).map((c) => c.ch).join('')).toBe('Aß\u00adCD')
  })
})
