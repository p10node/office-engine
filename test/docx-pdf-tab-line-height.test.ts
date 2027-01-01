import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para } from './docx-builder'
import { buildFont } from './font-tables'

const chars: [number, number][] = [[0x20, 1]]
for (let i = 0; i < 26; i++) chars.push([0x61 + i, 2 + i])

function font(ascent: number, descent: number) {
  return buildFont({
    family: 'Test Metrics',
    advances: [500, ...Array(27).fill(400)],
    chars,
    upem: 2048,
    hhea: [1536, -512, 0],
    typo: [1536, -512, 0],
    win: [ascent, descent],
  })
}

const fonts = (ascent: number, descent: number) =>
  new FontBook([{ family: 'Test Metrics', src: font(ascent, descent) }])
const style = (size = 22) =>
  '<w:rFonts w:ascii="Test Metrics" w:hAnsi="Test Metrics" w:eastAsia="Test Metrics"/><w:sz w:val="' + size + '"/>'
const text = (t: string, size = 22) =>
  '<w:r><w:rPr>' + style(size) + '</w:rPr><w:t xml:space="preserve">' + t + '</w:t></w:r>'
const tab = (size = 22) => '<w:r><w:rPr>' + style(size) + '</w:rPr><w:tab/></w:r>'
type Text = Extract<DrawItem, { t: 'text' }>
const texts = (items: DrawItem[]): Text[] =>
  items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))

async function distance(lines: string[], book: FontBook): Promise<number> {
  const body = para('start') + lines.map((l) => '<w:p>' + l + '</w:p>').join('') + para('end')
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: style() }))))
  const pages: Page[] = await docxPages(
    await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)),
    { fonts: book, part: async () => null },
  )
  const items = pages.flatMap((p) => texts(p.items))
  const start = items.find((t) => t.text.trim() === 'start')
  const end = items.find((t) => t.text.trim() === 'end')
  if (!start || !end) throw new Error('Missing start or end text')
  return end.y - start.y
}

describe('DOCX to PDF: tabs have the height of their font (#1951)', () => {
  for (const [name, ascent, descent] of [
    ['taller', 1950, 550],
    ['shorter', 1200, 300],
  ] as const) {
    test('lines of only tabs with a ' + name + ' font', async () => {
      const expected = await distance(Array(5).fill(text(' ')), fonts(ascent, descent))
      const actual = await distance(Array(5).fill(tab()), fonts(ascent, descent))
      expect(actual).toBeCloseTo(expected, 2)
      const leaders = '<w:pPr><w:tabs><w:tab w:val="right" w:leader="underscore" w:pos="6000"/></w:tabs></w:pPr>'
      expect(await distance(Array(5).fill(leaders + tab() + tab()), fonts(ascent, descent))).toBeCloseTo(expected, 2)
    })

    test('larger tabs beside smaller text with a ' + name + ' font', async () => {
      const expected = await distance([text('a') + text(' ', 48)], fonts(ascent, descent))
      const actual = await distance([text('a') + tab(48)], fonts(ascent, descent))
      expect(actual).toBeCloseTo(expected, 2)
    })
  }

  test('tabs without a font file keep the height of standard fonts', async () => {
    const expected = await distance([text(' '), text(' ')], new FontBook([]))
    const actual = await distance([tab(), tab()], new FontBook([]))
    expect(actual).toBeCloseTo(expected, 2)
  })
})
