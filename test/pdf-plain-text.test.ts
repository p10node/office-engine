/** The plain text of a PDF whose words only stand apart: a file of the print system of macOS holds no spaces (#1641). */
import { expect, test } from 'bun:test'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { PageTexts } from '../src/react/pdf/copy'

interface Piece {
  str: string
  dir?: string
  /** its left end on the line, and how wide it is */
  x: number
  w: number
  size?: number
  end?: boolean
}

/** the text of a page with these pieces, as pdf.js gives them; `turn`: the line is turned by so many degrees */
async function read(pieces: Piece[], turn = 0): Promise<string> {
  const [c, s] = [Math.cos((turn * Math.PI) / 180), Math.sin((turn * Math.PI) / 180)]
  const items = pieces.map(({ str, dir = 'rtl', x, w, size = 10, end = false }) => ({ str, dir, width: w, height: str ? size : 0, transform: [size * c, size * s, -size * s, size * c, 300 + x * c, 300 + x * s], fontName: 'f', hasEOL: end }))
  const doc = { getPage: async () => ({ getTextContent: async () => ({ items: [{ type: 'beginMarkedContent' }, ...items], styles: {}, lang: null }) }) }
  return new PageTexts(doc as unknown as PDFDocumentProxy).get(0)
}

/** two Hebrew words and a number, drawn letter by letter from the right */
const LINE: Piece[] = [
  { str: 'ש', x: 194, w: 6 },
  { str: 'ל', x: 189, w: 5 },
  // (letters a little apart, or one over the other, are of one word)
  { str: 'ו', x: 185.2, w: 2.8 },
  { str: 'ם', x: 180, w: 6 },
  { str: 'ב', x: 171, w: 6 },
  { str: 'ת', x: 164, w: 7 },
  { str: '56', dir: 'ltr', x: 150, w: 11 },
  { str: 'ד', x: 141, w: 6, end: true },
]

test('words of right-to-left text and the numbers in it have a space between them', async () => {
  expect(await read([...LINE, { str: 'ה', x: 194, w: 6 }])).toBe('שלום בת 56 ד\nה')
})

test('in a turned line too, and by the size of the font', async () => {
  for (const turn of [90, 180, 270, 33]) expect(await read(LINE, turn)).toBe('שלום בת 56 ד')
  // (the same room is none in a font four times as large)
  expect(await read(LINE.map((p) => ({ ...p, size: 40 })))).toBe('שלוםבת56ד')
})

test('no space where the file has one, at the end of a line, or in text pdf.js spaces itself', async () => {
  expect(await read([{ str: 'שלום ', x: 170, w: 30 }, { str: 'בת', x: 150, w: 13 }, { str: ' ', x: 147, w: 3 }, { str: 'ד', x: 120, w: 6 }])).toBe('שלום בת ד')
  expect(await read([{ str: 'שלום', x: 170, w: 30 }, { str: '', dir: 'ltr', x: 160, w: 0, end: true }, { str: 'בת', x: 150, w: 13 }])).toBe('שלום\nבת')
  expect(await read([{ str: 'one', dir: 'ltr', x: 0, w: 15 }, { str: 'two', dir: 'ltr', x: 30, w: 15 }])).toBe('onetwo')
})
