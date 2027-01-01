/** The line after a text wrapping break (w:br w:clear) begins below the floating objects at its side, in the PDF (#1627) */
import { describe, expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { clearedTop, lineRoom, type Placed } from '../src/core/docx/wrap'
import type { Float } from '../src/core/docx/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'
import { floatParts, floatPicture } from './floats-fixtures'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 500, space: 500 })
const CM = 96 / 2.54
const SQUARE = '<wp:wrapSquare wrapText="bothSides"/>'
const left = floatPicture({ w: 4, h: 4, wrap: SQUARE })
const right = floatPicture({ w: 4, h: 6, hAlign: 'right', wrap: SQUARE })
const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const br = (attrs: string) => `<w:r><w:br${attrs}/></w:r>`

async function pagesOf(body: string, cols = '') {
  const file = await bareDocx(body, { ...(await floatParts()), rPrDefault: '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>', sectPr: `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>${cols}` })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(file)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  return docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
}

/** how far below the first line, and how far from the left margin, the text `word` begins */
async function placeOf(body: string, word: string, cols = '') {
  const items = (await pagesOf(body, cols)).flatMap((p) => p.items).filter((i) => i.t === 'text')
  const at = items.find((i) => i.text.startsWith(word))!
  return { down: at.y - items[0].y, x: Math.round(at.x - 96) }
}

describe('the line after a text wrapping break', () => {
  const after = (pics: string, attrs: string) => placeOf(`<w:p>${pics}${text('Beside.')}${br(attrs)}${text('Below')}</w:p>`, 'Below')
  const line = 25
  const cases: [string, string, string, number, boolean][] = [
    ['all', left, ' w:type="textWrapping" w:clear="all"', 4, true],
    ['all, without a type', left, ' w:clear="all"', 4, true],
    ['all, a picture at each side', left + right, ' w:type="textWrapping" w:clear="all"', 6, true],
    ['left, a picture at each side', left + right, ' w:type="textWrapping" w:clear="left"', 4, true],
    ['left, the picture at the left', left, ' w:type="textWrapping" w:clear="left"', 4, true],
    ['left, the picture at the right', right, ' w:type="textWrapping" w:clear="left"', 0, true],
    ['right, the picture at the right', right, ' w:type="textWrapping" w:clear="right"', 6, true],
    ['right, the picture at the left', left, ' w:type="textWrapping" w:clear="right"', 0, false],
    ['none', left, ' w:type="textWrapping" w:clear="none"', 0, false],
    ['a value there is not', left, ' w:type="textWrapping" w:clear="toString"', 0, false],
    ['no value', left, ' w:type="textWrapping"', 0, false],
    ['no picture', '', ' w:type="textWrapping" w:clear="all"', 0, true],
  ]
  for (const [name, pics, attrs, cm, atMargin] of cases)
    test(name, async () => {
      const { down, x } = await after(pics, attrs)
      expect(x === 0).toBe(atMargin)
      if (cm) {
        // (the first free line below the picture)
        expect(down).toBeGreaterThanOrEqual(cm * CM - 1)
        expect(down).toBeLessThan(cm * CM + line)
      } else expect(down).toBeLessThan(line)
    })

  test('in text columns, below a picture that text goes above and below of too', async () => {
    const cols = '<w:cols w:num="2" w:space="708"/>'
    expect((await placeOf(`<w:p>${left}${text('Beside.')}${br(' w:clear="all"')}${text('Below')}</w:p>`, 'Below', cols)).down).toBeGreaterThanOrEqual(4 * CM - 1)
    const between = floatPicture({ w: 4, h: 4, y: 1, wrap: '<wp:wrapTopAndBottom/>' })
    expect((await placeOf(`<w:p>${between}${text('Above')}${br('')}${text('Next')}${br('')}${text('Under')}</w:p>`, 'Under', cols)).down).toBeGreaterThanOrEqual(4.5 * CM)
  })

  test('the next paragraph, after a break at the end', async () => {
    const one = await placeOf(`<w:p>${left}${text('Beside.')}${br(' w:clear="all"')}</w:p><w:p>${text('Next')}</w:p>`, 'Next')
    expect(one.x).toBe(0)
    expect(one.down).toBeGreaterThan(4 * CM)
  })
})

test('no lower than it has to: between two floats that leave room for a line', () => {
  const at = (y: number, h: number, x = 0): Placed => ({ x, y, w: 100, h, fl: { wrap: 'square', dist: [0, 0, 0, 0] } as unknown as Float }) as Placed
  const floats = [at(0, 50), at(80, 50), at(0, 200, 400)]
  expect(clearedTop(floats, 0, 500, 10, 20, 'left')).toBe(50)
  expect(clearedTop(floats, 0, 500, 10, 40, 'left')).toBe(130)
  expect(clearedTop(floats, 0, 500, 10, 20, 'right')).toBe(200)
  expect(clearedTop(floats, 0, 500, 10, 20, 'all')).toBe(200)
  expect(clearedTop(floats, 0, 500, 300, 20, 'all')).toBe(300)
  expect(clearedTop([], 0, 500, 7, 20, 'all')).toBe(7)
})

test('a line at the lower edge of a float has the whole width, also where the places add up a hair above it', () => {
  const float = { x: 0, y: 70.85 + 6, w: 100, h: 110.55, fl: { wrap: 'square', dist: [0, 0, 0, 0] } as unknown as Float } as Placed
  const edge = float.y + float.h
  expect(lineRoom([float], 0, 480, edge - 1e-9, 18)).toEqual({ x: 0, w: 480, top: edge - 1e-9 })
  expect(lineRoom([float], 0, 480, edge - 0.1, 18)).toMatchObject({ x: 100, w: 380 })
})
