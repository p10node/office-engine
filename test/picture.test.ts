/** what a picture's bytes say of it (#696, #408): the format, the size, the resolution, the EXIF turn */
import { expect, test } from 'bun:test'
import { inflateSync } from 'node:zlib'
import { pictureSize } from '../src/core/mail/picture'
import { naturalSize } from '../src/core/legacy/odf/odp-media'
import { writePdf } from '../src/core/pdf/writer'
import { pictureInfo, printedSize } from '../src/core/picture'
import { tileSize } from '../src/core/pptx/picfill'
import { jpeg, png, tiff } from './picture-bytes'

test('a resolution: PNG pHYs, JFIF, EXIF; 96 dpi where the file says none', () => {
  const at = (b: Uint8Array) => printedSize(pictureInfo(b)!, false)
  // 900 × 600 px at 300 dpi is 3 × 2 in
  expect(at(png(900, 600, 300)).w).toBeCloseTo(288, 1)
  expect(at(png(900, 600, 300)).h).toBeCloseTo(192, 1)
  expect(at(png(900, 600))).toEqual({ w: 900, h: 600 })
  expect(at(jpeg(600, 300, { jfif: 192 }))).toEqual({ w: 300, h: 150 })
  expect(at(jpeg(600, 300, { exif: { dpi: 72 } }))).toEqual({ w: 800, h: 400 })
  // (centimetres)
  expect(at(jpeg(254, 254, { exif: { dpi: 100, unit: 3 } })).w).toBeCloseTo(96, 5)
  // (a JFIF density goes before EXIF's)
  expect(at(jpeg(192, 192, { jfif: 192, exif: { dpi: 72 } }))).toEqual({ w: 96, h: 96 })
  // (one no program means)
  expect(at(jpeg(100, 50, { jfif: 1 }))).toEqual({ w: 100, h: 50 })
})

test('a tile: at the resolution of the picture, at 72 dpi where it says none, as PowerPoint has it (#1661)', () => {
  const at = (b: Uint8Array, sx = 1, sy = 1) => tileSize(b, { tx: 0, ty: 0, sx, sy })!.map((v) => +v.toFixed(1))
  expect(at(png(60, 30))).toEqual([80, 40])
  expect(at(png(60, 30), 0.5, 2)).toEqual([40, 80])
  expect(at(png(60, 30, 96))).toEqual([60, 30])
  expect(at(png(60, 30, 72))).toEqual([80, 40])
  expect(at(png(60, 30, 192))).toEqual([30, 15])
  // (JFIF with no unit states a shape of its pixels, not a resolution)
  expect(at(jpeg(60, 30, {}))).toEqual([80, 40])
  expect(at(jpeg(60, 30, { jfif: 96 }))).toEqual([60, 30])
})

test('an EXIF turn: the stored size, and the size as it is seen', () => {
  const b = jpeg(80, 40, { exif: { orientation: 6 } })
  expect(pictureInfo(b)).toMatchObject({ type: 'jpeg', w: 80, h: 40, orientation: 6 })
  expect(printedSize(pictureInfo(b)!, true)).toEqual({ w: 40, h: 80 })
  expect(printedSize(pictureInfo(b)!, false)).toEqual({ w: 80, h: 40 })
  // what a web page and a mail are laid out by is what a browser shows
  expect(pictureSize(b)).toEqual({ w: 40, h: 80 })
  expect(pictureSize(jpeg(80, 40, { exif: { orientation: 3 } }))).toEqual({ w: 80, h: 40 })
  // what an OpenDocument file is laid out by is the stored pixels
  expect(naturalSize(b)).toEqual({ w: 60, h: 30, ofTile: 0.75 })
})

test('formats by their bytes, and what is cut off says nothing wrong', () => {
  expect(pictureInfo(tiff({ w: 30, h: 20, dpi: 96 }))).toMatchObject({ type: 'tiff', w: 30, h: 20, dpiX: 96 })
  expect(pictureInfo(new TextEncoder().encode('\0\0\0\x18ftypheic\0\0\0\0'))).toMatchObject({ type: 'heic', w: 0 })
  expect(pictureInfo(new TextEncoder().encode('just some text'))).toBeNull()
  const whole = jpeg(80, 40, { exif: { orientation: 6, dpi: 72 } })
  for (let n = 0; n < whole.length; n++) expect(() => pictureInfo(whole.subarray(0, n))).not.toThrow()
})

test('PDF: a JPEG is drawn as stored, and turned only where it is asked', async () => {
  const image = { bytes: jpeg(80, 40, { exif: { orientation: 6 } }), type: 'image/jpeg' }
  const pages = [{ w: 200, h: 200, items: [{ t: 'image' as const, image, x: 10, y: 20, w: 40, h: 80 }] }]
  const matrix = async (turnPhotos?: boolean) => {
    const pdf = Buffer.from(await writePdf(pages, { turnPhotos })).toString('latin1')
    // the page's content: the one short dictionary of a stream that draws the image
    const streams = [...pdf.matchAll(/<<\/Filter\/FlateDecode\/Length (\d+)>>\nstream\n/g)].map((m) => inflateSync(Buffer.from(pdf.slice(m.index + m[0].length, m.index + m[0].length + Number(m[1])), 'latin1')).toString('latin1'))
    return streams.join('\n').match(/([-\d. ]+) cm\n\/Im1 Do/)![1]
  }
  expect(await matrix()).toBe('40 0 0 -80 10 100')
  // a quarter turn: the image's rows run down the box, its columns from right to left
  expect(await matrix(true)).toBe('0 80 40 0 10 20')
})
