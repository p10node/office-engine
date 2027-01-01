import { describe, expect, test } from 'bun:test'
import { blankPptx, parasToDocx, rowsToXlsx, textToParas } from '../src/core/convert'
import { imageLoader } from '../src/core/draw/image'
import { openIwork } from '../src/core/iwork'
import { convertCfb, convertOdfZip, convertRtf } from '../src/core/legacy'
import { OoxmlPack, Part, xlsxPack } from '../src/core/ooxml'
import { BufferSource } from '../src/core/source'
import { visioToPptx } from '../src/core/visio/convert'
import { ZipArchive } from '../src/core/zip'
import { shape, STYLE, VisioBuilder } from './visio-builder'

const TYPES = '[Content_Types].xml'
const unzip = async (b: Blob | Uint8Array<ArrayBuffer>) => ZipArchive.open(new BufferSource(b instanceof Blob ? new Uint8Array(await b.arrayBuffer()) : b))
/** the parts `[Content_Types].xml` lists, in its order: consecutive numbers of one name as a range */
function listed(xml: string): string {
  const runs: { name: string; from: number; to: number }[] = []
  for (const [, path] of xml.matchAll(/PartName="\/(?:word|xl|ppt)\/([^"]*)\.xml"/g)) {
    const [, name, digits] = /([^/]*?)(\d*)$/.exec(path)!
    const n = Number(digits)
    const last = runs.at(-1)
    if (last?.name === name && n === last.to + 1) last.to = n
    else runs.push({ name, from: n, to: n })
  }
  return runs.map((r) => r.name + (r.from || '') + (r.to > r.from ? `-${r.to}` : '')).join(' ')
}
const sample = async (path: string) => new Uint8Array(await Bun.file(new URL(`../${path}`, import.meta.url)).arrayBuffer())

describe('OoxmlPack', () => {
  test('the package opens with its content types and root relationships; the main part is listed first, declared parts next', async () => {
    const pack = new OoxmlPack('ppt/presentation.xml', 'application/x.presentation')
    pack.declare('ppt/theme/theme1.xml', 'application/theme+xml')
    const slide = new Part('ppt/slides/slide1.xml')
    const main = new Part('ppt/presentation.xml')
    main.rel('slide', 'slides/slide1.xml')
    pack.addPart(slide, '<slide/>', 'application/slide+xml')
    pack.add('ppt/theme/theme1.xml', '<theme/>')
    pack.addMedia('ppt/media/image1.PNG', new Uint8Array([1]))
    pack.addMedia('ppt/media/image2.png', new Uint8Array([2]))
    pack.addMain(main, '<main/>')
    const zip = await unzip(await pack.pack())
    expect(zip.list().map((e) => e.name)).toEqual([
      TYPES, '_rels/.rels', 'ppt/slides/slide1.xml', 'ppt/theme/theme1.xml', 'ppt/media/image1.PNG', 'ppt/media/image2.png', 'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels',
    ])
    expect((await zip.text(TYPES)).replace(/^.*?ContentType="application\/xml"\/>/s, '')).toBe(
      '<Default Extension="png" ContentType="image/png"/>' +
        '<Override PartName="/ppt/presentation.xml" ContentType="application/x.presentation.main+xml"/>' +
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/theme+xml"/>' +
        '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/slide+xml"/></Types>',
    )
    expect(await zip.text('_rels/.rels')).toContain('Target="ppt/presentation.xml"')
  })

  test('content types of pictures: metafiles, QuickDraw and TIFF by their type, an unknown extension as binary data', async () => {
    const pack = xlsxPack(0)
    for (const ext of ['pict', 'emf', 'wmf', 'tiff', 'xyz']) pack.addMedia(`word/media/a.${ext}`, new Uint8Array([1]))
    const xml = await (await unzip(await pack.pack())).text(TYPES)
    expect([...xml.matchAll(/Extension="(\w+)" ContentType="([^"]*)"/g)].slice(2).map((m) => `${m[1]} ${m[2]}`)).toEqual([
      'pict image/pict', 'emf image/x-emf', 'wmf image/x-wmf', 'tiff image/tiff', 'xyz application/octet-stream',
    ])
  })

  test('addWebMedia (Keynote, Pages, Visio): only the pictures a browser shows by their type', async () => {
    const pack = xlsxPack(0)
    for (const ext of ['PNG', 'jpe', 'ico', 'tif', 'emf', 'pict', 'vml']) pack.addWebMedia(`ppt/media/a.${ext}`, new Uint8Array([1]))
    const xml = await (await unzip(await pack.pack())).text(TYPES)
    expect([...xml.matchAll(/Extension="(\w+)" ContentType="([^"]*)"/g)].slice(2).map((m) => `${m[1]} ${m[2]}`)).toEqual([
      'png image/png', 'jpe image/jpeg', 'ico image/x-icon', ...['tif', 'emf', 'pict', 'vml'].map((e) => `${e} application/octet-stream`),
    ])
  })

  test('relationships: `rel` gives a target one id, `addRel` a new one each time', () => {
    const part = new Part('xl/worksheets/sheet1.xml')
    expect([part.rel('image', 'a'), part.rel('image', 'a'), part.addRel('image', 'a'), part.rel('image', 'a'), part.rel('image', 'b')]).toEqual(['rId1', 'rId1', 'rId2', 'rId1', 'rId3'])
  })
})

// A document's fingerprint is made of the bytes of its parts, `[Content_Types].xml` among them: the same file converted by
// another version of the engine has to give the same bytes, so neither the order of its list nor a type in it is free to
// change. The checksum covers the whole part (the types of pictures too); the list says what moved when it differs.
// (The RTF sample has `\info`, so its document has had a `docProps/core.xml` since converted files keep their properties.)
describe('[Content_Types].xml of a converter keeps its bytes', () => {
  test.each([
    ['doc', 'document header1 footer1 footnotes styles numbering settings fontTable', 'a7f23cd1', async () => unzip((await convertCfb(await sample('test/fixtures/legacy/sample.doc'))).file)],
    ['rtf', 'document styles numbering settings footnotes header1 footer1', 'd5f58437', async () => unzip((await convertRtf(await sample('test/fixtures/legacy/sample.rtf'))).file)],
    ['odt', 'document styles settings numbering footnotes header1 footer2', '4a232a0e', async () => unzip((await convertOdfZip(await unzip(await sample('test/fixtures/legacy/sample.odt'))))!.file)],
    ['xls', 'workbook styles sharedStrings sheet1-3', 'db4fee3c', async () => unzip((await convertCfb(await sample('test/fixtures/legacy/sample.xls'))).file)],
    ['ods', 'workbook styles sharedStrings sheet1-4 comments1', 'cbff5e13', async () => unzip((await convertOdfZip(await unzip(await sample('test/fixtures/legacy/sample.ods'))))!.file)],
    ['ppt', 'presentation slide1-2 comment2 slide3-5 slideMaster1 theme1 slideMaster2 theme2 slideLayout1-6 theme3 notesMaster1 notesSlide2 commentAuthors', 'e946605d', async () => unzip((await convertCfb(await sample('test/fixtures/legacy/sample.ppt'))).file)],
    ['odp', 'presentation slideLayout1 slide1 slideLayout2 slide2-6 theme1 slideMaster1 theme2 notesMaster1 notesSlide1-2', '520d9564', async () => unzip((await convertOdfZip(await unzip(await sample('test/fixtures/legacy/sample.odp'))))!.file)],
    ['pages', 'document styles settings numbering header1 footer2', '295d2bbd', async () => (await openIwork(await unzip(await sample('playground/public/samples/sample.pages')))).zip],
    ['numbers', 'workbook styles sharedStrings sheet1-3', 'db4fee3c', async () => (await openIwork(await unzip(await sample('playground/public/samples/sample.numbers')))).zip],
    ['key', 'presentation slideMaster1 theme1 slideLayout1 slide1-5', '1fd6ec62', async () => (await openIwork(await unzip(await sample('playground/public/samples/sample.key')))).zip],
    ['vsdx', 'presentation slideMaster1 slideLayout1 theme1 slide1-2', 'c8123d0f', async () => unzip(await visioToPptx(await unzip(await sample('playground/public/samples/sample.vsdx'))))],
    ['csv', 'workbook sheet1 styles', 'cc79080a', async () => unzip(await rowsToXlsx([['a', 'b']]))],
    ['txt', 'document styles numbering settings', 'fefcb7a4', async () => unzip(await parasToDocx(textToParas('text')))],
    ['blank presentation', 'presentation slideMaster1 slideLayout1-3 slide1 theme1', '3f5149e4', async () => unzip(await blankPptx())],
  ])('%s', async (_, order, checksum, convert) => {
    const zip = await convert()
    expect(listed(await zip.text(TYPES))).toBe(order)
    expect(Bun.hash.crc32(await zip.bytes(TYPES)).toString(16)).toBe(checksum)
  })
})

test('a metafile in a Visio drawing is listed as binary data, a PNG picture as one', async () => {
  const b = new VisioBuilder()
  b.image('a.emf', new Uint8Array([1, 2, 3]))
  b.image('b.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47]))
  const pic = (id: number, rel: string) => shape({ id, type: 'Foreign', style: STYLE.NORMAL, box: [id, 3, 1, 1], foreign: rel })
  b.page('Page-1', pic(1, 'rId1') + pic(2, 'rId2'), { images: ['a.emf', 'b.png'] })
  const xml = await (await unzip(await visioToPptx(await unzip(await b.zip())))).text(TYPES)
  expect(xml).toContain('<Default Extension="emf" ContentType="application/octet-stream"/><Default Extension="png" ContentType="image/png"/>')
})

test('imageLoader: a picture is read once; one that cannot be read is null, with a warning in words whatever was thrown', async () => {
  const warnings: string[] = []
  const thrown: Record<string, unknown> = { error: new Error('gone'), like: { message: 'bad CRC' }, code: { message: 404 }, text: 'no', none: undefined, bare: Object.create(null) }
  let reads = 0
  const load = imageLoader(
    async (name) => {
      reads++
      if (name in thrown) throw thrown[name]
      return name === 'missing' ? null : new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    },
    (w) => warnings.push(w.replace('A picture could not be read: ', '')),
  )
  expect(await load('a.png')).toMatchObject({ type: 'image/png', key: 'a.png' })
  expect(await load('a.png')).toBe(await load('a.png'))
  expect(reads).toBe(1)
  expect(await load('missing')).toBeNull()
  for (const name of Object.keys(thrown)) expect(await load(name)).toBeNull()
  expect(warnings).toEqual(['gone', 'bad CRC', '404', 'no', 'undefined', 'an error'])
})
