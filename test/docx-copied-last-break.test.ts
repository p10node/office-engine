import { describe, expect, test } from 'bun:test'
import { readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { htmlToParas } from '../src/core/html'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { docxBodyHtml } from '../src/react/file/text'
import { bareDocx, para, table } from './docx-builder'

const run = (x: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}${x}</w:r>`
const one = run('<w:t>one</w:t>')
const br = run('<w:br/>')
/** a text wrapping break: the text goes on below the picture beside it */
const clear = '<w:br w:type="textWrapping" w:clear="all"/>'
const field = (result: string) => `<w:fldSimple w:instr=" MERGEFIELD Address ">${result}</w:fldSimple>`

async function blocksOf(body: string) {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body))))
  return (await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))).blocks
}

// A browser shows nothing for a line break that ends a block, and a paste leaves it out. In a document an empty line
// follows it, so it is written twice.
describe('a line break that ends a paragraph is there in a copy and in the web page of the converter', () => {
  /** a paragraph as HTML, and the paragraphs that are pasted when it is copied with the next one */
  const written = async (runs: string) => {
    const blocks = await blocksOf(`<w:p>${runs}</w:p>${para('After')}`)
    const [page, clipboard, file] = (['page', 'clipboard', 'file'] as const).map((as) => docxBodyHtml(blocks, undefined, as))
    expect([clipboard, file]).toEqual([page, page])
    return [page.split('\n')[0], ...htmlToParas(clipboard, false, { tables: true, paste: true }).map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join(''))]
  }

  test('in the text, and as the end of a field', async () => {
    expect(await written(one + br)).toEqual(['<p>one<br><br></p>', 'one\n', 'After'])
    expect(await written(field(one + br))).toEqual(['<p>one<br><br></p>', 'one\n', 'After'])
    expect(await written(field(one + br + br))).toEqual(['<p>one<br><br><br></p>', 'one\n\n', 'After'])
    // (with text behind it, it ends a line and no more)
    expect(await written(field(one + br) + run('<w:t>two</w:t>'))).toEqual(['<p>one<br>two</p>', 'one\ntwo', 'After'])
  })

  test('as a text wrapping break', async () => {
    expect(await written(one + run(clear))).toEqual(['<p>one<br><br></p>', 'one\n', 'After'])
    expect(await written(run(`<w:t>one</w:t>${clear}`))).toEqual(['<p>one<br><br></p>', 'one\n', 'After'])
    expect(await written(run(clear))).toEqual(['<p><br><br></p>', '\n', 'After'])
  })

  test('with a hidden field behind it', async () => {
    expect(await written(one + br + field(run('<w:t>x</w:t>', '<w:vanish/>')))).toEqual(['<p>one<br><br></p>', 'one\n', 'After'])
  })

  test('in a table cell', async () => {
    const body = table([['a', 'b', 'c']]).replace(para('a'), `<w:p>${one}${br}</w:p>`).replace(para('b'), `<w:p>${field(one + br)}</w:p>`).replace(para('c'), `<w:p>${one}${run(clear)}</w:p>`)
    const blocks = await blocksOf(body + para('After'))
    for (const as of ['page', 'clipboard', 'file'] as const) expect([as, ...[...docxBodyHtml(blocks, undefined, as).matchAll(/<td[^>]*>(.*?)<\/td>/gs)].map((m) => m[1])]).toEqual([as, 'one<br><br>', 'one<br><br>', 'one<br><br>'])
  })
})
