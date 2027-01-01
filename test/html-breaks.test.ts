import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { htmlToParas } from '../src/core/html'
import { Engine } from '../src/core/worker/engine'
import { docxBodyHtml } from '../src/react/file/text'

const textOf = (p: { runs: { t: string; text?: string }[] }) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')
const lines = (html: string) => htmlToParas(html, false).map(textOf)
async function blocks(html: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new Blob([html]), { name: 'a.html' })
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data) as Block[]
}

// In HTML a line break that ends a block ends its last line; in a document an empty line follows it.
describe('a line break at the end of a block of HTML', () => {
  test('read: it adds no line', () => {
    expect(lines('<p>World<br></p>')).toEqual(['World'])
    expect(lines('<p>World <br> </p>')).toEqual(['World'])
    expect(lines('<div>a<br>b<br></div><div>c</div>')).toEqual(['a\nb', 'c'])
    expect(lines('<ul><li>a<br></li><li>b</li></ul>')).toEqual(['a', 'b'])
    // (two of them: the second is a line)
    expect(lines('<p>a<br><br></p>')).toEqual(['a\n'])
    expect(lines('<p>a<br>b</p>')).toEqual(['a\nb'])
  })

  test('read: the white space of the source beside it is none of the text, and that which meets between elements is one space (#1597)', async () => {
    const both = async (html: string, want: string[]) => {
      const paste = htmlToParas(html, false, { tables: true, paste: true }).map(textOf)
      const mail = htmlToParas(html, false, { tables: true, layout: true }).map(textOf)
      const file = (await blocks(html)).map((b) => textOf(b as Paragraph))
      expect({ html, paste, mail, file, plain: lines(html) }).toEqual({ html, paste: want, mail: want, file: want, plain: want })
    }
    // the lines of the issue
    await both('<p>12 Oak Street<br>\nSpringfield<br>\r\n  Country</p>\n<p><b>Name: </b> value, <b>size: </b> large</p>', ['12 Oak Street\nSpringfield\nCountry', 'Name: value, size: large'])
    // before the break too; over several elements; around what shows nothing; the first of them stays, with its look
    await both('<p>a <br><b> <i> b</i></b></p>', ['a\nb'])
    await both('<p>a<b> </b><i> </i> b <!-- c --> c <span></span> d</p>', ['a b c d'])
    await both('<p> <b> a</b></p>', ['a'])
    const [name] = (await blocks('<p>a<b> </b> c</p>')) as Paragraph[]
    expect(name.runs.map((r) => (r.t === 'text' ? [r.text, !!r.s.b] : r.t))).toEqual([['a', false], [' ', true], ['c', false]])
    // no-break spaces are text, also at the start of a line
    const hard = '<p>a&nbsp;<b>&nbsp; b</b><br>&nbsp; c</p>'
    expect(textOf((await blocks(hard))[0] as Paragraph)).toBe('a\u00a0\u00a0 b\n\u00a0 c')
    expect(htmlToParas(hard, false, { tables: true, paste: true }).map(textOf)).toEqual(['a\u00a0\u00a0 b\n\u00a0 c'])
    expect(lines(hard)).toEqual(['a\u00a0 b\n c'])
    // where white space counts it stays
    expect(lines('<pre>a <b> b</b><br> c</pre>')).toEqual(['a  b\n c'])
    expect(htmlToParas('<p style="white-space:pre-wrap">a <b> b</b><br> c</p>', false, { tables: true, paste: true }).map(textOf)).toEqual(['a  b\n c'])
  })

  test('copied: spaces of a document that meet between pieces of another look, or beside a line break, are pasted as they were (#1597)', () => {
    const run = (text: string, b = false) => ({ t: 'text', text, s: b ? { b } : {} })
    const copied = (...runs: object[]) => htmlToParas(docxBodyHtml([{ t: 'p', ps: {}, runs }] as unknown as Block[], undefined, 'clipboard'), false, { tables: true, paste: true }).map(textOf)
    expect(copied(run('a '), run(' b', true))).toEqual(['a  b'])
    expect(copied(run('a'), run('\n', true), run(' b'))).toEqual(['a\n b'])
    expect(copied(run('a '), run('\nb', true))).toEqual(['a \nb'])
    expect(copied(run('a '), run(' ', true), run(' b'))).toEqual(['a   b'])
    // nothing is written where none meet
    expect(docxBodyHtml([{ t: 'p', ps: {}, runs: [run('a '), run('b', true), run(' c')] }] as unknown as Block[], undefined, 'clipboard')).toBe('<p>a <strong>b</strong> c</p>')
  })

  test('read: a block of nothing else is one empty line', () => {
    expect(lines('<p>a</p><p><br></p><p>b</p>')).toEqual(['a', '', 'b'])
    expect(lines('<p>a</p><br><p>b</p>')).toEqual(['a', '', 'b'])
    // (at the edges too, where a block with nothing in it is left out)
    expect(lines('<p><br></p><p>a</p><p><br></p>')).toEqual(['', 'a', ''])
    expect(lines('<p></p><p>a</p><p></p>')).toEqual(['a'])
    expect(lines('<p>a</p><p><br><br></p><p>b</p>')).toEqual(['a', '\n', 'b'])
  })

  test('read: the empty line is as high as its text would be', async () => {
    const [, blank] = (await blocks('<p>a</p><p><span style="font-size:30pt"><br></span></p><p>b</p>')) as Paragraph[]
    expect(blank.runs.filter((r) => r.t === 'text' && r.text)).toEqual([])
    expect(blank.markSz).toBe(30)
  })

  test('read: code and cells', async () => {
    expect(lines('<pre>x\ny\n</pre>')).toEqual(['x\ny'])
    const table = htmlToParas('<table><tr><td>a<br></td><td><br></td></tr></table>', false, { tables: true })[0].table!
    expect(table[0].map((c) => c.paras.map(textOf).join('|'))).toEqual(['a', ''])
  })

  test('written: a line that is empty in the document is one in the browser', async () => {
    for (const html of ['<p>a<br><br></p>', '<p>a<br>b</p>', '<p>a</p>', '<p>a<br><br><br></p>', '<table><tr><td>a<br><br></td></tr></table>', '<ul><li>a<br><br></li></ul>', '<pre>x\n\n</pre>', '<p>a</p><p><br></p><p>b</p>', '<p>a</p><p><br></p><p><br></p><ul><li>b</li></ul><p><br></p><h2>c</h2>', '<table><tr><td><p>a</p><p><br></p><p>b</p></td><td><p>c</p><ul><li>d</li></ul><p><br></p><p>e</p></td></tr></table>']) {
      const read = await blocks(html)
      for (const as of ['page', 'clipboard', 'file'] as const) {
        const again = await blocks(docxBodyHtml(read, undefined, as))
        // (a cell's paragraphs may be written as lines of the cell, which the browser shows the same: by its lines)
        const texts = (b: Block[], cell = false): string[] => b.flatMap((x) => (x.t === 'p' ? (cell ? textOf(x).split('\n') : [textOf(x)]) : x.t === 'tbl' ? x.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.blocks, true))) : []))
        expect([as, html, texts(again)]).toEqual([as, html, texts(read)])
      }
    }
    // an empty item at the edge of a list is one of it; copied, it is where the selection ends, and nothing to paste
    const items = await blocks('<ul><li><br></li><li>a</li><li><br></li></ul>')
    expect((['page', 'file', 'clipboard'] as const).map((as) => lines(docxBodyHtml(items, undefined, as)))).toEqual([['', 'a', ''], ['', 'a', ''], ['a']])
    expect(docxBodyHtml(await blocks('<p>a<br><br></p>'))).toContain('a<br><br></p>')
    expect(docxBodyHtml(await blocks('<p>a<br></p>'))).toContain('>a</p>')
  })

  // (the reader of a file takes a table for its text, and no alignment: a cell is made here of the paragraphs read)
  const cell = async ([html, align]: [string, string?]) => {
    const ps = (await blocks(html)) as Paragraph[]
    align?.split(' ').forEach((a, i) => a !== '-' && (ps[i].ps = { ...ps[i].ps, align: a as Paragraph['ps']['align'] }))
    return { colSpan: 1, rowSpan: 1, blocks: ps }
  }

  test('written: the empty lines of a cell, and paragraphs of it that are aligned each in its way', async () => {
    const [centered, right] = ['center', 'right'].map((x) => `<div style="text-align:${x}">`)
    const cells: [[string, string?], written: string, read: string][] = [
      [['<p>a</p><p><br></p><p>b</p>'], 'a<br><br>b', 'a\n\nb'],
      [['<p>a<br><br></p>'], 'a<br><br>', 'a\n'],
      [['<p>a<br><br></p><p>b</p>'], 'a<br><br>b', 'a\n\nb'],
      [['<p><br></p><p>a</p><p><br></p>'], 'a', 'a'],
      // a line ends with its <div>, and where the next one begins
      [['<p>a</p><p><br></p><p>b</p>', 'center - -'], `${centered}a</div><br>b`, 'a\n\nb'],
      [['<p>a</p><p><br></p><p>b</p>', 'center center -'], `${centered}a</div>${centered}<br></div>b`, 'a\n\nb'],
      [['<p>a</p><p>b</p><p>c</p><p>d<br><br></p>', '- right'], `a${right}b</div>c<br>d<br><br>`, 'a\nb\nc\nd\n'],
      [['<p>a</p><p><br></p><p>b</p>', '- - right'], `a<br><br>${right}b</div>`, 'a\n\nb'],
      [['<p>a<br><br></p><p>b</p>', '- right'], `a<br><br>${right}b</div>`, 'a\n\nb'],
    ]
    const table = { t: 'tbl', rows: [{ cells: await Promise.all(cells.map(([c]) => cell(c))) }] } as unknown as Block
    const html = docxBodyHtml([table])
    expect([...html.matchAll(/<td[^>]*>(.*?)<\/td>/gs)].map((m) => m[1])).toEqual(cells.map((c) => c[1]))
    // read again: the same lines
    expect(htmlToParas(html, false, { tables: true })[0].table![0].map((c) => c.paras.map(textOf).join('\n'))).toEqual(cells.map((c) => c[2]))
  })
})
