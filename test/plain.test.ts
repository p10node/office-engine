import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { htmlToParas, parseHtml } from '../src/core/html'
import { decodeText, htmlParas, markdownParas, plainFormat } from '../src/core/plain'
import { svgImage } from '../src/core/svgfile'
import { Engine } from '../src/core/worker/engine'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const enc = (s: string) => new TextEncoder().encode(s)
const textOf = (p: { runs: { t: string; text?: string }[] }) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')

async function open(src: Blob | ArrayBuffer | Uint8Array, name?: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(src, name ? { name } : {})
  return { engine, info, events }
}

async function cells(engine: Engine) {
  await engine.call('xlsx.load', [0])
  await sleep(50)
  const block: any = await engine.call('xlsx.block', [0, 0, 50])
  return block.rows.map((row: any) => row.cells.map((c: any) => c[1]))
}

async function paras(engine: Engine, events: { event: string; data: any }[]) {
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  return blocks.filter((b): b is Paragraph => b.t === 'p')
}

describe('numbered lists of Markdown and web pages', () => {
  test('a list a code block cuts goes on counting; a list that starts at 3 is 3; an <ol start> too', async () => {
    const md = await open(enc('1. step\n2. two\n\n```sh\nx\n```\n\n3. next\n\ntext\n\n7. seven\n8. eight\n'), 'steps.md')
    const items = (await paras(md.engine, md.events)).filter((p) => p.marker).map((p) => [textOf(p), p.marker!.text])
    // (the rest after the code was "1.", and "7." was "1." too)
    expect(items).toEqual([['step', '1.'], ['two', '2.'], ['next', '3.'], ['seven', '7.'], ['eight', '8.']])
    const html = await open(enc('<ol start="4"><li>d<li>e</ol><ol><li>a</ol>'), 'list.html')
    expect((await paras(html.engine, html.events)).filter((p) => p.marker).map((p) => p.marker!.text)).toEqual(['4.', '5.', '1.'])
  })
})

describe('plain sources open as Office files', () => {
  test('CSV file: a workbook, sheet named after the file, editable and saved as xlsx', async () => {
    const file = new File(['name,qty\nApple,12\n"Pear, green",3\n'], 'fruits.csv', { type: 'text/csv' })
    const { engine, info } = await open(file)
    expect(info).toMatchObject({ kind: 'xlsx', name: 'fruits.csv', imported: 'csv', size: file.size })
    expect(info.from).toBeUndefined()
    expect(info.xlsx!.sheets.map((s) => s.name)).toEqual(['fruits'])
    expect(await cells(engine)).toEqual([
      ['name', 'qty'],
      ['Apple', '12'],
      ['Pear, green', '3'],
    ])
    const saved = (await engine.call('save', [])) as Blob
    const again = await open(saved)
    expect(again.info.kind).toBe('xlsx')
    expect(again.info.imported).toBeUndefined()
  })

  test('TSV, and a semicolon CSV from a comma-decimal locale', async () => {
    const tsv = await open(enc('a\tb\n1,5\tx\n'), 'data.tsv')
    expect(tsv.info.imported).toBe('tsv')
    expect(await cells(tsv.engine)).toEqual([
      ['a', 'b'],
      ['1,5', 'x'],
    ])
    const semi = await open(enc('a;b\n12,5;x\n'), 'eu.csv')
    expect(await cells(semi.engine)).toEqual([
      ['a', 'b'],
      ['12.5', 'x'],
    ])
  })

  test('text, Markdown and HTML: a document', async () => {
    const txt = await open(enc('line one\nline two'), 'notes.txt')
    expect(txt.info).toMatchObject({ kind: 'docx', imported: 'text' })
    expect((await paras(txt.engine, txt.events)).map(textOf)).toEqual(['line one', 'line two'])

    const md = await open(enc('# Title\n\nSome **bold** [link](https://example.com)\n\n- one\n- two\n'), 'readme.md')
    expect(md.info.imported).toBe('markdown')
    const mp = await paras(md.engine, md.events)
    expect(mp.map(textOf)).toEqual(['Title', 'Some bold link', 'one', 'two'])
    expect(mp[0].ps.outline).toBe(0)
    expect(mp[2].marker?.text).toBe('•')
    const bold = mp[1].runs.find((r) => r.t === 'text' && r.text === 'bold')
    expect(bold?.t === 'text' && bold.s.b).toBe(true)

    // in the worker there is no DOMParser: the light parser reads the file
    const html = await open(enc('<!doctype html><title>T</title><h2>Web &amp; more</h2><p>Para <i>it</i><p>next<ol><li>a<li>b</ol>'), 'page.html')
    expect(html.info.imported).toBe('html')
    expect((await paras(html.engine, html.events)).map(textOf)).toEqual(['Web & more', 'Para it', 'next', 'a', 'b'])
  })

  test('SVG: a document holding the picture, at the size the file says', async () => {
    const svg = '<?xml version="1.0"?>\n<svg xmlns="http://www.w3.org/2000/svg" width="4in" height="2in" viewBox="0 0 400 200"><title>Logo &amp; mark</title><rect width="400" height="200" fill="#36c"/></svg>'
    const { engine, info, events } = await open(enc(svg), 'logo.svg')
    expect(info).toMatchObject({ kind: 'docx', imported: 'svg', name: 'logo.svg' })
    const img = (await paras(engine, events)).flatMap((p) => p.runs).find((r) => r.t === 'img') as { target: string; w: number; h: number; alt?: string }
    expect(img).toBeDefined()
    // 4 in × 2 in, in pt
    expect(img.w).toBeCloseTo(288, 0)
    expect(img.h).toBeCloseTo(144, 0)
    expect(img.alt).toBe('Logo & mark')
    const part = (await engine.call('part', [img.target])) as Blob
    expect(part.type).toBe('image/svg+xml')
    expect(await part.text()).toBe(svg)
    // saved as Word, the picture stays
    const again = await open((await engine.call('save', [])) as Blob)
    expect(again.info.imported).toBeUndefined()
    expect((await paras(again.engine, again.events)).flatMap((p) => p.runs).filter((r) => r.t === 'img')).toHaveLength(1)
    // not an SVG: why, then the text
    const bad = await open(enc('hello'), 'bad.svg')
    expect((await paras(bad.engine, bad.events)).map(textOf)).toEqual(['SVG picture not drawn: no <svg> element', 'hello'])
  })

  test('gzip-compressed plain files: .svgz, .csv.gz; other gzip files say so', async () => {
    const gz = (s: string) => Bun.gzipSync(enc(s))
    const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="20" height="10"/>'
    const z = await open(gz(svg), 'logo.svgz')
    expect(z.info).toMatchObject({ kind: 'docx', imported: 'svg', name: 'logo.svgz', size: gz(svg).length })
    const img = (await paras(z.engine, z.events)).flatMap((p) => p.runs).find((r) => r.t === 'img') as { target: string }
    expect(await ((await z.engine.call('part', [img.target])) as Blob).text()).toBe(svg)
    expect(await z.engine.call('plain.source', [])).toBe(svg)
    // the server may have unpacked it already (Content-Encoding)
    expect((await open(enc(svg), 'logo.svgz')).info.imported).toBe('svg')
    const csv = await open(new File([gz('a,b\n1,2\n')], 'rows.csv.gz', { type: 'application/gzip' }))
    expect(csv.info).toMatchObject({ kind: 'xlsx', imported: 'csv' })
    expect(csv.info.xlsx!.sheets.map((s) => s.name)).toEqual(['rows'])
    expect(await cells(csv.engine)).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
    await expect(open(gz('x'), 'backup.tar.gz')).rejects.toThrow('“backup.tar.gz” is a gzip file')
    await expect(open(gz('x'))).rejects.toThrow('The file is a gzip file')
  })

  test('no name: the type, then the content, tells the format', async () => {
    expect((await open(new Blob(['x,y\n1,2\n'], { type: 'text/csv' }))).info.imported).toBe('csv')
    expect((await open(new Blob(['# Not a heading'], { type: 'text/plain' }))).info.imported).toBe('text')
    expect((await open(enc('id,city,pop\n1,Hanoi,8.4\n2,Hue,0.65\n'))).info.imported).toBe('csv')
    expect((await open(enc('a\tb\n1\t2\n'))).info.imported).toBe('tsv')
    expect((await open(enc('<html><body><p>Hi</p></body></html>'))).info.imported).toBe('html')
    expect((await open(enc('<!-- hand made -->\n<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1 1"/>'))).info.imported).toBe('svg')
    expect((await open(new Blob(['<svg xmlns="http://www.w3.org/2000/svg"/>'], { type: 'image/svg+xml' }))).info.imported).toBe('svg')
    expect((await open(enc('Dear team,\nthe meeting moved, again.\nThanks'))).info.imported).toBe('text')
  })

  test('an Office name is not read as text; binary and empty files are not text', async () => {
    // e.g. a missing file served as the site's index.html
    await expect(open(enc('<!doctype html><p>Not found</p>'), 'report.docx')).rejects.toThrow(/web page/)
    await expect(open(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0]), 'chart.csv')).rejects.toThrow('“chart.csv” is a PNG image, not a text file')
    await expect(open(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]))).rejects.toThrow(/This is a PNG image/)
    // (a PDF is shown as it is)
    expect((await open(enc('%PDF-1.7\n%âãÏÓ\n1 0 obj\n<< /Type /Catalog >>\nendobj\n'), 'scan')).info.kind).toBe('pdf')
    await expect(open(new Uint8Array(0))).rejects.toThrow('The file is empty')
    // an empty .csv is an empty workbook
    expect((await open(new Uint8Array(0), 'empty.csv')).info.kind).toBe('xlsx')
  })

  test('a package named .csv still opens as the package', async () => {
    const { info: xlsx } = await open(new File(['a,b\n'], 'x.csv'))
    const saved = (await (await open(new File(['a,b\n'], 'x.csv'))).engine.call('save', [])) as Blob
    expect(xlsx.kind).toBe('xlsx')
    const { info } = await open(saved, 'mislabelled.csv')
    expect(info.kind).toBe('xlsx')
    expect(info.imported).toBeUndefined()
  })

  test('HTML table saved as .xls or served with Excel MIME opens as a workbook', async () => {
    const html = '<html><body><table><tr><th>Name</th><th>Qty</th></tr><tr><td>Alpha</td><td>1234.5</td></tr></table></body></html>'
    const byName = await open(enc(html), 'export.xls')
    expect(byName.info).toMatchObject({ kind: 'xlsx', imported: 'html', name: 'export.xls' })
    expect(byName.info.xlsx!.sheets.map((s) => s.name)).toEqual(['export'])
    expect(await cells(byName.engine)).toEqual([
      ['Name', 'Qty'],
      ['Alpha', '1234.5'],
    ])
    // number recognition keeps Qty numeric in the generated sheet
    const saved = (await byName.engine.call('save', [])) as Blob
    const again = await open(saved)
    expect(again.info.kind).toBe('xlsx')
    expect(await cells(again.engine)).toEqual([
      ['Name', 'Qty'],
      ['Alpha', '1234.5'],
    ])

    // served with Excel MIME type and no extension
    const byMime = await open(new Blob([html], { type: 'application/vnd.ms-excel' }))
    expect(byMime.info).toMatchObject({ kind: 'xlsx', imported: 'html' })
    expect(await cells(byMime.engine)).toEqual([
      ['Name', 'Qty'],
      ['Alpha', '1234.5'],
    ])

    // bare <table> (including larger than the 4 KB sniff head)
    const bigBare = '<table><tr><th>K</th><th>V</th></tr>' + '<tr><td>row</td><td>42</td></tr>'.repeat(200) + '</table>'
    const bare = await open(enc(bigBare), 'bare.xls')
    expect(bare.info).toMatchObject({ kind: 'xlsx', imported: 'html' })
    expect((await cells(bare.engine)).slice(0, 2)).toEqual([
      ['K', 'V'],
      ['row', '42'],
    ])

    // multiple tables become multiple sheets, and colspan/rowspan become merged cells
    const multi =
      '<table><caption>Summary</caption><tr><th colspan="2">Totals</th></tr><tr><td rowspan="2">North</td><td>10</td></tr><tr><td>20</td></tr></table>' +
      '<table><tr><td>Second</td><td>99</td></tr></table>'
    const wb = await open(enc(multi), 'report.xls')
    expect(wb.info.kind).toBe('xlsx')
    expect(wb.info.xlsx!.sheets.map((s) => s.name)).toEqual(['Summary', 'Sheet2'])
    await wb.engine.call('xlsx.load', [0])
    await sleep(50)
    const block0: any = await wb.engine.call('xlsx.block', [0, 0, 10])
    expect(block0.rows.map((r: any) => r.cells.map((c: any) => c[1]))).toEqual([
      ['Totals'],
      ['North', '10'],
      ['20'],
    ])
    const progress0 = wb.events.filter((e) => e.event === 'xlsx:progress' && e.data.merges).at(-1)
    expect(progress0?.data.merges).toEqual([
      { r0: 0, c0: 0, r1: 0, c1: 1 },
      { r0: 1, c0: 0, r1: 2, c1: 0 },
    ])
    await wb.engine.call('xlsx.load', [1])
    await sleep(50)
    const block1: any = await wb.engine.call('xlsx.block', [1, 0, 10])
    expect(block1.rows.map((r: any) => r.cells.map((c: any) => c[1]))).toEqual([['Second', '99']])

    // malformed overlapping rowspan + colspan never emits overlapping merges
    const overlap = await open(enc('<table><tr><td>a</td><td rowspan="2">b</td></tr><tr><td colspan="2">c</td></tr></table>'), 'overlap.xls')
    await overlap.engine.call('xlsx.load', [0])
    await sleep(50)
    const overlapProgress = overlap.events.filter((e) => e.event === 'xlsx:progress' && e.data.merges).at(-1)
    expect(overlapProgress?.data.merges).toEqual([{ r0: 0, c0: 1, r1: 1, c1: 1 }])

    // HTML named .doc still opens as a document, and HTML named .xlsx is still refused
    expect((await open(enc(html), 'page.doc')).info).toMatchObject({ kind: 'docx', imported: 'html' })
    await expect(open(enc(html), 'page.xlsx')).rejects.toThrow(/web page/)
  })

  test('HTML .xls handles short rows under rowspans and nested tables', async () => {
    // short row under a rowspan does not leak coverage into the following row
    const shortRowHtml =
      '<table><tr><td>a</td><td>b</td><td rowspan="2">c</td></tr><tr><td>x</td></tr><tr><td>1</td><td>2</td><td>3</td></tr></table>'
    const shortWb = await open(enc(shortRowHtml), 'short-row.xls')
    await shortWb.engine.call('xlsx.load', [0])
    await sleep(50)
    const shortBlock: any = await shortWb.engine.call('xlsx.block', [0, 0, 10])
    expect(shortBlock.rows.map((r: any) => r.cells.map((c: any) => [c[0], c[1]]))).toEqual([
      [
        [0, 'a'],
        [1, 'b'],
        [2, 'c'],
      ],
      [[0, 'x']],
      [
        [0, '1'],
        [1, '2'],
        [2, '3'],
      ],
    ])

    // empty row under mixed rowspans advances every active span
    const emptyRowHtml =
      '<table><tr><td rowspan="3">a</td><td>b</td><td rowspan="2">c</td></tr><tr></tr><tr><td>1</td><td>2</td></tr></table>'
    const emptyWb = await open(enc(emptyRowHtml), 'empty-row.xls')
    await emptyWb.engine.call('xlsx.load', [0])
    await sleep(50)
    const emptyBlock: any = await emptyWb.engine.call('xlsx.block', [0, 0, 10])
    expect(emptyBlock.rows.map((r: any) => r.cells.map((c: any) => [c[0], c[1]]))).toEqual([
      [
        [0, 'a'],
        [1, 'b'],
        [2, 'c'],
      ],
      [
        [1, '1'],
        [2, '2'],
      ],
    ])

    // single-column layout table wrapping a data table unwraps the inner table into columns
    const layoutHtml =
      '<table><tr><td><table><tr><th>Name</th><th>Qty</th></tr><tr><td>Alpha</td><td>12</td></tr></table></td></tr></table>'
    const layoutWb = await open(enc(layoutHtml), 'layout.xls')
    expect(await cells(layoutWb.engine)).toEqual([
      ['Name', 'Qty'],
      ['Alpha', '12'],
    ])

    // nested table inside a multi-column cell keeps tab/newline separators (compact and indented)
    const nestedHtml =
      '<table><tr><td>Order 1</td><td><table>\n  <tr>\n    <td>Name</td>\n    <td>Qty</td>\n  </tr>\n  <tr>\n    <td>Alpha</td>\n    <td>12</td>\n  </tr>\n</table></td></tr></table>'
    const nestedWb = await open(enc(nestedHtml), 'nested.xls')
    expect(await cells(nestedWb.engine)).toEqual([['Order 1', 'Name\tQty\nAlpha\t12']])
  })
})

describe('large plain documents', () => {
  const count = 150_000
  const importedText = (p: { runs: { text: string }[] }) => p.runs.map((r) => r.text).join('')

  test('Markdown keeps every paragraph beyond the browser function-argument limit', () => {
    const ps = markdownParas('# First\n\n' + 'paragraph\n\n'.repeat(count) + '# Last\n', false)
    expect(ps).toHaveLength(count + 2)
    expect(ps[0].heading).toBe(1)
    expect(importedText(ps[0])).toBe('First')
    expect(importedText(ps[1])).toBe('paragraph')
    expect(importedText(ps[count])).toBe('paragraph')
    expect(importedText(ps[count + 1])).toBe('Last')
  })

  test('HTML keeps every paragraph beyond the browser function-argument limit', () => {
    const ps = htmlParas('<h1>First</h1>' + '<p>paragraph</p>'.repeat(count) + '<h1>Last</h1>', false)
    expect(ps).toHaveLength(count + 2)
    expect(importedText(ps[0])).toBe('First')
    expect(importedText(ps[count])).toBe('paragraph')
    expect(importedText(ps[count + 1])).toBe('Last')
  })

  test('Markdown keeps a fenced code block with more lines than the function-argument limit', () => {
    const ps = markdownParas('```text\n' + 'line\n'.repeat(count) + '```\n\nAfter\n', false)
    expect(ps).toHaveLength(2)
    expect(importedText(ps[0]).split('line')).toHaveLength(count + 1)
    expect(importedText(ps[1])).toBe('After')
  })
})

describe('plain format detection', () => {
  const fmt = (name: string | undefined, type: string | undefined, s: string, whole = true) => plainFormat(name, type, enc(s), whole)

  test('extension first, then MIME type, then content', () => {
    expect(fmt('a.CSV', undefined, 'x')).toBe('csv')
    expect(fmt('a.tab', undefined, 'x')).toBe('tsv')
    expect(fmt('a.log', undefined, 'x')).toBe('text')
    expect(fmt('a.markdown', undefined, 'x')).toBe('markdown')
    expect(fmt('a.htm', undefined, 'x')).toBe('html')
    expect(fmt('a.svg', undefined, 'x')).toBe('svg')
    expect(fmt('a.svgz', undefined, 'x')).toBe('svg')
    expect(fmt('a.md.gz', undefined, '# x')).toBe('markdown')
    expect(plainFormat('a.svgz', undefined, Bun.gzipSync(enc('<svg/>')).subarray(0, 10), false)).toBe('svg')
    expect(plainFormat('a.tsv.gz', 'application/gzip', Bun.gzipSync(enc('a\tb')), true)).toBe('tsv')
    expect(fmt('pic', 'image/svg+xml', '<svg/>')).toBe('svg')
    expect(fmt(undefined, 'text/plain', '<?xml version="1.0"?><svg xmlns="http://www.w3.org/2000/svg"></svg>')).toBe('svg')
    expect(fmt(undefined, undefined, '<html><body><svg></svg></body></html>')).toBe('html')
    expect(fmt(undefined, undefined, '<svgs> is not a picture')).toBe('text')
    expect(fmt('a.txt', 'text/html', '<p>x</p>')).toBe('text')
    expect(fmt('export', 'text/csv; charset=utf-8', 'x')).toBe('csv')
    expect(fmt('export', 'application/octet-stream', 'a,b\n1,2')).toBe('csv')
    expect(fmt('a.xlsx', 'text/csv', 'a,b')).toBeNull()
    expect(fmt('a.key', undefined, 'x')).toBeNull()
  })

  test('a cut-off last line does not decide the column count', () => {
    expect(fmt(undefined, undefined, 'a,b,c\n1,2,3\n4,5', false)).toBe('csv')
    expect(fmt(undefined, undefined, 'a,b,c\n1,2,3\n4,5', true)).toBe('text')
  })
})

describe('SVG pictures', () => {
  const size = (attrs: string) => {
    const i = svgImage(`<svg ${attrs}></svg>`)
    return [i.w, i.h]
  }

  test('size: width / height in any unit, one of them with the viewBox ratio, the viewBox, else 300 × 150', () => {
    expect(size('width="200" height="100"')).toEqual([200, 100])
    expect(size('width="200px" height="75pt"')).toEqual([200, 100])
    const [w, h] = size('width="2cm" height="10mm"')
    expect(w).toBeCloseTo(75.59, 1)
    expect(h).toBeCloseTo(37.8, 1)
    expect(size("width='100%' height='100%' viewBox='0 0 50 25'")).toEqual([50, 25])
    expect(size('width="100" viewBox="0 0 50 25"')).toEqual([100, 50])
    expect(size('height="100" viewBox="0,0,50,25"')).toEqual([200, 100])
    expect(size('viewBox="-8 -8 16 16"')).toEqual([16, 16])
    expect(size('stroke-width="3"')).toEqual([300, 150])
    expect(size('width="0" height="auto"')).toEqual([300, 150])
    expect(() => svgImage('<p>no picture</p>')).toThrow('no <svg> element')
  })

  test('the root declares the namespaces it uses; the title is the alt text', () => {
    const bare = svgImage('<svg width="1" height="1"><use xlink:href="#a"/></svg>')
    expect(bare.svg).toBe('<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="1" height="1"><use xlink:href="#a"/></svg>')
    expect(bare.alt).toBe('SVG picture')
    const full = '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" data-x=">"><title>A &lt;b&gt;\n  c</title></svg>'
    expect(svgImage(full)).toMatchObject({ svg: full, alt: 'A <b> c' })
    expect(svgImage('<svg/>').svg).toBe('<svg xmlns="http://www.w3.org/2000/svg"/>')
  })
})

describe('text decoding', () => {
  test('BOMs, declared charset, UTF-8, else Windows-1252', () => {
    expect(decodeText(new Uint8Array([0xef, 0xbb, 0xbf, 0x61]))).toBe('a')
    expect(decodeText(new Uint8Array([0xff, 0xfe, 0x61, 0x00, 0xe9, 0x00]))).toBe('aé')
    expect(decodeText(new Uint8Array([0xfe, 0xff, 0x00, 0x61, 0x00, 0xe9]))).toBe('aé')
    expect(decodeText(enc('Hà Nội'))).toBe('Hà Nội')
    expect(decodeText(new Uint8Array([0x93, 0x63, 0x61, 0x66, 0xe9, 0x94]))).toBe('“café”')
    expect(decodeText(new Uint8Array([0xe9]), 'text/csv; charset=iso-8859-1')).toBe('é')
  })

  test('UTF-8 with a stray invalid byte stays UTF-8 (U+FFFD + warning); code-page text still falls back', async () => {
    const mixed = new Uint8Array([...enc('Họ tên,Địa chỉ\nNguyễn Văn Đức,Hà Nội\nx,caf'), 0xe9])
    const warnings: string[] = []
    expect(decodeText(mixed, undefined, undefined, (w) => warnings.push(w))).toBe('Họ tên,Địa chỉ\nNguyễn Văn Đức,Hà Nội\nx,caf\uFFFD')
    expect(warnings).toHaveLength(1)
    expect(warnings[0]).toMatch(/could not be read/i)

    // through Engine.open for plain text: emits one warning and keeps every valid UTF-8 character
    const { engine, events } = await open(mixed, 'notes.txt')
    expect((await paras(engine, events)).map(textOf)).toEqual(['Họ tên,Địa chỉ', 'Nguyễn Văn Đức,Hà Nội', 'x,caf\uFFFD'])
    const emitted = events.filter((e) => e.event === 'warning').map((e) => e.data.text)
    expect(emitted).toHaveLength(1)
    expect(emitted[0]).toMatch(/could not be read/i)

    // valid UTF-8 (even containing a literal U+FFFD) and Windows-1252 produce no warning
    const cleanWarnings: string[] = []
    expect(decodeText(enc('Hà Nội \uFFFD'), undefined, undefined, (w) => cleanWarnings.push(w))).toBe('Hà Nội \uFFFD')
    expect(decodeText(new Uint8Array([0x93, 0xc9, 0x94]), undefined, undefined, (w) => cleanWarnings.push(w))).toBe('“É”')
    expect(cleanWarnings).toEqual([])
  })
})

describe('HTML without a DOM', () => {
  test('implied end tags, entities, raw text, head', () => {
    const p = htmlToParas(
      '<html><head><title>T</title><style>p{color:red}</style><script>if (a<b) x()</script></head>' +
        '<body><h1>A&nbsp;&lt;b&gt; &#8211; &#x41;&eacute;&unknown;</h1><p>one<p>two<ul><li>x<li>y</ul>' +
        '<table><tr><td>c1<td>c2<tr><td>d1</table><pre>\n  kept\n  lines</pre></body></html>',
    )
    expect(p.map(textOf)).toEqual(['A\u00a0<b> – Aé&unknown;', 'one', 'two', 'x', 'y', 'c1\tc2', 'd1', 'kept\n  lines'])
    expect(p[0].heading).toBe(1)
    expect(p.slice(3, 5).map((x) => x.list)).toEqual(['bullet', 'bullet'])
  })

  test('inline styles, links, and no script links', () => {
    const p = htmlToParas(
      '<p><b>b</b><span style="font-weight:700; color: #FF0000; font-size:12pt">s</span><a href="https://x.y?a=1&amp;b=2">l</a>' +
        '<a href=" java\tscript:alert(1)">bad</a><a href=\'#top\'>top</a><font color="#00f" face="Georgia, serif">f</font></p>',
    )
    const runs = p[0].runs.filter((r) => r.t === 'text') as any[]
    expect(runs.map((r) => r.text)).toEqual(['b', 's', 'l', 'bad', 'top', 'f'])
    expect(runs[0].d).toEqual({ b: true })
    expect(runs[1].d).toEqual({ b: true, color: '#ff0000', sz: 12 })
    expect(runs[2].href).toBe('https://x.y?a=1&b=2')
    expect(runs[3].href).toBeUndefined()
    expect(runs[4].href).toBe('#top')
    expect(runs[5].d).toMatchObject({ color: '#0000ff', font: 'Georgia' })
  })

  test('text after the head, without <body>, is shown', () => {
    expect(htmlToParas('<head><title>x</title><p>shown').map(textOf)).toEqual(['shown'])
    expect(htmlToParas('<head><meta charset="utf-8">Loose text').map(textOf)).toEqual(['Loose text'])
  })

  test('tags in attribute values and stray "<"', () => {
    const root = parseHtml('<p title="a > b" data-x=\'<i>\'>1 < 2</p>') as any
    expect(root.childNodes[0].getAttribute('title')).toBe('a > b')
    expect(root.childNodes[0].childNodes[0].textContent).toBe('1 < 2')
  })
})

describe('long web pages are read once', () => {
  /** the result of `f`, which has to come within a second (the bound is wide: linear code needs a few milliseconds) */
  const quickly = <T>(f: () => T): T => {
    const from = performance.now()
    const out = f()
    expect(performance.now() - from).toBeLessThan(1000)
    return out
  }
  const textsOf = (ps: ReturnType<typeof htmlParas>) => ps.map((p) => p.runs.map((r) => r.text).join(''))

  // (each took the square of its length: 47 s for 400 kB of "<div ", 80 s of "<pre ")
  test('many start tags with no end', () => {
    for (const tag of ['<div ', '<pre ']) expect(textsOf(quickly(() => htmlParas('<p>a</p>' + tag.repeat(80_000), false)))).toEqual(['a'])
  })

  test('a diagram block of many "<" that close nothing', () => {
    const ps = quickly(() => htmlParas('<div class="mermaid">graph LR\n A --> B ' + '<'.repeat(200_000) + '</div>', false))
    expect(ps.length).toBeGreaterThan(0)
  })

  test('long style and size values', () => {
    const html = `<p style="background:${'rgb('.repeat(100_000)}">a</p><p><img width="5${' '.repeat(150_000)}x" src="data:image/png;base64,AA">b</p><p style="${'mso-list:'.repeat(40_000)}">c</p>`
    const ps = quickly(() => htmlToParas(html, false, { tables: true, layout: true }))
    expect(ps.map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join(''))).toEqual(['a', 'b', 'c'])
  })

  test('diagram blocks: the class in any quotes, a code block of a language, a tag without its end after one', () => {
    const drawn = (html: string) => htmlParas(html, false).filter((p) => p.image).length
    expect(drawn(`<DIV data-a="1" class='x mermaid'>graph LR<br>A --&gt; B</DIV>`)).toBe(1)
    expect(drawn('<pre>\n <code class="language-dot">digraph { a -> b }</code>\n</pre>')).toBe(1)
    expect(drawn('<div class="mermaid">graph LR\nA --> B <pre class="mermaid">graph LR\nC --> D</pre>')).toBe(1)
  })
})
