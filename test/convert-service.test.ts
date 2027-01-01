import { afterAll, describe, expect, test } from 'bun:test'
import { existsSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { gzipSync } from 'node:zlib'
import { BusyError, convert, ConvertError, Converter, createHandler, findFonts, pageRanges, TimeoutError, withGenerics } from '../packages/convert/src/index'
import { encryptAgile, encryptStandard } from './encrypt'
import { bareDocx, para, table, wordPart } from './docx-builder'
import { placesDocx } from './docx-places-builder'
import { EMU_CM, geom, picture, shape, solid, txbx } from './shapes-fixtures'
import { testFont } from './font-builder'
import { book, rows } from './xlsx-builder'
import { printBook, row } from './xlsx-print-builder'
import { rowsToXlsx } from '../src/core/convert'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'

const S = (n: string) => new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/${n}`))
const text = (d: Uint8Array) => new TextDecoder().decode(d)

/** a CSV that takes the engine a few seconds */
const bigCsv = () => {
  const rows: string[] = ['a,b,c,d']
  for (let i = 0; i < 600_000; i++) rows.push(`${i},name ${i},${i * 1.5},x`)
  return new TextEncoder().encode(rows.join('\n'))
}

describe('convert', () => {
  test('legacy and other formats to the Office file they open as', async () => {
    for (const [file, ext, from] of [
      ['sample.doc', 'docx', 'doc'],
      ['sample.xls', 'xlsx', 'xls'],
      ['sample.ppt', 'pptx', 'ppt'],
      ['sample.odt', 'docx', 'odt'],
      ['sample.key', 'pptx', 'keynote'],
      ['sample.md', 'docx', 'markdown'],
      ['sample.csv', 'xlsx', 'csv'],
    ] as const) {
      const r = await convert(S(file), { name: file })
      expect(r.name).toBe(file.replace(/\.\w+$/, `.${ext}`))
      expect(r.kind).toBe(ext)
      expect(r.from).toBe(from)
      // a real package of that kind: it opens again
      const again = await convert(r.data, { name: r.name })
      expect(again.kind).toBe(ext)
      expect(again.from).toBeUndefined()
    }
  })

  test('documents as text, Markdown and HTML', async () => {
    const md = text((await convert(S('sample.doc'), { name: 'sample.doc', to: 'md' })).data)
    expect(md).toContain('# Highlights')
    expect(md).toContain('[example.com](https://example.com/)')
    const html = await convert(S('sample.md'), { name: 'notes.md', to: 'html' })
    expect(html.type).toStartWith('text/html')
    expect(text(html.data)).toContain('<title>notes</title>')
    expect(text((await convert(S('sample.pptx'), { name: 'deck.pptx', to: 'txt' })).data)).toStartWith('Slide 1\n')
  })

  test('text, Markdown and HTML have the headers, footers and notes of a document (#402)', async () => {
    const doc = new Uint8Array(await (await placesDocx()).arrayBuffer())
    const as = async (to: 'txt' | 'md' | 'html') => text((await convert(doc, { name: 'a.docx', to })).data)
    const txt = await as('txt')
    expect(txt).toStartWith('HEADERWORD top \nHEADERBOXWORD\n\nBODYWORD starts the body. \nA clause with a note[1] and an endnote[i].\n')
    expect(txt).toEndWith('Body end.\n\nFOOTERWORD bottom\n\n----------\n[1] The FOOTNOTEWORD text.\n[i] The ENDNOTEWORD text.\n')
    const md = await as('md')
    expect(md).toStartWith('HEADERWORD top\n\nHEADERBOXWORD\n\nBODYWORD starts the body.\n\nA clause with a note[^1] and an endnote[^e1].\n')
    expect(md).toEndWith('Body end.\n\nFOOTERWORD bottom\n\n[^1]: The FOOTNOTEWORD text.\n\n[^e1]: The ENDNOTEWORD text.\n')
    const html = await as('html')
    expect(html).toContain('<body>\n<header>\n<p>HEADERWORD top</p>\n<p>HEADERBOXWORD</p>\n</header>\n<p>BODYWORD starts the body.</p>\n<p>A clause with a note<a href="#note-foot-1" id="noteref-foot-1"><sup>1</sup></a> and an endnote<a href="#note-end-1" id="noteref-end-1"><sup>i</sup></a>.</p>')
    expect(html).toContain('<p>Body end.</p>\n<footer>\n<p>FOOTERWORD bottom</p>\n</footer>\n<hr>\n<div class="note" id="note-foot-1"><a href="#noteref-foot-1">1 ↩</a><div>\n<p>The FOOTNOTEWORD text.</p>\n</div></div>\n<div class="note" id="note-end-1"><a href="#noteref-end-1">i ↩</a><div>\n<p>The ENDNOTEWORD text.</p>\n</div></div>\n</body>')
  })

  test('the footnotes of a Markdown file are in what it is written as', async () => {
    const md = new TextEncoder().encode('The price[^tax] is fixed[^2].\n\n[^tax]: Without tax.\n\n[^2]: For a year.\n')
    const as = async (to: 'txt' | 'md' | 'html') => text((await convert(md, { name: 'notes.md', to })).data)
    expect(await as('txt')).toBe('The price[1] is fixed[2].\n\n----------\n[1] Without tax.\n[2] For a year.\n')
    expect(await as('md')).toBe('The price[^1] is fixed[^2].\n\n[^1]: Without tax.\n\n[^2]: For a year.\n')
    expect(await as('html')).toContain('<div class="note" id="note-foot-2"><a href="#noteref-foot-2">2 ↩</a><div>\n<p>For a year.</p>\n</div></div>\n</body>')
  })

  test('notes have the numbers their sections set; the pictures of headers and notes are there too', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const sect = '<w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numRestart w:val="eachSect"/></w:footnotePr>'
    const body = [1, 2].map((id) => `<w:p>${id > 1 ? '' : `<w:pPr><w:sectPr>${sect}</w:sectPr></w:pPr>`}<w:r><w:t>text</w:t></w:r><w:r><w:footnoteReference w:id="${id}"/></w:r></w:p>`).join('')
    const shown = (name: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rImg" Type="${REL}/image" Target="media/${name}"/></Relationships>`
    const parts = {
      sectPr: `<w:headerReference w:type="default" r:id="rIdH"/>${sect}`,
      files: {
        'word/header1.xml': wordPart('hdr', `<w:p>${picture()}</w:p>`),
        'word/_rels/header1.xml.rels': shown('head.png'),
        'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${para('first')}</w:footnote><w:footnote w:id="2">${para('second')}<w:p>${picture()}</w:p></w:footnote>`),
        'word/_rels/footnotes.xml.rels': shown('note.png'),
        'word/media/head.png': 'HEAD',
        'word/media/note.png': 'NOTE',
      },
      rels: `<Relationship Id="rIdN" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/>`,
      types: '<Default Extension="png" ContentType="image/png"/>',
    }
    const doc = new Uint8Array(await (await bareDocx(body, parts)).arrayBuffer())
    const as = async (to: 'txt' | 'md' | 'html') => text((await convert(doc, { name: 'a.docx', to })).data)
    expect(await as('txt')).toBe('text[a]\ntext[a#2]\n\n----------\n[a] first\n[a#2] second\n')
    const [md, html] = [await as('md'), await as('html')]
    for (const name of ['HEAD', 'NOTE']) for (const out of [md, html]) expect(out).toContain(`data:image/png;base64,${btoa(name)}`)
    expect(html).toContain('<a href="#noteref-foot-2">a ↩</a><div>\n<p>second</p>\n<p><img')
    // notes that cannot be read cost the document its notes, and that is said
    const damaged = await bareDocx(body, { ...parts, files: { ...parts.files, 'word/header1.xml': wordPart('hdr', para('Head')), 'word/footnotes.xml': '<w:footnotes' } })
    const r = await convert(new Uint8Array(await damaged.arrayBuffer()), { name: 'a.docx', to: 'txt' })
    expect(text(r.data)).toBe('Head\n\ntexta\ntexta\n')
    expect(r.warnings).toEqual(['The footnotes and endnotes could not be read: Empty XML document'])
  })

  test('a web page says the language of a document, and none for one built from a plain file', async () => {
    const doc = new Uint8Array(await (await bareDocx(para('Xin chào'), { rPrDefault: '<w:lang w:val="vi-VN"/>' })).arrayBuffer())
    expect(text((await convert(doc, { name: 'a.docx', to: 'html' })).data)).toStartWith('<!doctype html>\n<html lang="vi-VN">')
    expect(text((await convert(S('sample.md'), { name: 'notes.md', to: 'html' })).data)).toStartWith('<!doctype html>\n<html><head>')
  })

  test('a web page has the color of a document\'s pages, with text that can be read on it (#763)', async () => {
    const at = async (color: string) => {
      const files = { 'word/document.xml': wordPart('document', `<w:background w:color="${color}"/><w:body>${para('Invitation')}</w:body>`) }
      const doc = new Uint8Array(await (await bareDocx('', { settings: '<w:displayBackgroundShape/>', files })).arrayBuffer())
      return text((await convert(doc, { name: 'a.docx', to: 'html' })).data)
    }
    expect(await at('1F3864')).toContain('html{background:#1f3864}body{color:#ffffff}a{color:inherit}code,pre{color:#222}')
    expect(await at('FFF2CC')).toContain('html{background:#fff2cc}[style')
    expect(await at('auto')).not.toContain('html{')
  })

  test('over the color of the pages, what is filled keeps its fill (#763)', async () => {
    const shd = (hex: string) => `<w:shd w:val="clear" w:fill="${hex}"/>`
    const run = (t: string, rPr: string) => `<w:r><w:rPr>${rPr}</w:rPr><w:t>${t}</w:t></w:r>`
    const item = (t: string, fill = '') => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${fill && shd(fill)}</w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`
    const body =
      `<w:p><w:pPr>${shd('FFFFFF')}</w:pPr>${run('light', '<w:color w:val="1F3864"/>')}</w:p><w:p>${run('a', '')}${run('b', shd('000080'))}${run('c', '<w:highlight w:val="yellow"/>')}</w:p>` +
      table([['x', '']], { tcPr: (_, c) => (c ? '' : shd('DDEEFF')) }) + item('one') + item('two', 'EEEEEE') +
      `<w:p>${shape(EMU_CM, EMU_CM, geom('rect') + solid('FFFFFF'), txbx('box'))}</w:p>`
    const at = async (color: string) => {
      const files = {
        'word/document.xml': wordPart('document', `<w:background w:color="${color}"/><w:body>${body}</w:body>`),
        'word/numbering.xml': wordPart('numbering', '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'),
      }
      const rels = '<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
      const types = '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
      const doc = new Uint8Array(await (await bareDocx('', { settings: '<w:displayBackgroundShape/>', files, rels, types })).arrayBuffer())
      return text((await convert(doc, { name: 'a.docx', to: 'html' })).data).split('<body>')[1]
    }
    const html = await at('1F3864')
    expect(html).toContain('<p style="background:#ffffff;color:#000000"><span style="color:#1f3864">light</span></p>')
    expect(html).toContain('<p>a<span style="background:#000080;color:#ffffff">b</span><span style="background:#ffff00;color:#000000"><span style="background:#ffff00">c</span></span></p>')
    expect(html).toContain('<td style="background:#ddeeff;color:#000000">x</td>')
    expect(html).toContain('<ol>\n<li>one</li>\n<li><div style="background:#eeeeee;color:#000000">two</div></li></ol>')
    expect(html).toContain('<div class="box" style="background:#ffffff;color:#000000">\n<p>box</p>\n</div>')
    // white pages: the same fills, as light text cannot be read without its own (#1364); a white box needs none
    const white = await at('auto')
    for (const filled of ['<p style="background:#ffffff', '<span style="background:#000080;color:#ffffff">b</span>', '<td style="background:#ddeeff;color:#000000">x</td>', '<div style="background:#eeeeee;color:#000000">two</div>']) expect(white).toContain(filled)
    expect(white).toContain('</ol>\n<p>box</p>')
  })

  test('a workbook as CSV: formulas the file has no value for are computed', async () => {
    const r = await convert(S('sample.xlsx'), { name: 'sales.xlsx', to: 'csv' })
    expect(r.name).toBe('sales.csv')
    const rows = text(r.data).replace(/^﻿/, '').split('\r\n')
    expect(rows[2]).toStartWith('North,2026-01-16,195,$21.20,"4,134.00"')
    const tsv = await convert(S('sample.xlsx'), { name: 'sales.xlsx', to: 'tsv', sheet: 0 })
    expect(text(tsv.data)).toContain('North\t2026-01-16')
  })

  test('formats a kind cannot be written as are refused', async () => {
    const e = await convert(S('sample.pptx'), { to: 'csv' }).catch((e) => e)
    expect(e).toBeInstanceOf(ConvertError)
    expect(e.code).toBe('unsupported')
    expect(await convert(S('sample.xlsx'), { to: 'csv', sheet: 'No such sheet' }).catch((e) => e.code)).toBe('unsupported')
    expect(await convert(S('sample.xlsx'), { to: 'csv', sheet: 0.5 }).catch((e) => e.code)).toBe('unsupported')
  })

  test('a sheet is asked for by its name, also one that is a number; else by its index', async () => {
    const wb = new Uint8Array(await (await book({ sheets: ['2023', '2024', '1', 'Notes'].map((name) => ({ name, rows: rows([[`sheet ${name}`]]) })) })).arrayBuffer())
    const csv = async (sheet: string | number) => text((await convert(wb, { name: 'years.xlsx', to: 'csv', sheet })).data).trim()
    expect(await csv('2024')).toBe('sheet 2024')
    expect(await csv('1')).toBe('sheet 1')
    expect(await csv('Notes')).toBe('sheet Notes')
    // no sheet of that name: the index, from 0
    expect(await csv('0')).toBe('sheet 2023')
    expect(await csv(3)).toBe('sheet Notes')
    expect(await convert(wb, { name: 'years.xlsx', to: 'csv', sheet: '7' }).catch((e) => e.code)).toBe('unsupported')
  })

  test('what is written, and what a gzip-compressed file unpacks to, is limited', async () => {
    expect(await convert(S('sample.xlsx'), { to: 'csv', maxOutput: 100 }).catch((e) => e.code)).toBe('too-large')
    // a blank cell formatted far away is no text: the CSV is as small as the cells in use
    const engine = new Engine(() => {})
    await engine.open(await rowsToXlsx([['x']], 'S'), {})
    await engine.call('xlsx.format', [0, { r0: 1048575, c0: 16383, r1: 1048575, c1: 16383 }, { b: true }])
    const sparse = new Uint8Array(await ((await engine.call('save', [])) as Blob).arrayBuffer())
    expect(text((await convert(sparse, { to: 'csv' })).data)).toBe('x\r\n')
    expect(await convert(S('sample.docx'), { to: 'html', maxOutput: 1000 }).catch((e) => e.code)).toBe('too-large')
    const gz = new Uint8Array(gzipSync(new Uint8Array(4 * 1024 * 1024).fill(0x41)))
    expect((await convert(gz, { name: 'a.csv.gz', maxUnpacked: 1024 * 1024 }).catch((e) => e)).message).toContain('too large')
    expect((await convert(gz, { name: 'a.csv.gz' })).kind).toBe('xlsx')
  })
})

describe('Converter', () => {
  const pool = new Converter({ workers: 2, timeout: 1500 })
  afterAll(() => pool.close())

  test('converts on worker threads', async () => {
    const [a, b, c] = await Promise.all([pool.convert(S('sample.doc'), { name: 'a.doc' }), pool.convert(S('sample.xls'), { name: 'b.xls', to: 'csv' }), pool.convert(S('sample.odp'), { name: 'c.odp' })])
    expect([a.name, b.name, c.name]).toEqual(['a.docx', 'b.csv', 'c.pptx'])
    expect(a.data).toBeInstanceOf(Uint8Array)
    expect((await convert(a.data, { name: a.name })).kind).toBe('docx')
    // errors keep their kind across the thread
    expect(await pool.convert(S('sample.pptx'), { to: 'csv' }).catch((e) => e)).toBeInstanceOf(ConvertError)
  })

  test('a conversion past the time limit ends its thread; the next one gets a new thread', async () => {
    const e = await pool.convert(bigCsv(), { name: 'big.csv' }).catch((e) => e)
    expect(e).toBeInstanceOf(TimeoutError)
    expect(pool.load.running).toBe(0)
    expect((await pool.convert(S('sample.doc'), { name: 'a.doc' })).name).toBe('a.docx')
  })

  test('a caller giving up ends its conversion', async () => {
    const ac = new AbortController()
    const p = pool.convert(bigCsv(), { name: 'big.csv', signal: ac.signal })
    setTimeout(() => ac.abort(new Error('gave up')), 100)
    expect((await p.catch((e) => e)).message).toBe('gave up')
    expect(pool.load.running).toBe(0)
  })

  test('a Node Buffer sharing its memory is converted, and left as it was', async () => {
    const doc = S('sample.doc')
    const shared = Buffer.alloc(doc.length + 64)
    shared.set(doc, 32)
    const view = shared.subarray(32, 32 + doc.length)
    expect((await pool.convert(view, { name: 'a.doc' })).name).toBe('a.docx')
    expect(Buffer.compare(view, doc)).toBe(0)
  })

  test('a full queue refuses more; so does more input than the byte budget', async () => {
    const budget = new Converter({ workers: 1, bytes: 1024, timeout: 0 })
    try {
      const ac = new AbortController()
      const first = budget.convert(bigCsv(), { signal: ac.signal }).catch(() => {})
      expect(await budget.convert(S('sample.doc')).catch((e) => e)).toBeInstanceOf(BusyError)
      ac.abort()
      await first
      // nothing running: one file is taken, whatever its size
      expect((await budget.convert(S('sample.doc'))).kind).toBe('docx')
    } finally {
      await budget.close()
    }
  })

  test('a full queue refuses more', async () => {
    const small = new Converter({ workers: 1, queue: 1, timeout: 0 })
    try {
      const ac = new AbortController()
      const first = small.convert(bigCsv(), { signal: ac.signal }).catch(() => {})
      const second = small.convert(S('sample.doc')).catch(() => {})
      expect(await small.convert(S('sample.doc')).catch((e) => e)).toBeInstanceOf(BusyError)
      ac.abort()
      await Promise.all([first, second])
    } finally {
      await small.close()
    }
  })
})

describe('HTTP service', () => {
  // (no font files: text is set in Helvetica, the same on every machine)
  const converter = new Converter({ workers: 0, fonts: [] })
  const handle = createHandler(converter, { maxBytes: 1024 * 1024, maxFiles: 3, version: '9.9.9' })
  const form = (files: [string, Uint8Array][], fields: Record<string, string> = {}) => {
    const fd = new FormData()
    for (const [name, data] of files) fd.append('files', new File([data as BlobPart], name))
    for (const [k, v] of Object.entries(fields)) fd.append(k, v)
    return fd
  }
  const post = (path: string, body: BodyInit, headers: Record<string, string> = {}) => handle(new Request(`http://x${path}`, { method: 'POST', body, headers }))

  test('health and version, as Gotenberg answers them', async () => {
    const health = await handle(new Request('http://x/health'))
    expect(((await health.json()) as { status: string }).status).toBe('up')
    expect(await (await handle(new Request('http://x/version'))).text()).toBe('9.9.9')
  })

  test('one file gives the file', async () => {
    const res = await post('/convert', form([['report.doc', S('sample.doc')]]))
    expect(res.status).toBe(200)
    expect(res.headers.get('content-type')).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    expect(res.headers.get('content-disposition')).toContain('filename="report.docx"')
    expect(res.headers.get('gotenberg-trace')).toBeTruthy()
  })

  test('several files give a ZIP; Gotenberg-Output-Filename names it, Gotenberg-Trace comes back', async () => {
    const res = await post('/convert', form([['a.odt', S('sample.odt')], ['a.rtf', S('sample.rtf')], ['b.ods', S('sample.ods')]]), { 'Gotenberg-Output-Filename': 'out', 'Gotenberg-Trace': 't-1' })
    expect(res.status).toBe(200)
    expect(res.headers.get('content-disposition')).toContain('filename="out.zip"')
    expect(res.headers.get('gotenberg-trace')).toBe('t-1')
    const zip = await ZipArchive.open(new BlobSource(await res.blob()))
    expect(zip.list().map((e) => e.name).sort()).toEqual(['a (2).docx', 'a.docx', 'b.xlsx'])
    // names that differ only in case are two files too
    const cased = await post('/convert', form([['Report.md', S('sample.md')], ['report.md', S('sample.md')]], { to: 'txt' }))
    const both = await ZipArchive.open(new BlobSource(await cased.blob()))
    expect(both.list().map((e) => e.name).sort()).toEqual(['Report.txt', 'report (2).txt'])
  })

  test('a file of a batch refused: the others are given up; a PDF file is refused before the pool is asked', async () => {
    const one = new Converter({ workers: 1, queue: 0, timeout: 0 })
    try {
      const h = createHandler(one)
      const busy = h(new Request('http://x/convert', { method: 'POST', body: form([['big.csv', bigCsv()], ['a.doc', S('sample.doc')]]) }))
      expect((await busy).status).toBe(503)
      expect(one.load.running).toBe(0)
      const ac = new AbortController()
      const running = one.convert(bigCsv(), { signal: ac.signal }).catch(() => {})
      // (not 503: what the bytes say is answered while every thread is busy)
      expect((await h(new Request('http://x/forms/libreoffice/convert', { method: 'POST', body: form([['a.pdf', new TextEncoder().encode('%PDF-1.4\n%%EOF\n')]]) }))).status).toBe(400)
      ac.abort()
      await running
    } finally {
      await one.close()
    }
  })

  test('the file as the body, its name and format in the query', async () => {
    const res = await post('/convert?to=csv&name=sales.xlsx', S('sample.xlsx') as BodyInit)
    expect(res.headers.get('content-disposition')).toContain('filename="sales.csv"')
    expect(await res.text()).toContain('North,2026-01-16')
  })

  test('errors', async () => {
    const status = async (res: Promise<Response>) => (await res).status
    expect(await status(post('/convert', form([['a.docx', S('sample.docx')]], { to: 'nope' })))).toBe(400)
    expect(await status(post('/convert', form([['a.pptx', S('sample.pptx')]], { to: 'csv' })))).toBe(400)
    expect(await status(post('/convert', form([['a.docx', new TextEncoder().encode('PK\x03\x04 not a zip')]])))).toBe(422)
    expect(await status(post('/convert', form([['a.docx', new Uint8Array(2 * 1024 * 1024)]])))).toBe(413)
    expect(await status(post('/convert', form([['a', S('sample.md')], ['b', S('sample.md')], ['c', S('sample.md')], ['d', S('sample.md')]])))).toBe(400)
    expect(await status(post('/convert', new FormData()))).toBe(400)
    expect(await status(handle(new Request('http://x/convert')))).toBe(405)
    expect(await status(handle(new Request('http://x/nope')))).toBe(404)
  })
})

describe('office-convert', () => {
  const dir = mkdtempSync(`${tmpdir()}/office-convert-`)
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  const CLI = `${import.meta.dir}/../packages/convert/src/cli.ts`
  // (spawnSync holds the thread: a test's own time can't stop it, the process is stopped instead)
  const run = (...args: string[]) => {
    const p = Bun.spawnSync(['bun', CLI, ...args], { cwd: dir, timeout: 60_000 })
    return { code: p.exitCode, err: p.stderr.toString(), out: p.stdout }
  }

  test('in out, and an output that exists is not taken for an input', () => {
    writeFileSync(`${dir}/in.doc`, S('sample.doc'))
    expect(run('in.doc', 'out.docx').code).toBe(0)
    expect(existsSync(`${dir}/out.docx`)).toBe(true)
    const again = run('--force', 'in.doc', 'out.docx')
    expect(again.code).toBe(2)
    expect(again.err).toContain('--out out.docx')
    expect(run('in.doc', '-o', 'out.docx').err).toContain('exists (--force overwrites it)')
    expect(run('in.doc', '-o', 'out.docx', '--force').code).toBe(0)
    // two files that exist are two inputs
    writeFileSync(`${dir}/second.md`, S('sample.md'))
    expect(run('in.doc', 'second.md', '-t', 'txt').code).toBe(0)
    expect(existsSync(`${dir}/in.txt`) && existsSync(`${dir}/second.txt`)).toBe(true)
  })

  test('an input is never overwritten, under any name', () => {
    writeFileSync(`${dir}/src.doc`, S('sample.doc'))
    symlinkSync(`${dir}/src.doc`, `${dir}/alias.txt`)
    const r = run('src.doc', '-t', 'txt', '-o', 'alias.txt', '--force')
    expect(r.code).toBe(1)
    expect(r.err).toContain('is one of the inputs')
    expect(Buffer.compare(readFileSync(`${dir}/src.doc`), S('sample.doc'))).toBe(0)
    // stdin read from the file being written
    const p = Bun.spawnSync(['bun', CLI, '-', '--name', 'src.doc', '-t', 'txt', '-o', 'src.doc', '--force'], { cwd: dir, stdin: Bun.file(`${dir}/src.doc`) })
    expect(p.exitCode).toBe(1)
    expect(p.stderr.toString()).toContain('is one of the inputs')
    expect(Buffer.compare(readFileSync(`${dir}/src.doc`), S('sample.doc'))).toBe(0)
  })

  test('an extension that cannot be written is refused, with the formats that can; a directory that is not there is made (#406)', () => {
    writeFileSync(`${dir}/n.txt`, 'hello')
    for (const args of [['n.txt', '-o', 'result.doc'], ['n.txt', 'result.odt'], ['n.txt', 'result.xyz'], ['n.txt', '-o', 'result.rtf']]) {
      const r = run(...args)
      expect(r.code).toBe(2)
      expect(r.err).toContain('cannot be written. The formats that can: docx, xlsx, pptx, pdf, txt, md, html, csv, tsv')
      expect(existsSync(`${dir}/${args.at(-1)}`)).toBe(false)
    }
    expect(existsSync(`${dir}/n.docx`)).toBe(false)
    // (--to says the format: the name may be any)
    expect(run('n.txt', '-t', 'docx', '-o', 'result.bin').code).toBe(0)
    expect(run('n.txt', '-o', 'made/deeper/').code).toBe(0)
    expect(existsSync(`${dir}/made/deeper/n.docx`)).toBe(true)
    expect(run('n.txt', '-o', 'other/place/out.md').code).toBe(0)
    expect(existsSync(`${dir}/other/place/out.md`)).toBe(true)
    const file = run('n.txt', '-o', 'n.txt/')
    expect(file.code).toBe(2)
    expect(file.err).toContain('n.txt/ is not a directory')
    const under = run('n.txt', '-o', 'n.txt/r.docx')
    expect(under.code).toBe(1)
    expect(under.err).toContain('n.txt is not a folder')
    expect(existsSync(`${dir}/n.docx`)).toBe(false)
  }, 60_000)

  // (the big file takes the engine 4 to 6 seconds, a test has 5 by default: the time is this test's own)
  test('to stdout, whole', () => {
    writeFileSync(`${dir}/big.csv`, bigCsv())
    const r = run('big.csv', '-o', '-', '--timeout', '0')
    expect(r.code).toBe(0)
    expect(r.out.length).toBeGreaterThan(1_000_000)
    expect(r.out.subarray(0, 2).toString('latin1')).toBe('PK')
  }, 60_000)
})

describe('PDF', () => {
  const dir = mkdtempSync(`${tmpdir()}/office-convert-pdf-`)
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  // a font named as the sample's text asks (Calibri), written to a file: fonts are declared by their paths
  writeFileSync(`${dir}/calibri.ttf`, testFont({ family: 'Calibri', advance: 500 }))
  const fonts = [{ family: 'Calibri', src: `${dir}/calibri.ttf` }]
  const latin1 = (b: Uint8Array) => new TextDecoder('latin1').decode(b)
  const count = (pdf: Uint8Array) => Number(/\/Count (\d+)/.exec(latin1(pdf))?.[1])

  test('a presentation (also a .ppt, .odp, Keynote or Visio file) as a PDF, its text in the fonts given', async () => {
    const r = await convert(S('sample.pptx'), { to: 'pdf', name: 'deck.pptx', fonts })
    expect(r).toMatchObject({ name: 'deck.pdf', type: 'application/pdf', ext: 'pdf', kind: 'pptx' })
    expect(latin1(r.data.subarray(0, 8))).toBe('%PDF-1.7')
    expect(count(r.data)).toBe(5)
    expect(latin1(r.data)).toMatch(/\/BaseFont\/[A-Z]{6}\+Calibri/)
    for (const f of ['sample.ppt', 'sample.odp', 'sample.key', 'sample.vsdx']) expect(count((await convert(S(f), { to: 'pdf', name: f, fonts })).data)).toBeGreaterThan(0)
  })

  test('the slides asked for; one that is not there is refused', async () => {
    expect(count((await convert(S('sample.pptx'), { to: 'pdf', fonts, slides: [1, 2] })).data)).toBe(2)
    expect(await convert(S('sample.pptx'), { to: 'pdf', fonts, slides: [9] }).catch((e) => e.code)).toBe('unsupported')
    expect(pageRanges('1-3, 5')).toEqual([0, 1, 2, 4])
    expect(pageRanges('3-1')).toBeNull()
    expect(pageRanges('1-1000000000')).toBeNull()
  })

  // (four files laid out and written: 3.6 s on the test VM, past the 5 s a test has by default when the machine is busy)
  test('a workbook (also a .xls, .ods or .csv file) as a PDF: the sheets shown, or the one named; the pages asked for', async () => {
    const pages = (pdf: Uint8Array) => latin1(pdf).match(/\/Type\/Page\b/g)?.length ?? 0
    const r = await convert(S('sample.xlsx'), { to: 'pdf', name: 'sales.xlsx', fonts })
    expect(r).toMatchObject({ name: 'sales.pdf', type: 'application/pdf', ext: 'pdf', kind: 'xlsx' })
    expect(latin1(r.data)).toMatch(/\/BaseFont\/[A-Z]{6}\+Calibri/)
    const all = pages(r.data)
    // the Sales sheet, its notes, 5,000 rows of data
    expect(all).toBeGreaterThan(100)
    const notes = await convert(S('sample.xlsx'), { to: 'pdf', fonts, sheet: 'Notes' })
    expect(pages(notes.data)).toBe(1)
    expect(pages((await convert(S('sample.xlsx'), { to: 'pdf', fonts, slides: [0, 2] })).data)).toBe(2)
    expect(await convert(S('sample.xlsx'), { to: 'pdf', fonts, slides: [all] }).catch((e) => e.code)).toBe('unsupported')
    expect(await convert(S('sample.xlsx'), { to: 'pdf', fonts, sheet: 'Nope' }).catch((e) => e.code)).toBe('unsupported')
    for (const f of ['sample.xls', 'sample.ods', 'sample.csv']) expect(pages((await convert(S(f), { to: 'pdf', name: f, fonts })).data)).toBeGreaterThan(0)
  }, 30_000)

  test('the time zone dates are written in: a workbook\'s header, the request\'s mistake when it is not a zone', async () => {
    const hf = '<headerFooter><oddHeader>&amp;T</oddHeader></headerFooter>'
    const wb = await printBook({ sheets: [{ name: 'A', rows: row(1, ['x']), tail: hf }] })
    const bytes = new Uint8Array(await wb.arrayBuffer())
    const header = async (timeZone?: string) => {
      const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
      const r = await convert(bytes, { name: 'a.xlsx', to: 'pdf', fonts, ...(timeZone ? { timeZone } : {}) })
      const doc = await pdfjs.getDocument({ data: r.data.slice(), useSystemFonts: false, isEvalSupported: false }).promise
      const tc = await (await doc.getPage(1)).getTextContent()
      await doc.destroy()
      return tc.items.map((x) => ('str' in x ? x.str : '')).join('').replace(/\s/g, '')
    }
    const clock = (timeZone: string) => new Intl.DateTimeFormat('en-US', { hour: 'numeric', minute: '2-digit', timeZone }).format(new Date()).replace(/\s/g, '')
    // two zones 25 hours apart never read the same time; each reads the clock of its own zone (a minute may turn meanwhile)
    for (const zone of ['Pacific/Kiritimati', 'Pacific/Pago_Pago']) {
      const before = clock(zone)
      const shown = await header(zone)
      expect([before, clock(zone)]).toContain(shown.replace('x', ''))
    }
    // a zone that is not one: refused, by the function and by the service (400, also when asked of a workbook that has no header)
    expect(await convert(bytes, { name: 'a.xlsx', to: 'pdf', fonts, timeZone: 'Mars/Olympus' }).catch((e) => e.code)).toBe('unsupported')
    expect(await convert(S('sample.docx'), { to: 'pdf', fonts, timeZone: '' }).catch((e) => e.code)).toBe('unsupported')
    const handle = createHandler(new Converter({ workers: 0, fonts }))
    const post = (file: string, data: Uint8Array, fields: Record<string, string>) => {
      const fd = new FormData()
      fd.append('files', new File([data as BlobPart], file))
      for (const [k, v] of Object.entries(fields)) fd.append(k, v)
      return handle(new Request('http://x/convert', { method: 'POST', body: fd }))
    }
    const bad = await post('a.xlsx', bytes, { to: 'pdf', timeZone: 'Mars/Olympus' })
    expect(bad.status).toBe(400)
    expect(await bad.text()).toContain('Unknown time zone')
    expect((await post('a.xlsx', bytes, { to: 'pdf', timeZone: 'Europe/Berlin' })).status).toBe(200)
    expect((await post('a.docx', S('sample.docx'), { to: 'pdf', timeZone: 'Asia/Tokyo' })).status).toBe(200)
  })

  test('text no font file serves is set in Helvetica, and said so', async () => {
    const r = await convert(S('sample.pptx'), { to: 'pdf', fonts: [] })
    expect(latin1(r.data)).toContain('/BaseFont/Helvetica')
    expect(r.warnings.some((w) => /No font file for Calibri/.test(w))).toBe(true)
  })

  test('the font files of folders, by family, weight and style; the generic families after them', async () => {
    writeFileSync(`${dir}/sans.ttf`, testFont({ family: 'Liberation Sans' }))
    writeFileSync(`${dir}/not-a-font.ttf`, 'nothing')
    const found = await findFonts([dir])
    expect(found.filter((f) => f.family === 'Calibri')).toEqual([{ family: 'Calibri', src: `${dir}/calibri.ttf`, weight: 400, style: 'normal' }])
    expect(found.find((f) => f.family === 'sans-serif')?.src).toBe(`${dir}/sans.ttf`)
    expect(found.some((f) => String(f.src).endsWith('not-a-font.ttf'))).toBe(false)
    // a host's own generic family is kept
    expect(withGenerics([{ family: 'sans-serif', src: 'x' }, { family: 'Arial', src: 'y' }]).filter((f) => f.family === 'sans-serif')).toEqual([{ family: 'sans-serif', src: 'x' }])
  })

  test('on worker threads, the fonts read by their paths in the thread', async () => {
    const pool = new Converter({ workers: 1, fonts })
    try {
      const r = await pool.convert(S('sample.pptx'), { to: 'pdf' })
      expect(latin1(r.data)).toMatch(/\+Calibri/)
    } finally {
      await pool.close()
    }
  })

  test("Gotenberg's route: presentations, documents and workbooks as PDF, nativePageRanges; what is not done here, 400", async () => {
    const handle = createHandler(new Converter({ workers: 0, fonts }))
    const form = (files: [string, Uint8Array][], fields: Record<string, string> = {}) => {
      const fd = new FormData()
      for (const [name, data] of files) fd.append('files', new File([data as BlobPart], name))
      for (const [k, v] of Object.entries(fields)) fd.append(k, v)
      return fd
    }
    const post = (body: FormData, path = '/forms/libreoffice/convert') => handle(new Request(`http://x${path}`, { method: 'POST', body, headers: { 'Gotenberg-Output-Filename': 'out' } }))
    const res = await post(form([['deck.pptx', S('sample.pptx')]], { nativePageRanges: '2-3' }))
    expect(res.status).toBe(200)
    expect(res.headers.get('content-type')).toBe('application/pdf')
    expect(res.headers.get('content-disposition')).toContain('filename="out.pdf"')
    expect(count(new Uint8Array(await res.arrayBuffer()))).toBe(2)
    // a document: its pages (sample.docx has 6, the ranges pick 2)
    const doc = await post(form([['a.docx', S('sample.docx')]], { nativePageRanges: '1,3' }))
    expect(doc.status).toBe(200)
    expect(doc.headers.get('content-type')).toBe('application/pdf')
    expect(count(new Uint8Array(await doc.arrayBuffer()))).toBe(2)
    expect((await post(form([['a.docx', S('sample.docx')]], { nativePageRanges: '40' }))).status).toBe(400)
    // a workbook: its sheets' pages
    const book = await post(form([['sales.xlsx', S('sample.xlsx')]], { nativePageRanges: '1-2' }))
    expect(book.status).toBe(200)
    expect(book.headers.get('content-type')).toBe('application/pdf')
    expect(latin1(new Uint8Array(await book.arrayBuffer())).match(/\/Type\/Page\b/g)?.length).toBe(2)
    expect((await post(form([['a.pptx', S('sample.pptx')]], { nativePageRanges: 'x' }))).status).toBe(400)
    expect((await post(form([['a.pptx', S('sample.pptx')], ['b.odp', S('sample.odp')]], { merge: 'true' }))).status).toBe(400)
    expect((await post(form([['a.pptx', S('sample.pptx')]], { pdfa: 'PDF/A-2b' }))).status).toBe(400)
    // two files: a ZIP of two PDFs
    const zip = await post(form([['a.pptx', S('sample.pptx')], ['b.odp', S('sample.odp')]]))
    expect(zip.headers.get('content-type')).toBe('application/zip')
    // and through /convert
    const one = await post(form([['a.pptx', S('sample.pptx')]], { to: 'pdf', slides: '1' }), '/convert')
    expect(count(new Uint8Array(await one.arrayBuffer()))).toBe(1)
  })

  test('office-convert deck.pptx deck.pdf, with --fonts and only those', () => {
    writeFileSync(`${dir}/deck.pptx`, S('sample.pptx'))
    const p = Bun.spawnSync(['bun', `${import.meta.dir}/../packages/convert/src/cli.ts`, '--fonts', `${dir}/calibri.ttf`, '--no-system-fonts', '--slides', '1,3', 'deck.pptx', 'deck.pdf'], { cwd: dir })
    expect(p.exitCode).toBe(0)
    const pdf = new Uint8Array(readFileSync(`${dir}/deck.pdf`))
    expect(count(pdf)).toBe(2)
    expect(latin1(pdf)).toMatch(/\+Calibri/)
  })

  test('--time-zone: a zone is passed on, one that is not is a wrong command line', () => {
    writeFileSync(`${dir}/memo.docx`, S('sample.docx'))
    const run = (zone: string) => Bun.spawnSync(['bun', `${import.meta.dir}/../packages/convert/src/cli.ts`, '--fonts', `${dir}/calibri.ttf`, '--no-system-fonts', '--time-zone', zone, '-f', 'memo.docx', 'memo.pdf'], { cwd: dir })
    const bad = run('Mars/Olympus')
    expect(bad.exitCode).toBe(2)
    expect(bad.stderr.toString()).toContain('--time-zone: Unknown time zone')
    expect(existsSync(`${dir}/memo.pdf`)).toBe(false)
    expect(run('Europe/Berlin').exitCode).toBe(0)
    expect(existsSync(`${dir}/memo.pdf`)).toBe(true)
  })
})

describe('PDF: review', () => {
  const dir = mkdtempSync(`${tmpdir()}/office-convert-pdf2-`)
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  writeFileSync(`${dir}/calibri.ttf`, testFont({ family: 'Calibri', advance: 500 }))
  const fonts = [{ family: 'Calibri', src: `${dir}/calibri.ttf` }]
  const latin1 = (b: Uint8Array) => new TextDecoder('latin1').decode(b)
  const count = (pdf: Uint8Array) => Number(/\/Count (\d+)/.exec(latin1(pdf))?.[1])
  const form = (files: [string, Uint8Array][], fields: Record<string, string> = {}) => {
    const fd = new FormData()
    for (const [name, data] of files) fd.append('files', new File([data as BlobPart], name))
    for (const [k, v] of Object.entries(fields)) fd.append(k, v)
    return fd
  }
  const handle = createHandler(new Converter({ workers: 0, fonts }))
  const post = (body: FormData, path = '/forms/libreoffice/convert') => handle(new Request(`http://x${path}`, { method: 'POST', body }))

  test('page ranges past what a presentation has are refused whole, never cut short', () => {
    expect(pageRanges('100001-200000,1')).toBeNull()
    expect(pageRanges('1-100000,1-100000')).toBeNull()
    expect(pageRanges('9'.repeat(30))).toBeNull()
    expect(pageRanges('1-100000')?.length).toBe(100000)
  })

  test("what Gotenberg's route is asked for and does not do is refused; its booleans are Go's", async () => {
    const deck = S('sample.pptx')
    expect((await post(form([['a.pptx', deck]], { userPassword: 'secret' }))).status).toBe(400)
    expect((await post(form([['a.pptx', deck]], { ownerPassword: 'secret' }))).status).toBe(400)
    expect((await post(form([['a.pptx', deck], ['b.pptx', deck]], { merge: '1' }))).status).toBe(400)
    expect((await post(form([['a.pptx', deck]], { merge: 'maybe' }))).status).toBe(400)
    const two = await post(form([['deck.pptx', deck], ['test.odp', S('sample.odp')]], { merge: 'false' }))
    expect(two.status).toBe(200)
    const zip = await ZipArchive.open(new BlobSource(new Blob([await two.arrayBuffer()])))
    expect(zip.list().map((e) => e.name).sort()).toEqual(['deck.pptx.pdf', 'test.odp.pdf'])
  })

  test('hidden slides only with exportHiddenSlides, also when nativePageRanges names them', async () => {
    const engine = new Engine(() => {})
    await engine.open(S('sample.pptx'), { name: 'sample.pptx' })
    await engine.call('pptx.slides', [{ op: 'hide', index: 0, hidden: true }])
    const hidden = new Uint8Array(await ((await engine.call('save', [])) as Blob).arrayBuffer())
    const pages = async (fields: Record<string, string>) => {
      const res = await post(form([['deck.pptx', hidden]], fields))
      return res.status === 200 ? count(new Uint8Array(await res.arrayBuffer())) : res.status
    }
    expect(await pages({})).toBe(4)
    expect(await pages({ nativePageRanges: '1' })).toBe(400)
    expect(await pages({ nativePageRanges: '1-2' })).toBe(1)
    expect(await pages({ nativePageRanges: '1', exportHiddenSlides: 'true' })).toBe(1)
    expect(await pages({ exportHiddenSlides: 'true' })).toBe(5)
  })

  test('notes pages: exportNotesPages after the slides, with exportOnlyNotesPages instead of them; /convert\'s notes', async () => {
    const deck = S('sample.pptx')
    const pages = async (fields: Record<string, string>, path?: string) => {
      const res = await post(form([['deck.pptx', deck]], fields), path)
      return res.status === 200 ? count(new Uint8Array(await res.arrayBuffer())) : res.status
    }
    expect(await pages({ exportNotesPages: 'true' })).toBe(10)
    expect(await pages({ exportNotesPages: 'true', exportOnlyNotesPages: 'true' })).toBe(5)
    // (only with the first, as LibreOffice reads them)
    expect(await pages({ exportOnlyNotesPages: 'true' })).toBe(5)
    expect(await pages({ exportOnlyNotesPages: 'maybe' })).toBe(400)
    expect(await pages({ exportNotesPages: 'true', nativePageRanges: '2' })).toBe(2)
    expect(await pages({ to: 'pdf', notes: 'true' }, '/convert')).toBe(10)
    expect(await pages({ to: 'pdf', notes: 'only', slides: '1-2' }, '/convert')).toBe(2)
  })

  test("a presentation's bytes are a presentation whatever its name; an unreadable file is 400 for Gotenberg, 422 for /convert", async () => {
    const res = await post(form([['deck.docx', S('sample.pptx')]]))
    expect(res.status).toBe(200)
    expect(count(new Uint8Array(await res.arrayBuffer()))).toBe(5)
    const broken = new TextEncoder().encode('PK\x03\x04 not a zip')
    expect((await post(form([['a.pptx', broken]]))).status).toBe(400)
    expect((await post(form([['a.pptx', broken]], { to: 'pdf' }), '/convert')).status).toBe(422)
  })

  test('bold and italic text falls back to the fonts of other scripts too', async () => {
    const { buildFont } = await import('./font-tables')
    const { FontBook } = await import('../src/core/font')
    const latin = (italic: boolean) => buildFont({ family: 'Liberation Sans', italic, advances: [500, 600], chars: [[0x58, 1]] })
    const cjk = buildFont({ family: 'Noto Sans CJK SC', advances: [500, 1000], chars: [[0x6f22, 1]] })
    const list = withGenerics([
      { family: 'Liberation Sans', src: latin(false), weight: 400, style: 'normal' },
      { family: 'Liberation Sans', src: latin(true), weight: 400, style: 'italic' },
      { family: 'Noto Sans CJK SC', src: cjk, weight: 400, style: 'normal' },
    ])
    const book = new FontBook(list)
    for (const italic of [false, true])
      for (const weight of [400, 700]) {
        const m = await book.measure({ text: 'X漢', font: '"Missing", sans-serif', size: 10, italic, weight })
        expect(m.pieces.map((p) => p.family)).toEqual(['sans-serif', 'sans-serif'])
        expect(m.pieces.every((p) => p.font)).toBe(true)
      }
  })

  test('conversions waiting for the fonts are queued work: counted, given up, closed; a failing font list is a rejection', async () => {
    let found: ((list: typeof fonts) => void) | undefined
    const pool = new Converter({ workers: 1, fonts: () => new Promise((r) => (found = r)) })
    const ac = new AbortController()
    const waiting = pool.convert(S('sample.pptx'), { to: 'pdf', signal: ac.signal })
    const other = pool.convert(S('sample.pptx'), { to: 'pdf' })
    expect(pool.load.queued).toBe(2)
    ac.abort(new Error('gone'))
    await expect(waiting).rejects.toThrow('gone')
    await pool.close()
    await expect(other).rejects.toThrow('closed')
    // (a closed converter does not start the search; a list found late changes nothing)
    found?.(fonts)
    const failing = new Converter({ workers: 1, fonts: () => { throw new Error('no folders') } })
    expect(await failing.convert(S('sample.pptx'), { to: 'pdf' }).catch((e) => e.message)).toBe('no folders')
    await failing.close()
  })
})

describe('PDF: re-check', () => {
  const dir = mkdtempSync(`${tmpdir()}/office-convert-pdf3-`)
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  writeFileSync(`${dir}/calibri.ttf`, testFont({ family: 'Calibri', advance: 500 }))
  const fonts = [{ family: 'Calibri', src: `${dir}/calibri.ttf` }]
  const latin1 = (b: Uint8Array) => new TextDecoder('latin1').decode(b)
  const form = (files: [string, Uint8Array][], fields: [string, string][] = []) => {
    const fd = new FormData()
    for (const [name, data] of files) fd.append('files', new File([data as BlobPart], name))
    for (const [k, v] of fields) fd.append(k, v)
    return fd
  }
  const handle = createHandler(new Converter({ workers: 0, fonts }))
  const post = (body: FormData, path = '/forms/libreoffice/convert') => handle(new Request(`http://x${path}`, { method: 'POST', body }))
  const deck = S('sample.pptx')

  test("a field given twice is read by its first value; Gotenberg's booleans are read as they are", async () => {
    expect((await post(form([['a.pptx', deck]], [['userPassword', 'secret'], ['userPassword', '']]))).status).toBe(400)
    expect((await post(form([['a.pptx', deck]], [['exportHiddenSlides', ' true ']]))).status).toBe(400)
    expect((await post(form([['a.pptx', deck]], [['to', 'pdf'], ['hidden', 'TrUe']]), '/convert')).status).toBe(200)
  })

  test('one file keeps its own name; what the bytes are decides, whatever the name', async () => {
    const one = await post(form([['deck.pptx', deck]]))
    expect(one.headers.get('content-disposition')).toContain('filename="deck.pdf"')
    expect((await post(form([['renamed.docx', S('sample.key')]]))).status).toBe(200)
    expect((await post(form([['broken.docx', new TextEncoder().encode('PK\x03\x04 not a zip')]]))).status).toBe(400)
    expect((await post(form([['notes.pptx', S('sample.xlsx')]]))).status).toBe(200)
    expect(pageRanges('0000001')).toEqual([0])
  })

  test('a pool of no queue converts a PDF on an idle thread; a font list is taken as it was given', async () => {
    const list = [...fonts]
    const pool = new Converter({ workers: 1, queue: 0, fonts: list })
    try {
      list.length = 0
      const r = await pool.convert(deck, { to: 'pdf' })
      expect(latin1(r.data)).toMatch(/\+Calibri/)
    } finally {
      await pool.close()
    }
  })

  test('conversions waiting for the fonts count toward the bytes the pool takes', async () => {
    let found!: (l: typeof fonts) => void
    const pool = new Converter({ workers: 1, bytes: 1, fonts: () => new Promise((r) => (found = r)) })
    const first = pool.convert(new Uint8Array(2), { to: 'pdf' }).catch((e) => e)
    await expect(pool.convert(new Uint8Array(2), { to: 'pdf' })).rejects.toBeInstanceOf(BusyError)
    // (the font list is asked for a moment later)
    await new Promise((r) => setTimeout(r, 0))
    found(fonts)
    expect(await first).toBeInstanceOf(Error)
    await pool.close()
  })

  test('every file of a family of other scripts serves its characters; a pipe named like a font does not hold the scan up', async () => {
    const { buildFont } = await import('./font-tables')
    const { FontBook } = await import('../src/core/font')
    const a = buildFont({ family: 'Noto Sans CJK SC', advances: [500, 1000], chars: [[0x6f22, 1]] })
    const b = buildFont({ family: 'Noto Sans CJK SC', advances: [500, 1000], chars: [[0x5b57, 1]] })
    const book = new FontBook(withGenerics([{ family: 'Noto Sans CJK SC', src: a, weight: 400, style: 'normal' }, { family: 'Noto Sans CJK SC', src: b, weight: 400, style: 'normal' }]))
    const m = await book.measure({ text: '漢字', font: 'sans-serif', size: 10 })
    expect(m.pieces.every((p) => p.font)).toBe(true)
    const pipes = mkdtempSync(`${tmpdir()}/office-convert-fifo-`)
    try {
      Bun.spawnSync(['mkfifo', `${pipes}/pipe.ttf`])
      writeFileSync(`${pipes}/calibri.ttf`, testFont({ family: 'Calibri' }))
      const found = await Promise.race([findFonts([pipes]), new Promise((r) => setTimeout(() => r('stuck'), 3000))])
      expect(Array.isArray(found) && found.some((f) => f.family === 'Calibri')).toBe(true)
    } finally {
      rmSync(pipes, { recursive: true, force: true })
    }
  })
})

describe('PDF: with PDF files opened (main merged)', () => {
  const dir = mkdtempSync(`${tmpdir()}/office-convert-pdf4-`)
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  writeFileSync(`${dir}/calibri.ttf`, testFont({ family: 'Calibri', advance: 500 }))
  const fonts = [{ family: 'Calibri', src: `${dir}/calibri.ttf` }]
  const bytes = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0))
  const form = (files: [string, Uint8Array, string?][], fields: [string, string][] = []) => {
    const fd = new FormData()
    for (const [name, data, field] of files) fd.append(field ?? 'files', new File([data as BlobPart], name))
    for (const [k, v] of fields) fd.append(k, v)
    return fd
  }
  const handle = createHandler(new Converter({ workers: 0, fonts }))
  const post = (body: FormData, path = '/forms/libreoffice/convert') => handle(new Request(`http://x${path}`, { method: 'POST', body }))
  const deck = S('sample.pptx')
  // a PDF whose text names a Word part
  const pdf = bytes('%PDF-1.4\n1 0 obj << /Title (word/document.xml) >> endobj\n%%EOF\n')
  /** a real package with one part more */
  const withPart = async (file: Uint8Array, path: string, text: string) => {
    const zip = await ZipArchive.open(new BlobSource(new Blob([file as BlobPart])))
    const parts = new Map<string, Uint8Array>()
    for (const e of zip.list()) if (!e.name.endsWith('/')) parts.set(e.name, await zip.bytes(e.name))
    parts.set(path, new TextEncoder().encode(text))
    const { writeZip } = await import('../src/core/zipwrite')
    return new Uint8Array(await (await writeZip(parts)).arrayBuffer())
  }

  test('a file is what its package says, as the engine reads it: a PDF that names a Word part is a PDF, a part more changes nothing', async () => {
    const { kindOfBytes } = await import('../packages/convert/src/convert')
    expect(await kindOfBytes(pdf)).toBeUndefined()
    expect(await kindOfBytes(bytes('word/document.xml, as plain text'))).toBeUndefined()
    expect(await kindOfBytes(S('sample.docx'))).toBe('docx')
    expect(await kindOfBytes(S('sample.pptx'))).toBe('pptx')
    expect(await kindOfBytes(S('sample.xlsx'))).toBe('xlsx')
    expect(await kindOfBytes(bytes('{\\rtf1 hello}'))).toBe('docx')
    expect(await kindOfBytes(bytes('PK\x03\x04 not a zip'))).toBeUndefined()
    const deckWithDoc = await withPart(deck, 'word/document.xml', '<w:document/>')
    const docWithPpt = await withPart(S('sample.docx'), 'custom/ppt/notes.xml', '<notes/>')
    expect(await kindOfBytes(deckWithDoc)).toBe('pptx')
    expect(await kindOfBytes(docWithPpt)).toBe('docx')
    expect((await post(form([['deck.pptx', deckWithDoc]]))).status).toBe(200)
    const bookWithPpt = await withPart(S('sample.xlsx'), 'custom/ppt/notes.xml', '<notes/>')
    expect(await kindOfBytes(bookWithPpt)).toBe('xlsx')
    for (const [path, fields] of [['/forms/libreoffice/convert', []], ['/convert', [['to', 'pdf']]], ['/convert', []]] as [string, [string, string][]][]) {
      const r = await post(form([['report.pdf', pdf]], [...fields]), path)
      expect(r.status).toBe(400)
      expect(await r.text()).toContain('A PDF file cannot be converted')
    }
    const batch = await post(form([['a.pdf', pdf], ['b.pptx', deck]], [['merge', 'false']]))
    expect(batch.status).toBe(400)
  })

  test("Gotenberg's fields that change the PDF are refused; its hints are not", async () => {
    for (const [k, v] of [
      ['nativeWatermarkText', 'CONFIDENTIAL'],
      ['nativeTiledWatermarkText', 'DRAFT'],
      ['watermarkSource', 'text'],
      ['stampExpression', 'PAID'],
      ['rotateAngle', '90'],
      ['metadata', '{"Author":"A"}'],
      ['metadata', 'not json'],
      ['allowCopying', 'false'],
      ['allowPrinting', '0'],
      ['splitUnify', 'true'],
      ['exportNotesInMargin', 'true'],
      ['exportNotes', 'true'],
      ['generateTaggedPdf', '1'],
      ['pdfua', 'true'],
      ['pdfa', 'PDF/A-2b'],
    ]) {
      const r = await post(form([['a.pptx', deck]], [[k, v]]))
      expect([k, r.status]).toEqual([k, 400])
      expect(await r.text()).toContain(k)
    }
    for (const field of ['embeds', 'watermark', 'stamp', 'facturxXml']) expect((await post(form([['a.pptx', deck], ['x.png', new Uint8Array(4), field]]))).status).toBe(400)
    const hints = await post(form([['a.pptx', deck]], [['quality', '50'], ['landscape', 'true'], ['exportNotesPages', 'false'], ['initialView', '1']]))
    expect(hints.status).toBe(200)
    // what common clients send as defaults asks for nothing
    const defaults = [['exportNotes', 'false'], ['pdfa', ''], ['metadata', '{}'], ['allowCopying', 'true'], ['allowPrinting', ''], ['flatten', 'false']] as [string, string][]
    expect((await post(form([['a.pptx', deck]], defaults))).status).toBe(200)
    expect((await post(form([['a.pptx', deck]], [['metadata', 'null']]))).status).toBe(200)
    // every time a field is given counts: a watermark after an empty one, in the form or the query
    expect((await post(form([['a.pptx', deck]], [['watermarkSource', ''], ['watermarkExpression', ''], ['watermarkSource', 'text'], ['watermarkExpression', 'CONFIDENTIAL']]))).status).toBe(400)
    expect((await post(form([['a.pptx', deck]]), '/forms/libreoffice/convert?nativeWatermarkText=DRAFT&nativeWatermarkText=')).status).toBe(400)
  })

  test('/convert reads a field given twice by its last value, as it did; Gotenberg its first', async () => {
    const r = await post(form([['a.pptx', deck]], [['to', 'txt'], ['to', 'pptx']]), '/convert')
    expect(r.status).toBe(200)
    expect(r.headers.get('content-disposition')).toContain('a.pptx')
  })

  test('a font list that never comes fails the PDF in time; what the bytes refuse is answered without waiting for it', async () => {
    const stalled = new Converter({ workers: 1, timeout: 20, fonts: () => new Promise(() => {}) })
    try {
      expect(await stalled.convert(deck, { to: 'pdf' }).catch((e) => e)).toBeInstanceOf(TimeoutError)
      expect(stalled.load).toEqual({ running: 0, queued: 0 })
      const e = await stalled.convert(pdf, { to: 'pdf', name: 'x.pdf' }).catch((e) => e)
      expect([e instanceof ConvertError, e.code]).toEqual([true, 'unsupported'])
    } finally {
      await stalled.close()
    }
    // a font list that did not come in time is looked for again by the next PDF, and the one waited for is let go of
    let asked = 0
    const slow = new Converter({ workers: 1, timeout: 20, fonts: () => (++asked === 1 ? new Promise(() => {}) : Promise.resolve(fonts)) })
    try {
      expect(await slow.convert(deck, { to: 'pdf' }).catch((e) => e)).toBeInstanceOf(TimeoutError)
      expect(await slow.convert(deck, { to: 'pdf' }).catch((e) => e)).toBeInstanceOf(TimeoutError)
      expect(asked).toBe(2)
    } finally {
      await slow.close()
    }
    const failing = new Converter({ workers: 1, fonts: () => Promise.reject(new Error('no font index')) })
    try {
      expect((await failing.convert(pdf, { to: 'pdf' }).catch((e) => e)).code).toBe('unsupported')
    } finally {
      await failing.close()
    }
  })

  test('a font list given as a promise that fails is not left unhandled', async () => {
    const unhandled: unknown[] = []
    const on = (e: unknown) => unhandled.push(e)
    process.on('unhandledRejection', on)
    try {
      const pool = new Converter({ workers: 1, fonts: Promise.reject(new Error('missing font index')) })
      const { runInNewContext } = await import('node:vm')
      const other = new Converter({ workers: 1, fonts: runInNewContext("Promise.reject(new Error('font failure'))") })
      await new Promise((r) => setTimeout(r, 10))
      expect(unhandled).toEqual([])
      expect((await pool.convert(deck, { to: 'pdf' }).catch((e) => e)).message).toBe('missing font index')
      await pool.close()
      await other.close()
    } finally {
      process.off('unhandledRejection', on)
    }
  })

  test('PDFs waiting for the fonts take the free threads first, then the queue; on this thread there is no queue', async () => {
    const here = new Converter({ workers: 0, queue: 0, fonts: async () => fonts })
    expect((await here.convert(deck, { to: 'pdf' })).ext).toBe('pdf')
    let found!: (l: typeof fonts) => void
    const pool = new Converter({ workers: 1, queue: 0, fonts: () => new Promise((r) => (found = r)) })
    try {
      const first = pool.convert(deck, { to: 'pdf' })
      expect(await pool.convert(deck, { to: 'pdf' }).catch((e) => e)).toBeInstanceOf(BusyError)
      // the thread is held for the PDF: a conversion that needs no fonts does not take it
      expect(await pool.convert(deck, { to: 'txt' }).catch((e) => e)).toBeInstanceOf(BusyError)
      await new Promise((r) => setTimeout(r, 20))
      found(fonts)
      expect((await first).ext).toBe('pdf')
    } finally {
      await pool.close()
    }
  })
})

describe('PDF: re-check after main', () => {
  const dir = mkdtempSync(`${tmpdir()}/office-convert-pdf5-`)
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  writeFileSync(`${dir}/calibri.ttf`, testFont({ family: 'Calibri', advance: 500 }))
  const fonts = [{ family: 'Calibri', src: `${dir}/calibri.ttf` }]
  const deck = S('sample.pptx')
  const pdf = new TextEncoder().encode('%PDF-1.4\n%%EOF\n')
  const tick = (ms = 0) => new Promise((r) => setTimeout(r, ms))
  const form = (n: number, fields: [string, string][] = []) => {
    const fd = new FormData()
    for (let i = 0; i < n; i++) fd.append('files', new File([deck as BlobPart], `d${i}.pptx`))
    for (const [k, v] of fields) fd.append(k, v)
    return fd
  }
  const handle = createHandler(new Converter({ workers: 0, fonts }))
  const post = (body: FormData, path = '/forms/libreoffice/convert') => handle(new Request(`http://x${path}`, { method: 'POST', body }))

  test("the early check reads only a little, on the server's thread: past it, the engine decides", async () => {
    const { kindOfBytes } = await import('../packages/convert/src/convert')
    const { writeZip } = await import('../src/core/zipwrite')
    const zipOf = async (parts: Map<string, Uint8Array>) => new Uint8Array(await (await writeZip(parts)).arrayBuffer())
    const many = new Map<string, Uint8Array>()
    for (let i = 0; i < 5000; i++) many.set(`x/${i}.xml`, new Uint8Array(0))
    expect(await kindOfBytes(await zipOf(many))).toBeUndefined()
    const zip = await ZipArchive.open(new BlobSource(new Blob([S('sample.docx') as BlobPart])))
    const parts = new Map<string, Uint8Array>()
    for (const e of zip.list()) if (!e.name.endsWith('/')) parts.set(e.name, await zip.bytes(e.name))
    expect(await kindOfBytes(await zipOf(parts))).toBe('docx')
    const types = new TextDecoder().decode(parts.get('[Content_Types].xml')!)
    parts.set('[Content_Types].xml', new TextEncoder().encode(types.replace('?>', '?>' + ' '.repeat(2 * 1024 * 1024))))
    expect(await kindOfBytes(await zipOf(parts))).toBeUndefined()
    const bigDoc = new Uint8Array(33 * 1024 * 1024)
    bigDoc.set(S('sample.doc'))
    expect(await kindOfBytes(bigDoc)).toBeUndefined()
    expect(await kindOfBytes(S('sample.doc'))).toBe('docx')
  })

  test('a thread held for a PDF waiting for the fonts is not taken by a conversion queued after it', async () => {
    let found!: (l: typeof fonts) => void
    const pool = new Converter({ workers: 1, queue: 1, fonts: () => new Promise((r) => (found = r)) })
    try {
      const order: string[] = []
      const first = pool.convert(deck, { to: 'pdf' }).then((r) => (order.push('pdf'), r))
      const txt = pool.convert(deck, { to: 'txt' }).then((r) => (order.push('txt'), r))
      await tick(20)
      expect(pool.load).toEqual({ running: 0, queued: 2 })
      found(fonts)
      expect((await first).ext).toBe('pdf')
      expect((await txt).ext).toBe('txt')
      expect(order).toEqual(['pdf', 'txt'])
      // a waiter given up gives its thread to the queue
      const ac = new AbortController()
      const pool2 = new Converter({ workers: 1, queue: 1, fonts: () => new Promise(() => {}) })
      const gone = pool2.convert(deck, { to: 'pdf', signal: ac.signal }).catch((e) => e)
      const next = pool2.convert(deck, { to: 'txt' })
      await tick(5)
      ac.abort(new Error('gone'))
      expect((await gone).message).toBe('gone')
      expect((await next).ext).toBe('txt')
      await pool2.close()
    } finally {
      await pool.close()
    }
  })

  test("a file's own check comes before the font list, failed or found; a PDF file is told at once, busy or not", async () => {
    let calls = 0
    let fail!: (e: Error) => void
    const pool = new Converter({ workers: 1, queue: 1, fonts: () => (++calls === 1 ? new Promise((_, r) => (fail = r)) : new Promise(() => {})) })
    try {
      const a = pool.convert(deck, { to: 'pdf' }).catch((e) => e)
      await tick(20)
      const b = pool.convert(pdf, { to: 'pdf', name: 'x.pdf' }).catch((e) => e)
      fail(new Error('no font index'))
      expect((await a).message).toBe('no font index')
      expect((await b).code).toBe('unsupported')
    } finally {
      await pool.close()
    }
    const full = new Converter({ workers: 1, queue: 0, fonts: () => new Promise(() => {}) })
    try {
      const holding = full.convert(deck, { to: 'pdf' }).catch((e) => e)
      expect(await full.convert(deck, { to: 'pdf' }).catch((e) => e)).toBeInstanceOf(BusyError)
      expect((await full.convert(pdf, { to: 'pdf' }).catch((e) => e)).code).toBe('unsupported')
      await full.close()
      await holding
    } finally {
      await full.close()
    }
  })

  test('a search no one waits for is given up: after the last waiter is gone, and when the converter closes', async () => {
    let asked = 0
    const pool = new Converter({ workers: 1, fonts: () => (++asked === 1 ? new Promise(() => {}) : Promise.resolve(fonts)) })
    try {
      const ac = new AbortController()
      const gone = pool.convert(deck, { to: 'pdf', signal: ac.signal }).catch((e) => e)
      await tick(20)
      ac.abort(new Error('gone'))
      await gone
      expect((await pool.convert(deck, { to: 'pdf' })).ext).toBe('pdf')
      expect(asked).toBe(2)
    } finally {
      await pool.close()
    }
    let started = 0
    const closing = new Converter({ workers: 1, fonts: async () => (started++, fonts) })
    const job = closing.convert(deck, { to: 'pdf' }).catch((e) => e)
    await closing.close()
    expect((await job).message).toContain('closed')
    await tick(20)
    expect(started).toBe(0)
  })

  test('a thenable font list is taken once', async () => {
    let used = 0
    const once = { then: (ok: (l: typeof fonts) => void) => (used++ ? undefined : ok(fonts)) }
    const pool = new Converter({ workers: 1, timeout: 5000, fonts: once as unknown as Promise<typeof fonts> })
    try {
      expect((await pool.convert(deck, { to: 'pdf' })).ext).toBe('pdf')
      expect(used).toBe(1)
    } finally {
      await pool.close()
    }
  })

  test('merge counts every time it is sent; metadata of only spaces is not JSON', async () => {
    expect((await post(form(2, [['merge', 'false'], ['merge', 'true']]))).status).toBe(400)
    expect((await post(form(2, [['merge', 'false']]), '/forms/libreoffice/convert?merge=true')).status).toBe(400)
    expect((await post(form(2, [['merge', 'false']]))).status).toBe(200)
    expect((await post(form(1, [['metadata', '   ']]))).status).toBe(400)
  })
})

describe('PDF: final check', () => {
  const dir = mkdtempSync(`${tmpdir()}/office-convert-pdf6-`)
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  writeFileSync(`${dir}/calibri.ttf`, testFont({ family: 'Calibri', advance: 500 }))
  const fonts = [{ family: 'Calibri', src: `${dir}/calibri.ttf` }]
  const deck = S('sample.pptx')
  const tick = (ms = 0) => new Promise((r) => setTimeout(r, ms))

  test('PDFs waiting for the fonts keep their order: the first holds the thread, a later one queues behind what came before it', async () => {
    let found!: (l: typeof fonts) => void
    const pool = new Converter({ workers: 1, queue: 2, fonts: () => new Promise((r) => (found = r)) })
    try {
      const order: string[] = []
      const a = pool.convert(deck, { to: 'pdf' }).then(() => order.push('A'))
      const t = pool.convert(deck, { to: 'txt' }).then(() => order.push('txt'))
      const b = pool.convert(deck, { to: 'pdf' }).then(() => order.push('B'))
      await tick(30)
      found(fonts)
      await Promise.all([a, t, b])
      expect(order).toEqual(['A', 'txt', 'B'])
    } finally {
      await pool.close()
    }
  })

  test('a thread that cannot start hands the queue on', async () => {
    let found!: (l: typeof fonts) => void
    const pool = new Converter({ workers: 1, queue: 1, fonts: () => new Promise((r) => (found = r)) })
    const p = pool as unknown as { spawn: () => unknown }
    const spawn = p.spawn.bind(pool)
    let broken = true
    p.spawn = () => {
      if (broken) {
        broken = false
        throw new Error('no thread')
      }
      return spawn()
    }
    try {
      const pdf = pool.convert(deck, { to: 'pdf' }).catch((e) => e)
      const txt = pool.convert(deck, { to: 'txt' })
      await tick(30)
      found(fonts)
      expect((await pdf).message).toBe('no thread')
      expect((await txt).ext).toBe('txt')
    } finally {
      await pool.close()
    }
  })

  test("an OpenDocument manifest past the early check's limit is left to the engine", async () => {
    const { kindOfBytes } = await import('../packages/convert/src/convert')
    const { writeZip } = await import('../src/core/zipwrite')
    const zip = await ZipArchive.open(new BlobSource(new Blob([S('sample.odt') as BlobPart])))
    const parts = new Map<string, Uint8Array>()
    for (const e of zip.list()) if (!e.name.endsWith('/') && e.name !== 'mimetype') parts.set(e.name, await zip.bytes(e.name))
    const manifest = new TextDecoder().decode(parts.get('META-INF/manifest.xml')!)
    const small = new Uint8Array(await (await writeZip(parts)).arrayBuffer())
    expect(await kindOfBytes(small)).toBe('docx')
    parts.set('META-INF/manifest.xml', new TextEncoder().encode(manifest.replace('?>', '?>' + ' '.repeat(2 * 1024 * 1024))))
    expect(await kindOfBytes(new Uint8Array(await (await writeZip(parts)).arrayBuffer()))).toBeUndefined()
  })

  test("a thenable's then is read once", async () => {
    let reads = 0
    const list = {
      get then() {
        if (reads++) throw new Error('read twice')
        return (ok: (l: typeof fonts) => void) => ok(fonts)
      },
    }
    const pool = new Converter({ workers: 1, timeout: 5000, fonts: list as unknown as Promise<typeof fonts> })
    try {
      expect((await pool.convert(deck, { to: 'pdf' })).ext).toBe('pdf')
      expect(reads).toBe(1)
    } finally {
      await pool.close()
    }
  })
})

describe('PDF: second review', () => {
  const dir = mkdtempSync(`${tmpdir()}/office-convert-pdf7-`)
  afterAll(() => rmSync(dir, { recursive: true, force: true }))
  writeFileSync(`${dir}/calibri.ttf`, testFont({ family: 'Calibri', advance: 500 }))
  const fonts = [{ family: 'Calibri', src: `${dir}/calibri.ttf` }]

  test('the font files kept in memory: a thread of a pool keeps its share, so the pool keeps no more than one thread alone', async () => {
    const { readFontFile, shareFontCache } = await import('../packages/convert/src/fonts')
    const [a, b, c] = ['a', 'b', 'c'].map((n) => `${dir}/${n}.bin`)
    writeFileSync(a, new Uint8Array(200))
    writeFileSync(b, new Uint8Array(200))
    writeFileSync(c, new Uint8Array(300))
    try {
      // alone: both files are kept, a second read is the first one's bytes
      shareFontCache(1)
      const first = await readFontFile(a)
      const second = await readFontFile(b)
      expect(await readFontFile(a)).toBe(first)
      // one of 2^20 threads: a share of 256 bytes. The file used longest ago is let go of at once
      shareFontCache(2 ** 20)
      expect(await readFontFile(a)).toBe(first)
      expect(await readFontFile(b)).not.toBe(second)
      // (which let go of the other, in its turn)
      expect(await readFontFile(a)).not.toBe(first)
      // a file larger than the share is read each time
      expect(await readFontFile(c)).not.toBe(await readFontFile(c))
    } finally {
      shareFontCache(1)
    }
  })

  test('nothing to write is the request’s: every slide hidden, none asked for, only hidden ones asked for', async () => {
    const engine = new Engine(() => {})
    const info = await engine.open(S('sample.pptx'), { name: 'sample.pptx' })
    for (const s of info.pptx!.slides) await engine.call('pptx.slides', [{ op: 'hide', index: s.index, hidden: true }])
    const hidden = new Uint8Array(await ((await engine.call('save', [])) as Blob).arrayBuffer())
    const failure = (data: Uint8Array, opts: Parameters<typeof convert>[1]) => convert(data, { to: 'pdf', fonts, ...opts }).catch((e) => [e instanceof ConvertError && e.code, e.message])
    expect(await failure(hidden, {})).toEqual(['unsupported', 'Every slide is hidden: ask for them with `hidden: true`'])
    expect(await failure(hidden, { slides: [0, 1] })).toEqual(['unsupported', 'Every slide asked for is hidden: ask for them with `hidden: true`'])
    expect(await failure(S('sample.pptx'), { slides: [] })).toEqual(['unsupported', 'No slides were asked for'])
    // asked for, they are written
    expect((await convert(hidden, { to: 'pdf', fonts, hidden: true, slides: [0, 1] })).ext).toBe('pdf')
  })
})

describe('protected files', () => {
  const password = 'pä$$ wörd'
  const locked = encryptAgile(S('sample.docx'), password, { spinCount: 1000 })
  const pool = new Converter({ workers: 1 })
  const handle = createHandler(pool)
  afterAll(() => pool.close())
  const form = (files: [string, Uint8Array][], fields: Record<string, string>) => {
    const f = new FormData()
    for (const [name, data] of files) f.append('files', new Blob([data as BlobPart]), name)
    for (const [k, v] of Object.entries(fields)) f.append(k, v)
    return f
  }
  const post = (path: string, body: BodyInit) => handle(new Request(`http://x${path}`, { method: 'POST', body }))

  test('are converted with their password; what is written has none', async () => {
    const r = await convert(locked, { name: 'plan.docx', password })
    expect([r.name, r.kind, r.from]).toEqual(['plan.docx', 'docx', undefined])
    expect(text((await convert(r.data, { name: r.name, to: 'md' })).data)).toBe(text((await convert(S('sample.docx'), { name: 'plan.docx', to: 'md' })).data))
    // a file that is not protected does not ask what the password is for
    expect((await convert(S('sample.doc'), { name: 'a.doc', password })).kind).toBe('docx')
  })

  test('without it, or with another one, the error has its code, across the thread too', async () => {
    for (const run of [convert, pool.convert.bind(pool)]) {
      for (const [opts, code] of [[{}, 'password-required'], [{ password: 'no' }, 'wrong-password']] as const) {
        const e = await run(locked, { name: 'plan.docx', ...opts }).catch((e) => e)
        expect(e).toBeInstanceOf(ConvertError)
        expect(e.code).toBe(code)
      }
    }
  })

  test('the service reads it from the form, on both routes, and refuses it in the address', async () => {
    const deck = encryptStandard(S('sample.pptx'), password)
    const md = await post('/convert', form([['plan.docx', locked]], { to: 'md', password }))
    expect(md.status).toBe(200)
    const pdf = await post('/forms/libreoffice/convert', form([['deck.pptx', deck]], { password, nativePageRanges: '1' }))
    expect(pdf.status).toBe(200)
    expect(text(new Uint8Array(await pdf.arrayBuffer()).subarray(0, 5))).toBe('%PDF-')
    expect((await post('/convert', form([['plan.docx', locked]], {}))).status).toBe(422)
    const wrong = await post('/convert', form([['plan.docx', locked]], { password: 'hunter2' }))
    expect(wrong.status).toBe(422)
    expect(await wrong.text()).not.toContain('hunter2')
    expect((await post('/forms/libreoffice/convert', form([['deck.pptx', deck]], {}))).status).toBe(400)
    const inAddress = await post(`/convert?to=md&password=${encodeURIComponent(password)}`, form([['plan.docx', locked]], {}))
    expect(inAddress.status).toBe(400)
    expect(await inAddress.text()).toContain('not in the address')
  })

  test('the service takes an empty password as one, and refuses a longer one than any program takes', async () => {
    const empty = encryptAgile(S('sample.docx'), '', { spinCount: 1000 })
    expect((await post('/convert', form([['plan.docx', empty]], { to: 'md', password: '' }))).status).toBe(200)
    expect((await post('/convert', form([['plan.docx', empty]], { to: 'md' }))).status).toBe(422)
    for (const path of ['/convert', '/forms/libreoffice/convert']) {
      const long = await post(path, form([['plan.docx', locked]], { password: 'x'.repeat(1025) }))
      expect(long.status).toBe(400)
      expect(await long.text()).toContain('password is too long')
    }
  })

  test('the command reads it from a file', () => {
    const dir = mkdtempSync(`${tmpdir()}/office-convert-`)
    try {
      writeFileSync(`${dir}/plan.docx`, locked)
      writeFileSync(`${dir}/password.txt`, `${password}\n`)
      const run = (...args: string[]) => Bun.spawnSync(['bun', `${import.meta.dir}/../packages/convert/src/cli.ts`, 'plan.docx', '-t', 'txt', '-o', '-', ...args], { cwd: dir, timeout: 60_000 })
      const ok = run('--password-file', 'password.txt')
      expect(ok.exitCode).toBe(0)
      expect(ok.stdout.length).toBeGreaterThan(100)
      const none = run()
      expect(none.exitCode).toBe(1)
      expect(none.stderr.toString()).toContain('password-protected')
      expect(none.stderr.toString()).toContain('--password-file')
      expect(run('--password-file', 'missing.txt').exitCode).toBe(2)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
