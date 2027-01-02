/**
 * Files of more lines, or more rows in a table, than a call takes arguments. A list spread into a call
 * (`push(...lines)`, `Math.max(...widths)`) is too much for the stack from some 60,000 on in a worker of Chromium, here
 * only near a million: what the calls are given is counted instead, and may not grow with the file.
 */
import { expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { spliceIn } from '../src/core/splice'
import { opDelete, opInsert } from '../src/react/edit/input'
import { docxToMarkdown, docxToText } from '../src/react/file/text'
import { bareDocx, para, type DocxParts } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'
import { msgFile, utf8 } from './mail-builder'

const MANY = 2000
const lines = (line: (i: number) => string, by = '') => Array.from({ length: MANY }, (_, i) => line(i)).join(by)

/** the most arguments a call was given while `run` ran */
async function mostArguments(run: () => Promise<unknown>): Promise<number> {
  let most = 0
  const back: (() => void)[] = []
  const count = (on: object, names: string[]) => {
    for (const name of names) {
      const own = Object.getOwnPropertyDescriptor(on, name)!
      const value = function (this: unknown, ...a: unknown[]) {
        if (a.length > most) most = a.length
        return own.value.apply(this, a)
      }
      Object.defineProperty(on, name, { ...own, value })
      back.push(() => Object.defineProperty(on, name, own))
    }
  }
  count(Array.prototype, ['push', 'unshift', 'splice', 'concat'])
  count(Math, ['max', 'min'])
  try {
    await run()
  } finally {
    for (const b of back) b()
  }
  return most
}

const headers = 'From: a@example.org\r\nSubject: Log\r\nMIME-Version: 1.0\r\n'
const FILES: [what: string, name: string, bytes: () => Uint8Array][] = [
  ['a plain-text message', 'a.eml', () => utf8(`${headers}\r\n${lines((i) => `line ${i}`, '\r\n')}`)],
  ['an HTML message', 'a.eml', () => utf8(`${headers}Content-Type: text/html\r\n\r\n${lines((i) => `<p>line ${i}</p>`)}`)],
  ['a message attached to another', 'a.eml', () => utf8(`${headers}Content-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\n\r\nSee it\r\n--b\r\nContent-Type: message/rfc822\r\n\r\n${headers}\r\n${lines((i) => `line ${i}`, '\r\n')}\r\n--b--`)],
  ['an Outlook message', 'a.msg', () => msgFile({ subject: 'Log', fromSmtp: 'a@example.org', body: lines((i) => `line ${i}`, '\r\n') })],
  ['a table in a web page', 'a.html', () => utf8(`<p>x</p><table>${lines((i) => `<tr><td>line ${i}</td><td>b</td></tr>`)}</table>`)],
  ['a table in Markdown', 'a.md', () => utf8(`| a | b |\n| - | - |\n${lines((i) => `| line ${i} | b |\n`)}`)],
]

/** what the document of `file` holds, read as the page reads it, and the most arguments a call was given for that and for `write` */
async function read(file: Blob, name: string, write: (blocks: Block[]) => string): Promise<[lines: string[], most: number]> {
  let text = ''
  const most = await mostArguments(async () => {
    const blocks: Block[] = []
    const engine = new Engine((event, data) => event === 'docx:blocks' && (data as Block[]).forEach((b) => blocks.push(b)))
    await engine.open(file, { name })
    await engine.call('docx.start', [])
    text = write(blocks)
  })
  return [Array.from(text.matchAll(/\bline \d+\b/g), (m) => m[0]), most]
}
const all = (n: number) => Array.from({ length: n }, (_, i) => `line ${i}`)

for (const [what, name, bytes] of FILES) {
  test(`${what} of many lines opens, and is written as Markdown, without a call given them all`, async () => {
    const [text, most] = await read(new Blob([bytes() as Uint8Array<ArrayBuffer>]), name, docxToMarkdown)
    expect(text).toEqual(all(MANY))
    expect(most).toBeLessThan(MANY / 4)
  })
}

// (`docx:blocks` is an event of the API: who listens adds each part to a list, often with `push(...blocks)`)
test('the blocks of a document come in parts that a call takes as its arguments, however many one content control holds', async () => {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(`<w:sdt><w:sdtContent>${para('x').repeat(25_000)}</w:sdtContent></w:sdt>`))))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const parts: number[] = []
  await doc.stream({ onBlocks: (b) => parts.push(b.length), onMeta: () => {} })
  expect(parts.reduce((n, k) => n + k, 0)).toBe(25_000)
  expect(Math.max(...parts)).toBeLessThanOrEqual(10_000)
})

const LONG: [what: string, name: string, file: () => Blob | Promise<Blob>][] = [
  ['a text file', 'a.txt', () => new Blob([lines((i) => `line ${i}`, '\n')])],
  ['a document', 'a.docx', () => bareDocx(lines((i) => para(`line ${i}`)))],
  ['a content control', 'a.docx', () => bareDocx(`<w:sdt><w:sdtContent>${lines((i) => para(`line ${i}`))}</w:sdtContent></w:sdt>`)],
]
for (const [what, name, file] of LONG) {
  test(`${what} of many lines selected whole: bold, deleted, back with Undo and saved, without a call given them all`, async () => {
    const d = await load(new File([await file()], name))
    const whole = () => (d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: String(MANY - 1), o: `line ${MANY - 1}`.length } })
    d.ed.input.sel = () => d.ed.input.lastSel
    const most = await mostArguments(async () => {
      whole()
      d.ed.toggle('b')
      await d.save()
      opDelete(d.ed, whole())
      await d.settle()
      expect(d.blocks.map(textOf)).toEqual([''])
      d.ed.undo()
      await d.save()
    })
    expect(d.blocks.map(textOf)).toEqual(all(MANY))
    expect(most).toBeLessThan(MANY / 4)
    const saved = await load(new File([await d.save()], name))
    expect(saved.blocks.map(textOf)).toEqual(all(MANY))
    for (const x of [d, saved]) x.close()
  })
}

const cell = (held: string, pr = '') => `<w:tc>${pr && `<w:tcPr>${pr}</w:tcPr>`}${held}</w:tc>`
const row = (...held: string[]) => `<w:tr>${held.map((x) => (x.startsWith('<w:tc>') ? x : cell(para(x)))).join('')}</w:tr>`
const table = (rows: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="700"/><w:gridCol w:w="700"/></w:tblGrid>${rows}</w:tbl>`

test('a table of many cells is typed in, gets a row and is saved, without a call given them all', async () => {
  const rows = Array.from({ length: MANY / 2 }, (_, i) => row(`line ${i}`, 'b')).join('')
  const d = await load(await bareDocx(table(rows) + para('end')))
  d.ed.input.sel = () => d.ed.input.lastSel
  const most = await mostArguments(async () => {
    opInsert(d.ed, (d.ed.input.lastSel = caret('0.1.0.0')), 'X')
    d.ed.tableOp('rowBelow')
    await d.save()
  })
  const made = d.blocks[0] as Block & { t: 'tbl' }
  expect(made.rows.map((r) => textOf(r.cells[0].blocks[0]))).toEqual(['line 0', 'Xline 1', '', ...all(MANY / 2).slice(2)])
  expect(most).toBeLessThan(MANY / 4)
  d.close()
})

// (the writer notes the ids of what it takes over from the file as it is: these counted too)
const HELD: [what: string, rows: string][] = [
  ['a long table in a cell', row(cell(table(lines((i) => row(`line ${i}`, 'b'))) + para('')), 'b') + row('c', 'd')],
  [
    'many paragraphs under a merged cell',
    row(cell(para('a'), '<w:vMerge w:val="restart"/>'), 'b') + row(cell(lines((i) => para(`line ${i}`)), '<w:vMerge/>'), 'c') + row('d', 'e'),
  ],
]
for (const [what, rows] of HELD) {
  test(`a table with ${what} gets a row and is saved with all it holds`, async () => {
    const d = await load(await bareDocx(table(rows) + para('end')))
    const last = (d.blocks[0] as Block & { t: 'tbl' }).rows.length - 1
    d.ed.input.sel = () => d.ed.input.lastSel
    let xml = ''
    const most = await mostArguments(async () => {
      d.ed.input.lastSel = caret(`0.${last}.1.0`)
      d.ed.tableOp('rowBelow')
      xml = await d.xml()
    })
    expect(Array.from(xml.matchAll(/>(line \d+)</g), (m) => m[1])).toEqual(all(MANY))
    expect(xml.split('<w:tr').length).toBe(rows.split('<w:tr').length + 1)
    expect(most).toBeLessThan(MANY / 4)
    d.close()
  })
}

const PAGE = {
  files: { 'word/page.html': `<p>${lines((i) => `line ${i}`, '</p><p>')}</p>` },
  rels: '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="page.html"/>',
  types: '<Override PartName="/word/page.html" ContentType="text/html"/>',
}
const gone = '<w:rPr><w:del w:id="1" w:author="Ann" w:date="2026-01-02T03:04:05Z"/></w:rPr>'
const SHOWN: [what: string, body: string, parts?: DocxParts][] = [
  ['rows in one content control', table(`<w:sdt><w:sdtContent>${lines((i) => row(`line ${i}`, 'b'))}</w:sdtContent></w:sdt>`)],
  ['a web page embedded in it', '<w:altChunk r:id="rId5"/>', PAGE],
  ['one paragraph mark deleted as a tracked change', para('', gone) + lines((i) => para(`line ${i}`))],
]
for (const [what, body, parts] of SHOWN) {
  test(`a document with ${what} is shown, and written as text, whole`, async () => {
    const [text, most] = await read(await bareDocx(body + para('end'), parts), 'a.docx', docxToText)
    expect(text).toEqual(all(MANY))
    expect(most).toBeLessThan(MANY / 4)
  })
}

test('a splice of few items and of many gives the same list and the same items taken out', () => {
  for (const length of [0, 3, 99, 100, 5000])
    for (const [at, count] of [[0, 0], [0, 4], [4, 2], [4, 99], [10, 0], [12, 1], [-4, 2], [-99, 3]]) {
      const items = Array.from({ length }, (_, i) => -i)
      const [a, b] = [Array.from({ length: 10 }, (_, i) => i), Array.from({ length: 10 }, (_, i) => i)]
      expect(spliceIn(a, at, count, items)).toEqual(b.splice(at, count, ...items))
      expect(a).toEqual(b)
    }
})
