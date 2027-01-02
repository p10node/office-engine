/** A cell holds 32,767 characters (#406): a longer text is cut or refused where it comes in, never silently. */
import { describe, expect, test } from 'bun:test'
import { book } from './xlsx-builder'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { openSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import type { BlockOut, CellDetail, XlsxEditResult } from '../src/core/xlsx/types'

const MAX = 32_767
const long = 'x'.repeat(40_000)
const refusal = 'A cell holds at most 32,767 characters: nothing was entered'

async function csv(text: string, params: Record<string, unknown> = {}) {
  const warnings: string[] = []
  const engine = new Engine((event, data) => event === 'warning' && warnings.push((data as { text: string }).text))
  await engine.open(new Blob([text]), { name: 'a.csv', ...params })
  await engine.call('xlsx.load', [0])
  await new Promise((r) => setTimeout(r, 50))
  const cell = async (r: number, c: number) => ((await engine.call('xlsx.cell', [0, r, c])) as CellDetail).value
  return { engine, warnings, cell }
}

async function sheetXml(blob: Blob) {
  const zip = await ZipArchive.open(await openSource(blob))
  const parts = await Promise.all(zip.list().filter((e) => /sheet1\.xml$|sharedStrings\.xml$/.test(e.name)).map((e) => zip.text(e.name)))
  return parts.join('')
}
const longest = (xml: string) => Math.max(0, ...[...xml.matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map((m) => m[1].length))

describe('a field of a CSV file longer than a cell', () => {
  test('is cut, said once with its cell, and the saved workbook holds no longer text', async () => {
    const { engine, warnings, cell } = await csv(`a,b\nc,${long}\n${long},d\n`)
    expect((await cell(1, 1)).length).toBe(MAX)
    expect((await cell(2, 0)).length).toBe(MAX)
    expect(warnings).toHaveLength(1)
    expect(warnings[0]).toStartWith('Cell B2 of the file holds 40,000 characters: a cell holds at most 32,767, so it was cut')
    expect(longest(await sheetXml((await engine.call('save', [])) as Blob))).toBe(MAX)
  })

  test('also in a row that stays in the file until it is read', async () => {
    const rows = Array.from({ length: 200 }, (_, i) => `r${i},1`)
    rows[150] = `${long},1`
    const { warnings, cell } = await csv(rows.join('\n'), { residentCells: 20, pageRows: 16 })
    expect((await cell(150, 0)).length).toBe(MAX)
    expect(warnings.map((w) => w.slice(0, 19))).toEqual(['Cell A151 of the fi'])
  })

  test('is not cut in the middle of a character, and one that fits says nothing', async () => {
    const pair = await csv(`${'x'.repeat(MAX - 1)}\ud83d\ude00\n`)
    expect(await pair.cell(0, 0)).toBe('x'.repeat(MAX - 1))
    const fits = await csv('x'.repeat(MAX) + '\n')
    expect((await fits.cell(0, 0)).length).toBe(MAX)
    expect(fits.warnings).toEqual([])
  })
})

describe('an entry longer than a cell holds', () => {

  test('typed or pasted is refused whole, naming the cell, and the view can ask why before', async () => {
    const { engine, cell } = await csv('a,b\n')
    const inputs = [
      { r: 0, c: 0, input: 'new' },
      { r: 0, c: 1, input: long },
    ]
    for (const opts of [{}, { validate: true }, { around: true }]) {
      await expect(Promise.resolve().then(() => engine.call('xlsx.set', [0, inputs, opts]))).rejects.toThrow(`B1: ${refusal}`)
      expect([await cell(0, 0), await cell(0, 1)]).toEqual(['a', 'b'])
    }
    expect(await engine.call('xlsx.refused', [0, inputs, {}])).toEqual({ r: 0, c: 1, message: `B1: ${refusal}` })
    // (what only looks like a formula is a text)
    await expect(Promise.resolve().then(() => engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: `=1+${' '.repeat(MAX)}+` }]]))).rejects.toThrow(refusal)
  })

  test('one that fits is taken, also with the apostrophe before it', async () => {
    const { engine, cell } = await csv('a\n')
    for (const input of ['x'.repeat(MAX), "'" + 'y'.repeat(MAX)]) {
      await engine.call('xlsx.set', [0, [{ r: 0, c: 0, input }]])
      expect((await cell(0, 0)).length).toBe(MAX)
    }
  })

  test('a replacement that would grow a cell past it is refused', async () => {
    const { engine, cell } = await csv('aaaa\n')
    await expect(Promise.resolve().then(() => engine.call('xlsx.replace', [0, 'a', 'b'.repeat(10_000)]))).rejects.toThrow(refusal)
    expect(await cell(0, 0)).toBe('aaaa')
  })

  test('that `&` joins is cut at what a cell holds, one a function makes is #VALUE!; inside a formula it is all there (#1707)', async () => {
    const { engine, cell } = await csv('x\n')
    await engine.call('xlsx.set', [
      0,
      [
        { r: 1, c: 0, input: '=REPT("a",20000)' },
        { r: 2, c: 0, input: '=A2&A2' },
        { r: 3, c: 0, input: '=CONCATENATE(A2,A2)' },
        { r: 4, c: 0, input: '=LEN(A4)' },
        { r: 5, c: 0, input: '=SUBSTITUTE(A2,"a","bb")' },
        { r: 6, c: 0, input: '=LEN(A2)' },
        { r: 7, c: 0, input: '=LEN(A3)' },
        { r: 8, c: 0, input: '=LEN(A2&A2)' },
        { r: 9, c: 0, input: '=RIGHT(A2&A2&"end",5)' },
      ],
    ])
    const block = (await engine.call('xlsx.block', [0, 0, 10])) as BlockOut
    const shown = (r: number) => block.rows.find((x) => x.r === r)?.cells[0][1]
    expect([3, 4, 5, 6, 7, 8, 9].map(shown)).toEqual(['#VALUE!', '#VALUE!', '#VALUE!', '20000', '32767', '40000', 'aaend'])
    expect(shown(2)).toBe('a'.repeat(32_767))
    expect((await cell(1, 0)).length).toBe(20_000)
  })

  test('a text grows no further inside a formula than four times of that, and a function makes none longer than a cell holds or it was given', async () => {
    const { engine } = await csv('x\n')
    const list: [string, string][] = [
      ['LEN(LET(a,REPT("a",32767),a&a&a&a))', '131068'],
      ['LEN(LET(a,REPT("a",32767),a&a&a&a&"12345"))', '#VALUE!'],
      ['LEN(SUBSTITUTE(REPT("a",32767)&REPT("a",9),"a","b"))', '32776'],
      ['LEN(SUBSTITUTE(REPT("a",32767),"a",REPT("b",32767)))', '#VALUE!'],
      ['LEN(SUBSTITUTE(REPT("a",32767),"a","bb",1))', '#VALUE!'],
      ['LEN(REPLACE(REPT("a",32767)&"bc",1,1,"d"))', '32769'],
      ['LEN(REPLACE(REPT("a",32767),1,0,"d"))', '#VALUE!'],
      ['LEN(CONCAT(REPT("a",32767)&"bc"))', '32769'],
      ['LEN(CONCAT(REPT("a",32767),"bc"))', '#VALUE!'],
      ['LEN(TEXTJOIN("",TRUE,REPT("a",32767)&"bc"))', '32769'],
      ['LEN(ENCODEURL(REPT("é",20000)))', '#VALUE!'],
      ['LEN(REGEXREPLACE(REPT("a",32767),"a","bb"))', '#VALUE!'],
      // (never half a character)
      ['LEN(A1)', '32766'],
      ['LEN(TEXT(A1,"@@"))', '#VALUE!'],
      ['VALUETOTEXT(A1,1)', '#VALUE!'],
      ['LEN(ASC(REPT("ガ",20000)))', '#VALUE!'],
      ['LEN(TEXT(A1&"bc","@"))', '32768'],
    ]
    await engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: '=REPT("a",32766)&UNICHAR(128512)' }, ...list.map(([f], i) => ({ r: i + 1, c: 0, input: `=${f}` }))]])
    const block = (await engine.call('xlsx.block', [0, 0, 20])) as BlockOut
    expect(list.map(([f], i) => [f, block.rows.find((x) => x.r === i + 1)?.cells[0][1]])).toEqual(list)
  })

  test('in a room, what is refused where it is typed reaches nobody', async () => {
    const { startCollab, CollabHub, MemoryTransport } = await import('../src/collab')
    const hub = new CollabHub()
    const open = async (name: string) => {
      const client = await DocumentClient.open(new Blob(['a,b\n']), { worker: false, name: 'a.csv' })
      await client.call('xlsx.load', 0)
      const collab = startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name } })
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 10))
      return { client, collab }
    }
    const [a, b] = [await open('A'), await open('B')]
    await expect(Promise.resolve(a.client.call('xlsx.set', 0, [{ r: 0, c: 0, input: long }]))).rejects.toThrow(refusal)
    ;((await a.client.call('xlsx.set', 0, [{ r: 0, c: 1, input: 'after' }])) as XlsxEditResult).sheet
    const read = async (c: DocumentClient) => (await c.call('xlsx.cell', 0, 0, 0))!.value + (await c.call('xlsx.cell', 0, 0, 1))!.value
    for (let i = 0; i < 300 && (await read(b.client)) !== 'aafter'; i++) await new Promise((r) => setTimeout(r, 10))
    expect([await read(a.client), await read(b.client)]).toEqual(['aafter', 'aafter'])
    a.collab.close()
    b.collab.close()
  })
})

describe('a cell that a file gave more than it holds', () => {
  const tail = 'x'.repeat(40_000)
  const open = async () => {
    const engine = new Engine(() => {})
    await engine.open(new Blob([`<table><tr><td>foo ${tail}</td></tr><tr><td>foo</td></tr></table>`]), { name: 'a.xls' })
    await engine.call('xlsx.load', [0])
    await new Promise((r) => setTimeout(r, 50))
    const cell = async (r: number) => ((await engine.call('xlsx.cell', [0, r, 0])) as CellDetail).value
    expect((await cell(0)).length).toBe(40_004)
    return { engine, cell }
  }
  const replace = (engine: Engine, q: string, by: string) => engine.call('xlsx.replace', [0, q, by]) as Promise<XlsxEditResult>

  test('is replaced in downwards with the others', async () => {
    const { engine, cell } = await open()
    expect((await replace(engine, 'foo', 'f')).replaced).toEqual({ cells: 2, left: 0 })
    expect([(await cell(0)).length, await cell(1)]).toEqual([40_002, 'f'])
  })

  test('is left and named by a Replace all that would make it longer, and the others are replaced', async () => {
    const { engine, cell } = await open()
    expect((await replace(engine, 'foo', 'fooo')).replaced).toEqual({ cells: 1, left: 0, long: ['A1'] })
    expect([(await cell(0)).length, await cell(1)]).toEqual([40_004, 'fooo'])
  })

  test('takes a shorter or equally long entry, not a longer one', async () => {
    const { engine, cell } = await open()
    const set = (input: string) => Promise.resolve().then(() => engine.call('xlsx.set', [0, [{ r: 0, c: 0, input }]]))
    await set('y'.repeat(40_004))
    await set('y'.repeat(39_000))
    expect((await cell(0)).length).toBe(39_000)
    await expect(set('y'.repeat(39_001))).rejects.toThrow(refusal)
  })
})

describe('a cell that an .xlsx file gave more than it holds, among its shared strings', () => {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings'
  const file = () =>
    book({
      sheets: [{ name: 'S', rows: '<row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2" t="s"><v>1</v></c></row>' }],
      types: '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
      rels: `<Relationship Id="rIdSst" Type="${REL}" Target="sharedStrings.xml"/>`,
      parts: { 'xl/sharedStrings.xml': `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>foo ${'x'.repeat(40_000)}</t></si><si><t>foo</t></si></sst>` },
    })
  const join = async (hub?: CollabHub, name = 'Ann') => {
    const client = await DocumentClient.open(await file(), { worker: false, name: 'a.xlsx' })
    await client.call('xlsx.load', 0)
    const collab = hub && startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'long', user: { name } })
    await new Promise((r) => setTimeout(r, 60))
    const cells = async () => Promise.all([0, 1].map(async (r) => ((await client.call('xlsx.cell', 0, r, 0)) as CellDetail).value))
    return { client, cells, close: () => (collab?.close(), client.destroy()) }
  }

  test('is changed downwards, by an entry and by Replace all', async () => {
    const { client, cells, close } = await join()
    expect(((await client.call('xlsx.replace', 0, 'foo', 'f')) as XlsxEditResult).replaced).toEqual({ cells: 2, left: 0 })
    expect((await cells()).map((t) => t.length)).toEqual([40_002, 1])
    await client.call('xlsx.set', 0, [{ r: 0, c: 0, input: 'y'.repeat(39_000) }])
    expect((await cells())[0].length).toBe(39_000)
    close()
  })

  test('is left by a Replace all in every copy of a room', async () => {
    const hub = new CollabHub()
    const [a, b] = [await join(hub), await join(hub, 'Bo')]
    expect(((await a.client.call('xlsx.replace', 0, 'foo', 'barbar')) as XlsxEditResult).replaced).toEqual({ cells: 1, left: 0, long: ['A1'] })
    await new Promise((r) => setTimeout(r, 100))
    const late = await join(hub, 'Cy')
    for (const x of [a, b, late]) expect((await x.cells()).map((t) => t.length)).toEqual([40_004, 6])
    // the long one alone is left: Ann is told, and nothing is sent
    await expect(Promise.resolve(a.client.call('xlsx.replace', 0, 'foo', 'food'))).rejects.toThrow(refusal)
    // …and where the others were changed meanwhile, there is nothing to do in a copy
    await Promise.all([b.client.call('xlsx.set', 0, [{ r: 1, c: 0, input: 'z' }]), a.client.call('xlsx.replace', 0, 'barbar', 'foo')])
    await new Promise((r) => setTimeout(r, 100))
    const texts = await Promise.all([a, b, late].map((x) => x.cells()))
    expect(texts[1]).toEqual(texts[0])
    expect(texts[2]).toEqual(texts[0])
    for (const x of [a, b, late]) x.close()
  })
})

describe('a CSV file with more columns than a sheet and a longer field than a cell', () => {
  const columns = ','.repeat(16_400) + 'z'

  test('says both in one message', async () => {
    const { warnings } = await csv(`${long}${columns}\n`)
    expect(warnings).toHaveLength(1)
    expect(warnings[0]).toContain('16,401 columns')
    expect(warnings[0]).toContain('Cell A1 of the file holds 40,000 characters')
  })

  test('also when the field is found later, in a row that stayed in the file', async () => {
    const rows = Array.from({ length: 200 }, (_, i) => (i ? `r${i},1` : `a${columns}`))
    rows[150] = `${long},1`
    const { warnings, cell } = await csv(rows.join('\n'), { residentCells: 20, pageRows: 16 })
    await cell(150, 0)
    expect(warnings.at(-1)).toContain('16,401 columns')
    expect(warnings.at(-1)).toContain('Cell A151 of the file')
  })
})
