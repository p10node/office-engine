/**
 * What a cell holds goes with it (#617, #618, #619, #621): copy, cut, paste, fill, sort, Delete and typing over, with
 * rich text, links, pictures placed in cells and one-cell array formulas, in one copy, in the saved file and in a room.
 */
import { describe, expect, test } from 'bun:test'
import { at, book, openBook, rows } from './xlsx-builder'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import { cutEdited, pasteCut, pendingCut } from '../src/core/xlsx/clip'
import { MAX_COL, MAX_ROWS } from '../src/core/xlsx/limits'
import type { Range, SheetOp, XlsxClip, XlsxEditResult } from '../src/core/xlsx/types'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const SHEET1 = 'xl/worksheets/sheet1.xml'
const RELS1 = 'xl/worksheets/_rels/sheet1.xml.rels'
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

type Opened = Awaited<ReturnType<typeof openBook>>
const range = (a: string, b = a): Range => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })
const sheetOp = (o: Opened, sheet: number, op: object) => o.engine.call('xlsx.sheetOp', [sheet, op])
const copy = (o: Opened, g: Range, cut = false, sheet = 0) => o.engine.call('xlsx.copy', [sheet, g, cut]) as Promise<XlsxClip>
/** pastes `clip` with its top left at `to`, as the view does */
const paste = (o: Opened, clip: XlsxClip, to: string, more: object = {}, sheet = 0) => {
  const p = at(to)
  const w = Math.max(...clip.cells.map((row) => row.length))
  return sheetOp(o, sheet, { op: 'paste', range: { r0: p.r, c0: p.c, r1: p.r + clip.cells.length - 1, c1: p.c + w - 1 }, cells: clip.cells, ...(clip.size ? { size: clip.size } : {}), from: { sheet: clip.sheet, r0: clip.range.r0, c0: clip.range.c0 }, ...more })
}
/** Ctrl+X, Ctrl+V as the view does them: the paste clears the cells cut, in the same step */
const cutPaste = async (o: Opened, from: Range, to: string, sheet = 0) => paste(o, await copy(o, from, true), to, { moved: true, clears: true }, sheet)
const links = async (o: Opened, ref: string, sheet = 0) => ((await o.engine.call('xlsx.cell', [sheet, at(ref).r, at(ref).c])) as { links?: { href?: string }[] } | undefined)?.links?.map((l) => l.href) ?? []
const xmlOf = async (o: Opened, part = SHEET1) => (await o.save()).text(part)
const cellOf = (xml: string, ref: string) => new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(xml)?.[0] ?? ''
const linksOf = (xml: string) => [...xml.matchAll(/<hyperlink ([^>]*)\/>/g)].map((m) => /ref="([^"]*)"/.exec(m[1])![1]).sort()

// ---- #619: a link, rich text (inline and shared), an array formula of one cell, a picture placed in a cell
const RICH = '<r><t xml:space="preserve">Pay </t></r><r><rPr><b/><color rgb="FFFF0000"/></rPr><t>today</t></r>'
const relsXml = (urls: string[]) =>
  `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${urls.map((u, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/hyperlink" Target="${u}" TargetMode="External"/>`).join('')}</Relationships>`
const holding = () =>
  book({
    sheets: [{ name: 'S' }, { name: 'T' }],
    parts: {
      [SHEET1]:
        `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>` +
        `<row r="1"><c r="A1" t="inlineStr"><is><t>Site</t></is></c><c r="B1" t="inlineStr"><is>${RICH}</is></c><c r="C1"><f t="array" ref="C1">MAX(E1:E3*2)</f><v>6</v></c><c r="D1" t="e" vm="1"><v>#VALUE!</v></c><c r="E1"><v>1</v></c></row>` +
        '<row r="2"><c r="E2"><v>2</v></c></row><row r="3"><c r="E3"><v>3</v></c></row>' +
        '<row r="5"><c r="A5" t="inlineStr"><is><t>Other</t></is></c><c r="D5" t="e" vm="2"><v>#VALUE!</v></c></row>' +
        '</sheetData><hyperlinks><hyperlink ref="A1" r:id="rId1" tooltip="the site"/><hyperlink ref="A5" r:id="rId2"/></hyperlinks></worksheet>',
      [RELS1]: relsXml(['https://example.com/', 'https://example.com/other']),
    },
  })
/** what the copy of A1:D1 at row `r` holds */
const expectHeld = (xml: string, r: number) => {
  expect(cellOf(xml, `B${r}`)).toContain(`<is>${RICH}</is>`)
  expect(cellOf(xml, `C${r}`)).toContain(`<f t="array" ref="C${r}">`)
  expect(cellOf(xml, `D${r}`)).toContain('vm="1"')
  expect(linksOf(xml)).toContain(`A${r}`)
}

describe('copy, cut and fill take all a cell holds (#619)', () => {
  test('copy: the link, the runs, the array mark and the picture are pasted, and Undo and Redo take and bring them', async () => {
    const o = await openBook(await holding())
    const before = await xmlOf(o)
    await paste(o, await copy(o, range('A1', 'D1')), 'A8')
    let xml = await xmlOf(o)
    expectHeld(xml, 8)
    expect(linksOf(xml)).toEqual(['A1', 'A5', 'A8'])
    expect(await links(o, 'A8')).toEqual(['https://example.com/'])
    expect(xml).toMatch(/<hyperlink ref="A8"[^>]*tooltip="the site"/)
    // read again from the saved file
    const again = await openBook((await o.save()).blob)
    expect(await links(again, 'A8')).toEqual(['https://example.com/'])
    expectHeld(await xmlOf(again), 8)
    expect(await again.formula(0, 7, 2)).toBe('=MAX(E8:E10*2)')
    await o.engine.call('xlsx.undo', [])
    xml = await xmlOf(o)
    expect(linksOf(xml)).toEqual(['A1', 'A5'])
    expect(cellOf(xml, 'D8')).toBe('')
    expect(cellOf(xml, 'B1')).toBe(cellOf(before, 'B1'))
    await o.engine.call('xlsx.redo', [])
    expectHeld(await xmlOf(o), 8)
  })

  test('pasted over a cell, the target loses its own link and picture', async () => {
    const o = await openBook(await holding())
    // (E1 has no link and no picture)
    await paste(o, await copy(o, range('E1')), 'A5')
    await paste(o, await copy(o, range('D1')), 'D5')
    let xml = await xmlOf(o)
    expect(linksOf(xml)).toEqual(['A1'])
    expect(await links(o, 'A5')).toEqual([])
    expect(cellOf(xml, 'D5')).toContain('vm="1"')
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    xml = await xmlOf(o)
    expect(linksOf(xml)).toEqual(['A1', 'A5'])
    expect(cellOf(xml, 'D5')).toContain('vm="2"')
    expect(await links(o, 'A5')).toEqual(['https://example.com/other'])
  })

  test('cut: all of it moves; pasted onto an overlapping place too', async () => {
    const o = await openBook(await holding())
    await cutPaste(o, range('A1', 'D1'), 'A8')
    let xml = await xmlOf(o)
    expectHeld(xml, 8)
    expect(linksOf(xml)).toEqual(['A5', 'A8'])
    expect(cellOf(xml, 'D1')).not.toContain('vm=')
    // one column to the right, over itself
    await cutPaste(o, range('A8', 'D8'), 'B8')
    xml = await xmlOf(o)
    expect(linksOf(xml)).toEqual(['A5', 'B8'])
    expect(cellOf(xml, 'C8')).toContain(`<is>${RICH}</is>`)
    expect(cellOf(xml, 'D8')).toContain('<f t="array" ref="D8">')
    expect(cellOf(xml, 'E8')).toContain('vm="1"')
    for (let i = 0; i < 4; i++) await o.engine.call('xlsx.undo', [])
    xml = await xmlOf(o)
    expectHeld(xml, 1)
    expect(linksOf(xml)).toEqual(['A1', 'A5'])
  })

  test('cut to another sheet', async () => {
    const o = await openBook(await holding())
    await o.load(1)
    await cutPaste(o, range('A1', 'D1'), 'A1', 1)
    const saved = await o.save()
    const xml = await saved.text('xl/worksheets/sheet2.xml')
    expectHeld(xml, 1)
    expect(await saved.text(SHEET1)).not.toContain('ref="A1"')
    const again = await openBook((await o.save()).blob)
    await again.load(1)
    expect(await links(again, 'A1', 1)).toEqual(['https://example.com/'])
  })

  test('fill down and fill right repeat all of it, and replace what the targets held', async () => {
    const o = await openBook(await holding())
    await sheetOp(o, 0, { op: 'fill', range: range('A1', 'D5'), dir: 'down' })
    let xml = await xmlOf(o)
    for (const r of [2, 3, 4, 5]) {
      expect(cellOf(xml, `B${r}`)).toContain(`<is>${RICH}</is>`)
      expect(cellOf(xml, `C${r}`)).toContain(`<f t="array" ref="C${r}">`)
      expect(cellOf(xml, `D${r}`)).toContain('vm="1"')
      expect(await links(o, `A${r}`)).toEqual(['https://example.com/'])
    }
    // (an element for each cell, also where they share the link)
    expect(linksOf(xml)).toEqual(['A1', 'A2', 'A3', 'A4', 'A5'])
    await o.engine.call('xlsx.undo', [])
    xml = await xmlOf(o)
    expect(linksOf(xml)).toEqual(['A1', 'A5'])
    expect(cellOf(xml, 'D5')).toContain('vm="2"')

    await sheetOp(o, 0, { op: 'fill', range: range('B1', 'D1'), dir: 'right' })
    xml = await xmlOf(o)
    expect(cellOf(xml, 'D1')).toContain(`<is>${RICH}</is>`)
    expect(cellOf(xml, 'D1')).not.toContain('vm=')
    await sheetOp(o, 0, { op: 'fill', range: range('A5', 'B5'), dir: 'right' })
    expect(await links(o, 'B5')).toEqual(['https://example.com/other'])
  })

  test('a series repeats the link, and gives its new values no runs of the old one', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'S' }],
        parts: {
          [SHEET1]: `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t>Item 1</t></r></is></c></row></sheetData><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks></worksheet>`,
          [RELS1]: relsXml(['https://example.com/']),
        },
      }),
    )
    await sheetOp(o, 0, { op: 'fill', range: range('A1', 'A3'), dir: 'down', mode: 'series', src: range('A1') })
    const xml = await xmlOf(o)
    expect(cellOf(xml, 'A2')).toContain('>Item 2<')
    expect(cellOf(xml, 'A2')).not.toContain('<r>')
    expect(await links(o, 'A3')).toEqual(['https://example.com/'])
  })

  test('rich text of a shared string stays that shared string', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'S', rows: '<row r="1"><c r="A1" t="s"><v>0</v></c></row>' }],
        rels: `<Relationship Id="rIdSst" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`,
        parts: { 'xl/sharedStrings.xml': `<sst xmlns="${MAIN}" count="1" uniqueCount="1"><si>${RICH}</si></sst>` },
      }),
    )
    await paste(o, await copy(o, range('A1')), 'A3')
    await sheetOp(o, 0, { op: 'fill', range: range('A3', 'A4'), dir: 'down' })
    await cutPaste(o, range('A4'), 'C4')
    const xml = await xmlOf(o)
    for (const ref of ['A3', 'C4']) expect(cellOf(xml, ref)).toContain('t="s"><v>0</v>')
    expect(await o.shown(0, 3, 2)).toBe('Pay today')
  })

  test('cells that come from a peer are checked: nothing else is written into the sheet', async () => {
    const o = await openBook(await holding())
    const evil = { c: ' vm="1"/><c r="Z9"', is: '<t>x</t></is></c><c r="Z9"><is><t>y</t>', f: ' ca="1" x="', link: { to: 'javascript:alert(1)' } }
    await sheetOp(o, 0, { op: 'paste', range: range('A10'), cells: [[[2, 'x', 0, null, null, evil]]], from: { sheet: SHEET1, r0: 0, c0: 0 } })
    const xml = await xmlOf(o)
    expect(xml).not.toContain('Z9')
    expect(cellOf(xml, 'A10')).toContain('>x<')
    expect(linksOf(xml)).toEqual(['A1', 'A5'])
  })
})

describe('a pasted block ends where the selection does (#618)', () => {
  const lists = () =>
    book({
      sheets: [
        { name: 'New', rows: rows([[null], [10], [20]]) },
        { name: 'Report', rows: rows([[null], [111, null, { f: 'SUM(A2:A6)', v: 1665 }], [222], [333], [444], [555], [666]]) },
      ],
    })

  for (const how of ['copy', 'cut'] as const)
    test(`${how}: the empty cells at its end empty what they are pasted on, and Undo brings it back`, async () => {
      const o = await openBook(await lists())
      await o.load(1)
      const clip = await copy(o, range('A2', 'A6'), how === 'cut')
      expect(clip.cells.length).toBe(2)
      expect(clip.size).toEqual([5, 1])
      await paste(o, clip, 'A2', how === 'cut' ? { moved: true, clears: true } : {}, 1)
      for (const [r, v] of [[1, '10'], [2, '20'], [3, ''], [4, ''], [5, ''], [6, '666']] as const) expect(await o.shown(1, r, 0)).toBe(v)
      // (cut cells put over all a formula reads leave it nothing to read, as in Excel: #1585)
      expect(await o.shown(1, 1, 2)).toBe(how === 'cut' ? '#REF!' : '30')
      await o.engine.call('xlsx.undo', [])
      expect(await o.shown(1, 1, 2)).toBe('1665')
    })

  test('past the last row of an Excel sheet, in a sheet longer than one', async () => {
    const rows = 1_048_590
    const o = await openBook(new File(['x,y\n'.repeat(3) + '\n,\n' + 'x,y\n'.repeat(rows - 5)], 'long.csv', { type: 'text/csv' }))
    const clip = await copy(o, range('B3', 'C5'))
    expect([clip.cells.length, clip.size]).toEqual([3, [3, 2]])
    const r0 = 1_048_580
    await sheetOp(o, 0, { op: 'paste', range: { r0, c0: 0, r1: r0 + 2, c1: 0 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 2, c0: 1 } })
    const texts = async () => ((await o.engine.call('xlsx.block', [0, r0 - 1, r0 + 4])) as { rows: { r: number; cells: [number, string][] }[] }).rows.map((r) => `${r.r - r0}: ${r.cells.map((c) => c[1]).join()}`)
    expect(await texts()).toEqual(['-1: x,y', '0: y', '3: x,y'])
    await o.engine.call('xlsx.undo', [])
    expect(await texts()).toEqual(['-1: x,y', '0: x,y', '1: x,y', '2: x,y', '3: x,y'])
  })

  test('empty columns at its right too; a selection with nothing past its cells says no size', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1], [null], [null], [5, 6, 7]]) }] }))
    const clip = await copy(o, range('A1', 'C1'))
    expect(clip.size).toBeUndefined()
    expect((await copy(o, range('A1', 'E1'))).size).toEqual([1, 5])
    await paste(o, await copy(o, range('A1', 'C1')), 'A4')
    expect([await o.shown(0, 3, 0), await o.shown(0, 3, 1), await o.shown(0, 3, 2)]).toEqual(['1', '', ''])
  })

  test('whole columns: the target below is emptied in the pasted columns, without a cell for every row', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, 2, null, 'x', 'y', 'keep'], [3], [null, null, null, 'z'], [null, null, null, null, 'w']]) }] }))
    const clip = await copy(o, { r0: 0, c0: 0, r1: 1048575, c1: 1 })
    expect(clip.cells.length).toBe(4)
    expect(clip.size).toEqual([1048576, 2])
    await paste(o, clip, 'D1')
    const read = async () => Promise.all([0, 1, 2, 3].map(async (r) => [await o.shown(0, r, 3), await o.shown(0, r, 4), await o.shown(0, r, 5)]))
    expect(await read()).toEqual([['1', '2', 'keep'], ['3', '', ''], ['', '', ''], ['', '', '']])
    // pasted further down: what is above stays
    await o.engine.call('xlsx.undo', [])
    await paste(o, clip, 'D3')
    expect(await read()).toEqual([['x', 'y', 'keep'], ['', '', ''], ['1', '2', ''], ['3', '', '']])
  })

  test('whole rows: the target to the right is emptied, with its links', async () => {
    const o = await openBook(await holding())
    const clip = await copy(o, { r0: 1, c0: 0, r1: 1, c1: 16383 })
    await paste(o, clip, 'A5')
    const xml = await xmlOf(o)
    expect(cellOf(xml, 'A5')).toBe('')
    expect(cellOf(xml, 'D5')).toBe('')
    expect(cellOf(xml, 'E5')).toContain('<v>2</v>')
    expect(linksOf(xml)).toEqual(['A1'])
  })

  test('the empty rows of a block go around the rows a filter hides', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['h'], [1], [2], [3], [4]]) + '' }] }))
    await sheetOp(o, 0, { op: 'paste', range: range('A2'), cells: [[[0, 9, 0]]], size: [3, 1], skip: [[2, 2]], from: { sheet: SHEET1, r0: 0, c0: 0 } })
    expect(await Promise.all([1, 2, 3, 4].map((r) => o.shown(0, r, 0)))).toEqual(['9', '2', '', ''])
  })
})

describe('sorting takes pictures and runs with their rows (#617)', () => {
  const pictures = () =>
    book({
      sheets: [
        {
          name: 'S',
          rows:
            '<row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c></row>' +
            ['Pear', 'Apple', 'Fig'].map((n, i) => `<row r="${i + 2}"><c r="A${i + 2}" t="inlineStr"><is><r><rPr><b/></rPr><t>${n}</t></r></is></c><c r="B${i + 2}" t="e" vm="${i + 1}"><v>#VALUE!</v></c><c r="C${i + 2}"><f t="array" ref="C${i + 2}">SUM(D${i + 2}:E${i + 2}*${i + 1})</f><v>0</v></c></row>`).join(''),
        },
      ],
    })
  const state = async (o: Opened) => {
    const xml = await xmlOf(o)
    return [2, 3, 4].map((r) => [/<t>(\w+)<\/t>/.exec(cellOf(xml, `A${r}`))?.[1], /<r>/.test(cellOf(xml, `A${r}`)), /vm="(\d)"/.exec(cellOf(xml, `B${r}`))?.[1], /t="array" ref="(\w+)"[^>]*>[^<]*\*(\d)/.exec(cellOf(xml, `C${r}`))?.slice(1).join(' ')])
  }

  test('each item keeps its picture, runs and array mark; Undo and Redo too', async () => {
    const o = await openBook(await pictures())
    const before = await state(o)
    await sheetOp(o, 0, { op: 'sort', range: range('A2', 'C4'), col: 0 })
    const sorted = [['Apple', true, '2', 'C2 2'], ['Fig', true, '3', 'C3 3'], ['Pear', true, '1', 'C4 1']]
    expect(await state(o)).toEqual(sorted)
    await o.engine.call('xlsx.undo', [])
    expect(await state(o)).toEqual(before)
    await o.engine.call('xlsx.redo', [])
    expect(await state(o)).toEqual(sorted)
  })
})

describe('a link goes with the content of its cell (#621)', () => {
  const linked = () =>
    book({
      sheets: [{ name: 'S' }],
      parts: {
        [SHEET1]:
          `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>` +
          ['Plan', 'Budget', 'https://example.com/old'].map((t, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="inlineStr"><is><t>${t}</t></is></c></row>`).join('') +
          '</sheetData><hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id="rId2"/><hyperlink ref="A3" r:id="rId3"/><hyperlink ref="B1:B4" r:id="rId1"/></hyperlinks></worksheet>',
        [RELS1]: relsXml(['https://example.com/plan', 'https://example.com/budget', 'https://example.com/old']),
      },
    })

  test('Delete takes the links of the cells, those of a longer range only for the cells cleared; Undo and Redo', async () => {
    const o = await openBook(await linked())
    await sheetOp(o, 0, { op: 'clear', range: range('A1', 'B2') })
    let xml = await xmlOf(o)
    expect(linksOf(xml)).toEqual(['A3', 'B3', 'B4'])
    expect(await links(o, 'A1')).toEqual([])
    const again = await openBook((await o.save()).blob)
    expect(await links(again, 'A1')).toEqual([])
    expect(await links(again, 'B3')).toEqual(['https://example.com/plan'])
    await o.engine.call('xlsx.undo', [])
    xml = await xmlOf(o)
    expect(linksOf(xml)).toEqual(['A1', 'A2', 'A3', 'B1:B4'])
    expect(await links(o, 'A2')).toEqual(['https://example.com/budget'])
    await o.engine.call('xlsx.redo', [])
    expect(linksOf(await xmlOf(o))).toEqual(['A3', 'B3', 'B4'])
    // cells with a link and nothing in them
    await sheetOp(o, 0, { op: 'clear', range: range('B3', 'B9') })
    expect(linksOf(await xmlOf(o))).toEqual(['A3'])
    await o.engine.call('xlsx.undo', [])
    expect(linksOf(await xmlOf(o))).toEqual(['A3', 'B3', 'B4'])
  })

  test('typing: an address becomes the link, other text keeps it, nothing takes it away', async () => {
    const o = await openBook(await linked())
    await o.set(0, 'A1', 'New text')
    await o.set(0, 'A3', 'https://example.com/new')
    await o.set(0, 'A2', '')
    expect(await links(o, 'A1')).toEqual(['https://example.com/plan'])
    expect(await links(o, 'A3')).toEqual(['https://example.com/new'])
    expect(await links(o, 'A2')).toEqual([])
    const saved = await o.save()
    expect(linksOf(await saved.text(SHEET1))).toEqual(['A1', 'A3', 'B1:B4'])
    expect(await saved.text(RELS1)).toContain('Target="https://example.com/new"')
    const again = await openBook((await o.save()).blob)
    expect(await links(again, 'A3')).toEqual(['https://example.com/new'])
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await links(o, 'A2')).toEqual(['https://example.com/budget'])
    expect(await links(o, 'A3')).toEqual(['https://example.com/old'])
    expect(await xmlOf(o, RELS1)).not.toContain('example.com/new')
  })
})

describe('in a room', () => {
  const join = async (hub: CollabHub, file: Blob, name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(20)
    const transport = new MemoryTransport(hub, () => 0)
    return { client, transport, collab: startCollab(client, { transport, room: 'holds', user: { name } }) }
  }
  type Copy = Awaited<ReturnType<typeof join>>
  const settle = async (all: Copy[]) => {
    for (let i = 0; i < 40; i++) {
      await sleep(10)
      if (all.every((x) => !(x.collab as unknown as { pending?: unknown[] }).pending?.length)) break
    }
    await sleep(30)
  }
  const sheet = async (x: Copy) => {
    const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
    const xml = new TextDecoder().decode(await zip.bytes(SHEET1))
    return xml.slice(xml.indexOf('<sheetData'))
  }
  const op = (x: Copy, o: object) => x.client.call('xlsx.sheetOp', 0, o as never)

  test('paste, fill, sort, Delete, typing and their undo end alike on every copy, one joined from a snapshot too', async () => {
    const hub = new CollabHub()
    const file = await holding()
    const a = await join(hub, file, 'Ann')
    const b = await join(hub, file, 'Bob')
    await settle([a, b])
    const clip = await a.client.call('xlsx.copy', 0, range('A1', 'D2'))
    await op(a, { op: 'paste', range: range('A8', 'D9'), cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 0 } })
    await settle([a, b])
    expectHeld(await sheet(b), 8)
    expect(await sheet(b)).toEqual(await sheet(a))
    // one that opens what is saved now, and follows from there
    const c = await join(hub, await a.client.call('save'), 'Cem')
    await settle([a, b, c])
    const all = [a, b, c]
    const alike = async () => {
      await settle(all)
      const state = await sheet(a)
      expect(await sheet(b)).toEqual(state)
      expect(await sheet(c)).toEqual(state)
      return state
    }
    await op(b, { op: 'fill', range: range('A8', 'D10'), dir: 'down' })
    expect(linksOf(await alike())).toEqual(expect.arrayContaining(['A9', 'A10']))
    await b.client.call('xlsx.set', 0, [{ r: 0, c: 0, input: 'https://example.com/new' }])
    await alike()
    await op(a, { op: 'clear', range: range('A8', 'A10') })
    expect(linksOf(await alike())).toEqual(['A1', 'A5'])
    await a.client.call('xlsx.undo')
    expect(linksOf(await alike())).toEqual(['A1', 'A10', 'A5', 'A8', 'A9'])
    const unsorted = await alike()
    await op(a, { op: 'sort', range: range('A1', 'E3'), col: 4, desc: true })
    const sorted = await alike()
    expect(cellOf(sorted, 'D3')).toContain('vm="1"')
    expect(cellOf(sorted, 'B3')).toContain(`<is>${RICH}</is>`)
    await a.client.call('xlsx.undo')
    // (a row written anew may have its attributes in another order)
    const plain = (xml: string) => xml.replaceAll(' vm="1" t="e"', ' t="e" vm="1"').replaceAll(' vm="2" t="e"', ' t="e" vm="2"')
    expect(plain(await alike())).toBe(plain(unsorted))
    // Bob's typing, the fill and the paste, taken back by those who made them
    await b.client.call('xlsx.undo')
    await b.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    const end = await alike()
    expect(linksOf(end)).toEqual(['A1', 'A5'])
    expect(cellOf(end, 'D8')).toBe('')
    for (const x of all) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)
})

// ---- a table that grows (#417) beside cells that are pasted, linked or rich
const tabled = () =>
  book({
    sheets: [{ name: 'S' }],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      [SHEET1]:
        `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>` +
        '<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Qty</t></is></c><c r="F1" t="inlineStr"><is><t>Site</t></is></c></row>' +
        '<row r="2"><c r="A2" t="inlineStr"><is><t>Pen</t></is></c><c r="B2"><v>2</v></c><c r="F2" t="inlineStr"><is>' + RICH + '</is></c></row>' +
        '</sheetData><hyperlinks><hyperlink ref="F1" r:id="rId2"/><hyperlink ref="G1" r:id="rId2"/></hyperlinks><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>',
      [RELS1]: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/><Relationship Id="rId2" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${MAIN}" id="1" name="List" displayName="List" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>`,
    },
  })
const tableOf = async (save: () => Promise<Blob>) => {
  const zip = await ZipArchive.open(await openSource(await save()))
  return / ref="([^"]*)"/.exec(new TextDecoder().decode(await zip.bytes('xl/tables/table1.xml')))![1]
}

describe('a table that grows beside what cells hold (#417)', () => {
  const file = (o: Opened) => () => o.engine.call('save', []) as Promise<Blob>
  const pasteGrow = (o: Opened, clip: XlsxClip, to: string) => paste(o, clip, to, { grow: true })

  test('a pasted link without a value makes no table grow; one with a value does, and Undo takes back both', async () => {
    const o = await openBook(await tabled())
    // (G1: a link on a cell that holds nothing)
    await pasteGrow(o, await copy(o, range('G1')), 'A3')
    expect(await tableOf(file(o))).toBe('A1:B2')
    expect(await links(o, 'A3')).toEqual(['https://example.com/'])
    await o.engine.call('xlsx.undo', [])
    await pasteGrow(o, await copy(o, range('F1')), 'A3')
    expect(await tableOf(file(o))).toBe('A1:B3')
    expect(await o.shown(0, 2, 0)).toBe('Site')
    expect(await links(o, 'A3')).toEqual(['https://example.com/'])
    // (the growth is a step of its own, over the paste)
    await o.engine.call('xlsx.undo', [])
    expect(await tableOf(file(o))).toBe('A1:B2')
    expect(await links(o, 'A3')).toEqual(['https://example.com/'])
    await o.engine.call('xlsx.undo', [])
    expect(await links(o, 'A3')).toEqual([])
    expect(await o.shown(0, 2, 0)).toBe('')
    await o.engine.call('xlsx.redo', [])
    await o.engine.call('xlsx.redo', [])
    expect(await tableOf(file(o))).toBe('A1:B3')
    expect(await links(o, 'A3')).toEqual(['https://example.com/'])
  })

  test('Tab in the last cell: a link under the table stays where the row is free, and moves down with a row inserted', async () => {
    const o = await openBook(await tabled())
    await paste(o, await copy(o, range('G1')), 'A3')
    await o.engine.call('xlsx.addRow', [0, 'List'])
    expect(await tableOf(file(o))).toBe('A1:B3')
    expect(await links(o, 'A3')).toEqual(['https://example.com/'])
    await paste(o, await copy(o, range('F1', 'F2')), 'A4')
    await o.engine.call('xlsx.addRow', [0, 'List'])
    expect(await tableOf(file(o))).toBe('A1:B4')
    expect(await links(o, 'A5')).toEqual(['https://example.com/'])
    expect(cellOf(await xmlOf(o), 'A6')).toContain(`<is>${RICH}</is>`)
    // (the row, then the sheet row inserted for it)
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await tableOf(file(o))).toBe('A1:B3')
    expect(await links(o, 'A4')).toEqual(['https://example.com/'])
    expect(cellOf(await xmlOf(o), 'A5')).toContain(`<is>${RICH}</is>`)
  })

  test('in a room: paste that grows the table, Tab, and the undo of both, also for one that joins in between', async () => {
    const hub = new CollabHub()
    const src = await tabled()
    const enter = async (name: string, from: Blob) => {
      const client = await DocumentClient.open(from, { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(20)
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'table', user: { name } })
      return { client, collab }
    }
    const a = await enter('Ann', src)
    const b = await enter('Bob', src)
    const all = [a, b]
    const alike = async () => {
      await sleep(150)
      const parts = async (x: typeof a) => {
        const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
        const xml = new TextDecoder().decode(await zip.bytes(SHEET1))
        const table = new TextDecoder().decode(await zip.bytes('xl/tables/table1.xml'))
        return { table: / ref="([^"]*)"/.exec(table)![1], xml: xml.slice(xml.indexOf('<sheetData'), xml.indexOf('<tableParts')) }
      }
      const first = await parts(a)
      for (const x of all.slice(1)) expect(await parts(x)).toEqual(first)
      return first
    }
    await alike()
    const clip = await a.client.call('xlsx.copy', 0, range('F1', 'F2'))
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('A3', 'A4'), cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 5 }, grow: true })
    let s = await alike()
    expect(s.table).toBe('A1:B4')
    expect(linksOf(s.xml)).toContain('A3')
    const c = await enter('Cem', await a.client.call('save'))
    all.push(c)
    await alike()
    await b.client.call('xlsx.addRow', 0, 'List')
    s = await alike()
    expect(s.table).toBe('A1:B5')
    await b.client.call('xlsx.undo')
    await b.client.call('xlsx.undo')
    s = await alike()
    expect(s.table).toBe('A1:B4')
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    s = await alike()
    expect(s.table).toBe('A1:B2')
    expect(linksOf(s.xml)).toEqual(['F1', 'G1'])
    expect(cellOf(s.xml, 'A4')).toBe('')
    await a.client.call('xlsx.redo')
    await a.client.call('xlsx.redo')
    s = await alike()
    expect(s.table).toBe('A1:B4')
    expect(cellOf(s.xml, 'A4')).toContain(`<is>${RICH}</is>`)
    expect(linksOf(s.xml)).toContain('A3')
    for (const x of all) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)
})

describe('a cut on its way while another moves what its link names', () => {
  test('the pasted link names the cell where it is by then', async () => {
    const file = await book({ sheets: [{ name: 'S', rows: rows([['x']]), tail: '<hyperlinks><hyperlink ref="A1" location="T!A2"/></hyperlinks>' }, { name: 'T', rows: rows([[1], [2]]) }] })
    const hub = new CollabHub()
    const enter = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      await client.call('xlsx.load', 1)
      await sleep(20)
      const transport = new MemoryTransport(hub, () => 0)
      return { client, transport, collab: startCollab(client, { transport, room: 'away', user: { name } }) }
    }
    const a = await enter('Ann')
    const b = await enter('Bob')
    await sleep(100)
    const clip = await a.client.call('xlsx.copy', 0, range('A1'), true)
    await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: range('A1'), hidden: true })
    await sleep(100)
    a.transport.drop()
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('C1'), cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true })
    await b.client.call('xlsx.sheetOp', 1, { op: 'insertRows', at: 0, n: 1 })
    a.transport.connect()
    await sleep(300)
    const xml = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      return new TextDecoder().decode(await zip.bytes(SHEET1))
    }
    expect(await xml(b)).toContain('<hyperlink ref="C1" location="T!A3"/>')
    expect(await xml(a)).toBe(await xml(b))
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)
})

describe('a link written back is one element of one range', () => {
  const rowsOf = (names: string[]) => names.map((n, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="inlineStr"><is><t>${n}</t></is></c></row>`).join('')
  const sheet = (links: string, names = ['zeta', 'yak', 'ant', 'bee'], urls = ['https://a.example/']) =>
    book({ sheets: [{ name: 'S' }], parts: { [SHEET1]: `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>${rowsOf(names)}</sheetData><hyperlinks>${links}</hyperlinks></worksheet>`, [RELS1]: relsXml(urls) } })
  const refs = (xml: string) => [...xml.matchAll(/<hyperlink [^>]*?ref="([^"]*)"/g)].map((m) => m[1]).sort()
  /** what the cells of `column` rows 1-6 show, '*' after those with a link; asked of `o` and of its save read again */
  const column = async (o: Opened, c: string) => {
    const read = async (x: Opened) => (await Promise.all([1, 2, 3, 4, 5, 6].map(async (r) => (await x.shown(0, r - 1, at(`${c}1`).c)) + ((await links(x, `${c}${r}`)).length ? '*' : '')))).join(' ').trim()
    const now = await read(o)
    expect(await read(await openBook((await o.save()).blob))).toBe(now)
    return now
  }

  test('cells pasted, cut and filled each have their own, which a sort takes with its row', async () => {
    const own = '<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id="rId1"/>'
    for (const how of ['copy', 'cut'] as const) {
      const o = await openBook(await sheet(own))
      if (how === 'cut') await cutPaste(o, range('A1', 'A2'), 'C1')
      else await paste(o, await copy(o, range('A1', 'A2')), 'C1')
      await o.set(0, 'C3', 'aaa')
      await o.set(0, 'C4', 'bbb')
      await sheetOp(o, 0, { op: 'sort', range: range('C1', 'C4'), col: 2 })
      expect(await column(o, 'C')).toBe('aaa bbb yak* zeta*')
    }
    const o = await openBook(await sheet(own))
    await sheetOp(o, 0, { op: 'fill', range: range('A1', 'A4'), dir: 'down' })
    expect(refs(await xmlOf(o))).toEqual(['A1', 'A2', 'A3', 'A4'])
  })

  test('a link of the file over several rows: a sort splits it, each row taking its part; Undo and Redo', async () => {
    const o = await openBook(await sheet('<hyperlink ref="A1:A2" r:id="rId1"/>'))
    await sheetOp(o, 0, { op: 'sort', range: range('A1', 'A4'), col: 0 })
    expect(refs(await xmlOf(o))).toEqual(['A3', 'A4'])
    expect(await column(o, 'A')).toBe('ant bee yak* zeta*')
    await o.engine.call('xlsx.undo', [])
    expect(refs(await xmlOf(o))).toEqual(['A1:A2'])
    expect(await column(o, 'A')).toBe('zeta* yak* ant bee')
    await o.engine.call('xlsx.redo', [])
    expect(await column(o, 'A')).toBe('ant bee yak* zeta*')
    // part of it among the rows sorted: the rest stays where it is
    const part = await openBook(await sheet('<hyperlink ref="A1:A2" r:id="rId1"/>'))
    await sheetOp(part, 0, { op: 'sort', range: range('A2', 'A4'), col: 0 })
    expect(refs(await xmlOf(part))).toEqual(['A1', 'A4'])
    expect(await column(part, 'A')).toBe('zeta* ant bee yak*')
  })

  test('a link of the file cut into is split into the cells left, never a list of ranges', async () => {
    const names = ['a', 'b', 'c', 'd', 'e']
    const whole = '<hyperlink ref="A1:A5" r:id="rId1"/>'
    for (const how of ['cut', 'cut without clear', 'paste', 'Delete'] as const) {
      const o = await openBook(await sheet(whole, names))
      if (how === 'cut') await cutPaste(o, range('A3'), 'C3')
      else if (how === 'cut without clear') await paste(o, await copy(o, range('A3'), true), 'C3', { moved: true })
      else if (how === 'paste') await paste(o, await copy(o, range('C1')), 'A3')
      else await sheetOp(o, 0, { op: 'clear', range: range('A3') })
      expect(refs(await xmlOf(o)).filter((r) => r.startsWith('A'))).toEqual(['A1', 'A2', 'A4', 'A5'])
      const again = await openBook((await o.save()).blob)
      expect(await links(again, 'A4')).toEqual(['https://a.example/'])
      expect(await links(again, 'A3')).toEqual([])
      await sheetOp(again, 0, { op: 'clear', range: range('A4') })
      expect(await links(again, 'A4')).toEqual([])
    }
  })

  test('the address of a link taken away leaves the file saved, and comes back with Undo', async () => {
    const urls = ['https://private.example/', 'https://kept.example/', 'https://unnamed.example/']
    const o = await openBook(await sheet('<hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" r:id="rId2"/>', undefined, urls))
    await sheetOp(o, 0, { op: 'clear', range: range('A1') })
    let rels = await xmlOf(o, RELS1)
    expect(rels).not.toContain('private.example')
    expect(rels).toContain('kept.example')
    // (what the file has and names nowhere stays as it is)
    expect(rels).toContain('unnamed.example')
    await o.engine.call('xlsx.undo', [])
    expect(await xmlOf(o, RELS1)).toContain('private.example')
    expect(await links(await openBook((await o.save()).blob), 'A1')).toEqual(['https://private.example/'])
    // a row deleted takes it out too
    await sheetOp(o, 0, { op: 'deleteRows', at: 0, n: 1 })
    expect(await xmlOf(o, RELS1)).not.toContain('private.example')
    // and one made here and taken back by typing another
    await o.set(0, 'A1', 'https://first.example/')
    await o.set(0, 'A1', 'https://second.example/')
    rels = await xmlOf(o, RELS1)
    expect(rels).toContain('second.example')
    expect(rels).not.toContain('first.example')
  })

  test('twice the linked cells takes about twice as long', async () => {
    /** links with addresses of their own (every other one over two cells) */
    const linkedFile = (n: number) => {
      const cells = Array.from({ length: 2 * n }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`).join('')
      const tail = Array.from({ length: n }, (_, i) => `<hyperlink ref="A${2 * i + 1}${i % 2 ? `:A${2 * i + 2}` : ''}" r:id="rId${i + 1}"/>`).join('')
      return book({ sheets: [{ name: 'S' }], parts: { [SHEET1]: `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>${cells}</sheetData><hyperlinks>${tail}</hyperlinks></worksheet>`, [RELS1]: relsXml(Array.from({ length: n }, (_, i) => `https://example.com/${i}`)) } })
    }
    /** the time it takes to copy, paste and cut them */
    const time = async (file: Blob, n: number) => {
      const o = await openBook(file)
      const all = range('A1', `A${2 * n}`)
      // (processor time, after a collection: what else the machine does, and garbage left by the run before, stay out)
      Bun.gc(true)
      const t = process.cpuUsage()
      await paste(o, await copy(o, all), 'C1')
      await cutPaste(o, all, 'E1')
      const used = process.cpuUsage(t)
      return (used.user + used.system) / 1000
    }
    const [small, large] = [await linkedFile(600), await linkedFile(1200)]
    await time(small, 600)
    // (the best of each, taken in turn: what else the machine does falls on both alike)
    let [one, two] = [Infinity, Infinity]
    for (let k = 0; k < 7; k++) {
      one = Math.min(one, await time(small, 600))
      two = Math.min(two, await time(large, 1200))
    }
    expect(two).toBeLessThan(one * 3)
  }, 30_000)
})

describe('in a room, links taken away and brought back', () => {
  for (const clears of [true, false])
    test(`a cut pasted over a link${clears ? '' : ', the cells cleared before'}, undone, also by a copy joined from the save in between: every id has its relationship`, async () => {
      const file = await book({
        sheets: [{ name: 'S' }],
        parts: {
          [SHEET1]: `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c><c r="C1" t="inlineStr"><is><t>c</t></is></c></row></sheetData><hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="C1" r:id="rId2"/></hyperlinks></worksheet>`,
          [RELS1]: relsXml(['https://a.example/', 'https://c.example/']),
        },
      })
      const hub = new CollabHub()
      const enter = async (name: string, from: Blob) => {
        const client = await DocumentClient.open(from, { worker: false })
        await client.call('xlsx.load', 0)
        await sleep(20)
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'ids', user: { name } }) }
      }
      const a = await enter('Ann', file)
      await sleep(60)
      const clip = await a.client.call('xlsx.copy', 0, range('A1'), true)
      if (!clears) await a.client.call('xlsx.sheetOp', 0, { op: 'clear', range: range('A1'), hidden: true })
      await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('C1'), cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, ...(clears ? { clears } : {}) })
      await sleep(100)
      const c = await enter('Cem', await a.client.call('save'))
      await sleep(100)
      const state = async (x: typeof a) => {
        const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
        const text = async (p: string) => new TextDecoder().decode(await zip.bytes(p))
        const rels = await text(RELS1)
        return [...(await text(SHEET1)).matchAll(/<hyperlink [^>]*\/>/g)].map((m) => {
          const id = /r:id="([^"]*)"/.exec(m[0])![1]
          const rel = new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(rels)?.[0]
          return `${/ref="([^"]*)"/.exec(m[0])![1]} ${rel ? /Target="([^"]*)"/.exec(rel)![1] : 'MISSING'}`
        }).sort()
      }
      expect(await state(c)).toEqual(['C1 https://a.example/'])
      for (let i = 0; i < (clears ? 1 : 2); i++) await a.client.call('xlsx.undo')
      await sleep(200)
      expect(await state(a)).toEqual(['A1 https://a.example/', 'C1 https://c.example/'])
      expect(await state(c)).toEqual(await state(a))
      for (const x of [a, c]) {
        x.collab.close()
        x.client.destroy()
      }
    }, 30_000)
})

describe('in a room, two edits that reach one link of several cells, applied in either order', () => {
  const file = () =>
    book({
      sheets: [{ name: 'S' }],
      parts: {
        [SHEET1]:
          `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>` +
          Array.from({ length: 9 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i + 1}</v></c><c r="C${i + 1}"><v>${19 - i}</v></c></row>`).join('') +
          '</sheetData><hyperlinks><hyperlink ref="C7:E8" r:id="rId1"/></hyperlinks></worksheet>',
        [RELS1]: relsXml(['https://wide.example/']),
      },
    })
  /** Ann's and Bob's edits sent at once, the one or the other first, then `after`: the cells linked, the same on both */
  const both = async (ann: object, bob: (clip: XlsxClip) => object, first: 'Ann' | 'Bob', after?: object) => {
    const hub = new CollabHub()
    const src = await file()
    const gate = { d: 0 }
    const enter = async (name: string) => {
      const client = await DocumentClient.open(src, { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(10)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => gate.d), room: 'two', user: { name } }) }
    }
    const a = await enter('Ann')
    const b = await enter('Bob')
    await sleep(80)
    const clip = await b.client.call('xlsx.copy', 0, range('A1'))
    gate.d = 30
    const send = [() => a.client.call('xlsx.sheetOp', 0, ann as never), () => b.client.call('xlsx.sheetOp', 0, bob(clip) as never)]
    await Promise.all((first === 'Ann' ? send : send.reverse()).map((f) => f()))
    gate.d = 0
    await sleep(300)
    if (after) await a.client.call('xlsx.sheetOp', 0, after as never)
    await sleep(100)
    const state = async (x: typeof a) => {
      const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
      return linksOf(new TextDecoder().decode(await zip.bytes(SHEET1)))
    }
    const out = await state(a)
    expect(await state(b)).toEqual(out)
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
    return out
  }
  const pasteOn = (to: string) => (clip: XlsxClip) => ({ op: 'paste', range: range(to), cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 0 } })

  test('a sort of one of its columns and a paste beside it', async () => {
    for (const first of ['Ann', 'Bob'] as const) expect(await both({ op: 'sort', range: range('C1', 'C9'), col: 2 }, pasteOn('D7'), first)).toEqual(['C2', 'C3', 'D8', 'E7', 'E8'])
  }, 30_000)

  test('two pastes into it, and rows inserted through it afterwards', async () => {
    for (const first of ['Ann', 'Bob'] as const)
      expect(await both({ op: 'paste', range: range('D7'), cells: [[[0, 1, 0]]], from: { sheet: SHEET1, r0: 0, c0: 0 } }, pasteOn('C8'), first, { op: 'insertRows', at: 7, n: 1 })).toEqual(['C7', 'D9', 'E7', 'E9'])
  }, 30_000)
})

describe('a cut of whole columns or rows ends by what meets its cells, not the empty ones past them', () => {
  /** 1..100 in column A, and B1 reading A1 */
  const column = () => book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: 100 }, (_, i) => (i ? [i + 1] : [1, { f: 'A1*2', v: 2 }]))) }] })
  const A: Range = { r0: 0, c0: 0, r1: MAX_ROWS - 1, c1: 0 }
  /** edits of others (or of this copy), and whether the cut of column A is still a move after them (`less`: pasted on column C before they were known, it is one all the same, less the row) */
  const cases: [what: string, op: SheetOp, moves: boolean, less?: true][] = [
    ['a row inserted below the data', { op: 'insertRows', at: 499, n: 1 }, true],
    ['a row deleted below the data', { op: 'deleteRows', at: 499, n: 1 }, true],
    ['a sort below the data', { op: 'sort', range: range('A200', 'A300'), col: 0 }, true],
    ['a row inserted among the data', { op: 'insertRows', at: 49, n: 1 }, false],
    ['a row deleted among the data', { op: 'deleteRows', at: 49, n: 1 }, false, true],
  ]

  test('alone: the cut waiting in the view is carried, and the paste moves the cells', async () => {
    for (const [what, op, moves] of cases) {
      const o = await openBook(await column())
      const clip = await copy(o, A, true)
      const res = (await sheetOp(o, 0, op)) as XlsxEditResult
      const pending = cutEdited(pendingCut(clip.cells, clip.sheet, 'S', 0, 0), res, [{ path: clip.sheet, name: 'S' }])
      expect([what, !!pending.at]).toEqual([what, moves])
      if (!pending.at) continue
      await sheetOp(o, 0, { op: 'paste', range: range('C1'), cells: pasteCut(pending, pending.at, 'S'), size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
      expect([what, await o.shown(0, 0, 0), await o.shown(0, 99, 0), await o.shown(0, 99, 2), await o.formula(0, 0, 1)]).toEqual([what, '', '', '100', '=C1*2'])
    }
  }, 30_000)

  test('a row: columns put in past its cells leave the cut', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([[1, 2]]) }] }))
    const clip = await copy(o, { r0: 0, c0: 0, r1: 0, c1: MAX_COL - 1 }, true)
    const res = (await sheetOp(o, 0, { op: 'insertCols', at: 9, n: 1 })) as XlsxEditResult
    expect(cutEdited(pendingCut(clip.cells, clip.sheet, 'S', 0, 0), res, [{ path: clip.sheet, name: 'S' }]).at).toEqual({ sheet: clip.sheet, r0: 0, c0: 0, h: 1, w: 2 })
  })

  const enter = async (hub: CollabHub, file: Blob, name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(20)
    const transport = new MemoryTransport(hub, () => 0)
    return { client, transport, collab: startCollab(client, { transport, room: 'whole', user: { name } }) }
  }
  const xml = async (x: Awaited<ReturnType<typeof enter>>) => {
    const zip = await ZipArchive.open(await openSource(await x.client.call('save')))
    return new TextDecoder().decode(await zip.bytes(SHEET1))
  }
  const value = (x: string, ref: string) => /<v>([^<]*)<\/v>/.exec(cellOf(x, ref))?.[1] ?? ''
  /** Ann cuts column A and pastes it on C; Bob's edit, made meanwhile, is put before the paste in the room's order */
  const meanwhile = async (bobs: (b: Awaited<ReturnType<typeof enter>>) => Promise<unknown>) => {
    const file = await column()
    const hub = new CollabHub()
    const a = await enter(hub, file, 'Ann')
    const b = await enter(hub, file, 'Bob')
    await sleep(100)
    const clip = (await a.client.call('xlsx.copy', 0, A, true)) as XlsxClip
    a.transport.drop()
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('C1'), cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
    await bobs(b)
    await sleep(50)
    a.transport.connect()
    await sleep(300)
    const out = await xml(a)
    expect(await xml(b)).toBe(out)
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
    return out
  }
  const moved = (out: string) => [value(out, 'A1'), value(out, 'A100'), value(out, 'C1'), value(out, 'C100'), /<f>([^<]*)<\/f>/.exec(cellOf(out, 'B1'))?.[1]]

  for (const [what, op, moves, less] of cases)
    test(`in a room, ${what} before the paste: ${moves ? 'the cells are moved' : less ? 'those that are left are moved' : 'they are put in as they were cut'}`, async () => {
      const out = await meanwhile((b) => b.client.call('xlsx.sheetOp', 0, op))
      if (moves) expect(moved(out)).toEqual(['', '', '1', '100', 'C1*2'])
      else if (less) expect([...moved(out), value(out, 'C49'), value(out, 'C50'), value(out, 'C99')]).toEqual(['', '', '1', '', 'C1*2', '49', '51', '100'])
      else expect(moved(out)[4]).not.toBe('C1*2')
    }, 30_000)

  test('in a room, what is typed or moved below the cells meanwhile stays where it was put', async () => {
    const typed = await meanwhile((b) => b.client.call('xlsx.set', 0, [{ r: 499, c: 0, input: '7' }]))
    expect([...moved(typed), value(typed, 'A500')]).toEqual(['', '', '1', '100', 'C1*2', '7'])
    const brought = await meanwhile(async (b) => {
      await b.client.call('xlsx.set', 0, [{ r: 0, c: 4, input: '8' }])
      const clip = (await b.client.call('xlsx.copy', 0, range('E1'), true)) as XlsxClip
      await b.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('A500'), cells: clip.cells, from: { sheet: clip.sheet, r0: 0, c0: 4 }, moved: true, clears: true })
    })
    expect([...moved(brought), value(brought, 'A500')]).toEqual(['', '', '1', '100', 'C1*2', '8'])
  }, 30_000)

  test('in a room, a cut moves its cells and nothing past them: the paste is taken back, and then the row another put in above', async () => {
    const file = await book({ sheets: [{ name: 'S', rows: rows([[1], [2], [3]]) }] })
    const hub = new CollabHub()
    const a = await enter(hub, file, 'Ann')
    const b = await enter(hub, file, 'Bob')
    await sleep(100)
    const clip = (await a.client.call('xlsx.copy', 0, A, true)) as XlsxClip
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
    await sleep(200)
    // (the view has carried the cut a row down)
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('C1'), cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 1, c0: 0 }, moved: true, clears: true })
    await sleep(200)
    const column = async (c: string) => {
      const out = await xml(a)
      expect(await xml(b)).toBe(out)
      return [1, 2, 3, 4].map((r) => value(out, `${c}${r}`)).join()
    }
    expect([await column('A'), await column('C')]).toEqual([',,,', '1,2,3,'])
    await a.client.call('xlsx.undo')
    await sleep(200)
    expect([await column('A'), await column('C')]).toEqual([',1,2,3', ',,,'])
    await b.client.call('xlsx.undo')
    await sleep(200)
    expect([await column('A'), await column('C')]).toEqual(['1,2,3,', ',,,'])
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)

  test('in a room, a formula, a comment and a link put below the cells meanwhile stay, and keep what they read', async () => {
    const file = await book({ sheets: [{ name: 'S', rows: rows([[1], [2], [3]]) }] })
    const hub = new CollabHub()
    const a = await enter(hub, file, 'Ann')
    const b = await enter(hub, file, 'Bob')
    await sleep(100)
    const clip = (await a.client.call('xlsx.copy', 0, A, true)) as XlsxClip
    await b.client.call('xlsx.set', 0, [{ r: 10, c: 0, input: '77' }, { r: 0, c: 4, input: '=A11' }, { r: 13, c: 0, input: 'see' }])
    await b.client.call('comments.set', 'c1', { id: 'c1', author: { name: 'Bob' }, time: '2026-01-01T00:00:00Z', text: 'why?', at: { sheet: clip.sheet, r: 11, c: 0 } })
    await b.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('A14'), cells: [[[2, 'linked', 0, null, null, { link: { to: 'https://bob.example/' } }]]], from: { sheet: clip.sheet, r0: 0, c0: 0 } })
    await sleep(200)
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: range('C1'), cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true })
    await sleep(200)
    const out = await xml(a)
    expect(await xml(b)).toBe(out)
    expect([value(out, 'C1'), value(out, 'A11'), /<f>([^<]*)<\/f>/.exec(cellOf(out, 'E1'))?.[1], linksOf(out)]).toEqual(['1', '77', 'A11', ['A14']])
    const comments = (await a.client.call('comments.list')) as { at: { r: number; c: number } }[]
    expect(comments.map((c) => [c.at.r, c.at.c])).toEqual([[11, 0]])
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)
})

describe('a link over more cells than a link is split into goes or stays whole', () => {
  const file = () =>
    book({
      sheets: [{ name: 'S' }],
      parts: {
        [SHEET1]: `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>${[3, 1, 2, 5, 4].map((v, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${v}</v></c></row>`).join('')}</sheetData><hyperlinks><hyperlink ref="A2:A100000" r:id="rId1"/></hyperlinks></worksheet>`,
        [RELS1]: relsXml(['https://all.example/']),
      },
    })

  test('an edit that would part it is refused, and nothing is changed', async () => {
    const o = await openBook(await file())
    const edits: [string, () => Promise<unknown>][] = [
      ['a sort across its end', () => sheetOp(o, 0, { op: 'sort', range: range('A1', 'A5'), col: 0 })],
      ['a clear of one cell', () => sheetOp(o, 0, { op: 'clear', range: range('A3') })],
      ['a fill over cells of it', () => sheetOp(o, 0, { op: 'fill', range: range('A3', 'A4'), dir: 'down' })],
      ['a paste over cells of it', () => sheetOp(o, 0, { op: 'paste', range: range('A3'), cells: [[[0, 9, 0]]], from: { sheet: SHEET1, r0: 0, c0: 0 } })],
      ['an address typed over one cell', () => o.engine.call('xlsx.set', [0, [{ r: 2, c: 0, input: 'https://new.example/' }]])],
      ['one cell emptied by typing', () => o.engine.call('xlsx.set', [0, [{ r: 2, c: 0, input: '' }, { r: 0, c: 3, input: 'x' }]])],
      ['cells of it cut and pasted beside', async () => cutPaste(o, range('A2', 'A3'), 'C1')],
    ]
    for (const [what, edit] of edits) {
      await expect(edit(), what).rejects.toThrow('more cells than can be split apart')
    }
    const xml = await xmlOf(o)
    expect([linksOf(xml), cellOf(xml, 'A1'), cellOf(xml, 'C1'), cellOf(xml, 'D1')]).toEqual([['A2:A100000'], '<c r="A1"><v>3</v></c>', '', ''])
  }, 30_000)

  test('one that leaves it whole, or takes all of it, goes on', async () => {
    const o = await openBook(await file())
    // (rows moved within it leave it on the same cells)
    await sheetOp(o, 0, { op: 'sort', range: range('A2', 'A5'), col: 0 })
    await o.set(0, 'A3', 'text')
    expect([await o.shown(0, 1, 0), linksOf(await xmlOf(o))]).toEqual(['1', ['A2:A100000']])
    await sheetOp(o, 0, { op: 'clear', range: range('A1', 'A100000') })
    expect(linksOf(await xmlOf(o))).toEqual([])
    await o.engine.call('xlsx.undo', [])
    expect(linksOf(await xmlOf(o))).toEqual(['A2:A100000'])
  }, 30_000)
})
