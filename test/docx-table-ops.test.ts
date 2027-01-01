import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { tableSpec } from '../src/core/docx/spec'
import type { Block, Paragraph, Table, TableCell } from '../src/core/docx/types'
import { borderXml } from '../src/core/docx/writer'
import { cellsIn, distributeCols, gridOf, insertRow, mergeCells, newTable, patchCells, rectOf, setBorders, unmergeCell } from '../src/react/docx/tables'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para as docxPara, table } from './docx-builder'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`

let pid = 5_000_000
const para = (text = ''): Paragraph => ({ t: 'p', ps: {}, runs: text ? [{ t: 'text', text, s: {} }] : [], pid: pid++, edited: true })
const mk = () => para()
const textOf = (b: Block | undefined) => (b && b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : '')
const cellText = (c: TableCell) => c.blocks.map(textOf).join('|')

/** 3×3 table with "r,c" in every cell */
function grid3(): Table {
  const t = newTable(3, 3, 300, mk)
  t.rows.forEach((row, ri) => row.cells.forEach((c, ci) => (c.blocks = [para(`${ri},${ci}`)])))
  return t
}

describe('table cell ranges', () => {
  test('merge a 2×2 block keeps every text, in reading order', () => {
    const t = grid3()
    const r = rectOf(t, [0, 0], [1, 1])!
    expect(r).toEqual({ r0: 0, g0: 0, r1: 1, g1: 1 })
    const m = mergeCells(t, r)!
    expect(m.rows[0].cells.length).toBe(2)
    expect(m.rows[1].cells.length).toBe(1)
    expect(m.rows[0].cells[0].colSpan).toBe(2)
    expect(m.rows[0].cells[0].rowSpan).toBe(2)
    expect(cellText(m.rows[0].cells[0])).toBe('0,0|0,1|1,0|1,1')
    // grid positions still line up
    expect(gridOf(m).at(1, 2)?.cell.blocks.map(textOf)).toEqual(['1,2'])
  })

  test('a range touching a merged cell grows to cover it', () => {
    const t = mergeCells(grid3(), { r0: 0, g0: 1, r1: 1, g1: 1 })!
    // row 1 now has cells (1,0) and (1,2); selecting (1,0)→(0,0) must not cut the merged cell at column 1
    const r = rectOf(t, [1, 0], [0, 1])!
    expect(r).toEqual({ r0: 0, g0: 0, r1: 1, g1: 1 })
  })

  test('only blank cells: the top-left cell keeps its paragraph', () => {
    const t = newTable(2, 2, 200, mk)
    const m = mergeCells(t, { r0: 0, g0: 0, r1: 0, g1: 1 })!
    expect(m.rows[0].cells[0].blocks.length).toBe(1)
  })

  test('unmerge restores a full grid (text stays top-left)', () => {
    const m = mergeCells(grid3(), { r0: 0, g0: 0, r1: 1, g1: 1 })!
    const u = unmergeCell(m, 0, 0, mk)!
    expect(u.rows.map((r) => r.cells.length)).toEqual([3, 3, 3])
    expect(u.rows.every((r) => r.cells.every((c) => c.colSpan === 1 && c.rowSpan === 1))).toBe(true)
    expect(cellText(u.rows[0].cells[0])).toBe('0,0|0,1|1,0|1,1')
    expect(cellText(u.rows[1].cells[2])).toBe('1,2')
    expect(unmergeCell(u, 0, 0, mk)).toBeNull()
  })

  test('outer borders reach the neighbours; none clears; inner leaves the edge', () => {
    const t = grid3()
    const thick = '3pt solid #ff0000'
    const o = setBorders(t, { r0: 1, g0: 1, r1: 1, g1: 1 }, 'outer', thick)
    const c = o.rows[1].cells[1]
    expect([c.borders.t, c.borders.r, c.borders.b, c.borders.l]).toEqual([thick, thick, thick, thick])
    expect(o.rows[0].cells[1].borders.b).toBe(thick)
    expect(o.rows[2].cells[1].borders.t).toBe(thick)
    expect(o.rows[1].cells[0].borders.r).toBe(thick)
    expect(o.rows[1].cells[2].borders.l).toBe(thick)
    expect(o.rows[0].cells[0].set).toBeUndefined()
    const n = setBorders(t, { r0: 0, g0: 0, r1: 2, g1: 2 }, 'none', thick)
    expect(n.rows.flatMap((r) => r.cells.flatMap((x) => Object.values(x.borders))).every((v) => v === 'none')).toBe(true)
    const i = setBorders(t, { r0: 0, g0: 0, r1: 1, g1: 1 }, 'inner', thick)
    expect(i.rows[0].cells[0].borders.r).toBe(thick)
    expect(i.rows[0].cells[0].borders.t).not.toBe(thick)
  })

  test('shading, vertical alignment and distribution touch only the range', () => {
    const t = grid3()
    t.cols = [50, 100, 150]
    const s = patchCells(t, { r0: 0, g0: 0, r1: 0, g1: 1 }, (c) => ({ ...c, shd: '#ffcc00', set: { shd: true } }))
    expect(s.rows[0].cells.map((c) => c.shd)).toEqual(['#ffcc00', '#ffcc00', undefined])
    expect(distributeCols(t).cols).toEqual([100, 100, 100])
    expect(distributeCols(t, { r0: 0, g0: 0, r1: 0, g1: 1 }).cols).toEqual([75, 75, 150])
    expect(cellsIn(t, { r0: 2, g0: 2, r1: 2, g1: 2 }).length).toBe(1)
  })

  test('border lines are written the way Word reads them', () => {
    expect(borderXml('w:', 'top', '0.5pt solid #000000')).toBe('<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>')
    expect(borderXml('w:', 'left', '3pt dashed #FF0000')).toBe('<w:left w:val="dashed" w:sz="24" w:space="0" w:color="FF0000"/>')
    expect(borderXml('w:', 'bottom', 'none')).toBe('<w:bottom w:val="nil"/>')
  })
})

describe('table cell formatting survives save + reopen', () => {
  async function open(src: Blob) {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(src, {})
    await engine.call('docx.start', [])
    const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
    return { engine, blocks }
  }

  test('a table inside a cell, and a paragraph with a page break in it, are kept when the table around them is written again', async () => {
    const inner = table([['x', 'y']], { widths: [1000, 1000] })
    const broken = '<w:p><w:r><w:t>one</w:t><w:br w:type="page"/><w:t>two</w:t></w:r></w:p>'
    const outer = table([['a', 'b'], ['c', 'd'], ['e', 'f']]).replace(docxPara('d'), `${docxPara('before')}${inner}${docxPara('after')}`).replace(docxPara('e'), `${broken}<w:sdt><w:sdtContent>${inner.replace('>x<', '>z<')}</w:sdtContent></w:sdt>${docxPara('')}`)
    const { engine, blocks } = await open(await bareDocx(docxPara('top') + outer + docxPara('end')))
    const orig = blocks.find((b): b is Table => b.t === 'tbl')!
    const shape = (t: Table) => t.rows.map((r) => r.cells.map((c) => c.blocks.map((b) => (b.t === 'tbl' ? `[${b.rows[0].cells.map(cellText).join(',')}]` : textOf(b))).join('|')))
    expect(shape(orig)).toEqual([['a', 'b'], ['c', 'before|[x,y]|after'], ['onetwo|[z,y]|', 'f']])
    // a line on a cell, then the first row merged: the table is written from the model each time
    let t: Table = { ...orig, tid: 9_100_002 }
    t = setBorders(t, { r0: 1, g0: 1, r1: 1, g1: 1 }, 'all', '2pt solid #0000ff')
    await engine.call('docx.table', [{ tid: t.tid, item: t.item, spec: tableSpec(t) }])
    t = mergeCells(t, rectOf(t, [1, 0], [1, 1])!)!
    await engine.call('docx.table', [{ tid: t.tid, item: t.item, spec: tableSpec(t) }])

    const saved = (await engine.call('save', [])) as Blob
    const re = await open(saved)
    const r = re.blocks.find((b): b is Table => b.t === 'tbl')!
    // the merged cell has what both held, the table of the second where it was among its paragraphs
    expect(shape(r)).toEqual([['a', 'b'], ['c|before|[x,y]|after'], ['onetwo|[z,y]|', 'f']])
    const xml = await (await ZipArchive.open(new BlobSource(saved))).text('word/document.xml')
    // the paragraph with the page break is there once, and every cell ends with a paragraph
    expect(xml.split('<w:br w:type="page"/>').length - 1).toBe(1)
    expect(xml).not.toContain('</w:tbl></w:tc>')
    expect(xml.split('<w:tbl>').length - 1).toBe(3)
  })

  test('merge (both ways), borders, fill, no fill and vertical alignment', async () => {
    const { engine, blocks } = await open(new Blob([await Bun.file(S('sample.docx')).arrayBuffer()]))
    const orig = blocks.find((b): b is Table => b.t === 'tbl')!
    expect(orig.rows.length).toBeGreaterThan(2)
    let t: Table = { ...orig, tid: 9_100_001 }
    // merge row 1 cells 0..1 (across) and rows 2..3 of column 2 (down)
    t = mergeCells(t, rectOf(t, [1, 0], [1, 1])!)!
    const g2 = gridOf(t)
    const down = rectOf(t, [2, g2.cells.find((c) => c.ri === 2 && c.g === 2)!.ci], [3, g2.cells.find((c) => c.ri === 3 && c.g === 2)!.ci])!
    t = mergeCells(t, down)!
    t = setBorders(t, { r0: 0, g0: 0, r1: 0, g1: 0 }, 'all', '3pt dashed #ff0000')
    t = patchCells(t, { r0: 0, g0: 1, r1: 0, g1: 1 }, (c) => ({ ...c, shd: '#00ff00', set: { ...c.set, shd: true } }))
    // the header row has a fill from the file: take it away on cell (0,2)
    t = patchCells(t, { r0: 0, g0: 2, r1: 0, g1: 2 }, (c) => ({ ...c, shd: undefined, set: { ...c.set, shd: true } }))
    t = patchCells(t, { r0: 1, g0: 0, r1: 1, g1: 1 }, (c) => ({ ...c, vAlign: 'bottom', set: { ...c.set, vAlign: true } }))
    await engine.call('docx.table', [{ tid: t.tid, item: t.item, spec: tableSpec(t) }])

    const re = await open((await engine.call('save', [])) as Blob)
    const r = re.blocks.find((b): b is Table => b.t === 'tbl')!
    expect(r.rows[1].cells[0].colSpan).toBe(2)
    expect(r.rows[1].cells[0].vAlign).toBe('bottom')
    const merged = gridOf(r).at(2, 2)!
    expect(merged.ri).toBe(2)
    expect(merged.cell.rowSpan).toBe(2)
    const c00 = r.rows[0].cells[0]
    expect([c00.borders.t, c00.borders.r, c00.borders.b, c00.borders.l]).toEqual(new Array(4).fill('3pt dashed #ff0000'))
    expect(r.rows[0].cells[1].shd).toBe('#00ff00')
    expect(r.rows[0].cells[2].shd).toBeUndefined()
    expect(r.rows.length).toBe(orig.rows.length)
  })
})

describe('a row added to a table made in a heading', () => {
  test('its cells are what the other cells are (the heading’s style taken off), on screen and in the file', async () => {
    const { DocumentClient } = await import('../src/core/worker/client')
    const { docxHost } = await import('../src/collab/docx-host')
    const client = await DocumentClient.open(Bun.file(`${import.meta.dir}/../playground/public/samples/sample.docx`) as unknown as Blob, { worker: false })
    const { editor, st } = await docxHost(client)
    const hi = st.blocks.findIndex((b) => b.t === 'p' && b.sid === 'Heading1')
    editor.input.lastSel = { a: { pa: String(hi), o: 0 }, f: { pa: String(hi), o: 0 } }
    editor.insertTable(2, 2)
    while (editor.busy) await new Promise((r) => setTimeout(r, 5))
    const ti = hi + 1
    editor.input.lastSel = { a: { pa: `${ti}.1.0.0`, o: 0 }, f: { pa: `${ti}.1.0.0`, o: 0 } }
    editor.tableOp('rowBelow')
    while (editor.busy) await new Promise((r) => setTimeout(r, 5))
    const t = st.blocks[ti]
    expect(t.t).toBe('tbl')
    const sids = t.t === 'tbl' ? t.rows.map((r) => r.cells.map((c) => (c.blocks[0] as { sid?: string }).sid)) : []
    expect(sids).toEqual([['Normal', 'Normal'], ['Normal', 'Normal'], ['Normal', 'Normal']])
    const { ZipArchive } = await import('../src/core/zip')
    const { BlobSource } = await import('../src/core/source')
    const xml = await (await ZipArchive.open(new BlobSource((await client.call('save')) as Blob))).text('word/document.xml')
    const table = xml.slice(xml.indexOf('<w:tbl>', xml.indexOf('1. Highlights')), xml.indexOf('</w:tbl>', xml.indexOf('1. Highlights')))
    expect(table).not.toContain('Heading1')
    client.destroy()
  })
})

describe('a table new to the file is saved where the document has it', () => {
  /** pastes `html` at `o` of block `bi`, then the first cell's text of each table, in the model and in the file saved and opened again */
  async function paste(pick: (blocks: Block[]) => { bi: number; o: number }, html: string) {
    const { DocumentClient } = await import('../src/core/worker/client')
    const { docxHost, docxWritten } = await import('../src/collab/docx-host')
    const client = await DocumentClient.open(Bun.file(S('sample.docx')) as unknown as Blob, { worker: false })
    const host = await docxHost(client)
    const { bi, o } = pick(host.st.blocks)
    host.editor.pasteRich({ a: { pa: String(bi), o }, f: { pa: String(bi), o } }, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
    await docxWritten(host)
    const firsts = (blocks: Block[]) => blocks.flatMap((b) => (b.t === 'tbl' ? [textOf(b.rows[0].cells[0].blocks[0])] : []))
    const model = firsts(host.st.blocks)
    const saved = await client.call('save')
    client.destroy()
    const again = await DocumentClient.open(saved, { worker: false })
    const reopened = firsts((await docxHost(again)).st.blocks)
    again.destroy()
    return { model, reopened }
  }
  const endOf = (blocks: Block[], bi: number) => ({ bi, o: (blocks[bi] as Paragraph).runs.map((r) => (r.t === 'text' ? r.text.length : 1)).reduce((a, b) => a + b, 0) })

  test('two tables pasted together keep their order (they were saved the other way round)', async () => {
    const { model, reopened } = await paste(
      (blocks) => endOf(blocks, blocks.findIndex((b) => b.t === 'p' && b.pid !== undefined && !b.ro && textOf(b).length > 0)),
      '<p>x</p><table><tr><td>AAA</td><td>a</td></tr></table><table><tr><td>BBB</td><td>b</td></tr></table><p>y</p>',
    )
    expect(model.filter((t) => t === 'AAA' || t === 'BBB')).toEqual(['AAA', 'BBB'])
    expect(reopened).toEqual(model)
  })

  test('one pasted right after a table of the file stays after it (it was saved before it)', async () => {
    const { model, reopened } = await paste((blocks) => ({ bi: blocks.findIndex((b) => b.t === 'tbl' && b.item !== undefined) + 1, o: 0 }), '<table><tr><td>CCC</td><td>c</td></tr></table><p>z</p>')
    expect(model.indexOf('CCC')).toBe(model.indexOf('Region') + 1)
    expect(reopened).toEqual(model)
  })
})

describe('a table new to the file, put next to what has a place', () => {
  test('the block before it unknown to the worker: it goes in front of the block after it', async () => {
    const { DocumentClient } = await import('../src/core/worker/client')
    const { docxHost } = await import('../src/collab/docx-host')
    const client = await DocumentClient.open(Bun.file(S('sample.docx')) as unknown as Blob, { worker: false })
    const { st } = await docxHost(client)
    const p = st.blocks.find((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && textOf(b).startsWith('This document shows'))!
    const t = newTable(1, 2, 300, mk)
    t.rows[0].cells[0].blocks = [para('DDD')]
    t.tid = pid++
    // (a table it followed, whose write never reached the worker)
    await client.direct('docx.table', { tid: t.tid, anchor: 999_999_999, before: p.pid, spec: tableSpec(t) })
    const zip = await ZipArchive.open(new BlobSource(await client.call('save')))
    const xml = new TextDecoder().decode(await zip.bytes('word/document.xml'))
    expect(xml.indexOf('>DDD<')).toBeGreaterThan(0)
    expect(xml.indexOf('>DDD<')).toBeLessThan(xml.indexOf('This document shows'))
    expect(xml.lastIndexOf('<w:p', xml.indexOf('This document shows'))).toBeGreaterThan(xml.indexOf('>DDD<'))
    client.destroy()
  })
})

describe('a paste that brings a table into a paragraph a page break cuts', () => {
  test('the break goes with the paste\'s last line: the paragraph stays whole, the file keeps the break; undo and redo too', async () => {
    const { DocumentClient } = await import('../src/core/worker/client')
    const { docxHost, docxWritten } = await import('../src/collab/docx-host')
    const { bodyOrder } = await import('../src/core/docx/writer')
    const client = await DocumentClient.open(Bun.file(S('sample.docx')) as unknown as Blob, { worker: false })
    const host = await docxHost(client)
    const { editor, st } = host
    const doc = (client as unknown as { engine: { docx: import('../src/core/docx/parser').DocxDocument } }).engine.docx
    // the paragraph holding only a page break: two parts of one pid, the second starts with the break
    const bi = st.blocks.findIndex((b) => b.t === 'p' && b.pb && b.pid !== undefined) - 1
    expect(st.blocks[bi]).toMatchObject({ t: 'p', pid: 35 })
    const html = '<p>pasted line</p><table><tr><td>EEE</td><td>e</td></tr></table><p>last line</p>'
    editor.pasteRich({ a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
    await docxWritten(host)
    /** each pid's parts stand together, and the worker writes the paragraphs in the model's order */
    const whole = () => {
      const pids = st.blocks.flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [b.pid] : []))
      const runs = pids.filter((pid, i) => pid !== pids[i - 1])
      expect(new Set(runs).size).toBe(runs.length)
      const order = bodyOrder(doc).filter((pid) => runs.includes(pid))
      expect(order).toEqual(runs.filter((pid) => order.includes(pid)))
    }
    whole()
    const last = st.blocks.findIndex((b) => b.t === 'p' && textOf(b) === 'last line')
    expect(st.blocks[last + 1]).toMatchObject({ t: 'p', pb: true, pid: (st.blocks[last] as Paragraph).pid })
    const xml = async () => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(await client.call('save')))).bytes('word/document.xml'))
    const saved = await xml()
    expect(saved.indexOf('>last line<')).toBeGreaterThan(saved.indexOf('>EEE<'))
    expect(saved.indexOf('w:type="page"', saved.indexOf('>last line<'))).toBeGreaterThan(0)
    const pid = 35
    // every step undone, then done again: each time whole
    let steps = 0
    while (editor.canUndo) {
      editor.undo()
      await docxWritten(host)
      whole()
      steps++
    }
    // undone: the paragraph as it was, the break back in it
    expect(st.blocks[bi]).toMatchObject({ t: 'p', pid })
    expect(textOf(st.blocks[bi])).toBe('')
    expect(st.blocks[bi + 1]).toMatchObject({ t: 'p', pb: true, pid })
    for (let k = 0; k < steps; k++) {
      editor.redo()
      await docxWritten(host)
      whole()
    }
    const again = await xml()
    expect(again.indexOf('w:type="page"', again.indexOf('>last line<'))).toBeGreaterThan(0)
    client.destroy()
  })
})

describe('a row added beside one deleted as a tracked change', () => {
  test('is not marked deleted: it is in the downloads while still empty', () => {
    const t = newTable(2, 2, 400, mk)
    t.rows[0].tc = { k: 'del', author: 'Ann' }
    t.rows[0].cells[0].blocks = []
    for (const below of [true, false]) {
      const rows = insertRow(t, 0, below, mk).rows
      expect(rows.map((r) => r.tc?.k === 'del')).toEqual(below ? [true, false, false] : [false, true, false])
    }
  })
})
