/** The right and the bottom edge of a merged cell are those of the cells along them */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { FmtPatch, Merge, Range, XlsxClip } from '../src/core/xlsx/types'
import { convertOdfZip } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { writeZip } from '../src/core/zipwrite'
import { DocumentClient } from '../src/core/worker/client'
import { at, book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'
import { drawing, type Shape } from './xlsx-lines'

const SIDES = ['left', 'right', 'top', 'bottom'] as const
const COLORS = { red: 'FFC00000', blue: 'FF0000FF' } as const
const side = (color: keyof typeof COLORS, ...sides: string[]) => `<border>${SIDES.map((s) => (sides.includes(s) ? `<${s} style="medium"><color rgb="${COLORS[color]}"/></${s}>` : `<${s}/>`)).join('')}</border>`
/** formats: 0 plain, 1 red left and right, 2 no border but bold, 3 a red box, 4 blue right, 5 blue bottom, 6 red right and bottom */
const BORDERS = ['<border/>', side('red', 'left', 'right'), '<border/>', side('red', ...SIDES), side('blue', 'right'), side('blue', 'bottom'), side('red', 'right', 'bottom')]
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
  `<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="${BORDERS.length}">${BORDERS.join('')}</borders>` +
  `<cellXfs count="${BORDERS.length}">${BORDERS.map((_, b) => `<xf numFmtId="0" fontId="${b === 2 ? 1 : 0}" fillId="0" borderId="${b}"/>`).join('')}</cellXfs>` +
  '<dxfs count="1"><dxf><border><right style="thin"><color rgb="FF00AA00"/></right></border></dxf></dxfs></styleSheet>'

const area = (text: string): Range => {
  const [x, y] = text.split(':').map((a) => at(a))
  return { r0: x.r, c0: x.c, r1: y.r, c1: y.c }
}
/** a sheet of 6 x 7 places with the cells named */
const sheet = (cells: Record<string, CellSpec>) => rows(Array.from({ length: 6 }, (_, r) => Array.from({ length: 7 }, (_, c) => cells['ABCDEFG'[c] + (r + 1)] ?? null)))
const file = (cells: Record<string, CellSpec>, merge?: string, tail = '', head?: string) => book({ sheets: [{ name: 'S', rows: sheet(cells), head, tail: (merge ? `<mergeCells count="1"><mergeCell ref="${merge}"/></mergeCells>` : '') + tail }], styles: STYLES })

/** the lines around a merged cell: in print (`-` also where its places differ: the cells beside it say each their part), and how many strokes of a color the page has */
async function around(o: Opened, merge: string, shape: Shape = {}) {
  const m = area(merge) as Merge
  const d = await drawing(o, { rows: 6, cols: 7, merges: [m], ...shape })
  const web = SIDES.map((s) => /#\w+/.exec(d.web.get(`row ${m.r0} td ${m.c0} border-${s}`) ?? '')?.[0].slice(1).toUpperCase() ?? '-')
  const named = web.map((hex) => Object.entries(COLORS).find(([, c]) => c.slice(2) === hex)?.[0] ?? hex).join(' ')
  const strokes = (r: number, g: number, b: number) => d.pdf.filter((s) => s.as.includes(`"r":${r},"g":${g},"b":${b}`)).length
  return { web: named, red: strokes(192, 0, 0), blue: strokes(0, 0, 255), green: strokes(0, 170, 0) }
}

describe('a merged cell', () => {
  test('whose last cell has no border shows none at the right, on the page and in print', async () => {
    const o = await openBook(await file({ B2: { s: 1, v: 'Quarterly report' }, C2: { s: 2 }, D2: { s: 2 }, E2: { s: 2 } }, 'B2:E2'))
    expect(await around(o, 'B2:E2')).toEqual({ web: 'red - - -', red: 1, blue: 0, green: 0 })
  })

  test('whose far edges have no cells shows the lines of its first cell there, as before', async () => {
    const o = await openBook(await file({ B2: { s: 3, v: 'box' } }, 'B2:D3'))
    expect(await around(o, 'B2:D3')).toEqual({ web: 'red red red red', red: 10, blue: 0, green: 0 })
  })

  test('with a border all round, each cell with its own sides, is closed', async () => {
    const o = await openBook(await file({ B2: { s: 1, v: 'x' }, C2: { s: 2 }, D2: { s: 6 }, B3: { s: 5 }, C3: { s: 5 }, D3: { s: 6 } }, 'B2:D3'))
    // (left of B2 and, B3 having none, of B3; right of D2 and D3; under B3 and C3 blue, under D3 red)
    expect(await around(o, 'B2:D3')).toEqual({ web: 'red red - -', red: 5, blue: 2, green: 0 })
  })

  test('each place of an edge by itself: the first cell stands in where there is no cell', async () => {
    const o = await openBook(await file({ B2: { s: 3, v: 'x' }, D3: { s: 2 }, D4: { s: 4 }, E2: 'beside', E4: 'beside' }, 'B2:D4'))
    // right: D2 no cell (red), D3 none, D4 blue; bottom: B4, C4 no cells (red), D4 none of its own; left 3, top 3
    expect(await around(o, 'B2:D4')).toEqual({ web: 'red - red -', red: 1 + 2 + 3 + 3, blue: 1, green: 0 })
    const { web } = await drawing(o, { rows: 6, cols: 7, merges: [area('B2:D4')] })
    expect([[1, 2], [2, 1], [3, 1]].map(([r, td]) => web.get(`row ${r} td ${td} border-left`))).toEqual(['2px solid #c00000', undefined, '2px solid #0000ff'])
  })

  test('a line a conditional format gives the last cell shows; one on a place without a cell is no cell', async () => {
    const rule = (ref: string) => `<conditionalFormatting sqref="${ref}"><cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting>`
    const held = await openBook(await file({ B2: { s: 1, v: 'x' }, D2: { s: 2 } }, 'B2:D2', rule('D2')))
    expect(await around(held, 'B2:D2')).toMatchObject({ web: 'red 00AA00 - -', red: 1, green: 1 })
    const bare = await openBook(await file({ B2: { s: 3, v: 'x' } }, 'B2:D2', rule('D2')))
    // (the bottom of D2 is the first cell's)
    expect(await around(bare, 'B2:D2')).toMatchObject({ web: 'red 00AA00 red red', red: 7, green: 1 })
  })

  test('its last column hidden, and another cell beside it', async () => {
    const cols = '<cols><col min="4" max="4" width="9" hidden="1" customWidth="1"/></cols>'
    const o = await openBook(await file({ B2: { s: 1, v: 'x' }, C2: { s: 2 }, D2: { s: 2 }, E2: { s: 2, v: 'y' } }, 'B2:D2', '', cols))
    expect(await around(o, 'B2:D2', { hiddenCols: [3] })).toMatchObject({ web: 'red - - -', red: 1 })
  })
})

test('a spreadsheet of LibreOffice: the lines are those of the merged cell, whatever the cells it covers say', async () => {
  const style = (name: string, props: string) => `<style:style style:name="${name}" style:family="table-cell"><style:table-cell-properties ${props}/></style:style>`
  const td = (tag: string, name: string, more = '', t = '') => `<table:${tag} table:style-name="${name}"${more}>${t && `<text:p>${t}</text:p>`}</table:${tag}>`
  const ns = ['office', 'style', 'text', 'table'].map((x) => `xmlns:${x}="urn:oasis:names:tc:opendocument:xmlns:${x}:1.0"`).join(' ')
  const content =
    `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ns} xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:automatic-styles>` +
    `${style('box', 'fo:border="1.5pt solid #c00000"')}${style('fill', 'fo:background-color="#ffff00"')}${style('own', 'fo:border-right="1.5pt solid #0000ff"')}</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-column table:number-columns-repeated="5"/>` +
    `<table:table-row>${td('table-cell', 'box', ' office:value-type="string" table:number-columns-spanned="3" table:number-rows-spanned="2"', 'x')}${td('covered-table-cell', 'fill', ' table:number-columns-repeated="2"')}</table:table-row>` +
    `<table:table-row>${td('covered-table-cell', 'fill', ' table:number-columns-repeated="2"')}${td('covered-table-cell', 'own')}</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`
  const files = new Map([['mimetype', 'application/vnd.oasis.opendocument.spreadsheet'], ['content.xml', content], ['styles.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${ns}><office:styles/></office:document-styles>`]])
  const o = await openBook((await convertOdfZip(await ZipArchive.open(new BlobSource(await writeZip(files)))))!.file)
  // (C2 has a line of its own at the right)
  expect(await around(o, 'A1:C2')).toMatchObject({ red: 2 + 3 + 1 + 3, blue: 1 })
})

describe('cells merged here', () => {
  const merge = (o: Opened, ref: string, mode?: string) => o.engine.call('xlsx.sheetOp', [0, { op: 'merge', range: area(ref), ...(mode ? { mode } : {}) }] as never)
  /** the border of each cell in the saved file, by its number there: `r` right, `b` bottom, in red */
  const sides = async (o: Opened, ...cells: string[]) => {
    const saved = await o.save()
    const [xml, styles] = [await saved.text('xl/worksheets/sheet1.xml'), await saved.text('xl/styles.xml')]
    const borders = [...styles.matchAll(/<border\b[^>]*?(?:\/>|>.*?<\/border>)/g)].map((m) => ['left', 'right', 'top', 'bottom'].map((k) => (new RegExp(`<${k} style="medium"><color rgb="FFC00000"/></${k}>`).test(m[0]) ? k[0] : '')).join(''))
    const xfs = [.../<cellXfs.*<\/cellXfs>/.exec(styles)![0].matchAll(/<xf\b[^>]*?borderId="(\d+)"/g)].map((m) => borders[Number(m[1])])
    return cells.map((c) => {
      const has = new RegExp(`<c r="${c}"([^>]*)`).exec(xml)
      return `${c} ${has ? xfs[Number(/ s="(\d+)"/.exec(has[1])?.[1] ?? 0)] : 'no cell'}`.trim()
    })
  }

  test('a boxed cell merged with formatted ones stays a box, in the saved file too; Undo and Redo', async () => {
    const o = await openBook(await file({ B2: { s: 3, v: 'x' }, C2: { s: 2 }, D2: { s: 2, v: 7 }, B3: { s: 2 }, D3: { s: 4 } }))
    await merge(o, 'B2:D3')
    const box = { web: 'red - red red', red: 9, blue: 1, green: 0 }
    expect(await around(o, 'B2:D3')).toEqual(box)
    // (D3 has a line of its own at the right, which stays; C3 is no cell and none is made)
    const made = ['B2 lrtb', 'C2', 'D2 r', 'B3 b', 'C3 no cell', 'D3 b']
    expect(await sides(o, 'B2', 'C2', 'D2', 'B3', 'C3', 'D3')).toEqual(made)
    await o.engine.call('xlsx.undo', [])
    expect(await sides(o, 'B2', 'C2', 'D2', 'B3', 'C3', 'D3')).toEqual(['B2 lrtb', 'C2', 'D2', 'B3', 'C3 no cell', 'D3'])
    expect(await o.shown(0, 1, 3)).toBe('7')
    await o.engine.call('xlsx.redo', [])
    expect(await sides(o, 'B2', 'C2', 'D2', 'B3', 'C3', 'D3')).toEqual(made)
    expect(await o.shown(0, 1, 3)).toBe('')
    expect(await around(o, 'B2:D3')).toEqual(box)
  })

  test('each row, or each column, by itself', async () => {
    const cells = { B2: { s: 3, v: 'x' }, C2: { s: 2 }, B3: { s: 2, v: 'y' }, C3: { s: 2 } }
    const across = await openBook(await file(cells))
    await merge(across, 'B2:C3', 'across')
    expect(await sides(across, 'C2', 'B3', 'C3')).toEqual(['C2 rb', 'B3', 'C3'])
    const down = await openBook(await file(cells))
    await merge(down, 'B2:C3', 'down')
    expect(await sides(down, 'C2', 'B3', 'C3')).toEqual(['C2', 'B3 rb', 'C3'])
  })

  test('formatted, a box whose other cells are not there stays closed, in the saved file too; Undo', async () => {
    const box = { web: 'red red red red', red: 10, blue: 0, green: 0 }
    const patches: [FmtPatch, string][] = [[{ b: true }, 'B2:D3'], [{ fill: '#ffff00' }, 'B2:D3'], [{ h: 'center' } as FmtPatch, 'B2:D3'], [{ b: true }, 'D3:D3'], [{ b: true }, 'C2:C3'], [{ b: true }, 'B:C'], [{ b: true }, '2:2']]
    for (const [patch, range] of patches) {
      for (const here of [true, false]) {
        const o = await openBook(await file({ B2: { s: 3, v: 'x' } }, here ? undefined : 'B2:D3'))
        if (here) await merge(o, 'B2:D3')
        const R = range === 'B:C' ? { r0: 0, r1: 1048575, c0: 1, c1: 2 } : range === '2:2' ? { r0: 1, r1: 1, c0: 0, c1: 16383 } : area(range)
        const styled = async (x: Opened) => ({ [`${JSON.stringify(patch)} ${range}`]: await around(x, 'B2:D3') })
        const want = { [`${JSON.stringify(patch)} ${range}`]: box }
        await o.engine.call('xlsx.format', [0, R, patch] as never)
        // (a whole row or column has its format without a cell in each place)
        expect(await styled(o)).toEqual(want)
        expect(await styled(await openBook((await o.save()).blob))).toEqual(want)
        await o.engine.call('xlsx.undo', [])
        expect(await sides(o, 'C2', 'D2', 'C3', 'D3')).toEqual(['C2', 'D2', 'C3', 'D3'].map((a) => `${a} no cell`))
        await o.engine.call('xlsx.redo', [])
        expect(await styled(o)).toEqual(want)
      }
    }
  })

  test('one line taken away, by itself or with the line of the cell beside it, leaves the others', async () => {
    const o = await openBook(await file({ B2: { s: 3, v: 'x' } }, 'B2:D3'))
    await o.engine.call('xlsx.format', [0, area('B2:D3'), { lines: { right: null } }] as never)
    expect(await around(o, 'B2:D3')).toEqual({ web: 'red - red red', red: 8, blue: 0, green: 0 })
    const beside = await openBook(await file({ B2: { s: 3, v: 'x' } }, 'B2:D3'))
    await beside.engine.call('xlsx.format', [0, area('E2:E2'), { lines: { left: null } }] as never)
    // (right of D3 it stays, and under it)
    expect(await around(beside, 'B2:D3')).toMatchObject({ red: 9 })
    expect(await sides(beside, 'B2', 'D2', 'D3')).toEqual(['B2 ltb', 'D2 no cell', 'D3 rb'])
  })

  test('a boxed cell pasted on it, or its first cell alone given a box: the whole of it has the box', async () => {
    const plain = { B2: { s: 2, v: 'x' }, C2: { s: 2 }, D2: { s: 2 }, B3: { s: 2 }, C3: { s: 2 }, D3: { s: 4 }, F1: { s: 3, v: 'from' } }
    const made = ['B2 lrtb', 'C2', 'D2 r', 'B3 b', 'C3 b', 'D3 b']
    // (D3 keeps its own blue line at the right)
    const all = () => ['B2', 'C2', 'D2', 'B3', 'C3', 'D3'] as const
    const o = await openBook(await file(plain, 'B2:D3'))
    const clip = (await o.engine.call('xlsx.copy', [0, area('F1:F1')])) as XlsxClip
    await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: area('B2:B2'), from: { sheet: clip.sheet, r0: 0, c0: 5 }, cells: clip.cells }] as never)
    expect(await sides(o, ...all())).toEqual(made)
    await o.engine.call('xlsx.undo', [])
    expect(await sides(o, ...all())).toEqual(['B2', 'C2', 'D2', 'B3', 'C3', 'D3'])
    await o.engine.call('xlsx.redo', [])
    expect(await sides(o, ...all())).toEqual(made)
    // a plain cell pasted on the box: the lines go, D3's own stays
    const none = (await o.engine.call('xlsx.copy', [0, area('G1:G1')])) as XlsxClip
    await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: area('B2:B2'), from: { sheet: none.sheet, r0: 0, c0: 6 }, cells: none.cells }] as never)
    expect(await around(o, 'B2:D3')).toMatchObject({ web: '- - - -', blue: 1 })
    await o.engine.call('xlsx.undo', [])
    expect(await sides(o, ...all())).toEqual(made)
    const host = await openBook(await file(plain, 'B2:D3'))
    await host.engine.call('xlsx.format', [0, area('B2:B2'), { lines: Object.fromEntries(SIDES.map((x) => [x, { style: 'medium', color: '#c00000' }])) }] as never)
    expect(await sides(host, ...all())).toEqual(made)
    await host.engine.call('xlsx.undo', [])
    expect(await sides(host, ...all())).toEqual(['B2', 'C2', 'D2', 'B3', 'C3', 'D3'])
    // cleared again on its first cell alone: no line is left but D3's own
    await host.engine.call('xlsx.redo', [])
    await host.engine.call('xlsx.format', [0, area('B2:B2'), { clear: true }] as never)
    expect(await around(host, 'B2:D3')).toMatchObject({ web: '- - - -', blue: 1 })
    await host.engine.call('xlsx.undo', [])
    expect(await sides(host, ...all())).toEqual(made)
  })

  test('without a border on the first cell nothing is written, and none on a sheet of plain cells', async () => {
    const o = await openBook(await file({ B2: { s: 2, v: 'x' }, C2: { s: 2 }, D2: { s: 4 } }))
    const before = await (await o.save()).text('xl/styles.xml')
    await merge(o, 'B2:D2')
    expect(await (await o.save()).text('xl/styles.xml')).toBe(before)
    expect(await around(o, 'B2:D2')).toMatchObject({ web: '- blue - -' })
  })

  test('a room: the same for all, the merge taken back', async () => {
    const hub = new CollabHub()
    const src = await file({ B2: { s: 3, v: 'x' }, C2: { s: 2 }, D2: { s: 2, v: 7 } })
    const people = await Promise.all(['Ann', 'Ben'].map(async (name) => {
      const client = await DocumentClient.open(src, { worker: false })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
    }))
    const settled = async () => {
      for (let i = 0, still = 0; still < 5; i++) {
        if (i > 1000) throw new Error('the room did not settle')
        await new Promise((r) => setTimeout(r, 3))
        still = people.every((x) => x.collab.status === 'live' && x.collab.pending === 0) && people[0].collab.session.rev === people[1].collab.session.rev ? still + 1 : 0
      }
      const [a, b] = await Promise.all(people.map((p) => p.client.direct('collab.digest')))
      expect(a).toBe(b)
    }
    const right = async (who: number, cell: string) => (await people[who].client.call('xlsx.formatOf', 0, area(`${cell}:${cell}`))).lines?.right?.style
    await settled()
    // both at once: Ann merges, Ben makes D2 plain
    await Promise.all([people[0].client.call('xlsx.sheetOp', 0, { op: 'merge', range: area('B2:D2') }), people[1].client.call('xlsx.format', 0, area('D2:D2'), { b: false })])
    await settled()
    expect([await right(0, 'D2'), await right(1, 'D2')]).toEqual(['medium', 'medium'])
    await people[0].client.call('xlsx.undo')
    await settled()
    expect([await right(0, 'D2'), await right(1, 'D2')]).toEqual([undefined, undefined])
    for (const p of people) p.collab.close()
  })
})
