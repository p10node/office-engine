/** A font that names no color is black, whatever color the Normal style of the workbook has (#1599) */
import { describe, expect, test } from 'bun:test'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DocumentClient } from '../src/core/worker/client'
import { Axis } from '../src/react/xlsx/axis'
import { sheetPrintable } from '../src/react/xlsx/print'
import { en } from '../src/react/strings/en'
import { FontBook } from '../src/core/font/book'
import { workbookPages } from '../src/core/xlsx/draw'
import type { BlockOut, CellFormat, FmtPatch, WorkbookMeta } from '../src/core/xlsx/types'
import { testFont } from './font-builder'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const font = (color: string, size = 11) => `<font><sz val="${size}"/>${color}<name val="Calibri"/></font>`
/** cells: 0 the Normal style, 1 no color, 2 "auto", 3 red, 4 the text color of the theme, 5 the Normal style's color said again */
const styles = (normal: string) => {
  const fonts = [font(normal), font('', 14), font('<color auto="1"/>'), font('<color rgb="FFFF0000"/>'), font('<color theme="1"/>'), font(normal, 14)]
  return (
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="6">${fonts.join('')}</fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>` +
    `<cellXfs count="6">${fonts.map((_, i) => `<xf numFmtId="0" fontId="${i}" fillId="0" borderId="0"/>`).join('')}</cellXfs></styleSheet>`
  )
}
const NAMES = ['normal', 'none', 'auto', 'red', 'theme', 'again']
const GRAY = '<color rgb="FFD9D9D9"/>'
const open = async (normal: string, sheet: { tail?: string } = {}, more: Partial<Parameters<typeof book>[0]> = {}) =>
  openBook(await book({ styles: styles(normal), sheets: [{ name: 'S', rows: rows([NAMES.map((v, s) => ({ s, v }))]), ...sheet }], ...more }))

const wbOf = (o: Opened) => (o.engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx
/** the color each cell of row 1 has in the grid */
async function colors(o: Opened) {
  const meta = (await o.engine.call('xlsx.load' as never, [0] as never)) as WorkbookMeta
  const { rows } = (await o.engine.call('xlsx.block', [0, 0, 1])) as BlockOut
  void meta
  const { xfs, baseFont } = wbOf(o).styles
  return Object.fromEntries(rows[0].cells.map((c) => [c[1], String(xfs[c[2] ?? 0].css.color ?? baseFont.color).toLowerCase()]))
}
/** the color of each text in the PDF, as `r,g,b` */
async function inks(o: Opened) {
  const { pages } = await workbookPages(wbOf(o), [0], { fonts: new FontBook([{ family: 'Calibri', src: testFont({ family: 'Calibri', advance: 600, space: 300 }) }]), part: async () => null, date: new Date(0), file: 'b.xlsx' })
  const out: Record<string, string> = {}
  const walk = (items: any[]) => {
    for (const it of items) if (it.t === 'group') walk(it.items)
    else if (it.t === 'text') out[it.text] = [it.fill.r, it.fill.g, it.fill.b].join()
  }
  for (const p of pages) walk(p.items)
  return out
}

/** the first `nrows` × `ncols` cells as the printed page and the web page have them */
async function printed(o: Opened, nrows: number, ncols: number) {
  const client = { call: (method: string, ...args: unknown[]) => o.engine.call(method as never, args as never) } as unknown as DocumentClient
  const meta = (await o.engine.call('xlsx.load' as never, [0] as never)) as WorkbookMeta
  const { xfs, baseFont } = wbOf(o).styles
  const out = await sheetPrintable(client, () => 0, { rows: nrows, cols: ncols, rowAxis: new Axis(20), colAxis: new Axis(64), merges: [], colStyles: [], gridLines: true, done: true }, { ...meta, sheets: [], styles: xfs.map((x) => x.css), formats: xfs.map((x) => x.numFmt), baseFont }, en)
  return renderToStaticMarkup(out.node as never)
}

describe('a font without a color', () => {
  test('is black beside a gray Normal style, in the grid and on the page; the others keep theirs', async () => {
    const o = await open(GRAY)
    expect(await colors(o)).toEqual({ normal: '#d9d9d9', none: '#000000', auto: '#000000', red: '#ff0000', theme: '#000000', again: '#d9d9d9' })
    expect(await inks(o)).toEqual({ normal: '217,217,217', none: '0,0,0', auto: '0,0,0', red: '255,0,0', theme: '0,0,0', again: '217,217,217' })
  })

  test('says nothing where the Normal style is black, or names no color either', async () => {
    for (const normal of ['', '<color theme="1"/>', '<color rgb="FF000000"/>']) {
      const o = await open(normal)
      expect(wbOf(o).styles.xfs.map((x) => x.css.color).filter((c) => c !== undefined && c !== '#000000')).toEqual(['#ff0000'])
      expect(wbOf(o).styles.xfs[1].css.color).toBeUndefined()
      expect((await colors(o)).none).toBe('#000000')
    }
  })

  test('takes the color of a table style in a table, and of a number format', async () => {
    const table = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:F2" totalsRowShown="0"><autoFilter ref="A1:F2"/><tableColumns count="6">${NAMES.map((n, i) => `<tableColumn id="${i + 1}" name="${n}"/>`).join('')}</tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`
    const o = await open(GRAY, { tail: '<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></tableParts>' }, {
      parts: {
        'xl/tables/table1.xml': table,
        'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
      },
      types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    })
    expect(await inks(o)).toMatchObject({ none: '255,255,255', auto: '255,255,255', red: '255,0,0' })
  })

  test('the color taken off a cell: it is black, and Undo brings the old one', async () => {
    const o = await open(GRAY)
    const D1 = { r0: at('D1').r, c0: at('D1').c, r1: 0, c1: 3 }
    await o.engine.call('xlsx.format', [0, D1, { color: null } as FmtPatch] as never)
    expect((await colors(o)).red).toBe('#000000')
    expect(((await o.engine.call('xlsx.formatOf', [0, D1] as never)) as CellFormat).color ?? null).toBeNull()
    await o.engine.call('xlsx.undo', [])
    expect((await colors(o)).red).toBe('#ff0000')
  })

  test('it is the weakest color: a rule, a number format and the blue of an address go over it', async () => {
    const rule = '<conditionalFormatting sqref="A2:B2"><cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="B3"><cfRule type="expression" dxfId="1" priority="2"><formula>TRUE</formula></cfRule></conditionalFormatting>'
    const site = 'https://example.com'
    const o = await openBook(
      await book({
        styles: styles(GRAY).replace('</styleSheet>', '<dxfs count="2"><dxf><font><color rgb="FF00AA00"/></font></dxf><dxf><font><color rgb="FF000000"/></font></dxf></dxfs></styleSheet>').replace('<xf numFmtId="0" fontId="1"', '<xf numFmtId="38" fontId="1"'),
        sheets: [{ name: 'S', rows: rows([[{ s: 1, v: site }, { s: 0, v: site }, { s: 3, v: site }], [{ s: 1, v: 5 }, { s: 1, v: site }], [{ s: 1, v: -7 }, { s: 1, v: site }]]), tail: rule }],
      }),
    )
    const drawn = Object.entries(await inks(o))
    expect(['5', '7'].map((n) => drawn.find(([t]) => t.includes(n))?.[1])).toEqual(['0,170,0', '255,0,0'])
    // an address is in the blue of links where the cell gives no color of its own, nor a rule one (black, too), as in a workbook with a black Normal style
    const html = await printed(o, 3, 3)
    expect([...html.matchAll(/<a [^>]*class="([^"]*)"/g)].map((m) => m[1])).toEqual(['de-xlink', 'de-xlink', 'de-xlink de-xlink-own', 'de-xlink de-xlink-own', 'de-xlink de-xlink-own'])
    expect(html).not.toMatch(/auto-?color/i)
  })

  test('a color chosen in the editor and taken off again, saved and opened', async () => {
    const o = await open(GRAY)
    const B1 = { r0: 0, c0: 1, r1: 0, c1: 1 }
    const again = async () => (await colors(await openBook((await o.save()).blob))).none
    await o.engine.call('xlsx.format', [0, B1, { color: '#0070c0' } as FmtPatch] as never)
    expect([(await colors(o)).none, await again()]).toEqual(['#0070c0', '#0070c0'])
    await o.engine.call('xlsx.format', [0, B1, { color: null } as FmtPatch] as never)
    expect([(await colors(o)).none, await again()]).toEqual(['#000000', '#000000'])
  })
})
