/** A workbook whose Normal style has a fill (#1598): a table style shows over it, and on the page every place has it */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font/book'
import { workbookPages } from '../src/core/xlsx/draw'
import type { BlockOut, CellCss } from '../src/core/xlsx/types'
import { testFont } from './font-builder'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const solid = (rgb: string) => `<fill><patternFill patternType="solid"><fgColor rgb="FF${rgb}"/><bgColor indexed="64"/></patternFill></fill>`
/** cells: 0 the Normal style, 1 the same fill in a format of its own (bold), 2 yellow, 3 no fill */
const styles = (normal = solid('DDEBF7')) =>
  `<styleSheet xmlns="${NS}"><fonts count="2"><font><sz val="11"/><color theme="1"/><name val="Calibri"/></font><font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/></font></fonts>` +
  `<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${normal}${solid('FFFF00')}</fills><borders count="1"><border/></borders>` +
  `<cellXfs count="4">${[[0, 2], [1, 2], [0, 3], [0, 0]].map(([f, l]) => `<xf numFmtId="0" fontId="${f}" fillId="${l}" borderId="0" xfId="0"/>`).join('')}</cellXfs></styleSheet>`
const table =
  `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="A1:D3" totalsRowShown="0"><autoFilter ref="A1:D3"/><tableColumns count="4">${['a', 'b', 'c', 'd'].map((n, i) => `<tableColumn id="${i + 1}" name="${n}"/>`).join('')}</tableColumns>` +
  '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>'
const open = async (withTable = true, normal?: string) =>
  openBook(
    await book({
      styles: styles(normal),
      sheets: [{ name: 'S', rows: rows([['a', 'b', 'c', 'd'].map((v, s) => ({ s, v })), [0, 1, 2, 3].map((s) => ({ s, v: s })), [0, 1, 2, 3].map((s) => ({ s, v: s })), [], [null, null, null, null, null, 'end']]), tail: withTable ? `<tableParts count="1"><tablePart xmlns:r="${REL}" r:id="rId1"/></tableParts>` : '' }],
      parts: withTable ? { 'xl/tables/table1.xml': table, 'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>` } : {},
      types: withTable ? '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' : '',
    }),
  )
const wbOf = (o: Opened) => (o.engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx

/** the fill each cell of row `r` of the table shows in the grid */
async function fills(o: Opened, r: number) {
  const out = (await o.engine.call('xlsx.block', [0, 0, 5])) as BlockOut
  const row = out.rows.find((x) => x.r === r)!
  const { xfs } = wbOf(o).styles
  return row.cells.slice(0, 4).map(([c, , si]) => ((row.cf?.find(([a, b]) => a <= c && c <= b)?.[2].css as CellCss | undefined)?.background ?? xfs[si].css.background ?? 'none').toString().toLowerCase())
}

/** the boxes of one color on the first page: how many px they cover together */
async function covered(o: Opened, color: string) {
  const { pages } = await workbookPages(wbOf(o), [0], { fonts: new FontBook([{ family: 'Calibri', src: testFont({ family: 'Calibri', advance: 600, space: 300 }) }]), part: async () => null, date: new Date(0), file: 'b.xlsx' })
  const hex = (n: number) => Math.round(n).toString(16).padStart(2, '0')
  let area = 0
  const walk = (items: any[]) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items)
      else if (it.t === 'path' && it.fill?.t === 'color') {
        const c = it.fill.color
        const [xs, ys] = ['x', 'y'].map((k) => it.d.filter((d: any) => d[k] !== undefined).map((d: any) => d[k] as number)) as [number[], number[]]
        if (`#${hex(c.r)}${hex(c.g)}${hex(c.b)}` === color) area += (Math.max(...xs) - Math.min(...xs)) * (Math.max(...ys) - Math.min(...ys))
      }
    }
  }
  walk(pages[0].items)
  return area
}

describe('a Normal style with a fill', () => {
  test('is under a table style: header and stripes show, a fill of the cell\'s own stays', async () => {
    const o = await open()
    expect(await fills(o, 0)).toEqual(['#4472c4', '#4472c4', '#ffff00', '#4472c4'])
    // (the first row under the header is a stripe, the second is not: there the Normal style is seen)
    const [stripe, plain] = [await fills(o, 1), await fills(o, 2)]
    expect(stripe).toEqual(['#dae3f3', '#dae3f3', '#ffff00', '#dae3f3'])
    expect(plain).toEqual(['#ddebf7', '#ddebf7', '#ffff00', 'none'])
  })

  test('says nothing where the Normal style has none', async () => {
    const o = await open(true, '<fill><patternFill patternType="none"/></fill>')
    expect((await fills(o, 0)).join()).toBe('#4472c4,#4472c4,#ffff00,#4472c4')
    expect(await fills(o, 2)).toEqual(['none', 'none', '#ffff00', 'none'])
  })

  test('the used cells of a page have it, and the used range is no larger for it', async () => {
    const o = await open(false)
    // six columns by five rows, less the yellow and the unfilled cell of three rows
    expect((await covered(o, '#ddebf7')) / (await covered(o, '#ffff00'))).toBeCloseTo((6 * 5 - 2 * 3) / 3)
  })
})
