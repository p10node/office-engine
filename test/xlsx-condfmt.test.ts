/**
 * Conditional formats as they are shown (`condfmt.ts`): what each kind of rule makes of which cells, how rules combine,
 * that what is shown follows edits, and that saving writes what it wrote before.
 */
import { describe, expect, setSystemTime, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { Area, originOf } from '../src/core/xlsx/cond-area'
import { at, book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'
import { XlsxWorkbook } from '../src/core/xlsx/workbook'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import type { BlockOut, CondLook, SheetProgress } from '../src/core/xlsx/types'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const PINK = '#ffc7ce'
const BLUE = '#bdd7ee'

const solid = (rgb: string) => `<fill><patternFill><bgColor rgb="${rgb}"/></patternFill></fill>`
/** formats 0: pink fill; 1: blue fill, bold, red text; 2: a number format and a bottom border; 3: italic, struck, not underlined; 4: the fill "No Color" */
const DXFS = [
  solid('FFFFC7CE'),
  `<font><b/><color rgb="FF9C0006"/></font>${solid('FFBDD7EE')}`,
  '<numFmt numFmtId="164" formatCode="0.00&quot; kg&quot;"/><border><bottom style="medium"><color rgb="FF00FF00"/></bottom></border>',
  '<font><i/><strike/><u val="none"/></font>',
  '<fill><patternFill patternType="none"><fgColor indexed="64"/><bgColor indexed="65"/></patternFill></fill>',
]
const STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><u/><sz val="11"/><name val="Calibri"/></font></fonts>` +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellXfs>' +
  `<dxfs count="${DXFS.length}">${DXFS.map((d) => `<dxf>${d}</dxf>`).join('')}</dxfs></styleSheet>`

/** (the builder writes a formula's cached text as a text: an error is its own kind of value) */
const errors = (xml: string) => xml.replace(/ t="str">(<f>[^<]*<\/f><v>#)/g, ' t="e">$1')

let priority = 0
/** a `<conditionalFormatting>` of one rule or several */
const cf = (sqref: string, ...rules: string[]) => `<conditionalFormatting sqref="${sqref}">${rules.join('')}</conditionalFormatting>`
const rule = (type: string, attrs = '', body = '') => `<cfRule type="${type}" priority="${++priority}" ${attrs}>${body}</cfRule>`
const f = (...texts: string[]) => texts.map((t) => `<formula>${t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')}</formula>`).join('')
const is = (operator: string, ...values: string[]) => rule('cellIs', `dxfId="0" operator="${operator}"`, f(...values))
const cfvo = (type: string, val?: string | number, more = '') => `<cfvo type="${type}"${val === undefined ? '' : ` val="${val}"`}${more}/>`
const scale = (ats: string[], colors: string[]) => rule('colorScale', '', `<colorScale>${ats.join('')}${colors.map((c) => `<color rgb="FF${c.slice(1).toUpperCase()}"/>`).join('')}</colorScale>`)
const icons = (set: string, ats: string[], attrs = '') => rule('iconSet', '', `<iconSet iconSet="${set}" ${attrs}>${ats.join('')}</iconSet>`)
const bar = (ats: string[], attrs = '') => rule('dataBar', '', `<dataBar ${attrs}>${ats.join('')}<color rgb="FF638EC6"/></dataBar>`)

/** a sheet `S` of the grid under the rules of `tail`; `other`: a second sheet `T` */
async function open(grid: (CellSpec | null)[][], tail: string, other?: (CellSpec | null)[][], names?: string): Promise<Opened> {
  return openBook(await book({ styles: STYLES, names, sheets: [{ name: 'S', rows: errors(rows(grid)), tail }, ...(other ? [{ name: 'T', rows: rows(other) }] : [])] }))
}

/** the looks of a sheet's first `n` rows, by cell (as print asks for them: all that a rule waits for is waited for) */
async function looks(o: Opened, sheet = 0, n = 40, cols = 12): Promise<Record<string, CondLook>> {
  const b = (await o.engine.call('xlsx.block', [sheet, 0, n, true])) as BlockOut
  const out: Record<string, CondLook> = {}
  for (const row of b.rows) for (const [c0, c1, look] of row.cf ?? []) for (let c = c0; c <= Math.min(c1, cols - 1); c++) out[String.fromCharCode(65 + c) + (row.r + 1)] = look
  return out
}
/** the cells whose fill is `fill`, in row order */
const filled = (l: Record<string, CondLook>, fill = PINK) =>
  Object.keys(l)
    .filter((k) => l[k].css?.background === fill)
    .sort((a, b) => at(a).r - at(b).r || at(a).c - at(b).c)
const column = (values: (CellSpec | null)[]) => values.map((v) => [v])

describe('cellIs', () => {
  const values = column([1, 5, 10, 'a', null, { f: '1/0', v: '#DIV/0!' }, true])
  const hits = async (operator: string, ...v: string[]) => filled(await looks(await open(values, cf('A1:A6', is(operator, ...v))), 0, 10))

  test('numbers compare by value; a blank is 0 or the empty text; a text is above every number', async () => {
    expect(await hits('greaterThan', '5')).toEqual(['A3', 'A4'])
    expect(await hits('greaterThanOrEqual', '5')).toEqual(['A2', 'A3', 'A4'])
    expect(await hits('lessThan', '5')).toEqual(['A1', 'A5'])
    expect(await hits('lessThanOrEqual', '5')).toEqual(['A1', 'A2', 'A5'])
    expect(await hits('equal', '5')).toEqual(['A2'])
    expect(await hits('notEqual', '5')).toEqual(['A1', 'A3', 'A4', 'A5'])
  })

  test('between and notBetween take their ends in either order, ends included', async () => {
    expect(await hits('between', '10', '5')).toEqual(['A2', 'A3'])
    expect(await hits('notBetween', '5', '10')).toEqual(['A1', 'A4', 'A5'])
  })

  test('texts compare without case, and an operand may name a cell, relative to the first', async () => {
    const o = await open(
      [
        ['ABC', 'abc'],
        ['x', 'y'],
      ],
      cf('A1:A2', is('equal', 'B1')),
    )
    expect(filled(await looks(o))).toEqual(['A1'])
  })
})

describe('formulas', () => {
  test('a relative reference moves with the cell, an absolute one stays; empty rows are formatted too', async () => {
    const o = await open([[1, 2], [3, 2], [1, 9]], cf('A1:B6', rule('expression', 'dxfId="0"', f('AND($B1>=2,A$1=1,MOD(ROW(),2)=1)'))))
    // $B1 >= 2 and the column's first cell is 1: column A, odd rows with B >= 2 (row 5 has no B)
    expect(filled(await looks(o))).toEqual(['A1', 'A3'])
    const all = await open([], cf('B2:C5', rule('expression', 'dxfId="0"', f('MOD(ROW(),2)=0'))))
    expect(filled(await looks(all))).toEqual(['B2', 'C2', 'B4', 'C4'])
  })

  test('names, another sheet, a whole row range; a text or an error does not hold', async () => {
    const o = await open([[1], [2], [3]], cf('A1:A3', rule('expression', 'dxfId="0"', f('A1>Limit')), rule('expression', 'dxfId="1"', f('T!A1="yes"'))), [['no'], ['no'], ['yes']], '<definedName name="Limit">1</definedName>')
    const l = await looks(o)
    expect(filled(l)).toEqual(['A2', 'A3'])
    // both hold in A3: the fill of the higher rule, bold and red of the lower
    expect(l.A3.css).toEqual({ background: PINK, fontWeight: 700, color: '#9c0006' })
    const text = await open([[1]], cf('A1', rule('expression', 'dxfId="0"', f('"TRUE"'))) + cf('A1', rule('expression', 'dxfId="1"', f('1/0'))))
    expect(await looks(text)).toEqual({})
  })

  test('a whole row is one run where the formula reads the same in every column', async () => {
    const o = await open([[1], [2]], cf('A1:XFD1048576', rule('expression', 'dxfId="0"', f('$A1=2'))))
    const b = (await o.engine.call('xlsx.block', [0, 0, 128])) as BlockOut
    expect(b.rows.flatMap((r) => (r.cf ?? []).map(([c0, c1]) => [r.r, c0, c1]))).toEqual([
      [1, 0, 0],
      [1, 1, 16383],
    ])
  })
})

describe('text, blank and error rules', () => {
  const values = column(['Apple pie', 'pineapple', 'banana', null, '   ', { f: 'NA()', v: '#N/A' }, 5])
  const hits = async (type: string, attrs = '', formula?: string) => filled(await looks(await open(values, cf('A1:A7', rule(type, `dxfId="0" ${attrs}`, formula ? f(formula) : ''))), 0, 10))

  test('each kind, from the formula of the file or, without one, from its type', async () => {
    expect(await hits('containsText', 'text="apple"', 'NOT(ISERROR(SEARCH("apple",A1)))')).toEqual(['A1', 'A2'])
    expect(await hits('containsText', 'text="apple"')).toEqual(['A1', 'A2'])
    // (an error too: SEARCH of it is an error, which is what the formula of the rule asks for)
    expect(await hits('notContainsText', 'text="apple"')).toEqual(['A3', 'A4', 'A5', 'A6', 'A7'])
    expect(await hits('beginsWith', 'text="app"')).toEqual(['A1'])
    expect(await hits('endsWith', 'text="APPLE"')).toEqual(['A2'])
    expect(await hits('containsBlanks')).toEqual(['A4', 'A5'])
    expect(await hits('notContainsBlanks')).toEqual(['A1', 'A2', 'A3', 'A7'])
    expect(await hits('containsErrors')).toEqual(['A6'])
    expect(await hits('notContainsErrors')).toEqual(['A1', 'A2', 'A3', 'A4', 'A5', 'A7'])
  })

  test('time periods, against today', async () => {
    const day = Math.floor((Date.now() - new Date().getTimezoneOffset() * 60_000) / 86_400_000) + 25569
    const dates = column([day - 40, day - 1, day, day + 1, day - 6, day - 7, day + 40].map((v) => ({ s: 1, v })))
    const when = async (period: string) => filled(await looks(await open(dates, cf('A1:A7', rule('timePeriod', `dxfId="0" timePeriod="${period}"`))), 0, 10))
    expect(await when('today')).toEqual(['A3'])
    expect(await when('yesterday')).toEqual(['A2'])
    expect(await when('tomorrow')).toEqual(['A4'])
    expect(await when('last7Days')).toEqual(['A2', 'A3', 'A5'])
    // (the weeks and months begin where today is in them: told by the same arithmetic)
    const sunday = day - new Date().getDay()
    const inWeek = (k: number) => [day - 40, day - 1, day, day + 1, day - 6, day - 7, day + 40].flatMap((v, i) => (v >= sunday + 7 * k && v < sunday + 7 * (k + 1) ? [`A${i + 1}`] : []))
    expect(await when('thisWeek')).toEqual(inWeek(0))
    expect(await when('lastWeek')).toEqual(inWeek(-1))
    expect(await when('nextWeek')).toEqual(inWeek(1))
    const month = (v: number) => new Date((v - 25569) * 86_400_000).getUTCFullYear() * 12 + new Date((v - 25569) * 86_400_000).getUTCMonth()
    const inMonth = (k: number) => [day - 40, day - 1, day, day + 1, day - 6, day - 7, day + 40].flatMap((v, i) => (month(v) === month(day) + k ? [`A${i + 1}`] : []))
    expect(await when('thisMonth')).toEqual(inMonth(0))
    expect(await when('lastMonth')).toEqual(inMonth(-1))
    expect(await when('nextMonth')).toEqual(inMonth(1))
  })
})

describe('rules over the whole range', () => {
  const ten = column([10, 20, 30, 40, 50, 60, 70, 80, 90, 100])
  const hits = async (r: string, grid = ten, ref = 'A1:A10') => filled(await looks(await open(grid, cf(ref, r))))

  test('top and bottom, by count and percent, ties included', async () => {
    expect(await hits(rule('top10', 'dxfId="0" rank="3"'))).toEqual(['A8', 'A9', 'A10'])
    expect(await hits(rule('top10', 'dxfId="0" rank="2" bottom="1"'))).toEqual(['A1', 'A2'])
    expect(await hits(rule('top10', 'dxfId="0" rank="25" percent="1"'))).toEqual(['A9', 'A10'])
    // (a percent that is less than one cell takes one)
    expect(await hits(rule('top10', 'dxfId="0" rank="5" percent="1" bottom="1"'))).toEqual(['A1'])
    expect(await hits(rule('top10', 'dxfId="0" rank="1"'), column([3, 7, 7, 'z']), 'A1:A4')).toEqual(['A2', 'A3'])
  })

  test('above and below average, equal, standard deviations', async () => {
    // average 55; population standard deviation sqrt(825) = 28.72…
    expect(await hits(rule('aboveAverage', 'dxfId="0"'))).toEqual(['A6', 'A7', 'A8', 'A9', 'A10'])
    expect(await hits(rule('aboveAverage', 'dxfId="0" aboveAverage="0"'))).toEqual(['A1', 'A2', 'A3', 'A4', 'A5'])
    expect(await hits(rule('aboveAverage', 'dxfId="0" stdDev="1"'))).toEqual(['A9', 'A10'])
    expect(await hits(rule('aboveAverage', 'dxfId="0" stdDev="1" aboveAverage="0"'))).toEqual(['A1', 'A2'])
    expect(await hits(rule('aboveAverage', 'dxfId="0" equalAverage="1"'), column([1, 2, 3]), 'A1:A3')).toEqual(['A2', 'A3'])
  })

  test('duplicate and unique values: over all the ranges, texts without case, a number is its text', async () => {
    const grid = [
      ['a', 'A'],
      [1, '1'],
      [null, null],
      [2, 3],
      [3, 'b'],
    ]
    expect(await hits(rule('duplicateValues', 'dxfId="0"'), grid, 'A1:A5 B1:B5')).toEqual(['A1', 'B1', 'A2', 'B2', 'B4', 'A5'])
    expect(await hits(rule('uniqueValues', 'dxfId="0"'), grid, 'A1:B5')).toEqual(['A4', 'B5'])
  })
})

describe('color scales, data bars, icon sets', () => {
  const five = column([0, 25, 50, 100, 'x'])
  const colors = async (r: string, grid = five, ref = 'A1:A5') => {
    const l = await looks(await open(grid, cf(ref, r)))
    return grid.map((_, i) => l[`A${i + 1}`]?.css?.background)
  }

  test('two colors between the ends, three with a middle; texts keep their format', async () => {
    expect(await colors(scale([cfvo('min'), cfvo('max')], ['#000000', '#ffffff']))).toEqual(['#000000', '#404040', '#808080', '#ffffff', undefined])
    expect(await colors(scale([cfvo('num', 0), cfvo('percent', 50), cfvo('num', 100)], ['#ff0000', '#ffff00', '#00ff00']))).toEqual(['#ff0000', '#ff8000', '#ffff00', '#00ff00', undefined])
    // percentile 50 of 0, 25, 50, 100 is 37.5
    expect(await colors(scale([cfvo('min'), cfvo('percentile', 50), cfvo('max')], ['#000000', '#ffffff', '#000000']))).toEqual(['#000000', '#aaaaaa', '#cccccc', '#000000', undefined])
    // a formula, and a threshold in a cell
    expect(await colors(scale([cfvo('formula', '10+15'), cfvo('num', '$B$1')], ['#000000', '#ffffff']), [[0, 75], [25], [50]], 'A1:A3')).toEqual(['#000000', '#000000', '#808080'])
  })

  test('limits that are equal, reversed or beyond the values: from low to high, the last color at the highest (#1609)', async () => {
    const [R, Y, G] = ['#f8696b', '#ffeb84', '#63be7b']
    const six = column([12, 18, 25, 33, 41, 56])
    // the columns of the issue: a midpoint above the highest value, one value, all equal, reversed
    const mid = await colors(scale([cfvo('min'), cfvo('num', 100), cfvo('max')], [R, Y, G]), six, 'A1:A6')
    expect([mid[0], mid[5]]).toEqual([R, Y])
    expect(await colors(scale([cfvo('min'), cfvo('max')], [R, G]), column([50]), 'A1')).toEqual([G])
    expect(await colors(scale([cfvo('min'), cfvo('percentile', 50), cfvo('max')], [R, Y, G]), column([7, 7, 7]), 'A1:A3')).toEqual([G, G, G])
    const given = await colors(scale([cfvo('num', 15), cfvo('num', 50)], [R, G]), six, 'A1:A6')
    expect(await colors(scale([cfvo('num', 50), cfvo('num', 15)], [R, G]), six, 'A1:A6')).toEqual(given)
    expect([given[0], new Set(given).size, given[5]]).toEqual([R, 6, G])
    // a midpoint below the lowest value is the lowest limit; two of three equal, at the top and at the bottom
    expect(await colors(scale([cfvo('min'), cfvo('num', 0), cfvo('max')], ['#000000', '#808080', '#ffffff']), column([10, 20]), 'A1:A2')).toEqual(['#808080', '#ffffff'])
    expect(await colors(scale([cfvo('min'), cfvo('percentile', 50), cfvo('max')], [R, Y, G]), column([1, 5, 5, 5]), 'A1:A4')).toEqual([R, G, G, G])
    expect(await colors(scale([cfvo('min'), cfvo('percentile', 50), cfvo('max')], [R, Y, G]), column([1, 1, 1, 5]), 'A1:A4')).toEqual([R, R, R, G])
  })

  const set = async (r: string, grid = column([0, 33, 34, 67, 100]), ref = 'A1:A5') => {
    const l = await looks(await open(grid, cf(ref, r)))
    return grid.map((_, i) => l[`A${i + 1}`]?.icon?.i)
  }
  const thirds = [cfvo('percent', 0), cfvo('percent', 33), cfvo('percent', 67)]

  test('icon sets: thresholds by percent, gte, reverse, custom icons, showValue', async () => {
    expect(await set(icons('3TrafficLights1', thirds))).toEqual([0, 1, 1, 2, 2])
    expect(await set(icons('3Arrows', [cfvo('percent', 0), cfvo('num', 33, ' gte="0"'), cfvo('num', 67)]))).toEqual([0, 0, 1, 2, 2])
    expect(await set(icons('3Flags', thirds, 'reverse="1"'))).toEqual([2, 1, 1, 0, 0])
    expect(await set(icons('5Rating', [0, 20, 40, 60, 80].map((v) => cfvo('percent', v))))).toEqual([0, 1, 1, 3, 4])
    const l = await looks(await open(column([0, 100]), cf('A1:A2', icons('3Symbols', thirds, 'showValue="0"'))))
    expect(l.A2).toEqual({ icon: { set: '3Symbols', i: 2, level: 3, of: 3 }, hide: true })
  })

  test('every built-in set is known', async () => {
    const names = ['3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters']
    for (const name of names) {
      const n = Number(name[0])
      expect(await set(icons(name, Array.from({ length: n }, (_, i) => cfvo('percent', (i * 100) / n))), column([0, 100]), 'A1:A2')).toEqual([0, n - 1])
    }
  })

  test('data bars of the sheet: from 10 % to 90 % of the cell', async () => {
    const l = await looks(await open(column([0, 50, 100, 'x']), cf('A1:A4', bar([cfvo('min'), cfvo('max')]))))
    expect([l.A1.bar, l.A2.bar, l.A3.bar].map((b) => [b!.from, b!.to])).toEqual([
      [0, 0.1],
      [0, 0.5],
      [0, 0.9],
    ])
    expect(l.A1.bar).toEqual({ from: 0, to: 0.1, color: '#638ec6', fade: 'right' })
    expect(l.A4).toBeUndefined()
  })

  const x14Bar = (attrs: string, extra = '') =>
    `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{A}"><x14:dataBar minLength="0" maxLength="100" ${attrs}><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/>${extra}</x14:dataBar></x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`
  const paired = cf(
    'A1:A3',
    rule('dataBar', '', `<dataBar>${cfvo('min')}${cfvo('max')}<color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}"><x14:id>{A}</x14:id></ext></extLst>`),
  )
  const barsOf = async (tail: string, grid = column([-25, 50, 75])) => {
    const l = await looks(await open(grid, tail))
    return grid.map((_, i) => l[`A${i + 1}`]?.bar)
  }
  const fill = '<x14:fillColor rgb="FF00B050"/>'

  test('the 2010 extension: an axis, negative bars, solid, border, direction', async () => {
    // -25 … 75: the axis a quarter from the left
    expect(await barsOf(paired + x14Bar('gradient="0" border="1"', `${fill}<x14:borderColor rgb="FF111111"/>`))).toEqual([
      { from: 0, to: 0.25, color: '#ff0000', border: '#111111', axis: 0.25, axisColor: '#000000' },
      { from: 0.25, to: 0.75, color: '#00b050', border: '#111111', axis: 0.25, axisColor: '#000000' },
      { from: 0.25, to: 1, color: '#00b050', border: '#111111', axis: 0.25, axisColor: '#000000' },
    ])
    const middle = await barsOf(paired + x14Bar('axisPosition="middle" negativeBarColorSameAsPositive="1"', fill))
    expect(middle.map((b) => [b!.from, b!.to, b!.axis, b!.color, b!.fade])).toEqual([
      [0.5 - 0.5 / 3, 0.5, 0.5, '#00b050', 'left'],
      [0.5, 0.5 + 1 / 3, 0.5, '#00b050', 'right'],
      [0.5, 1, 0.5, '#00b050', 'right'],
    ])
    const rtl = await barsOf(paired + x14Bar('direction="rightToLeft"', fill))
    expect(rtl[2]).toEqual({ from: 0, to: 0.75, color: '#00b050', fade: 'left', axis: 0.75, axisColor: '#000000' })
    const none = await barsOf(paired + x14Bar('axisPosition="none"', fill), column([-100, 0, 100]))
    expect(none.map((b) => [b!.from, b!.to, b!.axis])).toEqual([
      [0, 0, undefined],
      [0, 0.5, undefined],
      [0, 1, undefined],
    ])
  })

  test('the numbers are hidden where the sheet\'s rule or its extension says so, of bars and of icons (#1600)', async () => {
    const hidden = async (tail: string) => {
      const l = await looks(await open(column([-25, 50, 75]), tail))
      return ['A1', 'A2', 'A3'].map((a) => !!l[a]?.hide && !!(l[a]?.bar ?? l[a]?.icon)).join()
    }
    const sheetHides = paired.replace('<dataBar>', '<dataBar showValue="0">')
    expect(sheetHides).not.toBe(paired)
    expect(await hidden(sheetHides + x14Bar(''))).toBe('true,true,true')
    expect(await hidden(paired + x14Bar('showValue="0"'))).toBe('true,true,true')
    expect(await hidden(sheetHides + x14Bar('showValue="0"'))).toBe('true,true,true')
    // (the rule alone, without an extension; nothing said, or said to be shown)
    expect(await hidden(sheetHides)).toBe('true,true,true')
    expect(await hidden(paired + x14Bar(''))).toBe('false,false,false')
    expect(await hidden(paired.replace('<dataBar>', '<dataBar showValue="1">') + x14Bar('showValue="1"'))).toBe('false,false,false')
    // the bar is still the one the extension describes
    const l = await looks(await open(column([-25, 50, 75]), sheetHides + x14Bar('gradient="0"', fill)))
    expect(l.A3).toEqual({ bar: { from: 0.25, to: 1, color: '#00b050', axis: 0.25, axisColor: '#000000' }, hide: true })
    const set = (tag: string, attrs: string, at: string) => `<${tag}iconSet iconSet="3Flags"${attrs}>${at}</${tag}iconSet>`
    const icons = (own: string, more: string) =>
      cf('A1:A3', rule('iconSet', '', `${set('', own, cfvo('percent', 0) + cfvo('percent', 33) + cfvo('percent', 67))}<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}"><x14:id>{A}</x14:id></ext></extLst>`)) +
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="iconSet" id="{A}">${set('x14:', more, [0, 33, 67].map((n) => `<x14:cfvo type="percent"><xm:f>${n}</xm:f></x14:cfvo>`).join(''))}</x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`
    expect(await hidden(icons(' showValue="0"', ''))).toBe('true,true,true')
    expect(await hidden(icons('', ' showValue="0"'))).toBe('true,true,true')
    expect(await hidden(icons('', ''))).toBe('false,false,false')
  })

  test('a paired extension without a fill color takes that of the sheet rule, as Excel writes it', async () => {
    const [negative, positive] = await barsOf(paired + x14Bar(''))
    expect([negative!.color, positive!.color, positive!.axis]).toEqual(['#ff0000', '#638ec6', 0.25])
  })

  test('rules only the extension has: icons with custom sets, a rule naming another sheet with its own format', async () => {
    const x14 =
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings>` +
      `<x14:conditionalFormatting><x14:cfRule type="iconSet" priority="1" id="{B}"><x14:iconSet iconSet="3Stars" custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>T!$A$1</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>3</xm:f></x14:cfvo><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Flags" iconId="2"/><x14:cfIcon iconSet="3Stars" iconId="2"/></x14:iconSet></x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting>` +
      `<x14:conditionalFormatting><x14:cfRule type="expression" priority="2" id="{C}"><xm:f>A1=T!$A$1</xm:f><x14:dxf>${solid('FFFFC7CE')}</x14:dxf></x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting>` +
      '</x14:conditionalFormattings></ext></extLst>'
    const o = await open([[1], [2], [3]], x14, [[2]])
    const l = await looks(o)
    expect([l.A1, l.A2?.icon, l.A3?.icon]).toEqual([undefined, { set: '3Flags', i: 2, level: 2, of: 3 }, { set: '3Stars', i: 2, level: 3, of: 3 }])
    expect(filled(l)).toEqual(['A2'])
  })

  test('No Cell Icon with Show Icon Only: the cell looks empty; a text, and a rule whose limits give no number, leave the value (#1601)', async () => {
    const rule = (limits: string[], attrs = ' showValue="0"', priority = 1) =>
      `<x14:conditionalFormatting><x14:cfRule type="iconSet" priority="${priority}" id="{F${priority}}"><x14:iconSet custom="1"${attrs}>${limits.map((x, i) => `<x14:cfvo type="${i ? 'num' : 'percent'}"><xm:f>${x}</xm:f></x14:cfvo>`).join('')}` +
      `<x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Flags" iconId="0"/></x14:iconSet></x14:cfRule><xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>`
    const ext = (...rules: string[]) => `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings>${rules.join('')}</x14:conditionalFormattings></ext></extLst>`
    const grid = [[1], [0], [-5], ['none'], [null]]
    const flag = { set: '3Flags', i: 0, level: 3, of: 3 }
    const l = await looks(await open(grid, ext(rule(['0', '-1', '1']))))
    expect<unknown[]>([l.A1, l.A2, l.A3, l.A4, l.A5]).toEqual([{ icon: flag, hide: true }, { hide: true }, { hide: true }, undefined, undefined])
    // the value shown beside the icons, it is shown where there is none
    const shown = await looks(await open(grid, ext(rule(['0', '-1', '1'], ''))))
    expect<unknown[]>([shown.A1, shown.A2, shown.A3]).toEqual([{ icon: flag }, undefined, undefined])
    // with a color of another rule, the color stays
    const both = await looks(await open(grid, cf('A1:A3', '<cfRule type="cellIs" dxfId="0" priority="2" operator="lessThan"><formula>1</formula></cfRule>') + ext(rule(['0', '-1', '1']))))
    expect([both.A2?.hide, both.A2?.css?.background, both.A1?.css]).toEqual([true, PINK, undefined])
    // (a limit that is an error decides nothing)
    const none = await looks(await open(grid, ext(rule(['0', 'T!$A$1', '1'])), [[{ f: '1/0' }]]))
    expect<unknown[]>([none.A1, none.A2]).toEqual([undefined, undefined])
  })
})

describe('how rules combine', () => {
  test('by priority over all blocks, per property; stopIfTrue ends it; a scale and a highlight', async () => {
    const low = '<cfRule type="cellIs" dxfId="1" priority="20" operator="greaterThan"><formula>0</formula></cfRule>'
    const high = '<cfRule type="cellIs" dxfId="0" priority="10" operator="greaterThan"><formula>1</formula></cfRule>'
    const o = await open(column([1, 2]), cf('A1:A2', low) + cf('A1:A2', high))
    const l = await looks(o)
    expect(l.A1.css!.background).toBe(BLUE)
    expect(l.A2.css).toEqual({ background: PINK, fontWeight: 700, color: '#9c0006' })

    const stop = await open(column([1, 2]), cf('A1:A2', rule('cellIs', 'dxfId="0" operator="equal" stopIfTrue="1"', f('2')), rule('cellIs', 'dxfId="1" operator="greaterThan"', f('0')), bar([cfvo('min'), cfvo('max')])))
    const s = await looks(stop)
    expect(s.A1.bar).toBeDefined()
    expect(s.A2).toEqual({ css: { background: PINK } })

    const both = await open(column([1, 2, 3]), cf('A1:A3', scale([cfvo('min'), cfvo('max')], ['#000000', '#ffffff']), is('equal', '2'), icons('3Flags', [cfvo('percent', 0), cfvo('percent', 33), cfvo('percent', 67)])))
    const b = await looks(both)
    // (the scale is above the highlight: its fill; the icon goes with either)
    expect([b.A1.css?.background, b.A2.css?.background, b.A2.icon?.i]).toEqual(['#000000', '#808080', 1])
  })

  test('number format, borders, underline and strike over what the cell has', async () => {
    const o = await open([[{ s: 0, v: 5 }, { s: 2, v: 5 }]], cf('A1:B1', rule('cellIs', 'dxfId="2" operator="equal"', f('5')), rule('cellIs', 'dxfId="3" operator="equal"', f('5'))))
    const l = await looks(o)
    expect(l.A1).toEqual({ css: { borderBottom: '2px solid #00ff00', ruleSides: 2, fontStyle: 'italic', textDecoration: 'line-through' }, text: '5.00 kg' })
    expect(l.B1.css!.textDecoration).toBe('line-through')
  })

  test('the fill "No Color" takes the color of the cell away, on the page too; the first rule that names a fill has it', async () => {
    const yellow = STYLES.replace('<fills count="1">', '<fills count="2">')
      .replace('</fill></fills>', '</fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills>')
      .replace('</cellXfs>', '<xf numFmtId="0" fontId="0" fillId="1" borderId="0"/></cellXfs>')
    const sheet = async (tail: string) => openBook(await book({ styles: yellow, sheets: [{ name: 'S', rows: rows([[{ s: 3, v: 0 }], [{ s: 3, v: 1 }]]), tail }] }))
    const none = (v: string) => rule('cellIs', 'dxfId="4" operator="equal"', f(v))

    const o = await sheet(cf('A1:A2', none('0')))
    expect(await looks(o)).toEqual({ A1: { css: { background: 'transparent' } } })
    const yellows = async (from: Opened) => String(await from.engine.call('xlsx.svg', [0, 0])).toLowerCase().split('rgb(255,255,0)').length - 1
    expect([await yellows(await sheet('')), await yellows(o)]).toEqual([2, 1])

    const first = await looks(await sheet(cf('A1:A2', none('0'), is('lessThan', '2'))))
    expect([first.A1.css?.background, first.A2.css?.background]).toEqual(['transparent', PINK])
    const second = await looks(await sheet(cf('A1:A2', is('lessThan', '2'), none('0'))))
    expect([second.A1.css?.background, second.A2.css?.background]).toEqual([PINK, PINK])
  })
})

describe('files that are broken', () => {
  test('a rule that cannot be read is left out, the others show', async () => {
    const bad = [
      rule('cellIs', 'dxfId="9" operator="greaterThan"', f('0')),
      rule('cellIs', 'dxfId="0" operator="near"', f('0')),
      rule('expression', 'dxfId="0"', f('SUM(')),
      rule('expression', 'dxfId="0"', f('NOSUCHFUNCTION(A1)')),
      rule('sparkle', 'dxfId="0"'),
      scale([cfvo('min'), cfvo('percentile', 300)], ['#000000', '#ffffff']),
      icons('9Cats', [cfvo('percent', 0), cfvo('percent', 50)]),
      rule('top10', 'dxfId="0" rank="0"'),
    ]
    const o = await open(column([1, 2]), cf('A1:A2', ...bad) + cf('nonsense', is('greaterThan', '0')) + cf('A1:A2', is('equal', '2')))
    expect(await looks(o)).toEqual({ A2: { css: { background: PINK } } })
    expect(await o.shown(0, 0, 0)).toBe('1')
  })
})

describe('what is shown follows the sheet', () => {
  const rules = () =>
    cf('A1:A5', rule('top10', 'dxfId="0" rank="1"')) +
    cf('B1:B5', rule('expression', 'dxfId="1"', f('$A1=MAX($A$1:$A$5)'))) +
    cf('C1:C5', rule('duplicateValues', 'dxfId="0"'))
  const grid: CellSpec[][] = [
    [1, 0, { f: 'A1*10', v: 10 }],
    [2, 0, 20],
    [3, 0, 30],
  ]
  const state = async (o: Opened) => {
    const l = await looks(o)
    return [filled(l), filled(l, BLUE)]
  }

  test('typing, undo, redo, a recalculated formula, rows inserted and sorted', async () => {
    const o = await open(grid, rules())
    expect(await state(o)).toEqual([['A3'], ['B3']])
    await o.set(0, 'A1', '9')
    // (C1 = 90: the largest moved, and no value of C is there twice)
    expect(await state(o)).toEqual([['A1'], ['B1']])
    await o.set(0, 'A1', '2')
    expect(await state(o)).toEqual([['C1', 'C2', 'A3'], ['B3']])
    await o.engine.call('xlsx.undo', [])
    expect(await state(o)).toEqual([['A1'], ['B1']])
    await o.engine.call('xlsx.redo', [])
    expect(await state(o)).toEqual([['C1', 'C2', 'A3'], ['B3']])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 0, n: 1 }])
    expect(await state(o)).toEqual([['C2', 'C3', 'A4'], ['B4']])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: { r0: 1, r1: 3, c0: 0, c1: 0 }, col: 0, desc: true }])
    // (C2 and C4 are 30: column C reads column A, which was sorted)
    expect(await state(o)).toEqual([['A2', 'C2', 'C4'], ['B2']])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 3, n: 1 }])
    expect(await state(o)).toEqual([['A2'], ['B2']])
  })

  test('a change on another sheet, directly and through a formula', async () => {
    const o = await open([[1], [{ f: 'T!B1', v: 2 }]], cf('A1:A2', rule('expression', 'dxfId="0"', f('A1>T!$A$1')), rule('aboveAverage', 'dxfId="1"')), [[0, { f: 'A1+2', v: 2 }]])
    await o.load(1)
    expect(filled(await looks(o))).toEqual(['A1', 'A2'])
    await o.set(1, 'A1', '50')
    // A2 = 52: above A1 of T and above the average; A1 = 1 neither
    const l = await looks(o)
    expect([filled(l), l.A2.css!.fontWeight]).toEqual([['A2'], 700])
  })

  test('a threshold that names another sheet reads it, though no tab of it was shown', async () => {
    const o = await open(column([1, 2, 3]), cf('A1:A3', scale([cfvo('num', 'T!$A$1'), cfvo('max')], ['#000000', '#ffffff'])), [[2]])
    const l = await looks(o)
    expect([l.A1.css!.background, l.A2.css!.background, l.A3.css!.background]).toEqual(['#000000', '#000000', '#ffffff'])
  })

  test('cells cut and pasted take their rules along, to another sheet too', async () => {
    const o = await open(column([1, 2]), cf('A1:A2', is('equal', '2')), [[0]])
    await o.load(1)
    const data: any = await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 1, c1: 0 }])
    expect(filled(await looks(o, 1))).toEqual([])
    await o.engine.call('xlsx.sheetOp', [1, { op: 'paste', range: { r0: 0, c0: 2, r1: 1, c1: 2 }, cells: data.cells, moved: true, from: { sheet: data.sheet, r0: 0, c0: 0 } }])
    expect([filled(await looks(o, 1)), filled(await looks(o, 0))]).toEqual([['C2'], []])
    await o.engine.call('xlsx.undo', [])
    expect([filled(await looks(o, 1)), filled(await looks(o, 0))]).toEqual([[], ['A2']])
  })

  test('a block says that its sheet has rules; a sheet without any, or with other extensions only, does not', async () => {
    const block = async (tail: string) => ((await (await open([[1]], tail)).engine.call('xlsx.block', [0, 0, 1])) as BlockOut).cond
    expect(await block(cf('Z9', is('equal', '1')))).toBe(true)
    expect(await block('')).toBeUndefined()
    expect(await block(`<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups/></ext></extLst>`)).toBeUndefined()
  })

  test('the page of a sheet is drawn with them', async () => {
    const svg = async (tail: string) => String(await (await open([[1], [2]], tail)).engine.call('xlsx.svg', [0, 0]))
    const tail = cf('A1:A2', is('equal', '2'), bar([cfvo('min'), cfvo('max')]), icons('3Flags', [cfvo('percent', 0), cfvo('percent', 33), cfvo('percent', 67)]))
    const [drawn, plain] = [(await svg(tail)).toLowerCase(), (await svg('')).toLowerCase()]
    // the fill of the highlight, the color of the bar, the flags
    for (const color of ['rgb(255,199,206)', 'rgb(99,142,198)', 'rgb(214,69,65)', 'rgb(60,154,95)']) {
      expect(drawn).toContain(color)
      expect(plain).not.toContain(color)
    }
  })

  test('saving writes what it wrote before the rules were looked at, byte for byte', async () => {
    const x14 = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="99" id="{C}"><xm:f>A1&gt;0</xm:f><x14:dxf/></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`
    const bytes = async (look: boolean) => {
      priority = 0
      const o = await open(grid, rules() + x14, [[1]])
      const step = async () => look && void (await looks(o))
      await step()
      await o.set(0, 'A2', '7')
      await step()
      await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 1, n: 2 }])
      await step()
      const saved = await o.save()
      return Promise.all(saved.paths.sort().map(async (p) => `${p}\n${await saved.text(p)}`))
    }
    expect(await bytes(true)).toEqual(await bytes(false))
    // and a file that is only looked at keeps the elements as they were
    priority = 0
    const tail = rules() + x14
    const o = await open(grid, tail)
    await looks(o)
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).toContain(tail)
  })
})

/** the columns each row's runs cover, "1:B D F" */
async function painted(o: Opened, n = 3, sheet = 0): Promise<string[]> {
  const b = (await o.engine.call('xlsx.block', [sheet, 0, n, true])) as BlockOut
  return b.rows.map((r) => `${r.r + 1}:${(r.cf ?? []).map(([c0, c1]) => (c0 === c1 ? String.fromCharCode(65 + c0) : `${String.fromCharCode(65 + c0)}-${String.fromCharCode(65 + c1)}`)).join(' ')}`)
}
const rowOf = (cols: string) => [1, 2, 3].map((r) => `${r}:${cols}`)

describe('a formula that depends on the column, on empty cells', () => {
  const show = async (formula: string, grid: (CellSpec | null)[][] = [], names?: string) => painted(await open(grid, cf('A1:F3', rule('expression', 'dxfId="0"', f(formula))), undefined, names))
  const marks = [[1, 0, 1, 0, 1, 0]]

  test('COLUMN and CELL without a reference', async () => {
    expect(await show('MOD(COLUMN(),2)=0')).toEqual(rowOf('B D F'))
    expect(await show('MOD(COLUMN(),2)=1')).toEqual(rowOf('A C E'))
    expect(await show('COLUMN()>3')).toEqual(rowOf('D E F'))
    expect(await show('CELL("col")=2')).toEqual(rowOf('B'))
    expect(await show('MOD(ROW()+COLUMN(),2)=0')).toEqual(['1:A C E', '2:B D F', '3:A C E'])
  })

  test('functions that find their cells by the column they are on', async () => {
    expect(await show('INDEX($A$1:$F$1,COLUMN())=1', marks)).toEqual(rowOf('A C E'))
    expect(await show('OFFSET($A$1,0,COLUMN()-1)=1', marks)).toEqual(rowOf('A C E'))
    // (an R1C1 text is relative to the cell)
    expect(await show('INDIRECT("R1C",FALSE)=1', marks)).toEqual(rowOf('A C E'))
  })

  test('a row of cells where one is taken, a relative column, a name that stands for either', async () => {
    expect(await show('SINGLE($A$1:$C$1)=1', [[1, 0, 1]])).toEqual(rowOf('A C'))
    expect(await show('A$1=1', marks)).toEqual(rowOf('A C E'))
    expect(await show('Odd', [], '<definedName name="Odd">MOD(COLUMN(),2)=1</definedName>')).toEqual(rowOf('A C E'))
    expect(await show('Twice(1)', [], '<definedName name="Twice">_xlfn.LAMBDA(_xlpm.x,MOD(COLUMN(),2)=_xlpm.x)</definedName>')).toEqual(rowOf('A C E'))
  })

  test('what cannot depend on the column is one run', async () => {
    for (const formula of ['MOD(ROW(),2)=1', '$H1=0', 'SUM($H1:$J1)=0', 'COUNTIF($H$1:$J$1,">0")=0', 'COLUMN($B$1)=2', 'Zero=0', 'COUNTA($1:$1)=0'])
      expect([formula, (await show(formula, [], '<definedName name="Zero">SUM($H$1:$J$1)</definedName>'))[0]]).toEqual([formula, '1:A-F'])
  })
})

/** waits until a `restyled` progress of `sheet` has come, or gives up */
async function restyled(o: Opened, sheet = 0, from = 0) {
  for (let i = 0; i < 400; i++) {
    if (o.events.slice(from).some((e) => e.event === 'xlsx:progress' && e.data.sheet === sheet && e.data.restyled)) return true
    await new Promise((r) => setTimeout(r, 5))
  }
  return false
}
const first = async (o: Opened, sheet = 0, n = 3) => (await o.engine.call('xlsx.block', [sheet, 0, n])) as BlockOut

describe('what a rule waits for', () => {
  const uncached = () => open([[1]], cf('A1:A3', rule('expression', 'dxfId="0"', f('T!$A$1=5'))), [[{ f: '2+3' }]])

  test('another sheet whose formulas have no saved value: the block says so later, and then has the look', async () => {
    const o = await uncached()
    const seen = o.events.length
    const early = await first(o)
    expect(early.cond).toBe(true)
    expect(early.rows.some((r) => r.cf)).toBe(false)
    expect(await restyled(o, 0, seen)).toBe(true)
    const later = await first(o)
    expect(later.rows.map((r) => r.cf?.[0][2].css?.background)).toEqual([PINK, PINK, PINK])
  })

  test('the first page drawn of the sheet waits for it', async () => {
    const svg = String(await (await uncached()).engine.call('xlsx.svg', [0, 0]))
    expect(svg).toContain('rgb(255,199,206)')
  })

  test('the rules of the sheet itself show at once; only the sheets a rule can reach are read', async () => {
    const big = column(Array.from({ length: 30 }, (_, i) => i))
    const o = await openBook(
      await book({
        styles: STYLES,
        names: '<definedName name="Limit">T!$A$1</definedName>',
        sheets: [
          { name: 'S', rows: rows([[1]]), tail: cf('A1', is('equal', '1')) + cf('A2', rule('expression', 'dxfId="0"', f('Limit=7'))) },
          { name: 'T', rows: rows([[7]]) },
          { name: 'U', rows: rows(big) },
        ],
      }),
    )
    const seen = o.events.length
    const early = await first(o)
    expect(early.rows.filter((r) => r.cf).map((r) => r.r)).toEqual([0])
    expect(await restyled(o, 0, seen)).toBe(true)
    expect((await first(o)).rows.filter((r) => r.cf).map((r) => r.r)).toEqual([0, 1])
    // (U is read by no rule)
    expect((await o.engine.call('xlsx.block', [2, 0, 1])) as BlockOut).toMatchObject({ complete: false })
  })

  test('a tab of a sheet being read for a rule, opened meanwhile, is told how far it is', async () => {
    const o = await open([[1]], cf('A1', rule('expression', 'dxfId="0"', f('T!$A$1=0'))), column(Array.from({ length: 40_000 }, (_, i) => i)))
    await first(o)
    const from = o.events.length
    await o.engine.call('xlsx.load', [1])
    expect(await restyled(o, 0, from)).toBe(true)
    const told = o.events.slice(from).filter((e) => e.event === 'xlsx:progress' && e.data.sheet === 1)
    expect(told.length).toBeGreaterThan(1)
    expect(told[0].data).toMatchObject({ done: false })
    expect(told[0].data.defaultRowH).toBeDefined()
    expect(told[told.length - 1].data.done).toBe(true)
  })
})

describe('a rule on many ranges', () => {
  test('finds what is on a row and a cell as a walk through them all does', () => {
    let seed = 7
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let round = 0; round < 200; round++) {
      const ranges = Array.from({ length: 1 + rnd(20) }, () => {
        const [r0, c0] = [rnd(30), rnd(12)]
        return { r0, c0, r1: r0 + rnd(round % 2 ? 3 : 20), c1: c0 + rnd(3) }
      })
      const area = new Area(ranges)
      for (let i = 0; i < 60; i++) {
        const [r, c] = [rnd(55), rnd(16)]
        expect(area.has(r, c)).toBe(ranges.some((g) => r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1))
        expect(area.column(c)).toBe(ranges.some((g) => c >= g.c0 && c <= g.c1))
        expect(area.touches(r, r + 3)).toBe(ranges.some((g) => g.r0 < r + 3 && g.r1 >= r))
      }
      expect(area.lastRow).toBe(Math.max(...ranges.map((g) => g.r1)))
      expect(area.origin).toEqual(originOf(ranges))
    }
  })

  test('eight times the ranges is not sixty-four times the time', async () => {
    const run = async (n: number) => {
      const sqref = Array.from({ length: n }, (_, i) => `A${2 * i + 1}`).join(' ')
      const o = await open(column(Array.from({ length: 2 * n }, (_, i) => i % 50)), cf(sqref, rule('duplicateValues', 'dxfId="0"')))
      await first(o, 0, 1)
      let best = Infinity
      for (let k = 0; k < 5; k++) {
        await o.set(0, 'A2', String(k))
        const t = performance.now()
        await first(o, 0, 128)
        best = Math.min(best, performance.now() - t)
      }
      return best
    }
    const small = await run(3000)
    // (the margin is for a busy machine: a walk through all ranges for each cell takes hundreds of times as long)
    expect(await run(24_000)).toBeLessThan(Math.max(small, 4) * 64)
  }, 60_000)
})

describe('the cell a formula is written for, of a sqref of several ranges', () => {
  const tail = (sqref: string) => cf(sqref, rule('expression', 'dxfId="0"', f('A1=1')))
  const grid = () => column([1, 0, 1, 0, 1, 0, 1, 0])

  test('is the first of the range that holds the top left one, however they are listed', async () => {
    // (for A1 the formula reads A1, so for C5 it reads C5)
    const at = [[1, null, null], [0], [1], [0], [null, null, 1], [null, null, 0], [null, null, 1], [null, null, 0]]
    for (const sqref of ['C5:C8 A1:A3', 'A1:A3 C5:C8']) expect([sqref, filled(await looks(await open(at, tail(sqref))))]).toEqual([sqref, ['A1', 'A3', 'C5', 'C7']])
  })

  test('cells cut and pasted take it along: the same is saved however the ranges were listed', async () => {
    const moved = async (sqref: string) => {
      const o = await open(grid(), tail(sqref))
      const data: any = await o.engine.call('xlsx.copy', [0, { r0: 0, c0: 0, r1: 2, c1: 0 }])
      await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 0, c0: 4, r1: 2, c1: 4 }, cells: data.cells, moved: true, from: { sheet: data.sheet, r0: 0, c0: 0 } }])
      const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
      return { shown: filled(await looks(o)), saved: [...xml.matchAll(/<conditionalFormatting sqref="([^"]+)">.*?<formula>([^<]+)<\/formula>/g)].map((m) => [m[1], m[2]]).sort() }
    }
    priority = 100
    const a = await moved('C5:C8 A1:A3')
    priority = 100
    const b = await moved('A1:A3 C5:C8')
    expect(a.shown).toEqual(['E1', 'E3'])
    expect(a).toEqual(b)
  })
})

describe('time periods where a month, a week and a year end', () => {
  /** Excel's number for a day */
  const day = (y: number, m: number, d: number) => Date.UTC(y, m - 1, d) / 86_400_000 + 25569
  /** the days of `dates` that are in `period` when today is `today` */
  async function when(today: [number, number, number], period: string, dates: [number, number, number][], date1904 = false) {
    setSystemTime(new Date(today[0], today[1] - 1, today[2], 12))
    try {
      const cells = column(dates.map((d) => ({ s: 1, v: day(...d) - (date1904 ? 1462 : 0) })))
      const o = await openBook(await book({ styles: STYLES, pr: date1904 ? 'date1904="1"' : undefined, sheets: [{ name: 'S', rows: rows(cells), tail: cf(`A1:A${dates.length}`, rule('timePeriod', `dxfId="0" timePeriod="${period}"`)) }] }))
      return filled(await looks(o)).map((ref) => dates[at(ref).r].join('-'))
    } finally {
      setSystemTime()
    }
  }
  // Thursday 31 December 2026: its week is Sunday the 27th to Saturday 2 January
  const eve: [number, number, number] = [2026, 12, 31]
  const around: [number, number, number][] = [[2026, 11, 30], [2026, 12, 1], [2026, 12, 20], [2026, 12, 24], [2026, 12, 25], [2026, 12, 26], [2026, 12, 27], [2026, 12, 30], [2026, 12, 31], [2027, 1, 1], [2027, 1, 2], [2027, 1, 3], [2027, 1, 9], [2027, 1, 10], [2027, 1, 31], [2027, 2, 1]]

  test.each([false, true])('at the end of a year (1904 dates: %p)', async (date1904) => {
    const is = (period: string) => when(eve, period, around, date1904)
    expect(await is('today')).toEqual(['2026-12-31'])
    expect(await is('yesterday')).toEqual(['2026-12-30'])
    expect(await is('tomorrow')).toEqual(['2027-1-1'])
    expect(await is('last7Days')).toEqual(['2026-12-25', '2026-12-26', '2026-12-27', '2026-12-30', '2026-12-31'])
    expect(await is('thisWeek')).toEqual(['2026-12-27', '2026-12-30', '2026-12-31', '2027-1-1', '2027-1-2'])
    expect(await is('lastWeek')).toEqual(['2026-12-20', '2026-12-24', '2026-12-25', '2026-12-26'])
    expect(await is('nextWeek')).toEqual(['2027-1-3', '2027-1-9'])
    expect(await is('thisMonth')).toEqual(['2026-12-1', '2026-12-20', '2026-12-24', '2026-12-25', '2026-12-26', '2026-12-27', '2026-12-30', '2026-12-31'])
    expect(await is('lastMonth')).toEqual(['2026-11-30'])
    expect(await is('nextMonth')).toEqual(['2027-1-1', '2027-1-2', '2027-1-3', '2027-1-9', '2027-1-10', '2027-1-31'])
  })

  test('on the first day of a month that is a Sunday, and on the last of January', async () => {
    const march: [number, number, number][] = [[2026, 2, 21], [2026, 2, 22], [2026, 2, 28], [2026, 3, 1], [2026, 3, 7], [2026, 3, 8]]
    expect(await when([2026, 3, 1], 'yesterday', march)).toEqual(['2026-2-28'])
    expect(await when([2026, 3, 1], 'thisWeek', march)).toEqual(['2026-3-1', '2026-3-7'])
    expect(await when([2026, 3, 1], 'lastWeek', march)).toEqual(['2026-2-22', '2026-2-28'])
    expect(await when([2026, 3, 1], 'lastMonth', march)).toEqual(['2026-2-21', '2026-2-22', '2026-2-28'])
    expect(await when([2027, 1, 31], 'nextMonth', [[2027, 1, 1], [2027, 2, 1], [2027, 2, 28], [2027, 3, 1]])).toEqual(['2027-2-1', '2027-2-28'])
  })
})

describe('tables, filters and rooms', () => {
  const NS_TABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'
  const withTable = async () =>
    openBook(
      await book({
        styles: STYLES,
        sheets: [{ name: 'S', rows: rows([['Item', 'Qty'], ['a', 1], ['b', 5], ['c', 9]]), tail: cf('A2:A4', rule('expression', 'dxfId="0"', f('$B2>AVERAGE(T[Qty])'))) + cf('D1:D3', rule('expression', 'dxfId="0"', f('SUM(T[Qty])=15'))) + '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
        types: `<Override PartName="/xl/tables/table1.xml" ContentType="${NS_TABLE}"/>`,
        parts: {
          'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
          'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="A1:B4"><autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>`,
        },
      }),
    )

  test('a rule over a column of a table, through a value typed, the column renamed and a row inserted', async () => {
    const o = await withTable()
    expect(filled(await looks(o))).toEqual(['D1', 'A4', 'D2', 'D3'].sort((a, b) => at(a).r - at(b).r || at(a).c - at(b).c))
    await o.set(0, 'B2', '20')
    expect(filled(await looks(o))).toEqual(['A2'])
    await o.set(0, 'B1', 'Count')
    expect(filled(await looks(o))).toEqual(['A2'])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 2, n: 1 }])
    await o.set(0, 'B3', '100')
    expect(filled(await looks(o))).toEqual(['A3'])
  })

  test('rows a filter hides still count, as in Excel', async () => {
    const o = await open(column(['h', 1, 5, 9]), cf('A2:A4', rule('aboveAverage')).replace('type="aboveAverage"', 'type="aboveAverage" dxfId="0"'))
    expect(filled(await looks(o))).toEqual(['A4'])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'filter', range: { r0: 0, c0: 0, r1: 3, c1: 0 } }])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['1', '5'] }])
    // (the average is still 5: 9 is hidden, not gone)
    expect(filled(await looks(o))).toEqual(['A4'])
  })

  test("a collaborator's edit, rows inserted and undone change what the other sees", async () => {
    const hub = new CollabHub()
    const blob = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(column([1, 2, 3])), tail: cf('A1:A10', rule('top10', 'dxfId="0" rank="1"')) }] })
    const join = async (name: string) => {
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      await new Promise((r) => setTimeout(r, 30))
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'cf', user: { name } }) }
    }
    const [a, b] = [await join('Ann'), await join('Bo')]
    const settle = async (cs: Collab[]) => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all(cs.map((c) => c.session.idle()))
        if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    const top = async (c: DocumentClient) => (await c.call('xlsx.block', 0, 0, 12)).rows.filter((r) => r.cf).map((r) => r.r + 1)
    await settle([a.collab, b.collab])
    expect(await top(b.client)).toEqual([3])
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 0, input: '10' }])
    await settle([a.collab, b.collab])
    expect(await top(b.client)).toEqual([1])
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 2 })
    await settle([a.collab, b.collab])
    expect([await top(a.client), await top(b.client)]).toEqual([[3], [3]])
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    expect([await top(a.client), await top(b.client)]).toEqual([[1], [1]])
    await b.client.call('xlsx.set', 0, [{ r: 1, c: 0, input: '20' }])
    await settle([a.collab, b.collab])
    expect([await top(a.client), await top(b.client)]).toEqual([[2], [2]])
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })
})

describe('rows and columns deleted through the first cell of a rule', () => {
  const expr = (sqref: string, formula: string) => cf(sqref, rule('expression', 'dxfId="0"', f(formula)))
  const sheetXml = async (o: Opened) => (await o.save()).text('xl/worksheets/sheet1.xml')
  /** the rules as saved: [sqref, formula] */
  const saved = async (o: Opened) => [...(await sheetXml(o)).matchAll(/<conditionalFormatting sqref="([^"]+)">.*?<formula>([^<]+)<\/formula>/g)].map((m) => [m[1], m[2].replace(/&lt;/g, '<').replace(/&gt;/g, '>')])
  const shift = (o: Opened, op: string, at: number, n = 1) => o.engine.call('xlsx.sheetOp', [0, { op, at, n }])
  /** 6 rows of 6 numbers: the value of a cell is its row */
  const grid = Array.from({ length: 12 }, (_, r) => Array.from({ length: 6 }, () => r + 1))
  const after = async (tail: string, op: string, at: number, n = 1) => {
    const o = await open(grid, tail)
    await shift(o, op, at, n)
    return saved(o)
  }

  test('the formula is written for the first cell left, and the rule shows as before', async () => {
    const o = await open(grid, expr('A2:B6', '$A2>4'))
    await shift(o, 'deleteRows', 1)
    expect(await saved(o)).toEqual([['A2:B5', '$A2>4']])
    expect(filled(await looks(o, 0, 8, 1))).toEqual(['A4', 'A5'])
    expect(await after(expr('A2:B6', '$A2>4'), 'deleteRows', 0, 3)).toEqual([['A1:B3', '$A1>4']])
    expect(await after(expr('B2:D6', 'B$1=1'), 'deleteCols', 1)).toEqual([['B2:C6', 'B$1=1']])
  })

  test('a rule that compares a cell with the one above keeps comparing after rows at its start are deleted', async () => {
    expect(await after(expr('A2:A6', 'A2<>A1'), 'deleteRows', 1)).toEqual([['A2:A5', 'A2<>A1']])
    expect(await after(expr('A2:A6', 'A2<>A1'), 'deleteRows', 1, 2)).toEqual([['A2:A4', 'A2<>A1']])
    // (in row 1 the cell above is the last one of the column. Excel writes #REF! for that cell, and a rule of its own)
    expect(await after(expr('A2:A6', 'A2<>A1'), 'deleteRows', 0)).toEqual([['A1:A5', 'A1<>A1048576']])
  })

  test('the first cell may move to another range, with another column', async () => {
    // (written for A2, the corner around both ranges, before it and after)
    expect(await after(expr('C2:C6 A4:A8', 'D$9=100'), 'deleteRows', 1, 2)).toEqual([['C2:C4 A2:A6', 'D$7=100']])
    // (C2 goes, and column C with it: A10 is the first cell left, which read the same as A2)
    expect(await after(expr('C2:C3 A10:A12', 'D$9=100'), 'deleteRows', 1, 2)).toEqual([['A8:A10', 'D$7=100']])
  })

  test('rows and columns inserted, or deleted elsewhere, leave the formula as before', async () => {
    expect(await after(expr('A2:B6', '$A2>4'), 'insertRows', 0, 2)).toEqual([['A4:B8', '$A4>4']])
    expect(await after(expr('A2:B6', '$A2>4'), 'insertRows', 3)).toEqual([['A2:B7', '$A2>4']])
    expect(await after(expr('A2:B6', '$A2>4'), 'deleteRows', 3)).toEqual([['A2:B5', '$A2>4']])
    expect(await after(expr('B2:C6', 'B2>4'), 'insertCols', 0)).toEqual([['C2:D6', 'C2>4']])
  })

  test('a cell that is deleted is still #REF!, and a rule with no cells left goes', async () => {
    expect(await after(expr('A2:A6', '$C$3>0'), 'deleteRows', 2)).toEqual([['A2:A5', '#REF!>0']])
    // (each cell reads the one to its right)
    expect(await after(expr('C2:C3 A10 C12', 'B2>0'), 'deleteRows', 1, 2)).toEqual([['A8 C10', 'B8>0']])
    expect(await after(expr('A2:B3', '$A2>4'), 'deleteRows', 1, 2)).toEqual([])
  })

  test('thresholds and the rules of the extension follow the same way', async () => {
    const x14 =
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}">` +
      '<x14:cfRule type="expression" priority="1" id="{1}"><xm:f>$A2&gt;4</xm:f><x14:dxf/></x14:cfRule><xm:sqref>B2:B6</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>'
    const o = await open(grid, cf('A2:A6', scale([cfvo('formula', 'A2'), cfvo('max')], ['#000000', '#ffffff'])) + x14)
    await shift(o, 'deleteRows', 1)
    const xml = await sheetXml(o)
    expect(xml).toContain('<cfvo type="formula" val="A2"/>')
    expect(xml).toContain('<xm:f>$A2&gt;4</xm:f>')
    expect(xml).toContain('<xm:sqref>B2:B5</xm:sqref>')
  })

  test('undo and redo put back the bytes, several shifts save what one by one they show, and it reads so again', async () => {
    const tail = expr('C2:C6 A4:A8', 'D$9>4') + expr('A2:B6', '$A2>4')
    const o = await open(grid, tail)
    const before = await sheetXml(o)
    await shift(o, 'deleteRows', 1, 2)
    const once = await sheetXml(o)
    await o.engine.call('xlsx.undo', [])
    expect(await sheetXml(o)).toBe(before)
    await o.engine.call('xlsx.redo', [])
    expect(await sheetXml(o)).toBe(once)
    // (looked at between the steps, and not: the same is saved)
    const all = async (look: boolean) => {
      const x = await open(grid, tail)
      for (const [op, at] of [['deleteRows', 1], ['deleteRows', 1], ['insertRows', 0], ['deleteCols', 4], ['deleteRows', 1]] as const) {
        await shift(x, op, at)
        if (look) await looks(x)
      }
      return { xml: await sheetXml(x), shown: await looks(x), o: x }
    }
    const [live, quiet] = [await all(true), await all(false)]
    expect(live.xml).toBe(quiet.xml)
    expect(live.shown).toEqual(quiet.shown)
    expect(live.xml).not.toContain('#REF!')
    const again = await openBook((await live.o.save()).blob)
    expect(await looks(again)).toEqual(live.shown)
  })

  test("a room's copies end alike", async () => {
    const hub = new CollabHub()
    const blob = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(grid), tail: expr('A2:B6', '$A2>4') }] })
    const join = async (name: string) => {
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      await new Promise((r) => setTimeout(r, 30))
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'shift', user: { name } }) }
    }
    const [a, b] = [await join('Ann'), await join('Bo')]
    await a.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 1, n: 1 })
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all([a, b].map((x) => x.collab.session.idle()))
      if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
    const lit = async (c: DocumentClient) => (await c.call('xlsx.block', 0, 0, 8)).rows.filter((r) => r.cf).map((r) => r.r + 1)
    expect([await lit(a.client), await lit(b.client)]).toEqual([[4, 5], [4, 5]])
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })
})

describe('a sheet asked for again while it is read', () => {
  test('is told where it is now, and that a text read again from its start is another', async () => {
    const blob = await book({ sheets: [{ name: 'S' }, { name: 'T' }] })
    const wb = await XlsxWorkbook.open(new OpcPackage(await ZipArchive.open(new BlobSource(blob))), 'xl/workbook.xml')
    let go = () => {}
    const waiting = new Promise<void>((r) => (go = r))
    wb.loaders.set(wb.sheets[1].path, async (_d, report) => {
      await waiting
      report.reset()
    })
    const first = wb.loadSheet(1, () => {})
    const told: SheetProgress[] = []
    const second = wb.loadSheet(1, (p) => told.push(p))
    wb.sheets.reverse()
    go()
    await Promise.all([first, second])
    expect(told.map((p) => p.sheet)).toEqual(told.map(() => 0))
    expect(told.some((p) => p.recalc)).toBe(true)
  })
})
