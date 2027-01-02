import { describe, expect, test } from 'bun:test'
import { existsSync } from 'node:fs'
import { Engine } from '../src/core/worker/engine'
import type { Block, DocxMeta, Paragraph } from '../src/core/docx/types'
import type { SheetProgress } from '../src/core/xlsx/types'
import { evaluateFormula } from '../src/core/xlsx/formula'
import { formatText, formatValue, isDateFormat } from '../src/core/xlsx/numfmt'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import type { SlideModel } from '../src/core/pptx/types'
import { rebuildZip } from '../src/core/zipwrite'
import { SaxParser, TreeBuilder } from '../src/core/xml'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const file = (n: string) => Bun.file(S(n)) as unknown as Blob

function collect() {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  return { engine, events }
}

describe('xml', () => {
  test('chunked streaming + skip + alternate content', () => {
    const xml = `<?xml version="1.0"?><w:document xmlns:w="x" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p a="1&amp;2"><w:t xml:space="preserve"> a &lt; b </w:t></w:p><mc:AlternateContent><mc:Choice><w:p><w:t>choice</w:t></w:p></mc:Choice><mc:Fallback><w:p><w:t>fallback</w:t></w:p></mc:Fallback></mc:AlternateContent><w:p r:id="rId1"/></w:body></w:document>`
    const out: any[] = []
    const tb = new TreeBuilder({ emitDepth: 2, onElement: (e) => out.push(e) })
    const p = new SaxParser(tb)
    for (let i = 0; i < xml.length; i += 7) p.write(xml.slice(i, i + 7))
    p.end()
    expect(out.length).toBe(3)
    expect(out[0].a.a).toBe('1&2')
    expect(out[0].c[0].t).toBe(' a < b ')
    expect(out[1].c[0].t).toBe('choice')
    expect(out[2].a['r:id']).toBe('rId1')
  })
})

describe('numfmt', () => {
  const f = (v: number, fmt: string) => formatValue(v, fmt).text
  test('numbers', () => {
    expect(f(1234567.891, 'General')).toBe('1234567.891')
    expect(f(1234567.891, '#,##0.00')).toBe('1,234,567.89')
    expect(f(-42.5, '#,##0.00;[Red](#,##0.00)')).toBe('(42.50)')
    expect(formatValue(-42.5, '#,##0.00;[Red](#,##0.00)').color).toBe('#ff0000')
    expect(f(0.256, '0.0%')).toBe('25.6%')
    expect(f(12.5, '"$"#,##0.00')).toBe('$12.50')
    expect(f(1500, '[$€-407] #,##0')).toBe('€ 1,500')
    expect(f(0.000123, '0.00E+00')).toBe('1.23E-04')
    expect(f(5551234567, '(000) 000-0000')).toBe('(555) 123-4567')
    expect(f(1.5, '# ?/?')).toBe('1 1/2')
    expect(f(-3, '0')).toBe('-3')
  })
  test('large fixed decimals retain decimal precision rather than binary digits', () => {
    // Excel 16.115 also displays the adjacent doubles as 1e21 at 15 significant digits.
    for (const v of [1e21 - 131072, 1e21, 1e21 + 131072]) {
      expect(f(v, '0.00')).toBe('1000000000000000000000.00')
      expect(f(-v, '0.00')).toBe('-1000000000000000000000.00')
    }
    expect(f(1e21 - 1e7, '0.00')).toBe('999999999999990000000.00')
    expect(f(1e21 + 1e7, '0.00')).toBe('1000000000000010000000.00')
    expect(f(1.23456789012345e21, '0.00')).toBe('1234567890123450000000.00')
    expect(f(1e20, '0.00')).toBe('100000000000000000000.00')
    expect(f(1e100, '0.00')).toBe('1' + '0'.repeat(100) + '.00')
    expect(f(-1e308, '0.00')).toBe('-1' + '0'.repeat(308) + '.00')
    expect(f(Number.MAX_VALUE, '0.00')).toBe('179769313486232' + '0'.repeat(294) + '.00')
  })
  test('decimal rendering preserves format sections, scaling and other number formats', () => {
    expect(formatValue(-1e21, '#,##0.00;[Red](#,##0.00)')).toEqual({
      text: '(1,000,000,000,000,000,000,000.00)', color: '#ff0000',
    })
    expect(f(1e21, '[>=100]0.00;"small"')).toBe('1000000000000000000000.00')
    expect(f(1e21, '0.00,,')).toBe('1000000000000000.00')
    expect(f(1e21, '0.00%')).toBe('100000000000000000000000.00%')
    expect(f(1e21, '0.##')).toBe('1000000000000000000000.')
    expect(f(1e21, '0.??')).toBe('1000000000000000000000.  ')
    expect(f(1.234567890123456, '0.00000000000000000000')).toBe('1.23456789012346000000')
    expect(f(9.999, '0.00E+00')).toBe('1.00E+01')
    expect(f(1e100, '0.00E+00')).toBe('1.00E+100')
    expect(f(1e-100, '0.00E+00')).toBe('1.00E-100')
    expect(f(12345, '##0.0E+0')).toBe('12.3E+3')
    // Excel keeps the space between the (empty) whole part and the fraction
    expect(f(0.125, '# ?/?')).toBe(' 1/8')
  })
  test('dates', () => {
    expect(f(45291.75, 'yyyy-mm-dd hh:mm')).toBe('2023-12-31 18:00')
    expect(f(45291.75, 'dddd, mmmm d, yyyy h:mm AM/PM')).toBe('Sunday, December 31, 2023 6:00 PM')
    expect(f(45291, 'm/d/yyyy')).toBe('12/31/2023')
    expect(f(1.5, '[h]:mm:ss')).toBe('36:00:00')
  })
  test('date-only midnight carry matches Excel in both date systems', () => {
    // Verified with Excel 16.115: date-only formats also round to seconds.
    expect(f(0.99999999, 'm/d/yyyy')).toBe('1/1/1900')
    expect(f(45291.99999999, 'm/d/yyyy')).toBe('1/1/2024')
    expect(f(45291 + (86400 - 0.6) / 86400, 'm/d/yyyy')).toBe('12/31/2023')
    expect(f(45291 + (86400 - 0.4) / 86400, 'm/d/yyyy')).toBe('1/1/2024')
    expect(formatValue(0.5, 'm/d/yyyy', true).text).toBe('1/1/1904')
    expect(formatValue(0.99999999, 'm/d/yyyy', true).text).toBe('1/2/1904')
    expect(formatValue((86400 - 0.6) / 86400, 'm/d/yyyy', true).text).toBe('1/1/1904')
  })
  test('time carry preserves wrapped, elapsed and fractional seconds', () => {
    const nearMidnight = (86400 - 0.4) / 86400
    expect(f(nearMidnight, 'h:mm:ss')).toBe('0:00:00')
    expect(f(1 + nearMidnight, 'h:mm:ss')).toBe('0:00:00')
    expect(f(1 + nearMidnight, '[h]:mm:ss')).toBe('48:00:00')
    expect(f((86400 - 0.04) / 86400, 'h:mm:ss.0')).toBe('0:00:00.0')
    expect(f((86400 - 0.06) / 86400, 'h:mm:ss.0')).toBe('23:59:59.9')
    expect(f(-0.00001, 'h:mm:ss')).toBe('-0:00:01')
  })
  // https://github.com/p10node/office-engine/issues/194
  test('General inside a longer format is the number, not the letters', () => {
    expect(f(12, 'General" kg"')).toBe('12 kg')
    expect(f(12, '"No. "General')).toBe('No. 12')
    expect(formatValue(-5, '[Red]General')).toEqual({ text: '-5', color: '#ff0000' })
    expect(f(5, 'General;General;"-"')).toBe('5')
    expect(f(-5, 'General;General;"-"')).toBe('5')
    expect(f(0, 'General;General;"-"')).toBe('-')
    expect(f(3.5, '[$-409]General')).toBe('3.5')
    expect(f(-5, '"$"General')).toBe('-$5')
  })
  // https://github.com/p10node/office-engine/issues/365
  test('a fourth section is the one for text: it hides it or takes its place', () => {
    const t = (fmt: string) => formatText('secret', fmt)
    expect(t(';;;')).toBe('')
    expect(t('0;-0;0;')).toBe('')
    expect(t('0;-0;0;"n/a"')).toBe('n/a')
    expect(t('"foo";"bar";"baz";"qux"')).toBe('qux')
    expect(t('0;0;0;"<"@">"')).toBe('<secret>')
    expect(t('0;0;0;General')).toBe('secret')
    // with fewer sections text is shown as it is
    expect([t(';;'), t('0;-0;0'), t('General" kg"')]).toEqual(['secret', 'secret', 'secret'])
    expect(evaluateFormula('TEXT("abc",";;;")', { provider: { value: () => null, bounds: () => ({ rows: 0, cols: 0 }), hasSheet: () => true }, r: 0, c: 0 })).toBe('')
  })
  // https://github.com/p10node/office-engine/issues/369
  test('fractions are the continued-fraction convergents Excel shows', () => {
    expect(f(12.3, '# ?/?')).toBe('12 1/3')
    expect(f(-123.456, '# ??/??')).toBe('-123 26/57')
    expect(f(0.7, '?/?')).toBe('2/3')
    // a wide denominator took seconds when every one was tried
    const from = performance.now()
    for (let i = 1; i <= 100; i++) f(i / 997, '# ??/?????????')
    expect(performance.now() - from).toBeLessThan(1000)
  })
  test('spaces around the slash of a fraction; a slash with no fraction is a character', () => {
    // these looped until memory ran out
    expect(f(1.5, '# ?/?')).toBe('1 1/2')
    expect(f(1.5, '# ? / ?')).toBe('1 1 / 2')
    expect(f(0.5, '# ?? / 16')).toBe('  8 / 16')
    expect(f(5, '0 / "month"')).toBe('5 / month')
  })
  test('a value that is not finite (1e999 in a file) is written as its name, and nothing is computed from it', () => {
    // each of these looped for ever, or threw
    expect([f(Infinity, '# ?/?'), f(-Infinity, '# ??/??'), f(NaN, '# ?/?'), f(1e308, '# ?/?%'), f(Infinity, '0.00E+00')]).toEqual(['Infinity', '-Infinity', 'NaN', 'Infinity', 'Infinity'])
    expect([f(Infinity, '"$"#,##0'), f(1e308, '0%'), f(NaN, 'yyyy-mm-dd')]).toEqual(['$Infinity', 'Infinity%', '########'])
  })
  test('`e` is the year and `b` the Buddhist one, but not beside a number (#1701)', () => {
    expect(f(45000, '[$-404]e/m/d')).toBe('2023/3/15')
    expect([f(0, '0;0;e'), f(-1, '0;b')]).toEqual(['1900', '########'])
    expect(f(45000, '[$-411]0 ge')).toBe('45000 e')
    // (a section for text shows a number as General does, #1702)
    expect(f(5, '@"x"@')).toBe('5')
  })
  test('the sign of a fraction is kept whatever its literals hold; under 1/999 the value is what it was', () => {
    expect([f(0.001, '# ???/???'), f(-0.001, '# ???/???'), f(-0.0001, '# ???/???'), f(-0.001, '?/?'), f(-0.01, '# ?/8')]).toEqual(['   1/999', '-   1/999', '-0        ', '0/1', '-0    '])
    // a `/` in a literal, in a currency tag or escaped is not the fraction's
    expect([f(-1.5, '"w/ "# ?/?'), f(-0.5, '"N/A "?/?'), f(-1.5, '\\/# ?/?')]).toEqual(['-w/ 1 1/2', '-N/A 1/2', '-/1 1/2'])
    expect([f(-2.25, '[$kr/-414] # ?/?'), f(-2.5, '[$B/.-180A] # ??/??'), f(-0.75, '"w/o "?/4')]).toEqual(['-kr/ 2 1/4', '-B/. 2  1/2 ', '-w/o 3/4'])
    expect(f(-0.0001, '"Q1 "# ?/?')).toBe('-Q1 0    ')
    expect(formatValue(-1.5, '"w/ "# ?/?', false, true).text).toBe('-w/ 1 1/2')
  })
  test('numbered colours and am/pm', () => {
    expect(formatValue(5, '[Color10]#,##0')).toEqual({ text: '5', color: '#008000' })
    expect(formatValue(5, '[Color 3]0').color).toBe(formatValue(5, '[Red]0').color)
    expect(formatValue(5, '[Color57]0').color).toBeUndefined()
    expect(f(0.75, 'h:mm am/pm')).toBe('6:00 PM')
    expect(f(0.75, 'h:mm a/p')).toBe('6:00 p')
    expect(f(0.75, '[$-809]h:mm am/pm')).toBe('6:00 pm')
  })
  test('era, weekday and year codes, as far as recorded values say', () => {
    expect(f(45000, '[$-411]ge.m.d')).toBe('R5.3.15')
    // the first day of an era, and the day before it
    expect([f(43586, '[$-411]ge.m.d'), f(43585, '[$-411]ge.m.d')]).toEqual(['R1.5.1', 'H31.4.30'])
    expect(f(45000, '[$-411]aaaa')).toBe('水曜日')
    expect(f(0.7, 'e')).toBe('1900')
    expect(f(1, 'b')).toBe('43')
    expect(f(1, '@@')).toBe('1')
    // letters of a word typed without quotes are no year, nor are those beside a number
    expect([f(5, '0 lb'), f(5, '0 e'), f(5, 'Free')]).toEqual(['5 lb', '5 e', 'Free'])
  })
  // https://github.com/p10node/office-engine/issues/369
  test('`aaa` and `aaaa` are the day of the week, in the language of the section', () => {
    expect([f(45000, 'aaaa'), f(45000, 'aaa')]).toEqual(['Wednesday', 'Wed'])
    expect([f(45000, '[$-411]aaa'), f(45000, '[$-804]aaaa'), f(45000, '[$-404]aaa'), f(45000, '[$-412]aaaa')]).toEqual(['水', '星期三', '週三', '수요일'])
    expect(f(45000, '[$-411]m"月"d"日"(aaa)')).toBe('3月15日(水)')
    expect(f(45000, '[$-411]mmmm dddd')).toBe('3月 水曜日')
    expect(isDateFormat('aaaa')).toBe(true)
    // beside a number they are letters
    expect(f(5, '0 aaa')).toBe('5 aaa')
  })
  test('Japanese eras are written in one, two or all the letters of `g`', () => {
    expect(f(45000, '[$-411]ggge"年"m"月"d"日"')).toBe('令和5年3月15日')
    expect([f(43585, '[$-411]gge'), f(32000, '[$-411]gggee"年"')]).toEqual(['平31', '昭和62年'])
  })
  test('`[DBNum1]` writes numbers and dates in East Asian numerals', () => {
    expect([f(123, '[DBNum1]General'), f(123, '[DBNum1][$-411]General'), f(123, '[DBNum1][$-404]General')]).toEqual(['一百二十三', '百二十三', '一百二十三'])
    expect([0, 10, 105, 1001, 10001, 100000, 100000000, -12.5].map((v) => f(v, '[DBNum1][$-804]General'))).toEqual(['〇', '一十', '一百〇五', '一千〇一', '一万〇一', '一十万', '一亿', '-一十二.五'])
    expect([10, 1000, 10000, 100010].map((v) => f(v, '[DBNum1][$-411]General'))).toEqual(['十', '千', '一万', '十万十'])
    expect(f(45000, '[DBNum1][$-804]yyyy"年"m"月"d"日"')).toBe('二〇二三年三月十五日')
    expect(f(45214, '[DBNum1][$-804]m"月"d"日"')).toBe('十月十五日')
    // a number too long to be read out stays in digits
    expect(f(1e20, '[DBNum1]General')).toBe('1E+20')
  })
  // https://github.com/p10node/office-engine/issues/3
  test('matches Excel on the issue #3 repros', () => {
    expect(f(-1.5, '# ?/?')).toBe('-1 1/2')
    expect(f(-0.5, '?/?')).toBe('-1/2')
    expect(f(0.00001, 'h:mm:ss')).toBe('0:00:01')
    expect(f(99.999, 'h:mm:ss')).toBe('23:58:34')
    expect(f(0.12345, 'mm:ss.0')).toBe('57:46.1')
    expect(f(0, '0;-0;;@')).toBe('')
    expect(f(0.001, '[mm]:ss')).toBe('01:26')
    expect(f(2.675, '0.00')).toBe('2.68')
    expect(f(1.005, '0.00')).toBe('1.01')
  })
})

describe('docx', () => {
  test('sample.docx streams blocks with styles, lists, tables, images, header/footer', async () => {
    const { engine, events } = collect()
    const info = await engine.open(file('sample.docx'), { name: 'sample.docx' })
    expect(info.kind).toBe('docx')
    await engine.call('docx.start', [])
    const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
    const meta: DocxMeta = events.filter((e) => e.event === 'docx:meta').at(-1)!.data
    expect(meta.final).toBe(true)
    expect(meta.page.w).toBeGreaterThan(500)
    expect(meta.footer?.length).toBeGreaterThan(0)
    const footerRuns = (meta.footer![0] as Paragraph).runs
    expect(footerRuns.some((r) => r.t === 'field' && r.kind === 'PAGE')).toBe(true)
    const paras = blocks.filter((b): b is Paragraph => b.t === 'p')
    const title = paras.find((p) => p.runs.some((r) => r.t === 'text' && r.text === 'Quarterly Report'))!
    expect((title.runs[0] as any).s.sz).toBeGreaterThan(20)
    const bullets = paras.filter((p) => p.marker?.text === '•')
    expect(bullets.length).toBe(3)
    const numbered = paras.filter((p) => /^\d\.$/.test(p.marker?.text ?? ''))
    expect(numbered.map((p) => p.marker!.text)).toEqual(['1.', '2.', '3.'])
    const link = paras.flatMap((p) => p.runs).find((r: any) => r.href)
    expect((link as any).href).toBe('https://example.com')
    expect(paras.flatMap((p) => p.runs).some((r) => r.t === 'img')).toBe(true)
    const table = blocks.find((b) => b.t === 'tbl') as any
    expect(table.rows.length).toBe(5)
    expect(table.rows[4].cells[0].colSpan).toBe(3)
    expect(table.rows[0].cells[0].shd).toBe('#d9e2f3')
    expect(table.rows[1].cells[0].borders.t).toContain('solid')
    expect(paras.some((p) => p.pb)).toBe(true)
  })

  // (without the generated sample the test is skipped, not passed: see scripts/fixtures.py)
  test.skipIf(!existsSync(S('large-doc.docx')))('large docx streams progressively', async () => {
    const { engine, events } = collect()
    await engine.open(file('large-doc.docx'), {})
    const t0 = performance.now()
    await engine.call('docx.start', [])
    const batches = events.filter((e) => e.event === 'docx:blocks')
    const total = batches.reduce((n, b) => n + b.data.length, 0)
    console.log(`large docx: ${total} blocks in ${batches.length} batches, ${(performance.now() - t0).toFixed(0)} ms`)
    expect(total).toBeGreaterThan(20000)
  })
})

describe('xlsx', () => {
  test('sample.xlsx formats & merges', async () => {
    const { engine, events } = collect()
    const info = await engine.open(file('sample.xlsx'), {})
    expect(info.kind).toBe('xlsx')
    expect(info.xlsx!.sheets.map((s) => s.name)).toEqual(['Sales', 'Notes', 'Data'])
    await engine.call('xlsx.load', [0])
    await new Promise((r) => setTimeout(r, 300))
    const prog: SheetProgress[] = events.filter((e) => e.event === 'xlsx:progress').map((e) => e.data)
    const last = prog.at(-1)!
    expect(last.done).toBe(true)
    expect(last.merges).toEqual([{ r0: 0, c0: 0, r1: 0, c1: 5 }])
    expect(prog.find((p) => p.frozen)!.frozen).toEqual({ rows: 2, cols: 1 })
    const block: any = await engine.call('xlsx.block', [0, 0, 10])
    const cell = (r: number, c: number) => block.rows.find((x: any) => x.r === r)?.cells.find((x: any) => x[0] === c)
    expect(cell(0, 0)[1]).toBe('Sales by region — FY2026')
    expect(cell(1, 0)[1]).toBe('Region')
    expect(cell(2, 1)[1]).toMatch(/^2026-\d\d-\d\d$/)
    expect(cell(2, 3)[1]).toMatch(/^\$\d+\.\d\d$/)
    expect(cell(2, 5)[1]).toMatch(/%$/)
    expect(cell(2, 7)[1]).toBe('1234567.891')
    expect(cell(3, 7)[1]).toBe('(42.50)')
    const detail: any = await engine.call('xlsx.cell', [0, 2, 4])
    expect(detail.formula).toBe('=C3*D3')
  })

  test('a sheet asked for again while it is still parsing gets its real header', async () => {
    // the view requests a sheet that collab replay already started loading: the header it gets must carry the
    // file's column widths — the view keeps the first header it sees, an empty one left every column at 64 px
    const prog: SheetProgress[] = []
    // copied when emitted, as postMessage does: the parse keeps filling the live colInfo array afterwards
    const engine = new Engine((event, data) => event === 'xlsx:progress' && prog.push(structuredClone(data as SheetProgress)))
    await engine.open(file('sample.xlsx'), {})
    await Promise.all([engine.call('xlsx.load', [0]), engine.call('xlsx.load', [0])])
    await new Promise((r) => setTimeout(r, 300))
    const headers = prog.filter((p) => p.defaultRowH !== undefined)
    expect(headers.length).toBeGreaterThanOrEqual(2)
    for (const h of headers) expect(h.colInfo!.length).toBeGreaterThan(0)
    expect(prog.at(-1)!.done).toBe(true)
  })

  test.skipIf(!existsSync(S('large-sheet.xlsx')))('large xlsx loads', async () => {
    const { engine, events } = collect()
    await engine.open(file('large-sheet.xlsx'), {})
    const t0 = performance.now()
    await engine.call('xlsx.load', [0])
    while (!events.some((e) => e.event === 'xlsx:progress' && e.data.done)) await new Promise((r) => setTimeout(r, 50))
    const n = events.filter((e) => e.event === 'xlsx:progress').length
    const last = events.filter((e) => e.event === 'xlsx:progress').at(-1)!.data
    console.log(`large xlsx: ${last.rows} rows x ${last.cols} cols, ${n} progress events, ${(performance.now() - t0).toFixed(0)} ms`)
    expect(last.rows).toBe(300001)
    const block: any = await engine.call('xlsx.block', [0, 150000, 150010])
    expect(block.rows.length).toBe(10)
  }, 120000)
})

describe('pptx', () => {
  test('slide title line breaks separate words in both the outline and rendered model', async () => {
    const pkg = new OpcPackage(await ZipArchive.open(await openSource(file('sample.pptx'))))
    const xml = (await pkg.text('ppt/slides/slide1.xml')).replace('office-engine', 'Annual Report</a:t></a:r><a:br/><a:r><a:t>Q3 Results')
    const blob = await rebuildZip(pkg.zip, new Map([['ppt/slides/slide1.xml', xml]]))
    const { engine } = collect()
    await engine.open(blob, {})
    expect((await engine.call('pptx.titles', []) as string[])[0]).toBe('Annual Report Q3 Results')
    expect((await engine.call('pptx.slide', [0]) as SlideModel).title).toBe('Annual Report Q3 Results')
  })

  test('sample.pptx slides', async () => {
    const { engine } = collect()
    const info = await engine.open(file('sample.pptx'), {})
    expect(info.kind).toBe('pptx')
    expect(info.pptx!.count).toBe(5)
    expect(Math.round(info.pptx!.w)).toBe(1280)
    const s0: any = await engine.call('pptx.slide', [0])
    const texts = s0.els.filter((e: any) => e.text).flatMap((e: any) => e.text.paras.flatMap((p: any) => p.runs.map((r: any) => r.text)))
    expect(texts).toContain('office-engine')
    const title = s0.els.find((e: any) => e.text?.paras[0].runs[0].text === 'office-engine')
    expect(title.text.paras[0].runs[0].sz).toBeGreaterThan(30)
    expect(s0.title).toBe('office-engine')
    // the title-only read agrees with the rendered models
    expect(await engine.call('pptx.titles', [])).toEqual(['office-engine', 'Why it is fast', 'Shapes & images', 'Table', 'Chart (placeholder)'])
    const s1: any = await engine.call('pptx.slide', [1])
    const body = s1.els.find((e: any) => e.text?.paras.length >= 5)
    expect(body.text.paras[0].bullet?.text).toBeTruthy()
    expect(body.text.paras[1].marL).toBeGreaterThan(body.text.paras[0].marL)
    const s2: any = await engine.call('pptx.slide', [2])
    expect(s2.els.filter((e: any) => e.t === 'shape' && e.fill?.t === 'solid').length).toBeGreaterThanOrEqual(3)
    expect(s2.els.some((e: any) => e.t === 'shape' && e.geom === 'ellipse')).toBe(true)
    expect(s2.els.some((e: any) => e.t === 'pic' && e.target)).toBe(true)
    const s3: any = await engine.call('pptx.slide', [3])
    const tbl = s3.els.find((e: any) => e.t === 'table')
    expect(tbl.rows.length).toBe(5)
    expect(s3.title).toBe('Table')
    expect(tbl.rows[0].cells[0].fill?.t).toBe('solid')
    const s4: any = await engine.call('pptx.slide', [4])
    // its chart is drawn from the values saved with it, no longer a placeholder
    const chart = s4.els.find((e: any) => e.t === 'chart')
    expect(chart?.model.groups[0].series.length).toBeGreaterThan(0)
    expect(s4.els.some((e: any) => e.t === 'placeholder' && e.label === 'Chart')).toBe(false)
  })
})
