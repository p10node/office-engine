/**
 * The sparklines of a sheet, read from the extension list that follows its rows as it is now (rows put in, sheets
 * renamed, undone), with the values of their cells as they are computed now.
 */
import type { XEl } from '../xml'
import { kid, kids, parseXml } from '../xml'
import { isNode, local, serialize } from '../raw'
import { tailNow } from './follow'
import { differential, mayHaveRules, tailOfSheet } from './condfmt'
import { workbookReader } from './drawings'
import { parseSqref } from './validation'
import type { SheetSparklines, Sparkline, SparklineStyle } from './sparkline'
import type { XlsxWorkbook } from './workbook'

/** values of one sparkline, and of all of a sheet's together: past these the rest are not drawn */
const MAX_POINTS = 4000
const MAX_ALL = 1_000_000

const PLAIN_RANGE = /^(?:'(?:[^']|'')+'|[^'!:,()\s]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$/i
const on = (v: string | undefined) => v === '1' || v === 'true'
const number = (v: string | undefined) => (v !== undefined && v.trim() !== '' && Number.isFinite(Number(v)) ? Number(v) : undefined)

/** Excel's colors where a group names none */
const COLORS: SparklineStyle['colors'] = { series: '#376092', negative: '#d00000', axis: '#000000', markers: '#d00000', first: '#d00000', last: '#d00000', high: '#d00000', low: '#d00000' }

export async function readSparklines(wb: XlsxWorkbook, sheet: number): Promise<SheetSparklines> {
  const out: SheetSparklines = { styles: [], list: [] }
  const info = wb.sheets[sheet]
  if (!info) return out
  if (!wb.sheetsData.get(sheet)?.done) await wb.loadSheet(sheet, () => {})
  const d = wb.sheetsData.get(sheet)
  if (!d || d.error || !mayHaveRules(wb, sheet, d)) return out
  const lists = (tailNow(await tailOfSheet(wb, info)) ?? []).filter((x) => isNode(x) && local(x.q) === 'extLst')
  const xml = serialize(lists)
  if (!xml.includes('sparklineGroup')) return out
  const root = parseXml(`<t>${xml}</t>`, new Set())
  const groups = kids(kid(root, 'extLst'), 'ext').flatMap((ext) => kids(kid(ext, 'sparklineGroups'), 'sparklineGroup'))
  const { col } = await differential(wb, wb.theme)
  const read = workbookReader(wb, sheet, false)
  let left = MAX_ALL
  /** what a defined name stands for, where that is one range: the sheet's own name before the workbook's */
  const named = (ref: string) => {
    const list = wb.names.get(ref.slice(ref.lastIndexOf('!') + 1).toLowerCase())
    const def = list?.find((n) => n.local === sheet) ?? list?.find((n) => n.local === undefined)
    return def && PLAIN_RANGE.test(def.text) ? def.text : ref
  }
  /** the values of a reference as numbers, and which are of a hidden row or column */
  const valuesOf = async (f: XEl | undefined) => {
    const got = f && (await read(named(f.t.trim())))
    if (!got || got.values.length > Math.min(MAX_POINTS, left)) return undefined
    left -= got.values.length
    return { values: got.values.map((v) => (typeof v === 'number' && Number.isFinite(v) ? v : null)), empty: got.values.map((v) => v === null || v === ''), hidden: got.hidden }
  }
  for (const group of groups) {
    const a = group.a
    const color = (name: keyof SparklineStyle['colors'], el: string) => col(kid(group, el)) ?? COLORS[name]
    const type = a.type === 'column' || a.type === 'stacked' ? a.type : 'line'
    // (the schema's default is `zero`; Excel writes `gap`)
    const empties = a.displayEmptyCellsAs ?? 'zero'
    const style: SparklineStyle = {
      type,
      ...(on(a.markers) ? { markers: true } : {}),
      ...(on(a.high) ? { high: true } : {}),
      ...(on(a.low) ? { low: true } : {}),
      ...(on(a.first) ? { first: true } : {}),
      ...(on(a.last) ? { last: true } : {}),
      ...(on(a.negative) ? { negative: true } : {}),
      ...(on(a.displayXAxis) ? { axis: true } : {}),
      ...(on(a.rightToLeft) ? { rtl: true } : {}),
      ...(empties === 'span' ? { span: true } : {}),
      width: (Math.min(20, Math.max(0, number(a.lineWeight) ?? 0.75)) * 4) / 3,
      colors: {
        series: color('series', 'colorSeries'), negative: color('negative', 'colorNegative'), axis: color('axis', 'colorAxis'), markers: color('markers', 'colorMarkers'),
        first: color('first', 'colorFirst'), last: color('last', 'colorLast'), high: color('high', 'colorHigh'), low: color('low', 'colorLow'),
      },
    }
    const dates = on(a.dateAxis) ? (await valuesOf(kid(group, 'f')))?.values : undefined
    const s = out.styles.push(style) - 1
    const made: Sparkline[] = []
    for (const line of kids(kid(group, 'sparklines'), 'sparkline')) {
      const at = parseSqref(kid(line, 'sqref')?.t ?? '')[0]
      if (!at) continue
      const got = await valuesOf(kid(line, 'f'))
      if (!got) continue
      let points: { v: number | null; date: number | null }[] = []
      for (let i = 0; i < got.values.length; i++) {
        if (got.hidden[i] && !on(a.displayHidden)) continue
        points.push({ v: got.empty[i] && empties === 'zero' ? 0 : got.values[i], date: dates?.[i] ?? null })
      }
      let x: number[] | undefined
      let slots = points.length
      if (dates) {
        // (a number no date can be places nothing)
        points = points.filter((p) => p.date !== null && Math.abs(p.date) < 1e8).sort((p, q) => p.date! - q.date!)
        // a column for each step of the smallest distance between two dates
        const step = points.reduce((m, p, i) => (i && p.date! > points[i - 1].date! ? Math.min(m, p.date! - points[i - 1].date!) : m), Infinity)
        x = points.map((p) => (Number.isFinite(step) ? (p.date! - points[0].date!) / step : 0))
        slots = x.length ? x[x.length - 1] + 1 : 0
      }
      made.push({ r: at.r0, c: at.c0, s, values: points.map((p) => p.v), ...(x ? { x } : {}), slots, min: 0, max: 0 })
    }
    scale(made, a)
    for (const m of made) out.list.push(m)
  }
  return out
}

/** what the bottom and top of each cell of a group stand for */
function scale(made: Sparkline[], a: Record<string, string>) {
  const ends = (values: (number | null)[], into: [number, number] = [Infinity, -Infinity]): [number, number] => {
    for (const v of values) if (v !== null) (into[0] = Math.min(into[0], v)), (into[1] = Math.max(into[1], v))
    return into
  }
  const all: [number, number] = [Infinity, -Infinity]
  if (a.minAxisType === 'group' || a.maxAxisType === 'group') for (const m of made) ends(m.values, all)
  for (const m of made) {
    const own = ends(m.values)
    const end = (kind: string | undefined, manual: string | undefined, i: 0 | 1) => (kind === 'group' ? all[i] : kind === 'custom' ? (number(manual) ?? own[i]) : own[i])
    const min = end(a.minAxisType, a.manualMin, 0)
    const max = end(a.maxAxisType, a.manualMax, 1)
    m.min = Number.isFinite(min) ? min : 0
    m.max = Number.isFinite(max) ? max : 0
  }
}
