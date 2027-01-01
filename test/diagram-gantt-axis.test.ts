import { describe, expect, setSystemTime, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { parseDate, parseMermaid } from '../src/core/diagram/mermaid'
import { textWidth } from '../src/core/diagram/svg'

const MIN = 60e3
const DAY = 864e5

const gantt = (format: string, body: string) => {
  const m = parseMermaid(`gantt\ndateFormat ${format}\n${body}`)
  if (m.t !== 'gantt') throw new Error(m.t)
  return m.gantt.sections.flatMap((s) => s.tasks)
}
const picture = (format: string, body: string) => {
  const { svg, w } = renderDiagrams('mermaid', `gantt\ndateFormat ${format}\n${body}`)[0]
  const texts = [...svg.matchAll(/<text x="([\d.-]+)"[^>]*font-size="(\d+)"[^>]*>([^<]*)</g)].map((m) => ({ x: Number(m[1]), size: Number(m[2]), text: m[3] }))
  const bars = [...svg.matchAll(/<rect x="([\d.-]+)" y="[\d.-]+" width="([\d.-]+)" height="18"/g)].map((m) => ({ x: Number(m[1]), w: Number(m[2]) }))
  const stones = [...svg.matchAll(/<polygon points="([\d.-]+),/g)].map((m) => Number(m[1]))
  return { svg, w, bars, stones, axis: texts.filter((t) => t.size === 11), names: texts.filter((t) => t.size === 12) }
}
const axis = (format: string, body: string) => picture(format, body).axis.map((t) => t.text)

describe('Mermaid Gantt: the axis and the bars of a chart of any length', () => {
  test('the bars of a chart of seconds, minutes or milliseconds go over the whole width', () => {
    expect(picture('X', 'a : 0, 60\nb : 0, 30\nc : 0, 15').bars.map((b) => b.w)).toEqual([560, 280, 140])
    expect(picture('x', 'a : 0, 500\nb : 0, 250').bars.map((b) => b.w)).toEqual([560, 280])
    expect(picture('HH:mm', 'a : 09:00, 5m\nb : 20m\nc : 10m').bars.map((b) => Math.round(b.w))).toEqual([80, 320, 160])
    expect(picture('HH:mm:ss', 'a : 00:00:05, 15s\nb : 45s').bars.map((b) => b.w)).toEqual([140, 420])
  })

  test('the ticks are as far apart as the chart is long', () => {
    expect(axis('X', 'a : 0, 60')).toEqual(['00:00:00', '00:00:10', '00:00:20', '00:00:30', '00:00:40', '00:00:50', '00:01:00'])
    expect(axis('x', 'a : 0, 500')).toEqual(['00:00:00.000', '00:00:00.100', '00:00:00.200', '00:00:00.300', '00:00:00.400', '00:00:00.500'])
    expect(axis('HH:mm', 'a : 09:00, 35m')).toEqual(['09:00', '09:05', '09:10', '09:15', '09:20', '09:25', '09:30', '09:35'])
    expect(axis('HH:mm', 'a : 09:10, 5h')).toEqual(['09:30', '10:00', '10:30', '11:00', '11:30', '12:00', '12:30', '13:00', '13:30', '14:00'])
    expect(axis('YYYY-MM-DD', 'a : 2024-01-05, 2d')).toEqual(['2024-01-05', '2024-01-06', '2024-01-07'])
    expect(axis('YYYY-MM-DD', 'a : 2024-01-04, 3w')).toEqual(['2024-01-04', '2024-01-11', '2024-01-18', '2024-01-25'])
    expect(axis('YYYY-MM-DD', 'a : 2024-01-04, 100d')).toEqual(['2024-01-04', '2024-01-18', '2024-02-01', '2024-02-15', '2024-02-29', '2024-03-14', '2024-03-28', '2024-04-11'])
    expect(axis('YYYY-MM-DD', 'a : 2020-02-01, 4y')).toEqual(['2020-07', '2021-01', '2021-07', '2022-01', '2022-07', '2023-01', '2023-07', '2024-01'])
    // (times alone over days: still times)
    expect(axis('HH:mm', 'a : 00:00, 60h').slice(0, 6)).toEqual(['00:00', '06:00', '12:00', '18:00', '00:00', '06:00'])
  })

  test('months and years begin where the calendar has them', () => {
    const { axis: ticks, bars } = picture('YYYY-MM-DD', 'a : 2024-01-01, 2024-07-01')
    expect(ticks.map((t) => t.text)).toEqual(['2024-01', '2024-02', '2024-03', '2024-04', '2024-05', '2024-06', '2024-07'])
    // (February has 29 days, March 31)
    expect(ticks[2].x - ticks[1].x).toBeCloseTo((29 / 182) * bars[0].w, 1)
    expect(ticks[3].x - ticks[2].x).toBeCloseTo((31 / 182) * bars[0].w, 1)
    expect(axis('YYYY-MM-DD', 'a : 2024-01-17, 2024-06-20')).toEqual(['2024-02', '2024-03', '2024-04', '2024-05', '2024-06'])
    const years = picture('YYYY-MM-DD', 'a : 2015-01-01, 2024-01-01')
    expect(years.axis.map((t) => t.text)).toEqual(['2015', '2016', '2017', '2018', '2019', '2020', '2021', '2022', '2023', '2024'])
    expect(years.axis[0].x).toBe(years.bars[0].x)
    expect(years.axis[9].x).toBeCloseTo(years.bars[0].x + years.bars[0].w, 1)
    expect(axis('YYYY-MM-DD', 'a : 1901-01-01, 2024-01-01')).toEqual(['1920', '1940', '1960', '1980', '2000', '2020'])
  })

  test('times of day over several days, and the first days a calendar has', () => {
    expect(axis('HH:mm', 'a : 00:00, 12d')).toEqual(['1970-01-01', '1970-01-03', '1970-01-05', '1970-01-07', '1970-01-09', '1970-01-11', '1970-01-13'])
    // (the first of that April is no date)
    expect(axis('X', 'a : -8640000000000, -8600000000000').length).toBeGreaterThan(5)
  })

  test('a task of months or years ends on the same day of its month', () => {
    const end = (start: string, length: string) => new Date(gantt('YYYY-MM-DD', `a : ${start}, ${length}`)[0].end).toISOString().slice(0, 10)
    expect(['4M', '1y', '12M', '0M'].map((l) => end('2024-01-17', l))).toEqual(['2024-05-17', '2025-01-17', '2025-01-17', '2024-01-17'])
    expect([end('2024-01-31', '1M'), end('2024-02-29', '1y'), end('2023-12-31', '2M')]).toEqual(['2024-02-29', '2025-02-28', '2024-02-29'])
    // (half a month is half of 30 days; mermaid leaves the half out)
    expect(end('2024-01-01', '0.5M')).toBe('2024-01-16')
  })

  test('dates without a year, in a format that has none', () => {
    const days = gantt('MMM D', 'a :a1, Jan 5, 3d\nb :b1, Jan 10, 2d').map((t) => (t.start - Date.UTC(2001, 0, 1)) / DAY)
    expect(days).toEqual([4, 9])
  })

  test('over midnight: the time goes on, and with dates the new day is named', () => {
    expect(axis('HH:mm', 'a : 23:50, 25m')).toEqual(['23:50', '23:55', '00:00', '00:05', '00:10', '00:15'])
    expect(axis('YYYY-MM-DD HH:mm', 'a : 2024-02-28 23:40, 1h')).toEqual(['2024-02-28 23:40', '23:50', '2024-02-29', '00:10', '00:20', '00:30', '00:40'])
  })

  test('all at one moment: in the middle, with that moment on the axis', () => {
    for (const [format, body, text] of [
      ['HH:mm', 'A : milestone, 09:20, 0m\nB : milestone, 09:20, 0m', '09:20'],
      ['HH:mm:ss', 'A : milestone, 09:20:05, 0m', '09:20:05'],
      ['HH:mm', 'A : milestone, 00:00, 0m', '00:00'],
      ['x', 'A : milestone, 1500, 0m', '00:00:01.500'],
      ['YYYY-MM-DD', 'A : milestone, 2024-01-05, 0d', '2024-01-05'],
      ['YYYY-MM-DD HH:mm', 'A : milestone, 2024-01-05 09:20, 0d', '2024-01-05 09:20'],
    ]) {
      const { axis, stones, svg } = picture(format, body)
      expect(axis.map((t) => t.text)).toEqual([text])
      expect(stones.every((x) => x === axis[0].x)).toBe(true)
      expect(stones[0]).toBeGreaterThan(250)
      expect(svg).not.toMatch(/NaN|Infinity/)
    }
    expect(picture('YYYY-MM-DD', 'A : 2024-01-05, 2024-01-05').bars.map((b) => b.w)).toEqual([3])
  })

  test('no more texts than fit side by side, and none past the edge', () => {
    for (const format of ['YYYY-MM-DD HH:mm:ss', 'HH:mm:ss'])
      for (let length = 1; length < 4e8; length = Math.ceil(length * 1.37))
        for (const at of ['00:00:00', '13:07:23', '23:59:59']) {
          const { axis, w } = picture(format, `a : ${format[0] === 'Y' ? '2023-12-31 ' : ''}${at}, ${length}s`)
          expect(axis.length).toBeWithin(2, 14)
          axis.forEach((t, k) => {
            const half = textWidth(t.text, 11) / 2
            expect(t.x - half).toBeGreaterThanOrEqual(0)
            expect(t.x + half).toBeLessThanOrEqual(w)
            if (k) expect(t.x - half).toBeGreaterThan(axis[k - 1].x + textWidth(axis[k - 1].text, 11) / 2)
          })
        }
  })

  test('the last text is in the picture where a task ends before it starts', () => {
    const { axis: ticks, w } = picture('x', 'a : 0, 100\nb : 500, 0')
    expect(ticks.at(-1)!.x + textWidth(ticks.at(-1)!.text, 11) / 2).toBeLessThanOrEqual(w)
  })

  test('seconds since 1970 have the date they stand for, seconds counted from 0 have none', () => {
    expect(axis('X', 'a : 1700000000, 1700000600')[0]).toBe('2023-11-14 22:14')
    expect(axis('x', 'a : 1700000000000, 1700000600000')[0]).toBe('2023-11-14 22:14')
    expect(gantt('X', 'a : 1.5, 3').map((t) => [t.start, t.end])).toEqual([[1500, 3000]])
    // (before 1970 is a date)
    expect(gantt('X', 'a : -5, 5').map((t) => [t.start, t.end])).toEqual([[-5e3, 5e3]])
    expect(axis('X', 'a : -5, 5')[0]).toBe('1969-12-31 23:59:56')
    // a word is no number: the name of the task
    expect(gantt('X', 'one : a, 60s\ntwo : after a, 30s').map((t) => [t.start, t.end])).toEqual([
      [0, 60e3],
      [60e3, 90e3],
    ])
  })

  test('with times of day alone, a task without a start is on the day of the others', () => {
    expect(gantt('HH:mm', 'a : 30m\nb : 09:00, 10m').map((t) => t.start / MIN)).toEqual([0, 540])
  })

  test('a chart that names no date is the same on every day, and its axis counts from the beginning (#1866)', () => {
    const now = Date.now
    const drawn = (body: string) =>
      [0, 5, 400].map((days) => {
        setSystemTime(new Date(now() + days * DAY))
        try {
          return picture('YYYY-MM-DD', body).svg
        } finally {
          setSystemTime()
        }
      })
    for (const body of ['Design : 3d\nBuild : 5d', 'excludes weekends\na : 9d', 'a : milestone, 0d\nb : 2024-01-05, 2d', 'M : 1M']) {
      const all = drawn(body)
      expect([body, all[1] === all[0], all[2] === all[0]]).toEqual([body, true, true])
    }
    expect(axis('YYYY-MM-DD', 'Design : 3d\nBuild : 5d')).toEqual(['0', '1 d', '2 d', '3 d', '4 d', '5 d', '6 d', '7 d', '8 d'])
    expect(axis('YYYY-MM-DD', 'a : 6h\nb : 90m')).toEqual(['0', '1 h', '2 h', '3 h', '4 h', '5 h', '6 h', '7 h'])
    expect(axis('YYYY-MM-DD', 'a : 2h\nb : 30m')).toEqual(['0', '15 min', '30 min', '45 min', '60 min', '75 min', '90 min', '105 min', '120 min', '135 min', '150 min'])
    expect(axis('YYYY-MM-DD', 'a : 3w')).toEqual(['0', '2 d', '4 d', '6 d', '8 d', '10 d', '12 d', '14 d', '16 d', '18 d', '20 d'])
    expect(axis('YYYY-MM-DD', 'a : 10w')).toEqual(['0', '7 d', '14 d', '21 d', '28 d', '35 d', '42 d', '49 d', '56 d', '63 d', '70 d'])
    expect(axis('YYYY-MM-DD', 'a : 1y')).toEqual(['0', '60 d', '120 d', '180 d', '240 d', '300 d', '360 d'])
    expect(axis('YYYY-MM-DD', 'a : 9y').at(-1)).toBe('3240 d')
    expect(axis('YYYY-MM-DD', 'a : milestone, 0d')).toEqual(['0'])
    // it begins on a Monday: the first weekend is five days later
    expect(gantt('YYYY-MM-DD', 'excludes weekends\na : 5d\nb : 1d').map((t) => (t.end - t.start) / DAY)).toEqual([7, 1])
  })

  test('a task without a date before one that has a date begins on the first day the chart names', () => {
    expect(gantt('YYYY-MM-DD', 'a : 3d\nb : 2024-01-08, 2d\nc : 2024-01-05 10:00, 2024-01-09').map((t) => t.start)).toEqual([Date.UTC(2024, 0, 5), Date.UTC(2024, 0, 8), Date.UTC(2024, 0, 5, 10)])
    expect(axis('YYYY-MM-DD', 'a : 3d\nb : 2024-01-05, 2d')).toEqual(['2024-01-05', '2024-01-06', '2024-01-07', '2024-01-08'])
  })

  test('a milestone with a length stands in the middle of it, and what follows starts at its end', () => {
    const { stones, bars, axis } = picture('HH:mm', 'M : milestone, m, 10:00, 10m\nA : 10m')
    expect(axis[0].text).toBe('10:00')
    expect(stones).toEqual([axis[0].x + 140])
    expect(bars[0]).toEqual({ x: axis[0].x + 280, w: 280 })
    // one that names no length has none
    expect(gantt('YYYY-MM-DD', 'M : milestone, m, 2024-01-10, x\nA : 1d')[1].start).toBe(Date.UTC(2024, 0, 10))
    // the last day counts where the chart says so
    expect(gantt('YYYY-MM-DD', 'inclusiveEndDates\nA : 2024-01-05, 2024-01-07')[0].end).toBe(Date.UTC(2024, 0, 8))
    // a `vert` line stands at its start
    expect(picture('HH:mm', 'M : vert, m, 10:00, 10m\nA : 10m').stones).toEqual([axis[0].x])
  })

  const own = process.env.TZ
  const zone = (name?: string) => {
    if (name === undefined) delete process.env.TZ
    else process.env.TZ = name
  }
  for (const name of ['UTC', 'Asia/Bangkok', 'America/New_York']) test(`a date in another form is the same on every computer: ${name}`, () => {
    zone(name)
    try {
      sameDates()
    } finally {
      zone(own)
    }
  })
  const sameDates = () => {
    const at = Date.UTC(2024, 0, 5)
    const is = (s: string, t: number | undefined) => expect([s, parseDate(s, 'YYYY-MM-DD')]).toEqual([s, t])
    is('2024-01-05 10:30', at + 630 * MIN)
    is('2024-01-05T10:30:15', at + 630 * MIN + 15e3)
    is('2024-01-05 10:30:15.25', at + 630 * MIN + 15250)
    is('2024-01-05 24:00', at + DAY)
    is('2024-01-05 10:75', undefined)
    is('2024-1-5', at)
    is('Jan 5, 2024', at)
    is('5 January 2024 10:30', at + 630 * MIN)
    is('2024/01/05', at)
    is('2024-01-05T10:30:00Z', at + 630 * MIN)
    is('2024-01-05T10:30:00+07:00', at + 210 * MIN)
    is('1/5/24', at)
    is('2024', Date.UTC(2024, 0, 1))
    is('2024-01-05 10:30 EST', at + 930 * MIN)
    is('Fri Jan 05 2024 10:30:00 GMT+0200 (EET)', at + 510 * MIN)
    is('Jan 5, 2024 10:30 GMT+02:00', at + 510 * MIN)
    // (without a year: 2001, as browsers have it)
    for (const s of ['Jan 5', '5 January', '1/5']) is(s, Date.UTC(2001, 0, 5))
    for (const s of ['a1', '15', 'task 1', 'market 2024', 'v1-2024', '2024-13-5', '2024-1-32']) is(s, undefined)
    // the hour that summer time leaves out, in one zone or another
    expect(gantt('YYYY-MM-DD HH:mm', 'a : 2024-03-10 01:30, 2h\nb : 2024-03-31 02:30:00, 1h').map((t) => t.start)).toEqual([Date.UTC(2024, 2, 10, 1, 30), Date.UTC(2024, 2, 31, 2, 30)])
    expect(gantt('YYYY-MM-DD', 'a : 2024-03-09, 3d\nb : 1d').map((t) => (t.end - t.start) / DAY)).toEqual([3, 1])
  }

  // (Safari reads no `Jan 5` and no `05.01.2024`, Chrome does: the copies of a room had two pictures)
  test('a date in another form is not left to the browser', () => {
    const parse = Date.parse
    Date.parse = () => NaN
    try {
      sameDates()
      const day = Date.UTC(2024, 0, 5)
      for (const s of ['05.01.2024', '5.1.24']) expect([s, parseDate(s, 'YYYY-MM-DD')]).toEqual([s, Date.UTC(2024, 4, 1)])
      for (const s of ['2024 Jan 5', '5. January 2024', "5 Jan '24", '5-Jan-2024', 'Fri, 5 Jan 2024', '1-5-2024', '2024.1.5']) expect([s, parseDate(s, 'YYYY-MM-DD')]).toEqual([s, day])
      expect(['1/5/2024 9:05 PM', '2024-01-05 12:00 am'].map((s) => (parseDate(s, 'YYYY-MM-DD')! - day) / MIN)).toEqual([21 * 60 + 5, 0])
      expect(['Jan 2024', '2024-01', '2024/1'].map((s) => parseDate(s, 'YYYY-MM-DD'))).toEqual([1, 2, 3].map(() => Date.UTC(2024, 0, 1)))
      expect(['1/5/49', '1/5/50'].map((s) => new Date(parseDate(s, 'YYYY-MM-DD')!).getUTCFullYear())).toEqual([2049, 1950])
      for (const s of ['5 Jan 6 2024', 'Jan', '32 Jan 2024', '13/1/2024', '1/5/2024 13:00 PM', '1/5/2024 x', '1.5h', '3-4 weeks', 'Jan Feb 5']) expect([s, parseDate(s, 'YYYY-MM-DD')]).toEqual([s, undefined])
    } finally {
      Date.parse = parse
    }
  })

  test('what is left out changes nothing', () => {
    const one = picture('HH:mm', 'a : 09:00, 35m').svg
    expect(picture('HH:mm', 'axisFormat %H:%M\ntickInterval 1second\ntodayMarker stroke-width:5px,stroke:#0f0\na : 09:00, 35m').svg).toBe(one)
  })
})
