import { describe, expect, test } from 'bun:test'
import { needsRev } from '../src/collab/protocol'
import { renderDiagrams } from '../src/core/diagram'
import { parseDate, parseMermaid } from '../src/core/diagram/mermaid'

const iso = (fmt: string, s: string) => {
  const at = parseDate(s, fmt)
  return at === undefined ? undefined : new Date(at).toISOString().slice(0, 19)
}

/** the tasks of a chart as `name from-to` in hours, and what stands under the drawing */
const chart = (fmt: string, body: string) => {
  const src = `gantt\ndateFormat ${fmt}\n${body}`
  const m = parseMermaid(src)
  if (m.t !== 'gantt') throw new Error(m.t)
  return { tasks: m.gantt.sections.flatMap((s) => s.tasks).map((t) => `${t.name} ${t.start / 36e5}-${t.end / 36e5}`), note: renderDiagrams('mermaid', src)[0].note }
}

describe('Mermaid Gantt: the forms of a date', () => {
  test('times of twelve hours with AM and PM', () => {
    const all = ['12:00 AM', '01:05 AM', '11:59 AM', '12:00 PM', '02:30 PM'].map((s) => iso('hh:mm A', s)?.slice(11, 16))
    expect(all).toEqual(['00:00', '01:05', '11:59', '12:00', '14:30'])
    expect([iso('h:mm a', '2:30 pm'), iso('hA', '9PM'), iso('hh:mm A', '2:30 pm')].map((s) => s?.slice(11, 16))).toEqual(['14:30', '21:00', '14:30'])
    expect([iso('hh:mm A', '14:30'), iso('hh:mm A', '14:30 PM'), iso('hh:mm A', '00:30 AM')]).toEqual([undefined, undefined, undefined])
    // (by an hour of 24 as well: it is of the half of the day that is said)
    expect(['02:30 PM', '14:30 PM', '12:30 AM', '09:30 AM'].map((s) => iso('HH:mm A', s)?.slice(11, 16))).toEqual(['14:30', '14:30', '00:30', '09:30'])
    expect(iso('YYYY-MM-DD HH:mm A', '2024-01-05 02:30 PM')).toBe('2024-01-05T14:30:00')
  })

  test('without AM and PM an hour is the one written', () => {
    expect(['12:00', '12:15', '01:15', '11:59'].map((s) => iso('hh:mm', s)?.slice(11, 16))).toEqual(['12:00', '12:15', '01:15', '11:59'])
    expect(['12:00', '00:30', '14:30'].map((t) => iso('YYYY-MM-DD hh:mm', `2024-01-05 ${t}`))).toEqual(['2024-01-05T12:00:00', '2024-01-05T00:30:00', '2024-01-05T14:30:00'])
    expect(chart('YYYY-MM-DD hh:mm', 'Lunch :b, 2024-01-05 12:00, 1h').tasks).toEqual([`Lunch ${Date.UTC(2024, 0, 5, 12) / 36e5}-${Date.UTC(2024, 0, 5, 13) / 36e5}`])
  })

  test('minutes, seconds and parts of a second with fewer digits', () => {
    expect([iso('H:m', '7:5'), iso('m:s', '3:7'), iso('s', '5')].map((s) => s?.slice(11))).toEqual(['07:05:00', '00:03:07', '00:00:05'])
    expect([parseDate('1.5', 's.S'), parseDate('1.05', 's.SS'), parseDate('1.005', 's.SSS')]).toEqual([1500, 1050, 1005])
    // (a time past the end of a day goes on into the next)
    expect(iso('HH:mm', '24:00')).toBe('1970-01-02T00:00:00')
  })

  test('the day with its ending, the day of the year, the quarter, the name of the weekday and letters in brackets', () => {
    const days = [['Do MMMM YYYY', '5th January 2024'], ['MMM Do YYYY', 'Feb 1st 2024'], ['YYYY-DDDD', '2024-060'], ['DDD YYYY', '366 2024'], ['YYYY-[Q]Q', '2024-Q2'], ['YYYY-MM-DD dddd', '2024-01-05 Friday'], ['DD [of] MMMM YYYY', '05 of May 2024']]
    expect(days.map(([fmt, s]) => iso(fmt, s)?.slice(0, 10))).toEqual(['2024-01-05', '2024-02-01', '2024-02-29', '2024-12-31', '2024-04-01', '2024-01-05', '2024-05-05'])
    expect(iso('Do MMMM YYYY', '5th Smarch 2024')).toBeUndefined()
    // (signs in the brackets are those signs)
    expect([iso('YYYY [(]MM[).]', '2024 (05).')?.slice(0, 10), iso('[a.]YYYY', 'ab2024')]).toEqual(['2024-05-01', undefined])
    // a month by its name without a year is in the year such a date has in any other form
    expect([iso('MMM D', 'Jan 5'), iso('Do MMMM', '5th January'), iso('DD/MM', '05/01')].map((s) => s?.slice(0, 10))).toEqual(['2001-01-05', '2001-01-05', '1970-01-05'])
  })

  test('a form of hundreds of tokens takes no time', () => {
    const t0 = performance.now()
    for (const n of [20, 400]) for (const [fmt, s] of [['MMMM', 'may'], ['HD', '111'], ['dddd', 'sunday'], ['hDm', '11111']]) expect(iso(fmt.repeat(n), `${s.repeat(n)}?`)).toBeUndefined()
    expect(performance.now() - t0).toBeLessThan(1000)
  })

  test('a year before 100 is that year', () => {
    expect([iso('YYYY-MM-DD', '0050-01-02'), iso('DD/MM/YYYY', '0079-08-24'), iso('YY-MM-DD', '50-01-02')].map((s) => s?.slice(0, 10))).toEqual(['0050-01-02', '0079-08-24', '2050-01-02'])
  })

  test('a chart with such times has its tasks at them, and an axis of times', () => {
    const { tasks, note } = chart('hh:mm A', 'Walk :a, 09:00 AM, 30m\nLunch :b, 01:00 PM, 1h\nTea :03:30 PM, 04:00 PM')
    expect(tasks).toEqual(['Walk 9-9.5', 'Lunch 13-14', 'Tea 15.5-16'])
    expect(note).toBeUndefined()
  })
})

describe('Mermaid Gantt: a start or an end that cannot be read', () => {
  test('is said under the drawing, and the task stands without it', () => {
    expect(chart('HH:mm', 'A :a, 01:00, 1h\nB :b, 5 oclock, 1h\nC :c, 06:00, 2 hours')).toEqual({ tasks: ['A 1-2', 'B 2-3', 'C 6-30'], note: 'Not drawn: line 4 “5 oclock”; Not drawn: line 5 “2 hours”' })
    expect(chart('HH:mm', 'A :a, 01:00, 1h\nB :9 am, 1h')).toEqual({ tasks: ['A 1-2', 'B 2-3'], note: 'Not drawn: line 4 “9 am”' })
    // one that begins with a letter: no id where there is one, nor of several words
    expect(chart('HH:mm', 'A :a, 01:00, 1h\nC :c, half past two, 1h\nD :after c, 1h')).toEqual({ tasks: ['A 1-2', 'C 2-3', 'D 3-4'], note: 'Not drawn: line 4 “half past two”' })
    expect(chart('HH:mm', 'A :a, 01:00, 1h\nC :c, soon, 1h\nD :after c, 1h')).toEqual({ tasks: ['A 1-2', 'C 2-3', 'D 3-4'], note: 'Not drawn: line 4 “soon”' })
    expect(chart('YYYY-MM-DD', 'A :January 5ht 2024, 3d').note).toBe('Not drawn: line 3 “January 5ht 2024”')
  })

  test('an id, a length, a dependency and a task without an end are none', () => {
    expect(chart('HH:mm', 'A :a, 01:00, 1h\nB :next, 1h\nC :after a, 1h\nD :done, d, after a, until e\nE :milestone, e, 05:00, 0d\nF :1h').note).toBeUndefined()
  })

  test('a chart that was drawn and is too large with its dates read is known to rooms (`DRAWN_REV`)', () => {
    expect(() => parseMermaid('gantt\ndateFormat DD/MM/YYYY\nexcludes weekends\nA :a, 05/01/0024, 05/01/2024')).toThrow('too large')
    expect(needsRev({ imported: 'mermaid', kind: 'docx' })).toBeGreaterThanOrEqual(165)
  })
})
