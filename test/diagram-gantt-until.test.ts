import { describe, expect, test } from 'bun:test'
import { DiagramError, renderDiagrams } from '../src/core/diagram'
import { parseMermaid } from '../src/core/diagram/mermaid'

/** the tasks of a chart in April 2026: `name first-last` in days of the month, and what stands under the drawing */
const plan = (body: string, head = 'dateFormat YYYY-MM-DD') => {
  const src = `gantt\n${head}\n${body.replace(/@(\d+)/g, (_, d: string) => `2026-04-${d.padStart(2, '0')}`)}`
  const m = parseMermaid(src)
  if (m.t !== 'gantt') throw new Error(m.t)
  const day = (t: number) => (t - Date.UTC(2026, 2, 31)) / 864e5
  return { tasks: m.gantt.sections.flatMap((s) => s.tasks).map((t) => `${t.name} ${day(t.start)}-${day(t.end)}`), note: renderDiagrams('mermaid', src)[0].note }
}

describe('Mermaid Gantt: `until` and `after`', () => {
  test('until several tasks: the earliest of their starts; after several: the latest of their ends', () => {
    const all = 'Roses :roses, @8, 2d\nHerbs :herbs, @11, 2d\n'
    expect(plan(`${all}Water :@2, until roses herbs`)).toEqual({ tasks: ['Roses 8-10', 'Herbs 11-13', 'Water 2-8'], note: undefined })
    expect(plan(`${all}Water :water, @2, until  herbs   roses `).tasks[2]).toBe('Water 2-8')
    expect(plan(`${all}Water :@2, until herbs`).tasks[2]).toBe('Water 2-11')
    expect(plan(`${all}Eat :after herbs roses, 2d`).tasks[2]).toBe('Eat 13-15')
    expect(plan(`${all}Last :last, @20, 1d\nEat :after roses herbs, until last`).tasks[3]).toBe('Eat 13-20')
  })

  test('the tasks named may stand below, in another section, and in a chain', () => {
    expect(plan('Water :@2, until roses herbs\nsection B\nHerbs :herbs, @11, 2d\nsection C\nRoses :roses, @8, 2d').tasks).toEqual(['Water 2-8', 'Herbs 11-13', 'Roses 8-10'])
    expect(plan('First :a, @1, 1d\nAll :until end\nEnd :milestone, end, @25, 0d').tasks).toEqual(['First 1-2', 'All 2-25', 'End 25-25'])
    expect(plan('P :p, after q, until r\nQ :q, @1, 2d\nR :r, @9, 1d\nS :after p, 1d\nT :1d').tasks).toEqual(['P 3-9', 'Q 1-3', 'R 9-10', 'S 9-10', 'T 10-11'])
    expect(plan('X :after late, 2d\nY :2d\nLate :late, @8, 2d').tasks).toEqual(['X 10-12', 'Y 12-14', 'Late 8-10'])
    // of two tasks with one id the later, as in mermaid
    expect(plan('A :a, @1, 2d\nB :a, @10, 2d\nC :after a, 1d').tasks[2]).toBe('C 12-13')
    // a format that is given below the tasks is theirs
    expect(plan('A :a, 05/04/2026, 2d\nB :after a, 1d\ndateFormat DD/MM/YYYY', '').tasks).toEqual(['A 5-7', 'B 7-8'])
  })

  test('a name that is not there is said under the drawing, and the others count', () => {
    expect(plan('X :@1, until nope y\nY :y, @8, 2d')).toEqual({ tasks: ['X 1-8', 'Y 8-10'], note: 'Not drawn: line 3 “until nope”' })
    expect(plan('X :@1, until nope no\nY :y, @8, 2d')).toEqual({ tasks: ['X 1-1', 'Y 8-10'], note: 'Not drawn: line 3 “until nope no”' })
    expect(plan('X :x, @1, 1d\nZ :after nope, 2d')).toEqual({ tasks: ['X 1-2', 'Z 2-4'], note: 'Not drawn: line 4 “after nope”' })
    expect(plan('X :x, @1, 1d\nZ :after nope x, 2d')).toEqual({ tasks: ['X 1-2', 'Z 2-4'], note: 'Not drawn: line 4 “after nope”' })
    expect(plan('X :@1, until nope nope').note).toBe('Not drawn: line 3 “until nope”')
    expect(plan('X :x, @1, until x').note).toBe('Not drawn: line 3 “until x”')
  })

  test('tasks that wait for one another come to an end, and the link that is left out is named', () => {
    // no circle: each goes on until the other starts
    expect(plan('A :a, @1, until b\nB :b, @5, until a')).toEqual({ tasks: ['A 1-5', 'B 5-1'], note: undefined })
    expect(plan('A :a, @1, 1d\nB :b, after c, 2d\nC :c, after b, 2d')).toEqual({ tasks: ['A 1-2', 'B 2-4', 'C 4-6'], note: 'Not drawn: line 4 “after c”' })
    // (the start that B has not is the end of A)
    expect(plan('X :@1, 1d\nA :until b\nB :b, 3d')).toEqual({ tasks: ['X 1-2', 'A 2-2', 'B 2-5'], note: 'Not drawn: line 4 “until b”' })
    expect(plan('X :@1, 1d\nA :a, after a, 2d')).toEqual({ tasks: ['X 1-2', 'A 2-4'], note: 'Not drawn: line 4 “after a”' })
    expect(plan('X :x, @1, 1d\nA :a, after x c, 2d\nB :b, after a, 1d\nC :c, after b, 1d\nD :after c, 1d')).toEqual({
      tasks: ['X 1-2', 'A 2-4', 'B 4-5', 'C 5-6', 'D 6-7'],
      note: 'Not drawn: line 4 “after c”',
    })
    // (the first of the circle in the text, wherever it is entered)
    expect(plan('A :a, after c, 1d\nX :@1, 1d\nB :b, after c, 1d\nC :c, after b, 1d').note).toBe('Not drawn: line 5 “after c”')
    // two circles, one inside what waits for the other
    expect(plan('X :@1, 1d\nA :a, after b, 1d\nB :b, after a, 1d\nC :c, after d a, 1d\nD :d, after c, 1d').note).toBe('Not drawn: line 4 “after b”; Not drawn: line 6 “after d”')
  })

  test('a task that ends before it starts is drawn at its start', () => {
    const { tasks } = plan('A :a, @9, until b\nB :b, @5, 2d')
    expect(tasks).toEqual(['A 9-5', 'B 5-7'])
    const bars = [...renderDiagrams('mermaid', 'gantt\nA :a, 2026-04-09, until b\nB :b, 2026-04-05, 2d')[0].svg.matchAll(/<rect x="[\d.]+" y="[\d.]+" width="([\d.-]+)" height="18"/g)].map((m) => Number(m[1]))
    expect(bars).toEqual([3, 280])
  })

  test('days left out count for a task until another, as in mermaid', () => {
    expect(plan('A :a, @1, until b\nB :b, @8, 3d\nC :after b, 2d', 'excludes weekends').tasks).toEqual(['A 1-10', 'B 8-13', 'C 13-15'])
  })

  test('thousands of tasks, each waiting for those below or for all', () => {
    const n = 3000
    const at = performance.now()
    const chain = Array.from({ length: n }, (_, k) => `t :t${k}, ${k === n - 1 ? '2026-04-01' : `after t${k + 1}`}, 1h`)
    const ring = Array.from({ length: 1000 }, (_, k) => `t :t${k}, after t${(k + 1) % 1000} t${(k + 999) % 1000}, 1h`)
    for (const lines of [chain, ring]) {
      const m = parseMermaid(`gantt\ndateFormat YYYY-MM-DD\n${lines.join('\n')}`)
      if (m.t !== 'gantt') throw new Error(m.t)
      expect(m.gantt.sections[0].tasks.every((t) => t.end === t.start + 3600e3)).toBe(true)
    }
    const all = Array.from({ length: n }, (_, k) => `t :t${k}, after ${Array.from({ length: 20 }, (_, j) => `t${(k + 1 + j * 37) % n}`).join(' ')}, 1h`)
    expect(() => parseMermaid(`gantt\n${all.join('\n')}`)).toThrow('too many tasks that wait for one another')
    expect(performance.now() - at).toBeLessThan(4000)
    expect(() => parseMermaid(`gantt\n${'t :1d\n'.repeat(n + 1)}`)).toThrow(new DiagramError('The Gantt chart is too large to draw (3001 tasks)'))
  })
})
