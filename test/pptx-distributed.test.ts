/** Distributed text of a slide in a PDF (`algn="dist"`): every line fills the width, with the same space between its letters (#1748) */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import { layoutParagraphs, type ParaSpec } from '../src/core/draw/text'
import type { DrawItem } from '../src/core/draw/types'
import { testFont } from './font-builder'

// every letter is 10 px wide, a space 5
const fonts = new FontBook([{ family: 'Test Em', src: testFont({ family: 'Test Em', advance: 1000, space: 500 }) }])
const style = { font: 'Test Em', size: 10, color: { r: 0, g: 0, b: 0, a: 1 } }
const para = (texts: string[], more: Partial<ParaSpec> = {}): ParaSpec => ({ runs: texts.map((text) => (text === '\n' ? { text: '', br: true, style } : { text, style })), align: 'justify', distribute: 'letters', marL: 0, indent: 0, before: 0, after: 0, emptySize: 10, ...more })
/** each line's letters with where they stand */
async function lines(p: ParaSpec, width = 100, wrap = true): Promise<[string, number][][]> {
  const { items } = await layoutParagraphs(fonts, [p], width, { wrap })
  const rows = new Map<number, [string, number][]>()
  for (const i of items as DrawItem[]) {
    if (i.t !== 'text') continue
    let x = i.x
    const row = rows.get(i.y) ?? rows.set(i.y, []).get(i.y)!
    i.advances.forEach((a, k) => {
      const c = i.text[i.clusters![k]]
      if (c.trim()) row.push([c, Math.round(x * 100) / 100])
      x += a
    })
  }
  return [...rows.values()]
}

describe('in a PDF', () => {
  test('one line and the last line fill the width, letter by letter', async () => {
    // (45 px of letters and space, 55 left for the four gaps)
    expect(await lines(para(['ab cd']))).toEqual([[['a', 0], ['b', 23.75], ['c', 66.25], ['d', 90]]])
    const two = await lines(para(['abc def ghijk lm']))
    expect(two.length).toBe(2)
    for (const row of two) {
      expect(row[0][1]).toBe(0)
      expect(row.at(-1)![1]).toBeCloseTo(90, 1)
    }
  })

  test('over formats, before a break, with an indent, and beside a tab', async () => {
    const formats = await lines(para(['a', 'b c', 'd']))
    expect(formats).toEqual(await lines(para(['ab cd'])))
    const [broken, after] = await lines(para(['ab', '\n', 'cd']))
    expect(broken).toEqual([['a', 0], ['b', 90]])
    expect(after).toEqual([['c', 0], ['d', 90]])
    expect(await lines(para(['abc'], { marL: 20, indent: 0 }))).toEqual([[['a', 20], ['b', 55], ['c', 90]]])
    const [tab] = await lines(para(['a\tbc'], { tabs: [{ pos: 40, a: 'left' }] as ParaSpec['tabs'] }))
    expect(tab).toEqual([['a', 0], ['b', 40], ['c', 90]])
  })

  test('one letter stays at the start, and lines without room are as they were', async () => {
    expect(await lines(para(['a']))).toEqual([[['a', 0]]])
    expect(await lines(para(['abcdefghijkl']), 60, false)).toEqual(await lines({ ...para(['abcdefghijkl']), align: 'left', distribute: undefined }, 60, false))
  })

  test('at random: from the first letter to the last, the same space between all', async () => {
    let seed = 5
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let i = 0; i < Number(process.env.OE_ROUNDS ?? 100); i++) {
      const texts = Array.from({ length: 1 + rnd(4) }, () => Array.from({ length: 1 + rnd(4) }, () => 'abcdefgh'.slice(rnd(4), 5 + rnd(4))).join(' ') + ' '.repeat(rnd(2)))
      const width = 90 + rnd(200)
      const [marL, marR] = [rnd(20), rnd(10)]
      const same = para(texts, { marL, marR, indent: 0 })
      const [spread, plain] = [await lines(same, width), await lines({ ...same, align: 'left', distribute: undefined }, width)]
      expect(spread.map((l) => l.map(([c]) => c).join(''))).toEqual(plain.map((l) => l.map(([c]) => c).join('')))
      spread.forEach((l, k) => {
        if (l.length < 2) return
        expect(l[0][1]).toBeCloseTo(marL, 1)
        expect(l.at(-1)![1] + 10).toBeCloseTo(width - marR, 0)
        // (each letter is moved by one more gap, a space between two by two)
        const moved = l.map(([, x], j) => x - plain[k][j][1])
        const gap = Math.min(...moved.slice(1).map((m, j) => m - moved[j]))
        for (let j = 1; j < l.length; j++) {
          const n = (moved[j] - moved[j - 1]) / (gap || 1)
          if (gap > 0.2) expect(Math.abs(n - Math.round(n))).toBeLessThan(0.1)
        }
      })
    }
  })

  test('justified text and that of a sheet (between its words) stay', async () => {
    expect(await lines(para(['ab cd'], { distribute: undefined }))).toEqual([[['a', 0], ['b', 10], ['c', 25], ['d', 35]]])
    expect(await lines(para(['ab cd'], { distribute: true }))).toEqual([[['a', 0], ['b', 10], ['c', 80], ['d', 90]]])
  })
})
