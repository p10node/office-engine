/** The empty places of a sheet that are painted together (#1598) */
import { expect, test } from 'bun:test'
import { PlaceBlocks } from '../src/react/xlsx/blocks'

/** the blocks of a drawing of the places: `x` for those that count, each row with its number and the columns shown */
const blocks = (drawing: string[], rows = drawing.map((_, r) => r), cols = [...drawing[0]].map((_, c) => c)) => {
  const b = new PlaceBlocks()
  drawing.forEach((line, i) => {
    cols.forEach((c, k) => b.place(rows[i], c, line[k] === 'x'))
    b.endRow()
  })
  return b.all.map((m) => `${m.r0}:${m.c0}-${m.r1}:${m.c1}`)
}

test('places side by side are one block, down as far as the rows have the same ones', () => {
  expect(blocks(['xxx', 'xxx', 'xxx'])).toEqual(['0:0-2:2'])
  expect(blocks(['.xx', '.xx', 'xxx'])).toEqual(['0:1-1:2', '2:0-2:2'])
  expect(blocks(['x.x', 'x.x', '...', 'x.x'])).toEqual(['0:0-1:0', '0:2-1:2', '3:0-3:0', '3:2-3:2'])
  expect(blocks(['...'])).toEqual([])
  // hidden rows and columns have no size: a block goes over them
  expect(blocks(['xx', 'xx'], [3, 9], [1, 6])).toEqual(['3:1-9:6'])
})

test('random drawings: every place that counts is in one block, no other is in any', () => {
  let seed = 7
  const chance = () => (seed = (seed * 48271) % 2147483647) / 2147483647
  for (let n = 0; n < 200; n++) {
    const [h, w] = [1 + Math.floor(chance() * 8), 1 + Math.floor(chance() * 8)]
    const drawing = Array.from({ length: h }, () => Array.from({ length: w }, () => (chance() < 0.7 ? 'x' : '.')).join(''))
    const seen = drawing.map((l) => [...l].map(() => 0))
    for (const b of blocks(drawing)) {
      const [r0, c0, r1, c1] = b.match(/\d+/g)!.map(Number)
      for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) seen[r][c]++
    }
    expect(seen.map((l) => l.map((k) => (k === 1 ? 'x' : k ? '!' : '.')).join(''))).toEqual(drawing)
  }
})
