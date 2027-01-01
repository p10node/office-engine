/** Where a handle and a turn put a shape (#229) */
import { describe, expect, test } from 'bun:test'
import type { Box } from '../src/core/pptx/types'
import { aligned, distributed, alongBox, extentOf, resizeBox, turnBox, type Handle } from '../src/react/pptx/shapes'

/** where the point (`u`, `v`) of the box, -1 to 1 from its centre, is on the slide */
function corner(b: Box, u: number, v: number): [number, number] {
  const r = ((b.rot ?? 0) * Math.PI) / 180
  const x = (u * b.w) / 2
  const y = (v * b.h) / 2
  return [b.x + b.w / 2 + x * Math.cos(r) - y * Math.sin(r), b.y + b.h / 2 + x * Math.sin(r) + y * Math.cos(r)]
}
const near = (a: [number, number], b: [number, number]) => {
  expect(a[0]).toBeCloseTo(b[0], 6)
  expect(a[1]).toBeCloseTo(b[1], 6)
}
const SIGN: Record<Handle, [number, number]> = { nw: [-1, -1], n: [0, -1], ne: [1, -1], e: [1, 0], se: [1, 1], s: [0, 1], sw: [-1, 1], w: [-1, 0] }

describe('a handle (#229)', () => {
  test('moves along the shape’s own axes; the side across stays where it is, also past it', () => {
    for (const rot of [0, 30, 90, 217]) {
      for (const [handle, [u, v]] of Object.entries(SIGN) as [Handle, [number, number]][]) {
        for (const [dx, dy] of [[40, 25], [-500, -400]]) {
          const b: Box = { x: 100, y: 50, w: 200, h: 120, rot }
          const to = resizeBox(b, handle, ...alongBox(rot, dx, dy), false, true)
          // past the other side, the box is flipped and the corner that stayed is on its other side
          const fu = to.flipH ? -u : u
          const fv = to.flipV ? -v : v
          near(corner(to, -fu, -fv), corner(b, -u, -v))
          // the handle has gone with the pointer, as far as it can along the sides it moves
          if (u && v) near(corner(to, fu, fv), [corner(b, u, v)[0] + dx, corner(b, u, v)[1] + dy])
          expect(to.rot).toBe(rot)
          expect(!!to.flipH).toBe(u !== 0 && 200 + u * alongBox(rot, dx, dy)[0] < 0)
          expect(!!to.flipV).toBe(v !== 0 && 120 + v * alongBox(rot, dx, dy)[1] < 0)
        }
      }
    }
  })

  test('a shape turned a quarter gets higher along what is now sideways', () => {
    const b: Box = { x: 100, y: 100, w: 100, h: 300, rot: 90 }
    // (the bottom of the shape is at its left now)
    const to = resizeBox(b, 's', ...alongBox(90, -100, 0), false, true)
    expect(to.h).toBeCloseTo(400)
    expect(to.w).toBe(100)
  })

  test('a corner keeps the proportions when asked, past the other side too', () => {
    const b: Box = { x: 0, y: 0, w: 200, h: 100 }
    expect(resizeBox(b, 'se', 200, 0, true, true)).toMatchObject({ x: 0, y: 0, w: 400, h: 200 })
    const past = resizeBox(b, 'se', -600, 0, true, true)
    expect(past).toMatchObject({ x: -400, y: 0, w: 400, h: 200, flipH: true })
    expect(past.flipV).toBeUndefined()
    // (of a side there are none to keep)
    expect(resizeBox(b, 'e', 100, 40, true, true)).toMatchObject({ w: 300, h: 100 })
  })

  test('a graphic frame has no flips: it stops short of the other side', () => {
    expect(resizeBox({ x: 0, y: 0, w: 200, h: 100 }, 'e', -500, 0, false, false)).toMatchObject({ x: 0, w: 4, h: 100 })
  })

  test('a turn is in whole degrees, or in steps', () => {
    const b: Box = { x: 0, y: 0, w: 10, h: 10, rot: 350 }
    expect(turnBox(b, 22.4).rot).toBe(12)
    expect(turnBox(b, 22.4, 15).rot).toBe(15)
    expect(turnBox(b, -351, 1).rot).toBe(359)
  })
})

test('the end of a level line pulled straight stays level, an upright one upright (#1744)', () => {
  const level = { x: 100, y: 200, w: 100, h: 0 }, upright = { x: 100, y: 200, w: 0, h: 100 }
  expect(resizeBox(level, 'se', 50, 0, false, true)).toEqual({ x: 100, y: 200, w: 150, h: 0 })
  expect(resizeBox(level, 'nw', 50, 0, false, true)).toEqual({ x: 150, y: 200, w: 50, h: 0 })
  expect(resizeBox(level, 'se', -150, 0, false, true)).toEqual({ x: 50, y: 200, w: 50, h: 0, flipH: true })
  expect(resizeBox(upright, 'se', 0, 50, false, true)).toEqual({ x: 100, y: 200, w: 0, h: 150 })
  // with Shift it is held so; without, it goes where it is pulled
  expect(resizeBox(level, 'se', 50, 3, true, true)).toEqual({ x: 100, y: 200, w: 150, h: 0 })
  expect(resizeBox(upright, 'ne', 3, -50, true, true)).toEqual({ x: 100, y: 150, w: 0, h: 150 })
  expect(resizeBox(level, 'se', 50, 3, false, true)).toEqual({ x: 100, y: 200, w: 150, h: 3 })
  // (turned: its other end stays where it is)
  const turned = resizeBox({ ...level, rot: 90 }, 'se', ...alongBox(90, 0, 50), false, true)
  expect([turned.w, turned.h, turned.x + turned.w / 2, turned.y - turned.w / 2]).toEqual([150, 0, 150, 150])
})

describe('align and distribute (#383)', () => {
  const slide = { x: 0, y: 0, w: 1000, h: 500 }
  const a = { x: 10, y: 10, w: 100, h: 50 }
  // turned by a quarter: it is seen 20 wide and 80 high, from x 230 to 250
  const b = { x: 200, y: 100, w: 80, h: 20, rot: 90 }
  const c = { x: 600, y: 300, w: 100, h: 100 }

  test('several line up with one another by what is seen of each, one alone with the slide', () => {
    expect(aligned([a, b, c], 'left', slide).map((x) => x.x)).toEqual([10, -20, 10])
    expect(aligned([a, b, c], 'bottom', slide).map((x) => x.y)).toEqual([350, 350, 300])
    expect(aligned([b], 'right', slide)[0].x).toBe(950)
  })

  test('the gaps between them come out equal, the outermost stay; fewer than three stay as they are', () => {
    const out = distributed([c, a, b], 'x')
    expect([out[0].x, out[1].x]).toEqual([600, 10])
    // (from 110 to 600, less the 20 that b takes: 235 on either side of it)
    expect(out[2].x + 30).toBe(345)
    expect(distributed([a, c], 'x')).toEqual([a, c])
  })

  test('they are in the order of their centers: a long shape over small ones is between them (#1742)', () => {
    // (as PowerPoint puts them: the bar and the box in the middle move, by equal overlaps)
    const [bar, one, two, three] = [[60, 800], [100, 60], [200, 60], [700, 60]].map(([x, w]) => ({ x, y: 0, w, h: 60 }))
    expect(distributed([bar, one, two, three], 'x').map((b) => Math.round(b.x * 100) / 100)).toEqual([6.67, 100, 53.33, 700])
    const turn = (b: Box): Box => ({ x: b.y, y: b.x, w: b.h, h: b.w })
    expect(distributed([bar, one, two, three].map(turn), 'y').map((b) => Math.round(b.y * 100) / 100)).toEqual([6.67, 100, 53.33, 700])
  })

  test('at random: the outermost by their centers stay, the others keep their order and have the same gap', () => {
    let seed = 1742
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let k = 0; k < 500; k++) {
      const side = k % 2 ? 'y' : 'x', size = k % 2 ? 'h' : 'w'
      const all: Box[] = Array.from({ length: 3 + rnd(6) }, () => ({ x: rnd(900), y: rnd(500), w: rnd(3) ? rnd(100) : rnd(900), h: rnd(3) ? rnd(100) : rnd(500), ...(rnd(4) ? {} : { rot: rnd(360) }) }))
      const seen = all.map(extentOf)
      const mid = seen.map((e) => e[side] + e[size] / 2)
      const order = mid.map((_, i) => i).sort((i, j) => mid[i] - mid[j])
      const out = distributed(all, side).map(extentOf)
      for (const i of [order[0], order.at(-1)!]) expect(out[i][side]).toBeCloseTo(seen[i][side], 6)
      const gaps = order.slice(1).map((i, n) => out[i][side] - out[order[n]][side] - out[order[n]][size])
      for (const g of gaps) expect(g).toBeCloseTo(gaps[0], 6)
    }
  })
})
