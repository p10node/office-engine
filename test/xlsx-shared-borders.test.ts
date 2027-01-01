/** A border set or cleared on the outer edge of a range: the cell on the other side of that edge follows (#1278) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { edgeBorder, facingBorder, lineOf, type Side } from '../src/core/xlsx/borders'
import { defaultStyle } from '../src/core/xlsx/structure'
import type { CellFormat, FmtPatch, Merge, Range } from '../src/core/xlsx/types'
import { getEntry } from '../src/core/xlsx/editor'
import type { XlsxWorkbook } from '../src/core/xlsx/workbook'
import { Rng } from './collab-fuzz-lib'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const area = (text: string): Range => {
  const [a, b] = text.split(':')
  const [x, y] = [at(a), at(b ?? a)]
  return { r0: x.r, c0: x.c, r1: y.r, c1: y.c }
}
const LIST = rows(Array.from({ length: 6 }, (_, r) => Array.from({ length: 4 }, (_, c) => r * 10 + c)))
const open = async (sheet: { tail?: string; head?: string; rows?: string } = {}) => openBook(await book({ sheets: [{ name: 'S', rows: LIST, ...sheet }] }))
const format = (o: Opened, range: string | Range, patch: FmtPatch) => o.engine.call('xlsx.format', [0, typeof range === 'string' ? area(range) : range, patch] as never)
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])

/** the sides of the cells in the saved file: `B4 lrt` (left, right, top; a side that is not a thin black line with what it is) */
async function sides(o: Opened, ...cells: string[]) {
  const saved = await o.save()
  const [sheet, styles] = [await saved.text('xl/worksheets/sheet1.xml'), await saved.text('xl/styles.xml')]
  const borders = [...styles.matchAll(/<border\b[^>]*?(?:\/>|>.*?<\/border>)/g)].map((m) =>
    ['left', 'right', 'top', 'bottom'].map((k) => {
      const [, style, rest] = new RegExp(`<${k} style="(\\w+)"(?:/>|>(.*?)</${k}>)`).exec(m[0]) ?? []
      const color = /rgb="FF(\w+)"/.exec(rest ?? '')?.[1]
      return !style ? '' : style === 'thin' && color === '000000' ? k[0] : `(${k[0]} ${style} ${color})`
    }).join(''))
  const xfs = [.../<cellXfs.*<\/cellXfs>/.exec(styles)![0].matchAll(/<xf\b[^>]*?borderId="(\d+)"/g)].map((m) => borders[Number(m[1])])
  return cells.map((c) => `${c} ${xfs[Number(new RegExp(`<c r="${c}"[^>]* s="(\\d+)"`).exec(sheet)?.[1] ?? 0)]}`.trim())
}

describe('the edge two cells share', () => {
  test('clearing the borders of one cell takes the lines around it, and no other', async () => {
    const o = await open()
    await format(o, 'A1:D6', { border: 'all' })
    await format(o, 'C4', { border: 'none' })
    const cleared = ['C4', 'B4 ltb', 'D4 rtb', 'C3 lrt', 'C5 lrb', 'B3 lrtb', 'D5 lrtb']
    const names = ['C4', 'B4', 'D4', 'C3', 'C5', 'B3', 'D5']
    expect(await sides(o, ...names)).toEqual(cleared)
    // one step of undo
    await undo(o)
    expect(await sides(o, ...names)).toEqual(names.map((c) => `${c} lrtb`))
    await o.engine.call('xlsx.redo', [])
    expect(await sides(o, ...names)).toEqual(cleared)
  })

  test('Format cells: None, a red outline, a double line beside a thin one', async () => {
    const o = await open()
    await format(o, 'A1:D6', { border: 'all' })
    await format(o, 'C4', { lines: { top: null, bottom: null, left: null, right: null } })
    expect(await sides(o, 'B4', 'C5')).toEqual(['B4 ltb', 'C5 lrb'])
    const red = { style: 'thin', color: '#ff0000' } as const
    await format(o, 'B2', { lines: { top: red, bottom: red, left: red, right: red } })
    expect(await sides(o, 'B1', 'A2', 'C2', 'B3')).toEqual(['B1 lrt(b thin FF0000)', 'A2 l(r thin FF0000)tb', 'C2 (l thin FF0000)rtb', 'B3 lr(t thin FF0000)b'])
    // (E3 has none to the left of it: what D3 has on that edge is the double line now)
    await format(o, 'E3', { border: 'left', borderStyle: 'double', borderColor: '#0000FF' })
    expect(await sides(o, 'E3', 'D3')).toEqual(['E3 (l double 0000FF)', 'D3 l(r double 0000FF)tb'])
    await undo(o)
    expect(await sides(o, 'E3', 'D3')).toEqual(['E3', 'D3 lrtb'])
  })

  test('only the edges that are set: lines inside and one side leave the others', async () => {
    const o = await open()
    await format(o, 'A1:D6', { border: 'all' })
    await format(o, 'B2:C3', { lines: { insideH: null, insideV: null } })
    expect(await sides(o, 'A2', 'B1', 'D3', 'B4')).toEqual(['A2 lrtb', 'B1 lrtb', 'D3 lrtb', 'B4 lrtb'])
    await format(o, 'B2:C3', { lines: { top: null } })
    expect(await sides(o, 'A2', 'B1', 'C1', 'D1', 'D2', 'B4')).toEqual(['A2 lrtb', 'B1 lrt', 'C1 lrt', 'D1 lrtb', 'D2 lrtb', 'B4 lrtb'])
    // a cell without a line there is left as it is, and none is made
    const s = (await o.engine.call('xlsx.format', [0, area('F9'), { border: 'outer' }] as never)) as { rows?: unknown }
    expect(s.rows).toBeUndefined()
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).not.toMatch(/r="(E9|G9|F8|F10)"/)
    // the format they have beside it stays
    await format(o, 'D6', { b: true, fill: '#FFFF00' })
    await format(o, 'D5', { border: 'none' })
    expect(((await o.engine.call('xlsx.formatOf', [0, area('D6')] as never)) as CellFormat)).toMatchObject({ b: true, fill: '#ffff00', lines: { top: null, left: { style: 'thin' } } })
  })

  test('whole columns and rows: the format of those beside them, and their cells', async () => {
    const o = await open()
    await format(o, { r0: 0, c0: 0, r1: 1048575, c1: 3 }, { border: 'all' })
    await format(o, { r0: 0, c0: 1, r1: 1048575, c1: 1 }, { border: 'none' })
    expect(await sides(o, 'A3', 'B3', 'C3', 'D3')).toEqual(['A3 ltb', 'B3', 'C3 rtb', 'D3 lrtb'])
    // (an empty cell far down shows its column's)
    expect(await o.engine.call('xlsx.formatOf', [0, area('C900')] as never)).toMatchObject({ lines: { left: null, right: { style: 'thin' } } })
    await undo(o)
    expect(await o.engine.call('xlsx.formatOf', [0, area('C900')] as never)).toMatchObject({ lines: { left: { style: 'thin' } } })
    await format(o, { r0: 2, c0: 0, r1: 2, c1: 16383 }, { border: 'none' })
    expect(await sides(o, 'A2', 'A3', 'A4', 'D2')).toEqual(['A2 lrt', 'A3', 'A4 lrb', 'D2 lrt'])
    await format(o, { r0: 8, c0: 0, r1: 9, c1: 16383 }, { border: 'all' })
    await format(o, { r0: 9, c0: 0, r1: 9, c1: 16383 }, { border: 'none' })
    expect(await o.engine.call('xlsx.formatOf', [0, area('G9')] as never)).toMatchObject({ lines: { bottom: null, top: { style: 'thin' } } })
  })

  test('rows a filter hides beside the range keep their lines, and a protected sheet its protection', async () => {
    const o = await open({ head: '', rows: LIST.replace('<row r="4"', '<row r="4" hidden="1"'), tail: '<autoFilter ref="A1:D6"><filterColumn colId="0"><filters><filter val="0"/></filters></filterColumn></autoFilter>' })
    await format(o, { r0: 0, c0: 0, r1: 1048575, c1: 3 }, { border: 'all' })
    await format(o, 'B3', { border: 'none' })
    const got = await sides(o, 'B2', 'A3')
    expect(got).toEqual(['B2 lrt', 'A3 ltb'])
    const p = await open({ tail: '<sheetProtection sheet="1" formatCells="0"/>' })
    await format(p, 'A1:D6', { border: 'all' })
    await format(p, 'C4', { border: 'none' })
    expect(await sides(p, 'B4')).toEqual(['B4 ltb'])
    expect(await p.set(0, 'B4', '1').then(() => 'taken', (e: Error) => e.message)).toContain('locked')
  })

  test('a room: the same for all, and Undo leaves what somebody gave the cell beside it since', async () => {
    const hub = new CollabHub()
    const src = await book({ sheets: [{ name: 'S', rows: LIST }] })
    const people = await Promise.all(['Ann', 'Ben'].map(async (name) => {
      const client = await DocumentClient.open(src, { worker: false })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
    }))
    const settled = async () => {
      for (let i = 0, still = 0; still < 5; i++) {
        if (i > 1000) throw new Error('the room did not settle')
        await new Promise((r) => setTimeout(r, 3))
        still = people.every((x) => x.collab.status === 'live' && x.collab.pending === 0) && people[0].collab.session.rev === people[1].collab.session.rev ? still + 1 : 0
      }
      const [a, b] = await Promise.all(people.map((p) => p.client.direct('collab.digest')))
      expect(a).toBe(b)
    }
    const [ann, ben] = people.map((p) => p.client)
    const looks = async (cell: string) => {
      const [a, b] = await Promise.all([ann, ben].map(async (c) => { const f = await c.call('xlsx.formatOf', 0, area(cell)); return [f.fill, f.lines?.left?.style, f.lines?.right?.style, f.lines?.bottom?.style] }))
      expect(a).toEqual(b)
      return a
    }
    await settled()
    await ann.call('xlsx.format', 0, area('A1:D6'), { border: 'all' })
    await settled()
    // both at once: the borders of C4 go, and the cells beside it are cleared of their formats, or filled
    await Promise.all([ann.call('xlsx.format', 0, area('C4'), { border: 'none' }), ben.call('xlsx.format', 0, area('B4'), { clear: true }), ben.call('xlsx.format', 0, area('C3'), { fill: '#ffff00' })])
    await settled()
    await ben.call('xlsx.format', 0, area('D4'), { fill: '#ffff00' })
    await settled()
    expect(await looks('D4')).toEqual(['#ffff00', undefined, 'thin', 'thin'])
    await ann.call('xlsx.undo')
    await settled()
    expect(await looks('D4')).toEqual(['#ffff00', 'thin', 'thin', 'thin'])
    expect(await looks('C3')).toEqual(['#ffff00', 'thin', 'thin', 'thin'])
    for (const p of people) p.collab.close()
  })

  const wb = (o: Opened) => (o.engine as unknown as { xlsx: XlsxWorkbook }).xlsx
  const SIDES: Side[] = ['borderTop', 'borderBottom', 'borderLeft', 'borderRight']
  const N = 9
  /** what is drawn on each edge of the cells A1:I9: `r,c,h` above the cell, `r,c,v` left of it */
  function drawn(o: Opened) {
    const book = wb(o)
    const d = book.sheetsData.get(0)!
    const merged = (r: number, c: number) => d.merges.find((m) => m.r0 <= r && r <= m.r1 && m.c0 <= c && c <= m.c1)
    const own = (r: number, c: number, side: Side) => {
      const e = getEntry(d, r, c)
      return lineOf(book.styles.xfs[e ? e[2] : defaultStyle(d, r, d.colInfo.find((ci) => ci.min <= c && c <= ci.max)?.x?.style)]?.css, side)
    }
    const held = (r: number, c: number) => !!getEntry(d, r, c)
    const out: Record<string, string> = {}
    for (let r = 0; r <= N; r++)
      for (let c = 0; c <= N; c++) {
        const m = merged(r, c)
        for (const [k, pr, pc, before, after] of [['h', r - 1, c, SIDES[1], SIDES[0]], ['v', r, c - 1, SIDES[3], SIDES[2]]] as const) {
          if (pr < 0 || pc < 0 || (k === 'h' ? c : r) === N || (m && merged(pr, pc) === m)) continue
          const [i, j] = k === 'h' ? [pr, r] : [pc, c]
          const b = edgeBorder(facingBorder(pr, pc, before, j, merged(pr, pc), own, held), facingBorder(r, c, after, i, m, own, held))
          if (b) out[`${r},${c},${k}`] = `${b.w} ${b.style} ${b.color.toLowerCase()}`
        }
      }
    return out
  }
  const FULL = rows(Array.from({ length: N + 1 }, () => Array.from({ length: N + 1 }, () => 1)))
  const ROUNDS = Number(process.env.OE_ROUNDS ?? 1)
  const LINES = { thin: '1 solid', medium: '2 solid', thick: '3 solid', double: '3 double', dashed: '1 dashed' } as const

  /** a random border command, and what it makes of the edges */
  function command(g: Rng, edges: Record<string, string>, merges: Merge[], full: boolean): { range: Range; patch: FmtPatch } {
    const pickRange = (): Range => {
      const [r0, c0] = [g.int(N - 1), g.int(N - 1)]
      const x = { r0, c0, r1: Math.min(N - 2, r0 + g.int(4)), c1: Math.min(N - 2, c0 + g.int(4)) }
      if (g.chance(0.12)) Object.assign(x, { r0: 0, r1: 1048575 })
      else if (g.chance(0.12)) Object.assign(x, { c0: 0, c1: 16383 })
      // (as a selection: merged cells whole)
      for (let again = true; again; ) {
        again = false
        for (const m of merges)
          if (m.r0 <= x.r1 && m.r1 >= x.r0 && m.c0 <= x.c1 && m.c1 >= x.c0 && (m.r0 < x.r0 || m.r1 > x.r1 || m.c0 < x.c0 || m.c1 > x.c1)) {
            Object.assign(x, { r0: Math.min(x.r0, m.r0), r1: Math.max(x.r1, m.r1), c0: Math.min(x.c0, m.c0), c1: Math.max(x.c1, m.c1) })
            again = true
          }
      }
      return x
    }
    const R = pickRange()
    const style = g.pick(Object.keys(LINES) as (keyof typeof LINES)[])
    const color = g.pick(['#ff0000', '#0000ff', '#00aa00'])
    const text = `${LINES[style]} ${color}`
    const set: Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV', string | null>> = {}
    let patch: FmtPatch
    // (of whole rows and columns the places without a cell take the lines every one of them gets)
    const whole = R.r1 > N || R.c1 > N
    // (lines inside are given to the first cell of a merged one too, which shows them on its own edge: not tried here)
    const meets = merges.some((m) => m.r0 <= R.r1 && m.r1 >= R.r0 && m.c0 <= R.c1 && m.c1 >= R.c0)
    if (g.chance(0.4) && (!whole || full)) {
      const lines: NonNullable<FmtPatch['lines']> = {}
      for (const k of ['top', 'bottom', 'left', 'right', 'insideH', 'insideV'] as const)
        if (g.chance(0.5) && !(meets && k.startsWith('inside'))) {
          const on = g.chance(0.5)
          lines[k] = on ? { style, color } : null
          set[k] = on ? text : null
        }
      patch = { lines }
    } else {
      const border = whole && !full ? g.pick(['all', 'none'] as const) : g.pick(meets ? (['all', 'outer', 'none', 'top', 'bottom', 'left', 'right'] as const) : (['all', 'outer', 'inner', 'none', 'top', 'bottom', 'left', 'right'] as const))
      patch = { border, borderStyle: style as FmtPatch['borderStyle'], borderColor: color }
      const v = border === 'none' ? null : text
      for (const k of ['top', 'bottom', 'left', 'right'] as const) if (border === 'all' || border === 'none' || border === 'outer' || border === k) set[k] = v
      if (border === 'all' || border === 'none' || border === 'inner') set.insideH = set.insideV = v
    }
    const put = (key: string, v: string | null | undefined) => {
      if (v === null) delete edges[key]
      else if (v !== undefined) edges[key] = v
    }
    const inside = (r: number, c: number, r2: number, c2: number) => merges.some((m) => [[r, c], [r2, c2]].every(([a, b]) => m.r0 <= a && a <= m.r1 && m.c0 <= b && b <= m.c1))
    for (let r = R.r0; r <= Math.min(N, R.r1 + 1); r++)
      for (let c = R.c0; c <= Math.min(N, R.c1 + 1); c++) {
        if (c <= R.c1 && c < N && r > 0 && !inside(r, c, r - 1, c)) put(`${r},${c},h`, r === R.r0 ? set.top : r === R.r1 + 1 ? set.bottom : set.insideH)
        if (r <= R.r1 && r < N && c > 0 && !inside(r, c, r, c - 1)) put(`${r},${c},v`, c === R.c0 ? set.left : c === R.c1 + 1 ? set.right : set.insideV)
      }
    return { range: R, patch }
  }

  test('the whole sheet has lines, a whole row loses them: so do the rows beside it, without a cell for each column', async () => {
    const o = await open()
    await format(o, 'A1:XFD1048576', { border: 'all' })
    const before = (await (await o.save()).text('xl/worksheets/sheet1.xml')).length
    await format(o, 'A8:XFD8', { border: 'none' })
    const saved = await o.save()
    const [sheet, styles] = [await saved.text('xl/worksheets/sheet1.xml'), await saved.text('xl/styles.xml')]
    const borders = [...styles.matchAll(/<border\b[^>]*?(?:\/>|>.*?<\/border>)/g)].map((m) => ['left', 'right', 'top', 'bottom'].filter((k) => m[0].includes(`<${k} style`)).join(' '))
    const xfs = [.../<cellXfs.*<\/cellXfs>/.exec(styles)![0].matchAll(/<xf\b[^>]*?borderId="(\d+)"/g)].map((m) => borders[Number(m[1])])
    const row = (r: number) => xfs[Number(new RegExp(`<row r="${r}"[^>]*? s="(\\d+)"`).exec(sheet)?.[1] ?? NaN)]
    expect([7, 8, 9, 10].map(row)).toEqual(['left right top', '', 'left right bottom', undefined as never])
    expect(sheet.length - before).toBeLessThan(2000)
    await undo(o)
    expect(await (await o.save()).text('xl/worksheets/sheet1.xml')).not.toContain('<row r="7"')
  })

  test('random commands: each edge shows the line it was given last, and Undo gives back the one before', async () => {
    let done = 0
    const seen = new Set<string>()
    for (let seed = 1; seed <= 40 * ROUNDS; seed++) {
      const g = new Rng(seed)
      const merges: Merge[] = []
      for (let i = g.int(3); i > 0; i--) {
        const [r0, c0] = [g.int(6), g.int(6)]
        const m = { r0, c0, r1: r0 + g.int(3), c1: c0 + 1 + g.int(2) }
        if (!merges.some((x) => x.r0 <= m.r1 && x.r1 >= m.r0 && x.c0 <= m.c1 && x.c1 >= m.c0)) merges.push(m)
      }
      const name = (r: number, c: number) => `${String.fromCharCode(65 + c)}${r + 1}`
      const full = g.chance(0.5)
      const o = await open(merges.length ? { ...(full ? { rows: FULL } : {}), tail: `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${name(m.r0, m.c0)}:${name(m.r1, m.c1)}"/>`).join('')}</mergeCells>` } : full ? { rows: FULL } : {})
      const edges: Record<string, string> = {}
      const states: string[] = [JSON.stringify(drawn(o))]
      for (let i = 0; i < 8; i++) {
        const { range, patch } = command(g, edges, merges, full)
        await format(o, range, patch)
        const now = drawn(o)
        expect([seed, i, range, patch, now]).toEqual([seed, i, range, patch, { ...edges }])
        states.push(JSON.stringify(now))
        seen.add(JSON.stringify([range, patch]))
        done++
      }
      // (a command that changed nothing is a step of its own: each has its step)
      for (let i = states.length - 2; i >= 0; i--) {
        await undo(o)
        expect(JSON.stringify(drawn(o))).toBe(states[i])
      }
    }
    expect([done >= 320, seen.size > 200]).toEqual([true, true])
  }, 60_000)
})
