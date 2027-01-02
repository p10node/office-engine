/**
 * Text and a part of a table with cells merged down, copied and pasted (#1519): the rows taken are a table of their own, as
 * Word makes it. (What Word has was read from files it saved after the same copies.)
 */
import { describe, expect, test } from 'bun:test'
import { OPS_REV } from '../src/collab/protocol'
import { withoutHidden } from '../src/core/docx/table-look'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { gridOf } from '../src/react/docx/tables'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { Rng } from './collab-fuzz-lib'
import { bareDocx, para } from './docx-builder'
import { cellRoom, clipboard } from './docx-cell-paste'
import { load, textOf } from './docx-table-harness'

type Doc = Pick<Awaited<ReturnType<typeof load>>, 'ed'>

/** a table by its cells: `*` begins one merged down, `^` goes on from above, `>` is two columns wide */
const table = (rows: string[], trPr: Record<number, string> = {}) => {
  const cells = rows.map((r) => r.split(' '))
  const cols = cells[0].reduce((n, c) => n + (c.includes('>') ? 2 : 1), 0)
  const tc = (c: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/>${c.includes('>') ? '<w:gridSpan w:val="2"/>' : ''}${c.includes('^') ? '<w:vMerge/>' : c.includes('*') ? '<w:vMerge w:val="restart"/>' : ''}</w:tcPr>${para(c.replace(/[*^>]/g, ''))}</w:tc>`
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(cols)}</w:tblGrid>${cells.map((r, i) => `<w:tr>${trPr[i] ? `<w:trPr>${trPr[i]}</w:trPr>` : ''}${r.map(tc).join('')}</w:tr>`).join('')}</w:tbl>`
}

/** a table written as above, from its grid */
const drawn = (t: Table) => {
  const { cells, nCols } = gridOf(t)
  return t.rows.map((_, ri) => {
    const row: string[] = []
    for (let g = 0; g < nCols; ) {
      const c = cells.find((x) => x.ri <= ri && ri < x.ri + x.cell.rowSpan && x.g === g)
      row.push(!c ? '#' : `${c.ri < ri ? '^' : c.cell.blocks.map(textOf).join('/')}${c.ri === ri && c.cell.rowSpan > 1 ? '*' : ''}${c.cell.colSpan > 1 ? '>' : ''}`)
      g += c?.cell.colSpan ?? 1
    }
    return row.join(' ')
  })
}
const shape = (blocks: Block[]) => blocks.map((b) => (b.t === 'tbl' ? drawn(b) : textOf(b)))
/** no cell reaches below the table, or over another */
const sound = (blocks: Block[]) => {
  for (const t of blocks) {
    if (t.t !== 'tbl') continue
    const taken = new Set<string>()
    for (const { ri, g, cell } of gridOf(t).cells) {
      expect(ri + cell.rowSpan).toBeLessThanOrEqual(t.rows.length)
      for (let r = ri; r < ri + cell.rowSpan; r++)
        for (let k = g; k < g + cell.colSpan; k++) {
          expect(taken.has(`${r}.${k}`)).toBe(false)
          taken.add(`${r}.${k}`)
        }
    }
  }
}

const board = () => {
  const held = new Map<string, string>()
  return { files: [], getData: (k: string) => held.get(k) ?? '', setData: (k: string, v: string) => void held.set(k, v) } as unknown as DataTransfer
}
/** the address of the paragraph `text`, and its length */
const find = (blocks: Block[], text: string): [pa: string, len: number] => {
  for (const [bi, b] of blocks.entries()) {
    if (b.t === 'p' && textOf(b) === text) return [String(bi), text.length]
    if (b.t === 'tbl') for (const [ri, r] of b.rows.entries()) for (const [ci, c] of r.cells.entries()) for (const [pi, x] of c.blocks.entries()) if (textOf(x) === text) return [`${bi}.${ri}.${ci}.${pi}`, text.length]
  }
  throw new Error(`no ${text}`)
}
const from = (blocks: Block[], a: string, b: string): Sel => {
  const [[s], [e, o]] = [find(blocks, a), find(blocks, b)]
  return { a: { pa: s, o: 0 }, f: { pa: e, o } }
}
const caretIn = (blocks: Block[], text: string): Sel => {
  const [pa] = find(blocks, text)
  return { a: { pa, o: 0 }, f: { pa, o: 0 } }
}
/** what stands before `dest` once `a` to `b` is pasted there */
const pasted = (x: { ed: Doc['ed']; blocks: Block[] }, a: string, b: string, how: (d: DataTransfer) => DataTransfer = (d) => d) => {
  const n = x.blocks.length
  const data = board()
  expect(x.ed.copy(from(x.blocks, a, b), data, false)).toBe(true)
  const [pa] = find(x.blocks, 'dest')
  x.ed.pasteRich(caretIn(x.blocks, 'dest'), how(data))
  return () => shape(x.blocks.slice(Number(pa), Number(pa) + x.blocks.length - n + 1))
}
/** the clipboard as another document has it: its HTML alone */
const elsewhere = (d: DataTransfer) => {
  const [html, text] = ['text/html', 'text/plain'].map((k) => d.getData(k))
  return { files: [], getData: (k: string) => (k === 'text/html' ? html.replace(/ data-oe-clip="\w+"/, '') : k === 'text/plain' ? text : '') } as unknown as DataTransfer
}

const LAST = ['a1 M*', 'a2 ^', 'a3 ^', 'a4 ^']
const FIRST = ['M* a1', '^ a2', '^ a3', '^ a4']
const STEPS = ['a1 b1 N*', 'a2 M* ^', 'a3 ^ ^', 'a4 ^ c4', 'a5 b5 c5']
const WIDE = ['a1 M*>', 'a2 ^>', 'a3 ^>', 'a4 b4 c4']
const NEXT = ['z1 y1*', 'z2 ^', 'z3 ^']
/** from, to, the pasted rows. (Cells of a row the selection does not reach are empty; Word takes their text along) */
const CASES: [name: string, rows: string[], a: string, b: string, out: (string | string[])[]][] = [
  ['into the table of the issue', LAST, 'alpha', 'a2', ['alpha', ['a1 M*', 'a2 ^'], 'dest']],
  ['… to its third row', LAST, 'alpha', 'a3', ['alpha', ['a1 M*', 'a2 ^', 'a3 ^'], 'dest']],
  ['… to the last row', LAST, 'alpha', 'a4', ['alpha', LAST, 'dest']],
  ['… to the merged cell itself: its row', LAST, 'alpha', 'M', ['alpha', ['a1 M'], 'dest']],
  ['out of it, below the merged cell’s first row', LAST, 'a2', 'omega', [['a2 *', 'a3 ^', 'a4 ^'], 'omegadest']],
  ['… from its last row', LAST, 'a4', 'omega', [['a4 '], 'omegadest']],
  ['the first column merged, into the table', FIRST, 'alpha', 'a2', ['alpha', ['M* a1', '^ a2'], 'dest']],
  ['… and out of it', FIRST, 'a3', 'omega', [['* a3', '^ a4'], 'omegadest']],
  ['one that begins in the rows, one that ends in them', STEPS, 'alpha', 'a2', ['alpha', ['a1 b1 N*', 'a2  ^'], 'dest']],
  ['both go on below', STEPS, 'alpha', 'M', ['alpha', ['a1 b1 N*', 'a2 M ^'], 'dest']],
  ['two from above, side by side', STEPS, 'a3', 'omega', [['a3 * ', 'a4 ^ c4', 'a5 b5 c5'], 'omegadest']],
  ['merged down and across', WIDE, 'alpha', 'a2', ['alpha', ['a1 M*>', 'a2 ^>'], 'dest']],
  ['… from above', WIDE, 'a2', 'omega', [['a2 *>', 'a3 ^>', 'a4 b4 c4'], 'omegadest']],
  ['from one table into another', STEPS, 'a4', 'z2', [['a4  c4', 'a5 b5 c5'], 'omega', ['z1 y1*', 'z2 ^'], 'dest']],
]
const file = (rows: string[], trPr?: Record<number, string>) => bareDocx(para('alpha') + table(rows, trPr) + para('omega') + table(NEXT) + para('dest') + para('end'))

describe('text and a part of a table with merged cells', () => {
  for (const [name, rows, a, b, out] of CASES)
    test(name, async () => {
      const x = await load(await file(rows))
      const was = shape(x.blocks)
      const now = pasted(x, a, b)
      expect(now()).toEqual(out)
      sound(x.blocks)
      const all = shape(x.blocks)
      const re = await x.reopen()
      expect(shape(re.blocks)).toEqual(all)
      re.close()
      for (let round = 0; round < 2; round++) {
        x.ed.undo()
        await x.settle()
        expect(shape(x.blocks)).toEqual(was)
        x.ed.redo()
        await x.settle()
        expect(shape(x.blocks)).toEqual(all)
      }
      x.ed.undo()
      const back = await x.reopen()
      expect(shape(back.blocks)).toEqual(was)
      back.close()
      x.close()
    })

  test('in another document, by the HTML alone: the same rows, and no span longer than them', async () => {
    for (const [name, rows, a, b, out] of CASES) {
      const x = await load(await file(rows))
      let html = ''
      const now = pasted(x, a, b, (d) => ((html = d.getData('text/html')), elsewhere(d)))
      for (let i = 0; i < 200 && shape(x.blocks).length === 6; i++) await Bun.sleep(1)
      await x.settle()
      // (the paragraph pasted last is one of its own there)
      expect([name, now().flat().join(';')]).toEqual([name, out.flat().join(';')])
      const spans = [...html.matchAll(/<table[^]*?<\/table>/g)].flatMap(([t]) => t.split('<tr').slice(1).flatMap((r, i, all) => [...r.matchAll(/rowspan="(\d+)"/g)].map((m) => i + Number(m[1]) <= all.length)))
      expect(spans).not.toContain(false)
      x.close()
    }
  })

  test('cut: the text goes, the cells stay, and Undo brings it back', async () => {
    const x = await load(await file(LAST))
    const was = shape(x.blocks)
    const data = board()
    expect(x.ed.copy(from(x.blocks, 'alpha', 'a2'), data, true)).toBe(true)
    await x.settle()
    expect(shape(x.blocks).slice(0, 2)).toEqual(['', [' *', ' ^', 'a3 ^', 'a4 ^']])
    x.ed.pasteRich(caretIn(x.blocks, 'dest'), data)
    await x.settle()
    expect(shape(x.blocks).slice(4)).toEqual(['alpha', ['a1 M*', 'a2 ^'], 'dest', 'end'])
    sound(x.blocks)
    x.ed.undo()
    x.ed.undo()
    await x.settle()
    expect(shape(x.blocks)).toEqual(was)
    x.close()
  })

  test('dragged: the same rows', async () => {
    for (const copy of [true, false]) {
      const x = await load(await file(STEPS))
      const data = board()
      expect(x.ed.carry(from(x.blocks, 'alpha', 'a3'), data, copy)).toBe(true)
      x.ed.pasteRich(caretIn(x.blocks, 'dest'), data)
      sound(x.blocks)
      expect(shape(x.blocks).slice(4, 6)).toEqual(['alpha', ['a1 b1 N*', 'a2 M* ^', 'a3 ^ ^']])
      x.close()
    }
  })

  test('hidden rows, deleted rows and header rows', async () => {
    // (the third row is not on the page: of the merged cell two rows are seen, up to the fourth)
    const hidden = await load(await file(LAST, { 2: '<w:hidden/>' }))
    expect(pasted(hidden, 'alpha', 'a4')()).toEqual(['alpha', ['a1 M*', 'a2 ^', 'a4 ^'], 'dest'])
    hidden.close()
    // (a row deleted as a tracked change is left out of a copy: the merged cell it began goes on in the next)
    const gone = '<w:del w:id="9" w:author="Ann" w:date="2026-01-01T00:00:00Z"/>'
    const tracked = await load(await file(LAST, { 1: gone }))
    expect(pasted(tracked, 'alpha', 'a3')()).toEqual(['alpha', ['a1 M*', 'a3 ^'], 'dest'])
    sound(tracked.blocks)
    tracked.close()
    const heads = await load(await file(LAST, { 0: '<w:tblHeader/>' }))
    pasted(heads, 'alpha', 'a2')
    expect((heads.blocks.at(-3) as Table).rows.map((r) => !!r.header)).toEqual([true, false])
    heads.close()
  })

  test('with changes tracked: all of it is inserted, and rejected it is gone', async () => {
    const x = await load(await file(STEPS))
    const was = shape(x.blocks)
    x.ed.tracking = true
    expect(pasted(x, 'a3', 'z2')()[0]).toEqual(['a3 * ', 'a4 ^ c4', 'a5 b5 c5'])
    await x.settle()
    sound(x.blocks)
    x.ed.review(false, true)
    await x.settle()
    expect(shape(x.blocks)).toEqual(was)
    x.close()
  })

  test('columns a row leaves out, under a merged cell from above', async () => {
    const rows = `<w:tr>${['m', 'p', 'q'].map((t) => `<w:tc><w:tcPr>${t === 'm' ? '<w:vMerge w:val="restart"/>' : ''}</w:tcPr>${para(t)}</w:tc>`).join('')}</w:tr>`
    const low = (t: string) => `<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>${para('')}</w:tc><w:tc>${para(t)}</w:tc><w:tc>${para(`${t}2`)}</w:tc></w:tr>`
    const x = await load(await bareDocx(`${para('alpha')}<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(3)}</w:tblGrid>${rows}${low('r')}${low('s')}</w:tbl>${para('omega')}${para('dest')}`))
    // (the second row leaves out its first two columns, one of which the merged cell covers)
    const t = x.blocks[1] as Table
    t.rows[1] = { ...t.rows[1], before: 2, cells: t.rows[1].cells.slice(1) }
    expect(pasted(x, 'r2', 'omega')()).toEqual([['*  r2', '^ s s2'], 'omegadest'])
    sound(x.blocks)
    x.close()
  })

  test('random tables and selections', async () => {
    const rng = new Rng(1519)
    for (let round = 0; round < 60; round++) {
      // merged cells of any size that do not lie over each other
      const [n, m] = [2 + rng.int(4), 2 + rng.int(3)]
      const at = Array.from({ length: n }, (_, r) => Array.from({ length: m }, (_, g) => `${'abcd'[g]}${r}`))
      for (let k = 0; k < 4; k++) {
        const [r, g] = [rng.int(n), rng.int(m)]
        const down = 2 + rng.int(n)
        if (r + down > n || at.slice(r, r + down).some((row) => /[*^]/.test(row[g]))) continue
        for (let y = r; y < r + down; y++) at[y][g] = y === r ? `${at[y][g]}*` : '^'
      }
      const x = await load(await file(at.map((r) => r.join(' '))))
      const own = at.flat().filter((c) => c !== '^').map((c) => c.replace('*', ''))
      const cell = own[rng.int(own.length)]
      const row = Number(cell[1])
      const into = rng.int(2) === 0
      const now = into ? pasted(x, 'alpha', cell)()[1] : pasted(x, cell, 'omega')()[0]
      sound(x.blocks)
      // the rows of the file from or up to that of the cell, with the merged cells cut to them
      const rows = into ? at.slice(0, row + 1) : at.slice(row)
      const has = (r: string) => (into ? r <= cell[1] : r >= cell[1])
      const want = rows.map((r, i) =>
        r.map((c, g) => {
          const goesOn = rows[i + 1]?.[g] === '^' ? '*' : ''
          if (c === '^') return i ? '^' : goesOn
          const text = c.replace('*', '')
          const taken = text[1] !== cell[1] ? has(text[1]) : into ? text[0] <= cell[0] : text[0] >= cell[0]
          return `${taken ? text : ''}${goesOn}`
        }).join(' '),
      )
      expect(now).toEqual(want)
      const all = shape(x.blocks)
      const re = await x.reopen()
      expect(shape(re.blocks)).toEqual(all)
      re.close()
      x.close()
    }
  }, 60_000)
})

describe('a merged cell that says it goes on below the last row', () => {
  const HTML = [
    ['<table><tr><td>1</td><td rowspan="9">2</td></tr><tr><td>3</td></tr></table>', ['1 2*', '3 ^']],
    ['<table><tr><td>1</td><td>2</td></tr><tr><td rowspan="9">3</td><td rowspan="1000">4</td></tr></table>', ['1 2', '3 4']],
    // (nor below the last row of the part it is in)
    ['<table><thead><tr><th rowspan="9">1</th><th>2</th></tr></thead><tbody><tr><td>3</td></tr></tbody></table>', ['1 2', '3 ']],
  ] as const
  test('in HTML from elsewhere', async () => {
    for (const [html, out] of HTML) {
      const x = await load(await file(LAST))
      const was = shape(x.blocks)
      x.ed.pasteRich(caretIn(x.blocks, 'dest'), clipboard(''.concat(html).replace(/^<table>|<\/table>$/g, '')))
      for (let i = 0; i < 200 && x.blocks.length === was.length; i++) await Bun.sleep(1)
      await x.settle()
      sound(x.blocks)
      expect(shape(x.blocks)).toContainEqual([...out])
      x.ed.undo()
      await x.settle()
      expect(shape(x.blocks)).toEqual(was)
      x.close()
    }
  })

  test('in an operation of a room: it ends at the last row in every copy, and a row put in below is not under it', async () => {
    const src = await file(LAST)
    // the operations of a paste …
    const one = await cellRoom(['Ann'], Promise.resolve(src))
    pasted({ ed: one.copies[0].ed, blocks: one.copies[0].st.blocks }, 'alpha', 'a2')
    await one.settle()
    const ops = structuredClone(one.hub.rooms.get('d')!.log.flatMap((b) => b.ops)) as { next?: Block[] }[]
    one.close()
    // … as a copy of before made it
    const old = ops.flatMap((o) => o.next ?? []).find((b): b is Table => b.t === 'tbl')!
    expect(old.rows[0].cells[1].rowSpan).toBe(2)
    for (const rowSpan of [4, 1e9]) {
      old.rows[0].cells[1].rowSpan = rowSpan
      const room = await cellRoom(['Ann', 'Bob'], Promise.resolve(src))
      try {
        const link = room.hub.connect(() => {})
        link.receive({ t: 'hello', room: 'd', user: { name: 'x' }, have: 0, rev: OPS_REV })
        link.receive({ t: 'ops', id: 'old', base: 0, ops: structuredClone(ops) })
        while (room.copies.some((c) => !c.collab.session.rev)) await Bun.sleep(1)
        const blocks = await room.same()
        sound(blocks)
        expect(shape(blocks).slice(4, 6)).toEqual(['alpha', ['a1 M*', 'a2 ^']])
        const [, { ed }] = room.copies
        ed.input.lastSel = { a: { pa: '5.1.0.0', o: 0 }, f: { pa: '5.1.0.0', o: 0 } }
        ed.tableOp('rowBelow')
        expect(shape(await room.same())[5]).toEqual(['a1 M*', 'a2 ^', ' '])
      } finally {
        room.close()
      }
    }
  })

  test('a table that holds one is shown all the same', () => {
    const t = { t: 'tbl', cols: [50, 50], rows: [{ hidden: true, cells: [] }, { cells: [{ blocks: [], colSpan: 1, rowSpan: 9, borders: {}, pad: [0, 0, 0, 0] }] }, { cells: [] }] } as Table
    expect(withoutHidden(t).rows.map((r) => r.cells.map((c) => c.rowSpan))).toEqual([[2], []])
  })
})

describe('in a room', () => {
  test('such pastes, cuts and undos by two at once: the same document in every copy', async () => {
    const rng = new Rng(7)
    for (let round = 0; round < 6; round++) {
      const room = await cellRoom(['Ann', 'Bob'], file(rng.int(2) ? STEPS : FIRST))
      try {
        for (let k = 0; k < 6; k++) {
          for (const { ed, st } of room.copies) {
            if (k && rng.int(4) === 0) {
              ed.undo()
              continue
            }
            const pas = st.blocks.flatMap((b, bi) => (b.t === 'p' ? [String(bi)] : b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.map((_, ci) => `${bi}.${ri}.${ci}.0`)) : []))
            const outside = pas.filter((pa) => !pa.includes('.'))
            const [a, b] = [rng.int(pas.length), rng.int(pas.length)].sort((p, q) => p - q).map((i) => pas[i])
            const end = ed.para(b) as Paragraph
            const data = board()
            if (!ed.copy({ a: { pa: a, o: 0 }, f: { pa: b, o: plen(end.runs as RRun[]) } }, data, rng.int(3) === 0)) continue
            const to = outside[rng.int(outside.length)]
            if (ed.para(to)) ed.pasteRich({ a: { pa: to, o: 0 }, f: { pa: to, o: 0 } }, data)
          }
          if (rng.int(2)) await room.settle()
        }
        sound(await room.same())
        await room.enter('Eve')
        await room.same()
        await room.enter('Dan', true)
        await room.same()
      } finally {
        room.close()
      }
    }
  }, 60_000)
})
