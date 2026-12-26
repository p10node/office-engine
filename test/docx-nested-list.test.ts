import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { compact, startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { wordDocx } from './comments-builder'
import { bareDocx, para } from './docx-builder'

/**
 * List numbers with a table in a table (or a text box in a cell): the inner paragraphs are not edited, but they count.
 * Whatever is done to the outer table, every number the editor shows is that of the saved file opened again (#152).
 */

const clients: DocumentClient[] = []
const rooms: Collab[] = []
afterEach(() => {
  for (const c of rooms.splice(0)) c.close()
  for (const c of clients.splice(0)) c.destroy()
})

async function editor(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type Open = Awaited<ReturnType<typeof editor>>

async function settle(ed: DocxEditor) {
  for (let i = 0; ed.busy && i < 2000; i++) await Bun.sleep(1)
  expect(ed.busy).toBe(false)
}

/** the numbers and the text, those of inner tables `[…]` and text boxes `(…)` too */
const words = (b: Block): string =>
  b.t === 'p'
    ? (b.marker?.text ?? '') + b.runs.map((r) => (r.t === 'box' ? `(${r.blocks.map(words).join('/')})` : runsText([r] as RRun[]))).join('')
    : b.t === 'tbl'
      ? `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(words).join('/')).join('|')).join(';')}]`
      : ''
const shown = (x: Open) => x.st.blocks.map(words).join(' ')

/** the ids of all paragraphs, those in tables and text boxes too, as the blocks hold them */
const idsOf = (blocks: Block[]): (number | undefined)[] =>
  blocks.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => idsOf(c.blocks))) : b.t === 'p' ? [b.pid, ...b.runs.flatMap((r) => (r.t === 'box' ? idsOf(r.blocks) : []))] : []))

const bodyOf = async (saved: Blob) =>
  new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(saved))).bytes('word/document.xml')).replace(/^[^]*<w:body>|<\/w:body>[^]*$/g, '')

function unique(x: Open) {
  const ids = idsOf(x.st.blocks)
  expect(ids).not.toContain(undefined)
  expect(ids.length).toBe(new Set(ids).size)
}

/** saves, twice the same; the file opened again must show what the editor shows, which is returned. An id stands for one paragraph */
async function check(x: Open): Promise<string> {
  await settle(x.ed)
  unique(x)
  const saved = await x.client.call('save')
  const again = await editor(saved)
  expect(shown(x)).toBe(shown(again))
  again.client.destroy()
  expect(await bodyOf(await x.client.call('save'))).toBe(await bodyOf(saved))
  return shown(x)
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const lvl = (n: number, fmt: string, text: string) => `<w:lvl w:ilvl="${n}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/></w:lvl>`
/** list 1: `1.` and `1.1.`; list 2: `(a)`; list 3: bullets */
const lists = {
  files: {
    'word/numbering.xml':
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${W}><w:abstractNum w:abstractNumId="0">${lvl(0, 'decimal', '%1.')}${lvl(1, 'decimal', '%1.%2.')}</w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="1">${lvl(0, 'lowerLetter', '(%1)')}</w:abstractNum><w:abstractNum w:abstractNumId="2">${lvl(0, 'bullet', '•')}</w:abstractNum>` +
      `${[1, 2, 3].map((n) => `<w:num w:numId="${n}"><w:abstractNumId w:val="${n - 1}"/></w:num>`).join('')}</w:numbering>`,
  },
  rels: '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
  types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
}
const numPr = (list = 1, level = 0) => `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${list}"/></w:numPr>`
const li = (text: string, list = 1, level = 0) => para(text, numPr(list, level))
/** a table of cells that hold blocks */
const T = (...rows: string[][]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${rows[0].map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${c}</w:tc>`).join('')}</w:tr>`)
    .join('')}</w:tbl>`
const control = (xml: string) => `<w:sdt><w:sdtPr><w:tag w:val="c"/></w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`
const box = (xml: string) => `<w:r><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${xml}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
const boxed = (text: string, xml: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r>${box(xml)}</w:p>`
const doc = (body: string) => bareDocx(body, lists)

const sel = (a: string, f = a, o = 0): Sel => ({ a: { pa: a, o }, f: { pa: f, o } })
/** the selection there is (there is no page to have it) */
const select = (x: Open, a: string, f = a, o = 0) => {
  const s = sel(a, f, o)
  x.ed.input.sel = () => s
  return s
}
function op(x: Open, cell: string, kind: Parameters<DocxEditor['tableOp']>[0]) {
  // (a cell may start with a table)
  const [bi, ri, ci] = cell.split('.').map(Number)
  const t = x.st.blocks[bi]
  const pi = t.t === 'tbl' ? t.rows[ri].cells[ci].blocks.findIndex((b) => b.t === 'p') : 0
  select(x, `${cell}.${Math.max(0, pi)}`)
  x.ed.tableOp(kind)
}
/** all undone and done again gives the same, step by step */
async function backAndForth(x: Open, steps: string[]) {
  for (const s of steps.slice(0, -1).reverse()) {
    x.ed.undo()
    expect(await check(x)).toBe(s)
  }
  for (const s of steps.slice(1)) {
    x.ed.redo()
    expect(await check(x)).toBe(s)
  }
}

describe('a table in a cell counts in the lists', () => {
  test('a row added to the outer table, undone, redone', async () => {
    for (const wrap of [(x: string) => x, control]) {
      const x = await editor(await doc(li('before') + T([para('x') + wrap(T([li('inner')])) + para('y')]) + li('after')))
      const was = await check(x)
      expect(was).toBe('1.before [x/[2.inner]/y] 3.after')
      op(x, '1.0.0', 'rowBelow')
      const now = await check(x)
      expect(now).toBe('1.before [x/[2.inner]/y;] 3.after')
      await backAndForth(x, [was, now])
    }
  })

  test('typing in a cell beside it', async () => {
    const x = await editor(await doc(T([para('x') + T([li('inner')]) + li('y')]) + li('after')))
    opInsert(x.ed, select(x, '0.0.0.0'), 'X')
    expect(await check(x)).toBe('[Xx/[1.inner]/2.y] 3.after')
  })

  test('several in one cell, paragraphs between them, one at its end; two levels deep', async () => {
    const deep = T([li('a') + T([li('b') + T([li('c')]) + li('d')]) + li('e')])
    const x = await editor(await doc(li('before') + T([deep + li('f') + control(T([li('g')]) + T([li('h')])) + li('i')], [T([li('j')]) + para('')]) + li('after')))
    const was = await check(x)
    expect(was).toBe('1.before [[2.a/[3.b/[4.c]/5.d]/6.e]/7.f/[8.g]/[9.h]/10.i;[11.j]/] 12.after')
    op(x, '1.0.0', 'colRight')
    const added = await check(x)
    expect(added).toContain(' 13.after')
    op(x, '1.0.0', 'delRow')
    const gone = await check(x)
    expect(gone).toBe('1.before [[2.j]/|] 3.after')
    op(x, '1.0.0', 'delTable')
    const none = await check(x)
    expect(none).toBe('1.before 2.after')
    await backAndForth(x, [was, added, gone, none])
  })

  test('a numbered row before it moves its numbers, in the editor too', async () => {
    const x = await editor(await doc(T([li('a')], [para('x') + T([li('inner') + T([li('deep', 1, 1)])]) + para('y')]) + li('after')))
    const was = await check(x)
    op(x, '0.0.0', 'rowAbove')
    const now = await check(x)
    await backAndForth(x, [was, now])
    // a list item outside the table
    select(x, '1')
    x.ed.tableOp('rowBelow')
    const y = await editor(await doc(li('one') + T([para('x') + T([li('inner')]) + para('y')]) + li('after')))
    op(y, '1.0.0', 'rowBelow')
    y.ed.setPara({ list: 'none' }, {}, select(y, '0'))
    expect(await check(y)).toBe('one [x/[1.inner]/y;] 2.after')
    op(y, '1.0.0', 'delRow')
    y.ed.undo()
    expect(await check(y)).toBe('one [x/[1.inner]/y;] 2.after')
    y.ed.undo()
    expect(await check(y)).toBe('1.one [x/[2.inner]/y;] 3.after')
  })

  test('cells merged and split; the table deleted and restored', async () => {
    const x = await editor(await doc(li('before') + T([para('x') + T([li('p')]), li('q')], [T([li('r')]) + li('s'), para('t')]).replace(/<\/w:tbl><\/w:tc>/g, '</w:tbl><w:p/></w:tc>') + li('after')))
    const steps = [await check(x)]
    expect(steps[0]).toBe('1.before [x/[2.p]/|3.q;[4.r]/5.s|t] 6.after')
    select(x, '1.0.0.0', '1.1.0.1')
    expect(x.ed.mergeCells()).toBe(true)
    steps.push(await check(x))
    expect(steps[1]).toContain(' 6.after')
    select(x, '1.0.0.0')
    expect(x.ed.unmergeCell()).toBe(true)
    steps.push(await check(x))
    op(x, '1.0.1', 'delCol')
    steps.push(await check(x))
    op(x, '1.0.0', 'delTable')
    steps.push(await check(x))
    expect(steps[4]).toBe('1.before 2.after')
    await backAndForth(x, steps)
  })

  test('several lists and bullets', async () => {
    const x = await editor(await doc(li('a') + li('b', 2) + T([para('x') + T([li('c', 2) + li('d', 3) + li('e', 1, 1)]) + li('f', 2)]) + li('g', 1, 1) + li('h', 2) + li('i')))
    const was = await check(x)
    expect(was).toBe('1.a (a)b [x/[(b)c/•d/1.1.e]/(c)f] 1.2.g (d)h 2.i')
    op(x, '2.0.0', 'rowBelow')
    const now = await check(x)
    expect(now).toContain('] 1.2.g ')
    op(x, '2.0.0', 'delRow')
    const gone = await check(x)
    await backAndForth(x, [was, now, gone])
  })

  test('two tables of the file in one control', async () => {
    const x = await editor(await doc(li('a') + control(T([T([li('b')]) + li('c')]) + li('d') + T([T([li('e')]) + li('f')])) + li('g')))
    const was = await check(x)
    op(x, '3.0.0', 'rowBelow')
    const one = await check(x)
    expect(one).toBe('1.a [[2.b]/3.c] 4.d [[5.e]/6.f;7.] 8.g')
    op(x, '1.0.0', 'colLeft')
    const two = await check(x)
    await backAndForth(x, [was, one, two])
  })

  test('text boxes in the cells', async () => {
    const x = await editor(await doc(li('a') + T([boxed('x', li('b') + T([li('c')]), numPr()) + li('d')], [para('y') + T([boxed('z', li('e'))]) + li('f')]) + boxed('g', li('h')) + li('i')))
    const steps = [await check(x)]
    expect(steps[0]).toBe('1.a [2.x(3.b/[4.c])/5.d;y/[z(6.e)]/7.f] g(8.h) 9.i')
    op(x, '1.0.0', 'rowAbove')
    steps.push(await check(x))
    opInsert(x.ed, select(x, '1.1.0.0'), 'X')
    steps.push(await check(x))
    op(x, '1.1.0', 'delRow')
    steps.push(await check(x))
    op(x, '1.0.0', 'delTable')
    steps.push(await check(x))
    expect(steps[4]).toBe('1.a g(2.h) 3.i')
    await backAndForth(x, steps)
    // the box deleted, its paragraphs no longer count
    x.ed.undo()
    x.ed.undo()
    const p = x.st.blocks[1].t === 'tbl' ? (x.st.blocks[1].rows[1].cells[0].blocks[0] as Paragraph) : undefined
    x.ed.replace(['1.1.0.0'], [{ ...p!, runs: p!.runs.filter((r) => r.t !== 'box'), edited: true }], select(x, '1.1.0.0'), { label: 'cut' })
    expect(await check(x)).toBe('1.a [2.;3.Xx/4.d;y/[z(5.e)]/6.f] g(7.h) 8.i')
    x.ed.undo()
    expect(await check(x)).toBe(steps[2])
  })

  // (two boxes in one run: that a paragraph converted twice has them twice is another matter, #152 is their numbers and ids)
  const two = (text: string, a: string, b: string) => `<w:p><w:r><w:t>${text}</w:t></w:r>${(box(a) + box(b)).replace('</w:r><w:r>', '')}</w:p>`

  test('two text boxes in one run, split off by Enter, joined by Backspace: one id for each paragraph', async () => {
    const x = await editor(await doc(li('one') + T([two('abc', li('A'), li('B'))]) + li('last')))
    expect(await check(x)).toBe('1.one [abc(2.A)(3.B)] 4.last')
    op(x, '1.0.0', 'rowBelow')
    await check(x)
    opEnter(x.ed, select(x, '1.0.0.0', undefined, 1))
    expect(await check(x)).toMatch(/^1\.one \[a\/bc\(2\.A\)\(3\.B\)/)
    opDelete(x.ed, { a: { pa: '1.0.0.0', o: 1 }, f: { pa: '1.0.0.1', o: 0 } })
    expect(await check(x)).toMatch(/^1\.one \[abc\(2\.A\)\(3\.B\)/)
    x.ed.undo()
    await check(x)
    x.ed.undo()
    await check(x)
    x.ed.redo()
    await check(x)
  })

  test('the same in the body, and typing beside two boxes of one run in a table', async () => {
    const x = await editor(await doc(li('one') + two('abc', li('A'), li('B')) + T([two('t', li('C'), li('D'))]) + li('last')))
    opEnter(x.ed, select(x, '1', undefined, 1))
    expect(await check(x)).toBe('1.one a bc(2.A)(3.B) [t(4.C)(5.D)] 6.last')
    // (numbers that change later reach the boxes split off)
    x.ed.setPara({ list: 'none' }, {}, select(x, '0'))
    expect(await check(x)).toBe('one a bc(1.A)(2.B) [t(3.C)(4.D)] 5.last')
    opInsert(x.ed, select(x, '3.0.0.0'), 'x')
    expect(await check(x)).toBe('one a bc(1.A)(2.B) [xt(3.C)(4.D)] 5.last')
    x.ed.undo()
    x.ed.undo()
    x.ed.undo()
    expect(await check(x)).toBe('1.one abc(2.A)(3.B) [t(4.C)(5.D)] 6.last')
  })

  test('two boxes of one run that the editor has twice, but the file once: ids for all, numbers as the file has them', async () => {
    const x = await editor(await doc(li('one') + T([two('abc', li('A'), li('B')) + li('in')]) + li('last')))
    op(x, '1.0.0', 'rowBelow')
    await check(x)
    for (let i = 0; i < 3; i++) {
      x.ed.setPara({ list: 'none' }, {}, select(x, '1.0.0.0'))
      await settle(x.ed)
      unique(x)
      const last = shown(x).match(/\d+\.last/)
      expect(last).toEqual(shown(await editor(await x.client.call('save'))).match(/\d+\.last/))
    }
  })

  test('a box deleted before another in a paragraph split off: the other keeps its number, typing goes on meanwhile', async () => {
    for (const cell of [true, false]) {
      const p = `<w:p><w:r><w:t>ab</w:t></w:r>${box(li('A'))}${box(li('B'))}</w:p>`
      const x = await editor(await doc(li('one') + (cell ? T([p]) : p) + li('last')))
      if (cell) op(x, '1.0.0', 'rowBelow')
      opEnter(x.ed, select(x, cell ? '1.0.0.0' : '1', undefined, 1))
      expect(await check(x)).toContain('a' + (cell ? '/' : ' ') + 'b(2.A)(3.B)')
      const pa = cell ? '1.0.0.1' : '2'
      opDelete(x.ed, { a: { pa, o: 1 }, f: { pa, o: 2 } })
      opInsert(x.ed, select(x, pa), 'x')
      opInsert(x.ed, select(x, pa), 'y')
      if (cell) {
        expect(await check(x)).toContain('yxb(2.B)')
        x.ed.setPara({ list: 'none' }, {}, select(x, '0'))
        expect(await check(x)).toContain('yxb(1.B)')
      } else {
        // (outside a table the engine goes on counting a box that was deleted: another matter)
        await settle(x.ed)
        unique(x)
        expect(shown(x)).toMatch(/yxb\(\d\.B\)/)
      }
      while (x.ed.canUndo) x.ed.undo()
      expect(await check(x)).toContain('ab(2.A)(3.B)')
    }
  })
})

test('a comment range around an inner table keeps its marks, and the inner table is written once', async () => {
  // (ids 0 and 1: from x to y, over the inner table; 3: starts in the inner table)
  const start = (id: number) => `<w:commentRangeStart w:id="${id}"/>`
  const p = (inner: string) => `<w:p>${inner}</w:p>`
  const r = (t: string) => `<w:r><w:t>${t}</w:t></w:r>`
  const end = (id: number, ref: string) => `<w:commentRangeEnd w:id="${id}"/>${ref}`
  const src = await wordDocx({ body: (ref) => para('One') + T([p(start(0) + start(1) + r('x')) + T([p(start(3) + r('inner'))]) + p(r('y') + end(0, ref(0)) + end(1, ref(1)) + end(3, ref(3)))]) + para('Two') })
  const x = await editor(src)
  op(x, '1.0.0', 'rowBelow')
  await check(x)
  // the paragraph the ranges start in goes: they start later, and still have a start and an end each
  select(x, '1.0.0.0')
  x.ed.replace(['1.0.0.0'], [], select(x, '1.0.0.0'), { label: 'cut' })
  await check(x)
  const body = await bodyOf(await x.client.call('save'))
  expect(body.match(/inner/g)).toHaveLength(1)
  const ids = (tag: string) => [...body.matchAll(new RegExp(`<w:commentRange${tag} w:id="(\\d+)"`, 'g'))].map((m) => m[1]).sort()
  expect(ids('Start')).toHaveLength(3)
  expect(ids('End')).toEqual(ids('Start'))
})

/** mulberry32 */
const random = (seed: number) => () => {
  let t = (seed += 0x6d2b79f5)
  t = Math.imul(t ^ (t >>> 15), 1 | t)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}

/** list items, tables in tables, controls and text boxes, a table at the top at least */
function randomBody(rnd: () => number): string {
  let c = 0
  const item = () => {
    const r = rnd()
    const t = `p${c++}`
    return r < 0.3 ? para(t) : li(t, r < 0.8 ? 1 : r < 0.9 ? 2 : 3, r < 0.65 ? 0 : r < 0.8 ? 1 : 0)
  }
  const cell = (depth: number): string => {
    let xml = ''
    for (let i = Math.floor(rnd() * 3); i >= 0; i--) {
      const r = rnd()
      xml += r < 0.5 || depth > 2 ? item() : r < 0.8 ? tbl(depth + 1) : r < 0.9 ? control(item() + tbl(depth + 1)) : boxed(`b${c++}`, item() + item(), rnd() < 0.5 ? numPr() : '')
    }
    return xml + item()
  }
  const tbl = (depth: number): string => {
    const cols = 1 + Math.floor(rnd() * 2)
    return T(...Array.from({ length: 1 + Math.floor(rnd() * 2) }, () => Array.from({ length: cols }, () => cell(depth))))
  }
  return item() + tbl(1) + item() + (rnd() < 0.5 ? tbl(1) + item() : '')
}

function randomStep(x: Open, rnd: () => number): string {
  const r = rnd()
  const ts = x.st.blocks.flatMap((b, i) => (b.t === 'tbl' ? [i] : []))
  if (r > 0.75 || !ts.length) {
    for (let i = Math.floor(rnd() * 3); i >= 0; i--) if (r < 0.92 || !ts.length) x.ed.undo(); else x.ed.redo()
    return 'undo / redo'
  }
  const bi = ts[Math.floor(rnd() * ts.length)]
  const t = x.st.blocks[bi]
  if (t.t !== 'tbl') return ''
  const ri = Math.floor(rnd() * t.rows.length)
  const ci = Math.floor(rnd() * t.rows[ri].cells.length)
  if (ci < 0 || !t.rows[ri].cells.length) return ''
  const cell = `${bi}.${ri}.${ci}`
  const pi = t.rows[ri].cells[ci].blocks.findIndex((b) => b.t === 'p')
  if (r < 0.1) opInsert(x.ed, select(x, `${cell}.${pi}`), 'x')
  else if (r < 0.2) x.ed.setPara({ list: rnd() < 0.5 ? 'none' : 'number' }, {}, select(x, `${cell}.${pi}`))
  else if (r < 0.25) x.ed.setPara({ list: rnd() < 0.5 ? 'none' : 'number' }, {}, select(x, '0'))
  else if (r < 0.35) {
    const row = Math.floor(rnd() * t.rows.length)
    if (!t.rows[row].cells.length) return ''
    select(x, `${cell}.0`, `${bi}.${row}.${t.rows[row].cells.length - 1}.0`)
    x.ed.mergeCells()
  } else if (r < 0.4) {
    select(x, `${cell}.0`)
    x.ed.unmergeCell()
  } else op(x, cell, (['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'delTable'] as const)[Math.floor(rnd() * 7)])
  return `${cell}: ${r}`
}

// (`NESTED_SEEDS=1000 bun test test/docx-nested-list.test.ts -t random` tries more)
const SEEDS = Number(process.env.NESTED_SEEDS ?? 0)

test('random edits, undo and redo: the numbers are those of the file', async () => {
  for (let seed = 1; seed <= (SEEDS || 40); seed++) {
    const rnd = random(seed)
    const x = await editor(await doc(randomBody(rnd)))
    const steps = [`seed ${seed}: ${shown(x)}`]
    try {
      const was = await check(x)
      for (let i = 0; i < 8; i++) {
        steps.push(`${randomStep(x, rnd)} → ${shown(x)}`)
        if (rnd() < 0.6) await check(x)
      }
      while (x.ed.canUndo) x.ed.undo()
      steps.push('all undone')
      expect(await check(x)).toBe(was)
    } catch (e) {
      throw new Error(`${steps.join('\n')}\n${(e as Error).message}`)
    }
    x.client.destroy()
  }
}, 120_000)

describe('shared', () => {
  async function join(hub: CollabHub, src: Blob, name: string, latency = () => 0, base = 0) {
    const x = await editor(src)
    x.ed.input.readSel = () => null
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    const collab = startCollab(x.client, { transport: new MemoryTransport(hub, latency), room: 'r', user: { name }, base })
    rooms.push(collab)
    return { ...x, collab }
  }
  type Copy = Awaited<ReturnType<typeof join>>

  async function idle(...copies: Copy[]) {
    for (let i = 0; i < 1000; i++) {
      await Bun.sleep(2)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }

  /** every copy shows, saves and fingerprints the same document */
  async function same(copies: Copy[]): Promise<string> {
    await idle(...copies)
    const now = await check(copies[0])
    const digest = await copies[0].client.call('collab.digest')
    const xml = await bodyOf(await copies[0].client.call('save'))
    for (const c of copies.slice(1)) {
      expect(await check(c)).toBe(now)
      expect(idsOf(c.st.blocks)).toEqual(idsOf(copies[0].st.blocks))
      expect(await c.client.call('collab.digest')).toBe(digest)
      expect(await bodyOf(await c.client.call('save'))).toBe(xml)
    }
    return now
  }

  async function snapshot(hub: CollabHub, src: Blob, copy: Copy) {
    const open = () => DocumentClient.open(src, { worker: false })
    const server = await open()
    clients.push(server)
    const snap = await compact(server, { batches: hub.rooms.get('r')!.log, fresh: open })
    expect(await server.call('collab.digest')).toBe(await copy.client.call('collab.digest'))
    return snap
  }

  test('two change the table and the list before it at once, undo; one joins later', async () => {
    const src = await doc(li('one') + li('two') + T([para('x') + T([li('inner')]) + li('y')], [boxed('z', li('box'))]) + li('after'))
    for (const first of [0, 1]) {
      const hub = new CollabHub()
      // (the one with the longer way comes second at the hub)
      const [a, b] = [await join(hub, src, 'a', () => (first ? 6 : 0)), await join(hub, src, 'b', () => (first ? 0 : 6))]
      await idle(a, b)
      op(a, '2.0.0', 'rowBelow')
      b.ed.setPara({ list: 'none' }, {}, select(b, '0'))
      expect(await same([a, b])).toBe('one 1.two [x/[2.inner]/3.y;;z(4.box)] 5.after')
      a.ed.undo()
      expect(await same([a, b])).toBe('one 1.two [x/[2.inner]/3.y;z(4.box)] 5.after')
      op(a, '2.0.0', 'delTable')
      expect(await same([a, b])).toBe('one 1.two 2.after')
      // the numbers changed while the table was away
      b.ed.undo()
      expect(await same([a, b])).toBe('1.one 2.two 3.after')
      a.ed.undo()
      const now = '1.one 2.two [x/[3.inner]/4.y;z(5.box)] 6.after'
      expect(await same([a, b, await join(hub, src, 'c')])).toBe(now)
      for (const c of rooms.splice(0)) c.close()
    }
  })

  test('one joins from a snapshot: of a list changed before the table, of the table changed', async () => {
    const src = await doc(li('one') + li('two') + T([para('x') + T([li('inner')]) + para('y')]) + boxed('z', li('box')) + li('after'))
    const hub = new CollabHub()
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    const next = async (now: string, name: string) => {
      expect(await same([a, b])).toBe(now)
      const snap = await snapshot(hub, src, a)
      expect(hub.snapshot('r', snap)).toBe(true)
      expect(await same([a, b, await join(hub, src, name, () => 0, snap.seq)])).toBe(now)
    }
    a.ed.setPara({ list: 'none' }, {}, select(a, '0'))
    await next('one 1.two [x/[2.inner]/y] z(3.box) 4.after', 'c')
    op(b, '2.0.0', 'rowBelow')
    await next('one 1.two [x/[2.inner]/y;] z(3.box) 4.after', 'd')
    op(b, '2.0.0', 'delRow')
    await next('one 1.two [] z(2.box) 3.after', 'e')
  })

  test('a paragraph with a text box split by two at once: the box once, under an id that is the same for all', async () => {
    const p = `<w:p><w:r><w:t>abc</w:t></w:r>${box(li('in'))}</w:p>`
    for (const cell of [true, false])
      for (const first of [0, 1]) {
        const src = await doc(li('one') + (cell ? T([p]) : p) + li('last'))
        const hub = new CollabHub()
        const [a, b] = [await join(hub, src, 'a', () => (first ? 6 : 0)), await join(hub, src, 'b', () => (first ? 0 : 6))]
        await idle(a, b)
        if (cell) op(a, '1.0.0', 'rowBelow')
        await same([a, b])
        const pa = cell ? '1.0.0.0' : '1'
        opEnter(a.ed, select(a, pa, undefined, 1))
        opEnter(b.ed, select(b, pa, undefined, 2))
        await idle(a, b)
        const c = await join(hub, src, 'c')
        // (in the body the engine counts the box once, wherever and however often it stands: as before)
        if (!cell) {
          await idle(a, b, c)
          for (const x of [a, b, c]) expect(idsOf(x.st.blocks)).toEqual([...new Set(idsOf(a.st.blocks))])
        } else {
          // (the two Enters are both made of the one paragraph: its box is in the last of the three)
          expect(await same([a, b, c])).toBe('1.one [a/b/c(2.in);] 3.last')
          a.ed.undo()
          await same([a, b, c])
          b.ed.undo()
          await same([a, b, c])
          a.ed.redo()
          await same([a, b, c, await join(hub, src, 'd')])
        }
        for (const r of rooms.splice(0)) r.close()
      }
  })

  test('random edits of two at once: the same document and numbers for both, and one who joins later', async () => {
    for (let seed = 1; seed <= (SEEDS || 10); seed++) {
      const rnd = random(seed)
      const slow = random(seed + 99)
      const src = await doc(randomBody(rnd))
      const hub = new CollabHub()
      const [a, b] = [await join(hub, src, 'a', () => slow() * 6), await join(hub, src, 'b', () => slow() * 6)]
      await idle(a, b)
      const steps = [`seed ${seed}: ${shown(a)}`]
      for (let i = 0; i < 8; i++) {
        const x = rnd() < 0.5 ? a : b
        steps.push(`${x === a ? 'a' : 'b'}: ${randomStep(x, rnd)} → ${shown(x)}`)
        if (rnd() < 0.5) await Bun.sleep(rnd() * 8)
      }
      try {
        await same([a, b, await join(hub, src, 'c')])
      } catch (e) {
        throw new Error(`${steps.join('\n')}\n${(e as Error).message}`)
      }
      for (const c of rooms.splice(0)) c.close()
    }
  }, 120_000)
})
