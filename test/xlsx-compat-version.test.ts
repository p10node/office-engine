/** Excel's Compatibility Version: whether a character of two UTF-16 units (most emoji) is one or two to LEN and the like (#1691) */
import { expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { BlockOut, BookOp } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

/** the extension Excel writes ([MS-XLSX] 2.2.4.11) */
const ext = (version: string, uri = '{D14903EA-33C4-47F7-8F05-3474C54BE107}') =>
  `<extLst><ext xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}"><x15:workbookPr chartTrackingRefBase="1"/></ext>` +
  `<ext xmlns:xcv="http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion" uri="${uri}">${version}</ext></extLst>`
const VERSION_1 = ext('<xcv:version setVersion="1"/>')
const VERSION_2 = ext('<xcv:version warnBelowVersion="2" setVersion="2"/>')
/** what it says of itself: its texts, and a formula for each of what was wrong (`[formula, in version 1, in version 2]`) */
const CASES: [string, string, string][] = [
  ['LEN(A1)', '5', '4'],
  ['LEFT(A1,1)', '\ud83d', '👍'],
  ['RIGHT(A2,1)', '\udf89', '🎉'],
  ['FIND("ok",A1)', '4', '3'],
  ['MID(A1,3,2)', ' o', 'ok'],
  ['REPLACE(A1,1,1,"-")', '-\udc4d ok', '- ok'],
  ['SEARCH("OK",A1)', '4', '3'],
  // (a flag is two characters, a skin color one of its own, as is what makes a sign an emoji; a rare Chinese character is one)
  ['LEN("🇫🇷")', '4', '2'], ['LEN("👍🏽")', '4', '2'], ['LEN("✔️")', '2', '2'], ['LEN("𠮷野家")', '4', '3'], ['LEN("plain")', '5', '5'],
  ['LEFT(A1,FIND(" ",A1)-1)', '👍', '👍'], ['MID(A1,FIND(" ",A1)+1,9)', 'ok', 'ok'], ['RIGHT(A2,LEN(A2)-FIND(" ",A2))', '🎉', '🎉'], ['REPLACE(A2,6,LEN("🎉"),"!")', 'done !', 'done !'],
  ['LEFT("a👍b👍c",4)', 'a👍b', 'a👍b👍'], ['LEFT("👍👍",0)', '', ''], ['LEFT("👍👍",9)', '👍👍', '👍👍'], ['RIGHT("👍👍",9)', '👍👍', '👍👍'], ['MID("👍👍",9,1)', '', ''],
  ['FIND("👍",A3,2)', '4', '3'], ['FIND("",A3,4)', '4', '4'], ['IFERROR(FIND("",A3,7),"none")', '7', 'none'], ['IFERROR(FIND("x",A3),"none")', 'none', 'none'],
  // `?` is one unit in both versions, a place is that of a character: so in two workbooks Excel computed ("A😀B")
  ['SEARCH("?-",A3)', '2', '#VALUE!'], ['SEARCH("??👍",A3)', '2', '#VALUE!'], ['SEARCH("?b","A😀B")', '3', '#VALUE!'], ['SEARCH("??b","A😀B")', '2', '2'], ['SEARCH("-*b",A3)', '3', '2'], ['SEARCH("B",A3)', '6', '4'],
  ['SUMPRODUCT(LEN(A1:A3))', '18', '14'], ['SUM(LEN({"👍","a"}))', '3', '2'],
  // what counts otherwise, or not at all
  ['LENB(A1)', '5', '5'], ['UNICODE(A1)', '128077', '128077'], ['SUBSTITUTE(A1,"👍","x")', 'x ok', 'x ok'], ['TEXTBEFORE(A3,"-")', '👍', '👍'],
]
const grid: (CellSpec | null)[][] = [['👍 ok'], ['done 🎉'], ['👍-👍b']]

const open = (after: string) =>
  book({ sheets: [{ name: 'S', rows: rows([...grid, ...CASES.map(([f]) => [null, { f }])]) }, { name: 'T', rows: rows([[{ f: 'LEN(S!A1)' }]]) }], calcPr: `<calcPr calcId="191029" fullCalcOnLoad="1"/>${after}` })

async function opened(blob: Blob) {
  const o = await openBook(blob)
  // (the formulas are computed a moment after the sheets are read)
  while (!o.events.some((e) => e.event === 'xlsx:progress' && e.data.recalc)) await new Promise((r) => setTimeout(r, 5))
  return o
}

/** what the formulas give as the file is opened, and typed anew */
async function given(after: string) {
  const o = await opened(await open(after))
  const loaded = []
  for (let i = 0; i < CASES.length; i++) loaded.push(await o.shown(0, i + 3, 1))
  for (const [i, [f]] of CASES.entries()) await o.set(0, `D${i + 1}`, `=${f}`)
  const typed = []
  for (let i = 0; i < CASES.length; i++) typed.push(await o.shown(0, i, 3))
  return { loaded, typed }
}

test('version 2 counts a pair of units as one character, in all that counts characters', async () => {
  const want = CASES.map(([f, , two]) => `${f} ${two}`)
  const { loaded, typed } = await given(VERSION_2)
  expect(CASES.map(([f], i) => `${f} ${loaded[i]}`)).toEqual(want)
  expect(CASES.map(([f], i) => `${f} ${typed[i]}`)).toEqual(want)
})

test('version 1, and a workbook that says none, counts two, as before', async () => {
  const want = CASES.map(([f, one]) => `${f} ${one}`)
  for (const after of ['', VERSION_1]) {
    const { loaded, typed } = await given(after)
    expect(CASES.map(([f], i) => `${f} ${loaded[i]}`)).toEqual(want)
    expect(CASES.map(([f], i) => `${f} ${typed[i]}`)).toEqual(want)
  }
})

test('which version it is: what `setVersion` of the extension says, a later one has the changes of 2', async () => {
  const length = async (after: string) => (await opened(await open(after))).shown(0, 3, 1)
  const two = [VERSION_2, ext('<xcv:version setVersion="3"/>'), VERSION_2.replaceAll('xcv:', 'v:').replace('xmlns:xcv', 'xmlns:v')]
  const one = [VERSION_1, ext('<xcv:version/>'), ext('<xcv:version warnBelowVersion="2"/>'), ext('<xcv:version setVersion=""/>'), ext('<xcv:version setVersion="x"/>'), ext(''), ext('<xcv:version setVersion="2"/>', '{00000000-33C4-47F7-8F05-3474C54BE107}')]
  for (const x of two) expect([x, await length(x)]).toEqual([x, '4'])
  for (const x of one) expect([x, await length(x)]).toEqual([x, '5'])
})

test('it is kept in the saved file, whatever is done to the sheets and the names, and read there again', async () => {
  const o = await opened(await open(VERSION_2))
  const ops: BookOp[] = [{ op: 'add', name: 'New' }, { op: 'rename', index: 0, name: 'First' }, { op: 'move', from: 1, to: 0 }, { op: 'delete', index: 2 }]
  for (const op of ops) await o.engine.call('xlsx.bookOp', [op])
  await o.set(0, 'B1', '=LEN(First!A2)')
  const saved = await o.save()
  expect(await saved.text('xl/workbook.xml')).toContain(VERSION_2)
  const again = await opened(saved.blob)
  expect(again.info.xlsx.sheets.map((x: { name: string }) => x.name)).toEqual(['T', 'First'])
  expect([await again.shown(0, 0, 0), await again.shown(0, 0, 1), await again.shown(1, 3, 1)]).toEqual(['4', '6', '4'])
})

test('a conditional format counts as the workbook does', async () => {
  const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFCC00"/></patternFill></fill></dxf></dxfs></styleSheet>'
  const tail =
    '<conditionalFormatting sqref="A1:A2"><cfRule type="beginsWith" dxfId="0" priority="1" operator="beginsWith" text="👍"><formula>LEFT(A1,LEN("👍"))="👍"</formula></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="C1:C2"><cfRule type="expression" dxfId="0" priority="2"><formula>LEN(C1)=2</formula></cfRule></conditionalFormatting>'
  const marked = async (after: string) => {
    const o = await openBook(await book({ styles, sheets: [{ name: 'S', rows: rows([['👍 ok', null, '👍'], ['ok 👍', null, '👍👍']]), tail }], calcPr: after }))
    const b = (await o.engine.call('xlsx.block', [0, 0, 2, true])) as BlockOut
    return b.rows.flatMap((r) => (r.cf ?? []).map(([c]) => 'ABC'[c] + (r.r + 1)))
  }
  expect(await marked(VERSION_1)).toEqual(['A1', 'C1'])
  expect(await marked(VERSION_2)).toEqual(['A1', 'C2'])
})

test('the copies of a room count alike, and so does one that joins from a snapshot', async () => {
  const hub = new CollabHub()
  const src = await open(VERSION_2)
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  const join = async (name: string, file: Blob, base = 0) => {
    const client = await DocumentClient.open(file, { worker: false })
    for (const s of client.info.xlsx!.sheets) await client.call('xlsx.load', s.index)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base }) }
  }
  const settle = async (cs: { collab: Collab }[]) => {
    for (let i = 0; i < 1000; i++) {
      await sleep(5)
      await Promise.all(cs.map((c) => c.collab.session.idle()))
      if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const copies = [await join('Ann', src), await join('Bob', src)]
  await settle(copies)
  await copies[0].client.call('xlsx.set', 0, [{ r: 0, c: 3, input: '=LEN(A1)&MID(A1,3,9)' }])
  await copies[1].client.call('xlsx.set', 0, [{ r: 1, c: 3, input: '=REPLACE(A2,6,1,"!")&FIND("ok",A1)' }])
  await settle(copies)
  const server = await DocumentClient.open(src, { worker: false })
  const snap = await compact(server, { batches: hub.rooms.get('r')!.log })
  const file = await server.call('save')
  server.destroy()
  expect(hub.snapshot('r', snap)).toBe(true)
  copies.push(await join('Cat', file, snap.seq))
  await settle(copies)
  await copies[2].client.call('xlsx.set', 0, [{ r: 2, c: 3, input: '=LEFT(A3,3)&RIGHT(A3,2)' }])
  await settle(copies)
  for (const { client, collab } of copies) {
    const b = await client.call('xlsx.block', 0, 0, 4)
    expect(b.rows.slice(0, 3).map((r) => r.cells.find((c) => c[0] === 3)?.[1])).toEqual(['4ok', 'done !3', '👍-👍👍b'])
    collab.close()
    client.destroy()
  }
})
