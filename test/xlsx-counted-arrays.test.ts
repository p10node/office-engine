/**
 * COUNTIF, SUMIF and AVERAGEIF over values that are worked out first. What they are written as gives what the function
 * itself gives for cells that hold those values.
 */
import { expect, test } from 'bun:test'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const N = 8
const HELD: CellSpec[][] = [
  [45000, 'a1', 5, 'x', 3],
  [46050, '84', -3, '84', 4.5],
  [46100, 'B2', 8, 'Y', 'none'],
  ['Date', '84c', 't', 'x ', 1],
  [0, ' 84', true, '', -2],
  [46387.75, 'a', 0.1, '=5', 7],
  [46400, '8', 0.3, 'true', true],
  [-5, '-3', 2, '5', 11],
]

/** what is counted, of row 1: `#` stands for the rows */
const VALUES = [
  'YEAR(A#)', 'MONTH(A#)', 'A#*2', 'C#*3', '-C#', 'C#%', 'INT(C#)', 'LEN(B#)', 'VALUE(B#)', 'IFERROR(YEAR(A#),0)', 'ABS(C#)+1', 'MOD(A#,7)', 'ROUND(C#,0)',
  'LEFT(B#,1)', 'LEFT(B#,2)', 'UPPER(D#)', 'B#&D#', 'TRIM(B#)', 'TEXT(A#,"yyyy-mm")', 'TEXT(A#,"yyyy")', 'RIGHT(D#,1)', 'IF(C#>2,"yes","no")', 'SUBSTITUTE(B#,"8","")',
  'ISNUMBER(A#)', 'C#>2', 'EXACT(D#,"x")', 'A#=B#',
]
const CRITERIA = ['2026', '"2026"', '">2025"', '"<=2026"', '"<>2026"', '"=2026"', '8', '"8"', '"84"', '"<>84"', '"<>8"', '-3', '"-3"', '0', '"0"', '"<>0"', '">=0"', '0.3', '"0.3"', '"<1.5"', '"a"', '"A1"', '"<>a"', '"=a"', '"x"', '"y"', '"<>x"', '"yes"', '"2026-01"', '"=2026-01"', '"1"', '1', 'TRUE', '"TRUE"', '"<>TRUE"', 'FALSE', '"true"', '2*3-4', '">"&2*4', '"<>"&-3', '"<="&2026', 'YEAR(TODAY())', '">"&TODAY()', 'DATE(2026,1,28)', '1+1', '""', '"<>"', '"="', '"a*"', '"#N/A"', '">a"', 'B1', '"5"', '"=5"', '" 84"', '"008"', '"1e1"', '"12:00"']

const setUp = async () => openBook(await book({ sheets: [{ name: 'S', rows: rows(HELD) }] }))

test('a count, a sum and an average over worked-out values are those of cells that hold them', async () => {
  const o = await setUp()
  // the values, each in a cell of its own, from column H on
  for (const [i, v] of VALUES.entries()) for (let r = 1; r <= N; r++) await o.set(0, `${String.fromCharCode(72 + (i % 18))}${20 * Math.floor(i / 18) + r}`, '=' + v.replaceAll('#', String(r)))
  let written = 0
  const wrong: string[] = []
  for (const [i, v] of VALUES.entries()) {
    const at = 20 * Math.floor(i / 18)
    const col = String.fromCharCode(72 + (i % 18))
    const cells = `${col}${at + 1}:${col}${at + N}`
    const range = v.replace(/([A-D])#/g, `$11:$1${N}`)
    for (const c of CRITERIA)
      for (const f of ['COUNTIF(@)', 'SUMIF(@)', 'SUMIF(@,E1:E8)', 'AVERAGEIF(@,E1:E8)', 'AVERAGEIF(@)']) {
        await o.set(0, 'F1', '=' + f.replace('@', `${range},${c}`))
        const now = (await o.formula(0, 0, 5)) ?? ''
        // (not written in another way: refused where it is typed)
        if (now === '' || /(?:COUNT|SUM|AVERAGE)IF\(/.test(now)) continue
        written++
        await o.set(0, 'F2', '=' + f.replace('@', `${cells},${c}`))
        const [got, want] = [await o.shown(0, 0, 5), await o.shown(0, 1, 5)]
        if (got !== want) wrong.push(`${f.replace('@', `${range},${c}`)}: ${got}, the cells say ${want} | ${now}`)
      }
  }
  expect(wrong).toEqual([])
  expect(written).toBeGreaterThan(2500)
}, 60_000)
