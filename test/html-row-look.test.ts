/** What a table, a part of it and a row say of the text of their cells: in HTML files, mail messages and pastes, and in what a save writes (#1362). */
import { describe, expect, test } from 'bun:test'
import { htmlToParas } from '../src/core/html'
import { saveHtml } from '../src/core/htmlcheck'
import { Engine } from '../src/core/worker/engine'
import { docxBodyHtml } from '../src/react/file/text'

async function blocksOf(text: string, name = 'a.html'): Promise<any[]> {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new TextEncoder().encode(text), { name })
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
}
const mail = (body: string) => `Subject: s\nFrom: a@example.com\nMIME-Version: 1.0\nContent-Type: text/html; charset=utf-8\n\n<html><body>${body}</body></html>\n`
const cellsIn = (blocks: any[]): any[] => blocks.filter((b) => b.t === 'tbl').flatMap((b) => b.rows.flatMap((r: any) => r.cells))
/** each cell of the tables: fill, then text with what its runs say */
const told = (cells: any[]) =>
  cells.map((c) => [c.shd ?? c.fill ?? '', ...(c.blocks ?? c.paras).flatMap((p: any) => (p.runs as any[]).filter((r) => r.text).map((r) => {
    const s = r.s ?? r
    return [r.text, s.color, s.b && 'b', s.i && 'i', s.sz && s.sz !== 11 && `${s.sz}`, (s.hl ?? s.shd) && `on ${s.hl ?? s.shd}`].filter(Boolean).join(' ')
  }))].join('|'))
const html = async (src: string) => told(cellsIn(await blocksOf(src)))
/** a message's tables, but the one that says who wrote it */
const body = async (src: string) => told(cellsIn((await blocksOf(mail(src), 'a.eml')).filter((b, i) => i > 1 || (i && b.t !== 'tbl'))))
const pasted = (src: string, cells: boolean) => told(htmlToParas(src, false, { tables: true, paste: true, cells }).flatMap((p) => p.table?.flat() ?? []))
async function saved(src: string, change: (blocks: any[]) => void): Promise<string> {
  const blocks = await blocksOf(src)
  change(blocks)
  const { text, lost } = await saveHtml(src, blocks, (t) => docxBodyHtml([t]), new Map(), blocksOf)
  expect(lost).toEqual([])
  return text
}
const typed = (src: string, cell: number, text: string) =>
  saved(src, (blocks) => {
    const runs = cellsIn(blocks)[cell].blocks[0].runs
    runs[runs.length - 1].text += text
  })

const PRICES =
  '<!DOCTYPE html>\n<html><body style="color:#333333">\n<table>\n<tr style="background:#1b6e4f;color:#ffffff"><th>Item</th><th>Price</th></tr>\n<tr><td>Chair</td><td>120</td></tr>\n</table>\n</body></html>\n'

describe('what a row says of the text of its cells', () => {
  test('the table of the report: white on green in a page, a message and a paste', async () => {
    const want = ['#1b6e4f|Item #ffffff', '#1b6e4f|Price #ffffff', '|Chair #333333', '|120 #333333']
    expect(await html(PRICES)).toEqual(want)
    const table = PRICES.slice(PRICES.indexOf('<table>'), PRICES.indexOf('</body>'))
    expect(await body(`<div style="color:#333333">${table}</div>`)).toEqual(want)
    // (a header cell is bold in a paste)
    expect(pasted(table, true)).toEqual(want.map((x) => x.replace(' #333333', '').replace('#ffffff', '#ffffff b')))
    // (into cells of a document, which keep their own background: white text brings the one it is read on)
    expect(pasted(table, false)).toEqual(['#1b6e4f|Item #ffffff b on #1b6e4f', '#1b6e4f|Price #ffffff b on #1b6e4f', '|Chair', '|120'])
  })

  test('typed into the header, the text is white and has no color of its own in the file', async () => {
    expect(await typed(PRICES, 0, ' in stock')).toBe(PRICES.replace('Item', 'Item in stock'))
  })

  test('table, part, row and cell: the innermost that says something counts', async () => {
    const src =
      '<table style="color:#0066cc"><thead style="color:#ffffff;background:#1b6e4f;font-weight:bold"><tr><td>a</td><td style="font-weight:normal;color:#ffff00">b</td></tr></thead>' +
      '<tbody style="font-style:italic"><tr><td>c</td></tr><tr style="color:#008000;font-size:20px;font-style:normal"><td>d</td><td style="background:#eeeeee">e</td></tr></tbody></table>'
    const want = ['#1b6e4f|a #ffffff b', '#1b6e4f|b #ffff00', '|c #0066cc i', '|d #008000 15', '#eeeeee|e #008000 15']
    expect((await html(src)).filter(Boolean)).toEqual(want)
    expect((await body(src)).filter(Boolean)).toEqual(want)
    expect(pasted(src, true)).toEqual(want)
  })

  test('light text is not left without the dark background of its table', async () => {
    const src = '<table style="background:#000080"><tr style="color:#ffffff"><td>a</td></tr><tr style="background:#ffffff"><td>b</td></tr></table>'
    expect(await html(src)).toEqual(['#000080|a #ffffff', '#ffffff|b'])
    expect(await body(src)).toEqual(['|a #ffffff on #000080', '#ffffff|b'])
    expect(pasted(src, true)).toEqual(['#000080|a #ffffff', '#ffffff|b'])
    expect(pasted(src, false)).toEqual(['#000080|a #ffffff on #000080', '#ffffff|b'])
    // (dark text is read without)
    expect(pasted('<table><tr style="background:#ffff00"><td>a</td><td style="background:#ffe4b5">b</td></tr></table>', false)).toEqual(['#ffff00|a', '#ffe4b5|b on #ffe4b5'])
    expect(await typed(src, 0, 'Z')).toBe(src.replace('>a<', '>aZ<'))
  })

  test('a row says how its cells are aligned', async () => {
    const src = '<table><thead align="right"><tr><td>a</td></tr></thead><tr align="center"><td>b</td></tr><tr style="text-align:right"><td align="left">c</td></tr></table>'
    expect(cellsIn(await blocksOf(src)).map((c) => c.blocks[0].ps?.align ?? '')).toEqual(['right', 'center', 'left'])
    expect(await typed(src, 1, 'Z')).toBe(src.replace('>b<', '>bZ<'))
  })

  test('a table in a cell, which is read as lines, keeps the look of its rows', async () => {
    const src = '<table><tr style="color:#ff0000"><td>a<table><tr style="color:#008000;background:#ffff00"><td>b</td></tr></table></td></tr></table>'
    expect(await html(src)).toEqual(['|a #ff0000|b #008000 on #ffff00'])
    expect(await saved(src, (blocks) => (cellsIn(blocks)[0].blocks[1].runs[0].text += 'Z'))).toBe(src.replace('>b<', '>bZ<'))
  })
})

describe('a save that changes nothing', () => {
  test('keeps a background no highlight has the color of, in a row, a part or a table with one', async () => {
    const mark = '<span style="background:#1b6e4f">b</span>'
    for (const src of [
      `<table><thead><tr style="background-color:#ffe4b5"><td>a ${mark}</td></tr></thead></table>`,
      `<table><tbody style="background-color:#ffe4b5"><tr><td>a ${mark}</td></tr></tbody></table>`,
      `<table style="background-color:#ffe4b5"><tr><td>a ${mark}</td></tr></table>`,
    ])
      expect(await saved(src, () => {})).toBe(src)
  })

  test('keeps the tags of a table in a cell', async () => {
    const src = '<table><tr style="background-color:#ffe4b5"><td>a<table><tr><th style="background-color:rgb(1, 2, 3)">b</th></tr></table></td></tr></table>'
    expect(await saved(src, () => {})).toBe(src)
  })
})

describe('tables made by chance', () => {
  let seed = 1362
  const rnd = () => {
    seed = (seed + 0x6d2b79f5) | 0
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
  const pick = <T,>(from: readonly T[]): T => from[Math.floor(rnd() * from.length)]
  interface Said { color?: string; back?: string; b?: boolean; i?: boolean }
  const said = (): Said => ({
    ...(rnd() < 0.4 ? { color: pick(['#ff0000', '#ffffff', '#008000', '#123456']) } : {}),
    ...(rnd() < 0.3 ? { back: pick(['#1b6e4f', '#eeeeee', '#000080', '#ffe4b5']) } : {}),
    ...(rnd() < 0.2 ? { b: rnd() < 0.7 } : {}),
    ...(rnd() < 0.2 ? { i: rnd() < 0.7 } : {}),
  })
  const attrs = (s: Said) => {
    const css = [s.color && `color:${s.color}`, s.back && `background:${s.back}`, s.b !== undefined && `font-weight:${s.b ? 'bold' : 'normal'}`, s.i !== undefined && `font-style:${s.i ? 'italic' : 'normal'}`].filter(Boolean)
    return css.length ? ` style="${css.join(';')}"` : ''
  }

  test('each cell looks as the elements around it say, and a letter typed changes nothing else', async () => {
    const seen = new Set<string>()
    for (let n = 0; n < 120; n++) {
      const want: string[] = []
      const letters = () => 'c' + want.length
      const around = [said(), said()]
      // (the page around the table: no background, which the text shows itself)
      delete around[0].back
      const cell = (row: Said[], tag: string) => {
        const own = said()
        const look = Object.assign({}, ...[...row, own].map((s) => ({ ...s }))) as Said
        const text = letters()
        want.push(`${look.back ?? ''}|${text}${look.color ? ' ' + look.color : ''}${look.b ? ' b' : ''}${look.i ? ' i' : ''}`)
        return `<${tag}${attrs(own)}>${text}</${tag}>`
      }
      const wide = 1 + Math.floor(rnd() * 3)
      const row = (up: Said[]) => {
        const own = said()
        return `<tr${attrs(own)}>${Array.from({ length: wide }, () => cell([...up, own], pick(['td', 'td', 'th']))).join('')}</tr>`
      }
      const parts = Array.from({ length: 1 + Math.floor(rnd() * 3) }, () => {
        const own = said()
        const tag = pick(['thead', 'tbody', 'tfoot', ''])
        const from = want.length
        const text = tag ? `<${tag}${attrs(own)}>${row([...around, own])}${row([...around, own])}</${tag}>` : row(around)
        return { tag, text, cells: want.slice(from) }
      })
      const src = `<div${attrs(around[0])}><table${attrs(around[1])}>${parts.map((p) => p.text).join('\n')}</table></div>`
      seen.add(src)
      // (the first head stands above the other parts, the first foot below them)
      const [head, foot] = ['thead', 'tfoot'].map((tag) => parts.find((p) => p.tag === tag))
      const place = (p: (typeof parts)[number]) => (p === head ? 0 : p === foot ? 2 : 1)
      const stands = [...parts].sort((a, b) => place(a) - place(b)).flatMap((p) => p.cells)
      expect(await html(src)).toEqual(stands)
      const at = Math.floor(rnd() * want.length)
      expect(await typed(src, stands.indexOf(want[at]), 'Z')).toBe(src.replace(`>c${at}<`, `>c${at}Z<`))
    }
    expect(seen.size).toBeGreaterThan(110)
  }, 60_000)
})

describe('cells on a page that has a background of its own', () => {
  const page = (table: string) => `<body style="background:#f4f4f4">\n<p>intro</p>\n${table}\n</body>\n`

  test('the text has the background of its cell, not of the page, and typing writes none into the file', async () => {
    for (const table of ['<table><tr><td style="background:#1a1a2e;color:#ffffff">white</td></tr></table>', '<table><tr style="background:#1a1a2e;color:white"><td>white</td></tr></table>', '<table bgcolor="#1a1a2e"><tr><td><font color="white">white</font></td></tr></table>']) {
      const src = page(table)
      expect([table, (await html(src))[0]]).toEqual([table, '#1a1a2e|white #ffffff on #1a1a2e'])
      expect(await typed(src, 0, 'r')).toBe(src.replace('>white<', '>whiter<'))
    }
  })

  test('light text in a `bgcolor` cell of a table inside a cell keeps that background', async () => {
    const src = '<table><tr><td><table><tr><td bgcolor="navy"><font color="white">w</font></td></tr></table></td></tr></table>\n'
    expect(await html(src)).toEqual(['|w #ffffff on #000080'])
    expect(await html(page(src))).toEqual(['|w #ffffff on #000080'])
  })
})

test('a number of a color that is very long and wrong is given up at once', async () => {
  const at = performance.now()
  expect(await html(`<table><tr><td style="color:rgb(${'1'.repeat(100_000)}x,0,0)">a</td></tr></table>`)).toEqual(['|a'])
  expect(performance.now() - at).toBeLessThan(3000)
})
