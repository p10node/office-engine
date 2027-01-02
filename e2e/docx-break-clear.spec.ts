/** The line after a text wrapping break stands below the floating objects at its side, on screen where the PDF has it (#1627) */
import { expect, test } from 'bun:test'
import { rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { BlobSource } from '../src/core/source'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, type DocxParts } from '../test/docx-builder'
import { floatParts, floatPicture, type Anchor } from '../test/floats-fixtures'
import { buildFont } from '../test/font-tables'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser({ args: ['--font-render-hinting=none'] })

const CODES = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const FONT = buildFont({ family: 'Line Test', advances: [500, ...CODES.map((c) => (c === 32 ? 250 : 380 + ((c * 67) % 290)))], chars: CODES.map((c, i) => [c, i + 1]), hhea: [930, -240, 90], win: [930, 240], typo: [930, -240, 90] })
const WORDS = 'the of a water average treaty voyage office file final define report answer latter yellow tone area early later count total note list page line same as'.split(' ')
const words = (n: number, from = 0) => Array.from({ length: n }, (_, i) => WORDS[(from * 7 + i * 5) % WORDS.length]).join(' ')
const t = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const br = (clear?: string, type = true) => `<w:r><w:br${type ? ' w:type="textWrapping"' : ''}${clear ? ` w:clear="${clear}"` : ''}/></w:r>`
const p = (runs: string, pPr = '') => `<w:p><w:pPr><w:spacing w:before="120" w:after="80"/>${pPr}</w:pPr>${runs}</w:p>`
const square = '<wp:wrapSquare wrapText="bothSides"/>'
const pic = (a: Partial<Anchor> = {}) => floatPicture({ w: 4, h: 4, x: 0, wrap: square, ...a })
const right = (a: Partial<Anchor> = {}) => pic({ hAlign: 'right', ...a })
const ownPage = '<w:pageBreakBefore/>'
const cell = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
const table = (...cells: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="${cells.length * 4500}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${cells.map(() => '<w:gridCol w:w="4500"/>').join('')}</w:tblGrid><w:tr>${cells.map((c) => cell(c).replace('6000', '4500')).join('')}</w:tr></w:tbl>`
const SECT = (extra = '') => `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>${extra}`

interface Line {
  page: number
  t: string
  x: number
  y: number
}

const CASES: Record<string, { body: string; sect?: string }> = {
  all: { body: p(pic() + t('Beside it.') + br('all') + t(`Below ${words(40)}`)) + p(t(words(30, 1))) },
  left: { body: p(pic() + t('Beside it.') + br('left') + t(`Below ${words(40)}`)) + p(t(words(30, 1))) },
  'right, picture at the left': { body: p(pic() + t('Beside it.') + br('right') + t(`Still beside ${words(40)}`)) + p(t(words(30, 1))) },
  'right, picture at the right': { body: p(right() + t('Beside it.') + br('right') + t(`Below ${words(40)}`)) + p(t(words(30, 1))) },
  none: { body: p(pic() + t('Beside it.') + br('none') + t(`Beside ${words(40)}`)) + p(t(words(30, 1))) },
  plain: { body: p(pic() + t('Beside it.') + br() + t(`Beside ${words(40)}`)) + p(t(words(30, 1))) },
  'short paragraphs beside the picture': { body: p(pic() + t('One.') + br('none') + t('Two.')) + p(t('Three.')) + p(t('Four.') + br() + t('Five.')) + p(t(words(60, 1))) },
  'without a type': { body: p(pic() + t('Beside it.') + br('all', false) + t(`Below ${words(40)}`)) },
  'no picture': { body: p(t('One.') + br('all') + t(`Next ${words(40)}`)) + p(t(words(30, 1))) },
  'two sides, left': { body: p(pic({ h: 3 }) + right({ h: 6 }) + t('Between.') + br('left') + t(`Below the left one ${words(50)}`)) + p(t(words(60, 1))) },
  'two sides, right': { body: p(pic({ h: 6 }) + right({ h: 3 }) + t('Between.') + br('right') + t(`Below the right one ${words(50)}`)) + p(t(words(60, 1))) },
  'two sides, all': { body: p(pic({ h: 3 }) + right({ h: 6 }) + t('Between.') + br('all') + t(`Below both ${words(50)}`)) + p(t(words(60, 1))) },
  'two pictures, one far below': { body: p(pic({ h: 2 }) + pic({ h: 2, y: 6 }) + t('Beside the first.') + br('all') + t(`Between them ${words(110)}`)) + p(t(words(60, 1))) },
  'several breaks': { body: p(pic({ h: 2 }) + pic({ h: 2, y: 4 }) + t('Beside the first.') + br('all') + t('Between.') + br('all') + t('Next.') + br('all') + t(`More ${words(20)}`) + br('all') + t(`Last ${words(40)}`)) + p(t(words(60, 1))) },
  'in one run with tabs and other text': { body: p(pic() + `<w:r><w:tab/><w:t>One</w:t><w:br/><w:tab/><w:t>Two</w:t><w:tab/><w:t>more</w:t><w:br w:type="textWrapping" w:clear="all"/><w:tab/><w:t xml:space="preserve">Below ${words(30)}</w:t></w:r>`) + p(t(words(30, 1))) },
  'many breaks': { body: p(Array.from({ length: 14 }, (_, i) => pic({ w: 2, h: 0.7, y: i * 1.5 })).join('') + Array.from({ length: 14 }, (_, i) => t(`Number ${i}`) + br('all')).join('') + t(`Last ${words(40)}`)) + p(t(words(60, 1))) },
  'a break in the text of lines': { body: p(pic() + t(words(25)) + br('all') + t(`Below ${words(40)}`)) + p(t(words(30, 1))) },
  'at the end of the paragraph': { body: p(pic() + t('Beside it.') + br('all')) + p(t(`Next ${words(30, 1)}`)) },
  'empty lines after it': { body: p(pic() + t('Beside it.') + br('all') + br('all') + br() + t(`Third line ${words(30)}`)) + p(t(`Next ${words(30, 1)}`)) },
  'in the next paragraph': { body: p(pic() + t('Holds it.')) + p(t('Beside it.') + br('all') + t(`Below ${words(40)}`)) + p(t(words(30, 1))) },
  'indents and right to left': { body: p(right() + t('Beside it') + br('right') + t(`Below ${words(40)}`), '<w:bidi/><w:ind w:left="400" w:right="300" w:firstLine="300"/>') + p(t(words(30, 1))) },
  'a hanging indent': { body: p(pic() + t('Beside it.') + br('all') + t(`Below ${words(40)}`), '<w:ind w:left="600" w:hanging="600"/>') + p(t(words(30, 1))) },
  'top and bottom': { body: p(t('Above.') + pic({ y: 1.5, wrap: '<wp:wrapTopAndBottom/>' }) + br('all') + t(`After ${words(40)}`)) + p(t(words(30, 1))) },
  'over the text': { body: p(pic({ wrap: '<wp:wrapNone/>' }) + t('On it.') + br('all') + t(`Next ${words(40)}`)) },
  columns: { body: p(pic({ w: 3 }) + t('Beside.') + br('all') + t(`Below ${words(60)}`)) + p(t(words(60, 1))), sect: SECT('<w:cols w:num="2" w:space="708"/>') },
  'columns, top and bottom': { body: p(t('Above.') + pic({ w: 3, y: 1.5, wrap: '<wp:wrapTopAndBottom/>' }) + t(` After ${words(60)}`)) + p(t(words(60, 1))), sect: SECT('<w:cols w:num="2" w:space="708"/>') },
  'a cell': { body: table(p(pic({ w: 3, h: 3 }) + t('Beside.') + br('all') + t(`Below ${words(20)}`)), p(t('Other'))) + p(t('After')) },
  'a cell, left with the picture at the right': { body: table(p(right({ w: 3, h: 3 }) + t('Beside.') + br('left') + t(`Still ${words(20)}`)), p(t('Other'))) + p(t('After')) },
  'a cell, the next paragraph': { body: table(p(pic({ w: 3, h: 3 }) + t('Holds.')) + p(t('Beside.') + br('all') + t(`Below ${words(20)}`)), p(t('Other'))) + p(t('After')) },
  'the gap ends the page': { body: Array.from({ length: 33 }, (_, i) => p(t(`Line ${i}`))).join('') + p(pic({ h: 5 }) + t('Beside it.') + br('all') + t(`Below ${words(60)}`)) + p(t(words(30, 1))) },
  'the page ends in a paragraph that ends in one': { body: Array.from({ length: 34 }, (_, i) => p(t(`Line ${i}`))).join('') + p(t(words(60, 3)) + br('all')) + p(t(`Next ${words(30, 1)}`)) },
  'the page ends in a cell, after it': { body: Array.from({ length: 30 }, (_, i) => p(t(`Line ${i}`))).join('') + table(p(t(words(20)) + br('all') + t(`Below ${words(30)}`) + br('right') + t(words(9))), p(t('Other'))) + p(t('After')) },
  // (places as they add up on pages of their own: the first line below begins at the very edge of the picture)
  'the line below begins at the edge of the picture': {
    body: p(t('First.')) + [
      p(pic({ w: 1, h: 3.9, x: 1, hAlign: 'center' }) + t(words(26, 2)) + br('left') + t('office average of page file'), `${ownPage}<w:jc w:val="center"/>`) + p(t(words(12, 4))),
      p(right({ w: 5, h: 4 }) + pic({ w: 2, h: 3.8 }) + t(words(26)) + br('left') + t(words(9, 1)) + br('left') + t(words(18, 3)), ownPage) + p(t(words(12, 4))),
    ].join(''),
  },
  'at the edge, two breaks and two sides': {
    body: p(t('First.')) + [
      p(pic({ w: 6, h: 4 }) + pic({ w: 1, h: 1.6, y: 1 }) + pic({ w: 1, h: 0.8, x: 2 }) + t(words(6)) + br('left') + t('same as same') + br('left') + t('as yellow'), ownPage) + p(t(words(12, 4))),
      p(pic({ w: 2, h: 2.7, y: 1 }) + right({ w: 6, h: 3 }) + t(words(6)) + br('right') + t(words(4, 2)), `${ownPage}<w:jc w:val="both"/>`) + p(t(words(12, 4))),
    ].join(''),
  },
  'at the edge, right-aligned': {
    body: p(t('First.')) + [
      p(right({ w: 2, h: 3.9 }) + t(words(22)) + br('all') + t(words(24, 2)) + br('all') + t(words(12, 3)) + br('all') + t('count treaty note'), `${ownPage}<w:jc w:val="right"/>`) + p(t(words(12, 4))),
    ].join(''),
  },
  'the page ends after it': { body: Array.from({ length: 28 }, (_, i) => p(t(`Line ${i}`))).join('') + p(pic({ h: 3 }) + t('Beside it.') + br('all') + t(`Below ${words(160)}`)) + p(t(words(30, 1))) },
}

const file = async (c: { body: string; sect?: string }) => bareDocx(c.body, { rPrDefault: '<w:rFonts w:ascii="Line Test" w:hAnsi="Line Test" w:cs="Line Test"/><w:sz w:val="22"/>', sectPr: c.sect ?? SECT(), ...(await floatParts()) } as DocxParts)

/** letters by place, as lines (the ys of the first of a page are the start) */
const linesOf = (chars: { page: number; x: number; y: number; t: string }[]): Line[] => {
  const out: { page: number; y: number; chars: typeof chars }[] = []
  for (const c of [...chars].sort((a, b) => a.page - b.page || a.y - b.y)) {
    const last = out.at(-1)
    if (last && last.page === c.page && c.y - last.y < 4) last.chars.push(c)
    else out.push({ page: c.page, y: c.y, chars: [c] })
  }
  return out.map((l) => {
    const s = l.chars.sort((a, b) => a.x - b.x)
    return { page: l.page, y: l.y, x: s[0].x, t: s.map((c) => c.t).join('').replace(/\s+/g, '') }
  })
}

async function printed(blob: Blob): Promise<Line[]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const pages = await docxPages(await readDocx(doc), { fonts: new FontBook([{ family: 'Line Test', src: FONT }]), part: async (name) => (pkg.has(name) ? new Uint8Array(await (await pkg.blob(name)).arrayBuffer()) : null) })
  // (the text of a cell cut by the page end is in a group)
  const walk = (items: (typeof pages)[number]['items'], page: number, dx = 0, dy = 0): { page: number; x: number; y: number; t: string }[] =>
    items.flatMap((i) => (i.t === 'group' ? walk(i.items, page, dx + (i.transform?.[4] ?? 0), dy + (i.transform?.[5] ?? 0)) : i.t === 'text' && i.text.trim() ? [{ page, x: i.x + dx, y: i.y + dy, t: i.text }] : []))
  return linesOf(pages.flatMap((g, page) => walk(g.items, page)))
}

const shown = async (v: Viewer): Promise<Line[]> =>
  linesOf(await v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].flatMap((el, page) => {
      const from = el.getBoundingClientRect()
      const z = from.width / (el as HTMLElement).offsetWidth || 1
      const out: { page: number; x: number; y: number; t: string }[] = []
      const range = document.createRange()
      for (const p of el.querySelectorAll('.de-page-body [data-pa]')) {
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null)
          for (let i = 0; i < n.length; i++) {
            if (!/[^\s\u200b]/.test(n.data[i])) continue
            range.setStart(n, i)
            range.setEnd(n, i + 1)
            const r = range.getClientRects()[0]
            if (r) out.push({ page, x: (r.left - from.left) / z, y: (r.top + r.height / 2 - from.top) / z, t: n.data[i] })
          }
      }
      return out
    }),
  ))

async function open(blob: Blob, more: Record<string, string | boolean> = {}) {
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer(
    { src: 'gen/floats.docx', editable: true, onSave: true, fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]), ...more },
    { viewport: { width: 1200, height: 3000 }, setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })) },
  )
  await v.page.locator('.de-pages .de-page-body [data-pa]').first().waitFor()
  await v.page.waitForTimeout(400)
  return v
}

/** the lines of the screen and of the PDF, their places from the first one */
const placed = (lines: Line[]) => lines.map((l) => ({ ...l, y: l.y - lines[0].y }))

for (const [name, c] of Object.entries(CASES))
  test(name, async () => {
    const blob = await file(c)
    const pdf = placed(await printed(blob))
    const v = await open(blob)
    const screen = placed(await shown(v))
    if (process.env.SHOW) console.log(`== ${name}\n` + Array.from({ length: Math.min(12, Math.max(pdf.length, screen.length)) }, (_, i) => [pdf[i], screen[i]].map((l) => (l ? `${l.page} ${Math.round(l.x)},${Math.round(l.y)} ${l.t.slice(0, 22)}` : '-').padEnd(42)).join('|')).join('\n'))
    if (process.env.SHOW) await v.page.screenshot({ path: `${process.env.SHOW}/${name.replace(/\W+/g, '-')}.png` })
    expect(screen.map((l) => [l.page, l.t])).toEqual(pdf.map((l) => [l.page, l.t]))
    screen.forEach((l, i) => {
      if (i > 60) return
      expect([l.t, Math.abs(l.y - pdf[i].y) < 2.5, Math.abs(l.x - pdf[i].x) < 2.5]).toEqual([l.t, true, true])
    })
    expect(v.errors).toEqual([])
    await v.page.close()
  }, 60_000)

/** where the line that begins with `word` stands on the first page, and where the picture ends */
const at = async (v: Viewer, word: string) => {
  const line = (await shown(v)).find((l) => l.t.startsWith(word))
  const foot = await v.page.evaluate(() => {
    const page = document.querySelector('.de-pages .de-page-inner') as HTMLElement
    const from = page.getBoundingClientRect()
    return (document.querySelector('.de-pages .de-float img')!.getBoundingClientRect().bottom - from.top) / (from.width / page.offsetWidth)
  })
  return line && { x: Math.round(line.x), below: line.y > foot }
}

test('at another zoom', async () => {
  const v = await open(await file(CASES.all))
  for (const way of ['in', 'in', 'in', 'out', 'out', 'out', 'out', 'out']) {
    await v.page.locator(`button[aria-label="Zoom ${way}"]`).click()
    await v.page.waitForTimeout(300)
    expect([await v.page.locator('.de-zoom span').innerText(), await at(v, 'Below')]).toEqual([expect.any(String), { x: 76, below: true }])
  }
  await v.page.close()
}, 60_000)

test('while it is typed in, and after Undo; the break is saved as it was', async () => {
  const v = await open(await file(CASES.all))
  await v.selectText('Beside it.', 'end')
  await v.page.keyboard.type(' More words typed here')
  await v.page.waitForTimeout(400)
  expect(await at(v, 'Below')).toEqual({ x: 76, below: true })
  // (over the break and back)
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.type('New')
  await v.page.waitForTimeout(400)
  expect(await at(v, 'NewBelow')).toEqual({ x: 76, below: true })
  await v.page.keyboard.press('ArrowUp')
  await v.page.keyboard.press('End')
  await v.page.keyboard.type('!')
  await v.page.waitForTimeout(400)
  expect((await shown(v))[0].t).toBe('Besideit.Morewordstypedhere!')
  // (without the break the text goes on beside the picture)
  await v.page.keyboard.press('Delete')
  await v.page.waitForTimeout(400)
  expect((await shown(v))[0].t).toStartWith('Besideit.Morewordstypedhere!NewBelow')
  expect((await shown(v))[1].x).toBeGreaterThan(200)
  await v.page.keyboard.press('Control+z')
  await v.page.waitForTimeout(400)
  expect(await at(v, 'NewBelow')).toEqual({ x: 76, below: true })
  const saved = new OpcPackage(await ZipArchive.open(new BlobSource(new Blob([(await v.save()).bytes]))))
  expect(await (await saved.blob('word/document.xml')).text()).toContain('<w:br w:type="textWrapping" w:clear="all"/>')
  expect(v.errors).toEqual([])
  await v.page.close()
}, 60_000)

test('the caret goes down from the start of a paragraph that begins with a picture', async () => {
  for (const float of [pic(), pic({ y: 1 })]) {
    const v = await open(await file({ body: p(t('First.')) + p(float + t(words(60))) }))
    await v.selectText('First.', 'end')
    const caret = () => v.page.evaluate(() => {
      const { focusNode, focusOffset } = getSelection()!
      const range = document.createRange()
      range.setStart(document.querySelector('.de-page-body [data-pa="1"]')!, 0)
      range.setEnd(focusNode!, focusOffset)
      return range.toString().length
    })
    await v.page.keyboard.press('ArrowRight')
    expect(await caret()).toBe(0)
    // (once: to the second line)
    await v.page.keyboard.press('ArrowDown')
    expect(await caret()).toBeGreaterThan(20)
    await v.page.close()
  }
}, 90_000)

test('on the web page', async () => {
  for (const [name, first, below] of [['all', 'Below', true], ['left', 'Below', true], ['right, picture at the right', 'Below', true], ['right, picture at the left', 'Still', false], ['none', 'Beside the', false]] as const) {
    const v = await open(await file(CASES[name]))
    const { text } = await v.downloadAs('Web page')
    const path = join(tmpdir(), `oe-break-clear-${process.pid}.html`)
    writeFileSync(path, text)
    const page = await v.ctx.newPage()
    await page.setViewportSize({ width: 900, height: 900 })
    await page.goto(`file://${path}`)
    rmSync(path)
    const got = await page.evaluate((first) => {
      const walk = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT)
      const range = document.createRange()
      for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null)
        if (n.data.includes(first)) {
          range.setStart(n, n.data.indexOf(first))
          range.setEnd(n, n.data.indexOf(first) + 1)
          return range.getBoundingClientRect().top >= document.querySelector('img')!.getBoundingClientRect().bottom - 1
        }
      return null
    }, first)
    expect([name, got]).toEqual([name, below])
    await v.page.close()
  }
}, 90_000)
