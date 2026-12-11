/**
 * A sheet's page drawn by the SVG backend (#47) next to the grid's own rendering: the same font (declared for both),
 * the cells' text at the same places from each other.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { Engine } from '../src/core/worker/engine'
import { testFont } from '../test/font-builder'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

/** a font named as the sample's text asks: its glyphs boxes, 0.6 em wide, the space 0.3 */
const FONT = testFont({ family: 'Calibri', advance: 600, space: 300 })

interface Box {
  text: string
  left: number
  right: number
  top: number
  bottom: number
}

describe('a sheet as a PDF page', () => {
  test("the SVG page places the cells' text as the grid does", async () => {
    const engine = new Engine(() => {})
    await engine.open(new Blob([readFileSync(`${SAMPLES}/sample.xlsx`)]), { name: 'sample.xlsx' })
    await engine.call('fonts.set', [[{ family: 'Calibri', src: FONT }]])
    const svg = (await engine.call('xlsx.svg', [0, 0])) as string

    const v = await viewer({ src: '' })
    await v.page.evaluate(([bytes]) => window.__setProps({ src: 'samples/sample.xlsx', fonts: [{ family: 'Calibri', src: new Uint8Array(bytes as number[]).buffer }] }), [[...FONT]] as const)
    await v.ready('xlsx')
    await v.page.waitForFunction(() => [...document.fonts].some((f) => f.family === 'Calibri' && f.status === 'loaded'))
    await v.waitShown('E3', '4,134.00')
    await v.page.evaluate((s) => document.body.insertAdjacentHTML('beforeend', `<div id="cmp" style="position:absolute;left:0;top:0;z-index:99">${s}</div>`), svg)
    await v.page.evaluate(() => document.fonts.ready)

    // (in this wide font the dates do not fit their column: ### in both, as a General number gives up its decimals)
    const words = ['Region', 'Revenue', 'North', '#########', '195', '4,134.00', '8.4%', '1E+06', 'TRUE', 'Margin']
    const boxes = await v.page.evaluate((words) => {
      const box = (el: Element, text: string) => {
        const r = el.getBoundingClientRect()
        return { text, left: r.left, right: r.right, top: r.top, bottom: r.bottom }
      }
      /** each word's first (topmost) place: the grid's text spans, the SVG's text elements */
      const first = (els: Element[]) =>
        Object.fromEntries(
          words.map((w) => {
            const all = els.filter((e) => e.textContent === w).map((e) => box(e, w))
            all.sort((a, b) => a.top - b.top || a.left - b.left)
            return [w, all[0]]
          }),
        )
      return {
        dom: first([...document.querySelectorAll('.de-grid .de-cell > span')]),
        svg: first([...document.querySelectorAll('#cmp text')]),
      }
    }, words)
    const dom = boxes.dom as Record<string, Box>
    const pdf = boxes.svg as Record<string, Box>
    for (const w of words) {
      expect(dom[w], `${w} in the grid`).toBeDefined()
      expect(pdf[w], `${w} on the page`).toBeDefined()
    }
    // distances from the first data cell's text: across (left and right edges, so alignment shows) and down
    const from = (b: Record<string, Box>, w: string) => ({ left: b[w].left - b.North.left, right: b[w].right - b.North.left, top: b[w].bottom - b.North.bottom })
    for (const w of words) {
      const a = from(dom, w)
      const b = from(pdf, w)
      expect(Math.abs(a.left - b.left), `${w}: left ${a.left} / ${b.left}`).toBeLessThan(2)
      expect(Math.abs(a.right - b.right), `${w}: right ${a.right} / ${b.right}`).toBeLessThan(2)
      expect(Math.abs(a.top - b.top), `${w}: bottom ${a.top} / ${b.top}`).toBeLessThan(2.5)
    }
    // the same size of text (as close as the places above: Chromium on Linux puts each glyph of the grid's text on a
    // whole pixel, 9 px for this font's 8.8, where the page keeps the font's own widths)
    expect(Math.abs(dom.Revenue.right - dom.Revenue.left - (pdf.Revenue.right - pdf.Revenue.left))).toBeLessThan(2)
    expect(v.errors).toEqual([])
  })
})
