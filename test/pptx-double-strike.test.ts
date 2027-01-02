/** Text struck through by two lines (`strike="dblStrike"`): on the slide, while it is edited and in the PDF */
import { describe, expect, test } from 'bun:test'
import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideModel, TextBody } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { TextView } from '../src/react/pptx/Slide'
import { buildDeck } from './pptx-delete-deck'

const run = (text: string, attrs = '') => `<a:r><a:rPr lang="en-US" sz="3000"${attrs}><a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r>`
const DBL = ' strike="dblStrike"'
const para = (runs: string, ppr = '') => `<a:p>${ppr}${runs}</a:p>`
const ITEM = '<a:pPr marL="381000" indent="-381000"><a:buAutoNum type="arabicPeriod"/></a:pPr>'

async function slide(paras: string, lst = '') {
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5715000" cy="2857500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle>${lst}</a:lstStyle>${paras}</p:txBody></p:sp>`
  const engine = new Engine(() => {})
  await engine.open(await buildDeck({ els: [[2, shape]], rels: [], parts: {}, types: {} }), {})
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const el = model.els.find((e) => e.t === 'shape' && e.sid === 2)
  if (el?.t !== 'shape' || !el.text) throw new Error('no text')
  return { engine, model, text: el.text }
}

/** the lines the PDF has: how far each is below the top one, and how thick, px */
async function lines(paras: string) {
  const page = await slidePage((await slide(paras)).model, { fonts: new FontBook([]), part: async () => null })
  const out: { top: number; h: number; w: number }[] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items)
      else if (it.t === 'path' && it.fill) {
        const pts = it.d.flatMap((s) => ('x' in s ? [s] : []))
        const [xs, ys] = [pts.map((p) => p.x), pts.map((p) => p.y)]
        const h = Math.max(...ys) - Math.min(...ys)
        if (h < 10) out.push({ top: Math.min(...ys), h, w: Math.max(...xs) - Math.min(...xs) })
      }
    }
  }
  walk(page.items)
  return out
}

const html = (text: TextBody, edit = false) => renderToStaticMarkup(createElement(TextView, { text, ...(edit ? { edit: { root: () => {} } } : {}) }))

describe('text struck through by two lines', () => {
  test('is told from a single line, and a style of one is taken back by the text', async () => {
    const lst = '<a:lvl1pPr><a:defRPr strike="dblStrike"/></a:lvl1pPr>'
    const { text } = await slide(para(run('a') + run('b', ' strike="sngStrike"') + run('c', ' strike="noStrike"')), lst)
    expect(text.paras[0].runs.map((r) => [!!r.strike, !!r.dstrike])).toEqual([[true, true], [true, false], [false, false]])
  })

  test('on the slide', async () => {
    const of = async (attrs: string) => html((await slide(para(run('a', attrs)))).text)
    expect(await of(DBL)).toMatch(/text-decoration:line-through;text-decoration-style:double/)
    expect(await of(' strike="sngStrike"')).not.toContain('double')
    // the underline is a line of its own, of its own kind
    const both = await of(`${DBL} u="sng"`)
    expect(both).toMatch(/text-decoration:underline[;"]/)
    expect(both).toContain('text-decoration:line-through double')
    expect(both).not.toContain('text-decoration-style')
  })

  test('the number of a list item too, also while it is edited', async () => {
    const { text } = await slide(para(run('a', DBL), ITEM) + para(run('b', ' strike="sngStrike"'), ITEM))
    expect(text.paras.map((p) => !!p.bullet!.dstrike)).toEqual([true, false])
    expect(html(text).match(/box-shadow/g)).toHaveLength(1)
    expect(html(text, true).match(/--bul-line2/g)).toHaveLength(1)
  })

  test('in the PDF: two lines as far apart as each is thick, over the gap behind a number as well', async () => {
    const [one] = await lines(para(run('abc', ' strike="sngStrike"')))
    const two = await lines(para(run('abc', DBL)))
    expect(two).toHaveLength(2)
    expect(two.map((l) => l.h / one.h)).toEqual([expect.closeTo(1, 3), expect.closeTo(1, 3)])
    expect(two[1].top - two[0].top).toBeCloseTo(2 * one.h, 3)
    expect((two[0].top + two[1].top) / 2).toBeCloseTo(one.top, 3)
    const item = await lines(para(run('abc', DBL), ITEM))
    expect(item.filter((l) => Math.abs(l.w - 40) < 0.01)).toHaveLength(2)
  })

  /** the editor of the box, and how each run of its first paragraph, and the mark of that, is struck through */
  const editing = async (paras: string) => {
    const { engine, text } = await slide(paras)
    const editor = new PptxEditor({ call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient)
    ;(editor as unknown as { adopt: () => void }).adopt = () => {}
    editor.begin(0, 2, text)
    const kind = (r: { strike?: boolean; dstrike?: boolean }) => (r.dstrike ? 2 : 0) || (r.strike ? 1 : 0)
    const para = () => editor.text()!.paras[0]
    return { editor, look: () => para().runs.map(kind), mark: () => kind(para().bullet!) }
  }
  const range = (from: number, to: number) => ({ a: { pa: '0', o: from }, f: { pa: '0', o: to } })

  test('struck through by the button it is one line, as the file then says, and so is the number', async () => {
    const { editor, look, mark } = await editing(para(run('a', DBL) + run('b'), ITEM))
    expect([look(), mark()]).toEqual([[2, 0], 2])
    editor.input.lastSel = range(0, 2)
    editor.toggle('strike')
    expect([new Set(look()), mark()]).toEqual([new Set([1]), 1])
    editor.toggle('strike')
    expect([new Set(look()), mark()]).toEqual([new Set([0]), 0])
  })

  test('with its formatting cleared it has none', async () => {
    const { editor, look, mark } = await editing(para(run('a', DBL), ITEM))
    editor.input.lastSel = range(0, 1)
    editor.clearFormat()
    expect([look(), mark()]).toEqual([[0], 0])
  })

  test('struck-through text pasted into it has one line, other text that of its place', async () => {
    const paste = async (html: string) => {
      const { editor, look } = await editing(para(run('ab', DBL)))
      const data = { getData: (type: string) => (type === 'text/html' ? html : '') } as unknown as DataTransfer
      expect(editor.pasteRich(range(1, 1), data)).toBe(true)
      return look()
    }
    expect(await paste('<p><s>x</s></p>')).toEqual([2, 1, 2])
    expect(new Set(await paste('<p>x</p>'))).toEqual(new Set([2]))
  })
})
