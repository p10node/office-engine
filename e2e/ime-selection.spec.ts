import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxBlocks, openFile, useBrowser, viewer, type Viewer } from './harness'

// An input method (Vietnamese Telex, Japanese, Chinese, Korean, every Android keyboard) composing over a selection that
// spans paragraphs: the browser would delete across elements React owns, and the next render threw (#446). The composed
// text does what a typed character does with the same selection, and the viewer stays.

useBrowser()

const PHONE = { width: 390, height: 844 }
const BOLD = '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">bold </w:t></w:r>'
const THREE = para('Alpha beta') + para('Second line') + para('Third part')
const TABLE = para('Before table') + table([['cell one', 'cell two'], ['cell three', 'cell four']]) + para('After table')
const LIST = para('Intro line') + para('First item', '<w:ind w:left="720"/>') + para('Second item', '<w:ind w:left="720"/>') + para('Outro line')
/** a field over three paragraphs: the first two are read-only */
const FIELD =
  para('Above field') +
  '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>entry one</w:t></w:r></w:p>' +
  para('entry two') +
  '<w:p><w:r><w:t>entry three</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
  para('Below field')

async function open(body: string, viewport?: { width: number; height: number }) {
  const v = await viewer({ editable: true, onSave: true }, { wait: false, viewport })
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'ime.docx' }), b64)
  await v.ready('docx')
  await v.page.locator('.de-pages [data-pa]').first().waitFor()
  await v.page.waitForTimeout(200)
  return v
}

type End = [pa: string, o: number]

/** selects from `a` to `f` (paragraph address, offset) in the editable element `root` */
async function select(v: Viewer, a: End, f: End, root = '.de-pages') {
  await v.page.evaluate(
    ([sel, ends]) => {
      const el = document.querySelector<HTMLElement>(sel as string)!
      const point = ([pa, o]: [string, number]): [Node, number] => {
        const p = el.querySelector<HTMLElement>(`[data-pa="${pa}"]`)!
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        let rest = o
        for (let t = walker.nextNode() as Text | null; t; t = walker.nextNode() as Text | null) {
          if (rest <= t.length) return [t, rest]
          rest -= t.length
        }
        return [p, 0]
      }
      const [x, y] = ends as unknown as [string, number][]
      el.focus()
      getSelection()!.setBaseAndExtent(...point(x), ...point(y))
    },
    [root, [a, f]] as const,
  )
  await v.page.waitForTimeout(150)
}

/** Telex: d, then d again composes đ; the word is committed */
async function compose(v: Viewer, text = 'đ') {
  const cdp = await v.ctx.newCDPSession(v.page)
  await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
  await v.page.waitForTimeout(80)
  await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
  // a composition may last longer than the 1.5 s within which typing is one undo step
  await v.page.waitForTimeout(80)
  await cdp.send('Input.insertText', { text })
  await v.page.waitForTimeout(200)
}

const typed = async (v: Viewer, text = 'đ') => {
  await v.page.keyboard.insertText(text)
  await v.page.waitForTimeout(200)
}

/** the text of every paragraph of a document, those of table cells too, with its tracked changes marked */
function texts(blocks: Block[]): string[] {
  return blocks.flatMap((b) => {
    if (b.t === 'p') return [b.runs.map((r) => (r.t !== 'text' ? '' : r.tc ? `[${r.tc.k === 'ins' ? '+' : '-'}${r.text}]` : r.s?.b ? `*${r.text}*` : r.text)).join('')]
    return b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.blocks))) : []
  })
}

const saved = async (v: Viewer) => texts(await docxBlocks((await v.save()).bytes))
/** what the paragraphs on screen show */
const shown = (v: Viewer, root = '.de-pages') => v.page.locator(`${root} [data-pa]`).allTextContents()

const undo = async (v: Viewer) => {
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
}

interface Case {
  name: string
  body: string
  a: End
  f: End
  /** the document afterwards, as Word gives it; absent: whatever a typed character does */
  want?: string[]
  twoSteps?: boolean
}

const CASES: Case[] = [
  { name: 'two paragraphs', body: THREE, a: ['0', 2], f: ['1', 3], want: ['Alđond line', 'Third part'] },
  { name: 'three paragraphs', body: THREE, a: ['0', 2], f: ['2', 3], want: ['Alđrd part'] },
  { name: 'three paragraphs, selected backwards', body: THREE, a: ['2', 3], f: ['0', 2], want: ['Alđrd part'] },
  { name: 'from the start of a paragraph to the start of the next', body: THREE, a: ['0', 0], f: ['1', 0], want: ['đSecond line', 'Third part'] },
  { name: 'from an empty paragraph', body: para('') + THREE, a: ['0', 0], f: ['2', 3], want: ['đond line', 'Third part'] },
  { name: 'within one paragraph, across a bold run', body: `<w:p><w:r><w:t xml:space="preserve">plain </w:t></w:r>${BOLD}<w:r><w:t>rest</w:t></w:r></w:p>`, a: ['0', 3], f: ['0', 13], want: ['plađst'] },
  { name: 'across a table', body: TABLE, a: ['0', 6], f: ['2', 5], want: ['Befoređ table'], twoSteps: true },
  { name: 'from a paragraph into a table cell', body: TABLE, a: ['0', 6], f: ['1.0.0.0', 4] },
  { name: 'from a table cell to the next one', body: TABLE, a: ['1.0.0.0', 2], f: ['1.0.1.0', 4] },
  { name: 'from a table cell to the paragraph after', body: TABLE, a: ['1.1.1.0', 2], f: ['2', 5] },
  { name: 'across list items', body: LIST, a: ['1', 5], f: ['2', 6], want: ['Intro line', 'Firstđ item', 'Outro line'] },
  { name: 'over read-only paragraphs', body: FIELD, a: ['0', 5], f: ['4', 5], twoSteps: true },
]

describe('composing over a selection (#446)', () => {
  for (const [profile, viewport] of [['desktop', undefined], ['phone', PHONE]] as const) {
    for (const c of CASES) {
      test(`${profile}: ${c.name}`, async () => {
        const t = await open(c.body, viewport)
        await select(t, c.a, c.f)
        await typed(t)
        const byKey = { saved: await saved(t), shown: await shown(t) }

        const v = await open(c.body, viewport)
        const before = { saved: await saved(v), shown: await shown(v) }
        await select(v, c.a, c.f)
        await compose(v)
        expect(v.errors).toEqual([])
        expect(await v.page.locator('.de-pages').count()).toBe(1)
        expect(await shown(v)).toEqual(byKey.shown)
        expect(await saved(v)).toEqual(byKey.saved)
        if (c.want) expect((await saved(v)).slice(0, c.want.length)).toEqual(c.want)
        // one undo does what it does after a typed character: the old text back (where the edit also took out a table or
        // read-only paragraphs, a typed character takes two steps to undo, and so does a composed one)
        if (JSON.stringify(byKey.saved) === JSON.stringify(before.saved)) return
        for (const w of [t, v]) {
          await select(w, ['0', 0], ['0', 0])
          await undo(w)
        }
        expect(await shown(v)).toEqual(await shown(t))
        expect(await saved(v)).toEqual(await saved(t))
        if (!c.twoSteps) expect(await saved(v)).toEqual(before.saved)
        else {
          await undo(v)
          expect(await saved(v)).toEqual(before.saved)
        }
        // (undone, the paragraphs of a field that were read-only are drawn as editable ones, after a typed character too)
        if (c.body !== FIELD) expect(await shown(v)).toEqual(before.shown)
        expect(v.errors).toEqual([])
      })
    }
  }

  test('the whole document (Ctrl/⌘+A), then the typing goes on', async () => {
    const v = await open(THREE)
    await v.page.locator('.de-pages [data-pa="1"]').click()
    await v.page.keyboard.press('ControlOrMeta+a')
    await compose(v)
    await v.page.keyboard.type('ã')
    await v.page.waitForTimeout(200)
    expect(v.errors).toEqual([])
    expect(await saved(v)).toEqual(['đã'])
    await undo(v)
    expect(await saved(v)).toEqual(['Alpha beta', 'Second line', 'Third part'])
    expect(v.errors).toEqual([])
  })

  test('a long document selected whole while its first page is not shown', async () => {
    const body = Array.from({ length: 1500 }, (_, i) => para(`Line ${i + 1}`)).join('')
    const v = await open(body)
    await v.page.evaluate(() => (document.querySelector('.de-scroll')!.scrollTop = 1e6))
    await v.page.locator('.de-pages [data-pa="1499"]').click()
    // (the page the caret was on is drawn until the view draws again without it)
    await v.page.evaluate(() => (document.querySelector('.de-scroll')!.scrollTop -= 1500))
    await v.page.waitForFunction(() => !document.querySelector('.de-pages [data-pa="0"]'))
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.waitForTimeout(150)
    // the case is what it says: where the model's selection starts is not drawn
    expect(await v.page.locator('.de-pages [data-pa="0"]').count()).toBe(0)
    await compose(v)
    expect(v.errors).toEqual([])
    expect(await saved(v)).toEqual(['đ'])
    expect(await shown(v)).toEqual(['đ'])
  })

  test('within one paragraph that the end of a page cuts in two', async () => {
    const long = Array.from({ length: 1500 }, (_, i) => `w${i}`).join(' ')
    // (tall enough that both pages are drawn)
    const v = await open(para(long) + para('After'), { width: 1600, height: 2600 })
    await v.page.waitForFunction(() => document.querySelectorAll('.de-pages [data-pa="0"]').length > 1)
    const cut = await v.page.evaluate(() => Number(document.querySelector<HTMLElement>('.de-pages [data-pa="0"][data-to]')!.dataset.to))
    // from 20 characters before the cut to 20 after it, each end in its own element
    await v.page.evaluate(() => {
      const [first, second] = document.querySelectorAll<HTMLElement>('.de-pages [data-pa="0"]')
      const text = (el: Element) => document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode() as Text
      document.querySelector<HTMLElement>('.de-pages')!.focus()
      getSelection()!.setBaseAndExtent(text(first), text(first).length - 20, text(second), 20)
    })
    await v.page.waitForTimeout(150)
    await compose(v)
    expect(v.errors).toEqual([])
    expect((await saved(v))[0]).toBe(long.slice(0, cut - 20) + 'đ' + long.slice(cut + 20))
  })

  // Selections with an end in a page margin: that end of the DOM selection is on the page element, outside every
  // paragraph, where no position of the model is. Made with the mouse as a reader does, and by script for the states
  // the mouse gives elsewhere: the model holding the range, or only a caret (#186) while the DOM holds the range.
  interface Margin {
    v: Viewer
    /** the middle of "Third part", and the left margin beside the line above it */
    text: { x: number; y: number }
    margin: { x: number; y: number }
  }
  const drag = async ({ v }: Margin, from: Margin['text'], to: Margin['text'], steps: number) => {
    await v.page.mouse.move(from.x, from.y)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps })
    await v.page.mouse.up()
  }
  /** from the page element to offset 5 of "Third part" (`back`: the other way round) */
  const toPage = (v: Viewer, back: boolean) =>
    v.page.evaluate((back) => {
      const page = document.querySelector('.de-pages .de-page-inner')!
      const text = document.createTreeWalker(document.querySelector('.de-pages [data-pa="2"]')!, NodeFilter.SHOW_TEXT).nextNode()!
      if (back) getSelection()!.setBaseAndExtent(text, 5, page, 0)
      else getSelection()!.setBaseAndExtent(page, 0, text, 5)
    }, back)
  const MARGIN: [string, (m: Margin) => Promise<unknown>][] = [
    [
      'Shift+click in the left margin',
      async ({ v, text, margin }) => {
        await v.page.mouse.click(text.x, text.y)
        await v.page.waitForTimeout(600)
        await v.page.keyboard.down('Shift')
        // (the first one can be taken back: the view puts the caret back when it draws the paragraph the caret moved to)
        for (let i = 0; i < 2; i++) {
          await v.page.waitForTimeout(600)
          await v.page.mouse.click(margin.x, margin.y)
        }
        await v.page.keyboard.up('Shift')
      },
    ],
    ['a drag from the left margin into the text', (m) => drag(m, m.margin, m.text, 10)],
    ['that drag in one mouse move', (m) => drag(m, m.margin, m.text, 1)],
    [
      'a range that was inside paragraphs, then reaches the page element',
      async ({ v }) => {
        await select(v, ['2', 5], ['1', 3])
        await toPage(v, true)
      },
    ],
    [
      'a range from the page element, the model having seen a caret',
      async ({ v }) => {
        await select(v, ['0', 3], ['0', 3])
        await toPage(v, false)
      },
    ],
    [
      'a range back to the page element, the model having seen a caret',
      async ({ v }) => {
        await select(v, ['0', 3], ['0', 3])
        await toPage(v, true)
      },
    ],
  ]
  // (where the model saw only a caret, the typed character, and so the composed one, is put in there: nothing replaced)
  const INSERTED = ['Alpđha beta', 'Second line', 'Third part']
  for (const [name, make] of MARGIN) {
    test(`a selection with an end outside the paragraphs: ${name}`, async () => {
      const run = async (input: (v: Viewer) => Promise<unknown>) => {
        const v = await open(THREE)
        const page = (await v.page.locator('.de-page').first().boundingBox())!
        const third = (await v.page.locator('.de-pages [data-pa="2"] [data-o]').boundingBox())!
        const second = (await v.page.locator('.de-pages [data-pa="1"] [data-o]').boundingBox())!
        await make({ v, text: { x: third.x + third.width / 2, y: third.y + third.height / 2 }, margin: { x: page.x + 20, y: second.y + second.height / 2 } })
        await v.page.waitForTimeout(150)
        // the case is what it says
        const outside = await v.page.evaluate(() => {
          const s = getSelection()!
          return !s.isCollapsed && [s.anchorNode!, s.focusNode!].some((n) => !(n instanceof Element ? n : n.parentElement!).closest('[data-pa]'))
        })
        expect(outside).toBe(true)
        await input(v)
        return { v, saved: await saved(v), shown: await shown(v) }
      }
      const byKey = await run((v) => typed(v))
      const byIme = await run((v) => compose(v))
      expect(byIme.v.errors).toEqual([])
      expect(await byIme.v.page.locator('.de-pages').count()).toBe(1)
      expect(byIme.saved).toEqual(byKey.saved)
      expect(byIme.shown).toEqual(byKey.shown)
      if (name.endsWith('seen a caret')) expect(byIme.saved).toEqual(INSERTED)
      else expect(byIme.saved).not.toEqual(['Alpha beta', 'Second line', 'Third part'])
    })
  }

  // the gesture most selections are made with: a drag that starts in the text and ends beside or above it, so that the
  // browser puts one end of the selection on the page and not in a paragraph
  for (const [name, dx, dy, steps] of [
    ['up into the top margin, in ten moves', -10, -60, 10],
    ['up into the top margin, in one move', -10, -60, 1],
    ['left into the margin a line up, in ten moves', -60, -12, 10],
    ['left into the margin a line up, in one move', -60, -12, 1],
  ] as const) {
    test(`a selection dragged out of the text: ${name}`, async () => {
      const run = async (input: (v: Viewer) => Promise<unknown>) => {
        const v = await open(THREE)
        const third = (await v.page.locator('.de-pages [data-pa="2"]').first().boundingBox())!
        await v.page.mouse.move(third.x + 30, third.y + third.height / 2)
        await v.page.mouse.down()
        await v.page.mouse.move(third.x + dx, third.y + dy, { steps })
        await v.page.mouse.up()
        await v.page.waitForTimeout(200)
        await input(v)
        return { v, saved: await saved(v), shown: await shown(v) }
      }
      const byKey = await run((v) => typed(v))
      const byIme = await run((v) => compose(v))
      expect(byIme.v.errors).toEqual([])
      expect(await byIme.v.page.locator('.de-pages').count()).toBe(1)
      expect(byIme.saved).toEqual(byKey.saved)
      expect(byIme.shown).toEqual(byKey.shown)
    })
  }

  test('a composition given up leaves what a typed nothing would: the selection deleted', async () => {
    const v = await open(THREE)
    await select(v, ['0', 2], ['1', 3])
    const cdp = await v.ctx.newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
    await cdp.send('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 })
    await v.page.waitForTimeout(200)
    expect(v.errors).toEqual([])
    expect(await saved(v)).toEqual(['Alond line', 'Third part'])
    expect(await shown(v)).toEqual(['Alond line', 'Third part'])
  })

  test('Save while still composing over two paragraphs: the file has the composed text in their place', async () => {
    const v = await open(THREE)
    await select(v, ['0', 2], ['1', 3])
    const cdp = await v.ctx.newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: 'việ', selectionStart: 3, selectionEnd: 3 })
    await v.page.waitForTimeout(150)
    expect(await saved(v)).toEqual(['Alviệond line', 'Third part'])
    await v.page.keyboard.type('t')
    await v.page.waitForTimeout(200)
    expect(await saved(v)).toEqual(['Alviệtond line', 'Third part'])
    expect(v.errors).toEqual([])
  })

  test('suggesting: the old text is struck out and the composed text inserted, as with a typed character, in one step', async () => {
    const run = async (input: (v: Viewer) => Promise<unknown>) => {
      const v = await open(THREE)
      await v.btn('Track changes').click()
      await select(v, ['0', 2], ['1', 3])
      await input(v)
      const after = await saved(v)
      await select(v, ['0', 0], ['0', 0])
      await undo(v)
      return { v, after, undone: await saved(v) }
    }
    const byKey = await run((v) => typed(v))
    const byIme = await run((v) => compose(v))
    expect(byIme.v.errors).toEqual([])
    expect(byIme.after).toEqual(byKey.after)
    expect(byIme.undone).toEqual(['Alpha beta', 'Second line', 'Third part'])
  })

  test('a text box of a slide, across two paragraphs', async () => {
    const run = async (input: (v: Viewer) => Promise<unknown>) => {
      const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
      await v.page.locator('.de-ebar').waitFor()
      await v.pick('Insert', 'Text box')
      await v.page.locator('.de-txt-edit').waitFor()
      await v.page.keyboard.press('ControlOrMeta+a')
      await v.page.keyboard.type('Alpha beta')
      await v.page.keyboard.press('Enter')
      await v.page.keyboard.type('Second line')
      // (typing within 1.5 s is one undo step)
      await v.page.waitForTimeout(1600)
      await select(v, ['0', 2], ['1', 3], '.de-txt-edit')
      await input(v)
      const after = await shown(v, '.de-txt-edit')
      await undo(v)
      const undone = await shown(v, '.de-txt-edit')
      await v.page.keyboard.press('ControlOrMeta+Shift+z')
      await v.page.waitForTimeout(200)
      const { engine } = await openFile((await v.save()).bytes)
      const slide: any = await engine.call('pptx.slide', [0])
      const box = slide.els.map((e: any) => (e.text?.paras ?? []).map((p: any) => p.runs.map((r: any) => r.text).join(''))).find((p: string[]) => p[0]?.startsWith('Al'))
      return { v, after, undone, box }
    }
    const byKey = await run((v) => typed(v))
    const byIme = await run((v) => compose(v))
    expect(byIme.v.errors).toEqual([])
    expect(byIme.after).toEqual(['Alđond line'])
    expect(byIme.after).toEqual(byKey.after)
    expect(byIme.undone).toEqual(byKey.undone)
    expect(byIme.undone).toEqual(['Alpha beta', 'Second line'])
    expect(byIme.box).toEqual(['Alđond line'])
  })
})

describe('composing over a selection, with collaboration (#446)', () => {
  const PORT = 19_000 + Math.floor(Math.random() * 1000)
  const HTTP = `http://localhost:${PORT}`
  let server: ReturnType<typeof Bun.spawn> | null = null

  beforeAll(async () => {
    server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
    for (let i = 0; i < 100; i++) {
      try {
        if ((await fetch(HTTP)).ok) return
      } catch {
        // not listening yet
      }
      await Bun.sleep(50)
    }
    throw new Error('collab server did not start')
  })
  afterAll(() => server?.kill())

  test('the other editor gets the replacement, and its undo', async () => {
    const id = 'e2e-' + Math.random().toString(36).slice(2, 8)
    await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await bareDocx(THREE), headers: { 'X-File-Name': 'ime.docx' } })
    const join = async (user: string) => {
      const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'ime.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable: true, onSave: true })
      await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
      await v.page.locator('.de-pages [data-pa="2"]').waitFor()
      return v
    }
    const a = await join('Ann')
    const b = await join('Bob')
    const has = (v: Viewer, want: string[]) =>
      v.page.waitForFunction((w) => JSON.stringify([...document.querySelectorAll('.de-pages [data-pa]')].map((p) => p.textContent)) === w, JSON.stringify(want), { timeout: 20_000 })
    await select(a, ['0', 2], ['1', 3])
    await compose(a)
    await has(b, ['Alđond line', 'Third part'])
    await undo(a)
    await has(b, ['Alpha beta', 'Second line', 'Third part'])
    expect(a.errors).toEqual([])
    expect(b.errors).toEqual([])
  })
})
