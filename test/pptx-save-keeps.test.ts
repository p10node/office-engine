/**
 * An edit of a slide writes the property that was changed, on the thing it was changed on: every other paragraph, run,
 * relationship and attribute stays as the file has it, and a copy of something is a copy with parts of its own.
 * (#268, #269, #270, #272, #273)
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { ShapeOp, SlideModel, SlideOp, TextBody } from '../src/core/pptx/types'
import type { DocumentClient as Client } from '../src/core/worker/client'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { assertPackageClosed, unzipBlob } from './package-closed'
import { buildDeck, fullDeck, sp, type Deck } from './pptx-delete-deck'

const SLIDE = 'ppt/slides/slide1.xml'
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const XFRM = '<a:xfrm><a:off x="100000" y="100000"/><a:ext cx="3000000" cy="1500000"/></a:xfrm>'
const shape = (id: number, paras: string, spPr = XFRM, extra = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${spPr}</p:spPr>${extra}<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>`
const run = (text: string, attrs = '', kids = '') => `<a:r><a:rPr lang="en-US"${attrs}${kids ? `>${kids}</a:rPr>` : '/>'}<a:t>${text}</a:t></a:r>`
const END = '<a:endParaRPr lang="en-US" dirty="0"/>'
const para = (...kids: string[]) => `<a:p>${kids.join('')}</a:p>`
const link = (id: string) => `<a:hlinkClick r:id="${id}"/>`

/** the five paragraphs of #268: runs that differ only in what the editor's model does not hold */
const FIVE = [
  para(run('Alpha', '', link('rId5')), run('Beta', '', link('rId6'))),
  para(run('normal'), run(' spaced', ' spc="600"'), run(' kern', ' kern="0"'), '<a:r><a:rPr lang="fr-FR"/><a:t> francais</a:t></a:r>'),
  para(run('plain'), run(' outlined', '', '<a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln><a:effectLst><a:outerShdw blurRad="1"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>')),
  para(run('one', ' strike="sngStrike"'), run('two', ' strike="dblStrike"'), run('three', ' u="sng"'), run('four', ' u="wavy"'), run('five', '', '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'), run('six', '', '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>')),
  para(run('last'), END),
]

const deck = (els: [number, string][], extra: Partial<Deck> = {}): Deck => ({
  els,
  rels: [['rId5', 'hyperlink', 'https://example.com/a', true], ['rId6', 'hyperlink', 'https://example.com/b', true]],
  parts: {},
  types: {},
  ...extra,
})

async function open(of: Deck | Blob) {
  const file = of instanceof Blob ? of : await buildDeck(of)
  const engine = new Engine(() => {})
  await engine.open(file, {})
  const client = { call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as Client
  const save = async () => (await engine.call('save', [])) as Blob
  const texts = async (blob?: Blob) => Object.fromEntries(Object.entries(await unzipBlob(blob ?? (await save()))).map(([k, v]) => [k, new TextDecoder().decode(v)]))
  return {
    engine,
    client,
    file,
    save,
    texts,
    slide: (i = 0) => engine.call('pptx.slide', [i]) as Promise<SlideModel>,
    ops: (...ops: ShapeOp[]) => engine.call('pptx.shapes', [0, ops]) as Promise<SlideModel>,
    slides: (op: SlideOp) => engine.call('pptx.slides', [op]),
    undo: (redo = false) => engine.call('pptx.undo', [redo]),
  }
}

/** the text editor on shape `sid`, its keys */
async function editing(d: Awaited<ReturnType<typeof open>>, sid: number, client: Client = d.client, model?: SlideModel) {
  const m = model ?? (await d.slide())
  const el = m.els.find((e) => e.t === 'shape' && e.sid === sid)
  if (el?.t !== 'shape' || !el.text) throw new Error('no text')
  const editor = new PptxEditor(client)
  editor.begin(0, sid, el.text)
  const at = (p: number, o: number, p2 = p, o2 = o): Sel => ({ a: { pa: String(p), o }, f: { pa: String(p2), o: o2 } })
  const set = (sel: Sel) => (editor.input.lastSel = sel)
  return {
    editor,
    type: (p: number, o: number, text: string) => opInsert(editor, set(at(p, o))!, text),
    enter: (p: number, o: number) => opEnter(editor, set(at(p, o))!),
    backspace: (p: number, o: number) => opBackspace(editor, set(at(p, o))!),
    remove: (p: number, o: number, p2: number, o2: number) => opDelete(editor, set(at(p, o, p2, o2))!),
    bold: (p: number, o: number, o2: number) => {
      set(at(p, o, p, o2))
      editor.format({ b: true }, { b: true })
    },
    select: (p: number, o: number) => set(at(p, o)),
  }
}

const parasOf = (xml: string, id: number): string[] => {
  const sh = new RegExp(`<p:cNvPr id="${id}"[\\s\\S]*?</p:txBody>`).exec(xml)![0]
  return sh.match(/<a:p>[\s\S]*?<\/a:p>|<a:p\/>/g) ?? []
}

describe('#268: typing in one paragraph leaves the others, and runs that differ stay apart', () => {
  const box = () => open(deck([[2, shape(2, FIVE.join(''))]]))

  test('typing at the end of the last paragraph: the four others byte for byte', async () => {
    const d = await box()
    const e = await editing(d, 2)
    e.type(4, 4, '!')
    await e.editor.flush()
    const out = parasOf((await d.texts())[SLIDE], 2)
    expect(out.slice(0, 4)).toEqual(FIVE.slice(0, 4))
    expect(out[4]).toBe(para(run('last!'), END))
  })

  test('typing inside a paragraph of unlike runs keeps each run', async () => {
    for (const p of [0, 1, 2, 3]) {
      const d = await box()
      const e = await editing(d, 2)
      e.type(p, 1, 'X')
      await e.editor.flush()
      const out = parasOf((await d.texts())[SLIDE], 2)
      // (the paragraph written anew ends as the file had it: with no `a:endParaRPr`)
      expect(out[p]).toBe(FIVE[p].replace(/<a:t>(.)/, '<a:t>$1X'))
      expect(out.filter((_, i) => i !== p)).toEqual(FIVE.filter((_, i) => i !== p))
    }
  })

  test('Enter in the middle of a linked run keeps both links; Backspace joins them back to the bytes', async () => {
    const d = await box()
    const e = await editing(d, 2)
    e.enter(0, 7)
    await e.editor.flush()
    let out = parasOf((await d.texts())[SLIDE], 2)
    expect(out[0]).toBe(para(run('Alpha', '', link('rId5')), run('Be', '', link('rId6'))))
    expect(out[1]).toBe(para(run('ta', '', link('rId6'))))
    expect(out.slice(2)).toEqual(FIVE.slice(1))
    e.backspace(1, 0)
    await e.editor.flush()
    expect(parasOf((await d.texts())[SLIDE], 2)).toEqual(FIVE)
  })

  test('a format on half a run keeps the link on both halves and the other runs as they are', async () => {
    const d = await box()
    const e = await editing(d, 2)
    e.bold(0, 6, 9)
    await e.editor.flush()
    const out = parasOf((await d.texts())[SLIDE], 2)
    expect(out[0]).toBe(para(run('Alpha', '', link('rId5')), run('B', '', link('rId6')), run('eta', ' b="1"', link('rId6'))))
    expect(out.slice(1)).toEqual(FIVE.slice(1))
  })

  test('paste of two lines splits a paragraph; the rest stays', async () => {
    const d = await box()
    const e = await editing(d, 2)
    e.type(2, 5, 'a\nb')
    await e.editor.flush()
    const out = parasOf((await d.texts())[SLIDE], 2)
    expect(out.length).toBe(6)
    expect([out[0], out[1], out[4], out[5]]).toEqual([FIVE[0], FIVE[1], FIVE[3], FIVE[4]])
    expect(out[3]).toContain('<a:effectLst>')
  })

  test('Undo inside the text box, and after leaving it, gives the bytes back', async () => {
    const d = await box()
    const e = await editing(d, 2)
    e.type(1, 3, 'x')
    await e.editor.flush()
    e.editor.undo()
    await e.editor.flush()
    expect(parasOf((await d.texts())[SLIDE], 2)).toEqual(FIVE)
    e.type(0, 2, 'y')
    await e.editor.flush()
    await d.undo()
    expect(parasOf((await d.texts())[SLIDE], 2)).toEqual(FIVE)
  })

  test('fields, line breaks, equations and the end of a paragraph stay', async () => {
    const eq = equation(1)
    const paras = [
      para(run('sum '), eq, run(' done'), END),
      para(eq, END),
      para(run('page '), '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:pPr/><a:t>1</a:t></a:fld>', '<a:br/>', '<a:r><a:t>bare</a:t></a:r>'),
    ]
    const d = await open(deck([[2, shape(2, paras.join(''))]]))
    const e = await editing(d, 2)
    e.type(0, 1, 'X')
    await e.editor.flush()
    let out = parasOf((await d.texts())[SLIDE], 2)
    expect(out[0]).toBe(paras[0].replace('sum ', 'sXum '))
    expect(out.slice(1)).toEqual(paras.slice(1))
    e.type(2, 0, '>')
    await e.editor.flush()
    out = parasOf((await d.texts())[SLIDE], 2)
    // the field, the break without properties and the run without them are as they were; no end is made up
    expect(out[2]).toBe(paras[2].replace('page ', '&gt;page '))
  })

  test('the time of a commit grows with the text, not with its square', async () => {
    const time = async (n: number) => {
      const d = await open(deck([[2, shape(2, para(run('line'), END).repeat(n))]]))
      const e = await editing(d, 2)
      let best = Infinity
      for (let k = 0; k < 6; k++) {
        e.type(0, 0, 'x')
        const from = performance.now()
        await e.editor.flush()
        best = Math.min(best, performance.now() - from)
      }
      return best
    }
    const small = await time(600)
    expect(await time(4800)).toBeLessThan(Math.max(small, 15) * 32)
  }, 60000)

})

/** an equation as PowerPoint puts one in a paragraph; it reads `E<n>` */
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const math = (body: string) => `<m:oMath xmlns:m="${M}">${body}</m:oMath>`
const mr = (t: string) => `<m:r><a:rPr lang="en-US" i="1" sz="2000"><a:latin typeface="Cambria Math"/></a:rPr><m:t>${t}</m:t></m:r>`
const wrappedMath = (held: string) => `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:a14="${A14}" Requires="a14">${held}</mc:Choice></mc:AlternateContent>`
const equation = (n: number) => wrappedMath(`<a14:m>${math(mr(`E${n}`))}</a14:m>`)
/** (inside a shape that is wrapped as a whole, PowerPoint writes it bare) */
const bare = (n: number) => `<a14:m xmlns:a14="${A14}">${math(mr(`E${n}`))}</a14:m>`
const EQ = /<mc:AlternateContent\b[\s\S]*?<\/mc:AlternateContent>|<a14:m\b[\s\S]*?<\/a14:m>/g

/** what the file's paragraphs hold: text as it is, each equation as `[n]`; every one byte for byte one of `all` */
function held(xml: string, all: Map<string, number>): string[] {
  return parasOf(xml, 2).map((p) =>
    [...p.matchAll(new RegExp(`${EQ.source}|<a:t>([^<]*)</a:t>|<a:br\\b`, 'g'))]
      .map((m) => {
        if (m[1] !== undefined) return m[1]
        if (m[0] === '<a:br') return '\n'
        expect(all.has(m[0])).toBe(true)
        return `[${all.get(m[0])}]`
      })
      .join(''),
  )
}
/** the same of the paragraphs as they are shown */
const shown = (paras: { runs: { text?: string; br?: boolean }[] }[]) =>
  paras.map((p) => p.runs.map((r) => (r.br ? '\n' : (r.text ?? '').replace(/^E(\d+)$/, '[$1]'))).join(''))
const textOfShape = (m: SlideModel) => {
  const el = m.els.find((x) => x.t === 'shape' && x.sid === 2)
  return el?.t === 'shape' && el.text ? el.text : undefined
}

/** the clipboard of a copy or a paste */
function clipboard() {
  const data = new Map<string, string>()
  return { data, at: { setData: (k: string, v: string) => void data.set(k, v), getData: (k: string) => data.get(k) ?? '' } as unknown as DataTransfer }
}

test('letters with a gradient that are cut and pasted in their own text are one run with the letters beside them', async () => {
  const grad = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'
  for (const look of [grad, `<a:ln w="12700">${grad}</a:ln>`]) {
    const d = await open(deck([[2, shape(2, para(run('ABCDEF', '', look), END))]]))
    const e = await editing(d, 2)
    const cut = clipboard()
    expect(e.editor.copy({ a: { pa: '0', o: 2 }, f: { pa: '0', o: 4 } }, cut.at, true)).toBe(true)
    expect(e.editor.pasteRich(e.select(0, 2), cut.at)).toBe(true)
    // (each run has the whole of the gradient: as three it would begin anew in each)
    expect(e.editor.paras[0].runs.map((r) => r.text)).toEqual(['ABCDEF'])
  }
})

describe('equations are items of a text', () => {
  const box = async (...paras: string[]) => {
    const d = await open(deck([[2, shape(2, paras.join(''))]]))
    const all = new Map([equation(1), equation(2), bare(3)].map((x, i) => [x, i + 1]))
    const file = async () => held((await d.texts())[SLIDE], all)
    return { d, e: await editing(d, 2), file }
  }

  test('shown in linear form, in the text, the title and the notes; one with nothing to read shows a box', async () => {
    const frac = wrappedMath(`<a14:m><m:oMathPara xmlns:m="${M}"><m:oMath><m:f><m:num>${mr('1')}</m:num><m:den>${mr('2')}</m:den></m:f></m:oMath></m:oMathPara></a14:m>`)
    const empty = wrappedMath(`<a14:m><m:oMathPara xmlns:m="${M}"/></a14:m>`)
    const other = wrappedMath('<x:thing xmlns:x="urn:x"/>')
    const d = await open(deck([[2, shape(2, para(run('a '), frac, END) + para(empty) + para(other) + para(bare(3)))]]))
    const t = textOfShape(await d.slide())!
    expect(t.paras.map((p) => p.runs.map((r) => r.text))).toEqual([['a ', '1/2'], ['\u25A1'], ['\u25A1'], ['E3']])
    expect(t.empty).toBeFalsy()
    // and where the text is read outside the slide: the title, the speaker notes
    const body = (type: string, id: number) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="h"/><p:cNvSpPr/><p:nvPr><p:ph type="${type}"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p>${run('on ')}${equation(1)}</a:p></p:txBody></p:sp>`
    const notes = `<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>${body('body', 3)}</p:spTree></p:cSld></p:notes>`
    const titled = await open(deck([[2, body('title', 2)]], { rels: [['rId7', 'notesSlide', '../notesSlides/notesSlide9.xml']], parts: { 'ppt/notesSlides/notesSlide9.xml': notes } }))
    expect(await titled.engine.call('pptx.titles', [])).toContain('on E1')
    expect((await titled.slide()).notes).toBe('on E1')
    // the look is what the math's own run says
    expect(t.paras[0].runs[1]).toMatchObject({ sz: 20, i: true, font: expect.stringContaining('Cambria Math'), fld: true })
  })

  test('typing over a selection around one with an emoji leaves whole characters', async () => {
    const { d, e, file } = await box(para(run('ab'), equation(1), run('cd'), END))
    opInsert(e.editor, { a: { pa: '0', o: 1 }, f: { pa: '0', o: 4 } }, '😀')
    await e.editor.flush()
    expect(await file()).toEqual(['a😀d'])
    expect((await d.texts())[SLIDE]).not.toContain('\uFFFD')
  })

  test('one unit: typed past, not formatted, deleted whole by the key beside it', async () => {
    const paras = [para(run('a'), equation(1), run('b'), END)]
    const { d, e, file } = await box(...paras)
    e.bold(0, 0, 3)
    await e.editor.flush()
    let xml = (await d.texts())[SLIDE]
    expect(xml).toContain(equation(1))
    expect(xml).toContain('b="1"')
    e.type(0, 2, 'x')
    e.type(0, 1, 'y')
    await e.editor.flush()
    expect(await file()).toEqual(['ay[1]xb'])
    e.backspace(0, 3)
    await e.editor.flush()
    expect(await file()).toEqual(['ayxb'])
    xml = (await d.texts())[SLIDE]
    expect(xml).not.toContain('a14')
  })

  const cases: [string, string[], (e: Awaited<ReturnType<typeof editing>>) => void, string[]][] = [
    ['a deletion from one paragraph into the third', [para(run('one'), END), para(run('abc '), equation(1), run(' def'), END), para(run('end'), END)], (e) => e.remove(0, 1, 2, 1), ['ond']],
    ['a Backspace join', [para(run('one'), END), para(equation(1), run('two'), END)], (e) => e.backspace(1, 0), ['one[1]two']],
    ['text typed that repeats what follows', [para(run('1 + '), equation(1), run(' = 2'), END)], (e) => e.type(0, 0, '1 + '), ['1 + 1 + [1] = 2']],
    ['two changes in one commit', [para(run('hello '), equation(1), run(' tail'), END)], (e) => (e.type(0, 0, 'AA'), e.type(0, 14, 'z')), ['AAhello [1] tailz']],
    ['an empty paragraph deleted before one', [para(END), para(equation(1), END), para(run('t'), END)], (e) => e.backspace(1, 0), ['[1]', 't']],
    ['Enter beside one', [para(run('x'), equation(1), bare(3), END)], (e) => e.enter(0, 2), ['x[1]', '[3]']],
  ]
  for (const [name, paras, edit, after] of cases) {
    test(`${name}: it stays at its place, and undo puts it back`, async () => {
      const { d, e, file } = await box(...paras)
      const was = await file()
      const bytes = parasOf((await d.texts())[SLIDE], 2)
      edit(e)
      await e.editor.flush()
      expect(await file()).toEqual(after)
      e.editor.undo()
      await e.editor.flush()
      expect(await file()).toEqual(was)
      e.editor.redo()
      await e.editor.flush()
      expect(await file()).toEqual(after)
      // and after leaving the box
      await d.undo()
      await d.undo()
      await d.undo()
      expect(parasOf((await d.texts())[SLIDE], 2)).toEqual(bytes)
    })
  }

  test('copied and pasted in the same text it stays one; anywhere else it is its text', async () => {
    const { e, file } = await box(para(run('a'), equation(1), run('b'), END), para(run('z'), END))
    const clip = clipboard()
    const sel = { a: { pa: '0', o: 0 }, f: { pa: '1', o: 1 } }
    expect(e.editor.copy(sel, clip.at, false)).toBe(true)
    expect(clip.data.get('text/plain')).toBe('aE1b\nz')
    // cut and paste
    const cut = clipboard()
    expect(e.editor.copy({ a: { pa: '0', o: 1 }, f: { pa: '0', o: 2 } }, cut.at, true)).toBe(true)
    await e.editor.flush()
    expect(await file()).toEqual(['ab', 'z'])
    expect(e.editor.pasteRich(e.select(1, 1), cut.at)).toBe(true)
    await e.editor.flush()
    expect(await file()).toEqual(['ab', 'z[1]'])
    // another text takes the text of it
    const other = await box(para(run('q'), END))
    expect(other.e.editor.pasteRich(other.e.select(0, 1), cut.at)).toBe(true)
    await other.e.editor.flush()
    expect(await other.file()).toEqual(['qE1'])
  })

  test('a paragraph from a collaborator: an equation is taken, other markup is refused', async () => {
    const { d } = await box(para(run('a'), END))
    const pres = (d.engine as unknown as { pptx: { setTextXml(i: number, sid: number, xml: string[]): Promise<unknown> } }).pptx
    await pres.setTextXml(0, 2, [para(equation(1), bare(3), run('k'))])
    for (const bad of ['<a:p/>', '<p:sp/>', '<a14:m><a:p/></a14:m>', wrappedMath('<a:p/>'), `<mc:AlternateContent xmlns:mc="${MC}"/>`])
      await expect(pres.setTextXml(0, 2, [para(bad)])).rejects.toThrow('Not a paragraph')
  })

  // random edits of a text with equations: the file holds what the editor shows, each equation as it was
  const random = (seed: number) => () => (seed = (seed * 48271) % 2147483647) / 2147483647
  const start = [para(run('alpha '), equation(1), run(' beta'), END), para(equation(2), END), para(run('gamma'), END), para(run('d '), bare(3), END)]
  function edit(e: Awaited<ReturnType<typeof editing>>, next: () => number) {
    const n = (k: number) => Math.floor(next() * k)
    const paras = e.editor.paras
    const len = (p: number) => paras[p].runs.reduce((s, r) => s + (r.t === 'text' ? r.text!.length : 1), 0)
    const p = n(paras.length)
    const o = n(len(p) + 1)
    const q = p + n(paras.length - p)
    const o2 = q === p ? o + n(len(p) - o + 1) : n(len(q) + 1)
    const sel = { a: { pa: String(p), o }, f: { pa: String(q), o: o2 } }
    const kind = n(8)
    if (kind === 0) e.type(p, o, ['x', 'alpha ', ' ', 'a\nb'][n(4)])
    else if (kind === 1) e.remove(p, o, p, q === p ? o2 : len(p))
    else if (kind === 2) e.enter(p, o)
    else if (kind === 3) e.backspace(p, o)
    else if (kind === 4) opInsert(e.editor, sel, 'z')
    else if (kind === 5) (e.editor.input.lastSel = sel), e.editor.format({ i: true }, { i: true })
    else {
      // (cut and pasted back somewhere, or copied: then two of it)
      const clip = clipboard()
      if (e.editor.copy(sel, clip.at, kind === 6)) {
        const to = n(e.editor.paras.length)
        e.editor.pasteRich(e.select(to, 0), clip.at)
      }
    }
  }
  const all = new Map([equation(1), equation(2), bare(3)].map((x, i) => [x, i + 1]))

  test('random edits, undo and redo, in the box and after leaving it', async () => {
    for (let seed = 1; seed <= 25; seed++) {
      const next = random(seed)
      const d = await open(deck([[2, shape(2, start.join(''))]]))
      let e = await editing(d, 2)
      const states = [held((await d.texts())[SLIDE], all)]
      for (let step = 0; step < 8; step++) {
        edit(e, next)
        await e.editor.flush()
        const now = held((await d.texts())[SLIDE], all)
        expect({ seed, step, now }).toEqual({ seed, step, now: shown(e.editor.paras) })
        expect(shown(textOfShape(await d.slide())!.paras)).toEqual(now)
      }
      for (let k = 0; k < 3; k++) e.editor.undo()
      await e.editor.flush()
      expect(held((await d.texts())[SLIDE], all)).toEqual(shown(e.editor.paras))
      for (let k = 0; k < 3; k++) e.editor.redo()
      await e.editor.flush()
      expect(held((await d.texts())[SLIDE], all)).toEqual(shown(e.editor.paras))
      // left, undone on the slide to the start, and redone
      const end = held((await d.texts())[SLIDE], all)
      let steps = 0
      for (let before = ''; steps < 40; steps++) {
        before = (await d.texts())[SLIDE]
        await d.undo()
        if ((await d.texts())[SLIDE] === before) break
      }
      expect({ seed, at: held((await d.texts())[SLIDE], all) }).toEqual({ seed, at: states[0] })
      for (let k = 0; k < steps; k++) await d.undo(true)
      expect(held((await d.texts())[SLIDE], all)).toEqual(end)
      e = await editing(d, 2)
      e.type(0, 0, 'again')
      await e.editor.flush()
      expect(held((await d.texts())[SLIDE], all)).toEqual(shown(e.editor.paras))
    }
  }, 120000)

  test('rooms: random edits of two people end alike, each equation as it was', async () => {
    for (let seed = 1; seed <= 6; seed++) {
      const next = random(seed * 7)
      const file = await buildDeck(deck([[2, shape(2, start.join(''))]]))
      const hub = new CollabHub()
      const a = await room(hub, 'Ann', file)
      const b = await room(hub, 'Bob', file)
      await settle([a.collab, b.collab])
      const solo = await open(file)
      const read = async (c: DocumentClient) => (await c.call('pptx.slide', 0)) as SlideModel
      const of = async (c: DocumentClient) => (await unzipText(await c.call('save')))[SLIDE]
      for (let step = 0; step < 4; step++) {
        const both = [await editing(solo, 2, a.client, await read(a.client)), await editing(solo, 2, b.client, await read(b.client))]
        for (const e of both) edit(e, next)
        // (at once: one of the two may be rolled back and applied after the other)
        await Promise.all(both.map((e) => e.editor.flush()))
        await settle([a.collab, b.collab])
        expect(await of(b.client)).toBe(await of(a.client))
        expect({ seed, step, file: held(await of(a.client), all) }).toEqual({ seed, step, file: shown(textOfShape(await read(a.client))!.paras) })
      }
    }
  }, 120000)

  test('the time of a commit grows with the text, not with its square, an equation in every paragraph', async () => {
    const time = async (n: number) => {
      const d = await open(deck([[2, shape(2, para(run('line '), equation(1), END).repeat(n))]]))
      const e = await editing(d, 2)
      let best = Infinity
      for (let k = 0; k < 5; k++) {
        e.type(0, 0, 'x')
        const from = performance.now()
        await e.editor.flush()
        best = Math.min(best, performance.now() - from)
      }
      console.log(n, 'paragraphs with an equation:', Math.round(best), 'ms')
      return best
    }
    const small = await time(500)
    expect(await time(2000)).toBeLessThan(Math.max(small, 25) * 9)
  }, 60000)
})

describe('#269: what Rotate writes', () => {
  test('a table, chart or diagram frame gets no rotation and no flip', async () => {
    const d = await open(fullDeck())
    const m = await d.slide()
    expect(m.frames).toEqual([5, 6, 7, 8])
    await d.ops({ op: 'xfrm', top: 5, box: { x: 10, y: 10, w: 100, h: 80, rot: 90, flipH: true, flipV: true } })
    const xfrm = /<p:cNvPr id="5"[\s\S]*?(<p:xfrm[^>]*>)/.exec((await d.texts())[SLIDE])![1]
    expect(xfrm).toBe('<p:xfrm>')
  })
  // (what Rotate starts from, a group's own flips, is the view's: `e2e/pptx-save.spec.ts`)
})

/** slide 1 of the sample with speaker notes */
async function withNotes(): Promise<Deck> {
  const P = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + R + '" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
  const notes = `<p:notes ${P}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="n"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Remember the budget figures</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`
  const d = fullDeck()
  d.rels.push(['rIdNotes', 'notesSlide', '../notesSlides/notesSlide1.xml'])
  d.parts['ppt/notesSlides/notesSlide1.xml'] = [notes, [['rId1', 'slide', '../slides/slide1.xml']]]
  d.types['ppt/notesSlides/notesSlide1.xml'] = 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml'
  return d
}

const relsOf = (parts: Record<string, string>, part: string) => {
  const xml = parts[part.replace(/([^/]+)$/, '_rels/$1.rels')] ?? ''
  return Object.fromEntries([...xml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => [/Id="([^"]*)"/.exec(m[0])![1], /Target="([^"]*)"/.exec(m[0])![1]]))
}
const unzipText = async (blob: Blob) => Object.fromEntries(Object.entries(await unzipBlob(blob)).map(([k, v]) => [k, new TextDecoder().decode(v)]))

describe('#270: a duplicated slide takes its speaker notes', () => {
  test('in a notes part of its own, which names the copy', async () => {
    const d = await open(await withNotes())
    await d.slides({ op: 'duplicate', index: 0 })
    expect((await d.slide(1)).notes).toBe('Remember the budget figures')
    const saved = await d.save()
    await assertPackageClosed(saved, d.file)
    const parts = await d.texts(saved)
    const copy = d.engine as unknown as { pptx: { meta: { slides: { path: string }[] } } }
    const path = copy.pptx.meta.slides[1].path
    const notes = Object.values(relsOf(parts, path)).find((t) => t.includes('notesSlide'))!.replace('..', 'ppt')
    expect(notes).not.toBe('ppt/notesSlides/notesSlide1.xml')
    expect(relsOf(parts, notes).rId1).toBe(`../slides/${path.split('/').pop()}`)
    expect(relsOf(parts, 'ppt/notesSlides/notesSlide1.xml').rId1).toBe('../slides/slide1.xml')
    expect(parts['[Content_Types].xml']).toContain(`PartName="/${notes}"`)
  })

  test('deleting either leaves the other its parts and nothing over; undo and redo too', async () => {
    const count = (parts: Record<string, string>) => [/notesSlides\/[^_]*\.xml$/, /charts\/chart\d+\.xml$/, /embeddings\/.*xlsx$/].map((re) => Object.keys(parts).filter((p) => re.test(p)).length)
    for (const gone of [0, 1]) {
      const d = await open(await withNotes())
      const was = count(await d.texts())
      await d.slides({ op: 'duplicate', index: 0 })
      const two = count(await d.texts())
      expect(two).toEqual([was[0] + 1, was[1] + 3, was[2] + 2])
      await d.slides({ op: 'delete', index: gone })
      const saved = await d.save()
      await assertPackageClosed(saved, d.file)
      expect(count(await d.texts(saved))).toEqual(was)
      await d.undo()
      expect(count(await d.texts())).toEqual(two)
      await d.undo()
      expect(count(await d.texts())).toEqual(was)
      await d.undo(true)
      expect(count(await d.texts())).toEqual(two)
    }
  })
})

const WEIGHT: ShapeOp = { op: 'line', top: 2, w: 3 }
const STYLE = '<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>'
const styled = (spPr = XFRM) => `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${spPr}</p:spPr>${STYLE}</p:sp>`
const lnOf = (xml: string) => /<a:ln\b[^>]*?(\/>|>[\s\S]*?<\/a:ln>)/.exec(xml.slice(xml.indexOf('<p:cNvPr id="2"')))?.[0]

describe('#272: a line weight or dash writes no colour', () => {
  test('of a shape whose line comes from its style: the colour stays the style\'s', async () => {
    for (const [op, ln] of [
      [WEIGHT, '<a:ln w="38100"/>'],
      [{ op: 'line', top: 2, dash: 'dash' } as ShapeOp, '<a:ln><a:prstDash val="dash"/></a:ln>'],
    ] as const) {
      const d = await open(deck([[2, styled()]]))
      const before = (await d.slide()).els.find((e) => e.top === 2) as { stroke: { c: string; w: number; dash?: string } }
      const after = (await d.ops(op)).els.find((e) => e.top === 2) as typeof before
      expect(lnOf((await d.texts())[SLIDE])).toBe(ln)
      expect(after.stroke.c).toBe(before.stroke.c)
      if (op === WEIGHT) expect(after.stroke.w).toBe(4)
      else expect(after.stroke.dash).toBeDefined()
    }
  })

  test('a shape with no line from anywhere is given one that shows; "no line" gets its style\'s back (#825)', async () => {
    const d = await open(deck([[2, shape(2, para(END))]]))
    await d.ops(WEIGHT)
    expect(lnOf((await d.texts())[SLIDE])).toContain('<a:schemeClr val="tx1"/>')
    const n = await open(deck([[2, styled(XFRM + '<a:ln><a:noFill/></a:ln>')]]))
    const m = await n.ops(WEIGHT)
    expect(lnOf((await n.texts())[SLIDE])).toBe('<a:ln w="38100"/>')
    expect((m.els.find((e) => e.top === 2) as { stroke?: unknown } | undefined)?.stroke).toMatchObject({ w: 4 })
  })

  test('a picture placeholder with a line of its layout: the colour stays the layout\'s', async () => {
    const sample = await unzipBlob(Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`) as unknown as Blob)
    const at = 'ppt/slideLayouts/slideLayout1.xml'
    const holder = '<p:sp><p:nvSpPr><p:cNvPr id="90" name="ph"/><p:cNvSpPr/><p:nvPr><p:ph type="pic" idx="13"/></p:nvPr></p:nvSpPr><p:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr></p:sp>'
    const layout = new TextDecoder().decode(sample[at]).replace('</p:spTree>', `${holder}</p:spTree>`)
    const pic = `<p:pic><p:nvPicPr><p:cNvPr id="2" name="p"/><p:cNvPicPr/><p:nvPr><p:ph type="pic" idx="13"/></p:nvPr></p:nvPicPr><p:blipFill><a:blip xmlns:r="${R}" r:embed="rId9"/></p:blipFill><p:spPr>${XFRM}</p:spPr></p:pic>`
    const d = await open(deck([[2, pic]], { rels: [['rId9', 'image', '../media/p.png']], parts: { [at]: layout, 'ppt/media/p.png': 'png' } }))
    const stroke = async () => (await d.slide()).els.find((e) => e.t === 'pic')
    expect(await stroke()).toMatchObject({ stroke: { c: '#ff0000' } })
    await d.ops(WEIGHT)
    expect(lnOf((await d.texts())[SLIDE])).not.toContain('Fill')
    expect(await stroke()).toMatchObject({ stroke: { c: '#ff0000' } })
  })
})

describe('#273: numbering, wrapped shapes, copied parts', () => {
  test('bullets changed to numbers leave the symbol font', async () => {
    for (const ppr of ['<a:pPr><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:pPr>', '<a:pPr><a:buFontTx/><a:buChar char="§"/></a:pPr>', '']) {
      const style = ppr ? '' : '<a:lstStyle><a:lvl1pPr><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:lvl1pPr></a:lstStyle>'
      const d = await open(deck([[2, shape(2, para(ppr, run('item'), END)).replace('<a:lstStyle/>', style || '<a:lstStyle/>')]]))
      const e = await editing(d, 2)
      e.select(0, 0)
      e.editor.setList('number')
      await e.editor.flush()
      expect(parasOf((await d.texts())[SLIDE], 2)[0]).toContain('<a:pPr><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>'.replace('<a:pPr>', ''))
      expect((await d.texts())[SLIDE]).not.toMatch(/Wingdings"\/><a:buAutoNum|buFontTx/)
    }
  })

  const inChoice = shape(7, para(run('old text'), END))
  const inFallback = shape(7, para(run(' '), END), XFRM + '<a:blipFill><a:blip r:embed="rIdPic"/></a:blipFill>')
  const wrapped = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:a14="${A14}" Requires="a14">${inChoice}</mc:Choice><mc:Fallback>${inFallback}</mc:Fallback></mc:AlternateContent>`
  const wrap = () =>
    open(deck([[7, wrapped], [8, sp(8)]], { rels: [['rIdPic', 'image', '../media/eq.png']], parts: { 'ppt/media/eq.png': 'png' } }))
  const offs = (xml: string) => [...xml.matchAll(/<p:cNvPr id="(\d+)" name="s7"[\s\S]*?<a:off x="(\d+)"/g)].map((m) => [Number(m[1]), Number(m[2])])

  test('a wrapped shape moves in both branches, is reordered, deleted and undone', async () => {
    const d = await wrap()
    await d.ops({ op: 'xfrm', top: 7, box: { x: 20, y: 20, w: 100, h: 100 } })
    expect(offs((await d.texts())[SLIDE])).toEqual([[7, 190500], [7, 190500]])
    await d.ops({ op: 'order', top: 7, to: 'front' })
    let xml = (await d.texts())[SLIDE]
    expect(xml.indexOf('AlternateContent')).toBeGreaterThan(xml.indexOf('name="s8"'))
    await d.ops({ op: 'delete', top: 7 })
    const saved = await d.save()
    await assertPackageClosed(saved, d.file)
    expect((await d.texts(saved))[SLIDE]).not.toContain('AlternateContent')
    expect(Object.keys(await d.texts(saved))).not.toContain('ppt/media/eq.png')
    await d.undo()
    xml = (await d.texts())[SLIDE]
    expect(offs(xml).length).toBe(2)
  })

  test('a duplicate is a wrapped shape with one new id in both branches', async () => {
    const d = await wrap()
    await d.ops({ op: 'duplicate', top: 7 })
    const got = offs((await d.texts())[SLIDE])
    expect(got.length).toBe(4)
    expect(got[2][0]).toBe(got[3][0])
    expect(got[2][0]).toBeGreaterThan(8)
    expect(got[2][1]).toBe(got[3][1])
    expect(got[2][1]).toBe(100000 + 16 * 9525)
  })

  test('an edit of what it holds drops the fallback, which would show it as it was, and its picture', async () => {
    for (const what of ['text', 'fill', 'line', 'anchor'] as const) {
      const d = await wrap()
      if (what === 'text') {
        const e = await editing(d, 7)
        e.type(0, 0, 'new ')
        await e.editor.flush()
      } else await d.ops(what === 'fill' ? { op: 'fill', top: 7, color: '#ff0000' } : what === 'line' ? { op: 'line', top: 7, color: '#ff0000' } : { op: 'anchor', sid: 7, anchor: 'ctr' })
      const saved = await d.save()
      await assertPackageClosed(saved, d.file)
      const parts = await d.texts(saved)
      expect(parts[SLIDE]).toContain('mc:Choice')
      expect(parts[SLIDE]).not.toContain('mc:Fallback')
      expect(Object.keys(parts)).not.toContain('ppt/media/eq.png')
      await d.undo()
      expect((await d.texts())[SLIDE]).toContain('mc:Fallback')
      expect(Object.keys(await d.texts())).toContain('ppt/media/eq.png')
    }
  })

  const charts = (parts: Record<string, string>) => Object.keys(parts).filter((p) => /charts\/chart[^/]*\.xml$|embeddings\/book[^/]*$|charts\/style[^/]*$|diagrams\/[^_]*\.xml$/.test(p)).length
  const frameIds = (xml: string, tag: RegExp) => [...xml.matchAll(tag)].map((m) => m[1])

  test('a duplicated chart and diagram have parts of their own; the copy goes with them, the original stays whole', async () => {
    const d = await open(fullDeck())
    const was = charts(await d.texts())
    await d.ops({ op: 'duplicate', top: 5 }, { op: 'duplicate', top: 7 })
    const saved = await d.save()
    await assertPackageClosed(saved, d.file)
    let parts = await d.texts(saved)
    // chart, workbook, style; data, layout, style, colours, drawing
    expect(charts(parts)).toBe(was + 8)
    const rels = relsOf(parts, SLIDE)
    const used = frameIds(parts[SLIDE], /<c:chart [^>]*r:id="([^"]+)"/g)
    expect(new Set(used.map((id) => rels[id])).size).toBe(used.length)
    const dms = frameIds(parts[SLIDE], /r:dm="([^"]+)"/g)
    expect(rels[dms[0]]).not.toBe(rels[dms[1]])
    const data = parts[rels[dms[1]].replace('..', 'ppt')]
    expect(rels[/relId="([^"]+)"/.exec(data)![1]]).not.toBe(rels.rIdDr)

    // the original goes, the copy keeps its parts
    await d.ops({ op: 'delete', top: 5 }, { op: 'delete', top: 7 })
    const one = await d.save()
    await assertPackageClosed(one, d.file)
    expect(charts(await d.texts(one))).toBe(was)
    // undone and undone: as at the start
    await d.undo()
    await d.undo()
    const back = await d.save()
    await assertPackageClosed(back, d.file)
    parts = await d.texts(back)
    expect(charts(parts)).toBe(was)
    expect(relsOf(parts, SLIDE)).toEqual(relsOf(await d.texts(d.file), SLIDE))
  })

  test('a duplicate deleted again leaves nothing; undo and redo bring it and take it', async () => {
    const d = await open(fullDeck())
    const was = charts(await d.texts())
    const tops = new Set((await d.slide()).els.map((e) => e.top))
    const top = (await d.ops({ op: 'duplicate', top: 5 })).els.map((e) => e.top!).find((t) => !tops.has(t))!
    await d.ops({ op: 'delete', top })
    for (const [redo, more] of [[null, 0], [false, 3], [false, 0], [true, 3], [true, 0]] as const) {
      if (redo !== null) await d.undo(redo)
      const saved = await d.save()
      await assertPackageClosed(saved, d.file)
      expect(charts(await d.texts(saved))).toBe(was + more)
    }
  })

  test('rooms: both copies name the same parts, and a copy that lost the race writes what the others do', async () => {
    const file = await buildDeck(fullDeck())
    const hub = new CollabHub()
    const a = await room(hub, 'Ann', file)
    const b = await room(hub, 'Bob', file)
    await settle([a.collab, b.collab])
    // at once: one of the two is rolled back and applied again after the other
    await Promise.all([a.client.call('pptx.shapes', 0, [{ op: 'duplicate', top: 5 }]), b.client.call('pptx.shapes', 0, [{ op: 'duplicate', top: 6 }])])
    await settle([a.collab, b.collab])
    const of = async (c: DocumentClient) => unzipText(await c.call('save'))
    const x = await of(a.client)
    const y = await of(b.client)
    expect(Object.keys(x).sort()).toEqual(Object.keys(y).sort())
    expect(x[SLIDE]).toBe(y[SLIDE])
    expect(relsOf(x, SLIDE)).toEqual(relsOf(y, SLIDE))
    await assertPackageClosed(await a.client.call('save'), file)
    // taken back: nothing of the copy is left in the file
    await a.client.call('pptx.undo')
    await settle([a.collab, b.collab])
    const left = await unzipText(await a.client.call('save'))
    // (Bob's copy stays: a chart without a workbook)
    expect(charts(left)).toBe(charts(await unzipText(file)) + 1)
  })
})

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
async function room(hub: CollabHub, name: string, file: Blob) {
  const client = await DocumentClient.open(file, { worker: false })
  const collab = startCollab(client, { transport: new MemoryTransport(hub), room: 'p', user: { name } })
  return { client, collab }
}
async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

describe('#220: text typed at the edge of a link on a slide', () => {
  const typed = async (o: number, text: string) => {
    const d = await open(deck([[2, shape(2, para(run('see '), run('here', ' b="1"', link('rId5'))))]]))
    const e = await editing(d, 2)
    e.type(0, o, text)
    await e.editor.flush()
    return parasOf((await d.texts())[SLIDE], 2)[0]
  }
  test('after it: outside, with its other properties; inside it: in the link', async () => {
    expect(await typed(8, ' now')).toBe(para(run('see '), run('here', ' b="1"', link('rId5')), run(' now', ' b="1"')))
    expect(await typed(6, 'XX')).toBe(para(run('see '), run('heXXre', ' b="1"', link('rId5'))))
  })
  test('a link that goes on over a line break or a field: typed beside those, in the link', async () => {
    const one = run('one', '', link('rId5'))
    const two = run('two', '', link('rId5'))
    const br = '<a:br><a:rPr lang="en-US"/></a:br>'
    const fld = `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US">${link('rId5')}</a:rPr><a:t>1</a:t></a:fld>`
    const after = async (o: number, ...kids: string[]) => {
      const d = await open(deck([[2, shape(2, para(...kids))]]))
      const e = await editing(d, 2)
      e.type(0, o, 'X')
      await e.editor.flush()
      return parasOf((await d.texts())[SLIDE], 2)[0]
    }
    const oneX = run('oneX', '', link('rId5'))
    const Xtwo = run('Xtwo', '', link('rId5'))
    expect(await after(3, one, br, two)).toBe(para(oneX, br, two))
    expect(await after(4, one, br, two)).toBe(para(one, br, Xtwo))
    expect(await after(3, one, br, br, two)).toBe(para(oneX, br, br, two))
    expect(await after(3, one, fld, two)).toBe(para(oneX, fld, two))
    // (the break is after the link, or between two)
    expect(await after(3, one, br, run('two'))).toBe(para(one, run('X'), br, run('two')))
    expect(await after(3, one, br, run('two', '', link('rId6')))).toBe(para(one, run('X'), br, run('two', '', link('rId6'))))
  })
  test('the toolbar shows the look of what is typed after it, and Underline underlines that', async () => {
    const d = await open(deck([[2, shape(2, para(run('see '), run('here', '', link('rId5'))))]]))
    const e = await editing(d, 2)
    e.select(0, 6)
    expect(e.editor.state()!.u).toBe(true)
    e.select(0, 8)
    expect(e.editor.state()!.u).toBe(false)
    e.editor.toggle('u')
    expect(e.editor.state()!.u).toBe(true)
    e.type(0, 8, '!')
    await e.editor.flush()
    expect(parasOf((await d.texts())[SLIDE], 2)[0]).toBe(para(run('see '), run('here', '', link('rId5')), run('!', ' u="sng"')))
  })
  test('bold set in the paragraph Enter makes after it, before its first letter', async () => {
    const d = await open(deck([[2, shape(2, para(run('here', '', link('rId5'))))]]))
    const e = await editing(d, 2)
    e.enter(0, 4)
    e.editor.toggle('b')
    e.type(1, 0, 'n')
    await e.editor.flush()
    expect(parasOf((await d.texts())[SLIDE], 2)[1]).toBe(para(run('n', ' b="1"')))
  })
})

describe('#745: what is typed where text was deleted on a slide goes on in its look', () => {
  test('a bold first letter corrected, all of the text deleted', async () => {
    const d = await open(deck([[2, shape(2, para(run('Result: '), run('x', ' b="1" sz="4000"')) + para(run('W', ' i="1"')))]]))
    const e = await editing(d, 2)
    e.backspace(0, 9)
    e.select(0, 8)
    expect(e.editor.state()).toMatchObject({ b: true, sz: 40 })
    e.type(0, 8, 'p')
    e.type(0, 9, 'aid')
    e.backspace(1, 1)
    e.type(1, 0, 'V')
    await e.editor.flush()
    expect(parasOf((await d.texts())[SLIDE], 2)).toEqual([para(run('Result: '), run('paid', ' b="1" sz="4000"')), para(run('V', ' i="1"'))])
  })
  test('not in the box edited next, with the caret at the same place', async () => {
    const d = await open(deck([[2, shape(2, para(run('bold', ' b="1"'), run(' text')))], [3, shape(3, para(run('plain')))]]))
    const e = await editing(d, 2)
    e.remove(0, 0, 0, 4)
    const next = (await d.slide()).els.find((x) => x.t === 'shape' && x.sid === 3) as { text: TextBody }
    e.editor.begin(0, 3, next.text)
    e.type(0, 0, 'n')
    await e.editor.flush()
    expect(parasOf((await d.texts())[SLIDE], 3)).toEqual([para(run('nplain'))])
  })
})
