/** Enter at the end of formatted text goes on in the format, and a paragraph emptied keeps it (#343) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph, StyleInfo } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, wordPart } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

async function editor(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  let at: Sel | null = null
  ed.input.sel = () => at
  ed.input.readSel = () => null
  const select = (pa: string, o: number, to = o) => (at = ed.input.lastSel = { a: { pa, o }, f: { pa, o: to } })
  /** the worker has answered: what was typed is as the file has it */
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  const len = (pa: string) => plen(ed.para(pa)!.runs as RRun[])
  /** types at the caret; where that is then */
  const type = (text: string) => {
    const { pa, o } = at!.a
    opInsert(ed, at!, text)
    select(pa, o + text.length)
  }
  const enter = () => {
    const [dir, i] = [at!.a.pa.replace(/\d+$/, ''), Number(at!.a.pa.split('.').pop())]
    opEnter(ed, at!)
    select(`${dir}${i + 1}`, 0)
  }
  const looks = () => st.blocks.filter((b): b is Paragraph => b.t === 'p').map(lookOf)
  const reopened = async () => {
    await settle()
    const file = await client.call('save')
    const xml = await (await ZipArchive.open(new BlobSource(file))).text('word/document.xml')
    return { file, xml, ...(await editor(file)) }
  }
  return { client, ed, st, select, settle, len, type, enter, looks, reopened }
}

/** the text of a paragraph, each run with what is set on it */
const lookOf = (p: Paragraph) =>
  p.runs.map((r) => (r.t !== 'text' ? '*' : `${r.text}${[r.s.b && 'b', r.s.i && 'i', r.s.u && r.s.u !== 'none' && 'u', r.s.sz && r.s.sz !== 11 && r.s.sz, r.s.color, r.s.font?.includes('Courier') && 'Courier', r.href && 'link', r.cm && 'cm'].filter(Boolean).map((x) => `<${x}>`).join('')}`)).join('|')
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const RICH = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:b/><w:color w:val="C00000"/><w:sz w:val="40"/>'
const LOOK = '<b><20><#c00000><Courier>'

describe('Enter at the end of formatted text', () => {
  for (const wait of [false, true]) {
    const when = wait ? 'after the engine answered' : 'typed on at once'
    test(`goes on in the format of the file's text and of text formatted here (${when})`, async () => {
      const e = await editor(await bareDocx(p(run('plain '), run('rich', RICH)) + para('last')))
      e.select('0', 10)
      e.enter()
      if (wait) await e.settle()
      expect(e.ed.state()).toMatchObject({ b: true, sz: 20, color: '#c00000' })
      e.type('next')
      e.ed.toggle('i')
      e.type(' it')
      e.enter()
      if (wait) await e.settle()
      e.type('third')
      await e.settle()
      const want = ['plain |rich' + LOOK, 'next' + LOOK + '| it<b><i>' + LOOK.slice(3), 'third<b><i>' + LOOK.slice(3), 'last']
      expect(e.looks()).toEqual(want)
      expect((await e.reopened()).looks()).toEqual(want)
      while (e.ed.canUndo) e.ed.undo()
      expect(e.looks()).toEqual(['plain |rich' + LOOK, 'last'])
      while (e.ed.canRedo) e.ed.redo()
      expect((await e.reopened()).looks()).toEqual(want)
    })
  }

  test('a format picked with nothing typed in it goes along, one taken off stays off', async () => {
    const e = await editor(await bareDocx(p(run('bold', '<w:b/>'))))
    e.select('0', 4)
    e.ed.toggle('b')
    e.ed.toggle('i')
    e.enter()
    await e.settle()
    e.type('it')
    expect(e.looks()).toEqual(['bold<b>', 'it<i>'])
    expect((await e.reopened()).looks()).toEqual(['bold<b>', 'it<i>'])
  })

  test('the empty paragraph has the format in the file, and is typed in after opening it again', async () => {
    const e = await editor(await bareDocx(p(run('rich', RICH))))
    e.select('0', 4)
    e.enter()
    const again = await e.reopened()
    expect(again.xml).toMatch(/<w:p><w:pPr><w:rPr><w:rFonts [^>]*Courier New[^>]*\/><w:b\/><w:color w:val="C00000"\/><w:sz w:val="40"\/><\/w:rPr><\/w:pPr><\/w:p>/)
    again.select('1', 0)
    expect(again.ed.state()).toMatchObject({ b: true, sz: 20 })
    again.type('x')
    // (shown so before the engine answers)
    expect(again.looks()).toEqual(['rich' + LOOK, 'x' + LOOK])
    expect((await again.reopened()).looks()).toEqual(['rich' + LOOK, 'x' + LOOK])
  })

  test('plain text goes on plain where the mark of its paragraph is not, before other text and after it', async () => {
    const e = await editor(await bareDocx(`<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>${run('plain')}</w:p>`))
    e.select('0', 5)
    e.enter()
    await e.settle()
    e.type('next')
    expect((await e.reopened()).looks()).toEqual(['plain', 'next'])
  })

  test('a link, a comment and a tracked change stay where they are', async () => {
    const link = '<w:hyperlink w:anchor="a"><w:r><w:rPr><w:b/><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t>link</w:t></w:r></w:hyperlink>'
    const ins = `<w:ins w:id="7" w:author="Ann" w:date="2024-01-01T00:00:00Z">${run('new', '<w:b/>')}</w:ins>`
    const e = await editor(await bareDocx(p(run('to ', '<w:b/>'), link) + p(ins) + p(run('noted', '<w:b/>'))))
    e.select('2', 5)
    expect(e.ed.markComment('A0000001', e.ed.commentRange(e.select('2', 0, 5))!)).toBe(true)
    e.select('2', 5)
    e.enter()
    await e.settle()
    e.type('c')
    expect(e.looks().slice(2)).toEqual(['noted<b><cm>', 'c<b>'])
    e.select('1', 3)
    e.enter()
    e.select('0', 7)
    e.enter()
    await e.settle()
    e.type('a')
    e.select('3', 0)
    e.type('b')
    const again = await e.reopened()
    expect(again.looks()[1]).toBe('a<b>')
    expect(again.looks()[3]).toBe('b<b>')
    expect(again.xml.match(/<w:ins /g)?.length).toBe(1)
  })

  test('of a heading: the next paragraph is as its own style says', async () => {
    const styles = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:next w:val="Normal"/><w:rPr><w:sz w:val="32"/></w:rPr></w:style>'
    const head = `<w:p><w:pPr><w:pStyle w:val="H1"/><w:rPr><w:color w:val="C00000"/></w:rPr></w:pPr>${run('Head', '<w:color w:val="C00000"/>')}</w:p>`
    for (const wait of [false, true]) {
      const e = await editor(await bareDocx(head, { styles }))
      e.ed.styles = [{ id: 'H1', name: 'heading 1', next: 'Normal' }] as StyleInfo[]
      e.select('0', 4)
      e.enter()
      if (wait) await e.settle()
      e.type('text')
      await e.settle()
      expect(e.looks()).toEqual(['Head<16><#c00000>', 'text'])
      expect((await e.reopened()).looks()).toEqual(['Head<16><#c00000>', 'text'])
      // (within the heading it stays one)
      e.select('0', 2)
      e.enter()
      expect((await e.reopened()).looks()).toEqual(['He<16><#c00000>', 'ad<16><#c00000>', 'text'])
    }
  })
})

describe('a paragraph emptied', () => {
  for (const wait of [false, true])
    test(`keeps the format of its text${wait ? ' (after the engine answered)' : ''}; undo brings the text back`, async () => {
      const e = await editor(await bareDocx(p(run('ab', RICH), run('cd')) + para('last')))
      e.select('0', 4)
      for (let o = 4; o; o--) {
        opBackspace(e.ed, e.select('0', o))
        if (wait) await e.settle()
      }
      e.select('0', 0)
      expect(e.ed.state()).toMatchObject({ b: true, sz: 20 })
      e.type('new')
      expect((await e.reopened()).looks()).toEqual(['new' + LOOK, 'last'])
      while (e.ed.canUndo) e.ed.undo()
      expect((await e.reopened()).looks()).toEqual(['ab' + LOOK + '|cd', 'last'])
    })

  test('typing over all of it takes the format it starts with; over several paragraphs deleted, that of the last', async () => {
    const e = await editor(await bareDocx(p(run('ab', RICH), run('cd')) + p(run('ef', '<w:i/>'))))
    opInsert(e.ed, e.select('0', 0, 4), 'x')
    await e.settle()
    expect(e.looks()).toEqual(['x' + LOOK, 'ef<i>'])
    e.ed.undo()
    await e.settle()
    opDelete(e.ed, (e.select('0', 0), { a: { pa: '0', o: 0 }, f: { pa: '1', o: 2 } }))
    await e.settle()
    e.select('0', 0)
    e.type('y')
    expect((await e.reopened()).looks()).toEqual(['y<i>'])
  })

  test('text without a format leaves none, and nothing is written for it', async () => {
    const e = await editor(await bareDocx(para('ab')))
    e.select('0', 2)
    e.enter()
    e.type('c')
    opBackspace(e.ed, e.select('1', 1))
    expect((await e.reopened()).xml).not.toContain('<w:rPr>')
  })
})

test('the number of an item has the format picked before its text is typed; Enter goes on in that of the text, and leaves the item as it is', async () => {
  const e = await editor(await bareDocx(para('x')))
  opDelete(e.ed, e.select('0', 0, 1))
  e.select('0', 0)
  e.ed.setList('number')
  await e.settle()
  e.ed.setSize(24)
  e.type('big')
  const sizes = (x: typeof e) => x.st.blocks.map((b) => (b as Paragraph).marker?.s.sz)
  expect(sizes(await e.reopened())).toEqual([24])
  e.ed.setSize(36)
  e.type(' bigger')
  e.enter()
  await e.settle()
  e.type('next')
  const again = await e.reopened()
  expect(sizes(again)).toEqual([24, 36])
  expect(again.looks()).toEqual(['big<24>| bigger<36>', 'next<36>'])
  e.enter()
  e.enter()
  await e.settle()
  expect(e.ed.para('2')!.lst).toBeUndefined()
})

describe('a mark with a look of its own beside plain text of the file', () => {
  const NUMBERS = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
  const RED = '<w:rPr><w:b/><w:color w:val="C00000"/></w:rPr>'
  const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
  const own = (text: string, { list = true, rPr = '', mark = RED } = {}) => `<w:p><w:pPr>${list ? NUM : ''}${mark}</w:pPr>${run(text, rPr)}</w:p>`
  const open = async (body: string) => editor(
      await bareDocx(body, {
        rels: '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
        types: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
        files: { 'word/numbering.xml': wordPart('numbering', NUMBERS) },
      }),
    )
  /** the look of the mark of each paragraph, as it is written */
  const marks = (xml: string) => [...xml.matchAll(/<w:p>.*?<\/w:p>/g)].map((m) => /<w:pPr>.*?(<w:rPr>.*?<\/w:rPr>)?<\/w:pPr>/.exec(m[0])?.[1] ?? '')
  const body = (xml: string) => /<w:body>.*<\/w:body>/s.exec(xml)![0]

  for (const list of [true, false])
    for (const rPr of ['', '<w:lang w:val="de-DE"/>'])
      test(`stays with Enter, ${list ? 'the number' : 'the mark'} of both; what is typed is plain${rPr ? ' (a run that only says its language)' : ''}`, async () => {
        const e = await open(own('item', { list, rPr }) + para('last'))
        e.select('0', 4)
        e.enter()
        await e.settle()
        // (the empty line is typed in plain, whatever its mark looks like)
        expect(e.ed.state()!.b).toBe(false)
        e.type('two')
        expect(e.looks()).toEqual(['item', 'two', 'last'])
        const again = await e.reopened()
        expect(marks(again.xml)).toEqual([RED, RED, ''])
        expect(again.looks()).toEqual(['item', 'two', 'last'])
        if (list) expect(again.st.blocks.slice(0, 2).map((b) => (b as Paragraph).marker?.s.color)).toEqual(['#c00000', '#c00000'])
        while (e.ed.canUndo) e.ed.undo()
        expect(marks((await e.reopened()).xml)).toEqual([RED, ''])
      })

  // (as most documents have it: the text says its size or font, the number its colour)
  for (const list of [true, false])
    for (const wait of [true, false])
      test(`${list ? 'the number' : 'the mark'} of a new paragraph has the look of the text over its own; the one there stays, and what is typed goes by the text${wait ? '' : ' (typed at once)'}`, async () => {
        const FONT = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>'
        for (const [rPr, look, mark] of [
          ['<w:sz w:val="24"/>', '<12>', '<w:b/><w:color w:val="C00000"/><w:sz w:val="24"/>'],
          [FONT, '<Courier>', FONT + '<w:b/><w:color w:val="C00000"/>'],
          ['<w:color w:val="0000FF"/>', '<#0000ff>', '<w:b/><w:color w:val="0000FF"/>'],
          ['<w:b w:val="0"/>', '', '<w:b w:val="0"/><w:color w:val="C00000"/>'],
        ]) {
          const e = await open(own('item', { list, rPr }) + para('last'))
          e.select('0', 4)
          e.enter()
          if (wait) await e.settle()
          expect(e.ed.state()!.b).toBe(false)
          e.type('two')
          e.enter()
          if (wait) await e.settle()
          e.type('three')
          const again = await e.reopened()
          expect(marks(again.xml)).toEqual([RED, `<w:rPr>${mark}</w:rPr>`, `<w:rPr>${mark}</w:rPr>`, ''])
          expect(e.looks()).toEqual(['item' + look, 'two' + look, 'three' + look, 'last'])
          expect(again.looks()).toEqual(e.looks())
          while (e.ed.canUndo) e.ed.undo()
          expect(marks((await e.reopened()).xml)).toEqual([RED, ''])
        }
      })

  test('a run that says a font or a language for one script leaves those of the mark for the others', async () => {
    const [F, B] = ['<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>', '<w:b/>']
    const THEME = '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>'
    const LANG = '<w:lang w:val="de-DE" w:eastAsia="ja-JP"/>'
    for (const [mark, rPr, want] of [
      // only which script its signs are of (Word writes that on Chinese and Japanese text): no look
      [F + B, '<w:rFonts w:hint="eastAsia"/>', F + B],
      [F + B, '<w:rFonts w:hint="eastAsia"/><w:sz w:val="40"/>', '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:hint="eastAsia"/><w:b/><w:sz w:val="40"/>'],
      [F + B, '<w:rFonts w:eastAsia="SimSun"/>', '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:eastAsia="SimSun"/><w:b/>'],
      // a font of the theme and one by its name take each other's place, script by script
      [THEME + B, '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>', '<w:rFonts w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi" w:ascii="Arial" w:hAnsi="Arial"/><w:b/>'],
      [THEME + B, '<w:rFonts w:cs="Arial"/>', '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cs="Arial"/><w:b/>'],
      ['<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Arial"/>' + B, THEME, THEME + B],
      // a language alone is no look; beside one it goes along, for its script
      [B + LANG, '<w:lang w:val="fr-FR"/>', B + LANG],
      [B + LANG, '<w:sz w:val="40"/><w:lang w:val="fr-FR"/>', '<w:b/><w:sz w:val="40"/><w:lang w:val="fr-FR" w:eastAsia="ja-JP"/>'],
    ]) {
      const e = await open(own('item', { rPr, mark: `<w:rPr>${mark}</w:rPr>` }) + para('last'))
      e.select('0', 4)
      e.enter()
      e.type('two')
      const again = await e.reopened()
      const [was, is] = marks(again.xml)
      expect(was).toBe(`<w:rPr>${mark}</w:rPr>`)
      expect(is).toBe(`<w:rPr>${want}</w:rPr>`)
      expect(again.xml).toContain(`<w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">two</w:t>`)
      while (e.ed.canUndo) e.ed.undo()
      expect(marks((await e.reopened()).xml)).toEqual([`<w:rPr>${mark}</w:rPr>`, ''])
    }
  })

  test('what the character style of the text says goes over the mark too', async () => {
    const parts = { styles: '<w:style w:type="character" w:styleId="Sea"><w:name w:val="Sea"/><w:rPr><w:color w:val="0000FF"/></w:rPr></w:style>' }
    const e = await editor(await bareDocx(own('item', { list: false, rPr: '<w:rStyle w:val="Sea"/>' }), parts))
    e.select('0', 4)
    e.enter()
    await e.settle()
    expect(e.ed.state()).toMatchObject({ b: false, color: '#0000ff' })
    e.type('two')
    const again = await e.reopened()
    expect(marks(again.xml)).toEqual([RED, '<w:rPr><w:rStyle w:val="Sea"/><w:b/></w:rPr>'])
    expect(again.looks()).toEqual(['item<#0000ff>', 'two<#0000ff>'])
  })

  test('stays where all of the text is deleted and typed again', async () => {
    const e = await open(own('item', { list: false }))
    opDelete(e.ed, e.select('0', 0, 4))
    await e.settle()
    e.select('0', 0)
    expect(e.ed.state()!.b).toBe(false)
    e.type('new')
    expect(e.looks()).toEqual(['new'])
    const again = await e.reopened()
    expect([marks(again.xml), again.looks()]).toEqual([[RED], ['new']])
  })

  for (const list of [true, false])
    for (const wait of [false, true])
      test(`Enter at the start and Backspace give ${list ? 'an item' : 'a paragraph'} back as it was${wait ? ' (after the engine answered)' : ''}`, async () => {
        // (formatted text too: with another look than its mark, and with a mark that has none)
        for (const [rPr, mark] of [['', RED], ['<w:i/>', RED], ['<w:i/>', '']]) {
          const e = await open(own('item', { list, rPr, mark }) + para('last'))
          const was = body((await e.reopened()).xml)
          e.select('0', 0)
          e.enter()
          if (wait) await e.settle()
          // (in a list Backspace takes the item out of it: Delete in the empty one)
          if (list) opDeleteForward(e.ed, e.select('0', 0))
          else opBackspace(e.ed, e.select('1', 0))
          expect(e.st.blocks.length).toBe(2)
          expect(body((await e.reopened()).xml)).toBe(was)
        }
      })

  test('what is saved is the same for text of the file and for text typed since', async () => {
    for (const list of [true, false])
      for (const rPr of ['', '<w:i/>']) {
        const out: string[] = []
        for (const reopen of [false, true]) {
          let e: Awaited<ReturnType<typeof editor>> = await open(own('item', { list, rPr }))
          for (const text of ['two', 'three']) {
            const last = String(e.st.blocks.length - 1)
            e.select(last, e.len(last))
            e.enter()
            e.type(text)
            if (reopen) e = await e.reopened()
          }
          const { xml } = await e.reopened()
          out.push(marks(xml).join('|') + e.looks().join('|'))
        }
        expect(out[1]).toBe(out[0])
        expect(out[0]).toContain(rPr ? '<w:rPr><w:b/><w:i/><w:color w:val="C00000"/></w:rPr>' : RED)
        expect(out[0]).toStartWith(RED + '|')
      }
  })
})

test('in a table cell, and with changes tracked', async () => {
  const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(run('rich', RICH))}</w:tc></w:tr></w:tbl>`
  const e = await editor(await bareDocx(cell + p(run('bold', '<w:b/>'))))
  e.select('0.0.0.0', 4)
  e.enter()
  await e.settle()
  e.type('next')
  e.ed.tracking = true
  e.select('1', 4)
  e.enter()
  await e.settle()
  e.type('x')
  // (all of it deleted: it is still there, and what is typed beside it has its look)
  opDelete(e.ed, e.select('1', 0, 4))
  const again = await e.reopened()
  const t = again.st.blocks[0] as Extract<Block, { t: 'tbl' }>
  expect(t.rows[0].cells[0].blocks.map((b) => lookOf(b as Paragraph))).toEqual(['rich' + LOOK, 'next' + LOOK])
  expect(again.looks()).toEqual(['bold<b>', 'x<b>'])
  expect((again.st.blocks[2] as Paragraph).runs[0]).toMatchObject({ tc: { k: 'ins' } })
})

test('random edits: what the editor shows is what the saved file has', async () => {
  let seed = 7
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  for (let round = 0; round < 60; round++) {
    const e = await editor(await bareDocx(p(run('one', RICH), run(' two')) + `<w:p><w:pPr><w:rPr><w:i/></w:rPr></w:pPr></w:p>` + p(run('three', '<w:b/>')) + (round % 2 ? `<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>${run('four')}</w:p>` : '')))
    const steps: string[] = []
    for (let k = 0; k < 14; k++) {
      const pa = String(rnd(e.st.blocks.length))
      const n = e.len(pa)
      const o = rnd(3) ? n : rnd(n + 1)
      e.select(pa, o)
      const what = rnd(7)
      steps.push(`${what}@${pa}:${o}`)
      if (what < 2) e.enter()
      else if (what === 2) e.type('t' + k)
      else if (what === 3 && n) opDelete(e.ed, e.select(pa, 0, n))
      else if (what === 4) (e.ed.toggle(rnd(2) ? 'b' : 'i'), e.type('f' + k))
      else if (what === 5 && n) opBackspace(e.ed, e.select(pa, n))
      else if (what === 6) rnd(2) ? e.ed.undo() : e.ed.redo()
      if (rnd(2)) await e.settle()
    }
    await e.settle()
    // (an empty paragraph too: what is typed there)
    e.st.blocks.forEach((b, i) => !(b as Paragraph).runs.length && opInsert(e.ed, e.select(String(i), 0), 'z'))
    const shown = e.looks()
    await e.settle()
    expect([steps, e.looks()]).toEqual([steps, shown])
    expect([steps, (await e.reopened()).looks()]).toEqual([steps, shown])
  }
})
