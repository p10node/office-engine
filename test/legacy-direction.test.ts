/** Text and tables that run from right to left, in RTF and OpenDocument text: Word orders a run by what the run says. */
import { afterEach, describe, expect, test } from 'bun:test'
import { closeAll, open } from './odt-check'
import { bytesOf, directions, openDoc, textRuns } from './legacy-open'
import { odtFile } from './odt-builder'

afterEach(closeAll)

/** a paragraph as Word writes it: the direction the text has not first, then its own */
const FONTS = String.raw`{\fonttbl{\f1\fswiss\fcharset0 Arial;}{\f2\fswiss\fcharset177 Arial (Hebrew);}{\f3\fswiss\fcharset178 Arial (Arabic);}}`
const rtf = (body: string, head = '') => bytesOf(String.raw`{\rtf1\ansi\ansicpg1252\deff1\deflang1033` + FONTS + head + '\n' + body + '}')
const LTR = String.raw`\rtlch\fcs1 \af1 \ltrch\fcs0 \f1\lang1033 `
const HEBREW = String.raw`\ltrch\fcs1 \af2 \rtlch\fcs0 \f2\lang1037 `

describe('RTF: the direction of a run', () => {
  test('the last of the two directions before the text is its own', async () => {
    const d = await openDoc(rtf(String.raw`\pard\plain\rtlpar {${HEBREW}\'e0\'e1 (\'e2) 56%.}{${LTR}Office}{${HEBREW}\'e3}\par`), 'a.rtf')
    expect(directions(d.xml)).toEqual([['אב (ג) 56%.', true], ['Office', false], ['ד', true]])
    expect(textRuns(d.paras[0]).map((r) => !!r.s?.rtl)).toEqual([true, false, true])
  })

  test('it ends with its group, and with \\plain', async () => {
    const d = await openDoc(rtf(String.raw`\pard\plain a{\rtlch b{\ltrch c}d}e \rtlch f\plain g\par`), 'a.rtf')
    expect(directions(d.xml)).toEqual([['a', false], ['b', true], ['c', false], ['d', true], ['e ', false], ['f', true], ['g', false]])
  })

  test('ordinary text of Word says both directions and has none written', async () => {
    const d = await openDoc(rtf(String.raw`\pard\plain ${LTR}{${LTR}one}{${LTR}\b two}\par`), 'a.rtf')
    expect(d.xml).not.toMatch(/<w:(rtl|cs)\b/)
  })

  test('a style that is right to left, and text of it that is not', async () => {
    const styles = String.raw`{\stylesheet{\s0 ${LTR}Normal;}{\s1\rtlpar ${HEBREW}Hebrew;}}`
    const d = await openDoc(rtf(String.raw`\pard\plain\s1\rtlpar ${HEBREW}\'e0{${LTR}x}\par`, styles), 'a.rtf')
    expect(await d.part('word/styles.xml')).toMatch(/w:styleId="Hebrew">.*?<w:rtl\/>/)
    expect(textRuns(d.paras[0]).map((r) => !!r.s?.rtl)).toEqual([true, false])
    expect(d.xml).toContain('<w:rtl w:val="0"/>')
  })

  test('the language of the text is that of its script', async () => {
    const d = await openDoc(rtf(String.raw`\pard\plain {${HEBREW}\'e0}{\rtlch\fcs0 \af1 \ltrch\fcs1 \f1\lang1054 \u3585?}{${LTR}\lang1031 x}\par`), 'a.rtf')
    expect([...d.xml.matchAll(/<w:lang [^>]*>/g)].map((m) => m[0])).toEqual(['<w:lang w:bidi="he-IL"/>', '<w:lang w:bidi="th-TH"/>', '<w:lang w:val="de-DE"/>'])
    // (Thai is a complex script that runs from left to right)
    expect(d.xml).toMatch(/<w:cs\/><w:lang w:bidi="th-TH"\/>/)
  })

  test('a section that is right to left', async () => {
    const d = await openDoc(rtf(String.raw`\sectd\rtlsect\cols2 \pard\plain a\par`), 'a.rtf')
    expect(d.xml).toMatch(/<w:bidi\/><\/w:sectPr>/)
  })
})

describe('ODT: the direction of a run', () => {
  const rl = '<style:style style:name="R" style:family="paragraph"><style:paragraph-properties style:writing-mode="rl-tb"/></style:style>'
  const bold = '<style:style style:name="B" style:family="text"><style:text-properties style:font-weight-complex="bold" fo:language="de" fo:country="DE"/></style:style>'
  const odt = async (body: string) => openDoc(await odtFile({ body, auto: rl + bold }), 'a.odt')

  test('right-to-left words with their brackets, spaces and numbers; other words are left to right', async () => {
    const d = await odt('<text:p text:style-name="R">שלום (עולם) 56%, Office 365 و 12.</text:p><text:p>see שלום 56 עולם (now).</text:p><text:p>plain (56).</text:p>')
    expect(directions(d.xml)).toEqual([
      ['שלום (עולם) 56%, ', true], ['Office 365', false], [' و 12.', true],
      ['see ', false], ['שלום 56 עולם', true], [' (now).', false],
      ['plain (56).', false],
    ])
    expect(d.paras.map((p) => textRuns(p).map((r) => !!r.s?.rtl))).toEqual([[true, false, true], [false, true, false], [false]])
  })

  test('over spans, objects and fields between the words', async () => {
    const d = await odt(
      '<text:p text:style-name="R">שלום<text:span text:style-name="B"> (א</text:span>ב)<text:bookmark text:name="x"/> <text:page-number text:select-page="current">7</text:page-number> עמוד</text:p>',
    )
    expect(directions(d.xml)).toEqual([['שלום', true], [' (א', true], ['ב)', true], [' ', true], ['7', true], [' עמוד', true]])
    // the order of the elements: the language comes last
    expect(d.xml).toContain('<w:bCs/><w:rtl/><w:lang w:val="de-DE"/>')
    expect(textRuns(d.paras[0])[1].s?.bCs).toBe(true)
  })

  test('a paragraph edited and saved as .odt has no element more', async () => {
    const d = await open(await odtFile({ body: '<text:p text:style-name="R">שלום (עולם) Office 12 עולם</text:p><text:p>see שלום 56</text:p>', auto: rl }))
    for (const [text, at] of [['שלום', 4], ['see', 3]] as const) {
      d.select(text, at)
      d.ed.insertText('!')
      await d.settle()
    }
    const { content } = await d.save()
    expect(content).toContain('<text:p text:style-name="R">שלום! (עולם) Office 12 עולם</text:p><text:p>see! שלום 56</text:p>')
    expect(d.warnings).toEqual([])
  })
})

describe('ODT: a table that is right to left', () => {
  const cell = (t: string) => `<table:table-cell><text:p>${t}</text:p></table:table-cell>`
  const table = (props: string) =>
    [`<style:style style:name="T" style:family="table"><style:table-properties style:width="200pt" ${props}/></style:style>`, `<table:table table:style-name="T"><table:table-column table:number-columns-repeated="2"/><table:table-row>${cell('First')}${cell('Second')}</table:table-row></table:table><text:p/>`]
  const made = async (props: string, generator = 'LibreOffice/24.2') => {
    const [auto, body] = table(props)
    const meta = `<?xml version="1.0"?><office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"><office:meta><meta:generator>${generator}</meta:generator></office:meta></office:document-meta>`
    const d = await openDoc(await odtFile({ body, auto, files: { 'meta.xml': meta } }), 'a.odt')
    const { bidi, align, indL } = d.tables[0]
    return { bidi, align, indL, visual: d.xml.includes('<w:tblPr><w:bidiVisual/><w:tblW') }
  }

  test('its columns are, and its place is counted from the right', async () => {
    expect(await made('style:writing-mode="rl-tb"')).toEqual({ bidi: true, align: undefined, indL: undefined, visual: true })
    expect(await made('style:writing-mode="rl" fo:margin-right="20pt" fo:margin-left="5pt"')).toEqual({ bidi: true, align: undefined, indL: 20, visual: true })
    expect(await made('style:writing-mode="rl-tb" table:align="right"')).toEqual({ bidi: true, align: undefined, indL: undefined, visual: true })
    expect(await made('style:writing-mode="rl-tb" table:align="left"')).toEqual({ bidi: true, align: 'right', indL: undefined, visual: true })
    // (Word calls the side a table begins at left)
    expect(await made('style:writing-mode="rl-tb" table:align="left"', 'MicrosoftOffice/15.0 MicrosoftWord')).toEqual({ bidi: true, align: undefined, indL: undefined, visual: true })
    expect(await made('style:writing-mode="lr-tb" table:align="right"')).toEqual({ bidi: undefined, align: 'right', indL: undefined, visual: false })
  })

  test('it stays right to left when the file is saved as .odt, at its side when it is made narrower', async () => {
    const [auto, body] = table('style:writing-mode="rl-tb"')
    const d = await open(await odtFile({ body, auto }))
    d.select('First', 5)
    d.ed.insertText('!')
    await d.settle()
    const { blob, content } = await d.save()
    expect(content).toContain('First!')
    const again = await openDoc(blob, 'a.odt')
    expect(again.tables[0].bidi).toBe(true)
    // (the narrower table has to say its side: the one it began at)
    d.ed.setColumnWidths(0, [60, 60])
    const narrow = await openDoc((await d.save()).blob, 'a.odt')
    expect(narrow.tables[0].bidi).toBe(true)
    expect(narrow.tables[0].align).toBeUndefined()
    expect((await d.save()).content).toMatch(/style:width="120pt"[^>]*table:align="right"/)
  })
})
