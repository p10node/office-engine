/** Text of the older formats that came out as other letters, or not at all: code pages, fields, ruby, notes. */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { bytesOf, openDoc, textOf, textRuns } from './legacy-open'
import { odtFile } from './odt-builder'
import { closeAll, open } from './odt-check'

afterEach(closeAll)

describe('RTF: the code page of complex script text (#1552)', () => {
  const FONTS = String.raw`{\fonttbl{\f1\fswiss\fcharset0 Arial;}{\f2\fnil\fcharset1 Any;}{\f3\fswiss\fcharset222 Tahoma;}{\f4\fswiss\fcharset204 Arial (Cyrillic);}{\f5\fnil\cpg1251 Old;}{\f6\fnil Bare;}}`
  const text = async (body: string, ansi = 1252) => textOf((await openDoc(bytesOf(String.raw`{\rtf1\ansi\ansicpg${ansi}\deff1` + FONTS + String.raw`\pard\plain ${body}\par}`), 'a.rtf')).paras[0])
  /** as Word writes it: the direction the text has not, then its own with the script and the language */
  const thai = String.raw`\rtlch\fcs0 \afs22 \ltrch\fcs1 \lang1054 `

  test('a font of the Western set, of any set and of none: the language says it', async () => {
    for (const f of [1, 2, 6]) expect(await text(String.raw`{${thai}\f${f} \'c0\'d2\'c9\'d2\'e4\'b7\'c2}`)).toBe('ภาษาไทย')
    // (the same bytes as they are, not escaped)
    expect(await text(`{${thai}\\f1 \xc0\xd2\xc9\xd2}`)).toBe('ภาษา')
  })

  test('Hebrew, Arabic, Persian and Vietnamese too', async () => {
    const rtl = (lang: number, s: string) => text(String.raw`{\ltrch\fcs1 \af1 \rtlch\fcs0 \f1\lang${lang} ${s}}`)
    expect(await rtl(1037, String.raw`\'f9\'ec\'e5\'ed`)).toBe('שלום')
    expect(await rtl(1025, String.raw`\'e5\'d0\'c7`)).toBe('هذا')
    expect(await rtl(1065, String.raw`\'81\'ed`)).toBe('پي')
    expect(await text(String.raw`{\rtlch\fcs0 \af1 \ltrch\fcs1 \f1\lang1066 Vi\'ea\'f2t \'d0\'f5n}`)).toBe('Viê\u0323t Đơn')
  })

  test('a font that names its set, or a page, is read by that', async () => {
    expect(await text(String.raw`{${thai}\f3 \'c0\'d2}`)).toBe('ภา')
    expect(await text(String.raw`{${thai}\f4 \'c0\'d2}`)).toBe('АТ')
    expect(await text(String.raw`{${thai}\f5 \'c0\'d2}`)).toBe('АТ')
  })

  test('text that is of no complex script is read by its font, whatever its language', async () => {
    expect(await text(String.raw`{\rtlch\fcs1 \af1\alang1054 \ltrch\fcs0 \f1\lang1036 \'e9t\'e9}`)).toBe('été')
    expect(await text(String.raw`{\f1\lang1066 \'e3\'f5}`)).toBe('ãõ')
    expect(await text(String.raw`{${thai}\f1 \'c0}{\rtlch\fcs1 \af1 \ltrch\fcs0 \f1 \'c0}`)).toBe('ภÀ')
    // (complex script text in a language that has no code page of its own, or in none that is known)
    expect(await text(String.raw`{\rtlch\fcs0 \af1 \ltrch\fcs1 \f1\lang1081 \u2309?\'e9}`)).toBe('अé')
  })

  test('in a document of another code page', async () => {
    expect(await text(String.raw`{${thai}\f1 \'c0\'d2}`, 932)).toBe('ภา')
  })
})

describe('RTF: a field without a result stays a field (#1639)', () => {
  const open = (body: string) => openDoc(bytesOf(String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}{\*\revtbl{Unknown;}{Ann;}}\pard ` + body + String.raw`\par}`), 'a.rtf')
  const field = (instr: string, result = String.raw`{\fldrslt }`, look = '') => String.raw`{\field{\*\fldinst {${look} ${instr}}}${result}}`
  const kept = (instr: string) => `<w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve"> ${instr} </w:instrText><w:fldChar w:fldCharType="separate"/><w:fldChar w:fldCharType="end"/>`

  test('a fraction, with the look of its instruction', async () => {
    const d = await open(String.raw`Sugar: ${field(String.raw`EQ \\f(1,2) `, undefined, String.raw`\b `)} cup`)
    expect(d.xml).toContain(`<w:r><w:rPr><w:b/><w:bCs/></w:rPr>${kept(String.raw`EQ \f(1,2)`)}</w:r>`)
    expect(textOf(d.paras[0])).toBe('Sugar:  cup')
  })

  test('other instructions the file stores no result for, with or without a place for it', async () => {
    const d = await open(field('MERGEFIELD "A & B"') + field('REF place', '') + field('= 1 + 2'))
    for (const instr of ['MERGEFIELD "A &amp; B"', 'REF place', '= 1 + 2']) expect(d.xml).toContain(kept(instr))
  })

  test('before a bookmark that ends in the empty result', async () => {
    const d = await open(String.raw`{\*\bkmkstart m}` + field('REF a', String.raw`{\fldrslt {\*\bkmkend m}}`) + 'z')
    expect(d.xml).toMatch(/<w:bookmarkStart [^>]*\/><w:r><w:fldChar.*?<\/w:r><w:bookmarkEnd [^>]*\/><w:r>/)
  })

  test('one that was deleted is deleted', async () => {
    const d = await open(String.raw`a{\deleted\revauthdel1 ${field(String.raw`EQ \\f(1,2)`)}}b`)
    expect(d.xml).toMatch(/<w:del [^>]*><w:r><w:fldChar w:fldCharType="begin"\/><w:delInstrText [^>]*> EQ \\f\(1,2\) <\/w:delInstrText>/)
    expect(d.xml).not.toContain('<w:instrText')
  })

  test('a result that is there is all there is; a phonetic guide is one; a link to nothing is none', async () => {
    const d = await open(field('REF a', String.raw`{\fldrslt here}`) + field(String.raw`EQ \\o\\ad(\\s\\up 9(ka),X)`) + field('HYPERLINK "https://example.com"'))
    expect(d.xml).toContain('<w:ruby>')
    expect(d.xml).not.toContain('w:instrText')
  })
})

describe('ODT: phonetic guides and emphasis marks', () => {
  const text = (name: string, props: string) => `<style:style style:name="${name}" style:family="text"><style:text-properties ${props}/></style:style>`
  const ALIGN = '<style:style style:name="Ru" style:family="ruby"><style:ruby-properties style:ruby-align="distribute-space" style:ruby-position="above"/></style:style>'
  const AUTO = ALIGN + text('Small', 'fo:font-size="5pt" fo:color="#ff0000"') + text('Big', 'fo:font-size="20pt" style:language-asian="zh" style:country-asian="CN"')
  const ruby = (base: string, guide: string, style = 'Small') => `<text:ruby text:style-name="Ru"><text:ruby-base>${base}</text:ruby-base><text:ruby-text text:style-name="${style}">${guide}</text:ruby-text></text:ruby>`
  const odt = (body: string, auto = AUTO) => odtFile({ body, auto })
  const guides = (p: Paragraph) => p.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'ref' ? `${r.text}/${r.ruby?.text ?? ''}` : r.t))

  test('text:ruby is a guide over its text', async () => {
    const d = await openDoc(await odt(`<text:p>a ${ruby('漢<text:span text:style-name="Big">字</text:span>', 'かん<text:s/>じ')} b<text:span text:style-name="Big">${ruby('大', 'da', 'none')}</text:span></text:p>`), 'a.odt')
    expect(guides(d.paras[0])).toEqual(['a ', '漢字/かん じ', ' b', '大/da'])
    expect(d.xml).toContain('<w:rubyPr><w:rubyAlign w:val="distributeSpace"/><w:hps w:val="10"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="24"/><w:lid w:val="ja-JP"/></w:rubyPr>')
    // (without a size of its own half of the text's)
    expect(d.xml).toContain('<w:hps w:val="20"/><w:hpsRaise w:val="38"/><w:hpsBaseText w:val="40"/><w:lid w:val="zh-CN"/>')
    const [first] = d.paras[0].runs.flatMap((r) => (r.t === 'ref' && r.ruby ? [r.ruby] : []))
    expect(first.s).toMatchObject({ sz: 5, color: '#ff0000' })
  })

  test('one with no guide text, or with more than text in it, is its text', async () => {
    const d = await openDoc(await odt(`<text:p>${ruby('漢', ' ')}${ruby('字<text:bookmark text:name="here"/>', 'じ')}</text:p>`), 'a.odt')
    expect(guides(d.paras[0])).toEqual(['漢字'])
    expect(d.xml).toContain('w:name="here"')
  })

  test('style:text-emphasize', async () => {
    const marks = ['dot above', 'disc above', 'accent above', 'circle above', 'dot below', 'none']
    const d = await openDoc(await odt(marks.map((_, i) => `<text:p><text:span text:style-name="E${i}">x</text:span></text:p>`).join(''), marks.map((m, i) => text(`E${i}`, `style:text-emphasize="${m}" fo:language="ja" fo:country="JP"`)).join('')), 'a.odt')
    expect(d.paras.map((p) => textRuns(p)[0].s?.em)).toEqual(['dot', 'dot', 'comma', 'circle', 'underDot', undefined])
    expect(d.xml).toContain('<w:em w:val="dot"/><w:lang w:val="ja-JP"/>')
  })

  test('both stay in the file when their paragraph is edited and saved as .odt', async () => {
    const guide = ruby('漢<text:span text:style-name="Big">字</text:span>', 'かんじ')
    const body = `<text:p>one ${guide} two <text:span text:style-name="Dots">重要</text:span></text:p>`
    const d = await open(await odt(body, AUTO + text('Dots', 'style:text-emphasize="dot above"')))
    d.select('one', 3)
    d.ed.insertText('!')
    await d.settle()
    const { content } = await d.save()
    expect(content).toContain(body.replace('one', 'one!'))
    expect(d.warnings).toEqual([])
    // the look of all the paragraph set: the guide is still one
    d.select('one')
    d.ed.toggle('b')
    await d.settle()
    const bold = await d.save()
    expect(bold.content).toContain(guide)
    expect(d.warnings).toEqual([])
    const again = await openDoc(bold.blob, 'a.odt')
    expect(guides(again.paras[0])).toEqual(['one! ', '漢字/かんじ', ' two ', '重要'])
    expect(again.paras[0].runs.map((r) => 's' in r && !!r.s?.b)).toEqual([true, true, true, true])
    expect(textRuns(again.paras[0]).map((r) => r.s?.em)).toEqual([undefined, undefined, 'dot'])
  })
})
