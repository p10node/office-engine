/** Italics in the headings of a Word document that is downloaded as Markdown: those of the text are kept (#1761). */
import { afterEach, expect, test } from 'bun:test'
import { convert } from '../packages/convert/src/convert'
import { markdownParas } from '../src/core/plain'
import { docxToMarkdown } from '../src/react/file/text'
import { bareDocx } from './docx-builder'
import { closeAll, open } from './odt-check'

afterEach(closeAll)

/** *Heading 1* upright; *Heading 4* in italics, as Word has them; a style on it that is upright again */
const STYLES = [
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>',
  '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>',
  '<w:style w:type="paragraph" w:styleId="H4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:i/><w:iCs/></w:rPr></w:style>',
  '<w:style w:type="paragraph" w:styleId="Up4"><w:name w:val="My 4"/><w:basedOn w:val="H4"/><w:rPr><w:i w:val="0"/><w:iCs w:val="0"/></w:rPr></w:style>',
  // (what is said of Latin text and of complex scripts differs)
  '<w:style w:type="paragraph" w:styleId="Half4"><w:name w:val="Half 4"/><w:basedOn w:val="H4"/><w:rPr><w:i w:val="0"/></w:rPr></w:style>',
  '<w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:iCs/></w:rPr></w:style>',
  '<w:style w:type="paragraph" w:styleId="H3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:i/></w:rPr></w:style>',
  '<w:style w:type="character" w:styleId="Em"><w:name w:val="Emphasis"/><w:rPr><w:i/></w:rPr></w:style>',
].join('')
const I = '<w:rPr><w:i/></w:rPr>'
const EM = '<w:rPr><w:rStyle w:val="Em"/></w:rPr>'
const r = (text: string, pr = '') => `<w:r>${pr}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (style: string, ...runs: string[]) => `<w:p><w:pPr>${style && `<w:pStyle w:val="${style}"/>`}</w:pPr>${runs.join('')}</w:p>`
const opened = async (...body: string[]) => {
  const d = await open(await bareDocx(body.join(''), { styles: STYLES }), {}, 'a.docx')
  // (the styles, and what they say of italics)
  d.ed.styled(await d.client.call('docx.style', 'h1'))
  return { ...d, md: () => docxToMarkdown(d.st.blocks, undefined, { marks: d.ed.marks }) }
}
const down = async (...body: string[]) => (await opened(...body)).md().trimEnd().split('\n\n')

test('italics of the text of a heading are kept, those of its style are its look (#1761)', async () => {
  const md = await down(
    p('H1', r('Notes on '), r('Quercus robur', I), r(' in the park')),
    p('H1', r('All of it', I)),
    p('H1', r('By '), r('a character style', EM)),
    p('H1', r('un'), r('believ', I), r('able')),
    p('H4', r('In italics by its style')),
    p('H4', r('Upright: '), r('a name', '<w:rPr><w:i w:val="0"/></w:rPr>')),
    p('Up4', r('Upright, '), r('but this', I)),
    p('', r('Text with '), r('italics', I)),
  )
  expect(md).toEqual(['# Notes on *Quercus robur* in the park', '# *All of it*', '# By *a character style*', '# un<em>believ</em>able', '#### In italics by its style', '#### Upright: a name', '#### Upright, *but this*', 'Text with *italics*'])
  // read again: headings, with these words in italics
  expect(markdownParas(md.slice(0, 4).join('\n\n')).map((q) => [q.heading, q.runs.map((x) => (x.set?.i ? `[${x.text}]` : x.text)).join('')])).toEqual([
    [1, 'Notes on [Quercus robur] in the park'],
    [1, '[All of it]'],
    [1, 'By [a character style]'],
    [1, 'un[believ]able'],
  ])
})

test('a style in italics for one kind of script only', async () => {
  const AR = '\u0645\u0631\u062d\u0628\u0627'
  const rtl = (more = '') => `<w:rPr>${more}<w:rtl/></w:rPr>`
  expect(
    await down(
      p('Half4', r('A '), r('name', I)),
      p('Half4', r('A '), r('name', EM)),
      p('Half4', r(AR, rtl())),
      p('H2', r('A '), r('name', I)),
      p('H2', r(AR, rtl())),
      p('H3', r('A name')),
      p('H3', r(`${AR} `, rtl()), r(AR, rtl('<w:iCs/>'))),
    ),
  ).toEqual(['#### A *name*', '#### A *name*', `#### ${AR}`, '## A *name*', `## ${AR}`, '### A name', `### ${AR} *${AR}*`])
})

test('italics put in a heading, and a style changed or chosen while the document is open', async () => {
  const d = await opened(p('H1', r('Notes on Quercus')), p('H4', r('Trees')), p('', r('Shrubs')))
  expect(d.md()).toBe('# Notes on Quercus\n\n#### Trees\n\nShrubs\n')
  d.select('Notes', 9, 16)
  d.ed.toggle('i')
  await d.settle()
  d.select('Shrubs', 0)
  d.ed.setPara({ style: 'H4' }, {}, d.ed.input.lastSel!)
  await d.settle()
  expect(d.md()).toBe('# Notes on *Quercus*\n\n#### Trees\n\n#### Shrubs\n')
  // the same words under a style that is upright: italics put there are of the text
  d.select('Shrubs', 0)
  d.ed.setPara({ style: 'Up4' }, {}, d.ed.input.lastSel!)
  await d.settle()
  expect(d.md()).toEndWith('#### Trees\n\n#### Shrubs\n')
  d.select('Shrubs', 0, 6)
  d.ed.toggle('i')
  await d.settle()
  expect(d.md()).toEndWith('#### Trees\n\n#### *Shrubs*\n')
  // Heading 4 upright from now on: what it says is asked anew
  d.ed.styled(await d.client.call('docx.styleSet', 'H4', { i: false }))
  expect((d.ed.marks?.H4 ?? '').split(' ')).not.toContain('i')
})

test('without the styles, a heading all in italics is taken to have them from its style', async () => {
  const d = await opened(p('H4', r('In '), r('italics')), p('H1', r('A '), r('name', I)), p('H1', r('No italics')))
  expect(docxToMarkdown(d.st.blocks)).toBe('#### In italics\n\n# A *name*\n\n# No italics\n')
})

test('the converter knows the styles too', async () => {
  const doc = await bareDocx(p('H4', r('The lake')) + p('H1', r('All of it', I)), { styles: STYLES })
  const { data } = await convert(new Uint8Array(await doc.arrayBuffer()), { to: 'md', fonts: [] })
  expect(new TextDecoder().decode(data)).toBe('#### The lake\n\n# *All of it*\n')
})
