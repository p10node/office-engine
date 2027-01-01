/** The structure a document's PDF says to a screen reader (tagged PDF, #335), read back with PDF.js. */
import { describe, expect, test } from 'bun:test'
import { inflateSync } from 'node:zlib'
import { Engine } from '../src/core/worker/engine'
import type { PdfExport } from '../src/core/worker/protocol'
import { bareDocx, item, listParts, para, table, wordPart, type DocxParts } from './docx-builder'
import { testFont } from './font-builder'

const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/><w:lang w:val="en-US"/>'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

async function write(body: string, parts: DocxParts = {}, opts: PdfExport = {}): Promise<Uint8Array> {
  const engine = new Engine(() => {})
  await engine.open(await bareDocx(body, { rPrDefault: RPR, ...parts }), { name: 'a.docx' })
  await engine.call('fonts.set', [[{ family: 'Test Em', src: EM }]])
  await engine.call('docx.start', [])
  return new Uint8Array(await ((await engine.call('pdf', [opts])) as Blob).arrayBuffer())
}

interface Read {
  /** each page's tree as `Role[children]`, its marked content as the text it draws */
  pages: string[]
  /** alt texts, languages and the text of each page's artifacts */
  alts: string[]
  langs: string[]
  artifacts: string
  marked: boolean
  annotations: number
}

async function read(data: Uint8Array): Promise<Read> {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const doc = await pdfjs.getDocument({ data: data.slice(), useSystemFonts: false, isEvalSupported: false }).promise
  const out: Read = { pages: [], alts: [], langs: [], artifacts: '', marked: !!(await doc.getMarkInfo())?.Marked, annotations: 0 }
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p)
    const content = await page.getTextContent({ includeMarkedContent: true })
    const text = new Map<string, string>()
    const stack: { tag: string; id?: string }[] = []
    for (const x of content.items as { type?: string; tag?: string; id?: string; str?: string }[]) {
      if (x.type === 'beginMarkedContent' || x.type === 'beginMarkedContentProps') stack.push({ tag: x.tag!, id: x.id })
      else if (x.type === 'endMarkedContent') stack.pop()
      else if (x.str) {
        const id = [...stack].reverse().find((s) => s.id)?.id
        if (id) text.set(id, (text.get(id) ?? '') + x.str)
        else if (stack.some((s) => s.tag === 'Artifact')) out.artifacts += x.str
      }
    }
    const show = (n: any): string => {
      if (n.type === 'content') return text.get(n.id)?.trim() ?? '·'
      if (n.type === 'object') return '@'
      if (n.alt) out.alts.push(n.alt)
      if (n.lang) out.langs.push(n.lang)
      return `${n.role}[${(n.children ?? []).map(show).join(' ')}]`
    }
    const tree = await page.getStructTree()
    out.pages.push(tree ? tree.children.map(show).join(' ') : '')
    out.annotations += (await page.getAnnotations()).length
  }
  await doc.destroy()
  return out
}

/** the objects of the file's object streams */
async function packed(data: Uint8Array): Promise<string> {
  const text = new TextDecoder('latin1').decode(data)
  let out = ''
  for (const m of text.matchAll(/\/Type\/ObjStm[^>]*\/Length (\d+)>>\nstream\n/g)) {
    const at = m.index + m[0].length
    out += inflateSync(data.subarray(at, at + Number(m[1]))).toString('latin1')
  }
  return out
}

const head = (n: number, text: string) => para(text, `<w:outlineLvl w:val="${n - 1}"/>`)
const bullets = listParts(
  '<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>',
  '<w:numFmt w:val="bullet"/><w:lvlText w:val="–"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr>',
)

describe('a tagged PDF', () => {
  test('headings, paragraphs and nested lists, in the document\'s order', async () => {
    const out = await read(await write(head(1, 'Title') + para('text') + item('one') + item('deep', 1) + item('two') + head(9, 'low'), bullets))
    expect(out.marked).toBe(true)
    expect(out.pages).toEqual(['Document[H1[Title] P[text] L[LI[Lbl[•] LBody[P[one] L[LI[Lbl[–] LBody[P[deep]]]]]] LI[Lbl[•] LBody[P[two]]]] H6[low]]'])
  })

  test('a table has its rows and cells, header cells, and empty ones too', async () => {
    const out = await read(await write(table([['A', 'B'], ['1', '']], { header: 1 }) + para('after')))
    expect(out.pages).toEqual(['Document[Table[TR[TH[P[A]] TH[P[B]]] TR[TD[P[1]]]] P[after]]'])
    // (PDF.js gives a page's tree only what has content on it; the empty cell is in the file)
    const objects = await packed(await write(table([['A', 'B'], ['1', '']], { header: 1 })))
    expect(objects.match(/\/S\/TD\b/g)?.length).toBe(2)
    expect(objects.match(/\/S\/TH\b[^>]*\/Scope\/Column/g)?.length).toBe(2)
  })

  test('turned text is of its cell, and a hidden row is none of the table', async () => {
    const cell = (t: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/>${pr}</w:tcPr>${para(t)}</w:tc>`
    const row = (cells: string, pr = '') => `<w:tr><w:trPr>${pr}</w:trPr>${cells}</w:tr>`
    const grid = '<w:tblPr><w:tblW w:w="4800" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>'
    const out = await read(await write(`<w:tbl>${grid}${row(cell('UP', '<w:textDirection w:val="btLr"/>') + cell('B'))}${row(cell('GONE') + cell('TOO'), '<w:hidden/>')}${row(cell('1') + cell('2'))}</w:tbl>${para('after')}`))
    expect(out.pages).toEqual(['Document[Table[TR[TD[P[UP]] TD[P[B]]] TR[TD[P[1]] TD[P[2]]]] P[after]]'])
    expect(out.artifacts).toBe('')
  })

  test('a table over two pages is one table; its repeated header row is decoration', async () => {
    const rows = [['HEAD'], ...Array.from({ length: 70 }, (_, i) => [`r${i}`])]
    const out = await read(await write(table(rows, { header: 1 })))
    expect(out.pages.length).toBe(2)
    expect(out.pages[0]).toStartWith('Document[Table[TR[TH[P[HEAD]]] TR[TD[P[r0]]]')
    expect(out.pages[1]).not.toContain('HEAD')
    expect(out.artifacts).toBe('HEAD')
  })

  test('a paragraph cut by a page end is one paragraph, on both pages', async () => {
    const out = await read(await write(para('word '.repeat(2000).trim())))
    expect(out.pages.length).toBeGreaterThan(1)
    for (const p of out.pages) expect(p).toStartWith('Document[P[word')
  })

  test('pictures with their descriptions, links with their annotations, languages; header and footer are decoration', async () => {
    const pic = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="190500" cy="190500"/><wp:docPr id="1" name="p" descr="A red square"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rIdPic"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="190500" cy="190500"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const run = (t: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
    const data = await write(
      `<w:p>${run('see ')}<w:hyperlink r:id="rIdL">${run('the ')}${run('site', '<w:b/>')}</w:hyperlink>${run(' oui', '<w:lang w:val="fr-FR"/>')}${pic}</w:p>`,
      {
        files: { 'word/media/p.png': PNG, 'word/header1.xml': wordPart('hdr', para('running head')) },
        rels: `<Relationship Id="rIdPic" Type="${R}/image" Target="media/p.png"/><Relationship Id="rIdL" Type="${R}/hyperlink" Target="https://example.com/x" TargetMode="External"/><Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`,
        types: '<Default Extension="png" ContentType="image/png"/>',
        sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
      },
    )
    const out = await read(data)
    expect(out.pages).toEqual(['Document[P[see Link[the site @ @] Span[oui] Figure[·]]]'])
    expect(out.alts).toEqual(['A red square'])
    expect(out.langs).toEqual(['fr-FR'])
    expect(out.artifacts).toBe('running head')
    expect(out.annotations).toBeGreaterThan(0)
  })

  test('a picture that is not drawn keeps its description and its box, in the line and floating', async () => {
    const G = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
    const graphic = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rIdPic"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="190500" cy="190500"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic>`
    const inline = `<w:r><w:drawing><wp:inline ${G}><wp:extent cx="190500" cy="190500"/><wp:docPr id="1" name="p" descr="In the line"/>${graphic}</wp:inline></w:drawing></w:r>`
    const float = `<w:r><w:drawing><wp:anchor ${G} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="190500" cy="190500"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="2" name="q" descr="Floating"/>${graphic}</wp:anchor></w:drawing></w:r>`
    // a part that is not there, and a format that is not drawn
    for (const files of [{}, { 'word/media/p.emf': new Uint8Array([1, 0, 0, 0, 108, 0, 0, 0]) }] as DocxParts['files'][]) {
      const data = await write(`<w:p>${float}<w:r><w:t>see </w:t></w:r>${inline}</w:p>`, {
        files,
        rels: `<Relationship Id="rIdPic" Type="${R}/image" Target="media/p.emf"/>`,
        types: '<Default Extension="emf" ContentType="image/x-emf"/>',
      })
      const out = await read(data)
      expect(out.alts.sort()).toEqual(['Floating', 'In the line'])
      expect((await packed(data)).match(/\/S\/Figure\b[^>]*\/O\/Layout\/BBox\[[\d. ]+\]/g)?.length).toBe(2)
    }
  })

  test('a footnote is read after the paragraph that calls it', async () => {
    const out = await read(
      await write(`<w:p><w:r><w:t>body</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:p>${para('next')}`, {
        files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${para('the note')}</w:footnote>`) },
        rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
      }),
    )
    expect(out.pages[0]).toMatch(/^Document\[P\[body.*\] Note\[P\[.*the note\]\] P\[next\]\]$/)
  })

  test('a floating picture is read with its paragraph; a list in a cell is its own', async () => {
    const G = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
    const float = `<w:r><w:drawing><wp:anchor ${G} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="190500" cy="190500"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="p" descr="Floating"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rIdPic"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="190500" cy="190500"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
    const out = await read(
      await write(`<w:p>${float}<w:r><w:t>beside</w:t></w:r></w:p><w:tbl><w:tr><w:tc>${item('in')}${item('cell')}</w:tc></w:tr></w:tbl>`, {
        ...bullets,
        files: { ...bullets.files, 'word/media/p.png': PNG },
        rels: `${bullets.rels}<Relationship Id="rIdPic" Type="${R}/image" Target="media/p.png"/>`,
        types: `${bullets.types}<Default Extension="png" ContentType="image/png"/>`,
      }),
    )
    expect(out.alts).toEqual(['Floating'])
    expect(out.pages[0]).toMatch(/^Document\[P\[.*Figure\[·\].*\] Table\[TR\[TD\[L\[LI\[Lbl\[•\] LBody\[P\[in\]\]\] LI\[Lbl\[•\] LBody\[P\[cell\]\]\]\]\]\]\]\]$/)
  })

  test('the pages asked for carry the structure of what is on them', async () => {
    const body = head(1, 'one') + para('two', '<w:pageBreakBefore/>')
    const out = await read(await write(body, {}, { pages: [1] }))
    expect(out.pages).toEqual(['Document[P[two]]'])
  })

  test('a shadow says its text once, a box and marks are decoration, and a guide text is in its paragraph', async () => {
    const run = (t: string, rPr: string) => `<w:r><w:rPr>${rPr}</w:rPr><w:t>${t}</w:t></w:r>`
    const ruby = `<w:r><w:rPr><w:lang w:val="fr-FR"/></w:rPr><w:ruby><w:rubyPr><w:hps w:val="12"/></w:rubyPr><w:rt><w:r><w:t>kana</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r>`
    const r = await read(await write(`<w:p>${run('shade', '<w:shadow/>')}${run('boxed', '<w:bdr w:val="single" w:sz="8" w:space="1" w:color="FF0000"/>')}${run('dots', '<w:em w:val="dot"/>')}${ruby}</w:p>`))
    // (the reader takes the room of the box for a space)
    expect(r.pages).toEqual(['Document[P[shade boxed dots Span[BASEkana]]]'])
    expect([r.artifacts, r.langs]).toEqual(['', ['fr-FR']])
  })

  test('the same document gives the same bytes, and tagged: false leaves the structure out', async () => {
    const body = head(1, 'Title') + item('one') + table([['a']])
    const stable = (b: Uint8Array) => new TextDecoder('latin1').decode(b).replace(/CreationDate\(D:\d+Z\)/, '')
    expect(stable(await write(body, bullets))).toBe(stable(await write(body, bullets)))
    const plain = await write(body, bullets, { tagged: false })
    const out = await read(plain)
    expect(out.marked).toBe(false)
    expect(out.pages).toEqual([''])
    expect(stable(plain)).not.toContain('BDC')
  })
})
