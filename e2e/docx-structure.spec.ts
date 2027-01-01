/** What a document knows about its parts reaches screen readers (#374) and the web page (#405). */
import { describe, expect, test } from 'bun:test'
import { bareDocx, item, listParts, para, table, wordPart, type DocxParts } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const h = (n: number, text: string, more = '') => para(text, `<w:pStyle w:val="H${n}"/>${more}`)
const styles = [1, 2].map((n) => `<w:style w:type="paragraph" w:styleId="H${n}"><w:name w:val="heading ${n}"/><w:pPr><w:outlineLvl w:val="${n - 1}"/></w:pPr></w:style>`).join('')
const level = (fmt: string, text: string, left: number) => `<w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>`
const list = listParts(level('decimal', '%1.', 720), level('lowerLetter', '%2)', 1440))
const parts: DocxParts = {
  rPrDefault: '<w:sz w:val="22"/><w:lang w:val="en-US"/>',
  styles,
  files: { ...list.files, 'word/header1.xml': wordPart('hdr', h(1, 'Running title')) },
  rels: `${list.rels}<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`,
  types: list.types,
  sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="6000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>',
}
const french = '<w:p><w:r><w:t xml:space="preserve">In French: </w:t></w:r><w:r><w:rPr><w:lang w:val="fr-FR"/></w:rPr><w:t>bonjour tout le monde</w:t></w:r></w:p>'
const link = '<w:p><w:hyperlink w:anchor="_Toc1"><w:r><w:t>Go to the second part</w:t></w:r></w:hyperlink></w:p>'
const target = '<w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t>Second part</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
const body =
  h(1, 'First part') + link + item('one') + item('one a', 1) + item('two') + para('between') + item('three') + french +
  table([['Name', 'Value'], ...Array.from({ length: 14 }, (_, i) => [`row ${i}`, `${i}`])], { header: 1 }) + target + para('end')

const open = async (editable = false) => {
  const bytes = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer())
  const v = await viewer({ src: 'a.docx', editable }, { setup: (v) => v.page.route('**/a.docx', (r) => r.fulfill({ body: bytes })) })
  if (editable) await v.edit()
  return v
}

/** the accessibility tree of the page as Chromium gives it to a screen reader: role, name, level… */
async function tree(v: Viewer) {
  const cdp = await v.ctx.newCDPSession(v.page)
  const { nodes } = (await cdp.send('Accessibility.getFullAXTree')) as { nodes: { ignored: boolean; role?: { value: string }; name?: { value: string }; properties?: { name: string; value: { value: unknown } }[] }[] }
  return nodes.filter((n) => !n.ignored).map((n) => ({ role: n.role?.value, name: n.name?.value, ...Object.fromEntries((n.properties ?? []).map((p) => [p.name, p.value.value])) }) as Record<string, unknown>)
}

/** the elements of the document (not the measure pass's) with `role`: their text and level / position */
const roled = (v: Viewer, role: string) =>
  v.page.locator(`.de-pages [role=${role}]`).evaluateAll((els) =>
    els.map((e) => [e.textContent!.replace(/\u200b/g, ''), e.getAttribute('aria-level'), e.getAttribute('aria-posinset'), e.getAttribute('aria-setsize')].filter((x) => x !== null).join('|')),
  )

describe('structure on the screen', () => {
  for (const editable of [false, true]) {
    test(`headings, list items, header cells, languages and names (${editable ? 'editing' : 'viewing'})`, async () => {
      const v = await open(editable)
      expect(await roled(v, 'heading')).toEqual(['First part|1', 'Second part|2'])
      expect(await roled(v, 'listitem')).toEqual(['1.one|1|1|3', 'a)one a|2|1|1', '2.two|1|2|3', '3.three|1|3|3'])
      expect(await roled(v, 'columnheader')).toEqual(expect.arrayContaining(['Name', 'Value']))
      expect(await v.page.locator('.de-pages [lang=fr-FR]').allTextContents()).toEqual(['bonjour tout le monde'])
      expect(await v.page.locator('.de-pages').getAttribute('lang')).toBe('en-US')
      const nodes = await tree(v)
      const has = (role: string, name?: string) => nodes.some((n) => n.role === role && (name === undefined || n.name === name))
      expect(has(editable ? 'textbox' : 'document', 'Document text')).toBe(true)
      expect(has('group', 'Page 1 of 3') || nodes.some((n) => n.role === 'group' && /^Page 1 of \d+$/.test(String(n.name)))).toBe(true)
      expect(has('group', 'Header')).toBe(true)
      expect(nodes.filter((n) => n.role === 'heading').map((n) => n.level)).toEqual([1, 2])
      expect(nodes.filter((n) => n.role === 'listitem').length).toBe(4)
      // the header row repeated on a later page is the header of that page's table
      const copies = await v.page.locator('.de-pages tr.de-head-copy').count()
      expect(copies).toBeGreaterThan(0)
      expect(await v.page.locator('.de-pages tr.de-head-copy [role=columnheader]').count()).toBe(copies * 2)
      expect(nodes.filter((n) => n.role === 'columnheader').map((n) => n.name)).toEqual(Array(copies + 1).fill(['Name', 'Value']).flat())
      expect(v.errors).toEqual([])
    })
  }

  test('a header row is read on a page far from the one it stands on', async () => {
    const long = table([['Name', 'Value'], ...Array.from({ length: 600 }, (_, i) => [`row ${i}`, `${i}`])], { header: 1 })
    const bytes = Buffer.from(await (await bareDocx(long, { rPrDefault: parts.rPrDefault })).arrayBuffer())
    const v = await viewer({ src: 'a.docx' }, { setup: (v) => v.page.route('**/a.docx', (r) => r.fulfill({ body: bytes })) })
    // (the first pages are shown before the others are laid out: 0.7 of the height they have then is still near the header)
    const far = () =>
      v.page.evaluate(() => {
        const sc = document.querySelector<HTMLElement>('.de-scroll')!
        sc.scrollTop = sc.scrollHeight * 0.7
        return sc.scrollTop > 8000
      })
    await expectPoll(far, true)
    // (the page the row stands on is not drawn any more; where it is, this says where the view is)
    const drawn = () =>
      v.page.evaluate(() => {
        const sc = document.querySelector<HTMLElement>('.de-scroll')!
        const pages = [...document.querySelectorAll('.de-page')].map((p) => Math.round(p.getBoundingClientRect().top))
        const headers = document.querySelectorAll('.de-pages tr:not(.de-head-copy) [role=columnheader]').length
        return headers ? { headers, top: sc.scrollTop, height: sc.scrollHeight, view: sc.clientHeight, pages } : 'none'
      })
    await expectPoll(drawn, 'none')
    const nodes = await tree(v)
    expect(nodes.filter((n) => n.role === 'columnheader').map((n) => n.name)).toContain('Name')
    expect(v.errors).toEqual([])
  })

  test('an item typed after another one is counted', async () => {
    const v = await open(true)
    await v.page.locator('.de-pages [role=listitem]', { hasText: 'three' }).click()
    await v.page.keyboard.press('End')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('four')
    await expectPoll(() => roled(v, 'listitem'), ['1.one|1|1|4', 'a)one a|2|1|1', '2.two|1|2|4', '3.three|1|3|4', '4.four|1|4|4'])
  })
})

async function expectPoll(read: () => Promise<unknown>, want: unknown) {
  for (let i = 0; i < 40 && JSON.stringify(await read()) !== JSON.stringify(want); i++) await new Promise((r) => setTimeout(r, 100))
  expect(await read()).toEqual(want as never)
}

describe('the web page download', () => {
  const core = (inner: string) => `<?xml version="1.0"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">${inner}</cp:coreProperties>`
  const doc = body + '<w:p><w:bookmarkStart w:id="2" w:name="_Toc1"/><w:r><w:t>the same name again</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>'

  test('a table over pages is one table with its header cells once, and the lists of a footnote are lists', async () => {
    const note = `<w:footnote w:id="1">${item('in a note')}${item('and another')}</w:footnote>`
    const rows = [['Name', 'Value'], ...Array.from({ length: 30 }, (_, i) => [`row ${i}`, `${i}`])]
    const blob = await bareDocx(`<w:p><w:r><w:t>see</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>${table(rows, { header: 1 })}`, {
      ...parts,
      files: { ...parts.files, 'word/footnotes.xml': wordPart('footnotes', note) },
      rels: `${parts.rels}<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
    })
    const bytes = Buffer.from(await blob.arrayBuffer())
    const v = await viewer({ src: 'a.docx' }, { setup: (v) => v.page.route('**/a.docx', (r) => r.fulfill({ body: bytes })) })
    const { text } = await v.downloadAs('Web page')
    const page = await v.ctx.newPage()
    await page.setContent(text)
    const tables = await page.locator('table').evaluateAll((els) => els.map((t) => [...t.querySelectorAll('[role=columnheader]')].map((c) => c.textContent).join(' ')))
    expect(tables).toEqual(['Name Value'])
    expect(await page.locator('thead [role=columnheader]').count()).toBe(2)
    expect(await page.locator('[aria-hidden] [role=columnheader]').count()).toBe(0)
    expect((await page.locator('.de-print-notes ol > li').allTextContents()).map((t) => t.replace(/^\d+\./, ''))).toEqual(['in a note', 'and another'])
    expect(v.errors).toEqual([])
  })

  test('headings, nested lists, a header row, languages, one id of a name, links that lead there, the document\'s title', async () => {
    const bytes = Buffer.from(await (await bareDocx(doc, { ...parts, files: { ...parts.files, 'docProps/core.xml': core('<dc:title>Trip &lt;report&gt;</dc:title>') } })).arrayBuffer())
    const v = await viewer({ src: 'a.docx' }, { setup: (v) => v.page.route('**/a.docx', (r) => r.fulfill({ body: bytes })) })
    const { text } = await v.downloadAs('Web page')
    const page = await v.ctx.newPage()
    await page.setContent(text)
    expect(await page.title()).toBe('Trip <report>')
    expect(await page.locator('html').getAttribute('lang')).toBe('en-US')
    // (a run of items is a list, a deeper one a list in the item above it)
    expect(await page.locator('ol > li').evaluateAll((els) => els.map((e) => e.firstElementChild!.textContent))).toEqual(['1.one', 'a)one a', '2.two', '3.three'])
    expect(await page.locator('ol > li > ol > li').allTextContents()).toEqual(['a)one a'])
    expect(await page.locator('h1, h2').allTextContents()).toEqual(['First part', 'Second part'])
    expect(await page.locator('[lang=fr-FR]').allTextContents()).toEqual(['bonjour tout le monde'])
    expect(await page.locator('td[role=columnheader]').allTextContents()).toEqual(expect.arrayContaining(['Name', 'Value']))
    expect(await page.locator('#_Toc1').count()).toBe(1)
    expect(await page.locator('a[href="#_Toc1"]').count()).toBe(1)
    // the lists add nothing to the look: each paragraph is where it is without them
    const boxes = () => page.locator('.de-p').evaluateAll((els) => els.map((e) => { const r = e.getBoundingClientRect(); return [r.x, r.y, r.width, r.height].map(Math.round) }))
    const listed = await boxes()
    await page.evaluate(() => {
      for (const list of [...document.querySelectorAll('.de-print-list')]) list.replaceWith(...list.querySelectorAll('.de-p'))
    })
    expect(await boxes()).toEqual(listed)
    expect(v.errors).toEqual([])
  })
})
