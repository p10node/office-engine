/** Numbers of a table's cells at a decimal tab stop without a tab character, on the screen (#1628) */
import { expect, test } from 'bun:test'
import { bareDocx, para, type DocxParts } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const DEC = '<w:tabs><w:tab w:val="decimal" w:pos="1300"/></w:tabs><w:spacing w:after="0"/>'
const p = (text: string, pPr = DEC) => para(text, pPr).replaceAll('\n', '</w:t><w:br/><w:t xml:space="preserve">')
const cells = (...paras: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${paras.map((x) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${x}</w:tc></w:tr>`).join('')}</w:tbl>`
const open = async (body: string, parts: DocxParts = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, { settings: '<w:decimalSymbol w:val="."/><w:listSeparator w:val=","/>', ...parts })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true })
}
/** each line of the first page's text: where its decimal point stands (its end, without one), pt from the text margin of its paragraph */
const points = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].flatMap((p) => {
      const chars: { c: string; left: number; right: number; y: number }[] = []
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      const r = document.createRange()
      for (let t = walker.nextNode(); t; t = walker.nextNode())
        for (let i = 0; i < t.nodeValue!.length; i++) {
          r.setStart(t, i)
          r.setEnd(t, i + 1)
          const b = r.getBoundingClientRect()
          if (b.width && !/\s/.test(t.nodeValue![i])) chars.push({ c: t.nodeValue![i], left: b.left, right: b.right, y: b.bottom })
        }
      const box = p.getBoundingClientRect()
      const k = (box.width / p.offsetWidth) * (96 / 72)
      return [...new Set(chars.map((c) => Math.round(c.y)))].map((y) => {
        const line = chars.filter((c) => Math.round(c.y) === y)
        const at = line.find((c) => c.c === '.')
        return `${line.map((c) => c.c).join('')} ${Math.round(((at ? at.left : line.at(-1)!.right) - box.left) / k)}`
      })
    }),
  )
const settled = async (v: Viewer, want: string[]) => {
  await v.page.waitForFunction((n) => document.querySelectorAll('.de-page [data-decimal]').length >= n, want.filter((w) => / 65$/.test(w)).length)
  expect(await points(v)).toEqual(want)
}

test('numbers in the cells of a column stand with their decimal points below each other, and stay so while typing (#1628)', async () => {
  const v = await open(cells(p('1234.50'), p('98.75'), p('12000'), p('7.125'), p('5.5\n10.25'), p('5.5 a\n10.25 b', `${DEC}<w:jc w:val="both"/>`)) + p('98.75'))
  const rest = ['7.125 65', '5.5 65', '10.25 65', '5.5a 65', '10.25b 65']
  const outside = (await points(v)).at(-1)!
  await settled(v, ['1234.50 65', '98.75 65', '12000 65', ...rest, outside])
  expect(outside).not.toBe('98.75 65')
  // typed: the number moves so that its point stays
  await v.selectText('12000', 'end')
  await v.page.keyboard.type('.75')
  await v.page.waitForFunction(() => document.querySelector('.de-page')!.textContent!.includes('12000.75'))
  await settled(v, ['1234.50 65', '98.75 65', '12000.75 65', ...rest, outside])
  await v.selectText('12000.75', 'start')
  await v.page.keyboard.type('3')
  await v.page.waitForFunction(() => document.querySelector('.de-page')!.textContent!.includes('312000.75'))
  await settled(v, ['1234.50 65', '98.75 65', '312000.75 65', ...rest, outside])
  expect(v.errors).toEqual([])
})

test('a line that has not the room for it stays where it was, and no line ends elsewhere (#1628)', async () => {
  const long = 'a text without a number that is longer than one line of this narrow cell'
  const v = await open(cells(p(long), p('1.5'), p('1.5', `${DEC}<w:jc w:val="center"/>`), p(`1.${'2'.repeat(24)}`)))
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page [data-decimal]').length === 2)
  const lines = await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => Math.round(p.offsetHeight / parseFloat(getComputedStyle(p).lineHeight || '1')) || p.offsetHeight))
  const plain = await open(cells(...[para(long, '<w:spacing w:after="0"/>'), para('1.5', '<w:spacing w:after="0"/>'), para('1.5', '<w:spacing w:after="0"/>'), para(`1.${'2'.repeat(24)}`, '<w:spacing w:after="0"/>')]))
  expect(await plain.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => Math.round(p.offsetHeight / parseFloat(getComputedStyle(p).lineHeight || '1')) || p.offsetHeight))).toEqual(lines)
  // (the last one ends at the edge of its cell, on one line)
  const [end, edge] = await v.page.evaluate(() => {
    const p = [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].at(-1)!
    return [p.querySelector('[data-o]')!.getBoundingClientRect().right, p.getBoundingClientRect().right]
  })
  expect(Math.abs(end - edge)).toBeLessThan(1.5)
  expect(v.errors).toEqual([])
})

test('the cells of a table inside a text box too, one floating and one in the line (#1628)', async () => {
  const box = (style: string) => `<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="${style}width:240pt;height:60pt" stroked="t"><v:textbox inset="0,0,0,0"><w:txbxContent>${cells(p('12.50'), p('8.75'))}<w:p/></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`
  for (const style of ['position:absolute;', '']) {
    const v = await open(box(style))
    await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-tbox [data-decimal]').length === 2)
    // (the paragraph the box is in has the same lines first)
    expect((await points(v)).slice(-2)).toEqual(['12.50 65', '8.75 65'])
    expect(v.errors).toEqual([])
  }
})

test('a key in one cell sets no number of another cell anew (#1628)', async () => {
  const v = await open(cells(p('1234.50'), p('98.75'), p('7.125'), p('5.5\n10.25'), p('3.5\n4.25', `${DEC}<w:jc w:val="both"/>`), p('6.5', `${DEC}<w:jc w:val="both"/>`)))
  const rest = ['7.125 65', '5.5 65', '10.25 65', '3.5 65', '4.25 65', '6.5 65']
  await settled(v, ['1234.50 65', '98.75 65', ...rest])
  await v.page.evaluate(() => {
    const own = [...document.querySelectorAll('.de-page .de-p')].find((p) => p.textContent === '98.75')!
    const moved = ((window as any).__moved = [] as string[])
    new MutationObserver((all) => {
      for (const m of all) if ((m.target as Element).matches('[data-dec] [data-o]') && !own.contains(m.target)) moved.push(m.target.textContent!)
    }).observe(document.querySelector('.de-page')!, { subtree: true, attributes: true, attributeFilter: ['style', 'data-decimal'] })
  })
  await v.selectText('98.75', 'start')
  await v.page.keyboard.type('123')
  await v.page.waitForFunction(() => document.querySelector('.de-page')!.textContent!.includes('12398.75'))
  await settled(v, ['1234.50 65', '12398.75 65', ...rest])
  // text that needs the room of its margin takes it back and stays on its line
  await v.selectText('12398.75', 'end')
  await v.page.keyboard.type('123456789012345678990123')
  await v.page.waitForFunction(() => document.querySelector('.de-page')!.textContent!.includes('90123'))
  await v.page.waitForFunction(() => {
    const p = [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].find((x) => x.textContent!.includes('90123'))!
    const [box, text] = [p.getBoundingClientRect(), p.querySelector('[data-o]')!.getClientRects()]
    return text.length === 1 && Math.abs(text[0].right - box.right) < 1.5
  })
  expect(await v.page.evaluate(() => (window as any).__moved)).toEqual([])
  expect(v.errors).toEqual([])
})
