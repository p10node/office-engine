/** The font a table style gives the text of its cells (`a:tcTxStyle`: `a:font`, `a:fontRef`) (#1788) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import type { DrawItem } from '../src/core/draw/types'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { testFont } from './font-builder'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const ID = '{11111111-1111-4111-8111-111111111111}'
const named = (face: string) => `<a:tcTxStyle><a:font><a:latin typeface="${face}"/><a:ea typeface=""/><a:cs typeface=""/></a:font><a:srgbClr val="112233"/></a:tcTxStyle>`
const themed = (idx: string) => `<a:tcTxStyle><a:fontRef idx="${idx}"><a:srgbClr val="445566"/></a:fontRef></a:tcTxStyle>`
const part = (name: string, text: string) => `<a:${name}>${text}<a:tcStyle><a:tcBdr/></a:tcStyle></a:${name}>`
const cell = (text: string, run = '', list = '') => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle>${list}</a:lstStyle><a:p>${text ? `<a:r><a:rPr lang="en-US" sz="1800">${run}</a:rPr><a:t>${text}</a:t></a:r>` : ''}</a:p></a:txBody><a:tcPr/></a:tc>`
const latin = (face: string) => `<a:latin typeface="${face}"/>`

/** a slide with a table of `rows` in a style of these parts; the theme's fonts are Head Face and Body Face */
async function open(style: string, rows: string[][], flags = '') {
  const z = { ...SAMPLE }
  const slide = strFromU8(z['ppt/slides/slide1.xml'])
  const table =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="381000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
    `<a:tbl><a:tblPr${flags}><a:tableStyleId>${ID}</a:tableStyleId></a:tblPr><a:tblGrid>${'<a:gridCol w="1905000"/>'.repeat(rows[0].length)}</a:tblGrid>${rows.map((r) => `<a:tr h="381000">${r.join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  z['ppt/slides/slide1.xml'] = strToU8(`${slide.slice(0, slide.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${table}${slide.slice(slide.indexOf('</p:spTree>'))}`)
  z['ppt/tableStyles.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${ID}"><a:tblStyle styleId="${ID}" styleName="One">${style}</a:tblStyle></a:tblStyleLst>`)
  for (const f of Object.keys(z).filter((n) => /ppt\/theme\/theme\d+\.xml$/.test(n)))
    z[f] = strToU8(strFromU8(z[f]).replace(/(<a:majorFont>\s*<a:latin typeface=")[^"]*/, '$1Head Face').replace(/(<a:minorFont>\s*<a:latin typeface=")[^"]*/, '$1Body Face'))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const drawn = model.els.find((el): el is Extract<SlideEl, { t: 'table' }> => el.t === 'table')!
  /** the first family of each cell's first run */
  const fonts = drawn.rows.map((r) => r.cells.map((c) => c.text?.paras[0].runs[0]?.font?.split(',')[0].replace(/['"]/g, '')))
  return { z, model, drawn, fonts }
}

test('a font by its name, and those of the theme', async () => {
  expect((await open(part('wholeTbl', named('Courier New')), [[cell('a')]])).fonts).toEqual([['Courier New']])
  expect((await open(part('wholeTbl', themed('major')), [[cell('a')]])).fonts).toEqual([['Head Face']])
  expect((await open(part('wholeTbl', named('+mj-lt')), [[cell('a')]])).fonts).toEqual([['Head Face']])
  expect((await open(part('wholeTbl', themed('minor')), [[cell('a')]])).fonts).toEqual([['Body Face']])
})

test('none, or one without a name: the text keeps the font it inherits, and the color of the style', async () => {
  for (const said of [themed('none'), themed('constructor'), named(''), '<a:tcTxStyle><a:srgbClr val="445566"/></a:tcTxStyle>']) {
    const { fonts, drawn } = await open(part('wholeTbl', said), [[cell('a')]])
    expect(fonts).toEqual([['Body Face']])
    expect(drawn.rows[0].cells[0].text!.paras[0].runs[0].color).toMatch(/^#(445566|112233)$/)
  }
})

test('the part a cell is in decides: the first row over the first column, a part without a font leaves that of the table', async () => {
  const style = part('wholeTbl', named('Courier New')) + part('lastCol', '<a:tcTxStyle b="on"><a:srgbClr val="000000"/></a:tcTxStyle>') + part('firstCol', named('Verdana')) + part('firstRow', themed('major'))
  const row = () => [cell('a'), cell('b'), cell('c')]
  const { fonts, drawn } = await open(style, [row(), row()], ' firstRow="1" firstCol="1" lastCol="1"')
  expect(fonts).toEqual([['Head Face', 'Head Face', 'Head Face'], ['Verdana', 'Courier New', 'Courier New']])
  expect(drawn.rows[1].cells[2].text!.paras[0].runs[0].b).toBe(true)
  expect((await open(style, [row(), row()])).fonts).toEqual([['Courier New', 'Courier New', 'Courier New'], ['Courier New', 'Courier New', 'Courier New']])
})

test('what the text says itself, or the list style of its cell, is over it', async () => {
  const own = `<a:lvl1pPr><a:defRPr>${latin('Georgia')}</a:defRPr></a:lvl1pPr>`
  const { fonts } = await open(part('wholeTbl', named('Courier New')), [[cell('a', latin('Arial')), cell('b', '', own), cell('c', latin('+mn-lt'))]])
  expect(fonts).toEqual([['Arial', 'Georgia', 'Body Face']])
})

test('a symbol font of the style: the letters are its symbols', async () => {
  const { drawn } = await open(part('wholeTbl', named('Wingdings')), [[cell('ü')]])
  expect(drawn.rows[0].cells[0].text!.paras[0].runs[0]).toMatchObject({ sym: 'Wingdings', symText: true })
})

test('in the PDF the text is set in it, and wraps by its widths', async () => {
  const fonts = new FontBook([
    { family: 'Wide Face', src: testFont({ family: 'Wide Face', advance: 1000 }) },
    { family: 'Body Face', src: testFont({ family: 'Body Face', advance: 300 }) },
  ])
  const lines: number[] = []
  for (const said of [named('Wide Face'), themed('minor')]) {
    const { z, model } = await open(part('wholeTbl', said), [[cell('abcd abcd')]])
    const page = await slidePage(model, { fonts, part: async (n) => z[n] ?? null, onWarning: () => undefined })
    const texts: Extract<DrawItem, { t: 'text' }>[] = []
    const walk = (items: DrawItem[]) => {
      for (const i of items) i.t === 'group' ? walk(i.items) : i.t === 'text' && texts.push(i)
    }
    walk(page.items)
    lines.push(new Set(texts.map((t) => Math.round(t.y))).size)
  }
  // (nine letters of 24 px are wider than the cell, nine of 7 px are not)
  expect(lines).toEqual([2, 1])
})
