/** The size of a table's text that says none: the master's, else 18 pt, never that of the presentation (#1789) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { SlideEl, SlideModel, TextBody } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'

const SAMPLE = `${import.meta.dir}/../playground/public/samples/sample.pptx`
const cell = (inner: string, style = '') => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle>${style}</a:lstStyle><a:p>${inner}</a:p></a:txBody><a:tcPr/></a:tc>`
const run = (text: string, more = '') => `<a:r><a:rPr lang="en-US"${more}/><a:t>${text}</a:t></a:r>`
const table = (...cells: string[]) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="10" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${cells.length * 952500}" cy="95250"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${cells.map(() => '<a:gridCol w="952500"/>').join('')}</a:tblGrid><a:tr h="95250">${cells.join('')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
const BOX = `<p:sp><p:nvSpPr><p:cNvPr id="11" name="B"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="952500"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${run('box')}</a:p></p:txBody></p:sp>`
const level = (sz: string, more = '') => `<a:lvl1pPr${more}><a:defRPr${sz && ` sz="${+sz * 100}"`}/></a:lvl1pPr>`

/** the texts of the table's cells and that of the box, `other` being the master's style for them, `defaults` the presentation's */
async function read(other: string | undefined, defaults: string | undefined, ...cells: string[]): Promise<{ cells: TextBody[]; box: TextBody }> {
  const z = unzipSync(new Uint8Array(readFileSync(SAMPLE)))
  const put = (part: string, change: (xml: string) => string) => (z[part] = strToU8(change(strFromU8(z[part]))))
  put('ppt/slides/slide1.xml', (s) => s.slice(0, s.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + table(...cells) + BOX + s.slice(s.indexOf('</p:spTree>')))
  for (const part of Object.keys(z)) if (/slideMasters\/slideMaster\d+\.xml$/.test(part)) put(part, (s) => s.replace(/<p:otherStyle>.*?<\/p:otherStyle>|<p:otherStyle\/>/s, '').replace('</p:txStyles>', `${other === undefined ? '' : `<p:otherStyle>${other}</p:otherStyle>`}</p:txStyles>`))
  put('ppt/presentation.xml', (s) => s.replace(/<p:defaultTextStyle>.*?<\/p:defaultTextStyle>/s, '').replace(/(<p:notesSz[^>]*>)/, `$1${defaults === undefined ? '' : `<p:defaultTextStyle>${defaults}</p:defaultTextStyle>`}`))
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z)]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const el = (t: string) => model.els.find((e: SlideEl) => e.t === t) as never as { rows: { cells: { text: TextBody }[] }[]; text: TextBody }
  return { cells: el('table').rows[0].cells.map((c) => c.text), box: (model.els.find((e: SlideEl) => 'text' in e && e.text) as { text: TextBody }).text }
}

test('the size of the master, else 18 pt; a text box takes the presentation’s', async () => {
  for (const [other, defaults, want, box] of [['', '14', 18, 14], ['10', '14', 10, 14], ['', '32', 18, 32], ['32', '', 32, 32]] as const) {
    const got = await read(other ? level(other) : undefined, defaults ? level(defaults) : undefined, cell(run('Head')), cell(''))
    // (an empty cell is as high as a line of that size)
    expect([got.cells[0].paras[0].runs[0].sz, got.cells[1].paras[0].endSz], `${other} ${defaults}`).toEqual([want, want])
    expect(got.box.paras[0].runs[0].sz).toBe(box)
  }
})

test('what the cell says itself, and what the master says beside the size', async () => {
  const said = await read(level('10', ' algn="ctr"'), level('14', ' algn="r" marL="95250"'), cell(run('a', ' sz="2400"')), cell(run('b'), level('20')), cell(run('c')))
  expect(said.cells.map((c) => c.paras[0].runs[0].sz)).toEqual([24, 20, 10])
  expect([said.cells[2].paras[0].algn, said.cells[2].paras[0].marL]).toEqual(['center', 0])
  // (nothing said: the theme's font and color)
  const none = await read(undefined, undefined, cell(run('a')))
  const full = await read(level('18').replace('/></a:lvl1pPr>', '><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>'), undefined, cell(run('a')))
  expect(none.cells).toEqual(full.cells)
})
