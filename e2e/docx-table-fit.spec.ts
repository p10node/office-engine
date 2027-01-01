import { expect, test } from 'bun:test'
import type { Table } from '../src/core/docx/types'
import { bareDocx, mode, para } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

for (const part of [0.5, 1.5])
  test(`a table of ${part * 100} % of the text is that wide in the editor too, with a column dragged and in the file (#317)`, async () => {
    const body = (align: string) => `${para('before')}<w:tbl><w:tblPr>${align}<w:tblW w:w="${part * 5000}" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid><w:tr>${cell('Description of item', 2500)}${cell('Amount 1234.5', 2500)}</w:tr></w:tbl>${para('after')}`
    const open = async (editable: boolean, align = '') => {
      const b64 = Buffer.from(await (await bareDocx(body(align), { settings: mode(15) })).arrayBuffer()).toString('base64')
      const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable, onSave: true })
      await v.page.locator('.de-page td').first().waitFor()
      return v
    }
    const half = part / 2
    /** where the table starts and ends, as shares of the text */
    const ends = (v: Viewer) =>
      v.page.evaluate(() => {
        const p = document.querySelector('.de-page .de-p')!.getBoundingClientRect()
        const t = document.querySelector('.de-page table')!.getBoundingClientRect()
        return [(t.left - p.left) / p.width, (t.right - p.left) / p.width].map((x) => +x.toFixed(1))
      })
    const read = await open(false)
    expect(await shares(read)).toEqual([half, half])
    const centred = await open(true, '<w:jc w:val="center"/>')
    expect(await ends(centred)).toEqual(await ends(await open(false, '<w:jc w:val="center"/>')))
    const v = await open(true)
    expect(await shares(v)).toEqual([half, half])
    // the handles are on the edges of the columns
    const edges = await v.page.evaluate(() => [...document.querySelectorAll('.de-page td')].map((td, i) => Math.abs(td.getBoundingClientRect().right - document.querySelectorAll('.de-col-resize')[i].getBoundingClientRect().left - 3)))
    for (const d of edges) expect(d).toBeLessThan(2)

    const text = (await v.page.locator('.de-page .de-p').first().boundingBox())!.width
    const box = (await v.page.locator('.de-col-resize').first().boundingBox())!
    await v.page.mouse.move(box.x + box.width / 2, box.y + 5)
    await v.page.mouse.down()
    await v.page.mouse.move(box.x + box.width / 2 - text / 10, box.y + 5, { steps: 6 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(200)
    const now = await shares(v)
    expect(Math.abs(now[0] - (half - 0.1))).toBeLessThan(0.02)
    expect(Math.abs(now[0] + now[1] - part)).toBeLessThan(0.02)
    const { cols } = await savedCols(v)
    expect(Math.abs(cols[0] + cols[1] - 468 * part)).toBeLessThan(3)
    expect(Math.abs(cols[0] - 468 * (half - 0.1))).toBeLessThan(4)
    expect(v.errors).toEqual([])
  })

const cell = (text: string, w: number) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="pct"/></w:tcPr>${para(text)}</w:tc>`
const doc = () =>
  bareDocx(
    `${para('before')}<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid><w:tr>${cell('Description of item', 3750)}${cell('Amount 1234.5', 1250)}</w:tr></w:tbl>${para('after')}`,
    { settings: mode(15) },
  )

/** the widths of the first row's cells, as shares of the text's width */
const shares = (v: Viewer) =>
  v.page.evaluate(() => {
    const text = document.querySelector('.de-page .de-p')!.getBoundingClientRect().width
    return [...document.querySelectorAll('.de-page tr:first-child td')].map((td) => +(td.getBoundingClientRect().width / text).toFixed(2))
  })
const savedCols = async (v: Viewer) => (await docxBlocks((await v.save()).bytes)).find((b): b is Table => b.t === 'tbl')!

test('a table whose grid holds placeholders is as wide as it says, and gets a grid when it is changed (#317)', async () => {
  const b64 = Buffer.from(await (await doc()).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  await v.page.locator('.de-page td').first().waitFor()
  expect(await shares(v)).toEqual([0.75, 0.25])

  // the edge between the columns, a quarter of the text to the left
  const text = (await v.page.locator('.de-page .de-p').first().boundingBox())!.width
  const box = (await v.page.locator('.de-col-resize').first().boundingBox())!
  await v.page.mouse.move(box.x + box.width / 2, box.y + 5)
  await v.page.mouse.down()
  await v.page.mouse.move(box.x + box.width / 2 - text / 4, box.y + 5, { steps: 6 })
  await v.page.mouse.up()
  await v.page.waitForTimeout(200)
  expect(await shares(v)).toEqual([0.5, 0.5])
  const t = await savedCols(v)
  expect(t.fit).toBeUndefined()
  for (const w of t.cols) expect(Math.abs(w - 234)).toBeLessThan(3)

  // undone: as the file had it
  await v.selectText('Description', 'end')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(200)
  expect(await shares(v)).toEqual([0.75, 0.25])
  expect((await savedCols(v)).cols).toEqual([5, 5])
  // a column put in: the table keeps its width
  await v.selectText('Description', 'end')
  await v.page.locator('.de-page td', { hasText: 'Description' }).click({ button: 'right' })
  await v.page.getByText('Insert column right').click()
  await v.page.waitForTimeout(200)
  const now = await shares(v)
  expect(now.length).toBe(3)
  expect(Math.abs(now[0] + now[1] + now[2] - 1)).toBeLessThan(0.02)
  expect(v.errors).toEqual([])
})

test('a table with a grid of other widths than it and its cells say goes by what they say, and a dragged edge is in the file (#1621)', async () => {
  const td = (text: string, w = '', more = '') => `<w:tc><w:tcPr>${w && `<w:tcW w:w="${w}" w:type="dxa"/>`}</w:tcPr>${more}${para(text)}</w:tc>`
  const tbl = (pr: string, grid: number[], ...cells: string[]) => `<w:tbl><w:tblPr>${pr}</w:tblPr><w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid><w:tr>${cells.join('')}</w:tr></w:tbl>`
  const half = '<w:tblW w:w="2500" w:type="pct"/>'
  const body =
    para('before') +
    tbl(half, [4680, 4680], td('A'), td('B')) + para('') +
    tbl('<w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/>', [3120, 3120, 3120], td('C', '1560'), td('D', '6240'), td('E', '1560')) + para('') +
    // (as wide as the text, and the margins of its cells more: as Word had it until 2013)
    tbl('<w:tblW w:w="5000" w:type="pct"/>', [4788, 4788], td('F'), td('G')) + para('') +
    tbl('', [9360], td('H', '', tbl(half, [4572, 4572], td('I'), td('J'))))
  const open = async (bytes: Uint8Array | ArrayBuffer) => {
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(bytes as ArrayBuffer).toString('base64')}`, name: 'case.docx', editable: true, onSave: true })
    await v.page.locator('.de-page td').first().waitFor()
    return v
  }
  /** the widths (pt) of the cells with these letters alone */
  const widths = (v: Viewer, letters: string) =>
    v.page.evaluate((letters) => {
      const k = 468 / document.querySelector('.de-page .de-p')!.getBoundingClientRect().width
      return [...letters].map((c) => Math.round([...document.querySelectorAll('.de-page td')].find((td) => td.textContent!.trim() === c)!.getBoundingClientRect().width * k))
    }, letters)
  const near = (got: number[], want: number[]) => got.forEach((w, i) => expect(Math.abs(w - want[i]), `${got} for ${want}`).toBeLessThan(2))
  const v = await open(await (await bareDocx(body, { settings: mode(15) })).arrayBuffer())
  near(await widths(v, 'ABCDEFG'), [117, 117, 78, 312, 78, 239, 239])
  near(await widths(v, 'IJ'), [114, 114])

  // the edge at the end of the first table, a tenth of the text to the right
  const box = (await v.page.locator('.de-col-resize').nth(1).boundingBox())!
  const text = (await v.page.locator('.de-page .de-p').first().boundingBox())!.width
  await v.page.mouse.move(box.x + box.width / 2, box.y + 5)
  await v.page.mouse.down()
  await v.page.mouse.move(box.x + box.width / 2 + text / 10, box.y + 5, { steps: 6 })
  await v.page.mouse.up()
  await v.page.waitForTimeout(200)
  near(await widths(v, 'ABCDEFG'), [117, 164, 78, 312, 78, 239, 239])
  const again = await open((await v.save()).bytes)
  near(await widths(again, 'ABCDEFG'), [117, 164, 78, 312, 78, 239, 239])
  expect([...v.errors, ...again.errors]).toEqual([])
})
