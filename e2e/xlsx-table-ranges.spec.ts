/** A row put in at the end of a table is in the sums and the charts of the whole column (#1531) */
import { expect, test } from 'bun:test'
import { unzip } from '../test/xlsx-builder'
import { tableBook } from '../test/xlsx-table-book'
import { useBrowser, viewer } from './harness'

useBrowser()

for (const totals of [true, false])
  test(totals ? 'a row inserted above the totals row' : 'a row typed under the table', async () => {
    const body = Buffer.from(await (await tableBook({ totals, cells: { F2: 'SUM(B2:B5)' }, chart: 'Data!$B$2:$B$5' })).arrayBuffer())
    const v = await viewer({ src: 'gen/total.xlsx', name: 'total.xlsx', editable: true, onSave: true }, { setup: async (v) => void (await v.page.route('**/gen/**', (r) => r.fulfill({ body }))) })
    const chart = v.page.locator('.de-grid img[src^="blob:"]').first()
    // the names of the rows under the bars
    const drawn = (names: string) =>
      v.page.waitForFunction(async (names) => {
        const img = document.querySelector<HTMLImageElement>('.de-grid img[src^="blob:"]')
        const svg = img && (await fetch(img.src).then((r) => r.text(), () => ''))
        return !!svg && [...new DOMParser().parseFromString(svg, 'image/svg+xml').querySelectorAll('text')].map((t) => t.textContent).filter((t) => /^[A-Z]/.test(t!)).join().includes(names)
      }, names)
    await chart.waitFor()
    await v.waitShown('F2', '10')
    await drawn('Pen,Ink,Pad,Cap')
    if (totals) {
      const at = await v.cellPoint('A6')
      await v.page.mouse.click(at.x, at.y, { button: 'right' })
      await v.page.locator('.de-ctx').getByText('Insert 1 row above', { exact: true }).click()
      await v.waitShown('A7', 'Total')
    }
    await v.typeCell('A6', 'Cup')
    await v.typeCell('B6', '100')
    await v.waitShown('F2', '110')
    await drawn('Pen,Ink,Pad,Cap,Cup')
    expect(await v.formula('F2')).toBe('=SUM(B2:B6)')
    const { bytes } = await v.save()
    expect((await (await unzip(new Blob([bytes]))).text('xl/charts/chart1.xml')).match(/<c:f>[^<]*/g)).toEqual(['<c:f>Data!$B$1', '<c:f>Data!$A$2:$A$6', '<c:f>Data!$B$2:$B$6'])
    expect(v.errors).toEqual([])
  })
