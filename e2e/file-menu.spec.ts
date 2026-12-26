import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { docxParas, openFile, paraText, SAMPLES, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

/** headless print is a no-op: record what reaches the print frame instead */
async function stubPrint(v: Viewer) {
  await v.page.evaluate(() => {
    ;(window as any).__printed = []
    new MutationObserver((ms) => {
      for (const m of ms)
        for (const n of m.addedNodes) {
          if ((n as HTMLElement).tagName !== 'IFRAME') continue
          const w = (n as HTMLIFrameElement).contentWindow!
          w.print = () => {
            const d = w.document
            const tables = [...d.querySelectorAll('table')]
            ;(window as any).__printed.push({
              pages: d.querySelectorAll('.de-print-page').length,
              rows: d.querySelectorAll('tr').length,
              tables: tables.length,
              tableRows: Math.max(0, ...tables.map((t) => t.rows.length)),
              clipped: [...d.querySelectorAll('td')].filter((td) => (td as HTMLElement).style.overflow === 'hidden').length,
              title: d.title,
              top: document.title,
              text: d.body.innerText.slice(0, 2000),
              // a sheet is printed as the engine's pages, pictures of its words
              words: [...d.querySelectorAll('svg text, svg tspan')].filter((t) => !t.firstElementChild).map((t) => t.textContent),
            })
          }
          w.document.execCommand = () => false
        }
    }).observe(document.body, { childList: true })
  })
}
const printed = async (v: Viewer) => {
  await v.page.waitForFunction(() => (window as any).__printed?.length > 0, null, { timeout: 30_000 })
  return (await v.page.evaluate(() => (window as any).__printed.at(-1))) as Printed
}
interface Printed {
  pages: number
  rows: number
  tables: number
  /** most rows in one table */
  tableRows: number
  /** cells with their own clip */
  clipped: number
  title: string
  top: string
  text: string
  words: string[]
}

const file = (name: string, text: string, mimeType = 'text/plain') => ({ name, mimeType, buffer: Buffer.from(text) })

describe('File menu entries', () => {
  test('documents', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    expect(await v.menuLabels()).toEqual([
      'Document', 'Spreadsheet', 'Presentation', 'Open…',
      'Save', 'Rename…',
      'Word document', 'PDF document', 'Web page', 'Plain text', 'Markdown',
      'Document details', 'Print',
    ])
  })

  test('spreadsheets add Import and CSV / TSV', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true })
    const labels = await v.menuLabels()
    expect(labels).toContain('Import CSV into new sheet…')
    expect(labels).toEqual(expect.arrayContaining(['Excel workbook', 'CSV (current sheet)', 'TSV (current sheet)']))
  })

  test('presentations', async () => {
    const v = await viewer({ src: 'samples/sample.pptx' })
    const labels = await v.menuLabels()
    expect(labels).toEqual(expect.arrayContaining(['PowerPoint presentation', 'PDF document', 'Web page', 'Plain text', 'Print']))
    expect(labels).not.toContain('Import CSV into new sheet…')
  })

  test('host entries and Close', async () => {
    const v = await viewer({ src: 'samples/sample.docx', items: true, close: true })
    const labels = await v.menuLabels()
    expect(labels.slice(-3)).toEqual(['Share…', 'Version history', 'Close'])
    await v.menu('Share…')
    await v.menu('Close')
    expect((await v.events('item')).map((e) => e.label)).toEqual(['Share'])
    expect((await v.events('close')).length).toBe(1)
  })

  test('fileMenu=false and allowOpen=false', async () => {
    const v = await viewer({ src: 'samples/sample.docx', fileMenu: false })
    expect(await v.page.locator('.de-bar .de-file').count()).toBe(0)
    const w = await viewer({ src: 'samples/sample.docx', allowOpen: false })
    const labels = await w.menuLabels()
    expect(labels).not.toContain('Open…')
    expect(labels).not.toContain('Document')
  })
})

describe('Download as', () => {
  test('docx: native, text, markdown', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    const native = await v.downloadAs('Word document')
    expect(native.name).toBe('sample.docx')
    expect((await docxParas(native.bytes)).map(paraText)).toContain('Quarterly Report')
    const txt = await v.downloadAs('Plain text')
    expect(txt.name).toBe('sample.txt')
    expect(txt.text).toContain('Quarterly Report\n')
    expect(txt.text).toContain('•\tRevenue grew')
    const md = await v.downloadAs('Markdown')
    expect(md.name).toBe('sample.md')
    expect(md.text).toContain('# 1. Highlights')
    expect(md.text).toContain('- Revenue grew 24% year over year')
    expect(md.text).toContain('[example.com](https://example.com)')
    expect(md.text).toMatch(/\| Region \| Q1 \| Q2 \| Total \|/)
  })

  test('xlsx: native, CSV, TSV', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx' })
    const native = await v.downloadAs('Excel workbook')
    expect((await xlsxSheet(native.bytes)).cell('A2')).toBe('Region')
    const csv = await v.downloadAs('CSV (current sheet)')
    expect(csv.name).toBe('sample.csv')
    expect(csv.text.startsWith('﻿Sales by region')).toBe(true)
    expect(csv.text).toContain('\r\nRegion,Date,Units,Price,Revenue,Margin')
    const tsv = await v.downloadAs('TSV (current sheet)')
    expect(tsv.text.split('\r\n')[1].split('\t').slice(0, 3)).toEqual(['Region', 'Date', 'Units'])
  })

  test('pptx: native, text with notes', async () => {
    const v = await viewer({ src: 'samples/sample.pptx' })
    const native = await v.downloadAs('PowerPoint presentation')
    expect((await openFile(native.bytes)).info.pptx!.count).toBe(5)
    const txt = await v.downloadAs('Plain text')
    expect(txt.text).toMatch(/^Slide 1\n/)
    expect(txt.text).toContain('Slide 5')
  })

  test('web page: pages, pictures embedded', async () => {
    for (const [src, pages, needle] of [
      ['samples/sample.docx', 2, 'Quarterly Report'],
      ['samples/sample.pptx', 5, 'office-engine'],
      ['samples/sample.xlsx', 0, 'Sales by region'],
    ] as const) {
      const v = await viewer({ src })
      const html = await v.downloadAs('Web page')
      expect(html.name).toMatch(/^sample\.html$/)
      expect(html.text.startsWith('<!doctype html>')).toBe(true)
      expect(html.text).toContain(needle)
      expect(html.text).not.toContain('blob:')
      const n = (html.text.match(/class="de-print-page"/g) ?? []).length
      if (pages) expect(n).toBeGreaterThanOrEqual(pages)
      if (src.endsWith('pptx')) {
        expect(n).toBe(5)
        expect(html.text).toContain('data:image/')
      }
      if (src.endsWith('xlsx')) expect(html.text).toContain('<table class="de-print-table de-print-grid"')
    }
  })

  test('PDF goes to the print dialog with every page', async () => {
    const v = await viewer({ src: 'samples/sample.pptx' })
    await stubPrint(v)
    const before = await v.page.title()
    await v.menu('PDF document')
    const p = await printed(v)
    expect(p.pages).toBe(5)
    // the suggested PDF name comes from the document title during printing
    expect(p.title).toBe('sample')
    expect(p.top).toBe('sample')
    expect(await v.page.title()).toBe(before)
  })

  test('print: documents paginated, sheets as the engine lays them out, Ctrl+P', async () => {
    const d = await viewer({ src: 'samples/sample.docx' })
    await stubPrint(d)
    await d.page.locator('.de-page').first().click()
    await d.page.keyboard.press('ControlOrMeta+p')
    const p = await printed(d)
    expect(p.pages).toBeGreaterThan(1)
    expect(p.text).toContain('Quarterly Report')

    const x = await viewer({ src: 'samples/sample.xlsx' })
    await stubPrint(x)
    await x.menu('Print')
    const q = await printed(x)
    expect(q.tables).toBe(0)
    expect(q.pages).toBeGreaterThan(0)
    expect(q.words.join(' ')).toContain('Sales by region')
  })

  test('a long sheet: printed page by page; its web page as short tables, cells cut to fit instead of clipped', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx' })
    await v.page.locator('.de-tab[role=tab]', { hasText: 'Data' }).click()
    await v.page.waitForFunction(() => document.querySelector('.de-tab[aria-selected=true]')?.textContent === 'Data')
    await v.page.waitForTimeout(400)
    const ratio = await v.shown('D2')
    await stubPrint(v)
    await v.menu('Print')
    const p = await printed(v)
    expect(p.pages).toBeGreaterThan(50)
    // decimals shortened as the grid shows them, and the last row
    expect(ratio).toMatch(/^0\.\d+$/)
    expect(p.words.join(' ')).toContain(`1 Item 1 651 ${ratio}`)
    expect(p.words.join(' ')).toContain('5000 Item 5000')
    // the web page: sheetPrintable's tables (it waits for the whole sheet)
    const html = (await v.downloadAs('Web page')).text
    expect((html.match(/<tr/g) ?? []).length).toBe(5001)
    expect((html.match(/<table/g) ?? []).length).toBeGreaterThanOrEqual(50)
    expect(html).not.toContain('overflow: hidden;">')
  })
})

describe('New / Open', () => {
  for (const [label, kind, title, ready] of [
    ['Document', 'DOCX', 'Untitled document.docx', '.de-page-inner'],
    ['Spreadsheet', 'XLSX', 'Untitled spreadsheet.xlsx', '.de-grid'],
    ['Presentation', 'PPTX', 'Untitled presentation.pptx', '.de-slide-inner'],
  ] as const) {
    test(`New ${label.toLowerCase()}`, async () => {
      const v = await viewer({ src: 'samples/sample.docx' })
      await v.menu(label)
      await v.page.locator(ready).first().waitFor()
      await v.page.waitForFunction((t) => document.querySelector('.de-bar .de-title')?.textContent === t, title)
      expect(await v.page.locator('.de-badge').innerText()).toBe(kind)
      // starts in edit mode
      await v.page.locator('.de-ebar').waitFor()
      expect(v.errors).toEqual([])
    })
  }

  test('blank document is editable and saves', async () => {
    const v = await viewer({ src: 'samples/sample.docx', onSave: true })
    await v.menu('Document')
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('.de-page-inner').first().click()
    await v.page.keyboard.type('Hello new doc')
    await v.page.waitForTimeout(200)
    const saved = await v.save()
    expect(saved.name).toBe('Untitled document.docx')
    expect((await docxParas(saved.bytes)).map(paraText)).toContain('Hello new doc')
  })

  test('Open: CSV becomes a workbook (separator detection, typed numbers)', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.chooseFile(() => v.menu('Open…'), file('data.csv', 'name;qty;code\nApple;12,5;007\n"Pear; green";3;010\n', 'text/csv'))
    await v.page.locator('.de-grid').waitFor()
    await v.page.waitForTimeout(500)
    // the file's own name (saved as data.xlsx)
    expect(await v.title()).toBe('data.csv')
    expect(await v.shown('A3')).toBe('Pear; green')
    expect(await v.shown('B2')).toBe('12.5')
    expect(await v.shown('C2')).toBe('007')
    // a converted file has no changes yet (N3-013): not unsaved
    expect(await v.barButton('Save').count()).toBe(0)
  })

  test('Open: Markdown, HTML and text become documents', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', onSave: true })
    await v.chooseFile(() => v.menu('Open…'), file('notes.md', '# Notes\n\nSome **bold** and [a link](https://example.com).\n\n- one\n- two\n'))
    // the opened workbook has no changes: nothing to confirm
    await v.page.locator('.de-page-inner').first().waitFor()
    expect(await v.title()).toBe('notes.md')
    expect(await v.page.locator('.de-dialog').count()).toBe(0)
    // a Markdown file is not unsaved for being shown as a document: Save (File menu) gives it back as it is
    let n = (await v.events('save')).length
    await v.menu('Save')
    const md = await v.waitEvent('save', n + 1)
    expect(md.name).toBe('notes.md')
    expect(Buffer.from(md.b64 as string, 'base64').toString('utf8')).toStartWith('# Notes\n')
    // the document it became: Download as Word
    let paras = await docxParas((await v.downloadAs('Word document')).bytes)
    expect(paras[0].ps.outline).toBe(0)
    expect(paras.map((p) => p.marker?.text).filter(Boolean)).toEqual(['•', '•'])
    expect(paras[1].runs.some((r) => r.t === 'text' && r.s.b && r.text === 'bold')).toBe(true)

    await v.chooseFile(() => v.menu('Open…'), file('page.html', '<h2>Web title</h2><p>Para <i>it</i></p><ol><li>a</li></ol>', 'text/html'))
    await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'page.html')
    await v.page.waitForTimeout(500)
    n = (await v.events('save')).length
    await v.menu('Save')
    expect((await v.waitEvent('save', n + 1)).name).toBe('page.html')
    paras = await docxParas((await v.downloadAs('Word document')).bytes)
    expect(paras.map(paraText)).toEqual(['Web title', 'Para it', 'a'])
    expect(paras[0].ps.outline).toBe(1)

    // a text file is saved as a Word document (File → Save: the bar's Save shows once there are changes)

    await v.chooseFile(() => v.menu('Open…'), file('plain.txt', 'line one\nline two'))
    await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'plain.txt')
    await v.page.waitForTimeout(500)
    n = (await v.events('save')).length
    await v.menu('Save')
    const txt = await v.waitEvent('save', n + 1)
    expect((await docxParas(Buffer.from(txt.b64 as string, 'base64'))).map(paraText)).toEqual(['line one', 'line two'])
  })

  test('a Markdown file edited as a document keeps its tables, nested lists, code, quotes and front matter when saved', async () => {
    const MD = '---\ntitle: T\n---\n\n# Notes\n\nSome words here.\n\n| a | b |\n| --- | --- |\n| 1 | 2 |\n\n- one\n  - nested\n\n```ts\nconst x = 1\n```\n\n> quoted\n\n![logo](https://example.com/l.png)\n\nEnd.\n'
    const v = await viewer({ src: 'samples/sample.xlsx', onSave: true, editable: true })
    await v.chooseFile(() => v.menu('Open…'), file('notes.md', MD))
    await v.page.locator('.de-dialog').waitFor().catch(() => {})
    if (await v.page.locator('.de-dialog').count()) await v.page.locator('.de-dialog button', { hasText: 'Continue' }).click()
    await v.page.locator('.de-page-inner').first().waitFor()
    await v.page.waitForTimeout(500)
    await v.edit()
    await v.selectText('Some words here', 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(300)
    const n = (await v.events('save')).length
    await v.menu('Save')
    const saved = await v.waitEvent('save', n + 1)
    expect(Buffer.from(saved.b64 as string, 'base64').toString('utf8')).toBe(MD.replace('Some words here.', 'Some words here!.'))
  })

  test('Open: Office file as is; unsupported file reports an error', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.chooseFile(() => v.menu('Open…'), `${SAMPLES}/sample.pptx`)
    await v.page.locator('.de-slide-inner').first().waitFor()
    expect(await v.title()).toBe('sample.pptx')
    await v.chooseFile(() => v.menu('Open…'), { name: 'photo.png', mimeType: 'image/png', buffer: Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13]) })
    expect(await v.toast()).toContain('Cannot open “photo.png”')
    expect(await v.title()).toBe('sample.pptx')
  })

  test('N3-009: a text file with no extension opens, as it does through src', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.chooseFile(() => v.menu('Open…'), file('notes', 'Dear team,\nthe meeting moved, again.\nThanks\n', ''))
    await v.page.locator('.de-page-inner').first().waitFor()
    await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'notes')
    expect(await v.page.locator('.de-toast').count()).toBe(0)
    await v.page.locator('.de-page-inner', { hasText: 'the meeting moved, again.' }).first().waitFor()
  })

  test('N3-013: a converted file is not unsaved: opening the next one asks nothing', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    for (const sample of ['sample.xls', 'sample.doc', 'sample.csv']) {
      await v.chooseFile(() => v.menu('Open…'), `${SAMPLES}/${sample}`)
      await v.page.waitForFunction((s) => document.querySelector('.de-bar .de-title')?.textContent === s, sample)
      await v.page.waitForTimeout(300)
      expect(await v.page.locator('.de-save-dirty').count()).toBe(0)
      await v.chooseFile(() => v.menu('Open…'), `${SAMPLES}/sample.docx`)
      await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'sample.docx')
      expect(await v.page.locator('.de-dialog').count()).toBe(0)
    }
  })

  test('unsaved changes are confirmed; Cancel keeps the document', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true })
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    await v.menu('Spreadsheet')
    await v.page.locator('.de-dialog').waitFor()
    expect(await v.page.locator('.de-dialog').innerText()).toContain('Discard unsaved changes?')
    await v.page.locator('.de-dialog button', { hasText: 'Cancel' }).click()
    expect(await v.title()).toBe('sample.docx')
    await v.menu('Spreadsheet')
    await v.page.locator('.de-dialog button', { hasText: 'Continue' }).click()
    await v.page.locator('.de-grid').waitFor()
  })

  test('a file that does not open leaves the document with unsaved changes as it is', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type(' kept')
    await v.page.waitForTimeout(200)
    // a .docx that is no ZIP: confirmed, tried, refused with a message; the edited document is still there
    await v.chooseFile(() => v.menu('Open…'), { name: 'broken.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from('not a zip at all') })
    await v.page.locator('.de-dialog button', { hasText: 'Continue' }).click()
    await v.page.locator('.de-toast').waitFor()
    expect(await v.title()).toBe('sample.docx')
    expect(await v.page.locator('.de-page-inner').first().innerText()).toContain('Quarterly Report kept')
    expect((await v.events('error')).length).toBe(0)
    // and it can still be saved, with the change
    const paras = await docxParas((await v.save()).bytes)
    expect(paras.some((p) => paraText(p).includes('Quarterly Report kept'))).toBe(true)
    // a file that does open replaces it as before
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    await v.chooseFile(() => v.menu('Open…'), `${SAMPLES}/sample.xlsx`)
    await v.page.locator('.de-dialog button', { hasText: 'Continue' }).click()
    await v.page.locator('.de-grid').waitFor()
    expect(await v.title()).toBe('sample.xlsx')
  })

  test('Ctrl+O opens the picker; a new src from the host drops the opened file', async () => {
    const v = await viewer({ src: 'samples/sample.docx' })
    await v.page.locator('.de-page').first().click()
    await v.chooseFile(() => v.page.keyboard.press('ControlOrMeta+o'), `${SAMPLES}/sample.xlsx`)
    await v.page.locator('.de-grid').waitFor()
    await v.page.evaluate(() => window.__setProps({ src: 'samples/sample.pptx' }))
    await v.page.locator('.de-slide-inner').first().waitFor()
    expect(await v.title()).toBe('sample.pptx')
  })
})

describe('Import, Save, Rename, Details', () => {
  test('Import CSV into a new sheet', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.chooseFile(() => v.menu('Import CSV into new sheet…'), file('cities.csv', 'city,pop\nHanoi,8.4\nHue,0.65\n', 'text/csv'))
    await v.page.waitForFunction(() => document.querySelector('.de-tab[aria-selected=true]')?.textContent === 'cities')
    await v.page.waitForTimeout(500)
    expect(await v.page.locator('.de-tab[role=tab]').allInnerTexts()).toEqual(['Sales', 'cities', 'Notes', 'Data'])
    expect(await v.shown('A2')).toBe('Hanoi')
    const s = await xlsxSheet((await v.save()).bytes, 1)
    expect(s.names[1]).toBe('cities')
    expect(s.cell('B3')).toBe('0.65')
  })

  test('Save from the menu', async () => {
    const v = await viewer({ src: 'samples/sample.docx', onSave: true })
    await v.menu('Save')
    const e = await v.waitEvent('save')
    expect(e.name).toBe('sample.docx')
  })

  test('Rename: shown name, saved name, onRename, no reload', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type(' kept')
    await v.menu('Rename…')
    await v.page.locator('.de-dialog input').fill('Report 2026.docx')
    await v.page.locator('.de-dialog button', { hasText: 'Rename' }).click()
    expect(await v.title()).toBe('Report 2026.docx')
    expect((await v.events('rename')).at(-1)?.name).toBe('Report 2026.docx')
    // edits survive (the document was not reloaded)
    expect(await v.pagesText()).toContain('Quarterly Report kept')
    expect((await v.save()).name).toBe('Report 2026.docx')
    expect((await v.downloadAs('Plain text')).name).toBe('Report 2026.txt')
  })

  test('Document details', async () => {
    for (const [src, rows] of [
      ['samples/sample.docx', ['Name', 'Type', 'File size', 'Pages', 'Words', 'Characters', 'Paragraphs', 'Page size']],
      ['samples/sample.xlsx', ['Name', 'Type', 'File size', 'Author', 'Sheets', 'Current sheet', 'Used range']],
      ['samples/sample.pptx', ['Name', 'Type', 'File size', 'Slides', 'Slide size']],
    ] as const) {
      const v = await viewer({ src })
      await v.menu('Document details')
      await v.page.locator('.de-details').waitFor()
      await v.page.waitForTimeout(300)
      const labels = await v.page.locator('.de-details dt').allInnerTexts()
      expect(labels).toEqual(expect.arrayContaining([...rows]))
      expect(await v.page.locator('.de-details dd').first().innerText()).toBe(src.split('/').pop()!)
      await v.page.locator('.de-dialog button', { hasText: 'Close' }).click()
      await v.page.locator('.de-details').waitFor({ state: 'detached' })
    }
  })
})

test('sample bytes are untouched by downloads', () => {
  // guards the fixtures used above
  expect(readFileSync(`${SAMPLES}/sample.docx`).subarray(0, 2).toString()).toBe('PK')
})
