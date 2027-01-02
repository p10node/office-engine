import { describe, expect, test } from 'bun:test'
import { b64, png } from '../test/mail-builder'
import { docxParas, useBrowser, viewer } from './harness'

useBrowser()

describe('mail messages', () => {
  test('eml: header, HTML body with its own picture and table, read-only; a picture from the web is not fetched; the attachment is saved from the File menu', async () => {
    const fetched: string[] = []
    const v = await viewer({ src: 'samples/sample.eml', editable: true }, { setup: (v) => v.page.route('https://**/*', (r) => (fetched.push(r.request().url()), r.abort())) })
    const { page } = v
    expect(await v.title()).toBe('sample.eml')
    expect(await page.locator('.de-badge').innerText()).toBe('EML')
    expect(await v.barButton('Edit').count()).toBe(0)
    expect(await page.locator('.de-ebar').count()).toBe(0)
    const text = await page.locator('.de-page-inner').first().innerText()
    for (const t of ['Quarterly review – agenda', 'Ana Martínez', 'ana@example.org', 'Lee, Mei', 'q3-figures.csv', 'Revenue and margins', 'Bring the updated forecast', 'Pictures from the web are not shown']) expect(text).toContain(t)
    // the logo the message carries is shown, as a picture of the document
    const logo = page.locator('.de-page-inner img').first()
    await logo.waitFor()
    expect(await logo.evaluate((img: HTMLImageElement) => img.complete && img.naturalWidth)).toBe(120)
    // the agenda is a table, its header row shaded
    expect(await page.locator('.de-page-inner table').count()).toBeGreaterThanOrEqual(2)
    expect(fetched).toEqual([])

    expect(await v.menuLabels()).toContain('q3-figures.csv')
    const csv = await v.downloadAs('q3-figures.csv')
    expect(csv.name).toBe('q3-figures.csv')
    expect(csv.text).toStartWith('Quarter,Revenue,Margin')
    const docx = await v.downloadAs('Word document')
    expect(docx.name).toBe('sample.docx')
    expect(docx.bytes.subarray(0, 2).toString()).toBe('PK')
    expect(v.errors).toEqual([])
  })

  test('msg: Outlook item with importance, a hidden signature picture shown in the body, an attached message; File → Open takes a .msg', async () => {
    const v = await viewer({ src: 'samples/sample.msg' })
    const { page } = v
    expect(await page.locator('.de-badge').innerText()).toBe('MSG')
    const text = await page.locator('.de-page-inner').first().innerText()
    for (const t of ['Contract renewal – signed copy', 'High importance', 'Jonas Weber', 'Legal', 'contract-signed.pdf', 'signed contract', 'Attached message', 'could you send the signed renewal by Friday?']) expect(text).toContain(t)
    // the signature is in the body, not among the attachments
    expect(await page.locator('.de-page-inner img').count()).toBe(1)
    expect(await v.menuLabels()).not.toContain('signature.png')
    const pdf = await v.downloadAs('contract-signed.pdf')
    expect(pdf.text).toStartWith('%PDF')

    await v.chooseFile(() => v.menu('Open…'), `${import.meta.dir}/../playground/public/samples/sample.eml`)
    await page.waitForFunction(() => (document.querySelector('.de-badge') as HTMLElement | null)?.innerText === 'EML')
    expect(await v.title()).toBe('sample.eml')
    expect(v.errors).toEqual([])
  })

  // (each use was a copy of the picture, in the text read and in the document made: "Invalid string length")
  test('a logo of a megabyte that a long thread shows 450 times: it opens, and one use replaced in its Word file leaves the others, undone too', async () => {
    const logo = new Uint8Array(1_000_000)
    logo.set(png(12, 8))
    const eml = ['Subject: Thread', 'Content-Type: multipart/related; boundary=r', '', '--r', 'Content-Type: text/html', '', '<p>Reply <img src="cid:logo" width=20 height=20></p>\r\n'.repeat(450), '--r', 'Content-Type: image/png; name=logo.png', 'Content-ID: <logo>', 'Content-Transfer-Encoding: base64', '', b64(logo), '--r--', ''].join('\r\n')
    const v = await viewer({ src: 'samples/sample.eml', editable: true, onSave: true })
    await v.chooseFile(() => v.menu('Open…'), { name: 'thread.eml', mimeType: 'message/rfc822', buffer: Buffer.from(eml) })
    const pictures = v.page.locator('.de-page-inner img')
    await v.page.getByText('Reply').first().waitFor()
    await pictures.first().waitFor()
    // (one address: the browser reads the picture once)
    const shown = await pictures.evaluateAll((all) => all.map((img) => (img as HTMLImageElement).src))
    expect([shown.length > 10, new Set(shown).size]).toEqual([true, 1])
    const docx = await v.downloadAs('Word document')
    expect(docx.bytes.length).toBeLessThan(1_200_000)

    await v.chooseFile(() => v.menu('Open…'), { name: 'thread.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: docx.bytes })
    await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'thread.docx')
    await v.edit()
    /** what the first five pictures show, as numbers in the order met */
    const five = () => v.page.locator('.de-page-inner img').evaluateAll((all) => all.slice(0, 5).map((img) => (img as HTMLImageElement).src).map((src, _, list) => list.indexOf(src)))
    await v.page.locator('.de-page-inner img').nth(4).waitFor()
    await v.page.locator('.de-page-inner img').nth(1).click()
    await v.chooseFile(() => v.btn('Replace image').click(), { name: 'new.png', mimeType: 'image/png', buffer: Buffer.from(png(5, 5)) })
    await v.page.waitForFunction(() => new Set([...document.querySelectorAll<HTMLImageElement>('.de-page-inner img')].map((img) => img.src)).size === 2)
    expect(await five()).toEqual([0, 1, 0, 0, 0])
    const runs = (await docxParas((await v.save()).bytes)).flatMap((p) => p.runs).filter((r) => r.t === 'img')
    expect([runs.length, new Set(runs.map((r) => r.target)).size]).toEqual([450, 2])
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => new Set([...document.querySelectorAll<HTMLImageElement>('.de-page-inner img')].map((img) => img.src)).size === 1)
    expect(v.errors).toEqual([])
  })

  test('a name with direction marks is shown and saved without them', async () => {
    const eml = ['Subject: Names', 'Content-Type: multipart/mixed; boundary=m', '', '--m', 'Content-Type: text/plain', '', 'See attached.', '--m', 'Content-Type: application/octet-stream', "Content-Disposition: attachment; filename*=UTF-8''invoice%E2%80%AEfdp.exe", '', 'x', '--m--', ''].join('\r\n')
    const v = await viewer({ src: 'samples/sample.eml' })
    // (the message's own file name carries a mark too: the title, and the name it is saved under)
    await v.chooseFile(() => v.menu('Open…'), { name: 'mail\u202egpj.eml', mimeType: 'message/rfc822', buffer: Buffer.from(eml) })
    await v.page.getByText('See attached.').waitFor()
    expect(await v.title()).toBe('mailgpj.eml')
    expect(await v.page.locator('.de-page-inner').first().innerText()).toContain('invoicefdp.exe')
    expect(await v.menuLabels()).toContain('invoicefdp.exe')
    expect((await v.downloadAs('invoicefdp.exe')).name).toBe('invoicefdp.exe')
    expect((await v.downloadAs('Word document')).name).toBe('mailgpj.docx')
    expect(v.errors).toEqual([])
  })

  test('the header is written in the viewer’s language', async () => {
    const v = await viewer({ src: 'samples/sample.msg', texts: 'de', locale: 'de-DE' })
    const text = await v.page.locator('.de-page-inner').first().innerText()
    for (const t of ['Von', 'Gesendet', 'An', 'Anlagen', 'Wichtigkeit: hoch', 'Angehängte Nachricht']) expect(text).toContain(t)
    expect(text).toContain('November 2026')
    expect(v.errors).toEqual([])
  })

  // (all its lines were given to one call, which takes some 60,000 arguments in a worker: "Maximum call stack size exceeded")
  test('a plain-text message of 90,000 lines opens whole', async () => {
    const eml = `Subject: Log\r\n\r\n${Array.from({ length: 90_000 }, (_, i) => `line ${i + 1}`).join('\r\n')}`
    const v = await viewer({ src: 'samples/sample.eml' })
    await v.chooseFile(() => v.menu('Open…'), { name: 'log.eml', mimeType: 'message/rfc822', buffer: Buffer.from(eml) })
    await v.page.getByText('line 1', { exact: true }).waitFor()
    const { text } = await v.downloadAs('Plain text')
    expect(text.trimEnd().split('\n').slice(-90_000).filter((l, i) => l !== `line ${i + 1}`)).toEqual([])
    expect(v.errors).toEqual([])
  })

  test("a change of language writes a mail message's header again in its words; another document keeps its edits", async () => {
    const mail = await viewer({ src: 'samples/sample.eml' })
    expect(await mail.page.locator('.de-page-inner').first().innerText()).toContain('From')
    await mail.page.evaluate(() => window.__setLanguage('de-DE'))
    await mail.page.waitForFunction(() => /\bVon\b/.test((document.querySelector('.de-page-inner') as HTMLElement | null)?.innerText ?? ''), null, { timeout: 20_000 })
    expect(mail.errors).toEqual([])

    const doc = await viewer({ src: 'samples/sample.docx', editable: true })
    await doc.selectText('document', 'end')
    await doc.page.keyboard.type('XY')
    await doc.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('documentXY'))
    await doc.page.evaluate(() => window.__setLanguage('de-DE'))
    // (what would open the document again, the language, has had its time)
    await doc.page.waitForTimeout(1500)
    expect(await doc.pagesText()).toContain('documentXY')
    expect(doc.errors).toEqual([])

    // a change of language, then another file: it is opened once, in the new words
    const next = await viewer({ src: 'samples/sample.docx' })
    const fetched: string[] = []
    // (an open asks for the file's first byte, then reads it: the first requests count the opens)
    next.page.context().on('request', (r) => r.url().includes('sample.eml') && r.headers().range === 'bytes=0-0' && fetched.push(r.url()))
    await next.page.evaluate(() => window.__setLanguage('de-DE'))
    await next.page.evaluate(() => window.__setProps({ src: 'samples/sample.eml' }))
    await next.page.waitForFunction(() => /\bVon\b/.test((document.querySelector('.de-page-inner') as HTMLElement | null)?.innerText ?? ''), null, { timeout: 20_000 })
    await next.page.waitForTimeout(1000)
    expect(fetched.length).toBe(1)
    expect(next.errors).toEqual([])
  })
})
