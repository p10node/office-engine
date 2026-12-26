import { describe, expect, test } from 'bun:test'
import type { Page } from 'playwright-core'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { odtFile } from '../test/odt-builder'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const ODT = 'application/vnd.oasis.opendocument.text'
const zipOf = (bytes: Uint8Array) => ZipArchive.open(new BlobSource(new Blob([new Uint8Array(bytes)])))

describe('an OpenDocument text file saved as .odt (nativeOdf)', () => {
  test('opened, edited, saved: the file with the edit in it, opened again', async () => {
    const original = await zipOf(await Bun.file(`${SAMPLES}/sample.odt`).bytes())
    const before = await original.text('content.xml')
    const v = await viewer({ src: 'samples/sample.odt', nativeOdf: true, onSave: true })
    const { page } = v
    expect(await v.title()).toBe('sample.odt')
    expect(await page.locator('.de-badge').innerText()).toBe('ODT')
    await v.edit()
    // what such a file could not hold is not offered
    for (const name of ['Page setup', 'Header & footer', 'Track changes']) expect([name, await v.btn(name).isDisabled()]).toEqual([name, true])
    await v.selectText('Quarterly Report', 'end')
    await page.keyboard.type(' (edited)')
    expect(await v.pagesText()).toContain('Quarterly Report (edited)')
    const out = await v.save()
    expect(out.name).toBe('sample.odt')
    const zip = await zipOf(out.bytes)
    expect(zip.list()[0]).toMatchObject({ name: 'mimetype', method: 0 })
    expect(await zip.text('mimetype')).toBe(ODT)
    expect(await zip.text('content.xml')).toBe(before.replace('Quarterly Report<', 'Quarterly Report (edited)<'))
    expect(await zip.text('styles.xml')).toBe(await original.text('styles.xml'))
    expect(zip.list().map((e) => e.name)).toEqual(original.list().map((e) => e.name))

    // undone: the file as it was
    for (let i = 0; i < 12 && (await v.pagesText()).includes('(e'); i++) await page.keyboard.press('ControlOrMeta+z')
    expect(await (await zipOf((await v.save()).bytes)).text('content.xml')).toBe(before)
    expect(v.errors).toEqual([])
  })

  test('File menu, details and downloads say what is saved', async () => {
    const v = await viewer({ src: 'samples/sample.odt', nativeOdf: true })
    const { page } = v
    const labels = await v.menuLabels()
    expect(labels).toEqual(expect.arrayContaining(['OpenDocument text', 'Word document', 'PDF document']))
    const odt = await v.downloadAs('OpenDocument text')
    expect(odt.name).toBe('sample.odt')
    expect(await (await zipOf(odt.bytes)).text('mimetype')).toBe(ODT)
    const docx = await v.downloadAs('Word document')
    expect(docx.name).toBe('sample.docx')
    expect((await zipOf(docx.bytes)).has('word/document.xml')).toBe(true)
    await v.menu('Document details')
    const details = await page.locator('.de-dialog').innerText()
    expect(details).toContain('OpenDocument text')
    expect(details).not.toContain('opened as')
    expect(v.errors).toEqual([])
  })

  test('a room joined with the file open: told as an error, and the file stays, with an edit just made', async () => {
    const join = (page: Page, on = true) => page.evaluate((on) => window.__setProps({ collab: on ? { transport: 'ws://127.0.0.1:9/none', room: 'r', user: { name: 'Ann' } } : undefined }), on)
    const v = await viewer({ src: 'samples/sample.odt', nativeOdf: true, onSave: true })
    // (from a buffer, which can be read once only when there is a worker)
    await v.page.evaluate(async () => window.__setProps({ src: await (await fetch('samples/sample.odt')).arrayBuffer(), name: 'buffer.odt' }))
    await v.page.waitForFunction(() => document.querySelector('.de-bar .de-title')?.textContent === 'buffer.odt' && document.querySelector('.de-pages')?.textContent?.includes('Quarterly Report'))
    await join(v.page)
    await v.page.locator('.de-collab-error').waitFor()
    expect(await v.pagesText()).toContain('Quarterly Report')
    await join(v.page, false)
    await v.edit()
    await v.selectText('Quarterly Report', 'end')
    // (typed and joined at once: the worker does not know of the edit yet)
    await v.page.evaluate(() => {
      document.querySelector('.de-pages')!.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: '!', bubbles: true, cancelable: true }))
      window.__setProps({ collab: { transport: 'ws://127.0.0.1:9/none', room: 'r', user: { name: 'Ann' } } })
    })
    await v.page.locator('.de-collab-error').waitFor()
    expect(await v.page.locator('.de-collab-status').getAttribute('title')).toContain('nativeOdf')
    expect(await v.pagesText()).toContain('Quarterly Report!')
    const odt = await v.downloadAs('OpenDocument text')
    expect(await (await zipOf(odt.bytes)).text('content.xml')).toContain('Quarterly Report!<')
    // without the room it is edited as before
    await join(v.page, false)
    await v.selectText('Quarterly Report!', 'end')
    await v.page.keyboard.type('?')
    expect(await (await zipOf((await v.save()).bytes)).text('content.xml')).toContain('Quarterly Report!?<')

    // a file opened with a room is the Word document
    const w = await viewer({ src: 'samples/sample.odt', nativeOdf: true, collab: 'ws://127.0.0.1:9/none', room: 'r' })
    await w.page.locator('.de-collab-status').waitFor()
    expect(await w.page.locator('.de-collab-error').count()).toBe(0)
    expect(await w.menuLabels()).not.toContain('OpenDocument text')
  })

  for (const worker of [undefined, false] as const)
    test(`a file that has to be saved as a Word document: told${worker === false ? ' without a worker too' : ''}`, async () => {
      const file = await odtFile({ body: `<text:p>${'<text:span>'.repeat(80)}deep${'</text:span>'.repeat(80)}</text:p>` })
      const v = await viewer({ src: 'samples/sample.docx' })
      await v.page.evaluate(([bytes, worker]) => window.__setProps({ src: new Blob([Uint8Array.from(atob(bytes as string), (c) => c.charCodeAt(0))]), name: 'deep.odt', nativeOdf: true, worker: worker as false | undefined }), [Buffer.from(await file.arrayBuffer()).toString('base64'), worker] as const)
      expect(await v.toast()).toContain('Word document')
      expect(await v.menuLabels()).not.toContain('OpenDocument text')
    })
})
