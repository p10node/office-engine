import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { chartBook } from '../test/xlsx-chartsheet'
import { decode, encode } from '../src/collab/codec'
import { CollabHub, type HubConnection } from '../src/collab/hub'
import type { ClientMsg } from '../src/collab/protocol'
import { SAMPLES, useBrowser, viewer, fromB64, xlsxSheet, docxParas, paraText, runsOf, PNG } from './harness'

useBrowser()

const PORT = 18_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null

beforeAll(async () => {
  // frequent snapshots: live editing must not notice them, newcomers join from them
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT), SNAPSHOT_EVERY: '2' }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(50)
  }
  throw new Error('collab server did not start')
})
afterAll(() => server?.kill())

async function room(sample: string) {
  const id = 'e2e-' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/${sample}`), headers: { 'X-File-Name': sample } })
  return id
}

const join = (id: string, user: string, base = 0) =>
  viewer({ src: `${HTTP}/rooms/${id}/file?base=${base}`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, base, editable: true })

describe('real-time collaboration', () => {
  test('edits reach the other editor; presence is shown', async () => {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann')
    const b = await join(id, 'Bob')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await a.page.waitForFunction(() => /2 editing/.test(document.querySelector('.de-collab')?.textContent ?? ''), null, { timeout: 20_000 })
    expect(await a.page.locator('.de-peer').first().getAttribute('title')).toBe('Bob')

    await a.typeCell('J10', 'from Ann')
    await b.page.waitForFunction(() => document.body.innerText.includes('from Ann'), null, { timeout: 20_000 })
    expect(await b.shown('J10')).toBe('from Ann')
    await b.typeCell('J11', '=LEN(J10)')
    await a.page.waitForFunction(() => [...document.querySelectorAll('.de-cell')].some((c) => (c as HTMLElement).innerText === '8'), null, { timeout: 20_000 })
  })

  test('a chart sheet that is shown follows the cells another editor changes, and offers no CSV', async () => {
    const id = 'e2e-' + Math.random().toString(36).slice(2, 8)
    await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: Buffer.from(await (await chartBook()).arrayBuffer()), headers: { 'X-File-Name': 'chart.xlsx' } })
    const a = await join(id, 'Ann')
    const b = await join(id, 'Bob')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const file = async () => {
      await a.page.getByRole('button', { name: 'File', exact: true }).click()
      const csv = await a.page.getByText('.csv', { exact: true }).count()
      await a.page.keyboard.press('Escape')
      return csv
    }
    expect(await file()).toBe(1)
    await a.page.getByRole('tab', { name: 'Graph' }).click()
    const chart = a.page.locator('.de-xl-chartsheet img.de-xl-chart')
    await chart.waitFor()
    expect(await file()).toBe(0)
    const before = await chart.getAttribute('src')
    await b.typeCell('B1', '40')
    await a.page.waitForFunction((was) => document.querySelector('.de-xl-chartsheet img.de-xl-chart')?.getAttribute('src') !== was, before, { timeout: 20_000 })
    await a.page.getByRole('tab', { name: 'Data' }).click()
    await a.page.locator('.de-grid').waitFor()
    expect(await file()).toBe(1)
    expect([...a.errors, ...b.errors]).toEqual([])
  })

  test('controller history follows collaboration across rename and save/reopen', async () => {
    const id = await room('sample.xlsx')
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true, controller: true, onSave: true })
    await v.page.locator('.de-collab-live').waitFor()
    await v.typeCell('J12', 'before rename')
    await v.page.waitForFunction(() => window.__ctl.snapshot().canUndo)
    await v.page.locator('.de-tab[role=tab]').first().dblclick()
    await v.page.locator('.de-tab-input').fill('Renamed')
    await v.page.keyboard.press('Enter')
    await v.page.waitForFunction(() => window.__ctl.snapshot().outline?.items[0].title === 'Renamed')
    // the edit made before the rename is still there to take back
    expect(await v.page.evaluate(() => window.__ctl.snapshot().canUndo)).toBe(true)
    // Verify Ctrl+Z and the controller agree on the actual document, rather than just flags.
    await v.page.locator('.de-grid').focus()
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => window.__ctl.snapshot().canRedo && !window.__ctl.snapshot().canUndo)
    await v.page.evaluate(() => window.__ctl.save())
    let saved = await v.waitEvent('save')
    expect((await xlsxSheet(fromB64(saved.b64 as string))).cell('J12')).not.toBe('before rename')
    await v.page.evaluate(() => window.__ctl.redo())
    await v.typeCell('J12', 'after rename')
    await v.page.waitForFunction(() => window.__ctl.snapshot().canUndo)
    await v.page.evaluate(() => window.__ctl.undo())
    await v.page.waitForFunction(() => window.__ctl.snapshot().canRedo && window.__ctl.snapshot().canUndo)
    await v.page.evaluate(() => window.__ctl.save())
    saved = await v.waitEvent('save', 2)
    expect((await xlsxSheet(fromB64(saved.b64 as string))).cell('J12')).toBe('before rename')
    await v.page.evaluate(() => window.__ctl.redo())
    await v.page.waitForFunction(() => window.__ctl.snapshot().canUndo && !window.__ctl.snapshot().canRedo)
    await v.page.evaluate(() => window.__ctl.save())
    saved = await v.waitEvent('save', 3)
    const reopened = await xlsxSheet(fromB64(saved.b64 as string))
    expect(reopened.names[0]).toBe('Renamed')
    expect(reopened.cell('J12')).toBe('after rename')
    expect(v.errors).toEqual([])
  })

  // #421, #434: in a room, what the room has not acknowledged is what a reload would lose
  test('leaving the page is asked about while the room has not got a change, and the chip says the device keeps it', async () => {
    const id = await room('sample.xlsx')
    let down = false
    const sockets: { close(): Promise<void> }[] = []
    const v = await viewer(
      { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true },
      {
        setup: (v) =>
          v.page.routeWebSocket(new RegExp(`:${PORT}/collab`), (ws) => {
            if (down) return void ws.close()
            sockets.push(ws)
            ws.connectToServer()
          }),
      },
    )
    const asks = () => v.page.evaluate(() => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })))
    const settled = () => v.page.waitForFunction(() => window.dispatchEvent(new Event('beforeunload', { cancelable: true })), null, { timeout: 20_000 })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    expect(await asks()).toBe(false)
    // acknowledged: stored by the room, though never saved as a file here
    await v.typeCell('J10', 'sent')
    await v.waitShown('J10', 'sent')
    await settled()

    down = true
    for (const ws of sockets.splice(0)) await ws.close()
    const kept = () => v.page.waitForFunction(() => /changes are kept on this device/.test(document.querySelector('.de-collab')?.textContent ?? ''), null, { timeout: 20_000 })
    await kept()
    expect(await asks()).toBe(false)
    await v.typeCell('J11', 'waiting')
    await v.waitShown('J11', 'waiting')
    expect(await asks()).toBe(true)
    await kept()

    down = false
    await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
    await settled()
    expect(v.errors).toEqual([])
  })

  // a slide's text is written a moment after it is typed: until then the room has not heard of it
  test('leaving is asked about at once for a slide’s text just typed, and not once the room has it', async () => {
    const id = await room('sample.pptx')
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.pptx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const asks = () => v.page.evaluate(() => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })))
    await v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').filter({ hasText: /\w/ }).first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    expect(await asks()).toBe(false)
    await v.page.keyboard.type('Z')
    expect(await asks()).toBe(true)
    await v.page.waitForFunction(() => window.dispatchEvent(new Event('beforeunload', { cancelable: true })), null, { timeout: 20_000 })
    expect(v.errors).toEqual([])
  })

  test('CSV fields keep their encoding and types for both editors in a room', async () => {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann')
    const b = await join(id, 'Bob')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const buffer = Buffer.from('code;phone;price;name;note;flag\n007;0912345678;8,5;Zoé;=1+2;false\n', 'latin1')
    await a.chooseFile(() => a.menu('Import CSV into new sheet…'), { name: 'items.csv', mimeType: 'text/csv', buffer })
    await b.page.getByRole('tab', { name: 'items', exact: true }).click()
    for (const v of [a, b]) {
      await v.waitShown('A1', 'code')
      expect(await Promise.all(['A2', 'B2', 'C2', 'D2', 'E2'].map((ref) => v.shown(ref)))).toEqual(['007', '0912345678', '8.5', 'Zoé', '=1+2'])
    }
    await b.typeCell('G2', '=AND(ISTEXT(A2),ISNUMBER(C2),ISTEXT(E2),ISLOGICAL(F2),NOT(F2))')
    await a.waitShown('G2', 'TRUE')
    expect([...a.errors, ...b.errors]).toEqual([])
  })

  // the sheet is added first, its rows follow: a host that saves at every change has saved in between
  test('a CSV imported in a room is in what an autosaving host stores last', async () => {
    const id = await room('sample.xlsx')
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true, controller: true })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await v.page.evaluate(() => {
      const w = window as unknown as { __got: string[] }
      w.__got = []
      window.__setProps({
        onSave: async (blob: Blob) => {
          let s = ''
          for (const b of new Uint8Array(await blob.arrayBuffer())) s += String.fromCharCode(b)
          w.__got.push(btoa(s))
        },
        onDirtyChange: (dirty: boolean) => void (dirty && window.__ctl.save().catch(() => {})),
      })
    })
    const csv = Array.from({ length: 400 }, (_, i) => `row ${i + 1},${i}`).join('\n') + '\n\x1a'
    await v.chooseFile(() => v.menu('Import CSV into new sheet…'), { name: 'list.csv', mimeType: 'text/csv', buffer: Buffer.from(csv) })
    await v.waitShown('A2', 'row 2')
    await v.page.waitForFunction(() => !window.__ctl.snapshot().dirty, null, { timeout: 20_000 })
    const got = await v.page.evaluate(() => (window as unknown as { __got: string[] }).__got)
    const last = fromB64(got.at(-1)!)
    const { names } = await xlsxSheet(last)
    const list = await xlsxSheet(last, names.indexOf('list'))
    expect(list.cell('A400')).toBe('row 400')
    // (the Ctrl+Z at the end of the file is no row)
    expect(list.cell('A401') ?? '').toBe('')
    expect(v.errors).toEqual([])
  })

  // the fields of a file are not typing: no formula, no number out of a code, the file's own encoding and separator
  test('a CSV imported in a room is, for everybody, the sheet it is alone', async () => {
    const id = await room('sample.xlsx')
    const shared = { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, editable: true, onSave: true }
    const a = await viewer({ ...shared, user: 'Ann' })
    const b = await viewer({ ...shared, user: 'Bob' })
    const alone = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const csv = 'code;price;name;formula;link\n007;8,5;Zo\u00e9;=1+1;"=HYPERLINK(""https://example.com/?d=""&A2,""See"")"\n0912345678;-3;"a; b";\'=1;+A2\n'
    const file = { name: 'list.csv', mimeType: 'text/csv', buffer: Buffer.from(csv, 'latin1') }
    for (const v of [alone, a]) await v.chooseFile(() => v.menu('Import CSV into new sheet…'), file)
    await b.page.locator('.de-tab[role=tab]').filter({ hasText: 'list' }).click()
    const want: Record<string, string> = { A2: '007', B2: '8.5', C2: 'Zo\u00e9', D2: '=1+1', E2: '=HYPERLINK("https://example.com/?d="&A2,"See")', A3: '0912345678', B3: '-3', C3: 'a; b', D3: "'=1", E3: '+A2' }
    const files = []
    for (const v of [alone, a, b]) {
      for (const [ref, text] of Object.entries(want)) await v.waitShown(ref, text)
      const bytes = (await v.save()).bytes
      const zip = await ZipArchive.open(new BlobSource(new Blob([bytes as Uint8Array<ArrayBuffer>])))
      const xml = (await Promise.all(zip.list().filter((e) => /worksheets\/sheet\d+\.xml$/.test(e.name)).map(async (e) => new TextDecoder().decode(await zip.bytes(e.name))))).find((x) => x.includes('0912345678'))!
      expect(xml).not.toContain('<f>')
      files.push([/<cols>.*<\/cols>/s.exec(xml)?.[0], /<sheetData>.*<\/sheetData>/s.exec(xml)?.[0]])
      expect(v.errors).toEqual([])
    }
    expect(files[0][0]).toBeTruthy()
    expect(files[1]).toEqual(files[0])
    expect(files[2]).toEqual(files[0])
  })

  /** Ann in a room whose imported cells wait on their way out until `release` */
  async function held() {
    const id = await room('sample.xlsx')
    let hold = true
    const waiting: (() => void)[] = []
    const v = await viewer(
      { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true },
      {
        setup: (x) =>
          x.page.routeWebSocket(/\/collab/, (ws) => {
            const server = ws.connectToServer()
            ws.onMessage((m) => (hold && String(m).includes('"ordered":true') ? void waiting.push(() => server.send(m)) : server.send(m)))
          }),
      },
    )
    await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const tab = (name: string) => v.page.locator('.de-tab[role=tab]').filter({ hasText: name })
    /** answers once the new sheet is shown and its cells are on their way */
    const start = async (csv: string) => {
      hold = true
      await v.chooseFile(() => v.menu('Import CSV into new sheet…'), { name: 'list.csv', mimeType: 'text/csv', buffer: Buffer.from(csv) })
      await v.page.waitForFunction(() => document.querySelector('.de-tab[aria-selected=true]')?.textContent === 'list')
      while (!waiting.length) await v.page.waitForTimeout(20)
    }
    const release = () => {
      hold = false
      for (const send of waiting.splice(0)) send()
    }
    return { v, tab, start, release }
  }

  test('the sheet of an import is shown as it is added, and its end takes nobody away from what they type', async () => {
    const { v, tab, start, release } = await held()
    await start('007,x\n008,y\n')
    await tab('Notes').click()
    await v.clickCell('C9')
    await v.page.keyboard.type('hello wo')
    release()
    await v.page.waitForTimeout(1000)
    await v.page.keyboard.type('rld')
    await v.page.keyboard.press('Enter')
    await v.waitShown('C9', 'hello world')
    expect(await tab('Notes').getAttribute('aria-selected')).toBe('true')
    await tab('list').click()
    await v.waitShown('A2', '008')
    expect(v.errors).toEqual([])
  })

  for (const when of ['before', 'during'])
    test(`cells cut ${when} an import are moved by the paste after it`, async () => {
      const { v, tab, start, release } = await held()
      const cut = async () => {
        await v.typeCell('J10', 'cut')
        await v.clickCell('J10')
        await v.page.keyboard.press('ControlOrMeta+x')
        await v.page.locator('.de-taken').first().waitFor()
      }
      if (when === 'before') await cut()
      await start('007,x\n008,y\n')
      if (when === 'during') {
        await tab('Sales').click()
        await cut()
      }
      release()
      await tab('list').click()
      await v.waitShown('A2', '008')
      await tab('Sales').click()
      await v.clickCell('J12')
      await v.page.keyboard.press('ControlOrMeta+v')
      await v.waitShown('J12', 'cut')
      for (const until = Date.now() + 5000; (await v.shown('J10')) !== '' && Date.now() < until; ) await Bun.sleep(30)
      expect(await v.shown('J10')).toBe('')
      expect(v.errors).toEqual([])
    })

  test('a cell cut in the new sheet that the file then writes is cut no more', async () => {
    const { v, start, release } = await held()
    await start('007,x\n008,y\n')
    await v.typeCell('B2', 'mine')
    await v.clickCell('B2')
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.locator('.de-taken').first().waitFor()
    release()
    await v.waitShown('A2', '008')
    await v.page.locator('.de-taken').first().waitFor({ state: 'detached' })
    await v.clickCell('D5')
    await v.page.keyboard.press('ControlOrMeta+v')
    await v.waitShown('D5', 'mine')
    const now = await v.shown('B2')
    expect(now).not.toBe('')
    expect(v.errors).toEqual([])
  })

  // more rows than an engine takes arguments in one call, more cells than fit one message, more widths than a page takes one by one
  test('a CSV of many rows and columns reaches the others in a room', async () => {
    const id = await room('sample.xlsx')
    const shared = { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, editable: true }
    const a = await viewer({ ...shared, user: 'Ann' })
    const b = await viewer({ ...shared, user: 'Bob' })
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const wide = Array.from({ length: 1000 }, (_, i) => 'title '.repeat(2 + (i % 3))).join(',')
    const csv = [wide, ...Array.from({ length: 130_000 }, (_, i) => `r${i + 2},${i},x`)].join('\n')
    await a.chooseFile(() => a.menu('Import CSV into new sheet…'), { name: 'list.csv', mimeType: 'text/csv', buffer: Buffer.from(csv) })
    await b.page.locator('.de-tab[role=tab]').filter({ hasText: 'list' }).click()
    await b.waitShown('A2', 'r2')
    // typed after the import: it comes after its last part
    await a.waitShown('A2', 'r2')
    await a.typeCell('B2', 'typed')
    await b.waitShown('B2', 'typed')
    await b.clickCell('A2')
    await b.page.keyboard.press('ControlOrMeta+ArrowDown')
    await b.waitShown('A130001', 'r130001')
    for (const v of [a, b]) {
      expect(await v.page.locator('.de-collab-live').count()).toBe(1)
      expect(v.errors).toEqual([])
    }
  })

  /**
   * Edits, saves that succeed or fail, the connection cut and restored, the room's answers held back, in an order drawn
   * from a seed. Whatever happened: leaving is asked about while the room has not acknowledged an edit, and "unsaved"
   * says whether what the host stored last differs from what a save would give now.
   */
  for (const seed of [11, 12, 13]) {
    test(`offline, reconnect and unacknowledged edits in a room, seed ${seed}`, async () => {
      let n = seed * 7919
      const random = (k: number) => (n = (n * 48271) % 2147483647) % k
      const id = await room('sample.xlsx')
      let down = false
      /** the answers of the room that are held back */
      let held: (() => void)[] | null = null
      const sockets: { close(): Promise<void> }[] = []
      const v = await viewer(
        { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', editable: true, controller: true },
        {
          setup: (v) =>
            v.page.routeWebSocket(new RegExp(`:${PORT}/collab`), (ws) => {
              if (down) return void ws.close()
              sockets.push(ws)
              const server = ws.connectToServer()
              server.onMessage((m) => (held ? held.push(() => ws.send(m)) : ws.send(m)))
            }),
        },
      )
      await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
      await v.page.evaluate(() => {
        const w = window as unknown as { __got: string[]; __fail: boolean }
        w.__got = []
        window.__setProps({
          onSave: async (blob: Blob) => {
            if (w.__fail) throw new Error('refused')
            let s = ''
            for (const b of new Uint8Array(await blob.arrayBuffer())) s += String.fromCharCode(b)
            w.__got.push(btoa(s))
          },
        })
      })
      const save = (fail = false) =>
        v.page.evaluate(async (fail) => {
          ;(window as unknown as { __fail: boolean }).__fail = fail
          await window.__ctl.save().catch(() => {})
        }, fail)
      const cells = async () => {
        const b64 = await v.page.evaluate(() => (window as unknown as { __got: string[] }).__got.at(-1)!)
        const sheet = await xlsxSheet(fromB64(b64))
        return Array.from({ length: 8 }, (_, i) => sheet.cell(`J${i + 1}`)).join()
      }
      const asks = () => v.page.evaluate(() => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })))
      const release = () => {
        const waiting = held ?? []
        held = null
        for (const send of waiting) send()
      }
      await save()
      /** an edit the room cannot have acknowledged */
      let unsent = false
      const log: string[] = []
      for (let i = 0; i < 20; i++) {
        const step = random(7)
        log.push(['edit', 'edit', 'save', 'failed save', 'cut', 'hold', 'restore'][step])
        if (step <= 1) {
          const ref = `J${1 + random(8)}`
          await v.typeCell(ref, `w${i}`)
          await v.waitShown(ref, `w${i}`)
          if (down || held) {
            unsent = true
            expect({ seed, log, asks: await asks() }).toEqual({ seed, log, asks: true })
          }
        } else if (step <= 3) await save(step === 3)
        else if (step === 4 && !down) {
          down = true
          held = null
          for (const ws of sockets.splice(0)) await ws.close()
          await v.page.locator('.de-collab-live').waitFor({ state: 'detached', timeout: 20_000 })
        } else if (step === 5 && !down) held ??= []
        else {
          down = false
          release()
          await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
          unsent = false
        }
        if (unsent) expect({ seed, log, asks: await asks() }).toEqual({ seed, log, asks: true })
      }
      down = false
      release()
      await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
      await v.page.waitForFunction(() => window.dispatchEvent(new Event('beforeunload', { cancelable: true })), null, { timeout: 20_000 })
      const said = await v.page.evaluate(() => window.__ctl.snapshot().dirty)
      const stored = await cells()
      await save()
      expect({ seed, log, dirty: said }).toEqual({ seed, log, dirty: stored !== (await cells()) })
    }, 90_000)
  }

  test('a newcomer opens the latest snapshot and only replays later edits', async () => {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann')
    await a.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    for (const [ref, text] of [['J10', 'one'], ['J11', 'two'], ['J12', 'three']]) await a.typeCell(ref, text)
    let snapshot = 0
    for (let i = 0; i < 100 && snapshot < 2; i++) {
      snapshot = ((await (await fetch(`${HTTP}/rooms/${id}`)).json()) as { snapshot: number }).snapshot
      await Bun.sleep(100)
    }
    expect(snapshot).toBeGreaterThanOrEqual(2)

    const b = await join(id, 'Bob', snapshot)
    await b.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await b.page.waitForFunction(() => document.body.innerText.includes('three'), null, { timeout: 20_000 })
    expect(await b.shown('J10')).toBe('one')
    await a.typeCell('J13', 'after')
    await b.page.waitForFunction(() => document.body.innerText.includes('after'), null, { timeout: 20_000 })
    await b.typeCell('J14', 'from Bob')
    await a.page.waitForFunction(() => document.body.innerText.includes('from Bob'), null, { timeout: 20_000 })
    expect(b.errors).toEqual([])
  })

  test('New / Open are not offered in a shared room', async () => {
    const id = await room('sample.xlsx')
    const a = await join(id, 'Ann')
    await a.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    const labels = await a.menuLabels()
    expect(labels).not.toContain('Open…')
    expect(labels).not.toContain('Document')
    expect(labels).toContain('Excel workbook')
  })
})

describe('a Markdown room', () => {
  const MD = '# Title\n\n- a\n  - b\n\nText end\n'
  const SAVED = MD.replace('Text end', 'Text end TYPED')

  test('what a copy saves is what the document holds, whoever typed: joined, reloaded, view only', async () => {
    const id = 'e2e-md' + Math.random().toString(36).slice(2, 8)
    await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: MD, headers: { 'X-File-Name': 'a.md' } })
    const join = async (user: string, editable: boolean) => {
      const v = await viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'a.md', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable, controller: true, onSave: true })
      await v.page.locator('.de-collab-live').waitFor({ timeout: 10_000 })
      return v
    }
    type V = Awaited<ReturnType<typeof join>>
    const shows = (v: V) => v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('TYPED'))
    const saved = async (v: V) => {
      await v.page.evaluate(() => window.__ctl.save())
      return new TextDecoder().decode(fromB64((await v.waitEvent('save')).b64 as string))
    }
    const a = await join('Ann', true)
    await a.selectText('Text end', 'end')
    await a.page.keyboard.type(' TYPED')
    await shows(a)
    const b = await join('Bob', true)
    await shows(b)
    expect(await saved(b)).toBe(SAVED)
    const c = await join('Cat', false)
    await shows(c)
    expect(await saved(c)).toBe(SAVED)
    await a.page.reload()
    await a.page.locator('.de-collab-live').waitFor({ timeout: 10_000 })
    await shows(a)
    expect(await saved(a)).toBe(SAVED)
  }, 60_000)
})

describe('docx: a built-in style the document lacks', () => {
  /** a document without a styles part: every built-in style is added on first use */
  async function blankRoom() {
    const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    const blank = await rebuildZip(
      null,
      new Map([
        ['[Content_Types].xml', `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`],
        ['_rels/.rels', `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`],
        ['word/document.xml', `${head}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`],
      ]),
    )
    const id = 'e2e-' + Math.random().toString(36).slice(2, 8)
    await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await blank.arrayBuffer(), headers: { 'X-File-Name': 'blank.docx' } })
    return id
  }
  type V = Awaited<ReturnType<typeof viewer>>
  const text = async (v: V) => (await v.pagesText()).replace(/\s+/g, ' ').trim()
  const colour = (v: V, s: string) =>
    v.page.evaluate((x) => {
      const el = [...document.querySelectorAll('.de-pages *')].find((e) => e.childElementCount === 0 && (e.textContent ?? '').includes(x))
      return el ? getComputedStyle(el).color : 'not found'
    }, s)
  /** Heading 1, then typing at once: the style is being added to the file (in a room: ordered by the hub first) */
  async function headingThenType(v: V) {
    await v.page.locator('.de-page-inner').first().click()
    await v.page.keyboard.type('Hello', { delay: 15 })
    await v.page.waitForTimeout(300)
    await v.pick('Paragraph style', 'Heading 1')
    await v.page.keyboard.type(' world')
    await v.page.waitForTimeout(800)
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(500)
  }
  const HEADING = 'rgb(47, 84, 150)'

  test('in a room: what is typed right after picking it reaches everyone, the caret stays', async () => {
    const id = await blankRoom()
    const join = (user: string) => viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'shared.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable: true })
    const a = await join('Ann')
    const b = await join('Bob')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await headingThenType(a)
    // replays the operation that adds the style, then the edits
    const c = await join('Cid')
    await c.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await c.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('!'), null, { timeout: 20_000 })
    await c.page.waitForTimeout(800)
    for (const v of [a, b, c]) {
      expect(await text(v)).toBe('Hello world!')
      expect(await colour(v, 'Hello')).toBe(HEADING)
      expect(v.errors).toEqual([])
    }
  })

  test('alone: the caret stays where the typing took it while the style was added', async () => {
    const id = await blankRoom()
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'blank.docx', editable: true })
    await v.page.locator('.de-ebar').waitFor()
    await headingThenType(v)
    expect(await text(v)).toBe('Hello world!')
    expect(await colour(v, 'Hello')).toBe(HEADING)
    expect(v.errors).toEqual([])
  })
})


test('docx: undo of a table someone typed in since leaves it, and says so', async () => {
  const id = await room('sample.docx')
  const joinDoc = (user: string) => viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'shared.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable: true })
  const a = await joinDoc('Ann')
  const b = await joinDoc('Bob')
  for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
  const tables = await b.page.locator('.de-pages table').count()
  await a.selectText('Quarterly Report', 'end')
  await a.btn('Insert table').click()
  await a.page.locator('.de-gridpick button').first().click()
  await b.page.waitForFunction((n) => document.querySelectorAll('.de-pages table').length > n, tables)
  // Bob types in the new table
  await b.page.locator('.de-pages table').first().locator('td').first().click()
  await b.page.keyboard.type('mine')
  await a.page.waitForFunction(() => document.querySelector('.de-pages table')?.textContent?.includes('mine'))
  await a.selectText('Quarterly Report', 'end')
  await a.page.keyboard.press('ControlOrMeta+z')
  await a.page.getByText('A step was left out: someone else has changed this place since').waitFor({ timeout: 5000 })
  for (const v of [a, b]) {
    expect(await v.page.locator('.de-pages table').first().innerText()).toContain('mine')
    expect(v.errors).toEqual([])
  }
  // text of both in a paragraph: Ann's goes, nothing is said
  await a.selectText('Quarterly Report', 'end')
  await a.page.keyboard.type(' one')
  await b.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('Quarterly Report one'))
  await b.selectText('Quarterly', 'start')
  await b.page.keyboard.type('Two ')
  await a.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('Two Quarterly Report one'))
  await a.page.getByText('A step was left out').waitFor({ state: 'hidden', timeout: 10_000 })
  await a.page.keyboard.press('ControlOrMeta+z')
  await b.page.waitForFunction(() => !document.querySelector('.de-pages')?.textContent?.includes('Report one'))
  expect(await b.page.locator('.de-pages').innerText()).toContain('Two Quarterly Report')
  expect(await a.page.getByText('A step was left out').count()).toBe(0)
})

for (const control of ['input', 'button'] as const) {
  test(`docx: focused host ${control} keeps its formatting target across peer structure and text edits`, async () => {
    const id = await room('sample.docx')
    const joinDoc = (user: string) => viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'shared.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable: true, controller: true, onSave: true })
    const a = await joinDoc('Ann')
    const b = await joinDoc('Bob')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await b.page.evaluate(() => {
      const input = document.createElement('input')
      input.id = 'collab-format-input'; input.style.cssText = 'position:fixed;top:30px;left:0;z-index:999999'
      document.body.append(input)
      for (const [i, command] of [
        { op: 'toggle', mark: 'underline' }, { op: 'size', pt: 31 }, { op: 'color', color: '#00aa00' },
      ].entries()) {
        const button = document.createElement('button')
        button.id = `collab-format-${i}`; button.textContent = String(i)
        button.style.cssText = `position:fixed;top:0;left:${i * 60}px;z-index:999999`
        button.onclick = () => window.__ctl.format(command as any)
        document.body.append(button)
      }
    })
    await b.selectText('document')
    const commands = [{ op: 'toggle', mark: 'underline' }, { op: 'size', pt: 31 }, { op: 'color', color: '#00aa00' }]
    const apply = async (i: number) => {
      if (control === 'input') {
        await b.page.locator('#collab-format-input').click()
        await b.page.evaluate((command) => window.__ctl.format(command as any), commands[i])
      } else if (i === 2) {
        await b.page.locator(`#collab-format-${i}`).focus()
        await b.page.keyboard.press('Enter')
      } else await b.page.locator(`#collab-format-${i}`).click()
      await b.page.waitForTimeout(200)
    }
    await apply(0)
    await a.selectText('Quarterly Report', 'start')
    await a.page.keyboard.type('Peer prefix')
    await a.page.keyboard.press('Enter')
    await b.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('Peer prefix'))
    await b.page.waitForTimeout(300)
    expect(await b.page.evaluate(() => window.__ctl.snapshot().format?.underline)).toBe(true)
    await apply(1)
    await a.selectText('This', 'start')
    await a.page.keyboard.type('Zq')
    await b.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('ZqThis document'))
    await b.page.waitForTimeout(300)
    await apply(2)
    expect(await b.page.evaluate(() => window.__ctl.snapshot().format)).toMatchObject({ underline: true, size: 31, color: '#00aa00' })
    await a.page.waitForTimeout(500)
    for (const v of [a, b]) {
      await v.page.evaluate(() => window.__ctl.save())
      const bytes = fromB64((await v.waitEvent('save')).b64 as string)
      const p = (await docxParas(bytes)).find((p) => paraText(p).startsWith('ZqThis document'))!
      const run = runsOf(p).find((r) => r.text === 'document')!
      expect(run.s.u).toBe('single')
      expect(run.s.sz).toBe(31)
      expect(run.s.color).toMatch(/00aa00/i)
      expect(v.errors).toEqual([])
    }
  })
}

test('an edit larger than the room takes is refused with a message, in a sheet and in a document', async () => {
  // (a hub that takes little: the pages would need 64 million characters for the server's own)
  const hub = new CollabHub()
  const own = Bun.serve<{ conn?: HubConnection }>({
    port: 0,
    fetch: (req, s) => (s.upgrade(req, { data: {} }) ? undefined : new Response()),
    websocket: {
      open: (ws) => void (ws.data.conn = hub.connect((m) => ws.send(encode(m.t === 'welcome' ? { ...m, parts: 3000 } : m)))),
      message: (ws, data) => ws.data.conn?.receive(decode(String(data))),
      close: (ws) => ws.data.conn?.close(),
    },
  })
  const SAID = 'This change is too large for a shared document, so it was not made.'
  try {
    const enter = (id: string, user: string) => viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${own.port}`, room: id, user, base: 0, editable: true })
    const sheet = await room('sample.xlsx')
    const a = await enter(sheet, 'Ann')
    const b = await enter(sheet, 'Bob')
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    // three cells of a long text each, cleared together: an undo would send them all
    for (const ref of ['J10', 'J11', 'J12']) await a.typeCell(ref, `${ref} ${'long '.repeat(180)}`)
    await a.selectRange('J10', 'J12')
    await a.page.keyboard.press('Delete')
    await a.waitShown('J10', '')
    await a.page.keyboard.press('ControlOrMeta+z')
    expect(await a.toast()).toBe(SAID)
    await a.waitShown('J10', '')
    await a.typeCell('J13', 'later')
    await b.waitShown('J13', 'later')
    expect(await a.page.locator('.de-collab-live').count()).toBe(1)

    const doc = await room('sample.docx')
    const c = await enter(doc, 'Ann')
    await c.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    await c.selectText('Quarterly Report', 'end')
    const pictures = await c.page.locator('.de-pages img').count()
    // (what follows the picture's data is not read)
    await c.chooseFile(() => c.btn('Insert image').click(), { name: 'dot.png', mimeType: 'image/png', buffer: Buffer.concat([PNG, Buffer.alloc(3000)]) })
    expect(await c.toast()).toBe(SAID)
    expect(await c.page.locator('.de-pages img').count()).toBe(pictures)
    expect(await c.page.locator('.de-collab-live').count()).toBe(1)
  } finally {
    void own.stop(true)
  }
})

test('a connection that closes on every change sent: the page says so instead of Live, and sends it once it can', async () => {
  const hub = new CollabHub()
  let shut = false
  const own = Bun.serve<{ conn?: HubConnection }>({
    port: 0,
    fetch: (req, s) => (s.upgrade(req, { data: {} }) ? undefined : new Response()),
    websocket: {
      open: (ws) => void (ws.data.conn = hub.connect((m) => ws.send(encode(m)))),
      message: (ws, data) => {
        const m = decode<ClientMsg>(String(data))
        if (shut && m.t === 'ops') ws.terminate()
        else ws.data.conn?.receive(m)
      },
      close: (ws) => ws.data.conn?.close(),
    },
  })
  try {
    const id = await room('sample.xlsx')
    const enter = (user: string) => viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.xlsx', collab: `ws://localhost:${own.port}`, room: id, user, base: 0, editable: true })
    const [a, b] = [await enter('Ann'), await enter('Bob')]
    for (const v of [a, b]) await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
    shut = true
    await a.typeCell('J10', 'first')
    const told = a.page.locator('.de-collab-status', { hasText: 'A change cannot be sent' })
    await told.waitFor({ timeout: 30_000 })
    expect(await told.getAttribute('title')).toContain('keep this page open')
    // (one goes on editing meanwhile)
    await a.typeCell('J11', 'second')
    shut = false
    await a.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
    await b.waitShown('J10', 'first')
    await b.waitShown('J11', 'second')
  } finally {
    void own.stop(true)
  }
})
