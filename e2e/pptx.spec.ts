import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { Locator } from 'playwright-core'
import { openFile, PNG, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}

/** the saved presentation: slide count, hidden flags and a slide model reader */
async function saved(v: Viewer) {
  const { engine, info } = await openFile((await v.save()).bytes)
  return { meta: info.pptx!, slide: (i: number): Promise<any> => engine.call('pptx.slide', [i]) }
}

const slide1 = (v: Viewer) => v.page.locator('.de-slide-frame').first()
const els = (v: Viewer) => slide1(v).locator('[data-top]')

/** starts text editing in the first slide's text containing `text` and selects all of it */
async function editText(v: Viewer, text: string) {
  await slide1(v).getByText(text).first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
}

const stopEditing = (v: Viewer) => v.page.keyboard.press('Escape')

describe('pptx editing', () => {
  test('edit text in a shape and save', async () => {
    const v = await open()
    await editText(v, 'office-engine')
    await v.page.keyboard.type('Quarterly deck')
    await stopEditing(v)
    await v.page.waitForTimeout(300)
    expect(await slide1(v).innerText()).toContain('Quarterly deck')
    expect((await v.events('dirty')).at(-1)?.dirty).toBe(true)
    const s = await saved(v)
    expect(JSON.stringify((await s.slide(0)).els)).toContain('Quarterly deck')
    expect(v.errors).toEqual([])
  })

  test('text formatting: bold, color, size', async () => {
    const v = await open()
    await editText(v, 'office-engine')
    await v.btn('Bold').click()
    await v.btn('Text color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[title="#ff0000"]').click()
    await v.btn('Increase font size').click()
    await stopEditing(v)
    await v.page.waitForTimeout(300)
    const s = await saved(v)
    const runs = (await s.slide(0)).els.flatMap((e: any) => e.text?.paras ?? []).flatMap((p: any) => p.runs)
    const r = runs.find((x: any) => x.text === 'office-engine')
    expect(r.b).toBe(true)
    expect(r.color).toBe('#ff0000')
  })

  test('insert, move, fill and delete a shape; undo', async () => {
    const v = await open()
    const n = await els(v).count()
    await v.pick('Insert', 'Rectangle')
    await v.page.waitForFunction(([sel, k]) => document.querySelectorAll(sel as string).length > (k as number), ['.de-slide-frame:first-child [data-top]', n] as const).catch(() => {})
    expect(await els(v).count()).toBe(n + 1)

    // the new shape is selected: arrow keys nudge it
    const x0 = (await v.page.locator('.de-shape-sel').boundingBox())!.x
    await v.page.keyboard.press('ArrowRight')
    await v.page.keyboard.press('ArrowRight')
    await v.page.waitForTimeout(300)
    expect((await v.page.locator('.de-shape-sel').boundingBox())!.x).toBeGreaterThan(x0)
    await v.btn('Fill color').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[title="#00ff00"]').click()
    await v.page.waitForTimeout(300)
    const s1 = await saved(v)
    expect(s1.meta.count).toBe(5)
    expect((await s1.slide(0)).els.some((e: any) => e.geom === 'rect' && e.fill?.c === '#00ff00')).toBe(true)

    // Save left the shape selected
    await v.btn('Delete').waitFor()
    await v.btn('Delete').click()
    await v.page.waitForTimeout(300)
    expect(await els(v).count()).toBe(n)
    await v.btn('Undo').click()
    await v.page.waitForTimeout(300)
    expect(await els(v).count()).toBe(n + 1)
  })

  test('arrange, rotate, duplicate', async () => {
    const v = await open()
    const n = await els(v).count()
    await v.pick('Insert', 'Ellipse')
    await v.page.waitForTimeout(300)
    await v.pick('Rotate', 'Rotate 90° clockwise')
    await v.pick('Arrange', 'Send to back')
    await v.page.keyboard.press('ControlOrMeta+d')
    await v.page.waitForTimeout(300)
    expect(await els(v).count()).toBe(n + 2)
    const s = await saved(v)
    const ellipses = (await s.slide(0)).els.filter((e: any) => e.geom === 'ellipse')
    expect(ellipses.length).toBeGreaterThanOrEqual(2)
    expect(ellipses.some((e: any) => e.box.rot === 90)).toBe(true)
  })

  test('insert a text box and an image', async () => {
    const v = await open()
    const n = await els(v).count()
    await v.pick('Insert', 'Text box')
    await v.page.waitForTimeout(300)
    await v.page.keyboard.type('Hello box')
    await stopEditing(v)
    await v.page.keyboard.press('Escape')
    await v.chooseFile(() => v.pick('Insert', 'Image…'), { name: 'dot.png', mimeType: 'image/png', buffer: PNG })
    await v.page.waitForTimeout(600)
    expect(await els(v).count()).toBe(n + 2)
    const s = await saved(v)
    const slide = await s.slide(0)
    expect(slide.els.some((e: any) => e.t === 'pic')).toBe(true)
  })

  test('slides: new, duplicate, hide, move, delete', async () => {
    const v = await open()
    const status = () => v.page.locator('.de-bar').innerText()
    await v.pick('Slide', 'New slide')
    await v.page.waitForFunction(() => /of 6/.test(document.querySelector('.de-bar')?.textContent ?? ''))
    await v.pick('Slide', 'Duplicate slide')
    await v.page.waitForFunction(() => /of 7/.test(document.querySelector('.de-bar')?.textContent ?? ''))
    await v.pick('Slide', 'Hide / show slide')
    await v.page.waitForTimeout(300)
    let s = await saved(v)
    expect(s.meta.count).toBe(7)
    // hidden flags live in the slides (the presentation list is read lazily)
    const hidden = await Promise.all(s.meta.slides.map(async (x) => (await s.slide(x.index)).hidden))
    expect(hidden.filter(Boolean).length).toBe(1)
    await v.pick('Slide', 'Delete slide')
    await v.page.waitForFunction(() => /of 6/.test(document.querySelector('.de-bar')?.textContent ?? ''))
    await v.page.locator('.de-thumb').nth(0).click()
    await v.pick('Slide', 'Move slide down')
    await v.page.waitForTimeout(300)
    s = await saved(v)
    expect(s.meta.count).toBe(6)
    // the title slide moved to position 2
    expect(JSON.stringify((await s.slide(1)).els)).toContain('office-engine')
    expect(await status()).toContain('of 6')
  })

  test('slide background', async () => {
    const v = await open()
    await v.page.keyboard.press('Escape')
    await v.btn('Slide background').click()
    await v.page.locator('.de-tb-pop .de-tb-grid button[title="#cfe2f3"]').click()
    await v.page.waitForTimeout(300)
    const s = await saved(v)
    expect((await s.slide(0)).bg).toEqual({ t: 'solid', c: '#cfe2f3' })
  })

  test('present from the beginning', async () => {
    const v = await open()
    await v.page.locator('.de-thumb').nth(3).click()
    await v.pick('Present', 'From beginning')
    await v.page.locator('.de-present').waitFor()
    expect(await v.page.locator('.de-present-n').innerText()).toMatch(/^1\s*\/\s*5$/)
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-present').waitFor({ state: 'detached' })
  })

  test('presenting stays full screen when the viewer re-renders', async () => {
    const v = await open()
    await v.pick('Present', 'From beginning')
    await v.page.waitForFunction(() => document.fullscreenElement?.classList.contains('de-present'))
    // entering full screen resizes the window (headless: screen = viewport, so shrink the viewer instead)
    await v.page.evaluate(() => {
      ;(document.querySelector('.de-scroll') as HTMLElement).style.maxWidth = '600px'
    })
    await v.page.waitForTimeout(300)
    await v.page.locator('.de-present').click()
    await v.page.waitForTimeout(500)
    expect(await v.page.evaluate(() => document.fullscreenElement?.className)).toBe('de-present')
    expect(await v.page.locator('.de-present-n').innerText()).toMatch(/^2\s*\//)
  })

  describe('F5 and Shift+F5', () => {
    /** slide 3 current, and a record of whether the page's F5 was taken from the browser */
    const atSlide3 = async () => {
      const v = await open()
      await v.page.evaluate(() => {
        ;(window as any).f5 = []
        window.addEventListener('keydown', (e) => e.key === 'F5' && (window as any).f5.push(e.defaultPrevented))
      })
      await v.page.locator('.de-thumb').nth(2).click()
      await v.page.waitForFunction(() => document.querySelector('.de-bar')?.textContent?.includes('Slide 3 of 5'))
      return v
    }
    /** presses `key`, and tells the slide the show starts at; the show is closed again */
    const startsAt = async (v: Viewer, key: string) => {
      await v.page.keyboard.press(key)
      await v.page.locator('.de-present').waitFor({ timeout: 5000 })
      const n = (await v.page.locator('.de-present-n').innerText()).replace(/\s/g, '')
      await v.page.keyboard.press('Escape')
      await v.page.locator('.de-present').waitFor({ state: 'detached' })
      return n
    }
    const taken = (v: Viewer) => v.page.evaluate(() => (window as any).f5)

    test('F5 starts at the first slide, also again after a show', async () => {
      const v = await atSlide3()
      expect(await startsAt(v, 'F5')).toBe('1/5')
      expect(await startsAt(v, 'F5')).toBe('1/5')
      expect(await taken(v)).toEqual([true, true])
    })

    test('Shift+F5 starts at the current slide', async () => {
      const v = await atSlide3()
      expect(await startsAt(v, 'Shift+F5')).toBe('3/5')
    })

    test('F5 while typing in a text box starts the show and keeps the text', async () => {
      const v = await atSlide3()
      await v.page.locator('.de-slide-frame[data-slide="3"]').getByText('A free text box').first().click()
      await v.page.locator('.de-txt-edit').waitFor()
      await v.page.keyboard.press('ControlOrMeta+a')
      await v.page.keyboard.type('Typed before the show')
      expect(await startsAt(v, 'F5')).toBe('1/5')
      expect(await taken(v)).toEqual([true])
      expect(await v.page.locator('.de-slide-frame[data-slide="3"]').innerText()).toContain('Typed before the show')
      expect(JSON.stringify((await (await saved(v)).slide(2)).els)).toContain('Typed before the show')
      expect(v.errors).toEqual([])
    })

    test('F5 with a toolbar button focused starts the show', async () => {
      const v = await atSlide3()
      await v.btn('Slide background').focus()
      expect(await startsAt(v, 'F5')).toBe('1/5')
      expect(await taken(v)).toEqual([true])
    })

    test('Ctrl+F5 is left to the browser, and F5 in a dialog starts no show over it', async () => {
      const v = await atSlide3()
      // (sent as an event: the real Ctrl+F5 would reload the page of the test)
      const left = await v.page.evaluate(() => {
        const e = new KeyboardEvent('keydown', { key: 'F5', ctrlKey: true, bubbles: true, cancelable: true })
        document.querySelector('.de-scroll')!.dispatchEvent(e)
        return !e.defaultPrevented
      })
      expect(left).toBe(true)
      expect(await v.page.locator('.de-present').count()).toBe(0)
      await v.menu('Document details')
      await v.page.getByRole('dialog').waitFor()
      await v.page.keyboard.press('F5')
      await v.page.waitForTimeout(300)
      expect(await v.page.locator('.de-present').count()).toBe(0)
      expect(await v.page.getByRole('dialog').count()).toBe(1)
      // (Ctrl+F5 left alone, F5 in the dialog taken from the browser: no reload over unsaved work)
      expect(await taken(v)).toEqual([false, true])
    })
  })
})

describe('pptx thumbnails', () => {
  test('a long deck: the thumbnail panel renders the slides it is scrolled to', async () => {
    const v = await viewer({ src: 'samples/large-deck.pptx' })
    const panel = v.page.locator('.de-thumbs')
    await panel.waitFor()
    const num = (n: number) => v.page.locator('.de-thumb-n', { hasText: new RegExp(`^${n}$`) })
    await num(1).waitFor()
    // the panel is mounted after the first render (it needs the root width): scrolling it must still move the window
    await panel.evaluate((el) => {
      el.scrollTop = el.scrollHeight
    })
    await num(305).waitFor({ timeout: 10_000 })
    expect(await num(1).count()).toBe(0)
    await panel.evaluate((el) => {
      el.scrollTop = el.scrollHeight / 2
    })
    await num(153).waitFor({ timeout: 10_000 })
    expect(v.errors).toEqual([])
  })
})

describe('pptx "Number slides from"', () => {
  test('the thumbnails, the outline and the status line count from the first number', async () => {
    const z = unzipSync(readFileSync('playground/public/samples/sample.pptx'))
    z['ppt/presentation.xml'] = strToU8(strFromU8(z['ppt/presentation.xml']).replace('<p:presentation ', '<p:presentation firstSlideNum="5" '))
    const deck = Buffer.from(zipSync(z))
    const v = await viewer({ src: 'gen/deck.pptx' }, { setup: (x) => x.ctx.route('**/gen/deck.pptx', (r) => r.fulfill({ body: deck, contentType: 'application/octet-stream' })) })
    const numbers = v.page.locator('.de-thumb-n')
    await numbers.first().waitFor()
    const shown = await numbers.allInnerTexts()
    expect(shown.slice(0, 2)).toEqual(['5', '6'])
    expect(await v.status()).toContain(`Slide 5 of ${4 + shown.length}`)
    await v.page.locator('.de-scroll').press('End')
    await v.page.waitForFunction((n) => document.querySelector('.de-bar')?.textContent?.includes(`Slide ${n} of ${n}`), 4 + shown.length)
    expect(v.errors).toEqual([])
  })
})

describe('pptx keyboard focus', () => {
  test('the slides have the focus on load; Ctrl/⌘+A selects the slides, not the viewer', async () => {
    const v = await viewer({ src: 'samples/sample.pptx' })
    expect(await v.page.evaluate(() => document.activeElement?.className)).toBe('de-scroll')
    await v.page.keyboard.press('ControlOrMeta+a')
    const text = await v.page.evaluate(() => getSelection()!.toString())
    expect(text).toContain('office-engine')
    expect(text).not.toContain('Slide 1 of')
    expect(v.errors).toEqual([])
  })
})

describe('the slide show', () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const jump = (action: string, id = '') => `<a:hlinkClick r:id="${id}" action="${action}"/>`
  const show = (to: string) => jump(`ppaction://hlinkshowjump?jump=${to}`)
  const toSlide4 = jump('ppaction://hlinksldjump', 'rId90')
  const emu = (px: number) => px * 9525
  /** a shape along the top of a slide, `col` places from the left, that says `label` */
  const shape = (col: number, label: string, onShape = '', onRun = '') =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${90 + col}" name="${label}">${onShape}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(col * 140)}" y="0"/><a:ext cx="${emu(130)}" cy="${emu(40)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200">${onRun}</a:rPr><a:t>${label}</a:t></a:r></a:p></p:txBody></p:sp>`
  /** the sample's five slides, with links and actions on the first; slide 3 is hidden */
  const file = (() => {
    const z = unzipSync(new Uint8Array(readFileSync('playground/public/samples/sample.pptx')))
    const edit = (path: string, from: string, to: string) => (z[path] = strToU8(strFromU8(z[path]).replace(from, to)))
    const web = (id: string, url: string) => `<Relationship Id="${id}" Type="${R}/hyperlink" Target="${url}" TargetMode="External"/>`
    edit('ppt/slides/slide3.xml', '<p:sld ', '<p:sld show="0" ')
    edit('ppt/slides/_rels/slide1.xml.rels', '</Relationships>', `<Relationship Id="rId90" Type="${R}/slide" Target="slide4.xml"/>${web('rId91', 'https://example.com/a')}${web('rId92', 'javascript:alert(1)')}</Relationships>`)
    const shapes = [shape(0, 'linked text', '', toSlide4), shape(1, 'button', toSlide4), shape(2, 'web text', '', jump('', 'rId91')), shape(3, 'web button', jump('', 'rId91')), shape(4, 'script', jump('', 'rId92')), shape(5, 'to last', show('lastslide')), shape(6, 'quit', show('endshow')), shape(7, 'onward', show('nextslide'))]
    edit('ppt/slides/slide1.xml', '</p:spTree>', shapes.join('') + '</p:spTree>')
    edit('ppt/slides/slide4.xml', '</p:spTree>', shape(0, 'back to the one before', show('lastslideviewed')) + '</p:spTree>')
    return Buffer.from(zipSync(z))
  })()

  const deck = async (params: Record<string, string | boolean> = {}, opts: Parameters<typeof viewer>[1] = {}) => {
    const v = await viewer({ src: 'gen/show.pptx', ...params }, { ...opts, setup: (v) => v.page.route('**/gen/show.pptx', (r) => r.fulfill({ body: file })) })
    await v.page.locator('.de-present-btn, .de-ebar').first().waitFor()
    return v
  }
  const start = async (v: Viewer) => {
    await v.page.keyboard.press('F5')
    await v.page.locator('.de-present .de-slide-inner').waitFor()
  }
  const running = async (params = {}, opts = {}) => {
    const v = await deck(params, opts)
    await start(v)
    return v
  }
  /** the counter of the show: slide 3 is hidden, so 4 are counted and the file's slide 4 is 3 of them */
  const n = async (v: Viewer) => (await v.page.locator('.de-present-n').innerText()).replace(/\s/g, '')
  const on = (v: Viewer, text: string) => v.page.locator('.de-present').getByText(text, { exact: true })
  const keys = async (v: Viewer, ...all: string[]) => {
    for (const k of all) await v.page.keyboard.press(k)
  }
  const ended = (v: Viewer) => v.page.locator('.de-present').waitFor({ state: 'detached', timeout: 5000 })
  const elsewhere = (v: Viewer) => v.page.locator('.de-present').click({ position: { x: 800, y: 500 } })

  for (const label of ['linked text', 'button']) {
    test(`a click on a ${label} that names a slide goes there`, async () => {
      const v = await running()
      expect(await n(v)).toBe('1/4')
      await on(v, label).click()
      expect(await n(v)).toBe('3/4')
      // and back to the one seen before
      await on(v, 'back to the one before').click()
      expect(await n(v)).toBe('1/4')
    })
  }

  test('actions: the next slide, the last slide, the end of the show; a click elsewhere goes on', async () => {
    const v = await running()
    await on(v, 'onward').click()
    expect(await n(v)).toBe('2/4')
    await keys(v, 'Home')
    await on(v, 'to last').click()
    expect(await n(v)).toBe('4/4')
    await keys(v, 'Home')
    await elsewhere(v)
    expect(await n(v)).toBe('2/4')
    await keys(v, 'Home')
    await on(v, 'quit').click()
    await ended(v)
  })

  for (const label of ['web text', 'web button']) {
    test(`a ${label} opens its address and the show stays on the slide`, async () => {
      const v = await running()
      await v.ctx.route('https://example.com/**', (r) => r.fulfill({ body: 'there' }))
      const opened = v.ctx.waitForEvent('page')
      await on(v, label).click()
      expect((await opened).url()).toBe('https://example.com/a')
      await v.page.bringToFront()
      await v.page.waitForTimeout(300)
      expect(await n(v)).toBe('1/4')
    })
  }

  test('an address the gate refuses is not opened: the click is one like any other', async () => {
    const v = await running()
    expect(await v.page.locator('.de-present [data-href^="javascript"], .de-present a[href^="javascript"]').count()).toBe(0)
    await on(v, 'script').click()
    expect(await n(v)).toBe('2/4')
    expect(v.ctx.pages().length).toBe(1)
  })

  test('a number and Enter goes to that slide, also a hidden one', async () => {
    const v = await running()
    await keys(v, '4', 'Enter')
    expect(await n(v)).toBe('3/4')
    await keys(v, '3', 'Enter')
    expect(await v.page.locator('.de-present-n').count()).toBe(0)
    await on(v, 'Table').first().waitFor().catch(() => {})
    // on from a hidden slide: the next one shown
    await keys(v, 'ArrowRight')
    expect(await n(v)).toBe('3/4')
    await keys(v, '9', '9', 'Enter')
    expect(await n(v)).toBe('4/4')
    // a number another key came after is forgotten
    await keys(v, '1', 'ArrowLeft', 'Enter')
    expect(await n(v)).toBe('4/4')
  })

  test('B and . blank the screen black, W and , white; a key or a click brings the slide back', async () => {
    const v = await running()
    const blank = v.page.locator('.de-present-blank')
    for (const [key, color] of [['b', 'rgb(0, 0, 0)'], ['.', 'rgb(0, 0, 0)'], ['w', 'rgb(255, 255, 255)'], [',', 'rgb(255, 255, 255)']]) {
      await keys(v, key)
      expect(await blank.evaluate((e) => getComputedStyle(e).backgroundColor)).toBe(color)
      await keys(v, 'ArrowRight')
      expect(await blank.count()).toBe(0)
      expect(await n(v)).toBe('1/4')
    }
    await keys(v, 'b')
    await elsewhere(v)
    expect(await blank.count()).toBe(0)
    expect(await n(v)).toBe('1/4')
  })

  test('after the last slide an end screen, and the next click or key leaves; back returns to the slide', async () => {
    const v = await running()
    const end = v.page.getByText('End of slide show, click to exit')
    await keys(v, 'End', 'ArrowRight')
    await end.waitFor({ timeout: 5000 })
    await keys(v, 'ArrowLeft')
    expect(await n(v)).toBe('4/4')
    await elsewhere(v)
    await end.waitFor({ timeout: 5000 })
    await elsewhere(v)
    await ended(v)
    await start(v)
    await keys(v, 'End', 'Space', 'Space')
    await ended(v)
  })

  test('the wheel goes on and back, a slide for each turn', async () => {
    const v = await running()
    await v.page.mouse.move(800, 500)
    for (let i = 0; i < 5; i++) await v.page.mouse.wheel(0, 100)
    expect(await n(v)).toBe('2/4')
    await v.page.waitForTimeout(400)
    await v.page.mouse.wheel(0, -100)
    await v.page.waitForFunction(() => document.querySelector('.de-present-n')?.textContent?.startsWith('1'))
  })

  test('the pointer and the controls show when the pointer moves, and hide when it rests', async () => {
    const v = await running()
    const look = () => v.page.evaluate(() => [getComputedStyle(document.querySelector('.de-present')!).cursor, getComputedStyle(document.querySelector('.de-show-ctls')!).opacity])
    await v.page.mouse.move(700, 400)
    await v.page.mouse.move(800, 500)
    await v.page.waitForTimeout(300)
    expect(await look()).toEqual(['default', '1'])
    await v.page.waitForTimeout(3300)
    expect(await look()).toEqual(['none', '0'])
    await v.page.mouse.move(810, 505)
    await v.page.getByRole('button', { name: 'Next slide' }).click()
    expect(await n(v)).toBe('2/4')
    await v.page.getByRole('button', { name: 'Previous slide' }).click()
    expect(await n(v)).toBe('1/4')
    // (Space after a click on a button goes on, it does not press the button again)
    await keys(v, 'Space')
    expect(await n(v)).toBe('2/4')
    await v.page.getByRole('button', { name: 'End show' }).focus()
    await keys(v, 'Enter')
    await ended(v)
  })

  for (const editable of [false, true]) {
    test(`after the show the ${editable ? 'editor' : 'viewer'} is on the slide last shown and takes the keys`, async () => {
      const v = await running({ editable })
      await keys(v, '4', 'Enter', 'Escape')
      await ended(v)
      const at = (i: number) => v.page.waitForFunction((t) => document.querySelector('.de-bar')?.textContent?.includes(t), `Slide ${i} of 5`, { timeout: 5000 })
      await at(4)
      await keys(v, 'PageDown')
      await at(5)
      await keys(v, 'Shift+F5')
      expect(await n(v)).toBe('4/4')
    })
  }

  test('by touch: taps go on and, on the left, back; swipes; the controls and the way out', async () => {
    const v = await deck({}, { touch: true, viewport: { width: 390, height: 844 } })
    const present = v.page.locator('.de-present-btn')
    await present.tap()
    await v.page.locator('.de-present .de-slide-inner').waitFor()
    // (the current slide of a tall window may not be the first: see the start from there)
    const counter = async () => Number((await n(v)).split('/')[0])
    const tap = (x: number) => v.page.touchscreen.tap(x, 200)
    const cdp = await v.ctx.newCDPSession(v.page)
    const swipe = async (from: number, to: number) => {
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: from, y: 300 }] })
      for (let k = 1; k <= 5; k++) await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: from + ((to - from) * k) / 5, y: 300 }] })
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] })
      await v.page.waitForTimeout(100)
    }
    const first = await counter()
    await tap(300)
    expect(await counter()).toBe(first + 1)
    await v.page.waitForTimeout(400)
    await tap(50)
    expect(await counter()).toBe(first)
    await swipe(300, 80)
    expect(await counter()).toBe(first + 1)
    await swipe(80, 300)
    expect(await counter()).toBe(first)
    for (const name of ['Previous slide', 'Next slide', 'End show']) {
      const box = (await v.page.getByRole('button', { name }).boundingBox())!
      expect(Math.min(box.width, box.height)).toBeGreaterThanOrEqual(44)
    }
    await v.page.getByRole('button', { name: 'Next slide' }).tap()
    expect(await counter()).toBe(first + 1)
    await v.page.getByRole('button', { name: 'Previous slide' }).tap()
    expect(await counter()).toBe(first)
    await v.page.getByRole('button', { name: 'End show' }).tap()
    await ended(v)
  })
})

describe('the slide show: hot spots that draw nothing, and the keyboard', () => {
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const emu = (px: number) => px * 9525
  const click = (to: string) => `<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=${to}"/>`
  const xfrm = (w: number, h: number) => `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`
  /** a shape over the whole slide with no fill, line or text */
  const spot = (onShape = '') => `<p:sp><p:nvSpPr><p:cNvPr id="90" name="spot">${onShape}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(1280, 720)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr></p:sp>`
  const link = `<p:sp><p:nvSpPr><p:cNvPr id="91" name="link"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(200, 40)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"><a:hlinkClick r:id="rId91"/></a:rPr><a:t>web text</a:t></a:r></a:p></p:txBody></p:sp>`
  /** slide 1: a link under a hot spot (to the next slide); slide 2: a hot spot whose action is its group's (to the last) */
  const file = (() => {
    const z = unzipSync(new Uint8Array(readFileSync('playground/public/samples/sample.pptx')))
    const edit = (path: string, from: string, to: string) => (z[path] = strToU8(strFromU8(z[path]).replace(from, to)))
    edit('ppt/slides/_rels/slide1.xml.rels', '</Relationships>', `<Relationship Id="rId91" Type="${R}/hyperlink" Target="https://example.com/a" TargetMode="External"/></Relationships>`)
    edit('ppt/slides/slide1.xml', '</p:spTree>', link + spot(click('nextslide')) + '</p:spTree>')
    const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="92" name="G">${click('lastslide')}</p:cNvPr><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${spot()}</p:grpSp>`
    edit('ppt/slides/slide2.xml', '</p:spTree>', group + '</p:spTree>')
    return Buffer.from(zipSync(z))
  })()

  const deck = async (params: Record<string, boolean> = {}) => {
    const v = await viewer({ src: 'gen/spots.pptx', ...params }, { setup: (v) => v.page.route('**/gen/spots.pptx', (r) => r.fulfill({ body: file })) })
    await v.page.locator('.de-present-btn, .de-ebar').first().waitFor()
    return v
  }
  const running = async () => {
    const v = await deck()
    await v.page.keyboard.press('F5')
    await v.page.locator('.de-present .de-slide-inner').waitFor()
    return v
  }
  const n = async (v: Viewer) => (await v.page.locator('.de-present-n').innerText()).replace(/\s/g, '')
  const keys = async (v: Viewer, ...all: string[]) => {
    for (const k of all) await v.page.keyboard.press(k)
  }
  const elsewhere = (v: Viewer) => v.page.locator('.de-present').click({ position: { x: 800, y: 500 } })
  /** a click where the text is, whatever lies over it */
  const clickAt = async (v: Viewer, at: Locator) => {
    const b = (await at.boundingBox())!
    await v.page.mouse.click(b.x + b.width / 2, b.y + b.height / 2)
  }

  test('in the editor the text under a hot spot is edited by a click', async () => {
    const v = await deck({ editable: true })
    await clickAt(v, slide1(v).getByText('office-engine').first())
    await v.page.locator('.de-txt-edit').waitFor({ timeout: 5000 })
    expect(await v.page.locator('.de-txt-edit').innerText()).toContain('office-engine')
  })

  test('in the view a link under a hot spot is followed', async () => {
    const v = await deck()
    await v.ctx.route('https://example.com/**', (r) => r.fulfill({ body: 'there' }))
    const opened = v.ctx.waitForEvent('page', { timeout: 5000 })
    await clickAt(v, slide1(v).getByText('web text'))
    expect((await opened).url()).toBe('https://example.com/a')
  })

  test('in the show a hot spot takes the click, also one that has its action from its group', async () => {
    const v = await running()
    // over the link: the hot spot lies above it
    await clickAt(v, v.page.locator('.de-present').getByText('web text'))
    expect(await n(v)).toBe('2/5')
    expect(v.ctx.pages().length).toBe(1)
    await elsewhere(v)
    expect(await n(v)).toBe('5/5')
  })

  test('a number typed is forgotten by a move that is not a key', async () => {
    const v = await running()
    const moves: [string, () => Promise<unknown>][] = [
      ['a right click', () => v.page.locator('.de-present').click({ button: 'right', position: { x: 800, y: 500 } })],
      ['the wheel', async () => (await v.page.mouse.move(800, 500), v.page.mouse.wheel(0, -100))],
      ['a button', async () => (await v.page.mouse.move(700, 500), await v.page.mouse.move(800, 500), v.page.getByRole('button', { name: 'Previous slide' }).click())],
    ]
    for (const [what, move] of moves) {
      await keys(v, 'End', '1')
      await move()
      await v.page.waitForFunction(() => document.querySelector('.de-present-n')?.textContent?.startsWith('4'))
      await keys(v, 'Enter')
      expect([what, await n(v)]).toEqual([what, '5/5'])
    }
    await keys(v, '3', 'Enter', '1')
    await elsewhere(v)
    await keys(v, 'Enter')
    expect(await n(v)).toBe('5/5')
  })

  test('on the end screen keys the show does not use do nothing and stay the browser\'s', async () => {
    const v = await running()
    await v.page.evaluate(() => {
      ;(window as any).taken = []
      window.addEventListener('keydown', (e) => e.defaultPrevented && (window as any).taken.push(e.key))
    })
    await keys(v, 'End', 'ArrowRight')
    await v.page.evaluate(() => ((window as any).taken = []))
    await keys(v, 'CapsLock', 'F11', 'F12', 'ScrollLock', 'ContextMenu', 'MediaPlayPause')
    // (the menu the menu key asks for comes with no mouse button)
    await v.page.locator('.de-present').dispatchEvent('contextmenu', { button: 0 })
    await v.page.getByText('End of slide show, click to exit').waitFor({ timeout: 2000 })
    expect(await v.page.evaluate(() => (window as any).taken)).toEqual([])
    await keys(v, 'x')
    await v.page.locator('.de-present').waitFor({ state: 'detached', timeout: 5000 })
  })

  test('the show keeps the keyboard when the link that had it leaves with its slide', async () => {
    const v = await running()
    await v.page.locator('.de-present a').focus()
    await keys(v, 'ArrowRight', 'ArrowRight')
    expect(await n(v)).toBe('3/5')
  })

  test('after a link the next loss of full screen passes, however late; a later one ends the show', async () => {
    const v = await running()
    await v.page.waitForFunction(() => !!document.fullscreenElement)
    // (headless Chromium stays full screen when a tab opens: left by hand, as late as a user back from the tab)
    await v.page.evaluate(() => {
      window.open = () => null
      const a = document.querySelector<HTMLElement>('.de-present a')!
      a.addEventListener('click', (e) => e.preventDefault())
      a.click()
    })
    await v.page.waitForTimeout(1500)
    await v.page.evaluate(() => document.exitFullscreen())
    await v.page.waitForTimeout(300)
    expect(await v.page.locator('.de-present').count()).toBe(1)
    // a click on the slide, and the next leaving is the user's
    await elsewhere(v)
    await v.page.waitForFunction(() => !!document.fullscreenElement)
    await v.page.evaluate(() => document.exitFullscreen())
    await v.page.locator('.de-present').waitFor({ state: 'detached', timeout: 5000 })
  })
})
