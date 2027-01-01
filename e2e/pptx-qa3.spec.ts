/** QA round 3, presentations: undo of text typed in a shape, the state of Undo / Redo, typing and the slide list */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const slide1 = (v: Viewer) => v.page.locator('.de-slide-frame').first()
const btn = (v: Viewer, name: RegExp) => v.page.locator('.de-ebar').getByRole('button', { name }).first()
const savedText = async (v: Viewer, i = 0) => JSON.stringify(((await (await openFile((await v.save()).bytes)).engine.call('pptx.slide', [i])) as any).els)

describe('QA 3: undo in a presentation', () => {
  test('text typed in a shape is taken back by Ctrl+Z after leaving it, and brought back by Redo; the buttons say what they can do', async () => {
    const v = await open()
    expect(await btn(v, /^Undo/).isDisabled()).toBe(true)
    expect(await btn(v, /^Redo/).isDisabled()).toBe(true)
    await slide1(v).getByText('office-engine').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('Quarterly deck')
    await v.page.keyboard.press('Escape')
    await v.page.waitForFunction(() => !(document.querySelector('.de-ebar button[title^="Undo"]') as HTMLButtonElement | null)?.disabled)
    expect(await btn(v, /^Redo/).isDisabled()).toBe(true)
    expect(await slide1(v).innerText()).toContain('Quarterly deck')
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame')?.textContent?.includes('Quarterly deck'))
    expect(await slide1(v).innerText()).toContain('office-engine')
    expect(await savedText(v)).not.toContain('Quarterly deck')
    await v.page.waitForFunction(() => !(document.querySelector('.de-ebar button[title^="Redo"]') as HTMLButtonElement | null)?.disabled)
    expect(await btn(v, /^Undo/).isDisabled()).toBe(true)
    await btn(v, /^Redo/).click()
    await v.page.waitForFunction(() => !!document.querySelector('.de-slide-frame')?.textContent?.includes('Quarterly deck'))
    expect(await savedText(v)).toContain('Quarterly deck')
    expect(await btn(v, /^Redo/).isDisabled()).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('text being typed is kept when another slide is picked in the list; the keys after go to the slides, not into the text', async () => {
    const v = await open()
    await slide1(v).getByText('office-engine').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('Kept title')
    await v.page.locator('.de-thumb').nth(3).click()
    await v.page.waitForTimeout(300)
    await v.page.keyboard.type('zzz')
    await v.page.waitForTimeout(600)
    const first = await savedText(v)
    expect(first).toContain('Kept title')
    expect(first).not.toContain('zzz')
    for (let i = 1; i < 5; i++) expect(await savedText(v, i)).not.toContain('zzz')
    expect(v.errors).toEqual([])
  })
})

const emu = (px: number) => Math.round(px * 9525)
/** the sample with one text box of its own on its first slide */
function deck(body: string, ph = '', fill = '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'): Buffer {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const shape =
    `<p:sp><p:nvSpPr><p:cNvPr id="900" name="Look"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(40)}" y="${emu(300)}"/><a:ext cx="${emu(600)}" cy="${emu(300)}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr><p:txBody><a:bodyPr/>${body}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shape + '</p:spTree>'))
  return Buffer.from(zipSync(z))
}
const openDeck = async (file: Buffer) => {
  const v = await viewer({ src: 'gen/look.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/look.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const item = (t: string) => `<a:p><a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${t}</a:t></a:r></a:p>`
const NUMBERED = `<a:lstStyle/>${item('Alpha')}${item('Beta')}${item('Gamma')}`
/** an empty content placeholder whose list style gives a bullet and a smaller size at the second level */
const EMPTY =
  '<a:lstStyle><a:lvl1pPr marL="342900" indent="-342900"><a:buChar char="•"/><a:defRPr sz="3200"/></a:lvl1pPr>' +
  '<a:lvl2pPr marL="742950" indent="-285750"><a:buChar char="–"/><a:defRPr sz="2800"/></a:lvl2pPr></a:lstStyle><a:p><a:endParaRPr lang="en-US"/></a:p>'
const emptyDeck = () => deck(EMPTY, '<p:ph type="body" idx="1"/>')

/** clicks before character `o` of the text `word` in the box being edited (End and Home scroll the page on a Mac) */
const clickAt = async (v: Viewer, word: string, o: number) => {
  const at = await v.page.evaluate(
    ([word, o]) => {
      const span = [...document.querySelectorAll('.de-txt-edit [data-o]')].find((s) => s.textContent === word)!
      const r = document.createRange()
      r.setStart(span.firstChild!, o as number)
      const box = r.getBoundingClientRect()
      return { x: box.left, y: box.top + box.height / 2 }
    },
    [word, o] as const,
  )
  await v.page.mouse.click(at.x, at.y)
}

/** what each paragraph of the box shows: its bullet, its text, the size of the text and where the bullet and text are */
const looks = (v: Viewer) =>
  v.page.evaluate(() => {
    const box = document.querySelector('.de-slide-frame [data-top="900"]')!
    const left = box.getBoundingClientRect().left
    return [...box.querySelectorAll('.de-txt > div')].map((p) => {
      const bullet = p.querySelector('.de-bul')
      const text = [...p.querySelectorAll('[data-r], [data-o]')]
      return {
        // (a box being edited says its mark on the paragraph, see `EditPara`)
        bullet: bullet?.textContent ?? p.getAttribute('data-bul') ?? '',
        text: text.map((c) => c.textContent).join(''),
        size: text[0] ? getComputedStyle(text[0]).fontSize : '',
        x: text[0] ? Math.round(text[0].getBoundingClientRect().left - left) : 0,
      }
    })
  })
const waitLooks = (v: Viewer, want: string[]) =>
  v.page.waitForFunction(
    (want) => {
      const ps = [...document.querySelectorAll('.de-slide-frame [data-top="900"] .de-txt-edit > div')]
      return JSON.stringify(ps.map((p) => [p.getAttribute('data-bul') ?? '', getComputedStyle(p.querySelector('[data-o]')!).fontSize].join(' '))) === want
    },
    JSON.stringify(want),
    { timeout: 10_000 },
  )
/** the box as the slide shows it once it is left and the last of its text is written */
const left = async (v: Viewer, texts: string[]) => {
  await v.page.keyboard.press('Escape')
  await v.page.waitForFunction(
    (want) => !document.querySelector('.de-txt-edit') && JSON.stringify([...document.querySelectorAll('.de-slide-frame [data-top="900"] .de-txt > div')].map((p) => [...p.children].filter((c) => !c.matches('.de-bul')).map((c) => c.textContent).join(''))) === want,
    JSON.stringify(texts),
  )
  return looks(v)
}

describe('text being typed on a slide looks as the slide shows it', () => {
  test('a numbered list is numbered again as an item is added or split (#222)', async () => {
    const v = await openDeck(deck(NUMBERED))
    await slide1(v).getByText('Alpha').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await clickAt(v, 'Alpha', 5)
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('New item')
    // at once, not only when the text has been written and read back
    expect((await looks(v)).map((p) => p.bullet)).toEqual(['1.', '2.', '3.', '4.'])
    // and in the middle of "Beta"
    await clickAt(v, 'Beta', 2)
    await v.page.keyboard.press('Enter')
    await waitLooks(v, ['1. 24px', '2. 24px', '3. 24px', '4. 24px', '5. 24px'])
    const typing = await looks(v)
    const texts = ['Alpha', 'New item', 'Be', 'ta', 'Gamma']
    expect(typing.map((p) => p.text)).toEqual(texts)
    expect(await left(v, texts)).toEqual(typing)
    expect(v.errors).toEqual([])
  })

  test('typed into an empty content placeholder: the bullet and size of each level, the caret and selection kept (#223)', async () => {
    const v = await openDeck(emptyDeck())
    await v.page.locator('.de-slide-frame [data-top="900"]').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.type('First')
    await waitLooks(v, ['• 42.6667px'])
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.type('Second')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('Sub')
    await v.page.keyboard.press('Shift+ArrowLeft')
    await v.page.keyboard.press('Shift+ArrowLeft')
    await waitLooks(v, ['• 42.6667px', '• 42.6667px', '– 37.3333px'])
    expect(await v.page.evaluate(() => getSelection()!.toString())).toBe('ub')
    await v.page.keyboard.type('ite')
    await waitLooks(v, ['• 42.6667px', '• 42.6667px', '– 37.3333px'])
    const typing = await looks(v)
    const texts = ['First', 'Second', 'Site']
    expect(typing.map((p) => p.text)).toEqual(texts)
    expect(await left(v, texts)).toEqual(typing)
    expect(v.errors).toEqual([])
  })

  test('a word being composed when the slide is read again is not broken', async () => {
    const v = await openDeck(emptyDeck())
    await v.page.locator('.de-slide-frame [data-top="900"]').click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.type('First ')
    // the composition is open before the text is written
    const cdp = await v.ctx.newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: 'd', selectionStart: 1, selectionEnd: 1 })
    // written and read again: the thumbnail shows it
    await v.page.waitForFunction(() => document.querySelector('.de-thumb')?.textContent?.includes('First'))
    await cdp.send('Input.imeSetComposition', { text: 'đ', selectionStart: 1, selectionEnd: 1 })
    await cdp.send('Input.insertText', { text: 'đ' })
    await v.page.keyboard.type('i')
    await waitLooks(v, ['• 42.6667px'])
    expect((await looks(v)).map((p) => p.text)).toEqual(['First đi'])
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => !document.querySelector('.de-txt-edit')?.textContent?.includes('đ'))
    await v.page.keyboard.press('ControlOrMeta+Shift+z')
    await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent?.includes('First đi'))
    await left(v, ['First đi'])
    expect(await savedText(v)).toContain('First đi')
    expect(v.errors).toEqual([])
  })

  /** a box whose second level has `second` as its list style, with these paragraphs; the caret at the end of `word` */
  const levels = async (second: string, paras: string[], word: string) => {
    const level = (n: number, bu: string, sz: number) => `<a:lvl${n}pPr marL="${n * 342900}" indent="-342900">${bu}<a:defRPr sz="${sz}"/></a:lvl${n}pPr>`
    const style = level(1, '<a:buChar char="•"/>', 3200) + level(2, second, 1800)
    const body = paras.map((p) => `<a:p>${p}</a:p>`).join('')
    const v = await openDeck(deck(`<a:lstStyle>${style}</a:lstStyle>${body}`))
    await slide1(v).getByText(word).click()
    await v.page.locator('.de-txt-edit').waitFor()
    await clickAt(v, word, word.length)
    return v
  }
  /** waits for the slide as written (its thumbnail) to show the paragraph ending in `text` with this size and bullet */
  const written = (v: Viewer, text: string, size: string, bullet: boolean) =>
    v.page.waitForFunction(
      ([text, size, bullet]) =>
        [...document.querySelector('.de-thumb [data-top="900"]')!.querySelectorAll('.de-txt > div')].some((p) => {
          const last = [...p.querySelectorAll('[data-r]')].at(-1)!
          return last.textContent === text && getComputedStyle(last).fontSize === size && !!p.querySelector('.de-bul') === bullet
        }),
      [text, size, bullet] as const,
    )
  const run = (t: string, sz = '') => `<a:r><a:rPr lang="en-US"${sz}/><a:t>${t}</a:t></a:r>`

  test('two runs that look alike at one level stay two, each with its own size', async () => {
    const v = await levels('<a:buChar char="–"/>', [run('Note: ', ' sz="1800"') + run('details')], 'details')
    await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home')
    await v.page.keyboard.press('Tab')
    await written(v, 'details', '24px', true)
    await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
    await v.page.keyboard.type('.')
    await written(v, 'details.', '24px', true)
    await v.page.keyboard.press('Shift+Tab')
    await written(v, 'details.', '42.6667px', true)
    expect(await savedText(v)).toContain('"text":"details.","sz":32')
    expect(v.errors).toEqual([])
  })

  test('at a level with no bullet, Shift+Tab goes back and Tab types no tab', async () => {
    const v = await levels('<a:buNone/>', [run('one'), run('two')], 'two')
    await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home')
    await v.page.keyboard.press('Tab')
    await written(v, 'two', '24px', false)
    await v.page.keyboard.press('Shift+Tab')
    await written(v, 'two', '42.6667px', true)
    await v.page.keyboard.press('Tab')
    await written(v, 'two', '24px', false)
    const saved = await savedText(v)
    expect(saved).toContain('"text":"two"')
    expect(saved).not.toContain('two\\t')
    expect(v.errors).toEqual([])
  })

  test('the size box says the size drawn once the text is read back at another level', async () => {
    const v = await levels('<a:buChar char="–"/>', [run('one')], 'one')
    const box = (size: string) => v.page.waitForFunction((s) => document.querySelector<HTMLInputElement>('.de-ebar .de-size-input')?.value === s, size)
    await box('32')
    await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home')
    await v.page.keyboard.press('Tab')
    await box('18')
    await v.page.keyboard.press('Shift+Tab')
    await box('32')
    expect(v.errors).toEqual([])
  })
})

describe('what an empty shape says while editing (#224)', () => {
  /** the prompt of each empty box of the slide, and whether it is framed */
  const prompts = (v: Viewer) =>
    v.page.evaluate(() =>
      [...document.querySelectorAll('.de-slide-frame .de-el > .de-txt:empty')].map((e) => {
        const said = getComputedStyle(e, '::after').content
        return `${said === 'none' ? '' : said.replaceAll('"', '')}|${getComputedStyle(e).outlineStyle}`
      }),
    )

  test('a placeholder says what it is for; a shape drawn by hand says nothing', async () => {
    const empty = '<a:p><a:endParaRPr lang="en-US"/></a:p>'
    for (const [ph, want, fill = ''] of [
      ['<p:ph type="title"/>', 'Click to add title|dashed'],
      ['<p:ph type="ctrTitle"/>', 'Click to add title|dashed'],
      ['<p:ph type="subTitle" idx="1"/>', 'Click to add subtitle|dashed'],
      ['<p:ph type="body" idx="1"/>', 'Click to add text|dashed'],
      // (no fill and no line: only its frame shows where it is)
      ['', '|dashed'],
      ['', '|dashed', '<a:noFill/><a:ln><a:noFill/></a:ln>'],
    ] as const) {
      const v = await openDeck(deck(empty, ph, fill))
      expect(await prompts(v)).toContain(want)
      expect(v.errors).toEqual([])
    }
  })

  test('a filled shape has neither prompt nor frame, and is typed in all the same', async () => {
    const v = await openDeck(deck('<a:p><a:endParaRPr lang="en-US"/></a:p>', '', '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>'))
    expect(await prompts(v)).toContain('|none')
    await v.page.locator('.de-slide-frame [data-top="900"]').dblclick()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.type('Step 1')
    await v.page.keyboard.press('Escape')
    expect(await savedText(v)).toContain('Step 1')
    expect(v.errors).toEqual([])
  })
})
