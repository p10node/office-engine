/** The prompts and frames of empty placeholders are seen on a dark background: they are in the color of the text (#1743) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const SLIDE = 'ppt/slides/slide1.xml'
const fill = (c: string) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`
const holder = (id: number, ph: string, color?: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="P${id}"/><p:cNvSpPr/><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle>${color ? `<a:lvl1pPr><a:defRPr>${fill(color)}</a:defRPr></a:lvl1pPr>` : ''}</a:lstStyle><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`
/** a drawn shape with nothing to be seen: it has a frame while editing, and no prompt */
const bare = `<p:sp><p:nvSpPr><p:cNvPr id="4" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="95250" y="95250"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></p:style><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`

const file = (back: string, title?: string, text?: string) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z[SLIDE])
  z[SLIDE] = strToU8(`${xml.slice(0, xml.indexOf('<p:cSld'))}<p:cSld><p:bg><p:bgPr>${fill(back)}<a:effectLst/></p:bgPr></p:bg><p:spTree>${xml.slice(xml.indexOf('<p:nvGrpSpPr'), xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${holder(2, 'type="title"', title)}${holder(3, 'idx="1"', text)}${bare}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  return zipSync(z)
}
const open = (bytes: Uint8Array) =>
  viewer({ src: 'gen/prompts.pptx', name: 'prompts.pptx', editable: true }, { setup: async (v) => void (await v.page.route('**/gen/prompts.pptx', (r) => r.fulfill({ body: Buffer.from(bytes) }))) })
/** of each empty box of the slide: the prompt's color and the frame's (its strength apart) */
async function colors(v: Viewer) {
  await v.page.locator('.de-slide-editable [data-sid="2"] .de-txt').first().waitFor()
  return v.page.locator('.de-slide-editable .de-el > .de-txt:empty').evaluateAll((els) => {
    const c = document.createElement('canvas').getContext('2d', { willReadFrequently: true })!
    const of = (css: string) => {
      c.clearRect(0, 0, 1, 1)
      c.fillStyle = css
      c.fillRect(0, 0, 1, 1)
      return [...c.getImageData(0, 0, 1, 1).data]
    }
    return els.map((e) => ({ hint: of(getComputedStyle(e, '::after').color), frame: of(getComputedStyle(e).outlineColor), prompt: e.getAttribute('data-placeholder') }))
  })
}
const light = ([r, g, b]: number[]) => (r + g + b) / 3

test('white text on a dark slide: prompt and frame are light; dark text on a light one: dark; each box by its own text', async () => {
  const dark = await colors(await open(file('1F5064', 'FFFFFF', 'FFFFFF')))
  for (const x of dark.slice(0, 2)) {
    expect(light(x.hint)).toBeGreaterThan(195)
    expect(light(x.frame)).toBeGreaterThan(250)
    expect(x.frame[3]).toBeGreaterThan(120)
  }
  const mixed = await colors(await open(file('FFFFFF', undefined, 'C00000')))
  expect(light(mixed[0].hint)).toBeLessThan(70)
  expect(light(mixed[0].frame)).toBeLessThan(10)
  expect(mixed[1].hint[0] - mixed[1].hint[1]).toBeGreaterThan(80)
  // a drawn shape has no prompt; its frame does not go by its white text, which could not be seen here
  expect(mixed[2].prompt).toBeNull()
  expect(light(mixed[2].frame)).toBeLessThan(10)
})

test('the colors of a theme for them still count', async () => {
  const v = await open(file('1F5064', 'FFFFFF', 'FFFFFF'))
  await v.page.evaluate(() => window.__setProps({ theme: { tokens: { phHint: '#ff0000', phOutline: '#00ff00' } } }))
  await v.page.waitForFunction(() => getComputedStyle(document.querySelector('.de-slide-editable .de-el > .de-txt:empty')!).outlineColor === 'rgb(0, 255, 0)')
  const [title] = await colors(v)
  expect([title.hint, title.frame]).toEqual([[255, 0, 0, 255], [0, 255, 0, 255]])
  expect(v.errors).toEqual([])
})
