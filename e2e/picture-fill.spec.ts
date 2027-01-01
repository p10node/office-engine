/** A slide's picture background on screen: the theme's own picture, its insets, the size of its tiles (#439). */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { png } from '../src/core/pptx/shadow'
import { useBrowser, viewer } from './harness'

useBrowser()

const rel = (id: string, target: string) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`
const blip = '<a:blip r:embed="rIdFill"/>'

/** the sample deck with a picture of 40 × 20 px, `bg` as its first slide's background */
async function open(bg: string, more?: (z: Record<string, Uint8Array>) => void) {
  const z = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
  const edit = (path: string, from: string | RegExp, to: string) => (z[path] = strToU8(strFromU8(z[path]).replace(from, to)))
  z['ppt/media/p.png'] = (await png(40, 20, new Uint8Array(40 * 20 * 4).fill(200))) as Uint8Array<ArrayBuffer>
  edit('ppt/slides/_rels/slide1.xml.rels', '</Relationships>', `${rel('rIdFill', '../media/p.png')}</Relationships>`)
  edit('ppt/slides/slide1.xml', /<p:bg>[\s\S]*?<\/p:bg>/, '')
  edit('ppt/slides/slide1.xml', /<p:cSld[^>]*>/, `$&${bg}`)
  more?.(z)
  const file = Buffer.from(zipSync(z as Record<string, Uint8Array<ArrayBuffer>>))
  const v = await viewer({ src: 'gen/fill.pptx' }, { setup: (v) => v.page.route('**/gen/fill.pptx', (r) => r.fulfill({ body: file })) })
  await v.ready('pptx')
  const slide = v.page.locator('.de-slide-inner').first()
  const style = () =>
    slide.evaluate((el) => {
      const s = getComputedStyle(el)
      return { image: s.backgroundImage.startsWith('url("blob:'), size: s.backgroundSize, at: s.backgroundPosition, slide: [(el as HTMLElement).clientWidth, (el as HTMLElement).clientHeight] }
    })
  return { v, style }
}

const own = (fill: string) => `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`

test('insets keep the picture’s proportions, a tile has its scale', async () => {
  const stretched = await open(own(`<a:blipFill>${blip}<a:stretch><a:fillRect t="-25000" b="-25000"/></a:stretch></a:blipFill>`))
  await stretched.v.page.waitForFunction(() => getComputedStyle(document.querySelector('.de-slide-inner')!).backgroundImage.startsWith('url("blob:'))
  // as wide as the slide and half as high again, a quarter of the slide's height over its top and under its foot
  const { size, at, slide } = await stretched.style()
  const px = (s: string) => s.split(' ').map((v) => Number.parseFloat(v))
  px(size).forEach((v, i) => expect(Math.abs(v - slide[i] * [1, 1.5][i])).toBeLessThan(1))
  px(at).forEach((v, i) => expect(Math.abs(v - slide[i] * [0, -0.25][i])).toBeLessThan(1))
  const tiled = await open(own(`<a:blipFill>${blip}<a:tile tx="0" ty="0" sx="50000" sy="50000" algn="ctr"/></a:blipFill>`))
  await tiled.v.page.waitForFunction(() => /^url\("blob:/.test(getComputedStyle(document.querySelector('.de-slide-inner')!).backgroundImage))
  // (half of 40 × 20 px, which are points as tiles: the picture says no resolution, and PowerPoint takes 72 dpi then)
  const [w, h] = px((await tiled.style()).size)
  expect(w).toBeCloseTo(80 / 3, 2)
  expect(h).toBeCloseTo(40 / 3, 2)
  expect((await tiled.style()).at).toBe('50% 50%')
  expect(tiled.v.errors).toEqual([])
})

test('a background picture of the theme is shown', async () => {
  const d = await open('<p:bg><p:bgRef idx="1001"><a:schemeClr val="accent1"/></p:bgRef></p:bg>', (z) => {
    const theme = 'ppt/theme/theme1.xml'
    const fill = `<a:blipFill>${blip.replace('rIdFill', 'rIdTheme')}<a:stretch><a:fillRect/></a:stretch></a:blipFill>`
    z[theme] = strToU8(strFromU8(z[theme]).replace(/<a:bgFillStyleLst>[\s\S]*<\/a:bgFillStyleLst>/, `<a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst>`))
    z['ppt/theme/_rels/theme1.xml.rels'] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rIdTheme', '../media/p.png')}</Relationships>`)
  })
  await d.v.page.waitForFunction(() => getComputedStyle(document.querySelector('.de-slide-inner')!).backgroundImage.startsWith('url("blob:'))
  expect(d.v.errors).toEqual([])
})
