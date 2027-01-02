/**
 * JPEG pictures of a slide made brighter, or colored in two tones, have those colors in the PDF and on pages a browser
 * prints: they are not unpacked for it, a function (a filter) beside them says the colors
 */
import { describe, expect, test } from 'bun:test'
import { unzlibSync } from 'fflate'
import { pageToSvg } from '../src/core/draw/svg'
import type { DrawItem, ImageData, Page } from '../src/core/draw/types'
import { writePdf } from '../src/core/pdf/writer'
import { paintPixels, pictureSteps } from '../src/core/pptx/paint'
import type { PicFx } from '../src/core/pptx/types'

/** a JPEG of nothing but its frame header, which is what the PDF writer reads of one */
const jpeg = (components: number) => new Uint8Array([0xff, 0xd8, 0xff, 0xc0, 0, 8 + 3 * components, 8, 0, 1, 0, 1, components, ...Array.from({ length: components }, (_, i) => [i + 1, 0x11, 0]).flat(), 0xff, 0xd9])
const image = (fx: PicFx | undefined, components = 3, key?: string): ImageData => {
  const steps = pictureSteps(fx)
  return { bytes: jpeg(components), type: 'image/jpeg', ...(key ? { key } : {}), ...(steps ? { recolor: { gray: steps.gray, levels: steps.levels } } : {}) }
}
const page = (...images: ImageData[]): Page => ({ w: 100, h: 100, items: images.map((image, i): DrawItem => ({ t: 'image', image, x: 10 * i, y: 0, w: 10, h: 10 })) })

/** the pictures of a PDF: the dictionary of each, and the function of its color space, as the file writes it */
async function pictures(p: Page) {
  const bytes = await writePdf([p])
  const file = Buffer.from(bytes).toString('latin1')
  return [...file.matchAll(/<<\/Type\/XObject\/Subtype\/Image.*?>>/g)].map(([dict]) => {
    const ref = /\/DeviceRGB (\d+) 0 R\]/.exec(dict)?.[1]
    const at = ref ? new RegExp(`(?:^|\n)${ref} 0 obj\\s*<<(.*?)/Length (\\d+)>>\nstream\n`).exec(file) : null
    const from = at ? at.index + at[0].length : 0
    return { dict, head: at?.[1], fn: at ? Buffer.from(unzlibSync(bytes.subarray(from, from + Number(at[2])))).toString('latin1') : undefined }
  })
}

/** what a PDF reader makes of `fn` with `stack` on it: the operators the writer uses, and the cut to the range at the end */
function calculate(fn: string, stack: number[]): number[] {
  const words = fn.match(/[{}]|[^\s{}]+/g)!
  let at = 0
  const block = (): unknown[] => {
    const out: unknown[] = []
    for (;;) {
      const w = words[at++]
      if (w === '}' || w === undefined) return out
      out.push(w === '{' ? block() : w)
    }
  }
  const run = (ops: unknown[]) => {
    for (let i = 0; i < ops.length; i++) {
      const op = ops[i]
      if (typeof op !== 'string') continue
      const pop = () => stack.pop()!
      if (/^-?[\d.]+$/.test(op)) stack.push(Number(op))
      else if (op === 'mul') stack.push(pop() * pop())
      else if (op === 'add') stack.push(pop() + pop())
      else if (op === 'sub') stack.push(-pop() + pop())
      else if (op === 'exch') stack.push(pop(), pop())
      else if (op === 'dup') stack.push(stack.at(-1)!)
      else if (op === 'pop') pop()
      else if (op === 'index') stack.push(stack.at(-1 - pop())!)
      else if (op === 'lt') stack.push(Number(pop() > pop()))
      else if (op === 'gt') stack.push(Number(pop() < pop()))
      else if (op === 'if') pop() && run(ops[i - 1] as unknown[])
      else if (op === 'roll') {
        const by = pop()
        const n = pop()
        const top = stack.splice(-n)
        stack.push(...top.map((_, k) => top[(((k - by) % n) + n) % n]))
      } else throw new Error(`no operator ${op}`)
    }
  }
  at++
  run(block())
  return stack.map((v) => Math.max(0, Math.min(1, v)))
}

const FX: [string, PicFx][] = [
  ['brighter', { lum: { bright: 0.4, contrast: 0 } }],
  ['washed out', { lum: { bright: 0.7, contrast: -0.7 } }],
  ['more contrast', { lum: { bright: -0.1, contrast: 0.6 } }],
  ['two tones', { duotone: ['#1f3864', '#fff2cc'] }],
  ['two tones, darker', { duotone: ['#1f3864', '#fff2cc'], lum: { bright: -0.3, contrast: 0.2 } }],
  ['gray, as a fill is', { gray: true }],
  ['gray, brighter', { gray: true, lum: { bright: 0.2, contrast: 0 } }],
  ['black and white, brighter', { biLevel: 0.5, lum: { bright: 0.3, contrast: 0 } }],
]
const PIXELS = [[0, 0, 0], [255, 255, 255], [128, 128, 128], [255, 0, 0], [0, 200, 30], [12, 34, 240], [240, 170, 40]]

describe('a recolored JPEG', () => {
  test.each(FX)('%s: a PDF gives its pixels the colors the viewer gives them', async (_, fx) => {
    const [{ dict, head, fn }] = await pictures(page(image(fx)))
    expect(dict).toContain('/ColorSpace[/DeviceN[/C1/C2/C3]/DeviceRGB ')
    expect(dict).toContain('/Filter/DCTDecode')
    expect(head).toStartWith('/FunctionType 4/Domain[0 1 0 1 0 1]/Range[0 1 0 1 0 1]')
    for (const px of PIXELS) {
      const seen = new Uint8Array([...px, 255])
      paintPixels(seen, pictureSteps(fx))
      const got = calculate(fn!, px.map((v) => v / 255)).map((v) => v * 255)
      expect(got).toHaveLength(3)
      got.forEach((v, k) => expect(Math.abs(v - seen[k]), `${px}: ${got} for ${[...seen]}`).toBeLessThanOrEqual(1))
    }
  })

  test('one of gray, and one of four inks', async () => {
    const fx: PicFx = { lum: { bright: 0.2, contrast: 0 } }
    const [gray] = await pictures(page(image(fx, 1)))
    expect(gray.dict).toContain('/DeviceN[/C1]/DeviceRGB ')
    expect(calculate(gray.fn!, [0.5]).map((v) => +v.toFixed(3))).toEqual([0.7, 0.7, 0.7])
    const [inks] = await pictures(page(image(fx, 4)))
    expect(inks.dict).toContain('/DeviceN[/C1/C2/C3/C4]/DeviceRGB ')
    // (cyan 1, magenta 0.5, no yellow, a fifth of black)
    expect(calculate(inks.fn!, [1, 0.5, 0, 0.2]).map((v) => +v.toFixed(3))).toEqual([0.2, 0.6, 1])
  })

  test('the same picture in its own colors, in others, and in others without a name to share it by', async () => {
    const bright: PicFx = { lum: { bright: 0.4, contrast: 0 } }
    const dark: PicFx = { lum: { bright: -0.4, contrast: 0 } }
    expect((await pictures(page(image(undefined, 3, 'a.jpg'), image(bright, 3, 'a.jpg\nbright'), image(bright, 3, 'a.jpg\nbright')))).map((p) => !!p.fn)).toEqual([false, true])
    const bytes = jpeg(3)
    const all = await pictures(page(...[undefined, bright, dark].map((fx) => ({ ...image(fx), bytes }))))
    expect(all.map((p) => p.fn?.includes(' 0.4 add'))).toEqual([undefined, true, false])
  })

  test('on a page a browser prints: a filter, one for all pictures in the same colors', () => {
    const fx: PicFx = { duotone: ['#000000', '#ff0000'], lum: { bright: 0.4, contrast: 0 } }
    const svg = pageToSvg(page(image(undefined), image(fx), image(fx)), { idPrefix: 'p' })
    expect(svg.match(/<filter /g)).toHaveLength(1)
    expect(svg.match(/<image [^>]* filter="url\(#pf1\)"/g)).toHaveLength(2)
    expect(svg).toContain('color-interpolation-filters="sRGB"><feColorMatrix type="matrix" values="0.2126 0.7152 0.0722 0 0 0.2126')
    expect(svg).toContain('<feComponentTransfer><feFuncR type="linear" slope="1" intercept="0"/><feFuncG type="linear" slope="0" intercept="0"/>')
    expect(svg).toContain('<feComponentTransfer><feFuncR type="linear" slope="1" intercept="0.4"/>')
  })
})
