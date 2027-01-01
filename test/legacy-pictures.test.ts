/** Pictures of OpenDocument text: their border, and how the file changes their look. */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Inline } from '../src/core/docx/types'
import { openDoc } from './legacy-open'
import { closeAll, open } from './odt-check'
import { odtFile, PNG, STYLES } from './odt-builder'

afterEach(closeAll)

/** what Word says of every graphic: a filled shape with a line */
const WORD = STYLES.replace('<office:styles>', '<office:styles><style:default-style style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#156082" draw:opacity="100%" draw:stroke="solid" svg:stroke-width="0.02083in" svg:stroke-color="#042433"/></style:default-style>')

/** a picture for each set of graphic properties, each in a paragraph of its own */
const pictures = (looks: string[], inner = '<draw:image xlink:href="Pictures/a.png"/>') =>
  odtFile({
    styles: WORD,
    auto: looks.map((l, i) => `<style:style style:name="g${i}" style:family="graphic" style:parent-style-name="Graphics"><style:graphic-properties ${l}/></style:style>`).join(''),
    body: looks.map((_, i) => `<text:p>p${i} <draw:frame draw:style-name="g${i}" text:anchor-type="as-char" svg:width="60pt" svg:height="30pt">${inner}</draw:frame></text:p>`).join(''),
    files: { 'Pictures/a.png': PNG },
  })

const spPr = (xml: string) => [...xml.matchAll(/<(pic|wps):spPr>.*?<\/\1:spPr>/g)].map((m) => m[0])

describe('ODT', () => {
  test('a picture has the border the file gives it, not the line of drawn shapes', async () => {
    const d = await openDoc(await pictures(['fo:border="none"', '', 'fo:border="1.5pt solid #ff0000"', 'fo:border="none" draw:stroke="none"']), 'a.odt')
    const lines = spPr(d.xml).map((s) => /<a:ln.*<\/a:ln>/.exec(s)?.[0])
    expect(lines).toEqual(['<a:ln><a:noFill/></a:ln>', undefined, '<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>', '<a:ln><a:noFill/></a:ln>'])
    const strokes = d.paras.map((p) => p.runs.find((r): r is Extract<Inline, { t: 'img' }> => r.t === 'img')!.look?.stroke)
    expect(strokes.map((s) => !!s)).toEqual([false, false, true, false])
  })

  test('a text box that says it has no border and no color has none', async () => {
    const d = await openDoc(await pictures(['fo:border="none"', 'fo:border="1.5pt solid #ff0000"', 'draw:stroke="solid" svg:stroke-color="#00ff00"'], '<draw:text-box><text:p>box</text:p></draw:text-box>'), 'a.odt')
    expect(spPr(d.xml).map((s) => /<a:ln.*<\/a:ln>/.exec(s)?.[0].match(/noFill|val="\w+"/)?.[0])).toEqual(['noFill', 'val="FF0000"', 'val="00FF00"'])
    const fills = await openDoc(await pictures(['fo:background-color="transparent"', 'fo:background-color="#ffff00"', 'draw:fill="solid" draw:fill-color="#00ff00"'], '<draw:text-box><text:p>box</text:p></draw:text-box>'), 'a.odt')
    expect(spPr(fills.xml).map((s) => /<\/a:prstGeom>(.*?)<a:ln/.exec(s)![1])).toEqual(['<a:noFill/>', ...['FFFF00', '00FF00'].map((c) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`)])
  })

  test('a text box in columns says so in the saved file', async () => {
    const file = await odtFile({
      auto: '<style:style style:name="g0" style:family="graphic"><style:graphic-properties fo:border="none"><style:columns fo:column-count="2" fo:column-gap="10pt"/></style:graphic-properties></style:style><style:style style:name="g1" style:family="graphic" style:parent-style-name="g0"/>',
      body: ['g0', 'g1'].map((g) => `<text:p><draw:frame draw:style-name="${g}" text:anchor-type="as-char" svg:width="60pt" svg:height="30pt"><draw:text-box><text:p>box</text:p></draw:text-box></draw:frame></text:p>`).join(''),
    })
    expect((await openDoc(file, 'a.odt')).xml.match(/numCol="2" spcCol="127000"/g)?.length).toBe(2)
  })

  test('mirrored, gray, brighter, paler and half transparent pictures', async () => {
    const d = await openDoc(
      await pictures(['style:mirror="horizontal"', 'style:mirror="vertical horizontal"', 'style:mirror="none"', 'draw:color-mode="greyscale"', 'draw:color-mode="mono"', 'draw:color-mode="watermark"', 'draw:luminance="20%" draw:contrast="-30%"', 'draw:image-opacity="50%"', 'style:mirror="horizontal-on-odd"']),
      'a.odt',
    )
    expect(spPr(d.xml).map((s) => /<a:xfrm([^>]*)>/.exec(s)![1].trim())).toEqual(['flipH="1"', 'flipH="1" flipV="1"', '', '', '', '', '', '', ''])
    expect([...d.xml.matchAll(/<a:blip r:embed="\w+">(.*?)<\/a:blip>/g)].map((m) => m[1])).toEqual([
      '', '', '', '<a:grayscl/>', '<a:biLevel thresh="50000"/>', '<a:lum bright="70000" contrast="-70000"/>', '<a:lum bright="20000" contrast="-30000"/>', '<a:alphaModFix amt="50000"/>', '',
    ])
    const looks = d.paras.map((p) => p.runs.find((r): r is Extract<Inline, { t: 'img' }> => r.t === 'img')!.look)
    expect(looks[0]).toMatchObject({ flipH: true })
    expect(looks[1]).toMatchObject({ flipH: true, flipV: true })
    expect(looks[3]).toMatchObject({ fx: { gray: true } })
  })

  test('saved as .odt after an edit beside it, a picture keeps its look', async () => {
    const d = await open(await pictures(['style:mirror="horizontal" draw:color-mode="greyscale" fo:border="none"']))
    d.select('p0', 0)
    d.ed.insertText('x')
    await d.settle()
    const { content } = await d.save()
    expect(content).toContain('xp0 ')
    expect(content).toContain('style:mirror="horizontal" draw:color-mode="greyscale" fo:border="none"')
    expect(content).toContain('<draw:image xlink:href="Pictures/a.png"/>')
  })
})
