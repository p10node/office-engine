import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import type { Block, Inline } from '../src/core/docx/types'
import type { SlideModel } from '../src/core/pptx/types'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import { renderChart } from '../src/core/xlsx/chart-svg'
import { svgItems } from '../src/core/draw/svg-in'
import { FontBook } from '../src/core/font/book'
import { of2007, ofVersion } from './office-2007'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'

/** a column chart part whose values are saved with it (a workbook embedded in the file holds their source) */
const chartPart = (values: number[], view = '') =>
  `${HEAD}<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"><c:chart><c:autoTitleDeleted val="0"/>${view}<c:plotArea><c:layout/>` +
  `<c:${view ? 'bar3DChart' : 'barChart'}><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
  `<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx>` +
  `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${values.length + 1}</c:f><c:strCache><c:ptCount val="${values.length}"/>${values.map((_, i) => `<c:pt idx="${i}"><c:v>Q${i + 1}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat>` +
  `<c:val><c:numRef><c:f>Sheet1!$B$2:$B$${values.length + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val></c:ser>` +
  `<c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:${view ? 'bar3DChart' : 'barChart'}><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>` +
  `</c:plotArea><c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`

/** a line chart of two series that say they have 100 000 points each and give none: a few hundred bytes of file */
const CLAIMED =
  `${HEAD}<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"><c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/>` +
  [0, 1].map((i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val><c:numLit><c:ptCount val="100000"/></c:numLit></c:val></c:ser>`).join('') +
  `<c:axId val="1"/><c:axId val="2"/></c:lineChart><c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`

/** the chart part with labels taken from cells of the embedded workbook: their texts are saved with the chart, in an extension */
const cellLabels = (part: string, texts: string[]) => {
  const C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"'
  const field = '<a:fld id="{00000000-0000-4000-8000-000000000001}" type="CELLRANGE"><a:rPr/><a:t>[CELLRANGE]</a:t></a:fld>'
  return part
    .replace('<c:cat>', `<c:dLbls>${texts.map((_, i) => `<c:dLbl><c:idx val="${i}"/><c:tx><c:rich><a:bodyPr/><a:p>${field}</a:p></c:rich></c:tx><c:showVal val="0"/></c:dLbl>`).join('')}<c:showVal val="0"/></c:dLbls><c:cat>`)
    .replace('</c:ser>', `<c:extLst><c:ext ${C15}><c15:datalabelsRange><c15:f>Sheet1!$C$2:$C$4</c15:f><c15:dlblRangeCache><c:ptCount val="${texts.length}"/>${texts.map((t, i) => `<c:pt idx="${i}"><c:v>${t}</c:v></c:pt>`).join('')}</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst></c:ser>`)
}

const graphic = (rid: string) => `<a:graphic xmlns:a="${A}"><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="${rid}"/></a:graphicData></a:graphic>`

/** the sample with files replaced or added, each edited from its old text (absent: '') */
async function variant(name: string, edits: Record<string, (xml: string) => string>): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(new Blob([await Bun.file(S(name)).arrayBuffer()])))
  const files = new Map<string, string>()
  for (const [path, fn] of Object.entries(edits)) files.set(path, fn(zip.has(path) ? await zip.text(path) : ''))
  return of2007(await rebuildZip(zip, files))
}

/** chart parts beside `chart1.xml` that are broken, missing or outside the package, under the folder `app` */
function badParts(app: string): [string, Record<string, (xml: string) => string>][] {
  const rels = (type: string, target: string, mode = '') => () =>
    `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${type}" Target="${target}"${mode}/></Relationships>`
  const at = `${app}/charts/_rels/chart1.xml.rels`
  const theme = `${R}/themeOverride`
  const own = (body: string) => ({ [at]: rels(theme, '../theme/themeOverride1.xml'), [`${app}/theme/themeOverride1.xml`]: () => body })
  return [
    ['truncated', own('<a:themeOverride xmlns:a="x"><a:clrScheme')],
    ['empty', own('')],
    ['junk', own('\u0000\u0001garbage')],
    ['missing', { [at]: rels(theme, '../theme/none.xml') }],
    ['outside', { [at]: rels(theme, '../../../../etc/passwd') }],
    ['external', { [at]: rels(theme, 'https://example.invalid/theme.xml', ' TargetMode="External"') }],
    ['broken rels', { [at]: () => '<Relationships' }],
    ['broken style', { [at]: rels('http://schemas.microsoft.com/office/2011/relationships/chartStyle', 'style1.xml'), [`${app}/charts/style1.xml`]: () => '<cs:chartStyle' }],
    ['broken colors', { [at]: rels('http://schemas.microsoft.com/office/2011/relationships/chartColorStyle', 'colors1.xml'), [`${app}/charts/colors1.xml`]: () => '<cs:colorStyle' }],
  ]
}

const override = (part: string) => (xml: string) => xml.replace('</Types>', `<Override PartName="/${part}" ContentType="${CHART_TYPE}"/></Types>`)

describe('charts in Word documents', () => {
  async function blocksOf(src: Blob) {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(src, {})
    await engine.call('docx.start', [])
    return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data) as Block[]
  }
  const inlines = (blocks: Block[]): Inline[] => blocks.flatMap((b) => (b.t === 'p' ? b.runs : []))
  const docx = (body: string, chart?: string) =>
    variant('sample.docx', {
      'word/document.xml': (xml) => xml.replace(/<w:body>/, `<w:body>${body}`),
      'word/_rels/document.xml.rels': (xml) => xml.replace('</Relationships>', `<Relationship Id="rIdChart1" Type="${R}/chart" Target="charts/chart1.xml"/></Relationships>`),
      ...(chart ? { 'word/charts/chart1.xml': () => chart, '[Content_Types].xml': override('word/charts/chart1.xml') } : {}),
    })
  const inline = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="4572000" cy="2743200"/><wp:docPr id="77" name="Chart 1"/>${graphic('rIdChart1')}</wp:inline></w:drawing></w:r></w:p>`

  test('a chart is read from the values saved with it and drawn in its frame', async () => {
    const blocks = await blocksOf(await docx(inline, chartPart([3, 7, 5])))
    const shape = inlines(blocks).find((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>
    expect(shape).toBeDefined()
    expect(shape.w).toBe(360)
    expect(shape.chart?.groups[0].series[0]).toMatchObject({ name: 'Sales', cats: ['Q1', 'Q2', 'Q3'], values: [3, 7, 5] })
    // the model crosses from the worker as it is
    expect(structuredClone(shape.chart)).toEqual(shape.chart!)
    const svg = renderChart(shape.chart!, 480, 288)
    expect(svg).toContain('>Q2<')
    expect(svg).not.toContain('NaN')
  })

  test('a file of a later Office than 2007 is told by its version: empty cells are zero where the chart says nothing; its axes are shown in both', async () => {
    const of = async (version: string) => {
      const blocks = await blocksOf(await ofVersion(await docx(inline, chartPart([3, 7, 5])), version))
      return (inlines(blocks).find((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>).chart!
    }
    const [old, later] = [await of('12.0000'), await of('16.0000')]
    expect([old, later].map((m) => [m.blanks, ...m.axes.map((a) => a.deleted)])).toEqual([['gap', false, false], ['zero', false, false]])
  })

  test('data labels taken from cells are the texts saved with the chart', async () => {
    const blocks = await blocksOf(await docx(inline, cellLabels(chartPart([3, 7, 5]), ['low', 'top', 'mid'])))
    const shape = inlines(blocks).find((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>
    const svg = renderChart(shape.chart!, 480, 288)
    for (const text of ['low', 'top', 'mid']) expect(svg).toContain(`>${text}</`)
    expect(svg).not.toContain('CELLRANGE')
  })

  test('a chart part shown in many places: the places share a budget of points, those past it keep their label', async () => {
    // 400 000 points a place (two series that claim 100 000 each, and their categories): two places fit a million
    const blocks = await blocksOf(await docx(inline.repeat(5), CLAIMED))
    const shapes = inlines(blocks).filter((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>[]
    expect(shapes.map((x) => !!x.chart)).toEqual([true, true, false, false, false])
    // an ordinary chart is shown in every place
    const small = inlines(await blocksOf(await docx(inline.repeat(5), chartPart([3, 7, 5])))).filter((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>[]
    expect(small.map((x) => !!x.chart)).toEqual([true, true, true, true, true])
  })

  test("a chart's theme override or style parts that cannot be read do not stop the document from opening", async () => {
    for (const [name, files] of badParts('word')) {
      const src = await ZipArchive.open(new BlobSource(await docx(inline, chartPart([3, 7, 5]))))
      const edited = new Map(Object.entries(files).map(([path, fn]) => [path, fn('')]))
      const shape = inlines(await blocksOf(await rebuildZip(src, edited))).find((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>
      expect([name, shape.chart?.groups[0].series[0].values]).toEqual([name, [3, 7, 5]])
    }
  })

  test('a chart part that cannot be read leaves its labeled box, and the document opens', async () => {
    for (const body of ['<c:chartSpace xmlns:c="x"><c:chart', '', '\u0000\u0001garbage']) {
      const src = await ZipArchive.open(new BlobSource(await docx(inline, chartPart([3, 7, 5]))))
      const shape = inlines(await blocksOf(await rebuildZip(src, new Map([['word/charts/chart1.xml', body]])))).find((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>
      expect([body, !!shape, !!shape?.chart]).toEqual([body, true, false])
    }
  })

  test('a 3D chart keeps its view; a chart part that is missing leaves its labeled box', async () => {
    const three = await blocksOf(await docx(inline, chartPart([3, 7, 5], '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>')))
    const shape = inlines(three).find((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>
    expect(shape.chart?.view3d).toMatchObject({ rotX: 15, rotY: 20, rightAngle: true })
    const missing = await blocksOf(await docx(inline))
    const box = inlines(missing).find((x) => x.t === 'shape' && x.label === 'Chart') as Extract<Inline, { t: 'shape' }>
    expect(box).toBeDefined()
    expect(box.chart).toBeUndefined()
  })
})

describe('charts on slides', () => {
  const frame = (rid: string, id: number) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Chart ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="2743200"/></p:xfrm>${graphic(rid)}</p:graphicFrame>`
  const pptx = (frames: string, chart?: string) =>
    variant('sample.pptx', {
      'ppt/slides/slide1.xml': (xml) => xml.replace('</p:spTree>', `${frames}</p:spTree>`),
      'ppt/slides/_rels/slide1.xml.rels': (xml) => xml.replace('</Relationships>', `<Relationship Id="rIdChart1" Type="${R}/chart" Target="../charts/chart1.xml"/><Relationship Id="rIdGone" Type="${R}/chart" Target="../charts/chart9.xml"/></Relationships>`),
      ...(chart ? { 'ppt/charts/chart1.xml': () => chart, '[Content_Types].xml': override('ppt/charts/chart1.xml') } : {}),
    })

  test('a chart takes the place of its frame, at its place on the slide; one whose part is missing stays a placeholder', async () => {
    const engine = new Engine(() => {})
    await engine.open(await pptx(frame('rIdChart1', 901) + frame('rIdGone', 902), chartPart([10, 20, 15, 30])), {})
    const slide = (await engine.call('pptx.slide', [0])) as SlideModel
    const chart = slide.els.find((e) => e.t === 'chart') as Extract<SlideModel['els'][number], { t: 'chart' }>
    expect(chart).toBeDefined()
    expect(chart.box).toMatchObject({ x: 96, y: 96, w: 480, h: 288 })
    expect(chart.top).toBe(901)
    expect(chart.model.groups[0].series[0].values).toEqual([10, 20, 15, 30])
    expect(renderChart(chart.model, chart.box.w, chart.box.h)).toContain('>Q4<')
    expect(slide.els.some((e) => e.t === 'placeholder' && e.label === 'Chart' && e.top === 902)).toBe(true)
  })

  test('a file of a later Office than 2007 is told by its version: empty cells are zero where the chart says nothing; its axes are shown in both', async () => {
    const of = async (version: string, app: string) => {
      const engine = new Engine(() => {})
      await engine.open(await ofVersion(await pptx(frame('rIdChart1', 901), chartPart([10, 20, 15, 30])), version, app), {})
      const slide = (await engine.call('pptx.slide', [0])) as SlideModel
      return (slide.els.find((e) => e.t === 'chart') as Extract<SlideModel['els'][number], { t: 'chart' }>).model
    }
    const office = 'Microsoft Office PowerPoint'
    const models = [await of('12.0000', office), await of('16.0000', office), await of('12.0000', 'Other')]
    expect(models.map((m) => [m.blanks, ...m.axes.map((a) => a.deleted)])).toEqual([['gap', false, false], ['zero', false, false], ['zero', false, false]])
  })

  async function chartOn(files: Record<string, (xml: string) => string>, chart: string) {
    const zip = await pptx(frame('rIdChart1', 901), chart)
    const src = await ZipArchive.open(new BlobSource(zip))
    const edited = new Map<string, string>()
    for (const [path, fn] of Object.entries(files)) edited.set(path, fn(src.has(path) ? await src.text(path) : ''))
    const engine = new Engine(() => {})
    await engine.open(await rebuildZip(src, edited), {})
    const slide = (await engine.call('pptx.slide', [0])) as SlideModel
    return (slide.els.find((e) => e.t === 'chart') as Extract<SlideModel['els'][number], { t: 'chart' }>).model
  }
  const DARK = { 'ppt/slides/slide1.xml': (xml: string) => xml.replace(/<a:masterClrMapping\/>/, '<a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>') }

  test('data labels taken from cells are the texts saved with the chart', async () => {
    const svg = renderChart(await chartOn({}, cellLabels(chartPart([3, 7, 5]), ['low', 'top', 'mid'])), 480, 288)
    for (const text of ['low', 'top', 'mid']) expect(svg).toContain(`>${text}</`)
    expect(svg).not.toContain('CELLRANGE')
  })

  test("a chart takes the slide's colors: light text on a dark slide, and no white box where the file says nothing", async () => {
    const light = await chartOn({}, chartPart([1, 2]))
    const dark = await chartOn(DARK, chartPart([1, 2]))
    expect(light.textColor).toBe('#595959')
    expect(dark.textColor).toBe('#ffffff')
    expect([dark.bg, dark.border]).toEqual([null, null])
    expect(renderChart(dark, 480, 288)).not.toContain('<rect x="0" y="0"')
    // shape properties that say a fill keep it
    const white = chartPart([1, 2]).replace('</c:chart>', '</c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></c:spPr>')
    expect((await chartOn(DARK, white)).bg?.toLowerCase()).toBe('#ffffff')
  })

  test("a chart without a fill of its own knows the slide's background under it, for what can be read on it", async () => {
    const bg = (color: string) => ({ 'ppt/slides/slide1.xml': (xml: string) => xml.replace(/<p:bg>[\s\S]*?<\/p:bg>/, '').replace(/<p:cSld([^>]*)>/, `<p:cSld$1><p:bg><p:bgPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`) })
    const dark = await chartOn(bg('101820'), chartPart([1, 2]))
    const white = await chartOn(bg('FFFFFF'), chartPart([1, 2]))
    expect([dark.under, white.under]).toEqual(['#101820', undefined])
    expect(dark.key).not.toBe(white.key)
  })

  test("a chart's own theme override, as a chart pasted with its source formatting carries", async () => {
    const scheme = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map((n) => `<a:${n}><a:srgbClr val="${n === 'accent1' ? 'FF00FF' : '000000'}"/></a:${n}>`).join('')
    const model = await chartOn(
      {
        'ppt/charts/_rels/chart1.xml.rels': () => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/themeOverride" Target="../theme/themeOverride1.xml"/></Relationships>`,
        'ppt/theme/themeOverride1.xml': () => `${HEAD}<a:themeOverride xmlns:a="${A}"><a:clrScheme name="own">${scheme}</a:clrScheme></a:themeOverride>`,
      },
      chartPart([1, 2]),
    )
    expect(model.groups[0].series[0].fill?.toLowerCase()).toBe('#ff00ff')
  })

  test("a chart's theme override or style parts that cannot be read cost the chart its own colors, nothing more", async () => {
    for (const [name, files] of badParts('ppt')) {
      const model = await chartOn(files, chartPart([1, 2]))
      expect([name, model?.groups[0].series[0].values]).toEqual([name, [1, 2]])
      expect([name, model?.groups[0].series[0].fill]).toEqual([name, (await chartOn({}, chartPart([1, 2]))).groups[0].series[0].fill])
    }
  })

  test('a title keeps its runs and the chart the font it names', async () => {
    const title = '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr sz="1400"/><a:t>Sales </a:t></a:r><a:r><a:rPr sz="2400" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>Total</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    const xml = chartPart([1, 2])
      .replace('<c:autoTitleDeleted val="0"/>', title)
      .replace('</c:chart>', '</c:chart><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr><a:latin typeface="Georgia"/></a:defRPr></a:pPr></a:p></c:txPr>')
    const model = await chartOn({}, xml)
    const svg = renderChart(model, 480, 288)
    expect(svg).toMatch(/<tspan font-size="18.67">Sales <\/tspan><tspan fill="#ff0000" font-size="32" font-weight="bold">Total<\/tspan>/i)
    expect(svg).toMatch(/font-family="&quot;Georgia&quot;[^"]*serif"[^>]*>Q1</)
    // the PDF sets the same runs one after another
    const items = await svgItems(svg, new FontBook([]))
    expect(JSON.stringify(items, (k, v) => (k === 'd' || k === 'bytes' ? undefined : v))).toContain('"r":255,"g":0,"b":0')
    // runs too wide for the chart are wrapped as one text
    expect(renderChart(model, 90, 200)).not.toContain('<tspan')
  })

  test('a chart part shown by many frames: they share a budget of points, and a slide read again keeps its charts', async () => {
    const engine = new Engine(() => {})
    await engine.open(await pptx([911, 912, 913, 914].map((id) => frame('rIdChart1', id)).join(''), CLAIMED), {})
    const shown = async () => ((await engine.call('pptx.slide', [0])) as SlideModel).els.filter((e) => e.top !== undefined && e.top >= 911).map((e) => [e.top, e.t])
    // 400 000 points a frame: two fit a million
    const first = await shown()
    expect(first).toEqual([[911, 'chart'], [912, 'chart'], [913, 'placeholder'], [914, 'placeholder']])
    // read again (after an edit, for a thumbnail): its own share is not counted twice
    expect(await shown()).toEqual(first)
    expect(await shown()).toEqual(first)
    // the slides share the budget: the sample's fifth slide shows the same part (its own chart's), past what is left;
    // read at once with the first, neither takes the other's points
    const all = (await Promise.all([4, 0, 4, 0].map((i) => engine.call('pptx.slide', [i])))) as SlideModel[]
    for (const k of [1, 3]) expect(all[k].els.filter((e) => e.t === 'chart').length).toBe(2)
    for (const k of [0, 2]) {
      expect(all[k].els.filter((e) => e.t === 'chart').length).toBe(0)
      expect(all[k].els.some((e) => e.t === 'placeholder' && e.label === 'Chart')).toBe(true)
    }
  })
})
