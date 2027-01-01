/** The fonts of a slide's text by script: `a:ea` for East Asian text, `a:cs` for complex scripts, by their name, the theme's, or those its list has for a script */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import type { ShapeOp, SlideModel, TextBody } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { copyShown } from '../src/react/pptx/PptxEditor'
import { SlideView } from '../src/react/pptx/Slide'
import { buildFont } from './font-tables'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
/** a font of boxes, each one em wide, for the digits, small letters and exactly these characters */
const boxes = (own = '', hhea?: [number, number, number]) => {
  const chars = [...` abcdefghijklmnopqrstuvwxyz0123456789.${own}`]
  return buildFont({ advances: [1000, ...chars.map(() => 1000)], chars: chars.map((c, i) => [c.codePointAt(0)!, i + 1]), ...(hhea ? { hhea } : {}) })
}
const EAST = '売上高中文かな한글一、'
/** (the East Asian one has higher lines: its letters stand higher in them) */
const files = { Latin: boxes(), Arial: boxes(), Mincho: boxes(EAST, [1200, -100, 0]), Gothic: boxes(EAST), Batang: boxes(EAST), SimSun: boxes(EAST), David: boxes('שלום'), Tahoma: boxes('ไทยשלום'), Kalinga: boxes('ଓଡ') }
/** the theme: Latin, and where `ea` and `cs` name nothing a font for some scripts */
const theme = (ea = '', cs = '') => {
  const fonts = (kind: string, e: string, c: string, list: string) => `<a:${kind}Font><a:latin typeface="Latin"/><a:ea typeface="${e}"/><a:cs typeface="${c}"/>${list}</a:${kind}Font>`
  const list = '<a:font script="Jpan" typeface="Gothic"/><a:font script="Hang" typeface="Batang"/><a:font script="Hans" typeface="SimSun"/><a:font script="Hebr" typeface="David"/><a:font script="Thai" typeface="Tahoma"/><a:font script="Orya" typeface="Kalinga"/>'
  return `<a:fontScheme name="x">${fonts('major', ea && 'Gothic', cs, '')}${fonts('minor', ea, cs, list)}</a:fontScheme>`
}
const FACES = '<a:latin typeface="Latin"/><a:ea typeface="Mincho"/><a:cs typeface="David"/>'
const run = (text: string, faces = '', attrs = 'lang="en-US"') => `<a:r><a:rPr ${attrs} sz="1800">${faces}</a:rPr><a:t>${text}</a:t></a:r>`
const p = (...runs: string[]) => `<a:p>${runs.join('')}</a:p>`
const shape = (paras: string, { id = 10, list = '', style = '' } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9000000" cy="3000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>${style}<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle>${list}</a:lstStyle>${paras}</p:txBody></p:sp>`

async function open(xml: string, scheme = theme(), more: Record<string, string> = {}) {
  const z = { ...SAMPLE }
  const s = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(s.slice(0, s.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + xml + s.slice(s.indexOf('</p:spTree>')))
  z['ppt/theme/theme1.xml'] = strToU8(strFromU8(z['ppt/theme/theme1.xml']).replace(/<a:fontScheme.*<\/a:fontScheme>/s, scheme))
  for (const [name, text] of Object.entries(more)) z[name] = strToU8(text)
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const slide = async () => (await engine.call('pptx.slide', [0])) as SlideModel
  const saved = async () => strFromU8(unzipSync(new Uint8Array(await ((await engine.call('save', [])) as Blob).arrayBuffer()))['ppt/slides/slide1.xml'])
  return { engine, slide, saved }
}

type Set = [text: string, family: string]
const joined = (sets: Set[]) => sets.reduce<Set[]>((out, [text, family]) => (out.at(-1)?.[1] === family ? (out.at(-1)![0] += text) : text && out.push([text, family]), out), [])

const view = (m: SlideModel) => renderToStaticMarkup(<SlideView model={m} client={{} as DocumentClient} scale={1} live={false} />)
/** the texts of the page by the first font of the list each letter has */
function seen(m: SlideModel): Set[] {
  const out: Set[] = []
  const fonts = ['']
  for (const [, close, attrs, text] of view(m).matchAll(/<(\/?)\w+([^>]*)>([^<]*)/g)) {
    if (close) fonts.pop()
    else if (!/\/$/.test(attrs)) fonts.push(/font-family:(?:&quot;)?([^&,;"]*)/.exec(attrs)?.[1] ?? fonts.at(-1)!)
    if (text.replace(/\u200b/g, '')) out.push([text, fonts.at(-1)!])
  }
  return joined(out)
}
/** the page as a PDF has it, in these font files */
async function pdf(m: SlideModel) {
  const fonts = new FontBook(Object.entries(files).map(([family, src]) => ({ family, src })))
  const family = new Map<unknown, string>()
  for (const name of Object.keys(files)) family.set((await fonts.measure({ text: 'a', font: `"${name}"`, size: 1 })).pieces[0].font, name)
  const warnings: string[] = []
  const page = await slidePage(m, { fonts, part: async () => null, onWarning: (w) => warnings.push(w) })
  const items: DrawItem[] = []
  const walk = (all: DrawItem[]) => all.forEach((it) => (it.t === 'group' ? walk(it.items) : items.push(it)))
  walk(page.items)
  const texts = items.filter((it) => it.t === 'text')
  return { items, texts, warnings, sets: joined(texts.map((t): Set => [t.text, family.get(t.font) ?? 'none'])) }
}
/** the fonts of a slide of `xml`: the same on the page and in the PDF */
async function fontsOf(...args: Parameters<typeof open>): Promise<Set[]> {
  const m = await (await open(...args)).slide()
  const drawn = await pdf(m)
  expect(drawn.sets).toEqual(seen(m))
  expect(drawn.warnings).toEqual([])
  return drawn.sets
}

test('each character is in the font the run names for its script', async () => {
  expect(await fontsOf(shape(p(run('ab 売上高 cd שלום', FACES))))).toEqual([['ab ', 'Latin'], ['売上高 ', 'Mincho'], ['cd ', 'Latin'], ['שלום', 'David']])
  // (named alone, it is not the font of the Latin letters)
  expect(await fontsOf(shape(p(run('ab 売上高', '<a:ea typeface="Mincho"/>'))))).toEqual([['ab ', 'Latin'], ['売上高', 'Mincho']])
  expect(await fontsOf(shape(p(run('ab 売上高', '<a:latin typeface="Gothic"/>'))))).toEqual([['ab 売上高', 'Gothic']])
})

test('a character the font of its script has not is in that of the Latin letters, as before', async () => {
  const m = await (await open(shape(p(run('中', '<a:latin typeface="Gothic"/><a:ea typeface="David"/>'), run('中', '<a:latin typeface="Gothic"/><a:ea typeface="Nowhere"/>'))))).slide()
  expect((await pdf(m)).sets).toEqual([['中中', 'Gothic']])
  expect(view(m)).toContain('font-family:&quot;David&quot;, &quot;Gothic&quot;, sans-serif')
})

test('the fonts of the theme: the one it names, else the one it lists for the language, or for letters the language is not of', async () => {
  const text = (lang: string, text: string) => shape(p(run(text, '', `lang="${lang}"`)))
  const all = theme('Mincho', 'David')
  expect(await fontsOf(text('en-US', 'ab 中文 שלום'), all)).toEqual([['ab ', 'Latin'], ['中文 ', 'Mincho'], ['שלום', 'David']])
  expect(await fontsOf(shape(p(run('中', '<a:ea typeface="+mj-ea"/>'))), all)).toEqual([['中', 'Gothic']])

  expect(await fontsOf(text('ja-JP', 'ab 売上高'))).toEqual([['ab ', 'Latin'], ['売上高', 'Gothic']])
  expect(await fontsOf(text('zh-CN', '中文'))).toEqual([['中文', 'SimSun']])
  expect(await fontsOf(text('he-IL', 'שלום'))).toEqual([['שלום', 'David']])
  // (kana, Hangul, Hebrew, Thai and Odia tell the script themselves)
  for (const [said, font] of [['かな', 'Gothic'], ['한글', 'Batang'], ['שלום', 'David'], ['ไทย', 'Tahoma'], ['ଓଡ', 'Kalinga']]) expect(await fontsOf(text('en-US', said))).toEqual([[said, font]])
  expect(await fontsOf(text('ja-JP', 'ไทย'))).toEqual([['ไทย', 'Tahoma']])
  // (Chinese characters do not, nor does a theme list each script: no font is said for them)
  for (const [lang, said] of [['en-US', '中文'], ['zh-TW', '中文'], ['ar-SA', 'سلام']]) {
    const [el] = (await (await open(text(lang, said))).slide()).els
    expect(el.t === 'shape' && el.text!.paras[0].runs[0]).toMatchObject({ text: said, font: '"Latin", sans-serif' })
    expect(el.t === 'shape' && el.text!.paras[0].runs[0]).not.toContainAnyKeys(['fontEa', 'fontCs'])
  }
  // (the theme's East Asian font for Latin letters)
  expect(await fontsOf(shape(p(run('ab', '<a:latin typeface="+mn-ea"/><a:ea typeface="+mn-ea"/>', 'lang="ja-JP"'))))).toEqual([['ab', 'Gothic']])
  expect(await fontsOf(shape(p(run('ab', '<a:latin typeface="+mn-ea"/><a:ea typeface="+mn-ea"/>'))))).toEqual([['ab', 'Latin']])
})

test('what the list style, the style of a shape and a table style name', async () => {
  const text = p(run('ab 売上高'))
  expect(await fontsOf(shape(text, { list: `<a:lvl1pPr><a:defRPr>${FACES}</a:defRPr></a:lvl1pPr>` }))).toEqual([['ab ', 'Latin'], ['売上高', 'Mincho']])
  const style = '<p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="major"/></p:style>'
  expect(await fontsOf(shape(text, { style }), theme('Mincho'))).toEqual([['ab ', 'Latin'], ['売上高', 'Gothic']])

  const ID = '{11111111-1111-4111-8111-111111111111}'
  const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="381000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr><a:tableStyleId>${ID}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="6000000"/></a:tblGrid><a:tr h="381000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${text}</a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  const styled = (font: string) => ({ 'ppt/tableStyles.xml': `<?xml version="1.0" encoding="UTF-8"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${ID}"><a:tblStyle styleId="${ID}" styleName="One"><a:wholeTbl><a:tcTxStyle>${font}<a:srgbClr val="112233"/></a:tcTxStyle><a:tcStyle><a:tcBdr/></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>` })
  expect(await fontsOf(table, theme(), styled(`<a:font>${FACES}</a:font>`))).toEqual([['ab ', 'Latin'], ['売上高', 'Mincho']])
  expect(await fontsOf(table, theme('Mincho'), styled('<a:fontRef idx="major"/>'))).toEqual([['ab ', 'Latin'], ['売上高', 'Gothic']])
})

test('the number of a list is in the font of its script', async () => {
  const item = (type: string) => shape(`<a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="+mj-ea"/><a:buAutoNum type="${type}"/></a:pPr>${run('ab', FACES)}</a:p>`)
  expect(await fontsOf(item('ea1JpnKorPlain'))).toEqual([['一', 'Mincho'], ['ab', 'Latin']])
  expect(await fontsOf(item('arabicPeriod'))).toEqual([['1.ab', 'Latin']])
})

test('a run stays one: its line is as high as with its Latin letters alone, and it is underlined and painted as a whole', async () => {
  const look = (text: string) => `<a:r><a:rPr lang="en-US" sz="1800" u="sng"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>${FACES}</a:rPr><a:t>${text}</a:t></a:r>`
  const [mixed, plain] = await Promise.all(['ab 売上 cd', 'ab ef cd'].map(async (t) => (await open(shape(p(look(t)) + p(run('x'))))).slide()))
  const [a, b] = [await pdf(mixed), await pdf(plain)]
  expect(a.sets).toEqual([['ab ', 'Latin'], ['売上 ', 'Mincho'], ['cdx', 'Latin']])
  expect([...new Set(a.texts.map((t) => t.y))]).toEqual([...new Set(b.texts.map((t) => t.y))])
  const [{ paint }] = b.texts
  expect(paint).toMatchObject({ t: 'linear' })
  expect(a.texts.map((t) => t.paint)).toEqual([paint, paint, paint, undefined])
  const paths = ({ items }: typeof a) => items.filter((it) => it.t === 'path')
  expect(paths(a)).toEqual(paths(b))
  // (a part of another font has no line of its own in the page)
  expect(view(mixed)).toMatch(/<span style="font-family:&quot;Mincho&quot;, &quot;Latin&quot;, serif;line-height:0">売上 <\/span>/)
  // (all of one script: the line is that of its font, in both)
  const [el] = (await (await open(shape(p(run('売上', FACES))))).slide()).els
  expect(el.t === 'shape' && el.text!.paras[0].runs[0]).toMatchObject({ font: '"Latin", sans-serif', fontEa: '"Mincho", serif', fontCs: '"David", sans-serif' })
  expect(view({ ...mixed, els: [el] })).not.toContain('line-height:0')
})

test('a font chosen in the editor is that of every script, in the file too; undone, the text has its own again', async () => {
  const xml = shape(p(run('ab 売上', FACES)))
  for (const change of [
    (e: Engine) => e.call('pptx.shapes', [0, [{ op: 'format', top: 10, set: { font: 'Arial' } } as ShapeOp]]),
    (e: Engine) => e.call('pptx.setText', [0, 10, [{ k: 0, runs: [{ text: 'ab 売上', src: [0, 0], set: { font: 'Arial' } }] }]]),
  ]) {
    const { engine, slide, saved } = await open(xml)
    const before = await saved()
    await change(engine)
    expect((await saved()).match(/<a:r><a:rPr.*?<\/a:rPr>/)![0]).toBe('<a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/></a:rPr>')
    expect(seen(await slide())).toEqual([['ab 売上', 'Arial']])
    await engine.call('pptx.undo', [false])
    expect(await saved()).toBe(before)
    expect(seen(await slide())).toEqual([['ab ', 'Latin'], ['売上', 'Mincho']])
  }
})

test('copied text says the font of each script', async () => {
  const [el] = (await (await open(shape(p(run('ab 売上', FACES), run('cd'))))).slide()).els
  const { paras } = copyShown((el as { text: TextBody }).text, { para: 0, o: 0 }, { para: 0, o: 7 })
  expect(paras[0].runs.map((r) => [r.text, r.set.font])).toEqual([['ab ', undefined], ['売上', 'Mincho'], ['cd', undefined]])
  // (one that the theme lists for its language is none of its own: pasted, it goes by the theme there)
  for (const [lang, text] of [['ja-JP', 'ab 売上高 cd'], ['ko-KR', '한글 ab'], ['he-IL', 'שלום']]) {
    const [bare] = (await (await open(shape(p(run(text, '', `lang="${lang}"`))))).slide()).els
    const copied = copyShown((bare as { text: TextBody }).text, { para: 0, o: 0 }, { para: 0, o: text.length }).paras[0].runs
    expect([copied.map((r) => r.text).join(''), copied.map((r) => r.set.font)]).toEqual([text, copied.map(() => undefined)])
  }
})
