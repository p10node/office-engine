/**
 * How Word sets lines of Chinese, Japanese and Korean text. One rule, for the pages of a PDF (`layout/para.ts`) and for
 * those on screen (`react/docx`). Measured in PDFs that Word made of small files.
 *
 * Height. A font made for East Asian text gives its lines 1.3 times its ascent and descent (those of its `hhea` table),
 * half of what is added above and half below, and no line gap. It gives that to all of its text, to Latin letters too. A
 * line is as high as the highest font on it, by the characters that are on it: a font a run only names for text it has
 * not does not count. A character its font has not is set in another one: ideographs and kana then have lines of 1.3 of
 * the size, Hangul of 1.73. Which font it is goes by its name, not by the file: the two layouts agree, and a document has
 * the same pages where the font is not installed.
 *
 * Line grid (w:docGrid of a type, a section's; without a type it says nothing). Every line takes whole steps of the grid
 * (`linePitch`): as many as its text needs, at least as many as its multiple asks for (1.5 lines of a grid of 18 pt are
 * 27 pt high), and its text stands in the middle. "At least" is taken after that, an exact height is not touched. The
 * grid is for all text of the section, Latin too, with its footnotes and text boxes (also those in table cells). Not in
 * it: headers and footers, paragraphs that say so (w:snapToGrid), and table cells, but for documents with
 * w:adjustLineHeightInTable. What is empty below the text of a line may be past the foot of the page. With the type
 * `linesAndChars` each character is wider by w:charSpace, in table cells too; the cells of `snapToChars` are not laid out.
 *
 * Where lines end. Chinese and Japanese lines end between any two characters, but for the signs no line begins or ends
 * with (small kana are among them only where the document says so: w:strictFirstAndLastChars). Korean ones end at spaces,
 * unless the paragraph turns that off (w:wordWrap 0): then between any two syllables. What is Korean: Hangul, and all
 * East Asian characters in text whose language is Korean. A paragraph that turns it off has its Latin words cut too, not
 * in Korean text. (Word does that to one of Latin text alone as well; here such a paragraph is left as it is.)
 *
 * Gaps. Between an East Asian letter and a Latin letter (w:autoSpaceDE) or a digit (w:autoSpaceDN) stands a gap, unless
 * the paragraph turns it off: half of the average width of a character in the font of the text before it, which is a
 * quarter of the size in East Asian fonts. None beside punctuation, signs, full-width letters and spaces. Which
 * characters have one (`LETTER`, `WESTERN`) is what Word did with some 450 of them. It is no character, and none is left
 * where a line ends at it. (Programs that read a PDF take it for a space, in those of Word too.)
 *
 * Justified lines. The room left goes to the spaces first, up to half of their width more. Then the gaps grow to twice
 * their width. What is still left is shared by all of them and all East Asian characters alike. Korean lines stretch
 * their spaces only. In a distributed paragraph every character of such a line has its share, Latin and Korean too, and
 * one that is alone stands in the middle.
 *
 * Where Word makes the spaces of a line narrower for one more word (from Word 2013 on), one more character is taken into it
 * as well: each space gives up to a quarter of its width, then each gap up to half, also the gap that the end of the line
 * takes away. It is taken where that asks for a smaller share of what they can give than the line without it would take of
 * what it has room for: half of each space, all of each gap, and 1.45 % of the size for each East Asian character that is
 * not Korean (for every character in a distributed paragraph). In the PDF only: a browser has no such lines.
 */
import { fontFamilies } from '../fonts'
import { dict } from '../dict'
import { eaChar, scriptParts, STAYS, type ScriptPart } from './scripts'
import type { ParaStyle, RunStyle } from './types'

/** above and below the baseline, of the size */
export interface EaMetrics {
  asc: number
  desc: number
}

/** the ascent and descent of fonts (their names as `keyOf` has them) */
const FACES: [asc: number, desc: number, names: string][] = [
  [0.8594, 0.1406, 'msmincho msgothic mspmincho mspgothic msuigothic ms明朝 msゴシック msp明朝 mspゴシック simsun nsimsun simsun-extb 宋体 新宋体 simhei 黑体 fangsong fangsong_gb2312 仿宋 仿宋_gb2312 kaiti kaiti_gb2312 楷体 楷体_gb2312'],
  [0.8584, 0.1416, 'batang batangche gulim gulimche dotum dotumche gungsuh gungsuhche 바탕 바탕체 굴림 굴림체 돋움 돋움체 궁서 궁서체'],
  [0.8799, 0.2222, 'yumincho yugothic 游明朝 游ゴシック'],
  [1.079, 0.251, 'yugothicui microsoftyaheilight'],
  [1.0581, 0.2617, 'microsoftyahei 微软雅黑'],
  [1.016, 0.254, 'microsoftyaheiui'],
  [1.0884, 0.2417, 'malgungothic malgungothicsemilight 맑은고딕'],
  [1.0601, 0.4399, 'meiryo メイリオ'],
  [1.06, 0.21, 'meiryoui'],
  [0.8101, 0.2319, 'dengxian 等线'],
  [0.8008, 0.1992, 'mingliu pmingliu mingliu_hkscs mingliu-extb pmingliu-extb mingliu_hkscs-extb 細明體 新細明體 細明體_hkscs'],
  [1.076, 0.254, 'microsoftjhenghei 微軟正黑體'],
  [1.007, 0.318, 'stzhongsong 华文中宋'],
  [0.8, 0.26, 'stliti 华文隶书'],
  [0.8, 0.234, 'sthupo stxinwei 华文琥珀 华文新魏'],
  [0.802, 0.289, 'stxingkai 华文行楷'],
  [1.06, 0.34, 'songtisc songtitc pingfangsc pingfangtc pingfanghk'],
  [0.88, 0.12, 'hiraginosans hiraginosansgb hiraginokakugothicpro hiraginokakugothicpron hiraginominchopro hiraginominchopron hiraginomarugothicpro hiraginomarugothicpron'],
  [0.9, 0.3, 'applesdgothicneo'],
  [1.069, 0.271, 'arialunicodems'],
  [1.16, 0.288, 'notosanscjkjp notosanscjkkr notosanscjksc notosanscjktc notosansjp notosanskr notosanssc notosanstc sourcehansans sourcehansansjp sourcehansanskr sourcehansanssc sourcehansanstc'],
]
/** other fonts for East Asian text: by their names, which are in its script or begin as those of their makers do */
const OTHERS = /[\u3041-\u30ff\u3400-\u9fff\uac00-\ud7a3]|^(hg(p|s)?(mincho|gothic|soei|maru|gyosho|kyokasho|seikai)|fz[a-z]{2}|hy(gothic|gungso|graphic|headline|myeongjo|post|shortsamul|sinmyeongjo)|st(song|kaiti|fangsong|heiti|xihei|caiyun)|heiti|kaititc|kaitisc|noto(sans|serif)(mono)?cjk|notoserif(jp|kr|sc|tc)|sourcehan|kozuka|bizud|uddigi|nanum|ipa(ex)?p?(mincho|gothic)|lisu|youyuan|dfkai)/
/** of a font that is in no list: that of most (a square, the baseline at 0.86 of it) */
const USUAL: [number, number] = [0.8594, 0.1406]

const faces: Record<string, [number, number] | undefined> = dict(Object.fromEntries(FACES.flatMap(([asc, desc, names]) => names.split(' ').map((n) => [n, [asc, desc] as [number, number]]))))
/** a font's name without its spaces, full-width letters as usual ones ("ＭＳ 明朝") */
const keyOf = (name: string) => name.normalize('NFKC').toLowerCase().replace(/\s+/g, '')

const lineOf = ([asc, desc]: [number, number]): EaMetrics => ({ asc: asc + 0.15 * (asc + desc), desc: desc + 0.15 * (asc + desc) })
const HAN = lineOf(USUAL)
const HANGUL = lineOf(faces.malgungothic!)

const known = new Map<string, EaMetrics | undefined>()

/** What a font (a CSS list: the first of it) gives a line of its text; undefined: it is no font for East Asian text. */
export function eaFont(font: string | undefined): EaMetrics | undefined {
  if (!font) return undefined
  if (known.has(font)) return known.get(font)
  const key = keyOf(fontFamilies(font)[0] ?? '')
  // (its light and bold faces have the same)
  const face = faces[key] ?? faces[key.replace(/(ultra|extra|demi|semi)?(light|bold)$|medium$|regular$/, '')] ?? (OTHERS.test(key) ? USUAL : undefined)
  const out = face && lineOf(face)
  known.set(font, out)
  return out
}

/** the ascent and descent themselves, of what they give a line */
export const ownFace = ({ asc, desc }: EaMetrics): EaMetrics => {
  const more = (0.15 / 1.3) * (asc + desc)
  return { asc: asc - more, desc: desc - more }
}

export const hangul = /[\u1100-\u11ff\u3130-\u318f\ua960-\ua97f\uac00-\ud7ff]/

/** a part of a run's text of one look, `ea`: whose lines are those of an East Asian font */
export interface LinePart extends ScriptPart {
  ea?: EaMetrics
}

/**
 * `scriptParts`, each part with one font for the height of its lines. Undefined: all of the text is one part, and that
 * of no East Asian font. `usual`: the font of text that says none.
 */
export function lineParts(text: string, s: RunStyle, usual?: string): LinePart[] | undefined {
  const parts = scriptParts(text, s)
  const any = eaChar.test(text)
  if (!any && !(parts ?? [{ s }]).some((p) => eaFont(p.s.font ?? usual))) return parts
  const out: LinePart[] = []
  for (const p of parts ?? [{ from: 0, to: text.length, s }]) {
    const ea = eaFont(p.s.font ?? usual)
    if (ea || !any) {
      out.push(ea ? { ...p, ea } : p)
      continue
    }
    // (characters its font has not)
    let last: LinePart | undefined
    let at = p.from
    for (const ch of text.slice(p.from, p.to)) {
      const line = last && STAYS.test(ch) ? last.ea : hangul.test(ch) ? HANGUL : eaChar.test(ch) ? HAN : undefined
      if (last && last.ea === line) last.to = at + ch.length
      else out.push((last = { from: at, to: at + ch.length, s: p.s, ...(line ? { ea: line } : {}) }))
      at += ch.length
    }
  }
  return out
}

/**
 * what has a gap beside Latin letters: ideographs (but those of extension A), kana, Hangul, and units in one square (㎡,
 * ㌔); not the signs among them (々, 〇, ー, ゝ)
 */
const LETTER = '\\u1100-\\u11ff\\u3004\\u3031-\\u3035\\u3041-\\u3098\\u309f-\\u30fa\\u30ff\\u3105-\\u318e\\u3300-\\u33ff\\u4e00-\\u9fff\\ua960-\\ua97f\\uac00-\\ud7fb\\uf900-\\ufaff\\uff66-\\uff9f\\u{20000}-\\u{3ffff}'

/** whether a text is Korean, by its language (that of its run, else the document's) */
export const isKorean = (lang: string | undefined): boolean => /^ko\b/i.test(lang ?? '')

/** an East Asian character no line ends beside but at a space, unless the paragraph turns that off (w:wordWrap 0) */
export const inWord = (ch: string, korean: boolean | undefined): boolean => !!korean || hangul.test(ch)

/** what they have it beside: digits and letters, ª º µ ⁿ and letters as signs (ℓ, Ω) too; not ℃, №, ² nor Roman numerals of one character */
const WESTERN = '[0-9\\u00aa\\u00ba\\u2071\\u207f]|(?![\\u2150-\\u218f\\uff00-\\uffef])(?=[\\p{Lu}\\p{Ll}\\p{Lt}])[\\p{sc=Latin}\\p{sc=Greek}\\p{sc=Cyrillic}\\u00b5\\u2100-\\u214f]'
const meeting = new RegExp(`(?:[${LETTER}]\\p{M}*(?=(${WESTERN}))|(${WESTERN})\\p{M}*(?=[${LETTER}]))`, 'gu')

/** a gap between two characters of texts that follow one another: after which (`part`, `at`: where it begins), and which has it before it */
export interface Gap {
  part: number
  at: number
  /** the place after it: in the same part, or at the start of a later one */
  next: [part: number, at: number]
}

/**
 * The gaps between East Asian text and Latin letters or digits in the texts of a paragraph (undefined: an object, which
 * has none beside it). Nothing where there are none.
 */
export function gapsIn(texts: (string | undefined)[], ps: ParaStyle): Gap[] | undefined {
  const [de, dn] = [ps.autoSpaceDE !== false, ps.autoSpaceDN !== false]
  if ((!de && !dn) || !texts.some((t) => t && eaChar.test(t))) return undefined
  const out: Gap[] = []
  const on = (m: RegExpMatchArray) => (/[0-9]/.test(m[1] ?? m[2]) ? dn : de)
  /** the end of the text before: where its last character with its marks begins, and in which part */
  let tail: { text: string; part: number; at: number } | undefined
  texts.forEach((text, part) => {
    if (text === undefined) tail = undefined
    if (!text) return
    if (tail) {
      const m = [...(tail.text + /^../su.exec(`${text} `)![0]).matchAll(meeting)].find((m) => m.index + m[0].length === tail!.text.length)
      if (m && on(m)) out.push({ part: tail.part, at: tail.at + m.index, next: [part, 0] })
    }
    for (const m of text.matchAll(meeting)) if (on(m)) out.push({ part, at: m.index, next: [part, m.index + m[0].length] })
    const last = /\P{M}\p{M}*$/u.exec(text)
    tail = last ? { text: last[0], part, at: last.index } : undefined
  })
  return out.length ? out : undefined
}

/** half of the average width of a character (OS/2 xAvgCharWidth), of the size */
const HALF_WIDTHS: Record<string, number | undefined> = dict({
  aptos: 0.28, arial: 0.2207, arialnarrow: 0.181, bookantiqua: 0.223, bookmanoldstyle: 0.246, calibri: 0.2605, calibrilight: 0.2605, cambria: 0.3076, candara: 0.261,
  century: 0.232, centurygothic: 0.243, centuryschoolbook: 0.232, consolas: 0.275, constantia: 0.271, corbel: 0.265, couriernew: 0.3, garamond: 0.194, georgia: 0.22,
  gillsansmt: 0.204, helvetica: 0.2207, palatinolinotype: 0.223, tahoma: 0.222, timesnewroman: 0.2004, trebuchetms: 0.227, verdana: 0.254,
})

/** how wide a gap is after a character in this font (a CSS list), of the size: a quarter where the font is not known */
export const gapWidth = (font: string | undefined): number => HALF_WIDTHS[keyOf(fontFamilies(font ?? '')[0] ?? '')] ?? 0.25
