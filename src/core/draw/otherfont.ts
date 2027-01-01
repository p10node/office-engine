/**
 * Characters that no font file of a text's own font list has: set in another of the declared files that has them, as
 * Office and browsers take another font for them. Which one: the font Word takes where a file of it is there, else the
 * first declared one.
 */
import type { FontBook, TextMeasure } from '../font/book'
import { isHidden } from '../font/text'
import { cssFont, fontFamilies } from '../fonts'
import { isSymbolFont } from '../symbol'
import { stdCode } from './stdfont'
import type { Look } from './symbol'

/** the characters [from, to) of a text and the font list they are set in */
export interface FontPart {
  from: number
  to: number
  font: string
}

/**
 * What Word sets characters in that the text's font does not have: [first, last, beside a font with serifs, beside one
 * without]. Read from the fonts in PDFs of Word, for text in Times New Roman, Rockwell, Calibri and Century Gothic.
 */
const WORD: [number, number, string[], string[]?][] = [
  [0x530, 0x58f, ['Sylfaen']],
  [0x590, 0x8ff, ['Times New Roman'], ['Arial']],
  [0x900, 0x97f, ['Nirmala UI', 'Mangal'], ['Mangal', 'Nirmala UI']],
  [0xb80, 0xbff, ['Latha', 'Nirmala UI']],
  [0x980, 0xdff, ['Nirmala UI']],
  [0xe00, 0xe7f, ['Angsana New'], ['Leelawadee UI']],
  [0xe80, 0xeff, ['Leelawadee UI']],
  [0xf00, 0xfff, ['Microsoft Himalaya']],
  [0x1000, 0x109f, ['Myanmar Text']],
  [0x10a0, 0x10ff, ['Sylfaen']],
  [0x1100, 0x11ff, ['Batang'], ['Malgun Gothic']],
  [0x1200, 0x139f, ['Nyala']],
  [0x1780, 0x17ff, ['Leelawadee UI']],
  [0x2070, 0x25ff, ['Times New Roman', 'Cambria Math', 'Segoe UI Symbol'], ['Arial', 'Cambria Math', 'Segoe UI Symbol']],
  [0x2600, 0x2bff, ['Segoe UI Symbol', 'Cambria Math']],
  [0x2e80, 0x9fff, ['MS Mincho'], ['MS Gothic']],
  [0xac00, 0xd7ff, ['Batang'], ['Malgun Gothic']],
  [0xf900, 0xffef, ['MS Mincho'], ['MS Gothic']],
  [0x1d400, 0x1d7ff, ['Cambria Math']],
  [0x1f000, 0x1faff, ['Segoe UI Emoji', 'Segoe UI Symbol']],
  [0x20000, 0x323af, ['MS Mincho'], ['MS Gothic']],
]
const LETTERS = [['Cambria', 'Times New Roman'], ['Calibri', 'Arial']]

/** the families Word takes for `cp` beside text in the font list `font`, with what stands in for each */
function wordsChoice(cp: number, font: string): string[] {
  const plain = /serif/.test(font) && !/sans-serif\s*$/.test(font) ? 0 : 1
  const row = WORD.find(([a, b]) => cp >= a && cp <= b)
  const names = row ? ((plain ? row[3] : undefined) ?? row[2]) : LETTERS[plain]
  return names.flatMap((name) => fontFamilies(cssFont(name)!))
}

/** characters another font is not looked for: controls, the codes of a symbol font (they mean what that font says), and hyphens and a space the built-in font has under another code */
const settled = (cp: number) => cp < 0x20 || (cp >= 0xe000 && cp <= 0xf8ff) || cp === 0x2010 || cp === 0x2011 || cp === 0x202f

/** a character with its marks as it is set: composed (a character by itself is not changed, though Unicode has another for it) */
const composed = (text: string) => [...([...text].length > 1 ? text.normalize('NFC') : text)]

/** whether the built-in Helvetica has the character `text`, with its marks */
const builtIn = (text: string) => composed(text).every((c) => settled(c.codePointAt(0)!) || c === '?' || stdCode(c.codePointAt(0)!) !== 0x3f)

/** characters of `text` that are drawn as a question mark when nothing is done: those the built-in font does not have either */
export const undrawn = (text: string): string[] => clusters(text).flatMap(([a, b]) => composed(text.slice(a, b))).filter((c) => !builtIn(c))

const MARK = /^\p{M}/u
const flag = (cp: number) => cp >= 0x1f1e6 && cp <= 0x1f1ff

/** what is drawn as one: a character with its marks, an emoji with the ones joined to it, a flag */
function clusters(text: string): [number, number][] {
  const out: [number, number][] = []
  let flags = 0
  let before = 0
  for (let i = 0; i < text.length; ) {
    const cp = text.codePointAt(i)!
    const to = i + (cp > 0xffff ? 2 : 1)
    flags = flag(cp) ? flags + 1 : 0
    const with_ = i > 0 && (before === 0x200d || (flags > 0 && flags % 2 === 0) || (cp >= 0x1f3fb && cp <= 0x1f3ff) || isHidden(cp) || (cp >= 0x300 && MARK.test(String.fromCodePoint(cp))))
    if (with_) out[out.length - 1][1] = to
    else out.push([i, to])
    before = cp
    i = to
  }
  return out
}

/** the families found for characters, by the book and what was asked */
const found = new WeakMap<FontBook, Map<string, Promise<string | undefined>>>()

/** the family that draws all of `texts`, the characters `cp` among them being looked for */
function familyOf(book: FontBook, texts: string[], cp: number, font: string, { bold, italic }: Look): Promise<string | undefined> {
  const known = found.get(book) ?? new Map<string, Promise<string | undefined>>()
  found.set(book, known)
  const first = wordsChoice(cp, font)
  const look = [bold ? 'b' : '', italic ? 'i' : '', first[0]].join('\0')
  const lone = (t: string) => `none\0${look}\0${t}`
  // (what no font has is not looked for again in each word it is in)
  if (texts.length > 1 && texts.some((t) => known.has(lone(t)))) return Promise.resolve(undefined)
  const key = [look, ...texts].join('\0')
  let got = known.get(key)
  if (!got) {
    const own = fontFamilies(font)
    const rest = book.declared()
    // (Wingdings and the like last: what they have under a character is not always that character)
    const families = [...first.filter((f) => rest.includes(f)), ...rest.filter((f) => !isSymbolFont(f)), ...rest.filter(isSymbolFont)].filter((f) => !own.includes(f))
    known.set(key, (got = book.drawing(texts, [...new Set(families)], bold ? 700 : 400, !!italic)))
    if (texts.length === 1) void got.then((f) => f ?? known.set(lone(texts[0]), got!), () => {})
  }
  return got
}

/** letters of the scripts whose words mix plain letters with rare ones */
const MIXED = /^[\p{Script=Latin}\p{Script=Greek}\p{Script=Cyrillic}]/u

/**
 * `text` measured in the font list `font` (`m`) cut where some of it has to be set in another font, each part with the
 * list for it; undefined when nothing is to be done, or no declared file has what is missing. A character goes with its
 * marks, and the characters missing in a word go to one font where one has them all. Text in a font of which no file is
 * there stays in Helvetica but for the characters that one has not; a word with letters it has not goes whole.
 */
export async function otherFonts(book: FontBook, m: TextMeasure, text: string, font: string, look: Look): Promise<FontPart[] | undefined> {
  const file = !m.unsure.includes('font')
  if (!m.pieces.some((p) => (p.font ? p.run!.missing : file ? /[^\x00-\x20]/.test(text.slice(p.from, p.to)) : /[^\x00-\xff]/.test(text.slice(p.from, p.to))))) return undefined
  // where there is no glyph, by character
  const none = new Uint8Array(text.length)
  for (const p of m.pieces) {
    if (!p.font) none.fill(1, p.from, p.to)
    else if (p.run!.missing) p.run!.glyphs.forEach((g, i) => g || (none[p.from + p.run!.clusters[i]] = 1))
  }
  const all = clusters(text)
  const lacks = all.map(([a, b]) => {
    if (file || !none[a]) {
      for (let i = a; i < b; i++) if (none[i] && !settled(text.codePointAt(i)!)) return true
      return false
    }
    return !builtIn(text.slice(a, b))
  })
  if (!lacks.includes(true)) return undefined
  const fonts: (string | undefined)[] = all.map(() => undefined)
  /** the clusters `ks` set in one family, where one has them all */
  const give = async (ks: number[], by: number): Promise<boolean> => {
    const texts = [...new Set(ks.map((k) => text.slice(...all[k])))]
    const got = await familyOf(book, texts, text.codePointAt(all[by][0])!, font, look)
    if (got) for (const k of ks) fonts[k] = got
    return !!got
  }
  const drawn = all.flatMap(([a], k) => (/\s/.test(text[a]) ? [] : [k]))
  const plain = (k: number) => !file && lacks[k] && MIXED.test(text.slice(...all[k]))
  const letter = drawn.find(plain)
  if (letter !== undefined && (await give(drawn, letter))) return [{ from: 0, to: text.length, font: listed(fonts[letter]!, font) }]
  for (let k = 0; k < all.length; k++) {
    if (/\s/.test(text[all[k][0]])) continue
    const word = [k]
    while (k + 1 < all.length && !/\s/.test(text[all[k + 1][0]])) word.push(++k)
    const missing = word.filter((i) => lacks[i])
    if (!missing.length) continue
    const rare = word.find(plain)
    if (rare !== undefined && (await give(word, rare))) continue
    if (await give(missing, missing[0])) continue
    // (no font has all of them: those side by side, then each)
    for (let i = 0; i < missing.length; ) {
      const side = [missing[i++]]
      while (i < missing.length && missing[i] === side[side.length - 1] + 1) side.push(missing[i++])
      if (side.length === missing.length || !(await give(side, side[0]))) for (const one of side) await give([one], one)
    }
  }
  if (fonts.every((f) => !f)) return undefined
  const out: FontPart[] = []
  all.forEach(([from, to], k) => {
    const own = fonts[k] ? listed(fonts[k]!, font) : font
    const last = out[out.length - 1]
    if (last?.font === own) last.to = to
    else out.push({ from, to, font: own })
  })
  return out
}

const listed = (family: string, font: string) => `"${family.replace(/"/g, '')}", ${font}`
