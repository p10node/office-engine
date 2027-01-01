/**
 * The kinds of number of OpenDocument (`style:num-format`): those LibreOffice offers, by the text it writes for each
 * (i18npool's defaultnumberingprovider.cxx: the first numbers of the kind), as a `w:numFmt` of WordprocessingML and,
 * where DrawingML has one, an `a:buAutoNum` scheme. Shared by the .odt and .odp converters.
 */

/** the scheme of `a:buAutoNum` without its punctuation */
type Auto = 'arabic' | 'alphaLc' | 'alphaUc' | 'romanLc' | 'romanUc' | 'arabicDb' | 'ea1Chs' | 'ea1JpnKor' | 'circleNumDb' | 'thaiAlpha' | 'thaiNum' | 'hindiAlpha1' | 'hindiNum' | 'hebrew2' | 'arabic1' | 'arabic2'

/** [num-format, w:numFmt, scheme (none: DrawingML has no such numbers)] */
const KINDS: [string, string, Auto?][] = [
  ['1', 'decimal', 'arabic'],
  ['a', 'lowerLetter', 'alphaLc'],
  ['A', 'upperLetter', 'alphaUc'],
  ['i', 'lowerRoman', 'romanLc'],
  ['I', 'upperRoman', 'romanUc'],
  ['aaa', 'lowerLetter', 'alphaLc'],
  ['AAA', 'upperLetter', 'alphaUc'],
  ['01, 02, 03, ...', 'decimalZero'],
  ['001, 002, 003, ...', 'decimalZero'],
  ['0001, 0002, 0003, ...', 'decimalZero'],
  ['00001, 00002, 00003, ...', 'decimalZero'],
  ['1st', 'ordinal'],
  ['One', 'cardinalText'],
  ['First', 'ordinalText'],
  ['*, †, ‡, §, **, ††, ...', 'chicago'],
  ['①, ②, ③, ...', 'decimalEnclosedCircle', 'circleNumDb'],
  ['１, ２, ３, ...', 'decimalFullWidth', 'arabicDb'],
  // (101 is 一百零一 in LibreOffice: `chineseCounting` would be 一○一, `chineseCountingThousand` 一百〇一)
  ['一, 二, 三, ...', 'taiwaneseCountingThousand', 'ea1Chs'],
  ['一, 二, 三, ... (ko)', 'koreanDigital2', 'ea1JpnKor'],
  ['壹, 贰, 叁, ...', 'chineseLegalSimplified'],
  ['壹, 貳, 參, ...', 'ideographLegalTraditional'],
  ['壱, 弐, 参, ...', 'japaneseLegal'],
  ['甲, 乙, 丙, ...', 'ideographTraditional'],
  ['子, 丑, 寅, ...', 'ideographZodiac'],
  ['ア, イ, ウ, ...', 'aiueoFullWidth'],
  ['ｱ, ｲ, ｳ, ...', 'aiueo'],
  ['イ, ロ, ハ, ...', 'irohaFullWidth'],
  ['ｲ, ﾛ, ﾊ, ...', 'iroha'],
  ['일, 이, 삼, ...', 'koreanCounting'],
  ['일, 이, 삼, ... (ko-x-digital)', 'koreanDigital'],
  ['하나, 둘, 셋, ...', 'koreanLegal'],
  ['ㄱ, ㄴ, ㄷ, ...', 'chosung'],
  ['가, 나, 다, ...', 'ganada'],
  // (Word has no circled Hangul: the plain letters)
  ['㉠, ㉡, ㉢, ...', 'chosung'],
  ['㉮, ㉯, ㉰, ...', 'ganada'],
  ['أ, ب, ت, ...', 'arabicAlpha', 'arabic1'],
  ['ا, ب, ج, ...', 'arabicAbjad', 'arabic2'],
  ['١, ٢, ٣, ...', 'decimal'],
  ['۱, ۲, ۳, ...', 'decimal'],
  ['१, २, ३, ...', 'hindiNumbers', 'hindiNum'],
  // (the letters are consonants, whatever the name says: see `ALPHABETS` of docx/numbering.ts)
  ['क, ख, ग, ...', 'hindiVowels', 'hindiAlpha1'],
  ['ก, ข, ค, ...', 'thaiLetters', 'thaiAlpha'],
  ['א, ב, ג, ...', 'hebrew2', 'hebrew2'],
  ['א, י, ק, ...', 'hebrew1'],
  // (no scheme of Word or PowerPoint: Western digits)
  ['ក, ខ, គ, ...', 'decimal'],
  ['ກ, ຂ, ຄ, ...', 'decimal'],
  ['ཀ, ཁ, ག, ...', 'decimal'],
  ['က, ခ, ဂ, ...', 'decimal'],
  ['آ, ب, پ, ...', 'decimal'],
  ['Α, Β, Γ, ... (gr)', 'decimal'],
  ['α, β, γ, ... (gr)', 'decimal'],
  ['А, Б, .., Аа, Аб, ... (ru)', 'russianUpper'],
  ['а, б, .., аа, аб, ... (ru)', 'russianLower'],
  ['Native Numbering', 'decimal'],
]

/** the first two numbers, and which Korean numbering of the two that look alike */
const keyOf = (f: string) => f.split(',', 2).map((s) => s.trim()).join(',') + (/\((ko[\w-]*)\)\s*$/.exec(f)?.[1] ?? '')

const BY_KEY = new Map<string, (typeof KINDS)[number]>()
for (const k of KINDS) for (const key of [keyOf(k[0]), k[0].split(',', 1)[0]]) if (!BY_KEY.has(key)) BY_KEY.set(key, k)

const kindOf = (f: string) => (f.length > 100 ? undefined : (BY_KEY.get(keyOf(f)) ?? BY_KEY.get(f.split(',', 1)[0].trim())))

/** the w:numFmt of a num-format ('' is no number) */
export function numFmt(f: string | undefined): string {
  if (f === undefined) return 'decimal'
  if (f === '') return 'none'
  const kind = kindOf(f)
  if (kind) return kind[1]
  if (/^0+1\b/.test(f)) return 'decimalZero'
  if (/^1st/i.test(f)) return 'ordinal'
  if (/^one\b/i.test(f)) return 'cardinalText'
  if (/^first\b/i.test(f)) return 'ordinalText'
  if (/^a\b/.test(f)) return 'lowerLetter'
  if (/^A\b/.test(f)) return 'upperLetter'
  return 'decimal'
}

/** the num-format a w:numFmt is written back as */
export const NUM_FORMAT = new Map<string, string>([['none', '']])
for (const [odf, word] of KINDS) if (!NUM_FORMAT.has(word)) NUM_FORMAT.set(word, odf)

/**
 * The `a:buAutoNum` type of a number with its prefix and suffix. A kind DrawingML has no scheme for is numbered in
 * digits, with the punctuation the list has: never without its numbers.
 */
export function autoNumType(f: string, prefix: string, suffix: string): string {
  let auto = kindOf(f)?.[2] ?? 'arabic'
  const paren = suffix.startsWith(')') || suffix.startsWith('）')
  const period = suffix.startsWith('.') || suffix.startsWith('．')
  // (these letters have one scheme each, with a dash)
  if (auto === 'hebrew2' || auto === 'arabic1' || auto === 'arabic2') {
    if (suffix.trim().startsWith('-')) return auto + 'Minus'
    auto = 'arabic'
  }
  switch (auto) {
    case 'circleNumDb':
      return 'circleNumDbPlain'
    case 'arabicDb':
    case 'ea1Chs':
    case 'ea1JpnKor':
      return auto + (period ? 'Period' : 'Plain')
    case 'hindiAlpha1':
      return 'hindiAlpha1Period'
    case 'hindiNum':
      return auto + (paren ? 'ParenR' : 'Period')
  }
  if (paren) return auto + (/[(（]$/.test(prefix) ? 'ParenBoth' : 'ParenR')
  return auto + (period || auto !== 'arabic' ? 'Period' : 'Plain')
}
