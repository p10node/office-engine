/** The numbers of a slide's auto-numbered lists: counted by the parser, and by the editor while a text is typed. */

import { dict } from '../dict'

/** the schemes a file may name (`ST_TextAutonumberScheme`) */
const SCHEMES = new Set(
  [
    ...['alphaLc', 'alphaUc', 'arabic', 'romanLc', 'romanUc'].flatMap((k) => ['ParenBoth', 'ParenR', 'Period'].map((end) => k + end)),
    ...['arabicPlain', 'circleNumDbPlain', 'circleNumWdBlackPlain', 'circleNumWdWhitePlain', 'arabicDbPeriod', 'arabicDbPlain', 'arabic1Minus', 'arabic2Minus', 'hebrew2Minus'],
    ...['ea1ChsPeriod', 'ea1ChsPlain', 'ea1ChtPeriod', 'ea1ChtPlain', 'ea1JpnChsDbPeriod', 'ea1JpnKorPlain', 'ea1JpnKorPeriod'],
    ...['thaiAlpha', 'thaiNum', 'hindiAlpha', 'hindiNum'].flatMap((k) => ['Period', 'ParenR', 'ParenBoth'].map((end) => k + end)),
    'hindiAlpha1Period',
  ].filter((x) => !/^hindi(?:Alpha|Num)ParenBoth$|^hindiAlphaParenR$/.test(x)),
)
export const isAutoType = (type: unknown): type is string => SCHEMES.has(type as string)

/** whether `mark` can be the mark of a list item: one character that is seen, in any font (those of private use are signs of a symbol font only) */
export const isMark = (mark: unknown): mark is string => typeof mark === 'string' && /^[^\p{Cc}\p{Cs}\p{Co}\p{Z}\p{M}\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff\ufff0-\uffff]$/u.test(mark)

function romanize(n: number): string {
  // (as PowerPoint, an m for each thousand, up to 32,767, the largest number a list may start at, and the items after it.
  // But the number comes straight from the file, up to 2^31)
  if (!(n > 0 && n < 40_000)) return String(n)
  const map: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]
  let s = ''
  for (const [v, r] of map) while (n >= v) (s += r), (n -= v)
  return s
}

/** ① to ⑳, then plain digits; those of Wingdings (`black`, `white`: ❶, ①) go to 10 and begin again */
const circled = (type: string, n: number) =>
  type.startsWith('circleNumWd') && n > 0 ? String.fromCharCode((type.includes('Black') ? 0x2776 : 0x2460) + ((n - 1) % 10))
  : n >= 1 && n <= 20 ? String.fromCharCode(0x2460 + n - 1)
  : String(n)

/** the digits of another script, from its zero */
const digits = (zero: number, n: number) => String(n).replace(/\d/g, (d) => String.fromCharCode(zero + Number(d)))

/**
 * Numbers as East Asian lists write them, 一, 十, 十一, 二十一, up to where PowerPoint begins to write digit by digit
 * (二一, 一○○): simplified Chinese at 100, traditional at 20, Japanese and Korean at 10
 */
function hanNumber(type: string, n: number): string {
  if (!(n > 0 && Number.isInteger(n))) return String(n)
  const d = '○一二三四五六七八九'
  if (n >= (type.startsWith('ea1Chs') ? 100 : type.startsWith('ea1Cht') ? 20 : 10)) return String(n).replace(/\d/g, (c) => d[Number(c)])
  const tens = Math.floor(n / 10)
  return (tens ? (tens > 1 ? d[tens] : '') + '十' : '') + (n % 10 ? d[n % 10] : '')
}

/** the letters each alphabet of the schemes counts with, as PowerPoint has them */
const LETTERS: [scheme: string, letters: string][] = [
  ['alphaLc', 'abcdefghijklmnopqrstuvwxyz'],
  ['alphaUc', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'],
  ['thaiAlpha', 'กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ'],
  ['hindiAlpha1', 'कखगघङचछजझञटठडढणतथदधनपफबभमयरलळवशषसह'],
  ['hindiAlpha', 'अआइईउऊऋऌऍऎएऐऑऒओऔ'],
  ['arabic1Minus', 'أبتثجحخدذرزسشصضطظعغفقكلمنهوي'],
  ['arabic2Minus', 'أبجدهوزحطيكلمنسعفصقرشتثخذضغظ'],
  ['hebrew2', 'אבגדהוזחטיכלמנסעפצקרשת'],
]
const lettersOf = (type: string) => LETTERS.find(([scheme]) => type.startsWith(scheme))?.[1]

/**
 * The letter of number `n`; after the last one they are doubled (aa, bb), then written three times. Hebrew puts one more
 * of its last letter behind each instead. PowerPoint begins again after 780, with Arabic and Hebrew letters after 392.
 */
function letter(letters: string, n: number): string {
  if (!(n > 0 && Number.isInteger(n))) return String(n)
  const k = (n - 1) % (/^[\u0590-\u06ff]/.test(letters) ? 392 : 780)
  const c = letters[k % letters.length]
  const round = Math.floor(k / letters.length)
  return letters.startsWith('\u05d0') ? c + 'ת'.repeat(round) : c.repeat(round + 1)
}

/** a number in plain digits, for where no font has its own (a PDF without one) */
export function plainNumber(text: string, type: string): string {
  const letters = lettersOf(type)
  // (the number the letters stand for: the letter, and how many follow it)
  if (letters) text = text.replace(/\p{L}+/u, (s) => String((s.length - 1) * letters.length + letters.indexOf(s[0]) + 1))
  return text
    .replace(/[\u2776-\u277f]/g, (c) => String(c.charCodeAt(0) - 0x2776 + 1))
    .replace(/[\u0e50-\u0e59]/g, (c) => String(c.charCodeAt(0) - 0x0e50))
    .replace(/[\u0966-\u096f]/g, (c) => String(c.charCodeAt(0) - 0x0966))
    .normalize('NFKC')
}

export function autoNum(type: string, n: number): string {
  const letters = lettersOf(type)
  let core = String(n)
  if (letters) core = letter(letters, n)
  else if (type.startsWith('romanLc')) core = romanize(n)
  else if (type.startsWith('romanUc')) core = romanize(n).toUpperCase()
  else if (type.startsWith('circleNum')) core = circled(type, n)
  else if (type.startsWith('arabicDb')) core = digits(0xff10, n)
  else if (type.startsWith('thaiNum')) core = digits(0x0e50, n)
  else if (type.startsWith('hindiNum')) core = digits(0x0966, n)
  else if (type.startsWith('ea1')) core = hanNumber(type, n)
  if (type.endsWith('ParenBoth')) return `(${core})`
  if (type.endsWith('ParenR')) return `${core})`
  if (type.endsWith('DbPeriod')) return `${core}．`
  if (type.endsWith('Period')) return `${core}.`
  if (type.endsWith('Minus')) return `${core}-`
  return core
}

/**
 * Counts the paragraphs of one text, in order: the call gives the number of an auto-numbered one (`auto`), and nothing
 * for any other. A list goes on while its level keeps the scheme and `startAt`. A paragraph without a number ends the
 * lists at its level and below; `plain` (it has no bullet at all) does so also when it has no `text`. A paragraph with
 * no `text` is not counted; what it is told is the number it gets once it has some. `next`: that number of the paragraph
 * that comes next at `lvl`; `startFor`: the `startAt` with which it is `n` (that of the list there, where it goes on in it).
 */
export function listCounter() {
  const lists: ({ n: number; type: string; startAt: number } | undefined)[] = []
  const next = (lvl: number, auto: { type: string; startAt: number }) => {
    const at = lists[lvl]
    return at && at.type === auto.type && at.startAt === auto.startAt ? at.n + 1 : auto.startAt
  }
  const count = ({ lvl, auto, plain, text }: { lvl: number; auto?: { type: string; startAt: number }; plain: boolean; text: boolean }): string | undefined => {
    if (!auto) {
      if (plain || text) for (let d = lvl; d < 9; d++) lists[d] = undefined
      return undefined
    }
    const n = next(lvl, auto)
    if (text) {
      lists[lvl] = { n, type: auto.type, startAt: auto.startAt }
      for (let d = lvl + 1; d < 9; d++) lists[d] = undefined
    }
    return autoNum(auto.type, n)
  }
  const startFor = (lvl: number, type: string, n: number) => {
    const at = lists[lvl]
    return at?.type === type && at.n + 1 === n ? at.startAt : n
  }
  return Object.assign(count, { next, startFor })
}

/** the kinds of number a list of a page or a document has (a `w:numFmt`), as a slide numbers so */
export const AUTO_TYPES: Record<string, string> = dict({ decimal: 'arabicPeriod', decimalZero: 'arabicPeriod', lowerLetter: 'alphaLcPeriod', upperLetter: 'alphaUcPeriod', lowerRoman: 'romanLcPeriod', upperRoman: 'romanUcPeriod' })
