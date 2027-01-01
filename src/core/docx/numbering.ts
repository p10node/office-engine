import type { Theme } from '../theme'
import { kid, kids, num, onOff, type XEl } from '../xml'
import { readPPr, readRPr } from './styles'
import type { ParaStyle, RunStyle } from './types'
import { dict } from '../dict'
import { thaiNumber } from '../thai'

export interface Level {
  start: number
  fmt: string
  text: string
  ps: ParaStyle
  rs: RunStyle
  isLgl: boolean
  suff: string
  /** the number ends at, or is centred on, the number position (w:lvlJc); none: it starts there */
  jc?: 'right' | 'center'
  restart?: number
  /** the paragraph style whose paragraphs are items of this level (the numbered headings) */
  style?: string
}

interface NumInstance {
  abstractId: string
  starts: Record<number, number>
  levels: Record<number, Level>
}

// Private-use bullet glyphs from Symbol/Wingdings fonts → Unicode
const BULLETS: Record<string, string> = dict({
  '\uF0B7': '•', '\uF0A7': '▪', '\uF0A8': '□', '\uF0FC': '✓', '\uF0D8': '➢', '\uF076': '❖', '\uF0E0': '➔',
  '\uF06E': '■', '\uF071': '□', '\uF072': '❑', '\uF075': '◆', '\uF0E8': '➔', '\uF0F0': '⇨', '\uF0AE': '→',
  '\uF02D': '–', '\u00B7': '•', '\uF0BE': '—', '\uF06F': '○', '\uF09F': '•', '\uF0FE': '☑', o: '◦',
})

const JC: Record<string, 'right' | 'center'> = dict({ right: 'right', end: 'right', center: 'center' })

// a start value comes straight from the file (up to 2^31): past the last number Word has the marker is plain decimal, as
// markers beyond what the format can sensibly spell would be megabytes of text
const MAX_ROMAN = 32767

function roman(n: number): string {
  if (!(n > 0 && n <= MAX_ROMAN)) return String(n)
  const map: [number, string][] = [
    [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
    [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
  ]
  let s = ''
  for (const [v, r] of map) while (n >= v) (s += r), (n -= v)
  return s
}

function letters(n: number): string {
  if (n <= 0) return ''
  const ch = String.fromCharCode(97 + ((n - 1) % 26))
  return ch.repeat(Math.floor((n - 1) / 26) + 1)
}

/** the number that `formatNumber` writes as `text`: of the kinds a page, or Word's text for one, can have */
export function readNumber(text: string, fmt: string): number | undefined {
  const low = text.toLowerCase()
  let n = 0
  if (/^decimal/.test(fmt)) n = /^\d{1,5}$/.test(text) ? Number(text) : -1
  else if (/Letter$/.test(fmt)) n = (low.length - 1) * 26 + low.charCodeAt(0) - 96
  else for (let i = 0; i < low.length; i++) {
    const [a, b] = [ROMAN[low[i]], ROMAN[low[i + 1]] ?? 0]
    if (!a) return undefined
    n += a < b ? -a : a
  }
  return n >= 0 && n <= 32767 && formatNumber(n, fmt) === text ? n : undefined
}
const ROMAN: Record<string, number> = dict({ i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000 })

/** a sequence of letters / syllables that repeats as doubled marks (a, b … z, aa, bb …); `more`: what the letter has before it for each time instead */
function alphabetic(n: number, alpha: string | string[], more?: string): string {
  const chars = [...alpha]
  if (n <= 0) return String(n)
  const c = chars[(n - 1) % chars.length]
  return (more ?? c).repeat(Math.floor((n - 1) / chars.length)) + c
}

/** the digits of n written with another set of ten digits */
const positional = (n: number, digits: string) => (n < 0 ? String(n) : String(n).replace(/\d/g, (d) => [...digits][Number(d)]))

/** whether a one is left out before the unit 10 ** i, which the number begins with (`first`) or not: 十一 but 一百一十 */
type Bare = (i: number, first: boolean) => boolean
const CHINESE: Bare = (i, first) => i === 1 && first
/** 百十一, 千百, but 一万一千 */
const JAPANESE: Bare = (i, first) => i < 3 || (i === 3 && first)
/** 백십일, 천백, 만, but 만일천 */
const KOREAN: Bare = (i, first) => i < 3 || first

/**
 * A number as East Asian counting (十一, 一百零五, 二万…); past what is written out the number stays decimal. `d`: the
 * digits, from the zero that stands for places without one, where the kind writes that (一百零五; 백오); `u`: ten,
 * hundred, thousand, ten thousand; `bare`: where these have no one before them (none: 壱拾).
 */
function counting(n: number, d: string, u: string, bare: Bare = () => false): string {
  if (!(n > 0 && n < 1e8)) return String(n)
  const digits = [...d]
  if (digits.length < 10) digits.unshift('')
  const units = [...u]
  const big = units[3]
  const section = (v: number, top: boolean) => {
    let s = ''
    let zero = false
    for (let i = 3; i >= 0; i--) {
      const dg = Math.floor(v / 10 ** i) % 10
      if (dg === 0) {
        if (s) zero = true
        continue
      }
      if (zero) (s += digits[0]), (zero = false)
      s += (dg === 1 && i && bare(i, top && !s) ? '' : digits[dg]) + (i ? units[i - 1] : '')
    }
    return s
  }
  const hi = Math.floor(n / 10000)
  const lo = n % 10000
  if (!hi) return section(lo, true)
  return (hi === 1 && bare(4, true) ? '' : section(hi, false)) + big + (lo ? (lo < 1000 ? digits[0] : '') + section(lo, false) : '')
}

const ALPHABETS: Record<string, string | string[]> = dict({
  arabicAlpha: 'أبتثجحخدذرزسشصضطظعغفقكلمنهوي',
  arabicAbjad: 'أبجدهوزحطيكلمنسعفصقرشتثخذضظغ',
  thaiLetters: 'กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ',
  russianLower: 'абвгдежзиклмнопрстуфхцчшщыэюя',
  russianUpper: 'АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЫЭЮЯ',
  // (the vowels and the consonants: the format has the two names the wrong way round, in the lists of the standard as in Word)
  hindiConsonants: [...'अआइईउऊऋऌऍऎएऐऑऒओऔ', 'अं', 'अः'],
  hindiVowels: 'कखगघङचछजझञटठडढणतथदधनऩपफबभमयरऱलळऴवशषसह',
})
/** the signs of a kind that has one for each number, as far as they go */
const SIGNS: Record<string, string> = dict({
  decimalEnclosedCircle: '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳',
  decimalEnclosedCircleChinese: '①②③④⑤⑥⑦⑧⑨⑩',
  decimalEnclosedParen: '⑴⑵⑶⑷⑸⑹⑺⑻⑼⑽⑾⑿⒀⒁⒂⒃⒄⒅⒆⒇',
  decimalEnclosedFullstop: '⒈⒉⒊⒋⒌⒍⒎⒏⒐⒑⒒⒓⒔⒕⒖⒗⒘⒙⒚⒛',
  ideographEnclosedCircle: '㈠㈡㈢㈣㈤㈥㈦㈧㈨㈩',
  ideographTraditional: '甲乙丙丁戊己庚辛壬癸',
  // (戌 is the sign of the zodiac; Word has 戍 for it, which looks like it and means to guard a border)
  ideographZodiac: '子丑寅卯辰巳午未申酉戌亥',
})
/** those of a kind that begins again after its last one */
const ROUND: Record<string, string> = dict({
  aiueo: 'ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ',
  aiueoFullWidth: 'アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン',
  iroha: 'ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳヰﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼヱﾋﾓｾｽﾝ',
  irohaFullWidth: 'イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン',
  ganada: '가나다라마바사아자차카타파하',
  chosung: 'ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ',
})
const roundOf = (n: number, signs: string) => [...signs][(n - 1) % [...signs].length] ?? String(n)

const ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen']
const TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety']
const ORD: Record<string, string> = dict({ one: 'first', two: 'second', three: 'third', five: 'fifth', eight: 'eighth', nine: 'ninth', twelve: 'twelfth' })

/** English words for 1…999999 (undefined past it), as separate words and hyphenated tens */
function words(n: number): string[] | undefined {
  if (!(n > 0 && n <= 999999)) return undefined
  const below1000 = (v: number): string[] => {
    const out: string[] = []
    if (v >= 100) out.push(ONES[Math.floor(v / 100)], 'hundred')
    const r = v % 100
    if (r) out.push(r < 20 ? ONES[r] : TENS[Math.floor(r / 10)] + (r % 10 ? '-' + ONES[r % 10] : ''))
    return out
  }
  const th = Math.floor(n / 1000)
  return [...(th ? [...below1000(th), 'thousand'] : []), ...below1000(n % 1000)]
}
const capital = (s: string) => s.charAt(0).toUpperCase() + s.slice(1)

function ordinalWords(w: string[]): string {
  const last = w[w.length - 1]
  const dash = last.lastIndexOf('-')
  const base = last.slice(dash + 1)
  const o = ORD[base] ?? (base.endsWith('y') ? base.slice(0, -1) + 'ieth' : base + 'th')
  return [...w.slice(0, -1), last.slice(0, dash + 1) + o].join(' ')
}

const VI_ONES = ['', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín']
function vietnamese(n: number): string {
  if (n <= 0) return String(n)
  if (n === 1000) return 'một ngàn'
  const [h, t, u] = [Math.floor(n / 100), Math.floor(n / 10) % 10, n % 10]
  const tens = t === 0 ? (h && u ? 'lẻ' : '') : t === 1 ? 'mười' : VI_ONES[t] + ' mươi'
  const one = t && u === 5 ? 'lăm' : t > 1 && u === 1 ? 'mốt' : VI_ONES[u]
  return [h ? VI_ONES[h] + ' trăm' : '', tens, one].filter(Boolean).join(' ')
}

/** the names of 1 to 99 in Hindi, where each has one of its own, spelled as Word does */
const HINDI = (
  'एक दो तीन चार पाँच छः सात आठ नौ दस ग्यारह बारह तेरह चौदह पंद्रह सोलह सत्रह अठ्ठारह उन्नीस बीस ' +
  'इक्कीस बाईस तेईस चौबीस पच्चीस छब्बीस सत्ताईस अठ्ठाईस उन्तीस तीस इक्तीस बत्तीस तैंतीस चौंतीस पैंतीस छतीस सैंतीस अड़तीस उन्तालीस चालीस ' +
  'इक्तालीस बयालीस तैतालीस चवालीस पैंतालीस छियालीस सत्तालीस अड़तालीस उन्चास पचास इकावन बावन तिरपन चौवन पचपन छप्पन सत्तावन अठ्ठावन उनसठ साठ ' +
  'इकसठ बासठ तिरसठ चौंसठ पैंसठ छियासठ सड़सठ अड़सठ उनहत्तर सत्तर एकहत्तर बहत्तर तिहत्तर चौहत्तर पछत्तर छिहत्तर सतहत्तर अठहत्तर उन्नासी अस्सी ' +
  'इक्यासी बयासी तिरासी चौरासी पचासी छियासी सत्तासी अठ्ठासी नवासी नब्बे इक्यानवे बानवे तिरानवे चौरानवे पछानवे छ्यानवे सत्तानवे अठ्ठानवे निन्यानवे'
).split(' ')
function hindi(n: number): string {
  if (n <= 0) return String(n)
  const [th, h, rest] = [Math.floor(n / 1000), Math.floor(n / 100) % 10, n % 100]
  return [...(th ? [HINDI[th - 1], 'हजार'] : []), ...(h ? [HINDI[h - 1], 'सौ'] : []), ...(rest ? [HINDI[rest - 1]] : [])].join(' ')
}

/** the Korean names of things counted, which go to 99 */
const KOREAN_ONES = ['', '하나', '둘', '셋', '넷', '다섯', '여섯', '일곱', '여덟', '아홉']
const KOREAN_TENS = ['', '열', '스물', '서른', '마흔', '쉰', '예순', '일흔', '여든', '아흔']

const HEBREW = ['', 'א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ז', 'ח', 'ט']
const HEBREW_TENS = ['', 'י', 'כ', 'ל', 'מ', 'נ', 'ס', 'ע', 'פ', 'צ']
/** Hebrew numerals (gematria), a letter for each digit, as far as Word goes (392): 15 and 16 are written טו / טז */
function hebrew(n: number): string {
  if (n <= 0) return String(n)
  const rest = n % 100
  const low = rest === 15 ? 'טו' : rest === 16 ? 'טז' : HEBREW_TENS[Math.floor(rest / 10)] + HEBREW[rest % 10]
  return ['', 'ק', 'ר', 'ש'][Math.floor(n / 100)] + low
}

/** the last number of a kind: Word begins with the first one again behind it, also where the standard goes on */
const LAST: Record<string, number> = dict({
  lowerLetter: 780, upperLetter: 780, russianLower: 870, russianUpper: 870, arabicAlpha: 392, arabicAbjad: 392, thaiLetters: 1230,
  hindiVowels: 304, hindiConsonants: 304, hebrew1: 392, hebrew2: 392, chicago: 120, vietnameseCounting: 1000, hindiCounting: 9999,
})
/** 0 in the kinds that write a number out */
const ZERO: Record<string, string> = dict({
  chineseCountingThousand: '〇', taiwaneseCountingThousand: '零', chineseLegalSimplified: '零', ideographLegalTraditional: '零',
  japaneseCounting: '〇', japaneseLegal: '〇', koreanCounting: '영', thaiCounting: 'ศูนย์', hindiCounting: 'शून्य',
  vietnameseCounting: 'không', cardinalText: 'Zero', ordinalText: 'Zeroth',
})

/**
 * `n` as a number of the kind `fmt`, which is one of ST_NumberFormat (ECMA-376 Part 1, 17.18.59), as Word shows it. Where
 * that is not what the standard says: [MS-OI29500], 2.1.548, and the labels of Word 365 that the docx4j project measured
 * (github.com/plutext/docx4j-core-ts, test/number-formats). Where Word shows nothing, for 0 in Roman numbers and most
 * letters and from 10000 on in `japaneseDigitalTenThousand`, it is digits.
 */
export function formatNumber(n: number, fmt: string): string {
  // (a damaged file may begin a list at 1.5)
  n = Math.trunc(n)
  if (n === 0 && ZERO[fmt]) return ZERO[fmt]
  if (n > LAST[fmt]) n = ((n - 1) % LAST[fmt]) + 1
  switch (fmt) {
    case 'decimalZero': return n < 10 ? '0' + n : String(n)
    case 'upperRoman': return roman(n).toUpperCase()
    case 'lowerRoman': return roman(n)
    case 'upperLetter': return letters(n).toUpperCase()
    case 'lowerLetter': return letters(n)
    case 'ordinal': {
      const s = ['th', 'st', 'nd', 'rd']
      const v = n % 100
      return n + (s[(v - 20) % 10] || s[v] || s[0])
    }
    case 'cardinalText': {
      const w = words(n)
      return w ? capital(w.join(' ')) : String(n)
    }
    case 'ordinalText': {
      const w = words(n)
      return w ? capital(ordinalWords(w)) : String(n)
    }
    // (the two without "Thousand" are written digit by digit from 100 on: 九十九, 一○○, 一○一)
    case 'chineseCounting': case 'taiwaneseCounting': return n > 0 && n < 100 ? counting(n, '一二三四五六七八九', '十百千万', CHINESE) : positional(n, '○一二三四五六七八九')
    // (零 in the standard, 〇 in Word)
    case 'chineseCountingThousand': return counting(n, '〇一二三四五六七八九', '十百千万', CHINESE)
    case 'taiwaneseCountingThousand': return counting(n, '零一二三四五六七八九', '十百千萬', CHINESE)
    // (万 in the standard, 萬 in Word)
    case 'chineseLegalSimplified': return counting(n, '零壹贰叁肆伍陆柒捌玖', '拾佰仟萬')
    case 'ideographLegalTraditional': return counting(n, '零壹貳參肆伍陸柒捌玖', '拾佰仟萬')
    case 'japaneseCounting': return counting(n, '一二三四五六七八九', '十百千万', JAPANESE)
    case 'japaneseLegal': return counting(n, '壱弐参四伍六七八九', '拾百阡萬')
    case 'koreanCounting': case 'koreanLegal':
      return fmt === 'koreanLegal' && n > 0 && n < 100 ? KOREAN_TENS[Math.floor(n / 10)] + KOREAN_ONES[n % 10] : counting(n, '일이삼사오육칠팔구', '십백천만', KOREAN)
    case 'ideographDigital': case 'japaneseDigitalTenThousand': return positional(n, '〇一二三四五六七八九')
    case 'taiwaneseDigital': return positional(n, '○一二三四五六七八九')
    case 'koreanDigital': return positional(n, '영일이삼사오육칠팔구')
    case 'koreanDigital2': return positional(n, '零一二三四五六七八九')
    case 'thaiNumbers': return positional(n, '๐๑๒๓๔๕๖๗๘๙')
    case 'hindiNumbers': return positional(n, '०१२३४५६७८९')
    case 'decimalFullWidth': case 'decimalFullWidth2': return positional(n, '０１２３４５６７８９')
    case 'hebrew1': return hebrew(n)
    case 'hebrew2': return alphabetic(n, 'אבגדהוזחטיכלמנסעפצקרשת', 'ת')
    // (a stem and a branch, sixty pairs until the first one comes again)
    case 'ideographZodiacTraditional': return n > 0 ? roundOf(n, SIGNS.ideographTraditional) + roundOf(n, SIGNS.ideographZodiac) : String(n)
    case 'hindiCounting': return hindi(n)
    case 'thaiCounting': return n > 0 ? thaiNumber(n) : String(n)
    case 'chicago': return n > 0 ? '*†‡§'[(n - 1) % 4].repeat(Math.ceil(n / 4)) : String(n)
    case 'hex': return n >= 0 ? n.toString(16).toUpperCase() : String(n)
    case 'numberInDash': return `- ${n} -`
    case 'vietnameseCounting': return vietnamese(n)
    case 'none': return ''
    case 'bullet': return ''
    default:
      if (ROUND[fmt]) return roundOf(n, ROUND[fmt])
      return ALPHABETS[fmt] ? alphabetic(n, ALPHABETS[fmt]) : [...(SIGNS[fmt] ?? '')][n - 1] ?? String(n)
  }
}

export class Numbering {
  private abstracts = new Map<string, Record<number, Level>>()
  private nums = new Map<string, NumInstance>()
  private counters = new Map<string, number[]>()
  /** the levels of lists that began at the start they set themselves (`numId:ilvl`): they do once, and count on from there */
  private begun = new Set<string>()
  /** abstract list → the one it takes its levels from (numStyleLink → styleLink) */
  private linked = new Map<string, string>()

  constructor(root: XEl | undefined, theme: Theme) {
    if (!root) return
    const readLevels = (el: XEl) => {
      const out: Record<number, Level> = {}
      for (const l of kids(el, 'lvl')) {
        const ilvl = num(l.a.ilvl, 0)!
        out[ilvl] = {
          start: num(kid(l, 'start')?.a.val, 1)!,
          fmt: kid(l, 'numFmt')?.a.val ?? 'decimal',
          text: kid(l, 'lvlText')?.a.val ?? '',
          ps: readPPr(kid(l, 'pPr')).ps,
          rs: readRPr(kid(l, 'rPr'), theme),
          isLgl: !!onOff(kid(l, 'isLgl')),
          suff: kid(l, 'suff')?.a.val ?? 'tab',
          jc: JC[kid(l, 'lvlJc')?.a.val ?? ''],
          restart: num(kid(l, 'lvlRestart')?.a.val),
          style: kid(l, 'pStyle')?.a.val,
        }
      }
      return out
    }
    const styleLinks = new Map<string, string>()
    for (const a of kids(root, 'abstractNum')) {
      this.abstracts.set(a.a.abstractNumId, readLevels(a))
      const link = kid(a, 'styleLink')?.a.val
      if (link && !styleLinks.has(link)) styleLinks.set(link, a.a.abstractNumId)
    }
    // a list that takes its levels from a list style: the abstract list that defines the style (its counters are shared)
    for (const a of kids(root, 'abstractNum')) {
      const target = styleLinks.get(kid(a, 'numStyleLink')?.a.val ?? '')
      if (target === undefined || target === a.a.abstractNumId || Object.keys(this.abstracts.get(a.a.abstractNumId) ?? {}).length) continue
      this.linked.set(a.a.abstractNumId, target)
      this.abstracts.set(a.a.abstractNumId, this.abstracts.get(target) ?? {})
    }
    for (const n of kids(root, 'num')) {
      const inst: NumInstance = { abstractId: kid(n, 'abstractNumId')?.a.val ?? '', starts: {}, levels: {} }
      for (const o of kids(n, 'lvlOverride')) {
        const ilvl = num(o.a.ilvl, 0)!
        const so = num(kid(o, 'startOverride')?.a.val)
        if (so !== undefined) inst.starts[ilvl] = so
        const lvl = kid(o, 'lvl')
        if (lvl) Object.assign(inst.levels, readLevels({ n: 'x', a: {}, c: [{ ...lvl, a: { ...lvl.a, ilvl: String(ilvl) } }], t: '' }))
      }
      this.nums.set(n.a.numId, inst)
    }
  }

  reset() {
    this.counters.clear()
    this.begun.clear()
  }

  /** the counters as they stand, to be put back (`recount`) before the same paragraphs are numbered a second time */
  counted(): { counters: Map<string, number[]>; begun: Set<string> } {
    return { counters: new Map([...this.counters].map(([k, v]) => [k, v.slice()])), begun: new Set(this.begun) }
  }

  recount(kept: ReturnType<Numbering['counted']>) {
    this.counters = new Map([...kept.counters].map(([k, v]) => [k, v.slice()]))
    this.begun = new Set(kept.begun)
  }

  /**
   * First list instance whose level 0 is a bullet / a number, without overrides. Not one whose levels number
   * headings (`heading`: whether a paragraph style is one): an item put in it took a heading's number, and moved
   * those after it.
   */
  findList(kind: 'bullet' | 'number', heading: (style: string) => boolean = () => false): string | undefined {
    for (const [id, inst] of this.nums) {
      if (Object.keys(inst.starts).length) continue
      const levels = this.abstracts.get(this.linked.get(inst.abstractId) ?? inst.abstractId) ?? this.abstracts.get(inst.abstractId)
      const l0 = levels?.[0]
      if (!l0 || Object.values(levels!).some((l) => l.style !== undefined && heading(l.style))) continue
      if (kind === 'bullet' ? l0.fmt === 'bullet' : l0.fmt === 'decimal') return id
    }
    return undefined
  }

  ids(): { abstract: number; num: number } {
    const a = [...this.abstracts.keys()].map(Number).filter(Number.isFinite)
    const n = [...this.nums.keys()].map(Number).filter(Number.isFinite)
    return { abstract: a.length ? Math.max(...a) + 1 : 0, num: n.length ? Math.max(...n) + 1 : 1 }
  }

  level(numId: string, ilvl: number): Level | undefined {
    const inst = this.nums.get(numId)
    if (!inst) return undefined
    return inst.levels[ilvl] ?? this.abstracts.get(inst.abstractId)?.[ilvl]
  }

  /** the abstract list that holds the levels of a list (the one a list style defines, for a list that follows a style) */
  abstractOf(numId: string): string | undefined {
    const inst = this.nums.get(numId)
    return inst && (this.linked.get(inst.abstractId) ?? inst.abstractId)
  }

  /** Advances the counter for (numId, ilvl) and returns the marker text. */
  next(numId: string, ilvl: number): { text: string; level: Level; n: number; fmt: string } | undefined {
    const inst = this.nums.get(numId)
    const level = this.level(numId, ilvl)
    if (!inst || !level) return undefined
    // (the lists of one definition count together, those that set a start of their own too)
    const key = this.linked.get(inst.abstractId) ?? inst.abstractId
    let c = this.counters.get(key)
    if (!c) {
      c = []
      this.counters.set(key, c)
    }
    const startOf = (l: number) => inst.starts[l] ?? this.level(numId, l)?.start ?? 1
    const begins = (l: number) => {
      const at = `${numId}:${l}`
      return inst.starts[l] !== undefined && !this.begun.has(at) && !!this.begun.add(at)
    }
    c[ilvl] = begins(ilvl) || c[ilvl] === undefined ? startOf(ilvl) : c[ilvl] + 1
    // the deeper levels count again from their start, unless theirs says after which level (lvlRestart: 0 never, n
    // after level n or one above it); it was read and not used
    for (let d = ilvl + 1; d < 9; d++) {
      const after = this.level(numId, d)?.restart
      if (after === undefined || ilvl < after) c[d] = undefined as unknown as number
    }
    for (let d = 0; d < ilvl; d++) {
      if (c[d] !== undefined) continue
      begins(d)
      c[d] = startOf(d)
    }
    if (level.fmt === 'bullet') {
      const t = level.text
      return { text: BULLETS[t] ?? (t || '•'), level, n: c[ilvl], fmt: level.fmt }
    }
    const text = level.text.replace(/%(\d)/g, (_, d: string) => {
      const l = Number(d) - 1
      const lv = this.level(numId, l)
      const v = c![l] ?? startOf(l)
      // legal numbering: every number of the level, its own included, is Arabic
      return formatNumber(v, level.isLgl && lv?.fmt !== 'none' ? 'decimal' : lv?.fmt ?? 'decimal')
    })
    return { text, level, n: c[ilvl], fmt: level.isLgl && level.fmt !== 'none' ? 'decimal' : level.fmt }
  }
}
