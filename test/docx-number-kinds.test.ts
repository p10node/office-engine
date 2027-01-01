/**
 * The numbers of each kind a list, a note or a page can have (`w:numFmt`): those Word 365 shows, as the author of docx4j
 * measured them (github.com/plutext/docx4j-core-ts, test/number-formats). ECMA-376 (Part 1, 17.18.59) has the same
 * examples, but goes on otherwise in some kinds.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { formatNumber } from '../src/core/docx/numbering'
import { pageNumber } from '../src/core/docx/sections'
import type { Block } from '../src/core/docx/types'
import { NFC } from '../src/core/legacy/nfc'
import { opInsert } from '../src/react/edit/input'
import { docxToHtml, docxToMarkdown, docxToText } from '../src/react/file/text'
import { bareDocx, item, listParts, para, wordPart } from './docx-builder'
import { odtFile } from './odt-builder'
import { closeAll, open, zipOf } from './odt-check'

afterEach(closeAll)

const KINDS: [string, string][] = [
  ['japaneseLegal', '0 〇, 1 壱, 2 弐, 3 参, 8 八, 9 九, 10 壱拾, 11 壱拾壱, 12 壱拾弐, 18 壱拾八, 19 壱拾九, 20 弐拾, 21 弐拾壱, 99 九拾九, 100 壱百, 105 壱百伍, 1234 壱阡弐百参拾四, 10005 壱萬伍'],
  // (the names of things counted, which end at 99)
  ['koreanLegal', '0 0, 1 하나, 2 둘, 3 셋, 9 아홉, 10 열, 11 열하나, 12 열둘, 19 열아홉, 20 스물, 21 스물하나, 99 아흔아홉, 100 백, 105 백오, 1000 천'],
  ['koreanDigital2', '1 一, 2 二, 3 三, 8 八, 9 九, 10 一零, 11 一一, 20 二零, 105 一零五'],
  ['ideographEnclosedCircle', '1 ㈠, 2 ㈡, 3 ㈢, 9 ㈨, 10 ㈩, 11 11, 12 12, 100 100'],
  // (sixty pairs)
  ['ideographZodiacTraditional', '1 甲子, 2 乙丑, 3 丙寅, 10 癸酉, 11 甲戌, 12 乙亥, 13 丙子, 59 壬戌, 60 癸亥, 61 甲子, 62 乙丑, 63 丙寅'],
  ['hindiCounting', '0 शून्य, 1 एक, 2 दो, 3 तीन, 4 चार, 5 पाँच, 6 छः, 7 सात, 8 आठ, 9 नौ, 10 दस, 11 ग्यारह, 19 उन्नीस, 20 बीस, 21 इक्कीस, 100 एक सौ, 101 एक सौ एक, 999 नौ सौ निन्यानवे, 1000 एक हजार, 1905 एक हजार नौ सौ पाँच'],
  ['thaiCounting', '0 ศูนย์, 1 หนึ่ง, 2 สอง, 3 สาม, 4 สี่, 5 ห้า, 6 หก, 7 เจ็ด, 8 แปด, 9 เก้า, 10 สิบ, 11 สิบเอ็ด, 20 ยี่สิบ, 21 ยี่สิบเอ็ด, 99 เก้าสิบเก้า, 100 หนึ่งร้อย, 105 หนึ่งร้อยห้า'],
  ['chineseLegalSimplified', '0 零, 1 壹, 2 贰, 3 叁, 8 捌, 9 玖, 10 壹拾, 11 壹拾壹, 12 壹拾贰, 19 壹拾玖, 20 贰拾, 21 贰拾壹, 100 壹佰, 101 壹佰零壹, 10000 壹萬, 10005 壹萬零伍'],
  ['ideographLegalTraditional', '0 零, 1 壹, 2 貳, 3 參, 8 捌, 9 玖, 10 壹拾, 11 壹拾壹, 12 壹拾貳, 19 壹拾玖, 20 貳拾, 21 貳拾壹, 101 壹佰零壹, 10005 壹萬零伍'],
  // (no one before a ten, a hundred and a leading thousand; the Korean ten thousand has none either)
  ['japaneseCounting', '0 〇, 1 一, 9 九, 10 十, 11 十一, 19 十九, 20 二十, 21 二十一, 100 百, 105 百五, 111 百十一, 200 二百, 1000 千, 1100 千百, 2100 二千百, 10000 一万, 11000 一万一千, 11111 一万一千百十一'],
  ['koreanCounting', '0 영, 1 일, 9 구, 10 십, 11 십일, 20 이십, 100 백, 105 백오, 111 백십일, 200 이백, 1000 천, 1100 천백, 10000 만, 11000 만일천, 21000 이만일천'],
  ['taiwaneseDigital', '1 一, 9 九, 10 一○, 11 一一, 20 二○, 21 二一'],
  // (written out to 九十九, then digit by digit; 0 is the sign of zero)
  ['chineseCounting', '0 ○, 1 一, 9 九, 10 十, 11 十一, 19 十九, 20 二十, 21 二十一, 99 九十九, 100 一○○, 101 一○一, 110 一一○, 2027 二○二七'],
  ['taiwaneseCounting', '1 一, 9 九, 10 十, 11 十一, 19 十九, 20 二十, 21 二十一, 99 九十九, 100 一○○, 101 一○一, 110 一一○, 2027 二○二七'],
  // (these two to the end, each with its own zero and ten thousand; the standard has 零 for both)
  ['chineseCountingThousand', '0 〇, 10 十, 11 十一, 20 二十, 100 一百, 101 一百〇一, 110 一百一十, 1005 一千〇五, 1100 一千一百, 10000 一万, 10005 一万〇五, 32766 三万二千七百六十六'],
  ['taiwaneseCountingThousand', '0 零, 10 十, 11 十一, 20 二十, 100 一百, 101 一百零一, 110 一百一十, 1005 一千零五, 1100 一千一百, 10000 一萬, 10005 一萬零五, 32766 三萬二千七百六十六'],
  ['ideographTraditional', '1 甲, 4 丁, 9 壬, 10 癸, 11 11, 12 12'],
  ['ideographZodiac', '1 子, 11 戌, 12 亥, 13 13, 14 14'],
  ['decimalEnclosedCircle', '1 ①, 11 ⑪, 20 ⑳, 21 21'],
  ['decimalEnclosedCircleChinese', '1 ①, 10 ⑩, 11 11'],
  ['decimalEnclosedParen', '1 ⑴, 20 ⒇, 21 21'],
  ['decimalEnclosedFullstop', '1 ⒈, 20 ⒛, 21 21'],
  // (these begin again after the last one)
  ['aiueo', '1 ｱ, 45 ｦ, 46 ﾝ, 47 ｱ, 48 ｲ'],
  ['aiueoFullWidth', '1 ア, 45 ヲ, 46 ン, 47 ア, 48 イ'],
  ['iroha', '1 ｲ, 47 ｽ, 48 ﾝ, 49 ｲ, 50 ﾛ'],
  ['irohaFullWidth', '1 イ, 47 ス, 48 ン, 49 イ, 50 ロ'],
  ['chosung', '1 ㄱ, 14 ㅎ, 15 ㄱ, 29 ㄱ'],
  ['ganada', '1 가, 14 하, 15 가, 29 가'],
  // (the format has the two names the wrong way round: these are the vowels, with two signs of two characters)
  ['hindiConsonants', '1 अ, 2 आ, 3 इ, 7 ऋ, 8 ऌ, 16 औ, 17 अं, 18 अः, 19 अअ, 20 आआ, 35 अंअं, 36 अःअः, 37 अअअ'],
  ['hindiVowels', '1 क, 2 ख, 3 ग, 20 न, 21 ऩ, 22 प, 36 स, 37 ह, 38 कक, 39 खख, 74 हह, 75 ककक'],
  // (a letter for each digit)
  ['hebrew1', '1 א, 2 ב, 9 ט, 10 י, 11 יא, 15 טו, 16 טז, 17 יז, 20 כ, 21 כא, 100 ק, 115 קטו, 391 שצא'],
  // (the last letter stands for each time the letters were used up, before the one of the number)
  ['hebrew2', '1 \u05d0, 22 \u05ea, 23 \u05ea\u05d0, 24 \u05ea\u05d1, 44 \u05ea\u05ea, 45 \u05ea\u05ea\u05d0'],
  ['russianLower', '1 а, 25 щ, 26 ы, 27 э, 29 я, 30 аа, 31 бб'],
  ['russianUpper', '1 А, 25 Щ, 26 Ы, 27 Э, 29 Я, 30 АА, 31 ББ'],
  ['vietnameseCounting', '0 không, 1 một, 2 hai, 3 ba, 10 mười, 15 mười lăm, 21 hai mươi mốt, 100 một trăm, 101 một trăm lẻ một, 110 một trăm mười, 121 một trăm hai mươi mốt, 205 hai trăm lẻ năm, 999 chín trăm chín mươi chín, 1000 một ngàn'],
  ['upperRoman', '3999 MMMCMXCIX, 4000 MMMM, 4999 MMMMCMXCIX, 9000 MMMMMMMMM'],
  ['lowerRoman', '4001 mmmmi'],
  ['cardinalText', '0 Zero, 1 One'],
  ['ordinalText', '0 Zeroth, 1 First'],
  ['numberInDash', '1 - 1 -, 20 - 20 -'],
]

/** the last number of the kinds that begin again after it, as Word does where the standard goes on */
const LAST: [kinds: string, last: number, label: string][] = [
  ['lowerLetter', 780, 'z'.repeat(30)],
  ['upperLetter', 780, 'Z'.repeat(30)],
  ['russianLower', 870, 'я'.repeat(30)],
  ['russianUpper', 870, 'Я'.repeat(30)],
  ['arabicAlpha', 392, 'ي'.repeat(14)],
  ['arabicAbjad', 392, 'غ'.repeat(14)],
  ['thaiLetters', 1230, 'ฮ'.repeat(30)],
  ['hindiVowels', 304, 'ज'.repeat(9)],
  ['hindiConsonants', 304, 'औ'.repeat(17)],
  ['hebrew1', 392, 'שצב'],
  ['hebrew2', 392, 'ת'.repeat(17) + 'צ'],
  ['chicago', 120, '§'.repeat(30)],
  ['vietnameseCounting', 1000, 'một ngàn'],
  ['hindiCounting', 9999, 'नौ हजार नौ सौ निन्यानवे'],
]

describe('the kinds of number', () => {
  test.each(KINDS)('%s', (kind, want) => {
    const pairs = want.split(', ').map((x) => [Number(x.slice(0, x.indexOf(' '))), x.slice(x.indexOf(' ') + 1)] as const)
    expect(pairs.map(([n]) => `${n} ${formatNumber(n, kind)}`)).toEqual(pairs.map((x) => x.join(' ')))
  })

  test.each(LAST)('%s ends at %i and begins again', (kind, last, label) => {
    expect(formatNumber(last, kind)).toBe(label)
    for (const n of [1, 2, 23]) for (const round of [1, 2]) expect([n, round, formatNumber(round * last + n, kind)]).toEqual([n, round, formatNumber(n, kind)])
  })

  test('the Hindi names of 1 to 99 are spelled as in Word', () => {
    const others = '15 पंद्रह, 18 अठ्ठारह, 28 अठ्ठाईस, 29 उन्तीस, 31 इक्तीस, 36 छतीस, 39 उन्तालीस, 41 इक्तालीस, 43 तैतालीस, 44 चवालीस, 47 सत्तालीस, 49 उन्चास, 51 इकावन, 53 तिरपन, 58 अठ्ठावन, 63 तिरसठ, 71 एकहत्तर, 75 पछत्तर, 79 उन्नासी, 88 अठ्ठासी, 91 इक्यानवे, 92 बानवे, 93 तिरानवे, 94 चौरानवे, 95 पछानवे, 96 छ्यानवे, 97 सत्तानवे, 98 अठ्ठानवे, 99 निन्यानवे'
    expect(others.split(', ').map((x) => `${parseInt(x)} ${formatNumber(parseInt(x), 'hindiCounting')}`).join(', ')).toBe(others)
  })

  test('each has ten different numbers to begin with, and something short for any number a file can name', () => {
    for (const kind of new Set(NFC)) {
      if (kind === 'bullet') continue
      expect([kind, new Set(Array.from({ length: 10 }, (_, k) => formatNumber(k + 1, kind))).size]).toEqual([kind, 10])
      for (const n of [-1, 0, 99, 100, 9999, 10_000, 99_999, 100_000, 999_999_999, 2 ** 31 - 1]) {
        const s = formatNumber(n, kind)
        if (n > 0) expect([kind, n, s]).not.toEqual([kind, n, ''])
        expect(s).not.toContain('undefined')
        expect(s.length).toBeLessThan(150)
      }
      // (a start that is no whole number, in a damaged file)
      expect([kind, formatNumber(11.5, kind)]).toEqual([kind, formatNumber(11, kind)])
    }
  })
})

describe('in documents', () => {
  const marks = (blocks: Block[]) => blocks.flatMap((b) => (b.t === 'p' && b.marker ? [b.marker.text] : []))

  test('a list, its text, footnotes and endnotes', async () => {
    const note = (kind: string, id: number) => `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`
    const noted = (text: string, ...refs: string[]) => para(text).replace('</w:p>', `${refs.join('')}</w:p>`)
    const body = Array.from({ length: 11 }, (_, k) => item(`item ${k + 1}`)).join('') + noted('a', note('footnote', 1), note('endnote', 1)) + noted('b', note('footnote', 2), note('endnote', 2))
    const list = listParts('<w:numFmt w:val="japaneseLegal"/><w:lvlText w:val="%1、"/>')
    const settings = wordPart('settings', '<w:footnotePr><w:numFmt w:val="koreanLegal"/></w:footnotePr><w:endnotePr><w:numFmt w:val="ideographEnclosedCircle"/></w:endnotePr>')
    const parts = {
      files: { ...list.files, 'word/settings.xml': settings },
      rels: `${list.rels}<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`,
      types: `${list.types}<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`,
    }
    const d = await open(await bareDocx(body, parts), {}, 'a.docx')
    expect(marks(d.st.blocks).join(' ')).toBe('壱、 弐、 参、 四、 伍、 六、 七、 八、 九、 壱拾、 壱拾壱、')
    expect(docxToText(d.st.blocks)).toContain('壱拾、\titem 10\n壱拾壱、\titem 11\n')
    const refs = d.st.blocks.flatMap((b) => (b.t === 'p' ? b.runs.flatMap((r) => (r.t === 'ref' ? [r.text] : [])) : []))
    expect(refs).toEqual(['하나', '㈠', '둘', '㈡'])
  })

  test('the number of a page', () => {
    expect(['japaneseLegal', 'koreanLegal', 'thaiCounting', 'numberInDash'].map((kind) => pageNumber(20, kind))).toEqual(['弐拾', '스물', 'ยี่สิบ', '- 20 -'])
  })

  test('a web page shows the numbers a browser would count otherwise: letters after "aa", Roman ones after 3999', async () => {
    for (const [kind, start, shown, web] of [
      ['upperLetter', 26, ['Z.', 'AA.', 'BB.'], '<ol type="A" start="26"> <li>a</li> <li>b</li></ol> <ul style="list-style-type:none"> <li>BB. c</li></ul>'],
      ['lowerRoman', 3998, ['mmmcmxcviii.', 'mmmcmxcix.', 'mmmm.'], '<ol type="i" start="3998"> <li>a</li> <li>b</li></ol> <ul style="list-style-type:none"> <li>mmmm. c</li></ul>'],
      ['lowerLetter', 780, [`${'z'.repeat(30)}.`, 'a.', 'b.'], `<ul style="list-style-type:none"> <li>${'z'.repeat(30)}. a</li> <li>a. b</li> <li>b. c</li></ul>`],
      ['decimal', 3999, ['3999.', '4000.', '4001.'], '<ol start="3999"> <li>a</li> <li>b</li> <li>c</li></ol>'],
    ] as const) {
      const list = listParts(`<w:numFmt w:val="${kind}"/><w:lvlText w:val="%1."/>`)
      const files = { 'word/numbering.xml': String(list.files!['word/numbering.xml']).replace('<w:start w:val="1"/>', `<w:start w:val="${start}"/>`) }
      const d = await open(await bareDocx(['a', 'b', 'c'].map((t) => item(t)).join(''), { ...list, files }), {}, 'a.docx')
      expect(marks(d.st.blocks)).toEqual([...shown])
      expect(docxToHtml(d.st.blocks).replace(/\s+/g, ' ')).toContain(web)
      for (const text of [docxToText(d.st.blocks), docxToMarkdown(d.st.blocks)]) for (const label of shown) expect(text).toContain(label)
    }
  })

  test('.rtf: the codes of Word', async () => {
    for (const [nfc, start, want] of [
      [16, 1, '壱 弐'], [29, 1, '㈠ ㈡'], [32, 1, '甲子 乙丑'], [43, 1, '하나 둘'], [44, 1, '一 二'], [49, 1, 'क ख'], [50, 1, 'अ आ'], [52, 1, 'एक दो'], [55, 1, 'หนึ่ง สอง'],
      [1, 4000, 'MMMM MMMMI'], [4, 780, `${'z'.repeat(30)} a`], [39, 100, '一百 一百〇一'], [42, 100, '백 백일'], [45, 392, 'שצב א'],
    ] as const) {
      const rtf = String.raw`{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\*\listtable{\list{\listlevel\levelnfc${nfc}\levelstartat${start}{\leveltext\'01\'00;}{\levelnumbers\'01;}}\listid1}}{\*\listoverridetable{\listoverride\listid1\ls1}}\pard\ls1 a\par\pard\ls1 b\par}`
      expect([nfc, marks((await open(new Blob([rtf]), {}, 'a.rtf')).st.blocks).join(' ')]).toEqual([nfc, want])
    }
  })

  test('.odt: the kinds LibreOffice offers show the signs they are named by, and are saved as they were', async () => {
    for (const [kind, want] of [
      ['壱, 弐, 参, ...', '壱 弐 参'],
      ['하나, 둘, 셋, ...', '하나 둘 셋'],
      ['一, 二, 三, ... (ko)', '一 二 三'],
      ['イ, ロ, ハ, ...', 'イ ロ ハ'],
      ['子, 丑, 寅, ...', '子 丑 寅'],
      ['一, 二, 三, ...', '一 二 三'],
      ['क, ख, ग, ...', 'क ख ग'],
    ]) {
      const auto = `<text:list-style style:name="L1"><text:list-level-style-number text:level="1" style:num-format="${kind}"/></text:list-style>`
      const list = (...items: string[]) => `<text:list text:style-name="L1">${items.map((x) => `<text:list-item><text:p>${x}</text:p></text:list-item>`).join('')}</text:list>`
      const d = await open(await odtFile({ auto, body: list('a', 'b', 'c') }))
      expect(marks(d.st.blocks).join(' ')).toBe(want)
      opInsert(d.ed, d.select('b', 1), '!')
      const { content } = await d.save()
      expect(content).toContain('<text:p>b!</text:p>')
      expect(content).toContain(`style:num-format="${kind}"`)
    }
  })

  test('.odt saved as .docx: the kind of Word that has the same numbers', async () => {
    const list = `<text:list text:style-name="L1">${Array.from({ length: 101 }, (_, k) => `<text:list-item><text:p>item ${k + 1}</text:p></text:list-item>`).join('')}</text:list>`
    for (const [kind, word, want] of [
      ['一, 二, 三, ...', 'taiwaneseCountingThousand', '一 二 三 一百 一百零一'],
      ['क, ख, ग, ...', 'hindiVowels', 'क ख ग ममम ययय'],
    ]) {
      const auto = `<text:list-style style:name="L1"><text:list-level-style-number text:level="1" style:num-format="${kind}"/></text:list-style>`
      const d = await open(await odtFile({ auto, body: list }), {})
      const shown = (b: Block[]) => marks(b).filter((_, k) => k < 3 || k > 98).join(' ')
      expect(shown(d.st.blocks)).toBe(want)
      const file = await d.client.call('save')
      expect(await (await zipOf(file)).text('word/numbering.xml')).toContain(`<w:numFmt w:val="${word}"/>`)
      expect(shown((await open(file, {}, 'a.docx')).st.blocks)).toBe(want)
    }
  })
})
