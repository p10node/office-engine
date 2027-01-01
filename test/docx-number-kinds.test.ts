/**
 * The numbers of each kind a list, a note or a page can have (`w:numFmt`), as ECMA-376 (Part 1, 17.18.59) has them:
 * its examples, and numbers made by the steps it gives. Where Word goes on otherwise after the last sign of a kind
 * ([MS-OI29500], 2.1.548), it is as in Word.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { formatNumber } from '../src/core/docx/numbering'
import { pageNumber } from '../src/core/docx/sections'
import type { Block } from '../src/core/docx/types'
import { NFC } from '../src/core/legacy/nfc'
import { opInsert } from '../src/react/edit/input'
import { docxToText } from '../src/react/file/text'
import { bareDocx, item, listParts, para, wordPart } from './docx-builder'
import { odtFile } from './odt-builder'
import { closeAll, open } from './odt-check'

afterEach(closeAll)

const KINDS: [string, string][] = [
  ['japaneseLegal', '1 壱, 2 弐, 3 参, 8 八, 9 九, 10 壱拾, 11 壱拾壱, 12 壱拾弐, 18 壱拾八, 19 壱拾九, 20 弐拾, 21 弐拾壱, 99 九拾九, 100 壱百, 105 壱百伍, 1234 壱阡弐百参拾四, 10005 壱萬伍'],
  // (the names of things counted, which end at 99)
  ['koreanLegal', '1 하나, 2 둘, 3 셋, 9 아홉, 10 열, 11 열하나, 12 열둘, 19 열아홉, 20 스물, 21 스물하나, 99 아흔아홉, 100 일백, 105 일백오'],
  ['koreanDigital2', '1 一, 2 二, 3 三, 8 八, 9 九, 10 一零, 11 一一, 20 二零, 105 一零五'],
  ['ideographEnclosedCircle', '1 ㈠, 2 ㈡, 3 ㈢, 9 ㈨, 10 ㈩, 11 11, 12 12, 100 100'],
  // (sixty pairs)
  ['ideographZodiacTraditional', '1 甲子, 2 乙丑, 3 丙寅, 10 癸酉, 11 甲戌, 12 乙亥, 13 丙子, 59 壬戌, 60 癸亥, 61 甲子, 62 乙丑, 63 丙寅'],
  ['hindiCounting', '1 एक, 2 दो, 3 तीन, 4 चार, 5 पाँच, 6 छः, 7 सात, 8 आठ, 9 नौ, 10 दस, 11 ग्यारह, 19 उन्नीस, 20 बीस, 21 इक्कीस, 99 निन्यानबे, 100 एक सौ, 101 एक सौ एक, 1905 एक हज़ार नौ सौ पाँच, 100000 100000'],
  ['thaiCounting', '1 หนึ่ง, 2 สอง, 3 สาม, 4 สี่, 5 ห้า, 6 หก, 7 เจ็ด, 8 แปด, 9 เก้า, 10 สิบ, 11 สิบเอ็ด, 20 ยี่สิบ, 21 ยี่สิบเอ็ด, 99 เก้าสิบเก้า, 100 หนึ่งร้อย, 105 หนึ่งร้อยห้า'],
  ['chineseLegalSimplified', '1 壹, 2 贰, 3 叁, 8 捌, 9 玖, 10 壹拾, 11 壹拾壹, 12 壹拾贰, 19 壹拾玖, 20 贰拾, 21 贰拾壹, 100 壹佰, 101 壹佰零壹'],
  ['ideographLegalTraditional', '1 壹, 2 貳, 3 參, 8 捌, 9 玖, 10 壹拾, 11 壹拾壹, 12 壹拾貳, 19 壹拾玖, 20 貳拾, 21 貳拾壹, 101 壹佰零壹, 10005 壹萬零伍'],
  ['japaneseCounting', '1 一, 9 九, 10 十, 11 十一, 19 十九, 20 二十, 21 二十一, 105 一百五'],
  ['koreanCounting', '1 일, 9 구, 10 십, 11 십일, 20 이십, 105 일백오'],
  ['taiwaneseDigital', '1 一, 9 九, 10 一○, 11 一一, 20 二○, 21 二一'],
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
  // (the last letter stands for each time the letters were used up)
  ['hebrew2', '1 \u05d0, 22 \u05ea, 23 \u05d0\u05ea, 24 \u05d1\u05ea, 45 \u05d0\u05ea\u05ea'],
  ['russianLower', '1 а, 25 щ, 26 ы, 27 э, 29 я, 30 аа, 31 бб'],
  ['russianUpper', '1 А, 25 Щ, 26 Ы, 27 Э, 29 Я, 30 АА, 31 ББ'],
  ['vietnameseCounting', '1 một, 2 hai, 3 ba, 10 mười, 21 hai mươi mốt'],
  ['numberInDash', '1 - 1 -, 20 - 20 -'],
]

describe('the kinds of number', () => {
  test.each(KINDS)('%s', (kind, want) => {
    const pairs = want.split(', ').map((x) => [Number(x.slice(0, x.indexOf(' '))), x.slice(x.indexOf(' ') + 1)] as const)
    expect(pairs.map(([n]) => `${n} ${formatNumber(n, kind)}`)).toEqual(pairs.map((x) => x.join(' ')))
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

  test('.rtf: the codes of Word', async () => {
    for (const [nfc, want] of [[16, '壱 弐'], [29, '㈠ ㈡'], [32, '甲子 乙丑'], [43, '하나 둘'], [44, '一 二'], [52, 'एक दो'], [55, 'หนึ่ง สอง']] as const) {
      const rtf = String.raw`{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\*\listtable{\list{\listlevel\levelnfc${nfc}\levelstartat1{\leveltext\'01\'00;}{\levelnumbers\'01;}}\listid1}}{\*\listoverridetable{\listoverride\listid1\ls1}}\pard\ls1 a\par\pard\ls1 b\par}`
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
})
