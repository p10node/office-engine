import { drawingColor } from './color'
import { dict } from './dict'
import { kid, kids, path, type XEl } from './xml'

export interface Theme {
  colors: Record<string, string>
  major: string
  minor: string
  /** its fonts for East Asian text and for complex scripts, when it names any */
  ea?: { major?: string; minor?: string }
  cs?: { major?: string; minor?: string }
  /** the fonts it lists for single scripts, by their tag: for text whose kind it names none for (see `scriptFont`) */
  scripts?: { major: Record<string, string>; minor: Record<string, string> }
  fillStyles: XEl[]
  bgFillStyles: XEl[]
  lineStyles: XEl[]
  /** the theme's effect styles (`effectStyle`), by the index a shape's `effectRef` gives less one */
  effectStyles?: XEl[]
}

export const DEFAULT_THEME: Theme = {
  colors: {
    dk1: '#000000', lt1: '#ffffff', dk2: '#44546a', lt2: '#e7e6e6',
    accent1: '#4472c4', accent2: '#ed7d31', accent3: '#a5a5a5', accent4: '#ffc000',
    accent5: '#5b9bd5', accent6: '#70ad47', hlink: '#0563c1', folHlink: '#954f72',
  },
  major: 'Calibri Light',
  minor: 'Calibri',
  fillStyles: [],
  bgFillStyles: [],
  lineStyles: [],
}

/** a theme with the schemes a theme override part (`a:themeOverride`, of a chart) gives in place of its own */
export function overrideTheme(base: Theme, root: XEl | undefined): Theme {
  if (!root) return base
  const own = parseTheme({ n: 'theme', a: {}, t: '', c: [{ n: 'themeElements', a: {}, t: '', c: root.c }] })
  return {
    ...base,
    ...(kid(root, 'clrScheme') ? { colors: own.colors } : {}),
    ...(kid(root, 'fontScheme') ? { major: own.major, minor: own.minor, ea: own.ea, cs: own.cs, scripts: own.scripts } : {}),
    ...(kid(root, 'fmtScheme') ? { fillStyles: own.fillStyles, bgFillStyles: own.bgFillStyles, lineStyles: own.lineStyles, effectStyles: own.effectStyles } : {}),
  }
}

/** the script tag (ISO 15924) a theme lists the fonts of a language by */
const SCRIPT_OF: Record<string, string> = dict({
  ja: 'Jpan', ko: 'Hang', ar: 'Arab', fa: 'Arab', ur: 'Arab', he: 'Hebr', yi: 'Hebr', th: 'Thai', hi: 'Deva', mr: 'Deva', ne: 'Deva', bn: 'Beng', gu: 'Gujr',
  pa: 'Guru', ta: 'Taml', te: 'Telu', kn: 'Knda', ml: 'Mlym', si: 'Sinh', km: 'Khmr', lo: 'Laoo', bo: 'Tibt', syr: 'Syrc', dv: 'Thaa', ug: 'Uigh', or: 'Orya', ii: 'Yiii', mn: 'Mong',
})
const scriptOf = (lang: string | undefined) => {
  const l = lang?.toLowerCase() ?? ''
  return l.startsWith('zh') ? (/^zh(-(cn|sg|hans.*))?$/.test(l) ? 'Hans' : 'Hant') : SCRIPT_OF[l.split('-')[0]]
}
/** the scripts of East Asian text; the others are complex ones */
const EAST = new Set(['Jpan', 'Hang', 'Hans', 'Hant', 'Yiii'])
/** the letters that tell a script by themselves (Chinese characters are of four, and Uighur is written in Arabic ones) */
const LETTERS = [...new Set(Object.values(SCRIPT_OF))].filter((s) => s !== 'Uigh').map((s) => [s, new RegExp(s === 'Jpan' ? '[\\p{sc=Hira}\\p{sc=Kana}]' : `\\p{sc=${s}}`, 'u')] as const)

/**
 * The font a theme has for East Asian text (`ea`) or for complex scripts (`cs`). Most themes name none for all such text
 * but list one for each script: that of the text's language, or of its letters where the language is of another kind of
 * script (Hebrew in a text marked as English).
 */
export function scriptFont(theme: Theme, which: 'major' | 'minor', kind: 'ea' | 'cs', lang: string | undefined, text: string): string | undefined {
  const listed = (script: string | undefined) => (script && EAST.has(script) === (kind === 'ea') ? theme.scripts?.[which][script] : undefined)
  const told = theme[kind]?.[which] ?? listed(scriptOf(lang))
  return told ?? listed(LETTERS.find(([script, letters]) => listed(script) && letters.test(text))?.[0])
}

/** `langs`: the languages of the document, which pick the font of the theme's list where it names none for all of them */
export function parseTheme(root: XEl | undefined, langs?: { ea?: string; cs?: string }): Theme {
  if (!root) return DEFAULT_THEME
  const te = kid(root, 'themeElements')
  // keyed by the scheme's element names, read by names a file gives (schemeClr, clrMap): no inherited keys
  const colors: Record<string, string> = dict({ ...DEFAULT_THEME.colors })
  for (const c of kid(te, 'clrScheme')?.c ?? []) {
    const v = c.c[0]
    if (!v) continue
    // a color that cannot be read keeps the default one; one given in any way a color can be is worked out here, without
    // its opacity (which the colors of a theme do not have)
    const hex = v.n === 'srgbClr' && v.a.val === undefined ? undefined : drawingColor({ ...v, c: v.c.filter((m) => !m.n.startsWith('alpha')) }, {})
    if (hex) colors[c.n] = hex
  }
  const fs = kid(te, 'fontScheme')
  const fmt = kid(te, 'fmtScheme')
  const listed = (which: 'major' | 'minor') => {
    const out: Record<string, string> = dict({})
    for (const { a } of kids(kid(fs, `${which}Font`), 'font')) if (a.script && a.typeface) out[a.script] ??= a.typeface
    return out
  }
  const scripts = { major: listed('major'), minor: listed('minor') }
  const other = (kind: 'ea' | 'cs', which: 'major' | 'minor') => {
    const script = scriptOf(langs?.[kind])
    return path(fs, `${which}Font`, kind)?.a.typeface || (script && scripts[which][script]) || undefined
  }
  return {
    colors,
    major: path(fs, 'majorFont', 'latin')?.a.typeface || DEFAULT_THEME.major,
    minor: path(fs, 'minorFont', 'latin')?.a.typeface || DEFAULT_THEME.minor,
    ea: { major: other('ea', 'major'), minor: other('ea', 'minor') },
    cs: { major: other('cs', 'major'), minor: other('cs', 'minor') },
    scripts,
    fillStyles: kid(fmt, 'fillStyleLst')?.c ?? [],
    bgFillStyles: kid(fmt, 'bgFillStyleLst')?.c ?? [],
    lineStyles: kids(kid(fmt, 'lnStyleLst'), 'ln'),
    effectStyles: kids(kid(fmt, 'effectStyleLst'), 'effectStyle'),
  }
}
