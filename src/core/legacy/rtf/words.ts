/** RTF control words: what each does to the reader's state. */
import { knownCp } from './codepage'
import { bookmark, fieldBegin, fieldResult, footnote, headerFooter, noteMark, pictBegin, shapeBegin, shapeResult, shapeText } from './dests'
import { pnFormat, type Level, type ListDef, type Override } from './lists'
import { BORDER, tabKind, tabLeader, type Frame, type Pn, type Side } from './props'
import type { RtfReader } from './reader'
import { newCell } from './tables'
import { D_COLOR, D_FONT, D_NONE, D_SHEET, D_STORY, D_STYLE, D_TEXT, D_UPR, TextAcc } from './text'
import { dict } from '../../dict'

type Fn = (r: RtfReader, p: number, has: boolean) => void

/** `dest`: a destination, handled even when its group is ignorable (`\*`); `star`: another word that matters after `\*` */
export const WORDS = new Map<string, { fn: Fn; dest?: boolean; star?: boolean }>()

const on = (p: number, has: boolean) => !has || p !== 0
const def = (names: string | string[], fn: Fn, dest = false, star = false) => {
  for (const n of typeof names === 'string' ? [names] : names) WORDS.set(n, { fn, dest, star })
}
const dest = (names: string | string[], fn: Fn) => def(names, fn, true)
const star = (names: string | string[], fn: Fn) => def(names, fn, false, true)
const map = <T>(entries: Record<string, T>, make: (v: T, k: string) => Fn, isDest = false, isStar = false) => {
  for (const [k, v] of Object.entries(entries)) def(k, make(v, k), isDest, isStar)
}
const textAcc = (r: RtfReader, onText: (text: string) => void) => {
  r.st.dest = D_TEXT
  r.st.acc = new TextAcc()
  r.st.onEnd = (s) => onText(s.acc!.text())
}

// ---------------------------------------------------------------- ignored destinations

dest(
  [
    'info', 'xe', 'tc', 'tcn', 'txe', 'rxe', 'bxe', 'pntext', 'listtext', 'nonesttables', 'do', 'annotation', 'atnid', 'atnauthor',
    'atndate', 'atnref', 'atnparent', 'atrfstart', 'atrfend', 'atnicn', 'atntime', 'comment', 'themedata', 'colorschememapping',
    'latentstyles', 'datastore', 'xmlnstbl', 'generator', 'fldtype', 'datafield', 'formfield', 'listpicture', 'pgdsctbl',
    'rsidtbl', 'filetbl', 'protusertbl', 'userprops', 'docvar', 'template', 'ftnsep', 'ftnsepc', 'aftnsep', 'aftnsepc', 'ftncn',
    'aftncn', 'keycode', 'falt', 'panose', 'fname', 'private', 'background', 'mmath', 'mmathPr', 'levelmarker', 'levelnumbers',
    'listname', 'objdata', 'objclass', 'objname', 'objalias', 'objsect', 'objtime', 'picprop', 'blipuid', 'wgrffmtfilter', 'operator',
    'password', 'passwordhash', 'hlfr', 'hlloc', 'hlsrc', 'hl', 'txfieldtext', 'mmathPict', 'oldcprops', 'oldpprops', 'oldsprops',
    'oldtprops', 'ebcstart', 'ebcend', 'factoidname', 'xmlattrname', 'xmlattrvalue', 'xmlclose', 'xmlopen', 'xmlname', 'xmlattr',
    'mhtmltag', 'htmltag', 'svb', 'gridtbl', 'fchars', 'lchars', 'bkmkcolf', 'bkmkcoll',
    // document defaults (\defchp, \defpap) are Word's own: RTF text and styles state their formatting in full
    'defchp', 'defpap',
  ],
  (r) => r.skip(),
)
dest('NeXTGraphic', (r) => {
  r.skip()
  r.dropAttachment = true
})

// ---------------------------------------------------------------- header tables

dest('fonttbl', (r) => {
  r.st.dest = D_FONT
  r.st.onEnd = () => r.fontCommit()
})
dest('colortbl', (r) => {
  r.st.dest = D_COLOR
  r.color = { r: 0, g: 0, b: 0, set: false }
  r.st.onEnd = () => {
    if (r.color.set) r.colorCommit()
  }
})
dest('stylesheet', (r) => {
  r.st.dest = D_SHEET
  r.st.onEnd = () => {
    r.styles.finish()
    r.invalidate()
  }
})

const styleOf = (r: RtfReader) => (r.st.dest === D_STYLE ? r.style : undefined)
def('s', (r, p) => {
  const st = styleOf(r)
  if (st) {
    st.kind = 'p'
    st.num = p
  } else r.pap().s = p
})
star('cs', (r, p) => {
  const st = styleOf(r)
  if (st) {
    st.kind = 'c'
    st.num = p
  } else if (r.st.dest !== D_SHEET) r.chp().cs = p
})
map(
  { ts: 't', ds: 'd' } as const,
  (k) => (r, p) => {
    const st = styleOf(r)
    if (st) {
      st.kind = k
      st.num = p
    }
  },
  false,
  true,
)
map({ sbasedon: 'basedOn', snext: 'next', slink: 'link', spriority: 'priority' } as const, (k) => (r, p) => {
  const st = styleOf(r)
  if (st) st[k] = p
})
map({ sqformat: 'qformat', shidden: 'hidden' } as const, (k) => (r) => {
  const st = styleOf(r)
  if (st) st[k] = true
})
map({ ssemihidden: 'semiHidden', sunhideused: 'unhide' } as const, (k) => (r, p, has) => {
  const st = styleOf(r)
  if (st) st[k] = on(p, has)
})

def('ansicpg', (r, p) => {
  if (knownCp(p)) r.setAnsi(p)
})
map({ mac: 10000, pc: 437, pca: 850, urtf: 65001 }, (cp) => (r) => r.setAnsi(cp))
def('cocoartf', (r) => {
  r.cocoa = true
})
def('deff', (r, p) => {
  r.styles.setDefaults({ ...r.styles.defChp, f: p }, r.styles.defPap)
  r.invalidate()
})

// ---------------------------------------------------------------- lists

dest(['listtable', 'listoverridetable'], (r) => {
  r.st.dest = D_NONE
})
dest('list', (r) => {
  const l: ListDef = { levels: [] }
  r.list = l
  r.st.dest = D_NONE
  r.st.onEnd = () => {
    r.num.lists.push(l)
    if (r.list === l) r.list = undefined
  }
})
dest('listlevel', (r) => {
  const st = r.st
  const lv: Level = { ch: {}, pp: {} }
  st.ch = lv.ch
  st.chOwn = true
  st.pp = lv.pp
  st.ppOwn = true
  st.dest = D_NONE
  r.level = lv
  st.onEnd = (s) => {
    lv.ch = s.ch
    lv.pp = s.pp
    if (r.list && r.list.levels.length < 9) r.list.levels.push(lv)
    if (r.level === lv) r.level = undefined
  }
})
dest('leveltext', (r) => textAcc(r, (t) => {
  if (r.level) r.level.text = t
}))
dest('listoverride', (r) => {
  const o: Override = { starts: new Map(), lfo: 0 }
  r.ovr = o
  r.lfo = -1
  r.st.dest = D_NONE
  r.st.onEnd = () => {
    if (o.ls !== undefined && !r.num.overrides.has(o.ls)) r.num.overrides.set(o.ls, o)
    if (r.ovr === o) r.ovr = undefined
  }
})
dest('lfolevel', (r) => {
  r.lfo = r.ovr ? Math.min(8, r.ovr.lfo++) : -1
  r.st.onEnd = () => {
    r.lfo = -1
  }
})
def('listid', (r, p) => {
  if (r.ovr) r.ovr.listid = p
  else if (r.list) r.list.id = p
})
map({ levelnfc: 'nfc', levelnfcn: 'nfc', leveljc: 'jc', leveljcn: 'jc', levelfollow: 'follow' } as const, (k) => (r, p) => {
  if (r.level) r.level[k] = p
})
def('levelstartat', (r, p) => {
  if (r.ovr && r.lfo >= 0) r.ovr.starts.set(r.lfo, p)
  else if (r.level) r.level.start = p
})
map({ levellegal: 'legal', levelnorestart: 'norestart' } as const, (k) => (r, p, has) => {
  if (r.level) r.level[k] = on(p, has)
})
def('ls', (r, p) => {
  if (r.ovr) r.ovr.ls = p
  else r.pap().ls = p
})
def('ilvl', (r, p) => {
  r.pap().ilvl = p
})

// legacy paragraph numbering
dest('pn', (r) => {
  const pn: Pn = {}
  r.pn = pn
  r.st.dest = D_NONE
  r.st.onEnd = () => {
    if (r.st.dest === D_STORY || r.st.dest === D_NONE) r.pap().pn = pn
    if (r.pn === pn) r.pn = undefined
  }
})
dest('pnseclvl', (r, p) => {
  const pn: Pn = { lvl: p }
  r.pn = pn
  r.st.dest = D_NONE
  r.st.onEnd = () => {
    if (p >= 1 && p <= 9) r.num.pnSec[p] = pn
    if (r.pn === pn) r.pn = undefined
  }
})
dest(['pntxta', 'pntxtb'], (r) => {
  const k = r.lx.word === 'pntxta' ? 'after' : 'before'
  textAcc(r, (t) => { if (r.pn) r.pn[k] = t })
})
map({ pnlvlblt: 'blt', pnlvlbody: 'body', pnlvlcont: 'cont' } as const, (v) => (r) => { if (r.pn) r.pn.lvl = v })
for (const w of ['pndec', 'pnucrm', 'pnlcrm', 'pnucltr', 'pnlcltr', 'pnord', 'pncard', 'pnordt', 'pndecd']) def(w, (r) => { if (r.pn) r.pn.fmt = pnFormat(w) })
map({ pnlvl: 'lvl', pnstart: 'start', pnindent: 'indent', pnf: 'f', pnfs: 'fs' } as const, (k) => (r, p) => { if (r.pn) r.pn[k] = p })
map({ pnb: 'b', pni: 'i' } as const, (k) => (r, p, has) => { if (r.pn) r.pn[k] = on(p, has) })

// ---------------------------------------------------------------- character formatting

def('plain', (r) => {
  r.st.ch = {}
  r.st.chOwn = true
  r.dirty = true
  r.lastCh = undefined
})
map({
  b: 'b', i: 'i', caps: 'caps', scaps: 'scaps', strike: 'strike', outl: 'outl', shad: 'shad', embo: 'embo', impr: 'impr',
  v: 'v', deleted: 'del', revised: 'ins', striked: 'dstrike',
} as const, (k) => (r, p, has) => { r.chp()[k] = on(p, has) })
map({
  revauth: 'insA', revdttm: 'insD', revauthdel: 'delA', revdttmdel: 'delD',
  ulc: 'ulc', f: 'f', cf: 'cf', expndtw: 'expnd', charscalex: 'scale', kerning: 'kern',
} as const, (k) => (r, p) => { r.chp()[k] = p })
dest('revtbl', (r) => textAcc(r, (t) => { r.revAuthors = t.split(';').map((x) => x.trim()).slice(0, -1) }))
map(dict({
  ul: 'single', uld: 'dotted', uldash: 'dash', uldashd: 'dotDash', uldashdd: 'dotDotDash', uldb: 'double', ulhwave: 'wavyHeavy',
  ulldash: 'dashLong', ulth: 'thick', ulthd: 'dottedHeavy', ulthdash: 'dashedHeavy', ulthdashd: 'dashDotHeavy',
  ulthdashdd: 'dashDotDotHeavy', ulthldash: 'dashLongHeavy', ululdbwave: 'wavyDouble', ulw: 'words', ulwave: 'wave',
}), (v) => (r, p, has) => { r.chp().ul = on(p, has) ? v : 'none' })
def('ulnone', (r) => { r.chp().ul = 'none' })
def('af', (r, p) => { if (r.st.dbch) r.chp().fEA = p })
def('dbch', (r) => { r.st.dbch = true })
def(['loch', 'hich', 'rtlch', 'ltrch'], (r) => { r.st.dbch = false })
def('fs', (r, p, has) => { r.chp().fs = has && p > 0 ? p : 24 })
map({ cb: 'bg', chcbpat: 'bg', chcfpat: 'fg', chshdng: 'pct' } as const, (k) => (r, p) => {
  const ch = r.chp()
  ch.shd = { ...ch.shd, [k]: p }
})
def('highlight', (r, p) => { r.chp().hl = p || undefined })
map({ super: 'superscript', sub: 'subscript', nosupersub: undefined } as const, (v) => (r) => { r.chp().va = v })
def('up', (r, p, has) => { r.chp().up = has ? p : 6 })
def('dn', (r, p, has) => { r.chp().up = -(has ? p : 6) })
def('expnd', (r, p) => { r.chp().expnd = p * 5 })

// ---------------------------------------------------------------- paragraph formatting

def('pard', (r) => {
  r.st.pp = {}
  r.st.ppOwn = true
  r.dirty = true
})
map(dict({ ql: 'left', qc: 'center', qr: 'right', qj: 'both', qd: 'distribute', qk: 'both', qt: 'thaiDistribute' }), (v) => (r) => { r.pap().jc = v })
map({ li: 'li', lin: 'li', ri: 'ri', rin: 'ri', fi: 'fi', sb: 'sb', sa: 'sa', outlinelevel: 'outline', itap: 'itap' } as const, (k) => (r, p) => { r.pap()[k] = p })
map({ sbauto: 'sbauto', saauto: 'saauto', slmult: 'slmult' } as const, (k) => (r, p) => { r.pap()[k] = p === 1 })
def('sl', (r, p, has) => { r.pap().sl = has ? p : 0 })
map({ keepn: 'keepn', keep: 'keep', pagebb: 'pagebb', contextualspace: 'contextual' } as const, (k) => (r, p, has) => { r.pap()[k] = on(p, has) })
def('widowctrl', (r) => {
  r.styles.setDefaults(r.styles.defChp, { ...r.styles.defPap, widctl: true })
  r.invalidate()
})
map({ widctlpar: ['widctl', true], nowidctlpar: ['widctl', false], intbl: ['intbl', true], rtlpar: ['rtl', true], ltrpar: ['rtl', false] } as const, ([k, v]) => (r) => { r.pap()[k] = v })
map({ cbpat: 'bg', cfpat: 'fg', shading: 'pct' } as const, (k) => (r, p) => {
  const pp = r.pap()
  pp.shd = { ...pp.shd, [k]: p }
})

// frames: positioned paragraphs
const frame = (f: (fr: Frame, p: number) => void): Fn => (r, p) => {
  const pp = r.pap()
  const fr = { ...pp.frame }
  f(fr, p)
  pp.frame = fr
}
map({ absw: 'w', absh: 'h', posx: 'x', posnegx: 'x', posy: 'y', posnegy: 'y', dfrmtxtx: 'hSpace', dfrmtxty: 'vSpace' } as const, (k) => frame((f, p) => (f[k] = p)))
def('abslock', frame((f) => (f.lock = true)))
def('dxfrtext', frame((f, p) => (f.hSpace = f.vSpace = p)))
map(dict({
  phmrg: ['hAnchor', 'margin'], phpg: ['hAnchor', 'page'], phcol: ['hAnchor', 'text'], pvmrg: ['vAnchor', 'margin'], pvpg: ['vAnchor', 'page'],
  pvpara: ['vAnchor', 'text'], posxc: ['xAlign', 'center'], posxi: ['xAlign', 'inside'], posxo: ['xAlign', 'outside'], posxr: ['xAlign', 'right'],
  posxl: ['xAlign', 'left'], posyil: ['yAlign', 'inline'], posyt: ['yAlign', 'top'], posyc: ['yAlign', 'center'], posyb: ['yAlign', 'bottom'],
  posyin: ['yAlign', 'inside'], posyout: ['yAlign', 'outside'], nowrap: ['wrap', 'notBeside'], wraparound: ['wrap', 'around'],
  wraptight: ['wrap', 'tight'], wrapthrough: ['wrap', 'through'],
}), ([k, v]) => frame((f) => ((f as Record<string, unknown>)[k] = v)))

// tabs: kind and leader come before the position
for (const w of ['tqr', 'tqc', 'tqdec']) def(w, (r) => { r.tabKind = tabKind(w) })
for (const w of ['tldot', 'tlhyph', 'tlul', 'tlth', 'tleq', 'tlmdot']) def(w, (r) => { r.tabLeader = tabLeader(w) })
def('tx', (r, p) => {
  const pp = r.pap()
  if ((pp.tabs?.length ?? 0) < 64) pp.tabs = [...(pp.tabs ?? []), { pos: p, kind: r.tabKind, leader: r.tabLeader }]
  r.tabKind = r.tabLeader = undefined
})
def('tb', (r, p) => {
  const pp = r.pap()
  if ((pp.tabs?.length ?? 0) < 64) pp.tabs = [...(pp.tabs ?? []), { pos: p, kind: 'bar' }]
  r.tabKind = r.tabLeader = undefined
})

// borders: a side word, then the border's properties
map<['p' | 'r' | 'c', Side[]]>({
  brdrt: ['p', ['t']], brdrb: ['p', ['b']], brdrl: ['p', ['l']], brdrr: ['p', ['r']], brdrbtw: ['p', ['btw']], box: ['p', ['t', 'l', 'b', 'r']],
  trbrdrt: ['r', ['t']], trbrdrl: ['r', ['l']], trbrdrb: ['r', ['b']], trbrdrr: ['r', ['r']], trbrdrh: ['r', ['h']], trbrdrv: ['r', ['v']],
  clbrdrt: ['c', ['t']], clbrdrl: ['c', ['l']], clbrdrb: ['c', ['b']], clbrdrr: ['c', ['r']],
}, ([kind, sides]) => (r) => {
  r.brdr = { kind, sides }
  r.border()
})
def(['brdrbar', 'chbrdr'], (r) => { r.brdr = undefined })
map(BORDER, (style, w) => (r) => r.setBorder((b) => {
  b.style = style
  if (w === 'brdrhair' && b.w === undefined) b.w = 5
}))
map({ brdrw: 'w', brdrcf: 'cf', brsp: 'sp' } as const, (k) => (r, p) => r.setBorder((b) => (b[k] = p)))

// ---------------------------------------------------------------- text

def('par', (r) => r.par())
def('sect', (r) => r.sectBreak())
def('page', (r) => r.item('<w:r><w:br w:type="page"/></w:r>'))
def('column', (r) => r.item('<w:r><w:br w:type="column"/></w:r>'))
def('line', (r) => r.char('\n'))
def('tab', (r) => r.char('\t'))
def('cell', (r) => r.cellEnd(false))
def('nestcell', (r) => r.cellEnd(true))
def('row', (r) => r.rowEnd(false))
def('nestrow', (r) => r.rowEnd(true))
map(dict({
  emdash: '\u2014', endash: '\u2013', emspace: '\u2003', enspace: '\u2002', qmspace: '\u2005', bullet: '\u2022',
  lquote: '\u2018', rquote: '\u2019', ldblquote: '\u201c', rdblquote: '\u201d', zwj: '\u200d', zwnj: '\u200c',
  ltrmark: '\u200e', rtlmark: '\u200f', zwbo: '\u200b', zwnbo: '\u2060',
}), (c) => (r) => r.char(c))
def('u', (r, p) => r.unicode(p))
def('uc', (r, p) => { r.st.uc = Math.max(0, Math.min(16, p)) })
def('chftn', (r) => noteMark(r))
def('ftnalt', (r) => {
  const s = r.st.story
  if (s.note) {
    s.note.end = true
    s.part = r.endPart
  }
})
def('chpgn', (r) => r.item(`<w:fldSimple w:instr=" PAGE "><w:r>${r.rPrOf(r.st)}<w:t>1</w:t></w:r></w:fldSimple>`))

// ---------------------------------------------------------------- fields, bookmarks, notes, headers

dest('field', (r) => fieldBegin(r))
dest('fldinst', (r) => {
  const f = r.fields[r.fields.length - 1]
  if (!f) {
    r.skip()
    return
  }
  r.st.dest = D_TEXT
  r.st.acc = f.instr
})
dest('fldrslt', (r) => fieldResult(r))
dest(['bkmkstart', 'bkmkend'], (r) => {
  const start = r.lx.word === 'bkmkstart'
  if (r.st.dest !== D_STORY) {
    r.skip()
    return
  }
  textAcc(r, (t) => bookmark(r, start, t))
})
dest('footnote', (r) => footnote(r))
for (const w of ['header', 'headerl', 'headerr', 'headerf', 'footer', 'footerl', 'footerr', 'footerf'] as const) dest(w, (r) => headerFooter(r, w))
dest('upr', (r) => {
  r.st.ret = r.st.dest
  r.st.dest = D_UPR
})
dest('ud', (r) => { if (r.st.dest === D_UPR) r.st.dest = r.st.ret ?? D_STORY })

// ---------------------------------------------------------------- sections and the page

map({ paperw: 'pgW', paperh: 'pgH', margl: 'ml', margr: 'mr', margt: 'mt', margb: 'mb', gutter: 'gutter' } as const, (k) => (r, p) => { r.doc[k] = p })
def('deftab', (r, p) => { if (p > 0) r.doc.deftab = p })
map({ landscape: 'landscape', facingp: 'facing', margmirror: 'mirror' } as const, (k) => (r) => { r.doc[k] = true })
def('sectd', (r) => { r.sect = { hf: r.sect.hf } })
map(dict({ sbknone: 'continuous', sbkcol: 'nextColumn', sbkpage: 'nextPage', sbkeven: 'evenPage', sbkodd: 'oddPage' }), (v) => (r) => { r.sect.brk = v })
map({
  pgwsxn: 'pgW', pghsxn: 'pgH', marglsxn: 'ml', margrsxn: 'mr', margtsxn: 'mt', margbsxn: 'mb',
  guttersxn: 'gutter', headery: 'hy', footery: 'fy', cols: 'cols', colsx: 'colsx', pgnstarts: 'pgnStart',
} as const, (k) => (r, p) => { r.sect[k] = p })
map({ lndscpsxn: 'landscape', linebetcol: 'lineBetween', titlepg: 'titlePg', pgnrestart: 'pgnRestart' } as const, (k) => (r) => { r.sect[k] = true })
map(dict({ pgndec: 'decimal', pgnucrm: 'upperRoman', pgnlcrm: 'lowerRoman', pgnucltr: 'upperLetter', pgnlcltr: 'lowerLetter' }), (v) => (r) => { r.sect.pgnFmt = v === 'decimal' ? undefined : v })
map(dict({ vertalt: 'top', vertalc: 'center', vertalj: 'both', vertalb: 'bottom' }), (v) => (r) => { r.sect.vAlign = v === 'top' ? undefined : v })

// ---------------------------------------------------------------- tables

def('trowd', (r) => r.newRowDef())
// the nested row's definition, and its \nestrow
dest('nesttableprops', (r) => { r.st.nest = true })
map({ trgaph: 'gaph', trleft: 'left', trrh: 'rh' } as const, (k) => (r, p) => { r.row[k] = p })
map({ trhdr: 'hdr', trkeep: 'keep' } as const, (k) => (r) => { r.row[k] = true })
map({ trql: undefined, trqc: 'center', trqr: 'right' } as const, (v) => (r) => { r.row.jc = v })
def('trautofit', (r, p) => { r.row.auto = p === 1 })
map({ trpaddl: 'l', trpaddr: 'r', trpaddt: 't', trpaddb: 'b' } as const, (k) => (r, p) => { r.row.pad[k] = p })
def('cellx', (r, p) => {
  const c = r.cell
  c.x = p
  if (r.row.cells.length < 63) r.row.cells.push(c)
  r.cell = newCell()
})
map({ clmgf: 'mgf', clmrg: 'mrg', clvmgf: 'vmgf', clvmrg: 'vmrg', clNoWrap: 'noWrap' } as const, (k) => (r) => { r.cell[k] = true })
map({ clvertalt: 'top', clvertalc: 'center', clvertalb: 'bottom' } as const, (v) => (r) => { r.cell.va = v })
map({ clcbpat: 'bg', clcfpat: 'fg', clshdng: 'pct' } as const, (k) => (r, p) => { r.cell.shd = { ...r.cell.shd, [k]: p } })
def('clshdrawnil', (r) => { r.cell.shd = undefined })
// Word writes the top padding as \clpadl and the left one as \clpadt (Cocoa follows the spec)
map({ clpadl: 'l', clpadt: 't', clpadr: 'r', clpadb: 'b' } as const, (k) => (r, p) => {
  r.cell.pad[r.cocoa ? k : k === 'l' ? 't' : k === 't' ? 'l' : k] = p
})
map({ cltxtbrl: 'tbRl', cltxbtlr: 'btLr' } as const, (v) => (r) => { r.cell.dir = v })

// ---------------------------------------------------------------- pictures and shapes

dest('pict', (r) => pictBegin(r))
dest('shppict', (r) => {
  r.st.shppict = true
  r.shppict = 'fail'
})
dest('nonshppict', (r) => {
  const skip = r.shppict === 'ok'
  r.shppict = 'none'
  if (skip) r.skip()
})
map({
  picw: 'picw', pich: 'pich', picwgoal: 'goalw', pichgoal: 'goalh', picscalex: 'scalex', picscaley: 'scaley',
  piccropl: 'cropl', piccropr: 'cropr', piccropt: 'cropt', piccropb: 'cropb',
} as const, (k) => (r, p) => { if (r.pict) r.pict[k] = p })
map(dict({ pngblip: 'png', jpegblip: 'jpeg', emfblip: 'emf', wmetafile: 'wmf', dibitmap: 'dib', wbitmap: 'other', macpict: 'mac', pmmetafile: 'other' }), (k) => (r) => { if (r.pict) r.pict.kind = k })

dest('shp', (r) => shapeBegin(r, false))
dest('shpgrp', (r) => shapeBegin(r, true))
dest('shpinst', (r) => {
  if (!r.shapes.length) r.skip()
  else r.st.dest = D_NONE
})
dest('sp', (r) => {
  r.st.dest = D_NONE
  r.sn = r.sv = undefined
  r.st.onEnd = () => {
    const sh = r.shapes[r.shapes.length - 1]
    if (sh && r.sn && sh.props.size < 512) sh.props.set(r.sn, r.sv ?? '')
    r.sn = r.sv = undefined
  }
})
dest(['sn', 'sv'], (r) => {
  const name = r.lx.word === 'sn'
  if (!name) r.st.pictTo = r.shapes[r.shapes.length - 1]
  textAcc(r, (t) => {
    const v = t.trim()
    if (name) r.sn = v
    else r.sv = v
  })
})
dest('shptxt', (r) => shapeText(r))
dest('shprslt', (r) => shapeResult(r))
const top = (r: RtfReader) => r.shapes[r.shapes.length - 1]
map({ shpleft: 'l', shptop: 't', shpright: 'r', shpbottom: 'b', shpwr: 'wr', shpwrk: 'wrk', shpz: 'z' } as const, (k) => (r, p) => { if (r.shapes.length) top(r)[k] = p })
map({ shpbxpage: 'page', shpbxmargin: 'margin', shpbxcolumn: 'column', shpbxignore: undefined } as const, (v) => (r) => { if (r.shapes.length) top(r).relH = v })
map({ shpbypage: 'page', shpbymargin: 'margin', shpbypara: 'paragraph', shpbyignore: undefined } as const, (v) => (r) => { if (r.shapes.length) top(r).relV = v })
def('shpfblwtxt', (r, p) => { if (r.shapes.length) top(r).behind = p === 1 })

// embedded objects: their result (a picture) is shown
dest('object', (r) => { r.st.dest = D_NONE })
dest('result', (r) => { r.st.dest = D_STORY })
