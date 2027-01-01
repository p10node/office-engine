/** RTF control words: what each does to the reader's state. */
import { knownCp } from './codepage'
import { langTag } from './lang'
import type { NoteProps, TablePos } from '../word'
import { directed, type Shape } from './model'
import { pageColor } from '../art/word'
import { artShape } from './shapes'
import { annotation, bookmark, commentMark, dateTime, emitHeld, infoDate, fieldBegin, fieldResult, footnote, headerFooter, noteMark, pictBegin, shapeBegin, shapeResult, shapeText, textDest, drawingObject } from './dests'
import { readInfo, readUserProps } from './info'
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

// ---------------------------------------------------------------- ignored destinations

dest(
  [
    'xe', 'tc', 'tcn', 'txe', 'rxe', 'bxe', 'pntext', 'listtext', 'nonesttables', 'atnicn', 'atntime', 'comment', 'themedata', 'colorschememapping',
    'latentstyles', 'datastore', 'xmlnstbl', 'fldtype', 'datafield', 'listpicture', 'pgdsctbl',
    'rsidtbl', 'filetbl', 'protusertbl', 'docvar', 'template', 'ftnsep', 'ftnsepc', 'aftnsep', 'aftnsepc', 'ftncn',
    'aftncn', 'keycode', 'falt', 'panose', 'fname', 'private', 'mmath', 'mmathPr', 'levelmarker', 'levelnumbers',
    'listname', 'objdata', 'objclass', 'objname', 'objalias', 'objsect', 'objtime', 'blipuid', 'wgrffmtfilter', 'operator',
    'password', 'passwordhash', 'hlfr', 'hlloc', 'hlsrc', 'hl', 'txfieldtext', 'mmathPict', 'oldcprops', 'oldpprops', 'oldsprops',
    'oldtprops', 'ebcstart', 'ebcend', 'factoidname', 'xmlattrname', 'xmlattrvalue', 'xmlclose', 'xmlopen', 'xmlname', 'xmlattr',
    'mhtmltag', 'htmltag', 'gridtbl', 'fchars', 'lchars', 'bkmkcolf', 'bkmkcoll',
  ],
  (r) => r.skip(),
)

// LibreOffice writes into a style only what differs from the one it is based on
dest('generator', (r) => {
  const st = r.st
  st.dest = D_TEXT
  st.acc = new TextAcc()
  st.onEnd = (s) => {
    if (!/^\s*LibreOffice/.test(s.acc!.text())) return
    r.styles.setInherited()
    r.invalidate()
  }
})

// the document's properties: read by themselves, past the reader (none of it is text of the document)
for (const [word, read] of [['info', readInfo], ['userprops', readUserProps]] as const)
  dest(word, (r) => {
    const from = r.lx.pos
    r.skip()
    const group = r.lx.b.subarray(from, Math.min(r.lx.pos, from + (1 << 18)))
    Object.assign(r.props, read(group, r.ansi))
    // (when it was last changed, printed or made: for \chdate, \chtime)
    if (word === 'info') r.date = infoDate(new TextDecoder('latin1').decode(group))
  })

// the page's colour: the fill of the shape the background is. Its properties are read as a shape's; no shape is made
dest('background', (r) => {
  const named = new Map<string, string>()
  r.st.dest = D_NONE
  r.st.picProps = named
  r.st.onEnd = () => {
    r.doc.background = pageColor(artShape(named, 1))
  }
})

def('revisions', (r) => {
  r.doc.trackRevisions = true
})
def('hyphauto', (r, p, has) => {
  r.doc.hyphenate = on(p, has)
})
for (const [w, v] of [['formprot', 'forms'], ['annotprot', 'comments'], ['revprot', 'trackedChanges']] as const) def(w, (r) => {
  r.doc.protect = v
})
def('protlevel', (r, p) => {
  r.doc.protectLevel = p
})
def('enforceprot', (r, p, has) => {
  r.doc.enforced = on(p, has)
})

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
star('ts', (r, p) => {
  const st = styleOf(r)
  if (st) {
    st.kind = 't'
    st.num = p
  }
})
star('ds', (r, p) => {
  const st = styleOf(r)
  if (st) {
    st.kind = 'd'
    st.num = p
  }
})
def('sbasedon', (r, p) => {
  const st = styleOf(r)
  if (st) st.basedOn = p
})
def('snext', (r, p) => {
  const st = styleOf(r)
  if (st) st.next = p
})
def('slink', (r, p) => {
  const st = styleOf(r)
  if (st) st.link = p
})
def('sqformat', (r) => {
  const st = styleOf(r)
  if (st) st.qformat = true
})
def('ssemihidden', (r, p, has) => {
  const st = styleOf(r)
  if (st) st.semiHidden = on(p, has)
})
def('sunhideused', (r, p, has) => {
  const st = styleOf(r)
  if (st) st.unhide = on(p, has)
})
def('shidden', (r) => {
  const st = styleOf(r)
  if (st) st.hidden = true
})
def('spriority', (r, p) => {
  const st = styleOf(r)
  if (st) st.priority = p
})

// document defaults (\defchp, \defpap) are Word's own: RTF text and styles state their formatting in full
dest(['defchp', 'defpap'], (r) => r.skip())

def('ansicpg', (r, p) => {
  if (knownCp(p)) r.setAnsi(p)
})
def('mac', (r) => r.setAnsi(10000))
def('pc', (r) => r.setAnsi(437))
def('pca', (r) => r.setAnsi(850))
def('urtf', (r) => r.setAnsi(65001))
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
  st.rtl = st.cs1 = false
  st.dest = D_NONE
  r.level = lv
  st.onEnd = (s) => {
    lv.ch = directed(s)
    lv.pp = s.pp
    if (r.ovr && r.lfo >= 0) r.ovr.levels.set(r.lfo, lv)
    else if (r.list && r.list.levels.length < 9) r.list.levels.push(lv)
    if (r.level === lv) r.level = undefined
  }
})
dest('leveltext', (r) => {
  const st = r.st
  st.dest = D_TEXT
  st.acc = new TextAcc()
  st.onEnd = (s) => {
    if (r.level) r.level.text = s.acc!.text()
  }
})
dest('listoverride', (r) => {
  const o: Override = { starts: new Map(), levels: new Map(), lfo: 0 }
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
  let format = false
  let again = false
  r.lfoFlag = (w) => {
    if (w === 'listoverrideformat') format = true
    else again = true
  }
  const o = r.ovr
  const k = r.lfo
  r.st.onEnd = () => {
    r.lfo = -1
    r.lfoFlag = undefined
    if (!o || k < 0) return
    // a level of its own counts where the group says that the format is overridden; its start, then, only where it says that too
    if (!format) o.levels.delete(k)
    else if (!again) o.starts.delete(k)
  }
})
def('listoverrideformat', (r, p, has) => {
  if (on(p, has)) r.lfoFlag?.('listoverrideformat')
})
def('listoverridestartat', (r) => r.lfoFlag?.('listoverridestartat'))
def('listid', (r, p) => {
  if (r.ovr) r.ovr.listid = p
  else if (r.list) r.list.id = p
})
const lvl = (f: (lv: Level, p: number, has: boolean) => void): Fn => (r, p, has) => {
  if (r.level) f(r.level, p, has)
}
def(['levelnfc', 'levelnfcn'], lvl((lv, p) => (lv.nfc = p)))
def(['leveljc', 'leveljcn'], lvl((lv, p) => (lv.jc = p)))
def('levelfollow', lvl((lv, p) => (lv.follow = p)))
def('levelstartat', (r, p) => {
  if (r.ovr && r.lfo >= 0) r.ovr.starts.set(r.lfo, p)
  if (r.level) r.level.start = p
})
def('levellegal', lvl((lv, p, has) => (lv.legal = on(p, has))))
def('levelnorestart', lvl((lv, p, has) => (lv.norestart = on(p, has))))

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
  const st = r.st
  const after = r.lx.word === 'pntxta'
  st.dest = D_TEXT
  st.acc = new TextAcc()
  st.onEnd = (s) => {
    if (r.pn) r.pn[after ? 'after' : 'before'] = s.acc!.text()
  }
})
const pnw = (f: (pn: Pn, p: number, has: boolean) => void): Fn => (r, p, has) => {
  if (r.pn) f(r.pn, p, has)
}
def('pnlvl', pnw((pn, p) => (pn.lvl = p)))
def('pnlvlblt', pnw((pn) => (pn.lvl = 'blt')))
def('pnlvlbody', pnw((pn) => (pn.lvl = 'body')))
def('pnlvlcont', pnw((pn) => (pn.lvl = 'cont')))
for (const w of ['pndec', 'pnucrm', 'pnlcrm', 'pnucltr', 'pnlcltr', 'pnord', 'pncard', 'pnordt', 'pndecd']) def(w, pnw((pn) => (pn.fmt = pnFormat(w))))
def('pnstart', pnw((pn, p) => (pn.start = p)))
def('pnindent', pnw((pn, p) => (pn.indent = p)))
def('pnf', pnw((pn, p) => (pn.f = p)))
def('pnfs', pnw((pn, p) => (pn.fs = p)))
def('pnb', pnw((pn, p, has) => (pn.b = on(p, has))))
def('pni', pnw((pn, p, has) => (pn.i = on(p, has))))

// ---------------------------------------------------------------- character formatting

def('plain', (r) => {
  if (r.brdr?.kind === 'ch') r.brdr = undefined
  r.st.ch = {}
  r.st.chOwn = true
  r.st.rtl = r.st.cs1 = false
  r.dirty = true
  r.lastCh = undefined
})
const tog = (k: 'b' | 'i' | 'caps' | 'scaps' | 'strike' | 'outl' | 'shad' | 'embo' | 'impr' | 'v' | 'del' | 'ins'): Fn => (r, p, has) => {
  r.chp()[k] = on(p, has)
}
def('b', tog('b'))
def('i', tog('i'))
def('caps', tog('caps'))
def('scaps', tog('scaps'))
def('strike', tog('strike'))
def('outl', tog('outl'))
def('shad', tog('shad'))
def('embo', tog('embo'))
def('impr', tog('impr'))
def('v', tog('v'))
def('deleted', tog('del'))
def('revised', tog('ins'))
const rev = (k: 'insA' | 'insD' | 'delA' | 'delD'): Fn => (r, p) => {
  r.chp()[k] = p
}
def('revauth', rev('insA'))
def('revdttm', rev('insD'))
def('revauthdel', rev('delA'))
def('revdttmdel', rev('delD'))
dest('revtbl', (r) => {
  const st = r.st
  st.dest = D_TEXT
  st.acc = new TextAcc()
  st.onEnd = (s) => {
    r.revAuthors = s.acc!.text().split(';').map((x) => x.trim()).slice(0, -1)
  }
})
const EM: Record<string, string | undefined> = dict({ accnone: '', accdot: 'dot', acccomma: 'comma', acccircle: 'circle', accunderdot: 'underDot' })
for (const [w, v] of Object.entries(EM)) def(w, (r) => {
  r.chp().em = v || undefined
})
def('striked', (r, p, has) => {
  r.chp().dstrike = on(p, has)
})
const UL: Record<string, string> = dict({
  ul: 'single', uld: 'dotted', uldash: 'dash', uldashd: 'dotDash', uldashdd: 'dotDotDash', uldb: 'double', ulhwave: 'wavyHeavy',
  ulldash: 'dashLong', ulth: 'thick', ulthd: 'dottedHeavy', ulthdash: 'dashedHeavy', ulthdashd: 'dashDotHeavy',
  ulthdashdd: 'dashDotDotHeavy', ulthldash: 'dashLongHeavy', ululdbwave: 'wavyDouble', ulw: 'words', ulwave: 'wave',
})
for (const [w, v] of Object.entries(UL)) def(w, (r, p, has) => {
  r.chp().ul = on(p, has) ? v : 'none'
})
def('ulnone', (r) => {
  r.chp().ul = 'none'
})
def('ulc', (r, p) => {
  r.chp().ulc = p
})
def('f', (r, p) => {
  r.chp().f = p
})
def('af', (r, p) => {
  if (r.st.dbch) r.chp().fEA = p
})
def('dbch', (r) => {
  r.st.dbch = true
})
def(['loch', 'hich'], (r) => {
  r.st.dbch = false
})
// Word names both directions before the text, each with its formatting: the text goes by the last
for (const w of ['rtlch', 'ltrch']) def(w, (r) => {
  const st = r.st
  st.dbch = st.cs1 = false
  st.rtl = w === 'rtlch'
  r.dirty = true
})
def('fcs', (r, p) => {
  r.st.cs1 = p === 1
  r.dirty = true
})
def('fs', (r, p, has) => {
  r.chp().fs = has && p > 0 ? p : 24
})
def('cf', (r, p) => {
  r.chp().cf = p
})
const shd = (k: 'bg' | 'fg' | 'pct'): Fn => (r, p) => {
  const ch = r.chp()
  ch.shd = { ...ch.shd, [k]: p }
}
def(['cb', 'chcbpat'], shd('bg'))
def('chcfpat', shd('fg'))
def('chshdng', shd('pct'))
def('highlight', (r, p) => {
  r.chp().hl = p || undefined
})
def('super', (r) => {
  r.chp().va = 'superscript'
})
def('sub', (r) => {
  r.chp().va = 'subscript'
})
def('nosupersub', (r) => {
  r.chp().va = undefined
})
def('up', (r, p, has) => {
  r.chp().up = has ? p : 6
})
def('dn', (r, p, has) => {
  r.chp().up = -(has ? p : 6)
})
def('expnd', (r, p) => {
  r.chp().expnd = p * 5
})
def('expndtw', (r, p) => {
  r.chp().expnd = p
})
def('charscalex', (r, p) => {
  r.chp().scale = p
})
def('kerning', (r, p) => {
  r.chp().kern = p
})
// \lang1024 is "no proofing": the language then comes with \langnp
const lang = (k: 'lang' | 'langEA'): Fn => (r, p) => {
  const tag = langTag(p)
  if (tag) r.chp()[k] = tag
}
def(['lang', 'langnp'], lang('lang'))
def(['langfe', 'langfenp'], lang('langEA'))
// what \plain goes back to
const deflang = (k: 'lang' | 'langEA'): Fn => (r, p) => {
  r.styles.setDefaults({ ...r.styles.defChp, [k]: langTag(p) }, r.styles.defPap)
  r.invalidate()
}
def('deflang', deflang('lang'))
def('deflangfe', deflang('langEA'))

// ---------------------------------------------------------------- paragraph formatting

def('pard', (r) => {
  r.st.pp = {}
  r.st.ppOwn = true
  r.dirty = true
})
const JC: Record<string, string> = dict({ ql: 'left', qc: 'center', qr: 'right', qj: 'both', qd: 'distribute', qk: 'both', qt: 'thaiDistribute' })
for (const [w, v] of Object.entries(JC)) def(w, (r) => {
  r.pap().jc = v
})
const num = (k: 'li' | 'ri' | 'fi' | 'sb' | 'sa' | 'outline' | 'itap'): Fn => (r, p) => {
  r.pap()[k] = p
}
def(['li', 'lin'], num('li'))
def(['ri', 'rin'], num('ri'))
def('fi', num('fi'))
def('sb', num('sb'))
def('sa', num('sa'))
def('outlinelevel', num('outline'))
def('itap', num('itap'))
def('sbauto', (r, p) => {
  r.pap().sbauto = p === 1
})
def('saauto', (r, p) => {
  r.pap().saauto = p === 1
})
def('sl', (r, p, has) => {
  r.pap().sl = has ? p : 0
})
def('slmult', (r, p) => {
  r.pap().slmult = p === 1
})
const ptog = (k: 'keepn' | 'keep' | 'pagebb' | 'contextual'): Fn => (r, p, has) => {
  r.pap()[k] = on(p, has)
}
def('keepn', ptog('keepn'))
def('keep', ptog('keep'))
def('pagebb', ptog('pagebb'))
def('contextualspace', ptog('contextual'))
def('widowctrl', (r) => {
  r.styles.setDefaults(r.styles.defChp, { ...r.styles.defPap, widctl: true })
  r.invalidate()
})
def('widctlpar', (r) => {
  r.pap().widctl = true
})
def('nowidctlpar', (r) => {
  r.pap().widctl = false
})
def('intbl', (r) => {
  r.pap().intbl = true
})
def('rtlpar', (r) => {
  r.pap().rtl = true
})
def('ltrpar', (r) => {
  r.pap().rtl = false
})
const pshd = (k: 'bg' | 'fg' | 'pct'): Fn => (r, p) => {
  const pp = r.pap()
  pp.shd = { ...pp.shd, [k]: p }
}
def('cbpat', pshd('bg'))
def('cfpat', pshd('fg'))
def('shading', pshd('pct'))

// frames: positioned paragraphs
const frame = (f: (fr: Frame, p: number) => void): Fn => (r, p) => {
  const pp = r.pap()
  const fr = { ...pp.frame }
  f(fr, p)
  pp.frame = fr
}
def('absw', frame((f, p) => (f.w = p)))
def('absh', frame((f, p) => (f.h = p)))
def(['posx', 'posnegx'], frame((f, p) => (f.x = p)))
def(['posy', 'posnegy'], frame((f, p) => (f.y = p)))
def('dropcapli', frame((f, p) => (f.lines = p)))
def('dropcapt', frame((f, p) => (f.dropCap = p === 2 ? 'margin' : 'drop')))
def('abslock', frame((f) => (f.lock = true)))
def('dxfrtext', frame((f, p) => (f.hSpace = f.vSpace = p)))
def('dfrmtxtx', frame((f, p) => (f.hSpace = p)))
def('dfrmtxty', frame((f, p) => (f.vSpace = p)))
const FRAME: Record<string, [keyof Frame, string]> = dict({
  phmrg: ['hAnchor', 'margin'], phpg: ['hAnchor', 'page'], phcol: ['hAnchor', 'text'], pvmrg: ['vAnchor', 'margin'], pvpg: ['vAnchor', 'page'],
  pvpara: ['vAnchor', 'text'], posxc: ['xAlign', 'center'], posxi: ['xAlign', 'inside'], posxo: ['xAlign', 'outside'], posxr: ['xAlign', 'right'],
  posxl: ['xAlign', 'left'], posyil: ['yAlign', 'inline'], posyt: ['yAlign', 'top'], posyc: ['yAlign', 'center'], posyb: ['yAlign', 'bottom'],
  posyin: ['yAlign', 'inside'], posyout: ['yAlign', 'outside'], nowrap: ['wrap', 'notBeside'], wraparound: ['wrap', 'around'],
  wraptight: ['wrap', 'tight'], wrapthrough: ['wrap', 'through'],
})
for (const [w, [k, v]] of Object.entries(FRAME)) def(w, frame((f) => ((f as Record<string, unknown>)[k] = v)))

// tabs: kind and leader come before the position
for (const w of ['tqr', 'tqc', 'tqdec']) def(w, (r) => {
  r.tabKind = tabKind(w)
})
for (const w of ['tldot', 'tlhyph', 'tlul', 'tlth', 'tleq', 'tlmdot']) def(w, (r) => {
  r.tabLeader = tabLeader(w)
})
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
const sides = (kind: 'p' | 'r' | 'c', s: Side[]): Fn => (r) => {
  r.brdr = { kind, sides: s }
  r.border()
}
def('brdrt', sides('p', ['t']))
def('brdrb', sides('p', ['b']))
def('brdrl', sides('p', ['l']))
def('brdrr', sides('p', ['r']))
def('brdrbtw', sides('p', ['btw']))
def('box', sides('p', ['t', 'l', 'b', 'r']))
def('brdrbar', (r) => {
  r.brdr = undefined
})
def('chbrdr', (r) => {
  r.brdr = { kind: 'ch', sides: [] }
  r.border()
})
def('trbrdrt', sides('r', ['t']))
def('trbrdrl', sides('r', ['l']))
def('trbrdrb', sides('r', ['b']))
def('trbrdrr', sides('r', ['r']))
def('trbrdrh', sides('r', ['h']))
def('trbrdrv', sides('r', ['v']))
def('clbrdrt', sides('c', ['t']))
def('clbrdrl', sides('c', ['l']))
def('clbrdrb', sides('c', ['b']))
def('clbrdrr', sides('c', ['r']))
def('cldglu', sides('c', ['tl2br']))
def('cldgll', sides('c', ['tr2bl']))
for (const [w, style] of Object.entries(BORDER)) def(w, (r) => r.setBorder((b) => {
  b.style = style
  if (w === 'brdrhair' && b.w === undefined) b.w = 5
}))
def('brdrw', (r, p) => r.setBorder((b) => (b.w = p)))
def('brdrcf', (r, p) => r.setBorder((b) => (b.cf = p)))
def('brsp', (r, p) => r.setBorder((b) => (b.sp = p)))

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
const CHARS: Record<string, string> = dict({
  emdash: '\u2014', endash: '\u2013', emspace: '\u2003', enspace: '\u2002', qmspace: '\u2005', bullet: '\u2022',
  lquote: '\u2018', rquote: '\u2019', ldblquote: '\u201c', rdblquote: '\u201d', zwj: '\u200d', zwnj: '\u200c',
  ltrmark: '\u200e', rtlmark: '\u200f', zwbo: '\u200b', zwnbo: '\u2060',
})
for (const [w, c] of Object.entries(CHARS)) def(w, (r) => r.char(c))
def('u', (r, p) => r.unicode(p))
def('uc', (r, p) => {
  r.st.uc = Math.max(0, Math.min(16, p))
})
def('chftn', (r) => noteMark(r))

def('ftnalt', (r) => {
  const note = r.st.story.note
  if (note) note.end = true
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
dest('formfield', (r) => {
  const f = r.fields[r.fields.length - 1]
  if (!f) {
    r.skip()
    return
  }
  f.form = { items: [] }
  r.st.dest = D_NONE
})
const form = (k: 'type' | 'res' | 'def'): Fn => (r, p) => {
  const f = r.fields[r.fields.length - 1]?.form
  if (f) f[k] = p
}
star('fftype', form('type'))
star('ffres', form('res'))
star('ffdefres', form('def'))
dest('ffl', (r) => {
  const st = r.st
  const f = r.fields[r.fields.length - 1]?.form
  st.dest = D_TEXT
  st.acc = new TextAcc()
  st.onEnd = (s) => {
    if (f && f.items.length < 256) f.items.push(s.acc!.text())
  }
})
def('chdate', (r) => dateTime(r, 'DATE'))
def('chtime', (r) => dateTime(r, 'TIME'))
dest(['bkmkstart', 'bkmkend'], (r) => {
  const st = r.st
  const start = r.lx.word === 'bkmkstart'
  if (st.dest !== D_STORY) {
    r.skip()
    return
  }
  st.dest = D_TEXT
  st.acc = new TextAcc()
  st.onEnd = (s) => bookmark(r, start, s.acc!.text())
})
dest('footnote', (r) => footnote(r))

// comments: who wrote one stands before it, the range it is about around the text
dest('atrfstart', (r) => commentMark(r, 'Start'))
dest('atrfend', (r) => commentMark(r, 'End'))
dest('atnid', (r) => textDest(r, (s) => (r.atnBy.initials = s)))
dest('atnauthor', (r) => textDest(r, (s) => (r.atnBy.author = s)))
dest('annotation', (r) => annotation(r))
// (inside an \annotation)
dest(['atnref', 'atndate', 'atnparent'], (r) => {
  const word = r.lx.word as 'atnref' | 'atndate' | 'atnparent'
  textDest(r, (s) => r.st.story.atn?.(word, s.trim()))
})
def('chatn', (r) => {
  if (r.st.story.atn) r.item(`<w:r>${r.rPrOf(r.st)}<w:annotationRef/></w:r>`)
})
for (const w of ['header', 'headerl', 'headerr', 'headerf', 'footer', 'footerl', 'footerr', 'footerf'] as const) dest(w, (r) => headerFooter(r, w))

dest('upr', (r) => {
  r.st.ret = r.st.dest
  r.st.dest = D_UPR
})
dest('ud', (r) => {
  if (r.st.dest === D_UPR) r.st.dest = r.st.ret ?? D_STORY
})

// ---------------------------------------------------------------- sections and the page

const docw = (k: 'pgW' | 'pgH' | 'ml' | 'mr' | 'mt' | 'mb' | 'gutter' | 'deftab'): Fn => (r, p) => {
  r.doc[k] = p
}
def('paperw', docw('pgW'))
def('paperh', docw('pgH'))
def('margl', docw('ml'))
def('margr', docw('mr'))
def('margt', docw('mt'))
def('margb', docw('mb'))
def('gutter', docw('gutter'))
def('deftab', (r, p) => {
  if (p > 0) r.doc.deftab = p
})
def('landscape', (r) => {
  r.doc.landscape = true
})
def('facingp', (r) => {
  r.doc.facing = true
})
def('margmirror', (r) => {
  r.doc.mirror = true
})
def('htmautsp', (r) => {
  r.doc.htmlSpace = true
})
/** a word about the section: only the body's text has one (Word writes \sectd after a field in a header too) */
const sec = (f: Fn): Fn => (r, p, has) => {
  if (r.st.story === r.body) f(r, p, has)
}
def('sectd', sec((r) => {
  r.sect = { hf: r.sect.hf }
}))
const BRK: Record<string, string> = dict({ sbknone: 'continuous', sbkcol: 'nextColumn', sbkpage: 'nextPage', sbkeven: 'evenPage', sbkodd: 'oddPage' })
for (const [w, v] of Object.entries(BRK)) def(w, sec((r) => {
  r.sect.brk = v
}))
const sectw = (k: 'pgW' | 'pgH' | 'ml' | 'mr' | 'mt' | 'mb' | 'gutter' | 'hy' | 'fy' | 'cols' | 'colsx' | 'pgnStart'): Fn => sec((r, p) => {
  r.sect[k] = p
})
def('pgwsxn', sectw('pgW'))
def('pghsxn', sectw('pgH'))
def('marglsxn', sectw('ml'))
def('margrsxn', sectw('mr'))
def('margtsxn', sectw('mt'))
def('margbsxn', sectw('mb'))
def('guttersxn', sectw('gutter'))
def('headery', sectw('hy'))
def('footery', sectw('fy'))
def('cols', sectw('cols'))
def('colsx', sectw('colsx'))
def('colno', sec((r, p) => {
  r.colno = p
}))
const col = (k: 'w' | 'space'): Fn => sec((r, p) => {
  const n = r.colno - 1
  if (n < 0 || n >= 45) return
  // (a new list: the one of the section before stays as it was)
  const all = [...(r.sect.colw ?? [])]
  all[n] = { ...all[n], [k]: p }
  r.sect.colw = all
})
def('colw', col('w'))
def('colsr', col('space'))
def('pgnstarts', sectw('pgnStart'))
def('lndscpsxn', sec((r) => {
  r.sect.landscape = true
}))
def('linebetcol', sec((r) => {
  r.sect.lineBetween = true
}))
def('rtlsect', sec((r) => {
  r.sect.rtl = true
}))
def('ltrsect', sec((r) => {
  r.sect.rtl = false
}))
def('titlepg', sec((r) => {
  r.sect.titlePg = true
}))
def('pgnrestart', sec((r) => {
  r.sect.pgnRestart = true
}))
const PGN: Record<string, string> = dict({ pgndec: 'decimal', pgnucrm: 'upperRoman', pgnlcrm: 'lowerRoman', pgnucltr: 'upperLetter', pgnlcltr: 'lowerLetter' })
for (const [w, v] of Object.entries(PGN)) def(w, sec((r) => {
  r.sect.pgnFmt = v === 'decimal' ? undefined : v
}))
const VAL: Record<string, string> = dict({ vertalt: 'top', vertalc: 'center', vertalj: 'both', vertalb: 'bottom' })
for (const [w, v] of Object.entries(VAL)) def(w, sec((r) => {
  r.sect.vAlign = v === 'top' ? undefined : v
}))
def('stextflow', sec((r, p) => {
  r.sect.textFlow = p
}))

// ---------------------------------------------------------------- notes

const NOTE_FMT: Record<string, string> = dict({ nar: 'decimal', nalc: 'lowerLetter', nauc: 'upperLetter', nrlc: 'lowerRoman', nruc: 'upperRoman', nchi: 'chicago' })
const RESTART: Record<string, NoteProps['restart']> = dict({ rstpg: 'eachPage', restart: 'eachSect', rstcont: 'continuous' })
// \ftn… and \aftn… (endnotes) for the document, \sftn… and \saftn… for a section
for (const [prefix, key] of [['ftn', 'ftn'], ['aftn', 'aftn']] as const) {
  const words: [string, (r: RtfReader, p: number) => NoteProps][] = [['start', (_, p) => ({ start: Math.max(1, p) })]]
  for (const [w, fmt] of Object.entries(NOTE_FMT)) words.push([w, () => ({ fmt })])
  for (const [w, restart] of Object.entries(RESTART)) words.push([w, () => ({ restart })])
  for (const [w, value] of words) {
    def(prefix + w, (r, p) => {
      r.doc[key] = { ...r.doc[key], ...value(r, p) }
    })
    def('s' + prefix + w, sec((r, p) => {
      r.sect[key] = { ...r.sect[key], ...value(r, p) }
    }))
  }
}

// ---------------------------------------------------------------- tables

def('trowd', (r) => r.newRowDef())
// the nested row's definition, and its \nestrow
dest('nesttableprops', (r) => {
  r.st.nest = true
})
def('trgaph', (r, p) => {
  r.row.gaph = p
})
def('trleft', (r, p) => {
  r.row.left = p
})
def('trrh', (r, p) => {
  r.row.rh = p
})
def('trhdr', (r) => {
  r.row.hdr = true
})
def('trkeep', (r) => {
  r.row.keep = true
})
def('trql', (r) => {
  r.row.jc = undefined
})
def('trqc', (r) => {
  r.row.jc = 'center'
})
def('trqr', (r) => {
  r.row.jc = 'right'
})
def('rtlrow', (r) => {
  r.row.rtl = true
})
def('ltrrow', (r) => {
  r.row.rtl = false
})
// a table with text around it
const tdist = (set: (t: TablePos, p: number) => void): Fn => (r, p) => {
  set((r.row.pos ??= { hAnchor: 'text', vAnchor: 'margin', x: 0, y: 0, left: 0, right: 0, top: 0, bottom: 0 }), p)
}
/** a word that says where the table stands: it floats (the distances from the text alone do not) */
const tpos = (set: (t: TablePos, p: number) => void): Fn => (r, p, has) => {
  r.row.floats = true
  tdist(set)(r, p, has)
}
for (const w of ['tposx', 'tposnegx']) def(w, tpos((t, p) => (t.x = p)))
for (const w of ['tposy', 'tposnegy']) def(w, tpos((t, p) => (t.y = p)))
const X_SPEC: Record<string, string> = dict({ tposxl: 'left', tposxc: 'center', tposxr: 'right', tposxi: 'inside', tposxo: 'outside' })
for (const [w, v] of Object.entries(X_SPEC)) def(w, tpos((t) => (t.x = v)))
const Y_SPEC: Record<string, string> = dict({ tposyil: 'inline', tposyt: 'top', tposyc: 'center', tposyb: 'bottom', tposyin: 'inside', tposyout: 'outside', tposyoutv: 'outside' })
for (const [w, v] of Object.entries(Y_SPEC)) def(w, tpos((t) => (t.y = v)))
for (const [w, v] of [['tphmrg', 'margin'], ['tphpg', 'page'], ['tphcol', 'text']] as const) def(w, tpos((t) => (t.hAnchor = v)))
for (const [w, v] of [['tpvmrg', 'margin'], ['tpvpg', 'page'], ['tpvpara', 'text']] as const) def(w, tpos((t) => (t.vAnchor = v)))
for (const [w, side] of [['tdfrmtxtLeft', 'left'], ['tdfrmtxtRight', 'right'], ['tdfrmtxtTop', 'top'], ['tdfrmtxtBottom', 'bottom']] as const) def(w, tdist((t, p) => (t[side] = p)))
def('tabsnoovrlp', (r, p, has) => {
  if (r.row.pos) r.row.pos.noOverlap = !has || p !== 0
})
def('trwWidth', (r, p) => {
  r.row.width = p
})
def('trftsWidth', (r, p) => {
  r.row.fts = p
})
def('clwWidth', (r, p) => {
  r.cell.width = p
})
def('clftsWidth', (r, p) => {
  r.cell.fts = p
})
def('trautofit', (r, p) => {
  r.row.auto = p === 1
})
const tpad = (k: 'l' | 'r' | 't' | 'b'): Fn => (r, p) => {
  r.row.pad[k] = p
}
def('trpaddl', tpad('l'))
def('trpaddr', tpad('r'))
def('trpaddt', tpad('t'))
def('trpaddb', tpad('b'))
// (Word knows one distance for all sides, and writes it for each)
for (const side of ['l', 't', 'r', 'b']) {
  def(`trspd${side}`, (r, p) => {
    if (p) r.row.spacing = p
  })
  def(`trspdf${side}`, (r, p) => {
    if (p) r.row.spacingFts = p
  })
}
def('cellx', (r, p) => {
  const row = r.row
  const c = r.cell
  c.x = p
  if (row.cells.length < 63) row.cells.push(c)
  r.cell = newCell()
})
def('clmgf', (r) => {
  r.cell.mgf = true
})
def('clmrg', (r) => {
  r.cell.mrg = true
})
def('clvmgf', (r) => {
  r.cell.vmgf = true
})
def('clvmrg', (r) => {
  r.cell.vmrg = true
})
def('clvertalt', (r) => {
  r.cell.va = 'top'
})
def('clvertalc', (r) => {
  r.cell.va = 'center'
})
def('clvertalb', (r) => {
  r.cell.va = 'bottom'
})
const cshd = (k: 'bg' | 'fg' | 'pct'): Fn => (r, p) => {
  r.cell.shd = { ...r.cell.shd, [k]: p }
}
def('clcbpat', cshd('bg'))
def('clcfpat', cshd('fg'))
def('clshdng', cshd('pct'))
def('clshdrawnil', (r) => {
  r.cell.shd = undefined
})
// Word writes the top padding as \clpadl and the left one as \clpadt (Cocoa follows the spec)
const cpad = (k: 'l' | 'r' | 't' | 'b'): Fn => (r, p) => {
  r.cell.pad[r.cocoa ? k : k === 'l' ? 't' : k === 't' ? 'l' : k] = p
}
def('clpadl', cpad('l'))
def('clpadt', cpad('t'))
def('clpadr', cpad('r'))
def('clpadb', cpad('b'))
def('clNoWrap', (r) => {
  r.cell.noWrap = true
})
def('cltxtbrl', (r) => {
  r.cell.dir = 'tbRl'
})
def('cltxbtlr', (r) => {
  r.cell.dir = 'btLr'
})

// ---------------------------------------------------------------- pictures and shapes

dest('pict', (r) => pictBegin(r))
dest('shppict', (r) => {
  r.st.onEnd = () => {
    const next = String.fromCharCode(...r.lx.b.subarray(r.lx.pos, r.lx.pos + 24))
    if (!/^\s*\{(\\\*)?\\nonshppict/.test(next)) emitHeld(r)
  }
  r.st.shppict = true
  r.shppict = 'fail'
})
dest('nonshppict', (r) => {
  const skip = r.shppict === 'ok'
  r.shppict = 'none'
  if (skip) r.skip()
  else r.st.onEnd = () => emitHeld(r)
})
const pic = (k: 'picw' | 'pich' | 'goalw' | 'goalh' | 'scalex' | 'scaley' | 'cropl' | 'cropr' | 'cropt' | 'cropb'): Fn => (r, p) => {
  if (r.pict) r.pict[k] = p
}
def('picw', pic('picw'))
def('pich', pic('pich'))
def('picwgoal', pic('goalw'))
def('pichgoal', pic('goalh'))
def('picscalex', pic('scalex'))
def('picscaley', pic('scaley'))
def('piccropl', pic('cropl'))
def('piccropr', pic('cropr'))
def('piccropt', pic('cropt'))
def('piccropb', pic('cropb'))
const BLIP: Record<string, string> = dict({ pngblip: 'png', jpegblip: 'jpeg', emfblip: 'emf', wmetafile: 'wmf', dibitmap: 'dib', wbitmap: 'other', macpict: 'mac', pmmetafile: 'other' })
for (const [w, k] of Object.entries(BLIP)) def(w, (r) => {
  if (r.pict) r.pict.kind = k
})

dest('picprop', (r) => {
  const pict = r.pict
  if (!pict) {
    r.skip()
    return
  }
  // (its properties have names like a shape's; the shape whose picture this is keeps the name it is reading)
  const sn = r.sn
  r.st.dest = D_NONE
  r.st.picProps = pict.props ??= new Map()
  r.st.onEnd = () => {
    r.sn = sn
  }
})
dest('shp', (r) => {
  // (the background's shape is not drawn)
  if (!r.st.picProps) shapeBegin(r, false)
})
dest('shpgrp', (r) => shapeBegin(r, true))
dest('shpinst', (r) => {
  if (!r.shapes.length && !r.st.picProps) r.skip()
  else r.st.dest = D_NONE
})
dest('sp', (r) => {
  r.st.dest = D_NONE
  r.sn = r.sv = undefined
  r.st.onEnd = (s) => {
    const props = s.picProps ?? r.shapes[r.shapes.length - 1]?.props
    if (props && r.sn && props.size < 512) props.set(r.sn, r.sv ?? '')
    r.sn = r.sv = undefined
  }
})
dest(['sn', 'sv'], (r) => {
  const st = r.st
  const name = r.lx.word === 'sn'
  st.dest = D_TEXT
  st.acc = new TextAcc()
  if (!name && !st.picProps) st.pictTo = r.shapes[r.shapes.length - 1]
  st.onEnd = (s) => {
    const v = s.acc!.text().trim()
    if (name) r.sn = v
    else r.sv = v
  }
})
// (bytes, in the value of a property: of the shape as later programs have it, which stay in the text of the value)
dest('svb', (r) => {
  if (r.sn !== 'metroBlob') r.skip()
})
dest('shptxt', (r) => shapeText(r))
dest('do', (r) => drawingObject(r))
dest('dptxbxtext', (r) => shapeText(r))
// (of a page background, only its fill is taken)
dest('shprslt', (r) => (r.st.picProps ? r.skip() : shapeResult(r)))
const shp = (f: (r: RtfReader, p: number) => void): Fn => (r, p) => {
  if (r.shapes.length) f(r, p)
}
const top = (r: RtfReader) => r.shapes[r.shapes.length - 1]
def('shpleft', shp((r, p) => (top(r).l = p)))
def('shptop', shp((r, p) => (top(r).t = p)))
def('shpright', shp((r, p) => (top(r).r = p)))
def('shpbottom', shp((r, p) => (top(r).b = p)))
def('shpbxpage', shp((r) => (top(r).relH = 'page')))
def('shpbxmargin', shp((r) => (top(r).relH = 'margin')))
def('shpbxcolumn', shp((r) => (top(r).relH = 'column')))
def('shpbxignore', shp((r) => (top(r).relH = undefined)))
def('shpbypage', shp((r) => (top(r).relV = 'page')))
def('shpbymargin', shp((r) => (top(r).relV = 'margin')))
def('shpbypara', shp((r) => (top(r).relV = 'paragraph')))
def('shpbyignore', shp((r) => (top(r).relV = undefined)))
def('shpwr', shp((r, p) => (top(r).wr = p)))
def('shpwrk', shp((r, p) => (top(r).wrk = p)))
def('shpfblwtxt', shp((r, p) => (top(r).behind = p === 1)))
def('shpz', shp((r, p) => (top(r).z = p)))

// drawing objects of Word 6 and 95
const dp = (f: (dp: NonNullable<Shape['dp']>, p: number) => void): Fn => (r, p) => {
  const to = r.shapes[r.shapes.length - 1]?.dp
  if (to) f(to, p)
}
for (const word of [
  'dpgroup', 'dptxbx', 'dptxbxmar', 'dpline', 'dprect', 'dpellipse', 'dproundr', 'dpx', 'dpy', 'dpxsize', 'dpysize', 'dpfillpat', 'dpfillfgcr',
  'dpfillfgcg', 'dpfillfgcb', 'dplinehollow', 'dplinecor', 'dplinecog', 'dplinecob', 'dplinew', 'dplinedash', 'dplinedot', 'dpaendsol', 'dpastartsol', 'dpfillfggray', 'dpfillbggray', 'dplinegray',
])
  def(word, dp((to, p) => to.words.set(word, p)))
for (const word of ['dpptx', 'dppty'])
  def(word, dp((to, p) => to.points.length < 4 && to.points.push(p)))
def('dobxpage', shp((r) => (top(r).relH = 'page')))
def('dobxmargin', shp((r) => (top(r).relH = 'margin')))
def('dobxcolumn', shp((r) => (top(r).relH = 'column')))
def('dobypage', shp((r) => (top(r).relV = 'page')))
def('dobymargin', shp((r) => (top(r).relV = 'margin')))
def('dobypara', shp((r) => (top(r).relV = 'paragraph')))
def('dodhgt', shp((r, p) => (top(r).z = p)))

// embedded objects: their result (a picture) is shown
dest('object', (r) => {
  r.st.dest = D_NONE
})
dest('result', (r) => {
  r.st.dest = D_STORY
})

