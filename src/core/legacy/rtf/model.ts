/** What the reader builds: stories of paragraph content, group states, fields, shapes, sections. */
import type { Part } from '../../ooxml'
import { AutoNumbers, type NoteProps } from '../word'
import type { ArtShape } from '../art/word'
import type { Image } from './pictures'
import type { Chp, Pap } from './props'
import type { TableLevel } from './tables'
import type { TextAcc } from './text'

/** inline content of a paragraph; `link` groups items into a hyperlink ('r:' + target, 'a:' + bookmark) */
export interface Item {
  xml: string
  link?: string
}

/** a flow of paragraphs and tables: the body, a header / footer, a note, a text box */
export class Story {
  blocks: string[] = []
  items: Item[] = []
  tbl: TableLevel[] = []
  /** legacy (\pn) list continuity */
  pn: { key?: string; num?: number } = {}
  /** paragraphs ended so far */
  paras = 0
  /** the numbers Word counts itself (AUTONUM, SEQ) */
  numbers = new AutoNumbers()
  /** a note: `auto` it numbers its own mark (\chftn), `first` its first text */
  note?: { end: boolean; auto?: boolean; first?: string }
  /** a comment: takes its \atnref, \atndate and \atnparent */
  atn?: (word: 'atnref' | 'atndate' | 'atnparent', value: string) => void
  constructor(
    /** the part its relationships (pictures, links) belong to */
    public part: Part,
    readonly kind: 'body' | 'hdr' | 'note' | 'box',
  ) {}
}

export interface State {
  dest: number
  ch: Chp
  chOwn: boolean
  pp: Pap
  ppOwn: boolean
  uc: number
  /** \af sets the East Asian font (after \dbch) */
  dbch: boolean
  /** the last of `\rtlch` and `\ltrch`: the text runs from right to left */
  rtl?: boolean
  /** `\fcs1` after it: the text is of a complex script */
  cs1?: boolean
  story: Story
  link?: string
  acc?: TextAcc
  /** D_UPR: the destination \ud goes back to */
  ret?: number
  /** pictures read here belong to this shape (`\sv` of `pib`, or of `fillBlip`) */
  pictTo?: Shape
  /** inside `\picprop`: where its `\sp` properties go */
  picProps?: Map<string, string>
  shppict?: boolean
  /** inside \nesttableprops */
  nest?: boolean
  onEnd?: (s: State) => void
  /** opened without a group of its own: the group around ends with it */
  within?: boolean
}

/**
 * The character properties of a state with its direction in them. (Word says a direction twice for every run, nearly
 * always left to right: the properties are only made anew where it is another than they have.)
 */
export function directed(s: State): Chp {
  const { rtl = false, cs1 = false } = s
  if (rtl !== !!s.ch.rtl || cs1 !== !!s.ch.cs1) {
    s.ch = { ...s.ch, rtl, cs1 }
    s.chOwn = true
  }
  return s.ch
}

export interface Field {
  instr: TextAcc
  /** fields inside a field instruction: their result goes to the outer instruction */
  outer?: TextAcc
  kind?: 'link' | 'page'
  result: boolean
  /** the formatting of its result */
  rch?: Chp
  /** `\formfield`: what kind of form field, its value and the default one, the items of a list */
  form?: { type?: number; res?: number; def?: number; items: string[] }
  story?: Story
  mark: number
  para: number
}

export interface Shape {
  l: number
  t: number
  r: number
  b: number
  relH?: string
  relV?: string
  wr?: number
  wrk?: number
  behind: boolean
  z: number
  props: Map<string, string>
  img?: Image
  /** the picture of a picture fill */
  fillImg?: Image
  txt?: string
  /** something of it was shown (a picture or text box of a grouped shape) */
  shown?: boolean
  group: boolean
  /** where it is shown */
  story?: Story
  /** the group it is in */
  parent?: Shape
  /** what stands for it in a reader without shapes was read in its place */
  result?: boolean
  /** of a `\do` drawing object: its `\dp…` words and the points of its line */
  dp?: { words: Map<string, number>; points: number[] }
  /** of a group in the line: the graphics of its shapes */
  children?: string[]
  /** the description of a shape whose shapes or group read it: made once for all of them */
  art?: ArtShape
  /** whether it shows (see `shows`), once worked out */
  show?: boolean
  /** where it stands (null: not said), once worked out */
  box?: { l: number; t: number; r: number; b: number } | null
}

export type HfKind = 'header' | 'headerl' | 'headerr' | 'headerf' | 'footer' | 'footerl' | 'footerr' | 'footerf'

export interface Sect {
  ftn?: NoteProps
  aftn?: NoteProps
  pgW?: number
  pgH?: number
  ml?: number
  mr?: number
  mt?: number
  mb?: number
  gutter?: number
  landscape?: boolean
  hy?: number
  fy?: number
  cols?: number
  colsx?: number
  /** widths of columns of their own (`\colno`, `\colw`, `\colsr`), and the space to the right of each */
  colw?: { w?: number; space?: number }[]
  lineBetween?: boolean
  titlePg?: boolean
  brk?: string
  pgnRestart?: boolean
  pgnStart?: number
  pgnFmt?: string
  vAlign?: string
  textFlow?: number
  /** its columns go from right to left */
  rtl?: boolean
  hf: Partial<Record<HfKind, { xml: string; part: Part }>>
}

export interface DocSetup {
  pgW: number
  pgH: number
  ml: number
  mr: number
  mt: number
  mb: number
  gutter: number
  landscape: boolean
  facing: boolean
  mirror: boolean
  deftab: number
  /** the larger of the spaces of two paragraphs is between them (`\htmautsp`); absent: both, added up */
  htmlSpace?: boolean
  trackRevisions?: boolean
  hyphenate?: boolean
  /** what the document is protected against (`\formprot`, `\annotprot`, `\revprot`; `\protlevel`) */
  protect?: 'forms' | 'comments' | 'trackedChanges'
  protectLevel?: number
  enforced?: boolean
  /** the page's colour (hex) */
  background?: string
  ftn?: NoteProps
  aftn?: NoteProps
}
