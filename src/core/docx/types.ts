import type { DocComment } from '../comments'
import type { ChartModel } from '../xlsx/chart'
import type { Box, SlideEl } from '../pptx/types'
/** All lengths in points unless stated otherwise. */

/** the three languages a run can say (w:lang): of its Latin text, of its East Asian and of its right-to-left text */
export interface RunLangs {
  /** (of a text run read: the language of its text, only where it is not the document's: `spoken`) */
  lang?: string
  langEa?: string
  langBidi?: string
}

export interface RunStyle extends RunLangs {
  b?: boolean
  i?: boolean
  /** underline kind ('single', 'double', …) or 'none' */
  u?: string
  strike?: boolean
  dstrike?: boolean
  color?: string
  sz?: number
  font?: string
  hl?: string
  shd?: string
  va?: 'sup' | 'sub'
  caps?: boolean
  smallCaps?: boolean
  vanish?: boolean
  spacing?: number
  /** pairs of letters are kerned in text of at least this size, pt (w:kern) */
  kern?: number
  /** the standard ligatures of the font are set (w14:ligatures) */
  lig?: boolean
  /** the color of the underline (w:u w:color), where it is not that of the text */
  uc?: string
  /** a box around the text (w:bdr): one around neighbours that have the same */
  bdr?: Border
  /** pt the text stands above its line, below it when under 0 (w:position) */
  pos?: number
  /** marks over each letter, or dots under it (w:em) */
  em?: 'dot' | 'comma' | 'circle' | 'underDot'
  outline?: boolean
  shadow?: boolean
  emboss?: boolean
  imprint?: boolean
  /** the font of East Asian text, and of complex scripts (see scripts.ts) */
  fontEa?: string
  fontCs?: string
  /** the size, bold and italic of complex scripts */
  szCs?: number
  bCs?: boolean
  iCs?: boolean
  /** the whole run is right-to-left text, or one of a complex script */
  rtl?: boolean
  cs?: boolean
  /** signs that fonts of both kinds have are East Asian text (w:hint) */
  hintEa?: boolean
  /** the marks its character style says something of (see marks.ts), when it does */
  cst?: string
}

export interface Border {
  w: number
  style: string
  color: string
  /** pt between the border and the text (w:space), when set */
  space?: number
}

/** what fills the gap of a tab */
export type TabLeader = 'dot' | 'hyphen' | 'underscore' | 'middleDot'

/**
 * A tab stop: where it is (pt from the text margin) and how the text after the tab stands to it. `clear` (while the
 * styles of a paragraph are put together): the stop of a style it is based on is taken away.
 */
export interface TabStop {
  pos: number
  a: 'left' | 'center' | 'right' | 'decimal' | 'clear'
  ld?: TabLeader
}

/** an absolute position tab (w:ptab): to the left, the middle or the right of the text margins (`indent`: of the paragraph's indents) */
export interface PTab {
  a: 'left' | 'center' | 'right'
  ld?: TabLeader
  indent?: boolean
}

export interface ParaStyle {
  /** the side of the page, in a right-to-left paragraph too. 'distribute' (w:jc distribute): every line stretched, the last one too */
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute'
  /** the tab stops set (w:tabs), by position; past the last one, and without any, a tab goes to the next half inch */
  tabs?: TabStop[]
  indL?: number
  indR?: number
  /** positive: first line indent; negative: hanging */
  indFirst?: number
  before?: number
  after?: number
  /** the space is automatic (w:beforeAutospacing, w:afterAutospacing), and `before` / `after` do not count: what it comes to is said by `spaceOf` */
  beforeAuto?: boolean
  afterAuto?: boolean
  line?: number
  lineRule?: 'auto' | 'exact' | 'atLeast'
  shd?: string
  bTop?: Border
  bBottom?: Border
  bLeft?: Border
  bRight?: Border
  /** the line between two paragraphs of one box (w:between) */
  bBetween?: Border
  keepNext?: boolean
  /** the paragraph is not split across pages (w:keepLines) */
  keepLines?: boolean
  /** its lines are not counted where the section numbers its lines (w:suppressLineNumbers) */
  noLineNumbers?: boolean
  /** widow / orphan control (w:widowControl); absent: on, as in Word */
  widowControl?: boolean
  pageBreakBefore?: boolean
  /** a drop cap (w:framePr w:dropCap): beside the next paragraph, or in the margin; `space`: between them, pt */
  cap?: { margin?: boolean; space: number }
  outline?: number
  contextual?: boolean
  /** false: its lines are not on the section's line grid (w:snapToGrid) */
  snapToGrid?: boolean
  /** false: Korean text is cut between any two syllables, not at its spaces only (w:wordWrap) */
  wordWrap?: boolean
  /** false: no gap between East Asian text and Latin letters (w:autoSpaceDE), or digits (w:autoSpaceDN) */
  autoSpaceDE?: boolean
  autoSpaceDN?: boolean
  /** a right-to-left paragraph (w:bidi): `indL` and `indR` are those of its start and its end */
  bidi?: boolean
}

/**
 * [paragraph id, run ordinal] of the source run in the original XML. A run that holds several objects (two pictures, a
 * footnote and an endnote reference), or text next to an object, gives each object a third number: which of the run's
 * objects it is, so that it is written back alone.
 */
export type SrcRef = [pid: number, run: number, obj?: number]

/**
 * The marks between the runs of paragraph `pid` of the file: all of them (the number), or those between two places in it,
 * as `pid:from-to`. A place is a number of runs before it, and a half is in the run after those: `12:-3` is what stands in
 * paragraph 12 before its fourth run, `12:3.5-` what stands after a cut in that run.
 * The part with the beginning stands behind the number of its paragraph (`12`, `12:-3`): an editor that knows no parts reads that.
 */
export type Carried = number | string

/**
 * run children that become an object of their own in the model (local names). A field's marks and instruction are among
 * them: one that shares its run with text or with another has its own piece all the same, so that there is one form of a
 * field for all that reads the model
 */
export const RUN_OBJECTS: ReadonlySet<string> = new Set(['drawing', 'pict', 'object', 'footnoteReference', 'endnoteReference', 'sym', 'ptab', 'fldChar', 'instrText', 'delInstrText'])
/** run children that become text in the model (local names) */
export const RUN_TEXT: ReadonlySet<string> = new Set(['t', 'delText', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen'])
const RUN_CHARS: Readonly<Record<string, string>> = { tab: '\t', ptab: '\t', br: '\n', cr: '\n', noBreakHyphen: '\u2011', softHyphen: '\u00AD' }
/**
 * The text a run's child is (`text`: what stands in it; `type`: a break's), undefined for one that is none. All that
 * reads the text of a run asks here: the pages and the dialog of a header show the same of it
 */
export const runText = (name: string, text: () => string, type?: string): string | undefined =>
  name === 't' || name === 'delText' ? text() : name === 'br' && type === 'page' ? undefined : Object.hasOwn(RUN_CHARS, name) ? RUN_CHARS[name] : undefined
/** what holds paragraphs (or tables) as one of them would stand there itself */
export const BLOCK_WRAPS: ReadonlySet<string> = new Set(['sdt', 'sdtContent', 'customXml', 'ins', 'smartTag'])
/** what holds runs of a paragraph */
export const RUN_WRAPS: ReadonlySet<string> = new Set(['hyperlink', 'ins', 'moveTo', 'del', 'moveFrom', 'smartTag', 'customXml', 'bdo', 'dir', 'sdt', 'sdtContent', 'fldSimple'])

/** what of a text's look can be set on it (see `RunSet`) */
export type StyleText = Pick<RunStyle, 'b' | 'i' | 'u' | 'strike' | 'caps' | 'smallCaps' | 'spacing' | 'color' | 'sz' | 'font' | 'hl' | 'va'>

/**
 * Direct formatting changed by the user (written back as explicit run properties).
 * null: the run stops setting the property itself, the paragraph style decides.
 */
export interface RunSet {
  b?: boolean | null
  i?: boolean | null
  u?: string | null
  strike?: boolean | null
  caps?: boolean | null
  smallCaps?: boolean | null
  /** the space between the letters, pt */
  spacing?: number | null
  /** 'auto': the automatic color, over a style's (null would leave the style's) */
  color?: string | null
  sz?: number | null
  /** raw font name */
  font?: string | null
  /** 'none': no highlight and no shading, over a style's */
  hl?: string | null
  /** 'baseline': neither, also on text whose style raises or lowers it (null removes the run's own setting) */
  va?: 'sup' | 'sub' | 'baseline' | null
  /**
   * null: the link was taken off this text, and what came with it goes from the run's own properties as the file has
   * them: the Hyperlink character style, and the blue underline of an inserted link (`LINK_LOOK`)
   */
  link?: null
  /**
   * What is set on the text itself goes, all of it (a character style, capitals and spacing too), before the rest of
   * this is set. 'link': of text in a link its look stays, the color and the underline. 'note': the mark of a note stays
   * raised, by its style or its own. 'math': an equation keeps its font. (The prompt of a content control keeps all)
   */
  clear?: true | 'link' | 'note' | 'math'
}

/** the direct formatting "Insert link" (and a Markdown file's import) gives a link: both together are the link's look */
export const LINK_LOOK = { color: '#0563c1', u: 'single' } as const
export const isLinkLook = (x: { color?: string | null; u?: string | null } | undefined): boolean => x?.color?.toLowerCase() === LINK_LOOK.color && x.u === LINK_LOOK.u

/** where a page or column break of the file stands: the run it is in, and what that run is part of */
export interface PageBreak {
  /** a column break (w:br type=column): what follows starts the next text column, not a page */
  col?: true
  src?: SrcRef
  tc?: TrackMark
  lk?: string
  cm?: string[]
}

/** a tracked change on a run: inserted or deleted text, by whom and when (Word's w:ins / w:del) */
export interface TrackMark {
  k: 'ins' | 'del'
  /** the change's w:id in the file */
  id?: string
  author?: string
  /** its w:date: the time its author's clock said, with a `Z` that is not meant (see `momentOf`) */
  date?: string
  /** that moment in UTC (w16du:dateUtc), when it is known */
  utc?: string
  /** a deletion of text someone inserted (Word's w:ins around w:del): that insertion, still to be accepted or rejected */
  ins?: TrackMark
  /** the change is a move (w:moveFrom / w:moveTo), written back as one */
  mv?: boolean
}

/** SmartArt, as its saved drawing has it: the shapes of a slide's diagram, placed from the object's own corner (px) */
export type DiagramModel = Extract<SlideEl, { t: 'diagram' }>

/**
 * Inline content. Tabs and line breaks are carried as '\t' / '\n' inside text.
 * Everything that isn't 'text' counts as one character when editing.
 * `cm`: the comment threads (root ids) whose range covers the run, of every kind of run.
 */
export type Inline = InlineRun & Stands

/**
 * `in`: the run of the file this one stands where it stands, when that is not `src`: the content controls, smart tags
 * and custom XML around that run are around this one. Text typed over a control's content takes its look from the text
 * beside it, and is still the control's.
 */
export interface Stands {
  in?: SrcRef
  /** the run stands in a content control or a tag: what is typed in its place stands there too */
  sd?: true
  /**
   * Of a header or footer (which its dialog writes again from text): the field other than a page number field that the
   * run shows the result of, as its number among the part's and what tells it apart (`DATE \\@ "d MMM"`, see
   * `fieldLabel`). The dialog shows it as `{DATE \\@ "d MMM"}`.
   */
  fi?: [n: number, name: string]
}

type InlineRun =
  | {
      t: 'text'
      text: string
      s: RunStyle
      href?: string
      lk?: string
      src?: SrcRef
      d?: RunSet
      cm?: string[]
      tc?: TrackMark
      /** the source run's own properties (all of them, a signature) and wrappers: runs differing in it are not merged, however alike they look */
      rp?: string
      /** the text is the result of a field the PDF layout works out again (PAGEREF, DATE…): the field's instruction */
      fld?: string
      /** which field it is the result of (its number in the document) */
      fn?: number
      /** the text is the prompt of a content control that shows it (w:showingPlcHdr), no answer: its look is not one to go on in */
      ph?: true
      /** a note's own mark, in the note's text: shows the number its reference shows */
      nm?: true
      /** the PDF layout gives the run the width of the widest of these (see `numbered` of `note-numbers.ts`) */
      hold?: readonly string[]
      /** a document read from Markdown: which constructs of the file show as this text (see `Run.mk` of markdown/held) */
      mk?: string
    }
  | {
      t: 'img'
      /**
       * The address of a picture that is not in the document (`target` is then ""): as a Markdown file names it. The view
       * shows a box with its alt text; see docx/away.ts.
       */
      away?: string
      /** as a text run's `mk` */
      mk?: string
      /** the w:hyperlink of the file it is part of, as a text run's (kept by every kind of object) */
      lk?: string
      cm?: string[]
      target: string
      w: number
      h: number
      alt?: string
      href?: string
      src?: SrcRef
      rid?: string
      resized?: boolean
      /** alt text changed by the user */
      altSet?: boolean
      /** picture replaced (rid points to the new image part) */
      repl?: boolean
      tc?: TrackMark
      /** a floating picture (wp:anchor): where it stands on the page, and how text goes around it (the view shows it in line) */
      fl?: Float
      /** the part of the picture shown: fractions cut off the left, top, right and bottom (a:srcRect) */
      crop?: [number, number, number, number]
      look?: PicLook
      /**
       * The file keeps it and nothing draws it (`hidden` of `wp:docPr` or `cNvPr`, a VML shape's `visibility`): no view,
       * print, PDF or download shows it
       */
      hidden?: boolean
      /**
       * What the picture's commands cannot write: a `group` of several (it cannot be given another picture), a `canvas`
       * of several (nor another size), a VML group (nothing of it)
       */
      held?: 'group' | 'canvas' | 'vmlGroup'
      /** the group or canvas the picture stands in, where that holds more than the picture: drawn in its place */
      group?: PicGroup
      /** the other shapes of the same `w:pict`, drawn before and after the picture */
      beside?: { before?: DiagramModel; after?: DiagramModel }
    }
  /** `instr`: what the file says more than the kind (`PAGE \* roman`, `SECTIONPAGES`): written back with the field */
  /**
   * `result`: the text the file has for it (with its changes accepted). `other`: some of its runs are in a tracked change
   * that is not its own (`tc`); `sides`: what the result reads then with the changes accepted, and rejected
   */
  | { t: 'field'; kind: 'PAGE' | 'NUMPAGES'; instr?: string; s: RunStyle; src?: SrcRef; d?: RunSet; tc?: TrackMark; lk?: string; other?: TrackMark; result?: string; sides?: [string, string]; cm?: string[] }
  /**
   * A text box, or a group with text boxes: `drawing`, its shapes and pictures, and over them the text, `blocks`, where
   * `frames` say, each frame the next `n` of them (without `frames`: one over the whole box, which grows with it); `fill`, the color behind the first of them
   */
  | { t: 'box'; w: number; h: number; blocks: Block[]; frames?: TextFrame[]; fill?: string; drawing?: DiagramModel; hidden?: boolean; alt?: string; alts?: (string | undefined)[]; src?: SrcRef; tc?: TrackMark; fl?: Float; lk?: string; cm?: string[] }
  /**
   * `chart`: a chart's model, drawn in place of its label; `wm`: WordArt text (a watermark);
   * `arts`: the WordArt of a group, over the group's other shapes (`diagram`), each in its box (px of the group);
   * `diagram`: the shapes of a diagram (SmartArt), or a shape or group of the document that holds no text;
   * `rule`: a horizontal line across this share (0-1) of the text's width, `h` high, in this color.
   * `fc`: the run is a mark of a field whose result is text of its own, which of them it has: `b` begin, `s` separate,
   * `e` end; `link`: with `s`, the link the field makes of its result (as `lk` of the text in it).
   * `idle`: a page or column break of a table cell, which breaks nothing there
   */
  | { t: 'shape'; w: number; h: number; idle?: boolean; label?: string; chart?: ChartModel; diagram?: DiagramModel; hidden?: boolean; alt?: string; rule?: { share: number; color: string }; src?: SrcRef; tc?: TrackMark; fl?: Float; wm?: WordArt; arts?: { wm: WordArt; box: Box }[]; lk?: string; cm?: string[]; fc?: string; link?: string }
  /**
   * kept whole and written back as it is (an equation, a field result, ruby…); `text` is what it reads as.
   * `math`: a TeX formula (Markdown `$…$` / `$$…$$`), drawn from its TeX and saved back as it was written
   */
  /**
   * `fld`: a simple field the PDF layout works out again (PAGEREF, DATE…), by its instruction. `own`: the note has a mark
   * of its own (w:customMarkFollows), the text after it: what of it the run of the reference has. `eq`: an equation.
   * `ruby`: the guide text over it (furigana, pinyin).
   * `form`: a check box or a drop-down list of a form, standing for all of its field
   * `clears`: for each line break of the text, whether the next line begins below floating objects (a text wrapping break)
   */
  | { t: 'ref'; text: string; s: RunStyle; src?: SrcRef; d?: RunSet; eq?: boolean; tc?: TrackMark; math?: TexMath; ptab?: PTab; tabs?: (PTab | null)[]; note?: NoteRef; own?: string; fld?: string; hold?: readonly string[]; sym?: SymChar; ruby?: { text: string; s: RunStyle }; form?: boolean; lk?: string; cm?: string[]; clears?: (Clear | null)[] }

/** the side whose floating objects a text wrapping break goes below (w:clear) */
export type Clear = 'all' | 'left' | 'right'

/**
 * A symbol character (w:sym): a glyph of a symbol font picked by its code, not a letter. `char` is the code as the file
 * has it ("F0E0" is Wingdings' arrow, which reads as "à" in any other font), so it is written back as it was and never
 * turned into text; the object shows the glyph in its font and counts as one character when editing.
 */
export interface SymChar {
  font?: string
  char: string
}

/** a footnote / endnote reference: the kind and the note's w:id */
export type NoteRef = ['foot' | 'end', string]
/** what names a note in `EditResult.notes` */
export const noteKey = ([kind, id]: NoteRef) => `${kind}:${id}`

/**
 * Where a floating object stands (pt) and how text flows around it: read for the PDF layout, which places it; the
 * view shows it in line.
 */
/** a share (1: the whole) and what it is of, by `relativeFrom` */
export type Share = [share: number, from: string]

export interface Float {
  /** what `x` is from: 'page', 'margin', 'column', 'character', 'leftMargin', 'rightMargin', 'insideMargin', 'outsideMargin' */
  hRel: string
  x: number
  /** placed in its frame instead of at `x`: 'left', 'center', 'right', 'inside', 'outside' */
  hAlign?: string
  /** what `y` is from: 'page', 'margin', 'paragraph', 'line', 'topMargin', 'bottomMargin', 'insideMargin', 'outsideMargin' */
  vRel: string
  y: number
  /** 'top', 'center', 'bottom', 'inside', 'outside' */
  vAlign?: string
  /** `x`, `y` said as a share of their frame, which wins (wp14:pctPosHOffset, pctPosVOffset) */
  xPct?: number
  yPct?: number
  /** the size said as a share of the page or of a margin (wp14:sizeRelH, sizeRelV), see rel-size.ts */
  size?: { w?: Share; h?: Share }
  /** how text goes around it: 'square', 'tight', 'through', 'topAndBottom', 'none' (over or behind the text) */
  wrap: 'square' | 'tight' | 'through' | 'topAndBottom' | 'none'
  /** the sides text goes on: 'bothSides', 'left', 'right', 'largest' */
  side?: string
  /** in a table cell: placed by the page and not by the cell (wp:anchor layoutInCell="0") */
  outOfCell?: boolean
  /** behind the text (wrap 'none') */
  behind?: boolean
  /** which floats are over which, of those behind the text and of the others (see `stacked`); absent: under all that say one */
  z?: number
  /** room kept free around it: top, right, bottom, left (pt) */
  dist: [number, number, number, number]
  /** a table or drop cap: what is not text beside it (a table) begins below it, it is not laid over */
  solid?: boolean
  /** a floating table that does not overlap another one (w:tblOverlap never) */
  noOverlap?: boolean
}

/** where the text of a text box stands on its shape (px of the drawing) */
export interface TextFrame {
  /** how many of the box's blocks are this text */
  n: number
  /** the shape's place, size, turn and mirroring */
  box: Box
  /** how far in from the box the shape's text rectangle is: left, top, right, bottom */
  margins: [number, number, number, number]
  /** and the text's own insets inside that */
  ins: [number, number, number, number]
  /** where the text stands when it has room to spare */
  anchor: 't' | 'ctr' | 'b'
  /** text that does not run across: the `vert` of its `bodyPr` */
  vert?: string
  /** the box is as high as its text; without it, what does not fit is cut */
  grow?: boolean
  /** of a box that grows: its own height is the least it has */
  least?: boolean
  /** the color behind the text: what its automatic color goes by */
  fill?: string
  /** the color of text that says none, where the shape's style gives one */
  color?: string
  /** the shape among the drawing's elements */
  el?: number
}

/** what a picture's run is drawn as, where it stands for more than one picture: a group or a canvas, drawn whole */
export interface PicGroup {
  /** its shapes and pictures, in the space they were laid out for */
  drawing: DiagramModel
  /** which of them is the picture the run is (the one a replacement replaces) */
  first: number
  /** the alternative texts of the pictures, by their place in `drawing` */
  alts: (string | undefined)[]
}

/** what a picture run has beyond its bitmap: its outline, the line around it, its recoloring, its mirroring, its turn (degrees clockwise) */
export type PicLook = Partial<Pick<Extract<SlideEl, { t: 'pic' }>, 'geom' | 'adj' | 'path' | 'paths' | 'stroke' | 'shadow' | 'effects' | 'fx'>> & { flipH?: boolean; flipV?: boolean; rot?: number }

/** WordArt text drawn across a shape, as wide and as high as it (a VML textpath: watermarks) */
export interface WordArt {
  /** its lines, `\n` between them */
  text: string
  b?: boolean
  i?: boolean
  /** a CSS font list */
  font?: string
  /** '#rrggbb' */
  color?: string
  /** 0-1 */
  opacity?: number
  /** degrees, clockwise */
  rot?: number
}

/** how footnotes or endnotes are numbered (`w:footnotePr`, `w:endnotePr`) */
export interface NotePr {
  fmt?: string
  start?: number
  restart?: 'continuous' | 'eachSect' | 'eachPage'
}

/** what a section says besides its paper, margins and columns (Word's sectPr) */
export interface SectExtra {
  /** the header / footer parts by relationship id; a kind not set is the section before's */
  hf: Partial<Record<'header' | 'footer' | 'firstHeader' | 'firstFooter' | 'evenHeader' | 'evenFooter', string>>
  titlePg?: boolean
  /** page numbers start again at this number (w:pgNumType w:start) */
  pgStart?: number
  /** page number format (w:pgNumType w:fmt): 'decimal', 'lowerRoman', 'upperLetter'… */
  pgFmt?: string
  /** page borders (w:pgBorders) */
  borders?: PageBorders
  /** the text's place between the margins (w:vAlign) */
  vAlign?: 'top' | 'center' | 'bottom' | 'both'
  /** how its notes are numbered, where it says so itself */
  footnotePr?: NotePr
  endnotePr?: NotePr
  /** its lines are numbered in the margin (w:lnNumType) */
  lineNumbers?: LineNumbers
  /** its lines stand on a grid (w:docGrid of a type): how far apart its lines are, pt (see `east-asian.ts`) */
  grid?: number
  /** how much wider each of its characters is by that grid, pt */
  chars?: number
}

export interface LineNumbers {
  /** the numbers that are shown: each that is a multiple of this one */
  by: number
  /** the number of the first line */
  first: number
  /** where they begin again; 'continuous': they go on from the section before */
  restart: 'newPage' | 'newSection' | 'continuous'
  /** from the text to the number, pt (none: as Word chooses) */
  distance?: number
}

export interface PageBorders {
  top?: Border
  right?: Border
  bottom?: Border
  left?: Border
  /** pt from the edge of the page, or from the text ('text'): top, right, bottom, left */
  space: [number, number, number, number]
  from: 'page' | 'text'
  /** 'allPages', 'firstPage', 'notFirstPage' */
  display?: string
}

/** a TeX formula and the delimiters it was written with */
export interface TexMath {
  tex: string
  delim: '$' | '$$'
}

export interface ListMarker {
  text: string
  /** the glyph of a symbol font it is (a bullet of Symbol or Wingdings): `text` is what that shows as */
  sym?: SymChar
  s: RunStyle
  /** marker followed by tab (default) */
  tab: boolean
  /** it ends at, or is centred on, the place it otherwise starts at (w:lvlJc) */
  jc?: 'right' | 'center'
  /** the number the marker is of, and its format (w:numFmt): what a download tells a list's numbering by */
  num?: { n: number; fmt: string }
  /** the list the paragraph is an item of (w:numId) */
  list?: string
}

export interface Paragraph {
  t: 'p'
  ps: ParaStyle
  runs: Inline[]
  marker?: ListMarker
  /** font size of the paragraph mark, for empty paragraph height */
  markSz?: number
  markFont?: string
  /** explicit page break before this paragraph (from w:br type=page or pageBreakBefore) */
  pb?: boolean
  /** a part after a w:br type=page (or column) of the file: the run that break is in, to be written back as it was */
  br?: PageBreak
  /**
   * nothing follows that break in its paragraph: only the paragraph mark, which Word leaves on the page of the break,
   * so it takes no line (`markOnly`; set in the body only, and not where the file asks for a line: w:splitPgBreakAndParaMark)
   */
  mark?: boolean
  /** a part after a break its paragraph begins with: the space above the paragraph is above this part */
  leads?: boolean
  /** its mark and all its runs are hidden, as read: it takes no place (`goneParagraph`) */
  gone?: boolean
  /**
   * The paragraph mark at its end is a tracked change: inserted (Enter), or deleted (joined to the paragraph after it,
   * once accepted). Of a paragraph a page break cuts, the last part has it
   */
  end?: TrackMark
  /** paragraph id (editable paragraphs only); split parts share it */
  pid?: number
  /** in the PDF layout: something hidden, left out of it, stands before this one, which begins a page or ends a section */
  behind?: boolean
  /** the bookmarks that start in the paragraph (links and PAGEREF fields of the PDF layout point at them) */
  bm?: string[]
  /** for each of `bm`, the run of the paragraph it stands before (left out when all stand before the first) */
  bmAt?: number[]
  /** it carries what has no run of its own: a bookmark, an end of a comment range, a section break. Not empty without text. */
  holds?: boolean
  /** of a header or footer: its text as the dialog shows it (see `partLines`) */
  line?: string
  /** read-only (inside fields spanning paragraphs, text boxes, nested tables…) */
  ro?: boolean
  /** paragraph style id */
  sid?: string
  /** list kind + level when numbered */
  lst?: 'bullet' | 'number'
  ilvl?: number
  /**
   * A code block (its paragraph style is "Source Code", or "Source Code (<language>)"): the language its code is
   * colored in when shown ('' : none) and written back with, as a Markdown fence. The colors are never in the runs.
   */
  code?: string
  // ---- editor bookkeeping (main thread) ----
  /** template paragraph (original pid) */
  from?: number
  /**
   * The content controls around a paragraph of the file, among its blocks, outermost first: a name for each, ending in
   * `!` for one of plain text. A join, a delete or Enter must know where their edges are (see `control-edges.ts`).
   */
  cc?: string
  /** what this one has of the paragraphs of the file beside their text: their bookmarks and other marks between the runs */
  orig?: Carried[]
  /** paragraph-level changes */
  pd?: ParaDirty
  /** the change of its properties the file has (w:pPrChange): one that came with the join before it is decided with that */
  past?: PriorLook
  /** changed since load */
  edited?: boolean
  /** render version (bumped to force DOM rebuild after IME composition) */
  ver?: number
  /** formatting for text typed into this (empty) paragraph */
  caret?: Inline
}

/** null (alignment, spacing, page break): the paragraph stops setting the property itself, its style decides. */
export interface ParaDirty {
  /** its text runs right to left; false: it does not, also when the style has it so */
  bidi?: boolean
  style?: string
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute' | null
  list?: 'bullet' | 'number' | 'none'
  ilvl?: number
  /**
   * It is an item of the list that starts at 1 again, not of the one it was in: `id` names that new list (one for each
   * "Restart at 1"; all items moved there have the same), `lvl` is the level that starts at 1.
   * Of a list that was pasted (see list-starts.ts): `start`, the number that level starts at instead; `fmts`, the kind of
   * number of a level, by level; `apart`: the lists with the same one count together, and apart from the document's
   */
  restart?: { id: number; lvl: number; start?: number; fmts?: Record<number, string>; apart?: number }
  indL?: number
  /** the indent at the end of the lines, in pt */
  indR?: number
  /** the indent of the first line, in pt; below zero: the other lines are that much further in (a hanging indent) */
  indFirst?: number
  /** line spacing multiple (1, 1.15, 1.5, 2…), or a height in pt with a `lineRule` */
  line?: number | null
  /** `line` is the height of every line, or the least one; not said: a multiple */
  lineRule?: 'exact' | 'atLeast'
  /** spacing before / after in pt */
  before?: number | null
  after?: number | null
  /** "page break before"; false: none, also when the style has it */
  pageBreak?: boolean | null
  /**
   * the look of the paragraph's mark (of an empty line and what is typed there, of a list's number): that of a run
   * written from `src` with `set` over it, over what the mark has of its own (what is typed in the line has only the
   * look of the run). `bare`: text of no run of the file, and the mark, start from the style alone,
   * not from the mark of the paragraph this one is made from
   */
  mark?: { src?: SrcRef; set?: RunSet; bare?: boolean }
  /**
   * The paragraph mark before it was deleted as a tracked change, so it already looks as it will once that is accepted:
   * as the paragraph it is joined to. This is how it looked, for a reject; saved as a w:pPrChange. Null: the one of the
   * file is accepted
   */
  was?: PriorLook | null
  /** it starts from what the w:pPrChange of the file says its properties were (see `DocxDocument.changedPPr`) */
  old?: true
}

/** How a paragraph looked before a tracked change (`from`, `pd`: what it is written from), and whose the change is */
export interface PriorLook extends Pick<Paragraph, 'sid' | 'ps' | 'lst' | 'ilvl' | 'marker' | 'markSz' | 'markFont' | 'code' | 'pb'>, Pick<TrackMark, 'author' | 'date' | 'utc'> {
  from: number
  pd?: ParaDirty
}

export type SpecRun = SpecContent & Stands

type SpecContent =
  | { text: string; src?: SrcRef; set?: RunSet; lk?: string; cm?: string[]; tc?: TrackMark; mk?: string }
  | ((
      | { obj: 'copy'; src: SrcRef; size?: [number, number]; alt?: string; rid?: string; set?: RunSet }
      /** a check box or a list of a form: the runs of its field, `src` the one the model names it by */
      | { obj: 'form'; src: SrcRef; set?: RunSet }
      | { obj: 'image'; rid: string; w: number; h: number; name?: string; alt?: string }
      /** a picture that is not in the document: written as its words (see docx/away.ts) */
      | { obj: 'away'; at: string; alt?: string; linked?: boolean; mk?: string }
      /** `src`: the field of the file it is, written back from it */
      | { obj: 'field'; kind: 'PAGE' | 'NUMPAGES'; instr?: string; src?: SrcRef; set?: RunSet; other?: TrackMark; result?: string }
      /** a TeX formula with no source run (pasted): written as a new equation */
      | { obj: 'math'; math: TexMath; set?: RunSet }
      /** a symbol character with no source run (pasted from another document): written as a new w:sym */
      | { obj: 'sym'; sym: SymChar; set?: RunSet }
    ) & { lk?: string; cm?: string[]; tc?: TrackMark })

export interface ParaSpec {
  pid: number
  from: number
  orig?: Carried[]
  pd?: ParaDirty
  /** page-break separated parts */
  parts: SpecRun[][]
  /** the page break before each part after the first, where it is one of the file */
  breaks?: (PageBreak | null)[]
  /** the tracked change of its paragraph mark (see `Paragraph.end`); not said: the mark is none */
  end?: TrackMark
  pristine?: boolean
  /** the section break it ends with: that of a paragraph of the file (`SectionBreak.from`), or none; not said: its own, when it is the file's */
  keepSect?: number | boolean
}

export interface CellSpec {
  src?: [number, number]
  colSpan: number
  rowSpan: number
  paras: ParaSpec[]
  /**
   * Tables of the file inside the cell, written back as they are in it (they are not edited): each before the
   * paragraph `at` of `paras` (after the last one when `at` is their count), `src` as `Table.nest`
   */
  tables?: { at: number; src: [number, number, number] }[]
  /** fill colour; 'none' writes "no fill" (over the table style) */
  shd?: string
  /** CSS lines set by the user, per side ('none' for no line) */
  borders?: CellBorders
  vAlign?: 'top' | 'middle' | 'bottom'
  /** a new cell, like the one `src` is: noted on the mark a converter left on that (see `legacy/odf/odt-record.ts`) */
  made?: boolean
  /** as `TableCell`; absent: as the file has it */
  tc?: TrackMark | null
}

export interface TableSpec {
  tid: number
  item?: number
  cols: number[]
  /**
   * `made`: a new row, like the one `src` is (that one's properties, and nothing else of it); `before`, `tc`: as `TableRow`
   * (no `tc`: as the file has it); `hidden`, `header`: false where the row `src` is hidden, or a header row, and this one is not
   */
  rows: { src?: number; made?: boolean; before?: number; hidden?: false; header?: false; tc?: TrackMark | null; cells: CellSpec[] }[]
}

/**
 * Where blocks go in the body: next to the first of these that the worker has a place for. A block is named by its id: a
 * paragraph, a table new to the file (its `tid`), a table of the file (`fileTable`).
 */
export interface BlockPlace {
  /** the block they follow */
  anchor?: number
  /** the block they come before: the block before them has no place, or there is none */
  before?: number
  /** the nearest paragraph before them (the tables next to them may be gone by now: a collaborator deleted them) */
  near?: number
}

/** `BlockPlace`: for a table the worker has not (one new to the file, or one of the file brought back) */
export interface TableOp extends BlockPlace {
  tid: number
  item?: number
  /** null deletes the table */
  spec: TableSpec | null
  /** paragraphs of the table whose re-converted blocks to return (after style / list changes), as `EditOp.want` */
  want?: number[]
}

export interface EditOp {
  anchor: number
  list: ParaSpec[]
  remove?: number[]
  /** return re-converted blocks (needed after style/list changes) */
  want?: boolean
  /** where `list` goes when no paragraph is next to it (`anchor` only gives it what a new paragraph is made from) */
  beside?: BlockPlace
}

export interface EditResult {
  /** the look of a table new to the file, as it was written */
  look?: TableLook
  blocks: Record<number, Block[]>
  markers: Record<number, (ListMarker & { lst?: 'bullet' | 'number' }) | null>
  /** what the references to footnotes and endnotes show now, by `noteKey`: those the edit changed anywhere, and those in what it wrote */
  notes?: Record<string, string>
}

/** the tracked changes a document has left */
export interface ChangesLeft {
  /** all of them, as a save would write them, in the body and beside it */
  all: number
  /** there are some that the editor's model does not have: in headers, notes, tables of contents, changes of format… */
  rest: boolean
  /** the names of the tracked moves among `all`, each of which counts as one there */
  moves?: string[]
}

/** what accepting or rejecting the changes that the editor's model does not have did (see `settleChanges`), or taking that back */
export interface DocxSettled extends Pick<EditResult, 'markers' | 'notes'> {
  count: number
  /** the paragraphs to be converted again */
  pids: number[]
  /** those that go: nothing is left of them */
  drop: number[]
  /** the tables it touched, as they are now */
  tables: Table[]
  hf?: Pick<HFSetResult, 'headers' | 'titlePg' | 'sects'>
  page?: Pick<PageSetResult, 'page' | 'sects'>
  /** the text of footnotes or endnotes changed: what was read of them (`docx.notes`) is to be read again */
  noteText?: true
  /** the comments of the file whose text changed, as they are now */
  comments?: DocComment[]
  /** … by id, with what the file had and has: also one that was written since, whose text stays as it was written */
  texts?: [id: string, was: string, now: string][]
}

/** built-in paragraph styles the picker always offers (created on first use when missing) */
export type CanonStyle = 'normal' | 'title' | 'subtitle' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6'

export interface StyleInfo {
  id: string
  name: string
  next?: string
  canon?: CanonStyle
  /** heading level 0-8 (outline) */
  outline?: number
  /** run look of the style, for the style picker */
  preview?: { b?: boolean; i?: boolean; color?: string; sz?: number; font?: string }
}

/**
 * The look given to a paragraph style ("update style to match"). Only the properties present are touched;
 * null: the style stops defining the property and takes it from the style it is based on.
 */
export interface StyleLook {
  b?: boolean | null
  i?: boolean | null
  /** underline kind, 'none' for no underline */
  u?: string | null
  strike?: boolean | null
  /** '#rrggbb', or 'auto' */
  color?: string | null
  sz?: number | null
  /** raw font name */
  font?: string | null
  /** as a style says it: in a right-to-left paragraph 'left' is the start of the line, its right side */
  align?: 'left' | 'center' | 'right' | 'justify' | 'distribute' | null
  /** line spacing: a multiple, or pt when `lineRule` says so */
  line?: number | null
  lineRule?: 'exact' | 'atLeast'
  /** spacing before / after in pt */
  before?: number | null
  after?: number | null
}

export type HeaderFooters = Pick<DocxMeta, 'header' | 'footer' | 'firstHeader' | 'firstFooter' | 'evenHeader' | 'evenFooter' | 'parts' | 'refs'>

export type HFKind = 'header' | 'footer' | 'firstHeader' | 'firstFooter'

/**
 * One paragraph of a header / footer; `text` may hold {PAGE} and {NUMPAGES} (page number, page count). In a part the
 * document has, the lines are compared with those it has: what is the same is left as it is, and what is not said here
 * (`align`, `b`, `sz`) too.
 */
export interface HFLine {
  text: string
  align?: 'left' | 'center' | 'right'
  b?: boolean
  /** font size, pt; 0: none of its own, that of the style */
  sz?: number
}

/** how a document says it may be changed (w:documentProtection, enforced) */
export interface Protection {
  /** what may be changed: nothing, comments, everything as tracked changes, or the fields of the form */
  edit: 'readOnly' | 'comments' | 'trackedChanges' | 'forms'
  /** a password takes the protection off in Word (it is not asked for here) */
  password?: true
}

/** a change of the headers / footers of the document (the final section's, used by every page) */
export interface HFSet {
  /** new content per kind; [] empties it */
  parts?: Partial<Record<HFKind, HFLine[]>>
  /** a part's XML as it was (undo) */
  raw?: Partial<Record<HFKind, string>>
  /** different first page */
  titlePg?: boolean
}

export interface HFSetResult {
  headers: HeaderFooters
  titlePg: boolean
  /** see `DocxMeta.sects` */
  sects?: SectSetups
  /** the change that puts the headers / footers back */
  undo: HFSet
}

export interface StyleSetResult {
  styles: StyleInfo[]
  /** see `DocxMeta.marks` */
  marks?: Record<string, string>
  /** see `DocxMeta.looks` */
  looks?: Record<string, StyleText>
  /** paragraph styles that look different now (the style and those based on it); empty when nothing changed */
  changed: string[]
  /** the look that puts the style back as it was */
  undo: StyleLook
  /** the document has no such paragraph style */
  missing?: boolean
  /** headers / footers converted again, when the document has any */
  headers?: HeaderFooters
}

export interface CellBorders {
  t?: string
  r?: string
  b?: string
  l?: string
}

/** the sides of a cell, as `CellBorders` names them */
export type TableSide = 'r' | 't' | 'b' | 'l'

/** the margins of cells, pt */
export type CellMargins = Partial<Record<'top' | 'left' | 'bottom' | 'right', number>>

/** what one part of a table's look says of its cells */
export interface TableRegion {
  /** the fill; null: none, over what another part says */
  shd?: string | null
  /** CSS lines at the part's edges and between its cells ('none' for no line) */
  borders?: Partial<Record<'top' | 'left' | 'bottom' | 'right' | 'insideH' | 'insideV', string>>
  mar?: CellMargins
  vAlign?: 'top' | 'middle' | 'bottom'
}

/** see `dressTable` */
export interface TableLook {
  /** by the part of the table (`wholeTable`, `firstRow`, `band1Horz`… as w:tblStylePr names them): what the table style says */
  style: Record<string, TableRegion>
  /** the rows and the columns in a band */
  band: [number, number]
  /** the parts the table takes from its style (w:tblLook) */
  on: { firstRow: boolean; lastRow: boolean; firstCol: boolean; lastCol: boolean; hBand: boolean; vBand: boolean }
  /** what the table says itself (w:tblPr), over its style */
  own: Pick<TableRegion, 'borders' | 'mar'>
  /** the room between two cells, and between a cell and the table's edge (w:tblCellSpacing), in pt: cells do not share their lines then */
  gap?: number
  /** neither it nor its style says an indent, not even one of 0: see `tableShift` */
  noIndent?: boolean
  /** the marks (see marks.ts) its style says something of, on or off, for the text of some part of it, when it does */
  marks?: string
  /** the document's default paragraph style, which its rows end with (see `Edges` of spacing.ts) */
  plain?: string
}

/** what a cell says itself (w:tcPr), over its table's look */
export interface CellOwn {
  shd?: string | null
  borders?: CellBorders
  vAlign?: 'top' | 'middle' | 'bottom'
  mar?: CellMargins
}

export interface TableCell {
  blocks: Block[]
  /** what the cell says itself; `shd`, `vAlign`, `borders` and `pad` are that and what the table gives (see `dressTable`) */
  own?: CellOwn
  /** [row, tc] index in the original table XML (template for cell properties) */
  src?: [number, number]
  colSpan: number
  rowSpan: number
  w?: number
  shd?: string
  vAlign?: 'top' | 'middle' | 'bottom'
  /** its text is turned a quarter: read from the top down (`rl`) or from the bottom up (`lr`) */
  turn?: 'rl' | 'lr'
  /** the lines across it, as `CellBorders` gives them: from the top left corner down, from the bottom left one up */
  cross?: { down?: string; up?: string }
  borders: CellBorders
  pad: [number, number, number, number]
  /** properties changed by the user, written back as the cell's own */
  set?: { shd?: boolean; borders?: boolean; vAlign?: boolean }
  /** made in the editor, like the cell `src` */
  made?: boolean
  /** the cell was put in or deleted as a tracked change (w:cellIns, w:cellDel); null: it was, and that is decided */
  tc?: TrackMark | null
}

export interface TableRow {
  cells: TableCell[]
  /** what names it once rows or columns were put in or taken out: see `named` of react/docx/tables */
  id?: number
  /** columns of the grid the row leaves out before its first cell (w:gridBefore) */
  before?: number
  /** original row index */
  src?: number
  /** made in the editor, like the row `src` */
  made?: boolean
  h?: number
  exact?: boolean
  /** repeated at the top of each page (w:tblHeader); false: the row `src` is, and this one is not (see `insertRow` of react/docx/tables) */
  header?: boolean
  /** the row was put in or deleted as a tracked change (w:trPr/w:ins, w:del); null: it was, and that is decided */
  tc?: TrackMark | null
  /** the row is not shown (w:trPr/w:hidden); false: the file says so, and it no longer is (see `keepShown` of react/docx/tables) */
  hidden?: boolean
  /** the row is not split across pages (w:cantSplit) */
  cantSplit?: boolean
}

/** a table's width, in pt or as a share of the text's, and its columns' as shares of that */
export interface TableFit {
  pt?: number
  pct?: number
  cols: number[]
  /** the grid of the file counts where the table would not be much wider or narrower than that, or too narrow for its words (pt): see `fitIn` */
  grid?: { least: number }
  /** the width of the grid (pt): the table is as wide as that where it says about the same */
  wide?: number
  /** how much more than usual these two may differ, for the room between the cells (pt) */
  room?: number
}

export interface Table {
  t: 'tbl'
  /** its alternative text in the file (w:tblDescription, else w:tblCaption) */
  alt?: string
  /** what its cells look like by their places (absent in a table new in the editor until the worker has said) */
  look?: TableLook
  /** what names a table of the file at the top level: its body item, and which of that item's tables it is (see `tableId`) */
  item?: number
  /** set once the table is regenerated by the editor (new or structurally changed) */
  tid?: number
  /**
   * A table inside a cell: where it is in the XML of the table of the file that holds it (row, cell, which of the
   * cell's tables). When that table is written again from the editor's model, this one is copied from there
   */
  nest?: [number, number, number]
  /** the columns of the file's grid (pt) */
  cols: number[]
  /** what names each column, as `TableRow.id` */
  ids?: number[]
  /** the widths to go by instead of `cols`, where the grid of the file is not as the table and its cells say (see `tableFit`, `saidFit`) */
  fit?: TableFit
  rows: TableRow[]
  align?: 'left' | 'center' | 'right'
  indL?: number
  /**
   * a right-to-left table (w:bidiVisual): its columns from the right, and what it says about left and right the other way
   * round, `align` and `indL` too, but not the margins of its cells (see `shownCell`, `tableSide`)
   */
  bidi?: boolean
  /** it floats, text going round it (w:tblpPr): it stands where this says, and is anchored to the paragraph after it */
  fl?: Float
  w?: number
}

export interface PageSetup {
  w: number
  h: number
  mt: number
  mr: number
  mb: number
  ml: number
  header: number
  footer: number
  /** the margin above and below the file sets as an exact one (a negative number): while it is the margin, a tall header or footer does not move the text (see `textArea`) */
  fixedTop?: number
  fixedBottom?: number
  /** room for the binding beside a margin, in pt, and where it is (absent: on the left); see `sidesOf` */
  gutter?: number
  gutterAt?: 'top' | 'right'
  /** pages face each other: on an even one the left margin is that of the right side, and the other way (w:mirrorMargins) */
  mirror?: boolean
  /** text columns (absent: one) and the gap between them, in pt */
  cols?: number
  colGap?: number
  /** columns that are not equal: the width of each and the gap after it, in pt (then `colGap` says nothing) */
  colOwn?: [number, number][]
  /** a line stands between the columns (w:sep) */
  colSep?: true
}

/**
 * A change of the page setup, applied to every section (Word's "whole document"); only the keys present change. A size the
 * same way round as the last section's (`DocxMeta.page`) leaves each section portrait or landscape, one turned turns all.
 */
export interface PageSet {
  w?: number
  h?: number
  mt?: number
  mr?: number
  mb?: number
  ml?: number
  cols?: number
  colGap?: number
}

export interface PageSetResult {
  page: PageSetup
  /** see `DocxMeta.sects` */
  sects?: SectSetups
  /** the change that puts the page setup back */
  undo: PageSet
}

export interface SectionBreak {
  t: 'sect'
  page: PageSetup
  /**
   * how the section this block ends starts after the one before it: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage'
   * (the break after this block is the next section's kind)
   */
  kind: string
  sx?: SectExtra
  /** the paragraph of the file whose properties hold it (w:sectPr): the paragraph before this block is written with it */
  from?: number
}

export type Block = Paragraph | Table | SectionBreak

/** section breaks by the paragraph of the file they are from (a break block's `from`) */
export type SectSetups = Map<number, { page: PageSetup; sx: SectExtra }>

export interface DocxMeta {
  page: PageSetup
  /** which tracked move each change of the file is a half of, see `moveGroups` (said once all of the body is read) */
  moves?: Record<string, string>
  /** those of the keys of `moves` that are of text or of a paragraph mark */
  moveTexts?: string[]
  /** quick paragraph styles for the style picker */
  styles?: StyleInfo[]
  /** what a paragraph style alone says of the marks of its text (`marksStyled` in marks.ts), by the style's id; '': without one */
  marks?: Record<string, string>
  /** how text looks that has nothing but a paragraph style, by the style's id; '': without one */
  looks?: Record<string, StyleText>
  /** the style *List Paragraph* of the document, by its id: what Word gives an item and takes from it with its number */
  listPara?: string
  header?: Block[]
  footer?: Block[]
  firstHeader?: Block[]
  firstFooter?: Block[]
  /** the header / footer of even pages (used when `evenOdd`) */
  evenHeader?: Block[]
  evenFooter?: Block[]
  titlePg?: boolean
  /** different headers / footers for odd and even pages (w:evenAndOddHeaders) */
  evenOdd?: boolean
  /** body default font (CSS) and size */
  font?: string
  sz?: number
  /** the language of the document's text, as its default run properties say it (w:lang) */
  lang?: string
  /** where a tab goes without a tab stop set: every so many pt from the text margin (w:defaultTabStop); absent: half an inch */
  tab?: number
  /** the decimal symbol of the document, what a decimal tab stop aligns on (w:decimalSymbol, else by `lang`); absent: nothing says it */
  decimal?: string
  /** lines under text go on under the spaces a line ends with (w:ulTrailSpace: Word's "draw underline on trailing spaces") */
  ulTrail?: boolean
  /**
   * the space after a paragraph and the space before the next are added up (w:doNotUseHTMLParagraphAutoSpacing); absent:
   * the larger of the two is between them
   */
  addSpace?: boolean
  /** a justified line that ends with a line break is not stretched (w:doNotExpandShiftReturn); absent: it is, in the PDF as in Word */
  breakShort?: boolean
  /** text columns that a continuous section break ends are not balanced (w:noColumnBalance) */
  unbalanced?: boolean
  /**
   * laid out as Word does from 2013 on (compatibilityMode 15): the PDF makes the spaces of a justified line a little narrower
   * for one more word, and what stands at the top of a page follows its rules (`dropsSpace`, `flatEnd`)
   */
  modern?: boolean
  /**
   * its tables stand as in Word 2010 and earlier (compatibilityMode below 15, or none said): the text of the first cell in
   * line with the text around the table, its margin and line outside (see `tableReach`); absent: the line is in line
   */
  oldTables?: boolean
  /** no line starts with a small kana or the sign of a long vowel (w:strictFirstAndLastChars) */
  strict?: boolean
  /** the lines in table cells are on the line grid too (w:adjustLineHeightInTable) */
  gridCells?: boolean
  /** how the settings have notes numbered (a section's own `sx` wins) */
  notePr?: { foot?: NotePr; end?: NotePr }
  /** the color of the pages, '#rrggbb' (w:background, where the settings have it shown); absent: white */
  back?: string
  /** final page setup known (end of document reached) */
  final?: boolean
  /** how the last section (the body's sectPr) starts after the one before it: 'nextPage', 'continuous'… */
  sectKind?: string
  /** the last section's page numbers, header / footer references, borders… */
  sx?: SectExtra
  /** every header / footer part a section shows, by relationship id */
  parts?: Map<string, Block[]>
  /** the parts of the last section by kind (those the editor changes) */
  refs?: Partial<Record<HFKind, string>>
  /** the headers and footers the file's section breaks name, in order, by the paragraph each is from (see `sectionsOf`) */
  sectHf?: { from: number; hf: SectExtra['hf'] }[]
  /** the section breaks as a save writes them, once the page setup or a header / footer was changed here */
  sects?: SectSetups
}

export const DEFAULT_PAGE: PageSetup = { w: 612, h: 792, mt: 72, mr: 72, mb: 72, ml: 72, header: 36, footer: 36 }
