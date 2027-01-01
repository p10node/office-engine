/**
 * Excel 97-2003 binary workbooks (.xls: BIFF8 in the "Workbook" stream, [MS-XLS]) → XLSX. Excel 5.0 / 95 workbooks
 * (BIFF5, the "Book" stream: 8-bit strings in the workbook's code page) too. Cells keep their values, formats and
 * formulas (decoded to formula text, with the cached results), and sheets their layout, view, page setup,
 * hyperlinks and comments. Colors are the palette's, or the full colors (theme colors with tints) that Excel 2007+
 * adds. Charts become DrawingML charts (a chart sheet: a sheet with its chart); pictures,
 * conditional formats and data validation are left out.
 */
import type { Cfb } from '../cfb'
import { packXlsx, Part, SML_CT as SML, SML_NS, SML_NS_R as NS, smlDefinedNames, smlSheetName, smlVmlNotes, XML_HEAD, xlsxPack, type XlsxPackSheet } from '../../ooxml'
import { addDocProps, type DocProps } from '../props'
import { escAttr } from '../../raw'
import { colName, XlsxWorkbook } from '../../xlsx/workbook'
import { OpcPackage } from '../../opc'
import { digitPx } from '../../xlsx/digits'
import { isCellName } from '../../xlsx/formula/lexer'
import { BUILTIN_FORMATS } from '../../xlsx/numfmt'
import { fontOfSet } from '../rtf/codepage'
import { codepageDecoder, Parts, R, str8At } from './biff'
import { chartSheetSize, chartXml, emptyChartXml, type ChartEnv } from './chart'
import { chartSheetDrawingXml, drawingXml, type Anchor } from './drawing'
import { formulaText, quoteSheet, Unsupported, type FormulaEnv } from './formula'
import { readSheet, type Note, type SheetEnv, type SheetModel } from './sheet'
import { sheetXml, xstr, type SheetOut } from './sheet-xml'
import { BlobSource } from '../../source'
import { ZipArchive } from '../../zip'
import { packedTheme } from '../theme'
import { Palette, readFont, readXf, readXfExt, XlsxStyles, type Font, type Xf } from './styles'

/** built-in defined names (NAME records with fBuiltin) */
const BUILTIN_NAMES = [
  'Consolidate_Area', 'Auto_Open', 'Auto_Close', 'Extract', 'Database', 'Criteria', 'Print_Area', 'Print_Titles',
  'Recorder', 'Data_Form', 'Auto_Activate', 'Auto_Deactivate', 'Sheet_Title', '_FilterDatabase',
]

/** the built-in names an XLSX workbook has (as "_xlnm.Name") */
const XLNM = new Set(['Consolidate_Area', 'Extract', 'Database', 'Criteria', 'Print_Area', 'Print_Titles', 'Sheet_Title', '_FilterDatabase'])

interface BoundSheet {
  pos: number
  /** 0 visible, 1 hidden, 2 very hidden */
  state: number
  /** 0 worksheet, 1 macro sheet, 2 chart, 6 VBA module */
  type: number
  name: string
}

interface NameRec {
  flags: number
  name: string
  /** 1-based sheet index of a sheet-level name, 0 for the workbook */
  itab: number
  rgce: Uint8Array
  extra?: Uint8Array
}

interface Supbook {
  kind: 'self' | 'addin' | 'external'
  names: string[]
}

/** a link target as a URI: characters a URI cannot hold percent-encoded */
const uriText = (t: string) => t.replace(/[\s"<>{}|^`]/g, (ch) => '%' + ch.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0'))

/** Excel sheet names: no []:*?/\, at most 31 characters, unique */
const sheetName = (name: string, used: Set<string>) => smlSheetName(name, used, true)

/**
 * The calculation engine from which the results in a file are all taken as they are ([MS-XLS] 2.4.215: a program computes all formulas
 * of a file whose engine is older than its own). 114210 is that of the specification's example, of an Excel that wrote
 * .xls as its own format. Older Excel writes the results it computed, but other programs write an old number over
 * results they did not compute (LibreOffice: 101716, and 0 for a text). Where a result cannot be computed here, the
 * file's stays in any case.
 */
const KEPT_RECALC_ID = 114210

class XlsBook {
  biff: 5 | 8 = 8
  text8: (b: Uint8Array) => string = codepageDecoder(1252)
  date1904 = false
  /** by sheet name, the formula cells stored as the number 0 in a file whose engine is older than `KEPT_RECALC_ID` */
  readonly zeros = new Map<string, Set<number>>()
  /** the calculation engine that last computed the file (RECALCID): none in a file of Excel 97 or before */
  private recalcId?: number
  /** cells hold what their number formats show (CALCPRECISION) */
  private precisionAsShown = false
  fonts: Font[] = []
  xfs: Xf[] = []
  formats = new Map<number, string>()
  palette = new Palette()
  sheets: BoundSheet[] = []
  names: NameRec[] = []
  supbooks: Supbook[] = []
  /** EXTERNSHEET: [supbook, first sheet, last sheet] */
  xti: [number, number, number][] = []
  /** BIFF5 EXTERNSHEET: the sheet name of an own-sheet entry */
  extern5: (string | null)[] = []
  sst: { text: string; runs?: number[] }[] = []
  activeTab = 0
  firstTab = 0
  /** sheet names as written */
  sheetNames: string[] = []
  /** the end of the globals substream */
  globalsEnd = 0
  /** XFEXT records (Excel 2007+ full colors), read once the theme is known */
  xfExts: Uint8Array[] = []
  /** the THEME record's theme file (a ZIP package), when the workbook has its own theme */
  theme?: Uint8Array

  private dv: DataView

  constructor(
    private data: Uint8Array,
    private props?: DocProps,
    /** by sheet name, texts that take the place of stored zeros (`textsOfZeros`) */
    private texts?: ReadonlyMap<string, ReadonlyMap<number, string>>,
  ) {
    this.dv = new DataView(data.buffer, data.byteOffset, data.byteLength)
  }

  /** the CONTINUE records after `pos` */
  private continues(pos: number): { parts: Uint8Array[]; pos: number } {
    const parts: Uint8Array[] = []
    const { dv, data } = this
    while (pos + 4 <= data.length && dv.getUint16(pos, true) === R.CONTINUE) {
      const len = dv.getUint16(pos + 2, true)
      parts.push(data.subarray(pos + 4, Math.min(data.length, pos + 4 + len)))
      pos += 4 + len
    }
    return { parts, pos }
  }

  private str(b: Uint8Array, at: number, cch: number): string {
    return this.biff === 8 ? str8At(b, at, cch).text : this.text8(b.subarray(at, at + cch))
  }

  readGlobals() {
    const { dv, data } = this
    if (data.length < 8) throw new Error('Excel workbook stream is empty')
    const first = dv.getUint16(0, true)
    if (first === 0x0009 || first === 0x0209 || first === 0x0409) throw new Error('Excel 2.x-4.0 workbooks are not supported')
    if (first !== R.BOF) throw new Error('Not an Excel workbook (no BOF record)')
    const vers = dv.getUint16(4, true)
    const dt = dv.getUint16(6, true)
    if (dt === 0x0100) throw new Error('Excel 4.0 workbooks are not supported')
    // BIFF8 has a 16-byte BOF
    this.biff = vers === 0x0600 ? 8 : vers === 0x0500 ? 5 : dv.getUint16(2, true) >= 16 ? 8 : 5
    // not workbook globals: a worksheet alone (as some programs write)
    if (dt !== 0x0005) {
      this.sheets.push({ pos: 0, state: 0, type: 0, name: 'Sheet1' })
      return
    }
    let pos = 0
    while (pos + 4 <= data.length) {
      const type = dv.getUint16(pos, true)
      const len = dv.getUint16(pos + 2, true)
      const o = pos + 4
      pos = Math.min(data.length, o + len)
      const rec = data.subarray(o, pos)
      const n = rec.length
      const b8 = this.biff === 8
      switch (type) {
        case R.EOF:
          this.globalsEnd = pos
          return
        case R.CODEPAGE:
          if (n >= 2) this.text8 = codepageDecoder(dv.getUint16(o, true))
          break
        case R.RECALCID:
          if (n >= 8) this.recalcId = dv.getUint32(o + 4, true)
          break
        case R.CALCPRECISION:
          this.precisionAsShown = n >= 2 && dv.getUint16(o, true) === 0
          break
        case R.DATEMODE:
          this.date1904 = n >= 2 && dv.getUint16(o, true) === 1
          break
        case R.FONT:
          if (n >= 15) this.fonts.push(readFont(rec, fontOfSet(this.str(rec, 15, rec[14]), rec[12])))
          break
        case R.FORMAT: {
          let code: string | undefined
          if (b8 && n >= 5) code = str8At(rec, 4, dv.getUint16(o + 2, true)).text
          else if (!b8 && n >= 3) code = this.text8(rec.subarray(3, 3 + rec[2]))
          if (code !== undefined) this.formats.set(dv.getUint16(o, true), /^general$/i.test(code) ? 'General' : code)
          break
        }
        case R.XF:
          if (n >= (b8 ? 20 : 16)) this.xfs.push(readXf(rec, this.biff))
          break
        case R.PALETTE:
          this.palette.read(rec)
          break
        case R.BOUNDSHEET:
          if (n >= 8) this.sheets.push({ pos: dv.getUint32(o, true), state: rec[4] & 3, type: rec[5], name: this.str(rec, 7, rec[6]) })
          break
        case R.WINDOW1:
          if (n >= 14) {
            this.activeTab = dv.getUint16(o + 10, true)
            this.firstTab = dv.getUint16(o + 12, true)
          }
          break
        case R.SST: {
          const more = this.continues(pos)
          pos = more.pos
          this.readSst(new Parts([rec, ...more.parts]))
          break
        }
        case R.SUPBOOK: {
          const cch = n >= 4 ? dv.getUint16(o + 2, true) : 0
          this.supbooks.push({ kind: cch === 0x0401 ? 'self' : cch === 0x3a01 ? 'addin' : 'external', names: [] })
          break
        }
        case R.EXTERNNAME:
          if (n >= 7 && this.supbooks.length) this.supbooks[this.supbooks.length - 1].names.push(this.str(rec, 7, rec[6]))
          break
        case R.EXTERNSHEET: {
          if (b8) {
            const more = this.continues(pos)
            pos = more.pos
            const p = new Parts([rec, ...more.parts])
            const count = p.u16()
            for (let i = 0; i < count && !p.eof; i++) this.xti.push([p.u16(), p.u16(), p.u16()])
          } else {
            // BIFF5: 0x03 + the name of a sheet of this workbook, 0x04: this workbook; others are other files
            const kind = rec[1]
            this.extern5.push(kind === 0x03 ? this.text8(rec.subarray(2, 1 + rec[0])) : kind === 0x04 ? '' : null)
          }
          break
        }
        case R.XFEXT:
          this.xfExts.push(rec)
          break
        case R.THEME: {
          // the theme file, continued in CONTINUEFRT12 records (each after its 12-byte header)
          const parts = [rec.subarray(16)]
          while (pos + 4 <= data.length && dv.getUint16(pos, true) === R.CONTINUEFRT12) {
            const len = dv.getUint16(pos + 2, true)
            parts.push(data.subarray(Math.min(data.length, pos + 16), Math.min(data.length, pos + 4 + len)))
            pos += 4 + len
          }
          if (n >= 16 && dv.getUint32(o + 12, true) === 0) this.theme = concat(parts)
          break
        }
        case R.NAME: {
          const more = this.continues(pos)
          pos = more.pos
          const all = more.parts.length ? concat([rec, ...more.parts]) : rec
          this.readName(all)
          break
        }
      }
    }
    this.globalsEnd = pos
  }

  private readSst(p: Parts) {
    p.skip(4)
    const unique = p.u32()
    for (let i = 0; i < unique && !p.eof; i++) this.sst.push(p.str(2))
  }

  private readName(b: Uint8Array) {
    if (b.length < 14) return
    const u16 = (o: number) => b[o] | (b[o + 1] << 8)
    const flags = u16(0)
    const cch = b[3]
    const cce = u16(4)
    const itab = u16(8)
    let name: string
    let at: number
    if (this.biff === 8) {
      const s = str8At(b, 14, cch)
      name = s.text
      at = s.end
    } else {
      name = this.text8(b.subarray(14, 14 + cch))
      at = 14 + cch
    }
    if (flags & 0x20) {
      const builtin = BUILTIN_NAMES[name.charCodeAt(0)]
      name = builtin ? (XLNM.has(builtin) ? '_xlnm.' + builtin : builtin) : ''
    }
    const rec: NameRec = { flags, name, itab, rgce: b.subarray(at, at + cce) }
    if (this.biff === 8 && b.length > at + cce) rec.extra = b.subarray(at + cce)
    this.names.push(rec)
  }

  /** the formula environment of the workbook */
  formulaEnv(): FormulaEnv {
    const sheetPrefix = (first: number, last: number): string | null => {
      if (first === 0xfffe) return ''
      const a = this.sheetNames[first]
      const b = this.sheetNames[last]
      if (a === undefined || b === undefined) return null
      if (first === last) return `${quoteSheet(a)}!`
      return quoteSheet(a) === a && quoteSheet(b) === b ? `${a}:${b}!` : `'${a.replace(/'/g, "''")}:${b.replace(/'/g, "''")}'!`
    }
    const env: FormulaEnv = {
      biff: this.biff,
      sheetRef: (ixti) => {
        const x = this.xti[ixti]
        if (!x) return null
        const book = this.supbooks[x[0]]
        if (book && book.kind !== 'self') throw new Unsupported('Reference to another workbook')
        return sheetPrefix(x[1], x[2])
      },
      sheetRef5: (ixals, first, last) => {
        // a positive index: an EXTERNSHEET entry, which names another file unless it is this one
        if (ixals > 0 && (this.extern5[ixals - 1] ?? null) === null) throw new Unsupported('Reference to another workbook')
        return first === 0xffff ? null : sheetPrefix(first, last)
      },
      name: (index, sheet) => {
        const n = this.names[index - 1]
        if (!n || !n.name) throw new Unsupported('Unknown name')
        if (n.flags & 0x0e) return n.name
        const local = n.itab ? n.itab - 1 : -1
        return local >= 0 && local !== sheet && this.sheetNames[local] !== undefined ? `${quoteSheet(this.sheetNames[local])}!${n.name}` : n.name
      },
      nameX: (ixti, index) => {
        const x = this.xti[ixti]
        const book = x && this.supbooks[x[0]]
        if (!book) throw new Unsupported('Unknown name')
        if (book.kind === 'self') return env.name(index, -1)
        if (book.kind !== 'addin' || !book.names[index - 1]) throw new Unsupported('Name in another workbook')
        return book.names[index - 1]
      },
      text8: (b) => this.text8(b),
    }
    return env
  }

  /** where each sheet's substream starts: its BoundSheet offset, or the next substream when that is not a BOF */
  private sheetStarts(): number[] {
    const { dv, data } = this
    const isBof = (p: number) => p >= 0 && p + 8 <= data.length && dv.getUint16(p, true) === R.BOF
    if (this.sheets.every((s) => isBof(s.pos))) return this.sheets.map((s) => s.pos)
    // the substreams in order, after the globals
    const found: number[] = []
    let depth = 0
    for (let pos = this.globalsEnd; pos + 4 <= data.length; ) {
      const type = dv.getUint16(pos, true)
      if (type === R.BOF) {
        if (!depth) found.push(pos)
        depth++
      } else if (type === R.EOF) depth = Math.max(0, depth - 1)
      pos += 4 + dv.getUint16(pos + 2, true)
    }
    return this.sheets.map((s, k) => (isBof(s.pos) ? s.pos : (found[k] ?? -1)))
  }

  async convert(): Promise<Blob> {
    this.readGlobals()
    if (this.xfExts.length) {
      // (its own theme, in the THEME record, or Office 2007's)
      const theme = await packedTheme(this.theme)
      for (const b of this.xfExts) readXfExt(b, this.xfs, this.palette, theme)
    }
    const used = new Set<string>()
    if (!this.sheets.length) this.sheets.push({ pos: -1, state: 0, type: 0, name: 'Sheet1' })
    this.sheetNames = this.sheets.map((s) => sheetName(s.name, used))
    // a name such as TAX2024 is a cell in the larger sheet of an XLSX workbook: it is called _TAX2024 there, as Excel does
    // it (not a built-in name, nor that of a macro or a function)
    const names = this.names.filter((n) => !(n.flags & 0x2e))
    const renamed = smlDefinedNames(names.map((n) => n.name), (n) => (isCellName(n) ? `_${n}`.slice(0, 255) : n))
    const nameNow = (name: string) => renamed.get(name.toLowerCase()) ?? name
    for (const n of names) n.name = nameNow(n.name)
    const styles = new XlsxStyles(this.fonts, this.xfs, this.formats, this.palette)
    const strings = new SharedStrings(this.sst, styles)
    const formulas = this.formulaEnv()
    const env: SheetEnv = {
      biff: this.biff,
      styles,
      palette: this.palette,
      formulas,
      string: (text, runs) => strings.add(text, runs),
      sstCount: this.sst.length,
      text8: this.text8,
    }
    const starts = this.sheetStarts()
    // AutoFilter ranges: the sheets' _FilterDatabase names
    const filters = new Map<number, string>()
    for (const n of this.names) {
      if (n.name !== '_xlnm._FilterDatabase' || !n.itab) continue
      try {
        const t = formulaText(formulas, n.rgce, n.extra, 0, 0, true, n.itab - 1)
        const ref = t.slice(t.lastIndexOf('!') + 1).replace(/\$/g, '')
        if (/^[A-Z]+\d+(:[A-Z]+\d+)?$/.test(ref)) filters.set(n.itab - 1, ref)
      } catch {
        // no AutoFilter
      }
    }
    const chartEnv: ChartEnv = {
      formulas,
      palette: this.palette,
      font: (i) => styles.font(i),
      format: (id) => this.formats.get(id) ?? BUILTIN_FORMATS[id],
      date1904: this.date1904,
    }
    /** a chart that cannot be read leaves a box in its place: the workbook converts either way */
    const chartOrBox = (pos: number, sheet: number) => {
      try {
        return chartXml(chartEnv, this.data, pos, sheet)
      } catch {
        return emptyChartXml()
      }
    }
    /** the sheets with charts: their drawing part and chart parts */
    // (the widths count digits of the first font, which is the one the styles are written with first)
    const digit = digitPx(this.fonts[0]?.name || 'Arial', (this.fonts[0]?.height ?? 0) / 20 || 10)
    const drawings = new Map<number, { xml: string; charts: string[] }>()
    let iterate: SheetModel['iterate'] | undefined
    const outs: SheetOut[] = this.sheets.map((s, k) => {
      const at = starts[k]
      // a chart sheet: a sheet with its chart alone, at its size
      if (s.type === 2 && at >= 0) {
        drawings.set(k, { xml: chartSheetDrawingXml(chartSheetSize(this.data, at)), charts: [chartOrBox(at, k)] })
        return { xml: [XML_HEAD, `<worksheet ${NS}><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetData/>`, '</worksheet>'], links: [], notes: [], selected: false, zeros: [] }
      }
      if ((s.type !== 0 && s.type !== 1) || at < 0) return { xml: [XML_HEAD, `<worksheet ${NS}><sheetData/>`, '</worksheet>'], links: [], notes: [], selected: false, zeros: [] }
      const model = readSheet(env, this.data, at)
      if (model.iterate.on !== undefined) iterate ??= model.iterate
      for (const l of model.links) {
        // (a place in this workbook, which may be a name: `TAX2024`, `Costs!TAX2024`)
        if (l.target || !l.location) continue
        const at = l.location.lastIndexOf('!') + 1
        l.location = l.location.slice(0, at) + nameNow(l.location.slice(at))
      }
      const charts: string[] = []
      const anchors: Anchor[] = []
      for (const c of model.charts) {
        charts.push(chartOrBox(c.pos, k))
        anchors.push(c.anchor)
      }
      if (charts.length) drawings.set(k, { xml: drawingXml(model, anchors, digit), charts })
      return sheetXml(env, model, k, { autoFilter: model.autoFilter ? filters.get(k) : undefined, texts: this.texts?.get(this.sheetNames[k]) })
    })

    // a workbook shows at least one sheet, and its active tab is one of them
    const states = this.sheets.map((s) => s.state)
    if (states.every((s) => s)) states[0] = 0
    let active = this.activeTab < states.length && !states[this.activeTab] ? this.activeTab : states.findIndex((s) => !s)
    if (active < 0) active = 0
    outs.forEach((o, k) => {
      if (o.selected && k !== active) {
        const head = o.xml.findIndex((x) => x.startsWith('<sheetViews>'))
        if (head >= 0) o.xml[head] = o.xml[head].replace(' tabSelected="1"', '')
      }
    })

    const pack = xlsxPack(outs.length)
    addDocProps(pack, this.props)
    // VML shape ids come in blocks of 1024, each block used once in the workbook
    let block = 1
    let chartCount = 0
    const packSheets: XlsxPackSheet[] = outs.map((o, k) => {
      const part = new Part(`xl/worksheets/sheet${k + 1}.xml`)
      o.links.forEach((l) => {
        // one each: the sheet numbers its links in their order
        if (l.target) part.addRel('hyperlink', uriText(l.target), true)
      })
      // the drawing comes before the comments' one
      let tail = ''
      const drawing = drawings.get(k)
      if (drawing) {
        const sheetDrawing = new Part(`xl/drawings/drawing${k + 1}.xml`)
        tail += `<drawing r:id="${part.rel('drawing', `../drawings/drawing${k + 1}.xml`)}"/>`
        // the drawing numbers its charts in their order
        drawing.charts.forEach((xml) => {
          const chart = `charts/chart${++chartCount}.xml`
          sheetDrawing.addRel('chart', `../${chart}`)
          pack.add(`xl/${chart}`, xml, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
        })
        pack.add(sheetDrawing.path, drawing.xml, 'application/vnd.openxmlformats-officedocument.drawing+xml', sheetDrawing)
      }
      if (o.notes.length) {
        pack.addDefault('vml')
        part.rel('comments', `../comments${k + 1}.xml`)
        const vmlRid = part.rel('vmlDrawing', `../drawings/vmlDrawing${k + 1}.vml`)
        tail += `<legacyDrawing r:id="${vmlRid}"/>`
        pack.add(`xl/comments${k + 1}.xml`, commentsXml(o.notes), `${SML}.comments+xml`)
        pack.add(`xl/drawings/vmlDrawing${k + 1}.vml`, smlVmlNotes(o.notes.map((n) => ({ r: n.r, c: n.c, shown: n.show })), block))
        block += Math.ceil((o.notes.length + 1) / 1024)
      }
      if (tail) o.xml[o.xml.length - 1] = `${tail}</worksheet>`
      return {
        name: this.sheetNames[k],
        data: o.xml.join(''),
        part,
        state: states[k] === 2 ? 'veryHidden' : states[k] ? 'hidden' : undefined,
      }
    })

    if ((this.recalcId ?? 0) < KEPT_RECALC_ID) outs.forEach((o, k) => o.zeros.length && this.zeros.set(this.sheetNames[k], new Set(o.zeros)))

    const first = Math.min(this.firstTab, active)
    return packXlsx({
      converted: true,
      pack,
      sheets: packSheets,
      stylesXml: styles.xml(),
      sharedStringsXml: strings.xml(),
      activeTab: active,
      firstSheet: first > 0 && !states[first] ? first : undefined,
      date1904: this.date1904,
      definedNames: this.definedNames(formulas),
      // formulas the file has no results for: computed on load
      fullCalcOnLoad: outs.some((o) => o.uncached),
      iterate: iterate?.on ? iterate : undefined,
      precisionAsShown: this.precisionAsShown,
    })
  }

  /** <definedNames>: the workbook's names that an XLSX workbook can hold */
  private definedNames(env: FormulaEnv): string {
    const seen = new Set<string>()
    const out: string[] = []
    for (const n of this.names) {
      // macro and function names, Excel 2007 function placeholders
      if (!n.name || n.flags & 0x0e || /^_xlfn\./i.test(n.name) || !n.rgce.length) continue
      const local = n.itab ? n.itab - 1 : undefined
      if (local !== undefined && local >= this.sheets.length) continue
      const key = `${n.name.toLowerCase()}|${local ?? ''}`
      if (seen.has(key)) continue
      let text: string
      try {
        text = formulaText(env, n.rgce, n.extra, 0, 0, true, local ?? -1, true)
      } catch {
        continue
      }
      seen.add(key)
      out.push(`<definedName name="${escAttr(n.name)}"${local !== undefined ? ` localSheetId="${local}"` : ''}${n.flags & 1 ? ' hidden="1"' : ''}>${xstr(text)}</definedName>`)
    }
    return out.length ? `<definedNames>${out.join('')}</definedNames>` : ''
  }
}

/** sharedStrings.xml: the workbook's SST (same indexes), then the strings of LABEL cells */
class SharedStrings {
  private extra = new Map<string, number>()
  private extraList: { text: string; runs?: number[] }[] = []

  constructor(
    private sst: { text: string; runs?: number[] }[],
    private styles: XlsxStyles,
  ) {}

  add(text: string, runs?: number[]): number {
    if (runs?.length) {
      this.extraList.push({ text, runs })
      return this.sst.length + this.extraList.length - 1
    }
    let id = this.extra.get(text)
    if (id === undefined) {
      id = this.sst.length + this.extraList.length
      this.extra.set(text, id)
      this.extraList.push({ text })
    }
    return id
  }

  private si(s: { text: string; runs?: number[] }): string {
    const t = (x: string) => `<t${/^\s|\s$|\n/.test(x) ? ' xml:space="preserve"' : ''}>${xstr(x)}</t>`
    const { text, runs } = s
    if (!runs?.length) return `<si>${t(text)}</si>`
    let xml = ''
    let at = 0
    let font = -1
    for (let k = 0; k <= runs.length; k += 2) {
      const next = k < runs.length ? Math.min(text.length, runs[k]) : text.length
      if (next > at) xml += font < 0 ? `<r>${t(text.slice(at, next))}</r>` : `<r>${this.styles.runProps(font)}${t(text.slice(at, next))}</r>`
      if (next >= at) at = next
      if (k < runs.length) font = runs[k + 1]
    }
    return `<si>${xml || t(text)}</si>`
  }

  xml(): string {
    const all = this.sst.length + this.extraList.length
    const parts = [`${XML_HEAD}<sst ${SML_NS} count="${all}" uniqueCount="${all}">`]
    for (let i = 0; i < this.sst.length; i += 4096) parts.push(this.sst.slice(i, i + 4096).map((s) => this.si(s)).join(''))
    parts.push(this.extraList.map((s) => this.si(s)).join(''))
    parts.push('</sst>')
    return parts.join('')
  }
}

function concat(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((s, p) => s + p.length, 0))
  let o = 0
  for (const p of parts) {
    out.set(p, o)
    o += p.length
  }
  return out
}

/** xl/commentsN.xml: the notes, their author's name in bold when the text starts with it */
function commentsXml(notes: Note[]): string {
  const authors: string[] = []
  const list = notes.map((n) => {
    let a = authors.indexOf(n.author)
    if (a < 0) a = authors.push(n.author) - 1
    const run = (text: string, bold: boolean) =>
      `<r><rPr>${bold ? '<b/>' : ''}<sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t xml:space="preserve">${xstr(text)}</t></r>`
    const head = n.author && n.text.startsWith(n.author + ':') ? n.author.length + 1 : 0
    const body = (head ? run(n.text.slice(0, head), true) : '') + (n.text.length > head || !head ? run(n.text.slice(head), false) : '')
    return `<comment ref="${colName(n.c)}${n.r + 1}" authorId="${a}"><text>${body}</text></comment>`
  })
  return (
    `${XML_HEAD}<comments ${SML_NS}><authors>${authors.map((a) => `<author>${xstr(a)}</author>`).join('')}</authors>` +
    `<commentList>${list.join('')}</commentList></comments>`
  )
}

/** The workbook stream of a compound file (`Book`: Excel 5.0 / 95). */
export function xlsStream(cfb: Cfb): Uint8Array {
  const stream = cfb.stream('Workbook') ?? cfb.stream('Book')
  if (!stream) throw new Error('Not an Excel workbook (no Workbook stream)')
  return stream
}

/**
 * Converts a BIFF5 / BIFF8 workbook stream (the records, as some programs write them without a compound file) to an
 * XLSX file. `props`: what the compound file says of the workbook.
 */
export async function biffToXlsx(stream: Uint8Array, props?: DocProps): Promise<Blob> {
  const book = new XlsBook(stream, props)
  const file = await book.convert()
  if (!book.zeros.size) return file
  // a writer that computes nothing (LibreOffice) stores 0 for a formula whose result is a text: those that give a
  // text are written again with it. Everything else in the file stays as it is stored.
  try {
    const texts = await textsOfZeros(file, book.zeros)
    return texts.size ? new XlsBook(stream, props, texts).convert() : file
  } catch (e) {
    console.warn('[office-engine] formulas stored as 0 were not computed:', (e as Error).message)
    return file
  }
}

/** what the formulas at `zeros` of the converted `file` give, where that is a text */
async function textsOfZeros(file: Blob, zeros: ReadonlyMap<string, ReadonlySet<number>>): Promise<Map<string, Map<number, string>>> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(file)))
  return (await XlsxWorkbook.open(pkg, 'xl/workbook.xml')).textsAt(zeros)
}
