/**
 * The other files that the formulas of an OpenDocument spreadsheet read: `['file:///home/me/prices.ods'#$Prices.B1]`.
 * The cells read of each of their sheets stand in a table behind the sheets, named `'file:///home/me/prices.ods'#Prices`.
 * A workbook has them in `xl/externalLinks/externalLinkN.xml` (ECMA-376 part 1, 18.14), and its formulas name a file by
 * that number: `[1]Prices!B1`.
 */
import { type OoxmlPack, Part, SML_CT, SML_NS_R, XML_HEAD } from '../../ooxml'
import { escAttr } from '../../raw'
import { colIndex, quoteSheet } from '../../xlsx/formula/refs'
import { colName } from '../../xlsx/workbook'
import { child, type OdfPackage, type ONode } from './common'
import type { OtherSheet } from './ods-formula'

/** cells as the workbook writes them, by row and column */
export type KeptCells = Map<number, Map<number, string>>

interface Sheet {
  file: string
  name: string
  cells: KeptCells
}

/** the file and the sheet whose cells a table keeps, which its name alone tells (an apostrophe of the address is not doubled there) */
const keptOf = (table: ONode) => /^'([a-z][\w+.-]*:[^#]*)'#([\s\S]+)$/i.exec(table.attrs['table:name'] ?? '')

/** whether a table keeps the cells of another file: it is no sheet of this one */
export const isKept = (table: ONode): boolean => !!keptOf(table)

const keyOf = (file: string, sheet: string) => `${file}#${sheet.toLowerCase()}`

export class LinkedFiles {
  private tables = new Map<string, ONode>()
  /** the sheets asked for, null for one whose cells are not kept */
  private sheets = new Map<string, Sheet | null>()
  /** the files that formulas read, in the order of their numbers */
  private files: string[] = []

  /** `tables`: those that keep the cells of other files; `cells` reads one, undefined where it holds too many */
  constructor(
    private pkg: OdfPackage,
    tables: ONode[],
    private cells: (table: ONode) => KeptCells | undefined,
  ) {
    for (const t of tables) {
      const [, file, sheet] = keptOf(t)!
      this.tables.set(keyOf(file, sheet), t)
    }
  }

  /** what `read` makes of a formula or a name; where that is nothing, the files it names are not linked for it */
  reading(read: (other: OtherSheet) => string | undefined): string | undefined {
    const had = this.files.length
    const f = read(this.sheet)
    if (f === undefined) this.files.length = had
    return f
  }

  private sheet: OtherSheet = (file, name, cell) => {
    const key = keyOf(file, name)
    let sheet = this.sheets.get(key)
    if (sheet === undefined) this.sheets.set(key, (sheet = this.kept(key, file, name)))
    if (!sheet) return undefined
    // (a cell the table does not list is empty there; one a workbook does not list is #REF!)
    const [, col, row] = /^\$?([A-Z]*)\$?(\d*)$/.exec(cell)!
    const [r, c] = [row ? Number(row) - 1 : 0, col ? colIndex(col) : 0]
    const cells = sheet.cells.get(r) ?? new Map<number, string>()
    if (!cells.has(c)) sheet.cells.set(r, cells.set(c, `<cell r="${colName(c)}${r + 1}"/>`))
    if (!this.files.includes(file)) this.files.push(file)
    const book = `[${this.files.indexOf(file) + 1}]`
    return quoteSheet(name) === name ? book + name : quoteSheet(book + name)
  }

  private kept(key: string, file: string, name: string): Sheet | null {
    const table = this.tables.get(key)
    // (a name no sheet of Excel can have is none a formula can say)
    const cells = table && /^[^'[\]:*?/\\](?:[^[\]:*?/\\]{0,29}[^'[\]:*?/\\])?$/.test(name) ? this.cells(table) : undefined
    return cells ? { file, name, cells } : null
  }

  /** puts the files into the workbook's package; their parts, in the order of their numbers */
  write(pack: OoxmlPack): string[] {
    const inOrder = <T>(m: Map<number, T>) => [...m].sort(([a], [b]) => a - b)
    const all = [...this.sheets]
    return this.files.map((file, n) => {
      const sheets = all.flatMap(([key, s]) => (s?.file === file ? [{ ...s, key }] : []))
      const part = new Part(`xl/externalLinks/externalLink${n + 1}.xml`)
      const source = child(this.tables.get(sheets[0].key)!, 'table:table-source')?.attrs['xlink:href']
      const id = part.rel('externalLinkPath', (source ? this.pkg.target(source) : file).replace(/ /g, '%20'), true)
      const names = sheets.map((s) => `<sheetName val="${escAttr(s.name)}"/>`).join('')
      const data = sheets.map((s, k) => `<sheetData sheetId="${k}">${inOrder(s.cells).map(([r, row]) => `<row r="${r + 1}">${inOrder(row).map(([, x]) => x).join('')}</row>`).join('')}</sheetData>`).join('')
      pack.addPart(part, `${XML_HEAD}<externalLink ${SML_NS_R}><externalBook r:id="${id}"><sheetNames>${names}</sheetNames><sheetDataSet>${data}</sheetDataSet></externalBook></externalLink>`, `${SML_CT}.externalLink+xml`)
      return part.path.slice('xl/'.length)
    })
  }
}
