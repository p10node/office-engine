import { describe, expect, test } from 'bun:test'
import { at, book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

/** a header, four rows to fill; the values of two lists in columns E and F */
const GRID: (CellSpec | null)[][] = [
  ['Item', 'Color', 'Size', 'Qty', 'S', 1],
  ['Shirt', null, null, null, 'M', 2],
  ['Hat', null, null, null, 'L', 2.5],
  ['Sock', null, null, null, null, null],
  ['Scarf', null, null, null, 'XL', null],
]

/** a typed list that stops (with the file's own message), a list held by cells that only warns, a list of numbers, a whole number */
const RULES =
  `<dataValidations count="4">` +
  `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Color" error="Pick a color.&#10;Red, Green or Blue." promptTitle="Color" prompt="One of three" sqref="B2:B5"><formula1>"Red,Green,Blue"</formula1></dataValidation>` +
  `<dataValidation type="list" errorStyle="warning" allowBlank="1" showErrorMessage="1" sqref="C2:C5"><formula1>$E$1:$E$5</formula1></dataValidation>` +
  `<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="D2:D5"><formula1>$F$1:$F$3</formula1></dataValidation>` +
  `<dataValidation type="whole" operator="between" allowBlank="1" showErrorMessage="1" sqref="G2:G5 I2"><formula1>1</formula1><formula2>10</formula2></dataValidation>` +
  `</dataValidations>`

const open = async (tail = RULES, extra: Partial<Parameters<typeof book>[0]> = {}, more: { name: string; rows?: string; tail?: string }[] = []) =>
  openBook(await book({ sheets: [{ name: 'Data', rows: rows(GRID), tail }, ...more], ...extra }))

const op = (o: Opened, x: unknown, sheet = 0) => o.engine.call('xlsx.sheetOp', [sheet, x]) as Promise<any>
const rule = async (o: Opened, ref: string, sheet = 0) => ((await o.engine.call('xlsx.cell', [sheet, at(ref).r, at(ref).c])) as any)?.validation
const list = (o: Opened, ref: string, sheet = 0) => o.engine.call('xlsx.listValues', [sheet, at(ref).r, at(ref).c]) as Promise<any>
const sheetXml = async (o: Opened, n = 1) => (await o.save()).text(`xl/worksheets/sheet${n}.xml`)
const rulesOf = (xml: string) => /<dataValidations\b[\s\S]*?<\/dataValidations>/.exec(xml)?.[0] ?? ''
/** what a person types (`xlsx.set` on its own takes every value) */
const type = (o: Opened, ref: string, input: string) => o.engine.call('xlsx.set', [0, [{ ...at(ref), input }], { validate: true }])
const failure = async (p: Promise<unknown>) => p.then(() => null, (e: Error) => e.message)

describe('xlsx data validation', () => {
  test('the lists of a file are read: what a cell takes, typed in the rule or held by cells', async () => {
    const o = await open()
    expect(await rule(o, 'B3')).toEqual({ type: 'list', prompt: { title: 'Color', text: 'One of three' }, dropdown: true, values: ['Red', 'Green', 'Blue'], strict: true })
    expect(await rule(o, 'C2')).toEqual({ type: 'list', dropdown: true, source: '$E$1:$E$5', strict: false })
    // the other kinds are told, and nothing more
    expect(await rule(o, 'G4')).toEqual({ type: 'whole' })
    expect(await rule(o, 'I2')).toEqual({ type: 'whole' })
    expect(await rule(o, 'A2')).toBeUndefined()
    expect(await list(o, 'B2')).toEqual({ values: ['Red', 'Green', 'Blue'], inputs: ['Red', 'Green', 'Blue'] })
    // the cells of the range as they show, the empty one left out
    expect(await list(o, 'C5')).toEqual({ values: ['S', 'M', 'L', 'XL'], inputs: ['S', 'M', 'L', 'XL'] })
    // numbers: each once
    expect(await list(o, 'D2')).toEqual({ values: ['1', '2', '2.5'], inputs: ['1', '2', '2.5'] })
    expect(await list(o, 'A1')).toEqual({ values: [], inputs: [] })
    expect(await list(o, 'G2')).toEqual({ values: [], inputs: [] })
  })

  test('a list held by cells whose format hides their text still offers it', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode=";;;"/></numFmts>` +
      `<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B1"><formula1>$A$1:$A$2</formula1></dataValidation></dataValidations>`
    const hidden = (v: string) => ({ v, s: 1 })
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: rows([[hidden('Red')], [hidden('Blue')]]), tail }], styles }))
    expect(await list(o, 'B1')).toEqual({ values: ['Red', 'Blue'], inputs: ['Red', 'Blue'] })
    expect(await failure(type(o, 'B1', 'Blue'))).toBeNull()
  })

  test('a format changes what a list offers only where it places the text', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="0;0;0;&quot;-&quot;"/><numFmt numFmtId="165" formatCode="&quot;item &quot;@"/></numFmts>` +
      `<cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="165" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const tail = `<dataValidations count="2"><dataValidation type="list" sqref="C1"><formula1>$A$1:$A$3</formula1></dataValidation><dataValidation type="list" sqref="D1"><formula1>$B$1:$B$2</formula1></dataValidation></dataValidations>`
    const as = (s: number) => (v: string) => ({ v, s })
    const grid = [[as(1)(''), as(2)('Red')], [as(1)('Red'), as(2)('Blue')], [as(1)('a'), null]]
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: rows(grid), tail }], styles }))
    // replaced by a literal (one that holds the text "a" or not): the text itself, and no entry for the empty one
    expect(await list(o, 'C1')).toEqual({ values: ['Red', 'a'], inputs: ['Red', 'a'] })
    expect(await list(o, 'D1')).toEqual({ values: ['item Red', 'item Blue'], inputs: ['Red', 'Blue'] })
  })

  test('a list on another sheet, a defined name, a range written for the first cell (the others read it moved)', async () => {
    const tail =
      `<dataValidations count="3">` +
      `<dataValidation type="list" showDropDown="1" showErrorMessage="1" sqref="B2:B5"><formula1>Lists!$A$1:$A$3</formula1></dataValidation>` +
      `<dataValidation type="list" showErrorMessage="1" sqref="C2:C5"><formula1>Sizes</formula1></dataValidation>` +
      `<dataValidation type="list" showErrorMessage="1" sqref="D2:D3"><formula1>E1:E2</formula1></dataValidation>` +
      `</dataValidations>`
    const o = await open(tail, { names: `<definedName name="Sizes">Data!$E$1:$E$2</definedName>` }, [{ name: 'Lists', rows: rows([['Oak'], ['Pine'], [{ f: 'A1&"!"', v: 'Oak!' }]]) }])
    // (the file says to hide the button: the list still opens from the keyboard)
    expect((await rule(o, 'B2')).dropdown).toBe(false)
    expect((await list(o, 'B4')).values).toEqual(['Oak', 'Pine', 'Oak!'])
    expect((await list(o, 'C2')).values).toEqual(['S', 'M'])
    expect((await rule(o, 'D3')).source).toBe('E2:E3')
    expect((await list(o, 'D2')).values).toEqual(['S', 'M'])
    expect((await list(o, 'D3')).values).toEqual(['M', 'L'])
  })

  test('a value outside a list that stops is refused when typed, with the message of the file; a warning lets it through', async () => {
    const o = await open()
    expect(await failure(type(o, 'B2', 'Purple'))).toBe('Color: Pick a color.\nRed, Green or Blue.')
    expect(await o.shown(0, 1, 1)).toBe('')
    // values typed in the rule are told apart by case
    expect(await failure(type(o, 'B2', 'red'))).not.toBeNull()
    expect(await failure(type(o, 'B2', 'Green'))).toBeNull()
    expect(await o.shown(0, 1, 1)).toBe('Green')
    // nothing refused: no step to undo but the one that set it
    expect(((await o.engine.call('xlsx.undo', [])) as any).history).toEqual({ undo: 0, redo: 1 })
    // a list that only warns refuses nothing; neither does a validation of another kind
    expect(await failure(type(o, 'C2', 'XXS'))).toBeNull()
    expect(await failure(type(o, 'G2', '99'))).toBeNull()
    // numbers by value, with the default message; an empty input and a formula are let through
    expect(await failure(type(o, 'D2', '7'))).toBe('This cell takes a value of its list only.')
    expect(await failure(type(o, 'D2', '2.50'))).toBeNull()
    expect(await failure(o.engine.call('xlsx.set', [0, [{ r: 2, c: 3, input: '2,5' }], { locale: 'de-DE', validate: true }]))).toBeNull()
    expect(await failure(type(o, 'D2', ''))).toBeNull()
    expect(await failure(type(o, 'D2', '=1+6'))).toBeNull()
    // one refused input refuses the whole call
    expect(await failure(o.engine.call('xlsx.set', [0, [{ r: 4, c: 0, input: 'Cap' }, { r: 4, c: 1, input: 'Pink' }], { validate: true }]))).not.toBeNull()
    expect(await o.shown(0, 4, 0)).toBe('Scarf')
    expect(await o.engine.call('xlsx.refused', [0, [{ r: 4, c: 1, input: 'Pink' }]])).toEqual({ r: 4, c: 1, title: 'Color', message: 'Pick a color.\nRed, Green or Blue.' })
    expect(await o.engine.call('xlsx.refused', [0, [{ r: 4, c: 1, input: 'Blue' }]])).toBeNull()
  })

  test('values held by cells are compared without case; a list that cannot be read refuses nothing', async () => {
    const tail =
      `<dataValidations count="2">` +
      `<dataValidation type="list" showErrorMessage="1" sqref="C2:C5"><formula1>$E$1:$E$5</formula1></dataValidation>` +
      `<dataValidation type="list" showErrorMessage="1" sqref="D2:D5"><formula1>Gone!$A$1:$A$3</formula1></dataValidation>` +
      `</dataValidations>`
    const o = await open(tail)
    expect(await failure(type(o, 'C2', 'xl'))).toBeNull()
    expect(await failure(type(o, 'C3', 'XXL'))).not.toBeNull()
    expect(await failure(type(o, 'D2', 'anything'))).toBeNull()
  })

  test('a list given to cells: one step to undo, written after what precedes it in the schema, the other rules as they were', async () => {
    const tail =
      `<mergeCells count="1"><mergeCell ref="H1:I1"/></mergeCells><conditionalFormatting sqref="A1:A5"><cfRule type="expression" dxfId="0" priority="1"><formula>A1="x"</formula></cfRule></conditionalFormatting>` +
      `<hyperlinks><hyperlink ref="A9" location="Data!A1"/></hyperlinks><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>`
    const o = await open(tail)
    const res = await op(o, { op: 'validate', range: { r0: 1, c0: 1, r1: 4, c1: 1 }, rule: { values: ['Yes', ' No ', '', 'May "be"'] } })
    expect(res.history).toEqual({ undo: 1, redo: 0 })
    expect(await rule(o, 'B3')).toEqual({ type: 'list', dropdown: true, values: ['Yes', 'No', 'May "be"'], strict: true })
    expect(await failure(type(o, 'B2', 'Never'))).toBe('This cell takes a value of its list only.')
    const xml = await sheetXml(o)
    expect(rulesOf(xml)).toBe(`<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B5"><formula1>"Yes,No,May ""be"""</formula1></dataValidation></dataValidations>`)
    expect(xml).toMatch(/<\/conditionalFormatting><dataValidations /)
    expect(xml).toMatch(/<\/dataValidations><hyperlinks>/)
    // read again: the same list
    const again = await openBook((await o.save()).blob)
    expect((await list(again, 'B5')).values).toEqual(['Yes', 'No', 'May "be"'])
    // undone: no list, nothing in the file; redone: back
    await o.engine.call('xlsx.undo', [])
    expect(await rule(o, 'B3')).toBeUndefined()
    expect(await sheetXml(o)).not.toContain('dataValidation')
    await o.engine.call('xlsx.redo', [])
    expect((await rule(o, 'B3')).values).toEqual(['Yes', 'No', 'May "be"'])
  })

  test('a list over cells that had rules: theirs go from those cells only, the rest is written as it was read', async () => {
    const o = await open()
    // over part of the colors, the sizes and the whole numbers
    await op(o, { op: 'validate', range: { r0: 2, c0: 1, r1: 3, c1: 6 }, rule: { source: '=$E$1:$E$2', strict: false } })
    expect(await rule(o, 'C3')).toEqual({ type: 'list', dropdown: true, source: '$E$1:$E$2', strict: false })
    expect(await failure(type(o, 'G3', 'whatever'))).toBeNull()
    expect((await rule(o, 'B2')).values).toEqual(['Red', 'Green', 'Blue'])
    const xml = rulesOf(await sheetXml(o))
    expect(xml).toContain(`<dataValidations count="5">`)
    // (the lines of a message stay lines)
    expect(xml).toContain(`<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Color" error="Pick a color.&#10;Red, Green or Blue." promptTitle="Color" prompt="One of three" sqref="B2 B5"><formula1>"Red,Green,Blue"</formula1></dataValidation>`)
    expect(xml).toContain(`<dataValidation type="list" errorStyle="warning" allowBlank="1" showErrorMessage="1" sqref="C2 C5"><formula1>$E$1:$E$5</formula1></dataValidation>`)
    expect(xml).toContain(`<dataValidation type="whole" operator="between" allowBlank="1" showErrorMessage="1" sqref="G2 G5 I2"><formula1>1</formula1><formula2>10</formula2></dataValidation>`)
    expect(xml).toContain(`<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="0" sqref="B3:G4"><formula1>$E$1:$E$2</formula1></dataValidation>`)
    // taken away from two cells: the list is on the others
    await op(o, { op: 'validate', range: { r0: 2, c0: 1, r1: 2, c1: 2 }, rule: null })
    expect(await rule(o, 'B3')).toBeUndefined()
    expect(rulesOf(await sheetXml(o))).toContain(`sqref="D3:G3 B4:G4"`)
    // nothing there to take away: no step (three so far: the list, a cell typed, the list taken from two cells)
    expect((await op(o, { op: 'validate', range: { r0: 20, c0: 0, r1: 30, c1: 3 }, rule: null })).history).toEqual({ undo: 3, redo: 0 })
  })

  test('the list of a cell edited keeps the messages the file gave it', async () => {
    const o = await open()
    await op(o, { op: 'validate', range: { r0: 1, c0: 1, r1: 4, c1: 1 }, rule: { values: ['Red', 'Black'], strict: true } })
    const xml = rulesOf(await sheetXml(o))
    expect(xml).toContain(`errorTitle="Color" error="Pick a color.&#10;Red, Green or Blue." promptTitle="Color" prompt="One of three" sqref="B2:B5"><formula1>"Red,Black"</formula1>`)
    // a list that warned, made to refuse: it stops
    await op(o, { op: 'validate', range: { r0: 1, c0: 2, r1: 4, c1: 2 }, rule: { source: '$E$1:$E$5', strict: true } })
    expect(rulesOf(await sheetXml(o))).toContain(`<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="C2:C5"><formula1>$E$1:$E$5</formula1></dataValidation>`)
    expect(await failure(type(o, 'C2', 'XXS'))).not.toBeNull()
  })

  test('the rules follow rows and columns, in the sheet and in the file; undone, they are where they were', async () => {
    const o = await open()
    await op(o, { op: 'insertRows', at: 0, n: 2 })
    await op(o, { op: 'insertCols', at: 2, n: 1 })
    expect(await rule(o, 'B2')).toBeUndefined()
    expect((await rule(o, 'B4')).values).toEqual(['Red', 'Green', 'Blue'])
    expect((await rule(o, 'D4')).source).toBe('$F$3:$F$7')
    expect((await list(o, 'D4')).values).toEqual(['S', 'M', 'L', 'XL'])
    // not changed here: written as read, moved
    expect(rulesOf(await sheetXml(o))).toContain(`sqref="D4:D7"><formula1>$F$3:$F$7</formula1>`)
    // set here, then moved again: written from what the sheet holds
    await op(o, { op: 'validate', range: { r0: 3, c0: 0, r1: 4, c1: 0 }, rule: { source: '$F$3:$F$4' } })
    await op(o, { op: 'deleteRows', at: 4, n: 1 })
    const xml = rulesOf(await sheetXml(o))
    expect(xml).toContain(`sqref="A4"><formula1>$F$3:$F$4</formula1>`)
    expect(xml).toContain(`sqref="D4:D6"><formula1>$F$3:$F$6</formula1>`)
    // the cells of a rule deleted (with the column put in right after them, which the rule went on over): the rule is gone
    await op(o, { op: 'deleteCols', at: 1, n: 2 })
    expect(rulesOf(await sheetXml(o))).not.toContain('Red,Green,Blue')
    await o.engine.call('xlsx.undo', [])
    expect((await rule(o, 'B4')).values).toEqual(['Red', 'Green', 'Blue'])
    expect(rulesOf(await sheetXml(o))).toContain(`sqref="B4:C6"><formula1>"Red,Green,Blue"</formula1>`)
  })

  test('a list naming a sheet that is renamed reads it by its new name, here and in the file', async () => {
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:B5"><formula1>Lists!$A$1:$A$2</formula1></dataValidation></dataValidations>`
    const o = await open(tail, {}, [{ name: 'Lists', rows: rows([['Oak'], ['Pine']]) }])
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 1, name: 'Wood kinds' }])
    expect((await rule(o, 'B2')).source).toBe(`'Wood kinds'!$A$1:$A$2`)
    expect((await list(o, 'B2')).values).toEqual(['Oak', 'Pine'])
    expect(rulesOf(await sheetXml(o))).toContain(`<formula1>'Wood kinds'!$A$1:$A$2</formula1>`)
    await op(o, { op: 'validate', range: { r0: 9, c0: 0, r1: 9, c1: 0 }, rule: { values: ['a'] } })
    expect(rulesOf(await sheetXml(o))).toContain(`<formula1>'Wood kinds'!$A$1:$A$2</formula1>`)
  })

  test("a typed formula over one of Excel's limits is refused with the limit named", async () => {
    const o = await open()
    const nest = (n: number) => `=${'IF(1,'.repeat(n)}1${')'.repeat(n)}`
    const args = (n: number) => `=SUM(${Array(n).fill('1').join(',')})`
    const text = (n: number) => `=IF(A2="","${'y'.repeat(n)}")`
    // over each limit: refused as typed, the cell left as it was
    expect(await failure(type(o, 'H1', `=${'1+ '.repeat(3000)}1`))).toContain('8,192')
    expect(await failure(type(o, 'H1', nest(70)))).toContain('64')
    expect(await failure(type(o, 'H1', args(300)))).toContain('255')
    expect(await failure(type(o, 'H1', text(8180)))).toContain('8,192')
    // (within it as it is typed, and not in parts, as it would be written for Excel: the long text is named)
    expect(await failure(type(o, 'H1', text(8170)))).toContain('255')
    expect(await o.shown(0, 0, 7)).toBe('')
    // at each limit: let through
    expect(await failure(type(o, 'H1', nest(64)))).toBeNull()
    expect(await failure(type(o, 'H1', args(255)))).toBeNull()
    expect(await failure(type(o, 'H1', text(255)))).toBeNull()
    // a longer text is written as several joined
    expect(await failure(type(o, 'H1', text(300)))).toBeNull()
    expect(await o.formula(0, 0, 7)).toBe(`=IF(A2="","${'y'.repeat(255)}"&"${'y'.repeat(45)}")`)
    // what comes with a file is not typed: it goes in as it is
    expect(await failure(o.set(0, 'H2', nest(70)))).toBeNull()
  })

  test('a formula over a limit is refused also where it is not read, is asked about as it was typed, and is text in a cell of text', async () => {
    const o = await open()
    const refused = (ref: string, input: string) => o.engine.call('xlsx.refused', [0, [{ ...at(ref), input }]]) as Promise<{ r: number; c: number; message: string } | null>
    const nest = (n: number, open = 'IF(1,') => `=${open.repeat(n)}1${')'.repeat(n)}`
    // deeper than the parser reads: named all the same, but parentheses are no functions
    expect(await failure(type(o, 'H1', nest(300)))).toContain('64')
    expect(await failure(type(o, 'H1', nest(300, '(')))).toBeNull()
    // left open, as a person may leave it: closed as it is entered
    expect(await failure(type(o, 'H1', `=${'ABS('.repeat(65)}1`))).toContain('64')
    // what does not read is a text, unless it is longer than a formula may be
    expect(await failure(type(o, 'H1', `=1+"${'y'.repeat(300)}`))).toBeNull()
    expect(await failure(type(o, 'H1', `=1+"${'y'.repeat(9000)}`))).toContain('8,192')
    // a formula begun with another sign, and a long text begun with one
    expect(await failure(type(o, 'H1', `+LEN("${'y'.repeat(256)}")`))).toBeNull()
    expect(await failure(type(o, 'H1', `+LEN({"${'y'.repeat(256)}"})`))).toContain('255')
    expect(await failure(type(o, 'H1', `- ${'y'.repeat(9000)}`))).toBeNull()
    // the view asks what was refused, to give back what was typed: the first such cell
    expect(await refused('H1', nest(70))).toEqual({ r: 0, c: 7, message: expect.stringContaining('64') })
    expect(await refused('H1', nest(64))).toBeNull()
    // a cell formatted as Text holds it as it is typed
    await o.engine.call('xlsx.format', [0, { r0: 8, c0: 7, r1: 8, c1: 7 }, { numFmt: '@' }])
    const long = `=${'1+ '.repeat(3000)}1`
    expect(await failure(type(o, 'H9', long))).toBeNull()
    expect(await o.shown(0, 8, 7)).toBe(long)
  })

  test('only what is typed is checked: a paste, a program, go in as they are', async () => {
    const o = await open()
    expect(await failure(o.set(0, 'B2', 'Purple'))).toBeNull()
    expect(await o.shown(0, 1, 1)).toBe('Purple')
  })

  test('a list held by another sheet follows the rows of that sheet, back on Undo; with the sheet deleted it names no cells', async () => {
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:B5"><formula1>Lists!$A$1:$A$2</formula1></dataValidation></dataValidations>`
    const o = await open(tail, {}, [{ name: 'Lists', rows: rows([['Oak'], ['Pine']]) }])
    await op(o, { op: 'insertRows', at: 0, n: 3 }, 1)
    expect((await rule(o, 'B2')).source).toBe('Lists!$A$4:$A$5')
    expect((await list(o, 'B2')).values).toEqual(['Oak', 'Pine'])
    expect(rulesOf(await sheetXml(o))).toContain('<formula1>Lists!$A$4:$A$5</formula1>')
    await o.engine.call('xlsx.undo', [])
    expect((await rule(o, 'B2')).source).toBe('Lists!$A$1:$A$2')
    expect(rulesOf(await sheetXml(o))).toContain('<formula1>Lists!$A$1:$A$2</formula1>')
    await o.engine.call('xlsx.redo', [])
    expect((await rule(o, 'B2')).source).toBe('Lists!$A$4:$A$5')
    await o.engine.call('xlsx.bookOp', [{ op: 'delete', index: 1 }])
    expect(await list(o, 'B2')).toEqual({ values: [], inputs: [] })
    expect(await failure(type(o, 'B2', 'anything'))).toBeNull()
    expect(rulesOf(await sheetXml(o))).toContain('<formula1>#REF!</formula1>')
  })

  test('a list that depends on the cell next to it keeps reading that cell when the first row of the list is deleted', async () => {
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:B5"><formula1>INDIRECT("Lists!"&amp;A2)</formula1></dataValidation></dataValidations>`
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: rows([['Kind'], ['A1:A2'], ['B1:B2'], ['A1:A2']]), tail }, { name: 'Lists', rows: rows([['Oak', 'Iron'], ['Pine', 'Zinc']]) }] }))
    expect((await list(o, 'B2')).values).toEqual(['Oak', 'Pine'])
    expect((await list(o, 'B3')).values).toEqual(['Iron', 'Zinc'])
    await op(o, { op: 'deleteRows', at: 1, n: 1 })
    expect((await list(o, 'B2')).values).toEqual(['Iron', 'Zinc'])
    expect(rulesOf(await sheetXml(o))).toContain(`sqref="B2:B4"><formula1>INDIRECT("Lists!"&amp;A2)</formula1>`)
  })

  test('a formula that compares a cell with the one above keeps comparing when the first row is deleted', async () => {
    const tail = `<dataValidations count="1"><dataValidation type="custom" sqref="C2:C6"><formula1>C2&gt;C1</formula1></dataValidation></dataValidations>`
    const o = await open(tail)
    await op(o, { op: 'deleteRows', at: 1, n: 1 })
    expect(rulesOf(await sheetXml(o))).toContain('sqref="C2:C5"><formula1>C2&gt;C1</formula1>')

    const startsAtOne = await open(tail)
    await op(startsAtOne, { op: 'deleteRows', at: 0, n: 1 })
    expect(rulesOf(await sheetXml(startsAtOne))).toContain('sqref="C1:C5"><formula1>C1&gt;C1048576</formula1>')
  })

  test('a named range as long as its column is filled is read, also when its sheet was never shown', async () => {
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2"><formula1>Woods</formula1></dataValidation></dataValidations>`
    const o = await open(tail, { names: `<definedName name="Woods">OFFSET(Lists!$A$1,0,0,COUNTA(Lists!$A:$A),1)</definedName>` }, [{ name: 'Lists', rows: rows([['Oak'], ['Pine'], ['Ash']]) }])
    expect((await list(o, 'B2')).values).toEqual(['Oak', 'Pine', 'Ash'])
  })

  test('a date or a percentage picked shows as one, and is the number its list holds', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
      `<cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="15" applyNumberFormat="1"/><xf numFmtId="9" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:B5"><formula1>$E$1:$E$2</formula1></dataValidation></dataValidations>`
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: rows([[null, null, null, null, { s: 1, v: 45000 }], [null, null, null, null, { s: 2, v: 1 }]]), tail }], styles }))
    const l = await list(o, 'B2')
    expect(l).toEqual({ values: ['15-Mar-23', '100%'], inputs: ['2023-03-15', '100%'] })
    expect(await failure(type(o, 'B2', l.inputs[0]))).toBeNull()
    expect(await failure(type(o, 'B3', l.inputs[1]))).toBeNull()
    expect([await o.shown(0, 1, 1), await o.shown(0, 2, 1)]).toEqual(['2023-03-15', '100%'])
  })

  test('two values of cells that show alike are one entry of the dropdown, and either may be typed', async () => {
    const styles =
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>` +
      `<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="2" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:B5"><formula1>$E$1:$E$2</formula1></dataValidation></dataValidations>`
    const o = await openBook(await book({ sheets: [{ name: 'Data', rows: rows([[null, null, null, null, { s: 1, v: 1.001 }], [null, null, null, null, { s: 1, v: 1.002 }]]), tail }], styles }))
    expect((await list(o, 'B2')).values).toEqual(['1.00'])
    expect(await failure(type(o, 'B2', '1.001'))).toBeNull()
    expect(await failure(type(o, 'B3', '1.002'))).toBeNull()
    expect(await failure(type(o, 'B4', '1.003'))).not.toBeNull()
  })

  test('cells whose list is written for the first cell read their own cells, also typed at once', async () => {
    // B2 reads E1:E2 (S, M), C2 reads F1:F2 (1, 2)
    const tail = `<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:C2"><formula1>E$1:E$2</formula1></dataValidation></dataValidations>`
    const o = await open(tail)
    const both = (b: string, c: string) => failure(o.engine.call('xlsx.set', [0, [{ ...at('B2'), input: b }, { ...at('C2'), input: c }], { validate: true }]))
    expect(await both('M', '2')).toBeNull()
    expect(await both('M', 'M')).not.toBeNull()
    expect(await both('2', '2')).not.toBeNull()
  })

  test('whole columns take a list down to the last row, the sheet no longer for it', async () => {
    const o = await open('')
    const res = await op(o, { op: 'validate', range: { r0: 0, c0: 1, r1: 1048575, c1: 1 }, rule: { values: ['a'] } })
    expect(res.range.r1).toBeLessThan(10)
    expect((await rule(o, 'B5000')).values).toEqual(['a'])
    expect(rulesOf(await sheetXml(o))).toContain('sqref="B1:B1048576"')
  })

  test('a data bar before them (its own extension list inside) does not hide the rules of the file', async () => {
    const bar = `<conditionalFormatting sqref="F1:F3"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"/></extLst></cfRule></conditionalFormatting>`
    const o = await open(bar + RULES)
    await op(o, { op: 'validate', range: { r0: 9, c0: 0, r1: 9, c1: 0 }, rule: { values: ['a'] } })
    const xml = await sheetXml(o)
    expect(xml.match(/<dataValidations\b/g)).toHaveLength(1)
    expect(rulesOf(xml)).toContain('<dataValidations count="5">')
    expect(xml).toContain(bar)
  })

  test('a rule that was not edited is written as the file has it: an attribute of a newer Excel, a range that does not read', async () => {
    const uid = (n: number) => `xr:uid="{00000000-0002-0000-0000-00000000000${n}}"`
    const tail =
      `<dataValidations count="4" xWindow="5">` +
      `<dataValidation type="list" showErrorMessage="1" sqref="B2:B5" ${uid(1)}><formula1>"Red,Blue"</formula1></dataValidation>` +
      `<dataValidation type="list" sqref="#REF!" ${uid(2)}><formula1>"x"</formula1></dataValidation>` +
      `<dataValidation type="list" sqref="C2:C5" ${uid(3)}><formula1>$E$1:$E$5</formula1></dataValidation>` +
      `<dataValidation type="whole" sqref="G2" ${uid(4)}><formula1>1</formula1><formula2>10</formula2></dataValidation>` +
      `</dataValidations>`
    const o = await open(tail)
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    const moved = tail.replace('B2:B5', 'B3:B6').replace('C2:C5', 'C3:C6').replace('$E$1:$E$5', '$E$2:$E$6').replace('"G2"', '"G3"')
    const sorted = (xml: string) => (rulesOf(xml).match(/<dataValidation .*?<\/dataValidation>/g) ?? []).sort()
    expect(sorted(await sheetXml(o))).toEqual(sorted(moved))
    expect(rulesOf(await sheetXml(o))).toStartWith('<dataValidations count="4" xWindow="5">')
    // edited, the rule is the model's, and says nothing the schema does not have
    await op(o, { op: 'validate', range: { r0: 2, c0: 1, r1: 5, c1: 1 }, rule: { values: ['Red'] } })
    const edited = rulesOf(await sheetXml(o))
    expect(edited).toContain('<dataValidation type="list" showErrorMessage="1" sqref="B3:B6"><formula1>"Red"</formula1></dataValidation>')
    expect(edited).not.toContain(uid(1))
    expect(edited).toContain(uid(3))
    expect(edited).not.toMatch(/ uid=/)
    // parted by a list on a cell in its middle, then whole again
    await op(o, { op: 'validate', range: { r0: 3, c0: 2, r1: 3, c1: 2 }, rule: { values: ['z'] } })
    expect(rulesOf(await sheetXml(o))).toContain('sqref="C3 C5:C6"')
    await o.engine.call('xlsx.undo', [])
    expect(rulesOf(await sheetXml(o)).split(uid(3))).toHaveLength(2)
  })

  test('what cannot be a list is refused: no value, a comma in one, too many characters, cells that do not read; a protected sheet', async () => {
    const o = await open('')
    const range = { r0: 1, c0: 1, r1: 4, c1: 1 }
    expect(await failure(op(o, { op: 'validate', range, rule: { values: [' ', ''] } }))).toContain('at least one value')
    expect(await failure(op(o, { op: 'validate', range, rule: { values: ['a,b'] } }))).toContain('comma')
    expect(await failure(op(o, { op: 'validate', range, rule: { values: Array.from({ length: 60 }, (_, i) => `value ${i}`) } }))).toContain('255')
    expect(await failure(op(o, { op: 'validate', range, rule: { source: 'A1:' } }))).toContain('range')
    expect(await failure(op(o, { op: 'validate', range, rule: { source: ' ' } }))).toContain('range')
    expect(await sheetXml(o)).not.toContain('dataValidation')
    const locked = await open(`<sheetProtection sheet="1" objects="1" scenarios="1"/>${RULES}`)
    expect(await failure(op(locked, { op: 'validate', range, rule: { values: ['a'] } }))).toContain('protected')
  })

  test('a list set on other cells leaves those of the extension list as they are written; it goes before them', async () => {
    const ext =
      `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">` +
      `<x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Lists!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>H2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`
    const o = await open(`<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>${ext}`)
    expect((await rule(o, 'H2'))?.source).toBe('Lists!$A$1:$A$2')
    await op(o, { op: 'validate', range: { r0: 1, c0: 1, r1: 1, c1: 1 }, rule: { values: ['a', 'b'] } })
    const xml = await sheetXml(o)
    expect(xml).toMatch(/<\/sheetData><dataValidations count="1"><dataValidation type="list"[^>]* sqref="B2"><formula1>"a,b"<\/formula1><\/dataValidation><\/dataValidations><pageMargins /)
    expect(xml).toContain(ext)
  })
})

describe('xlsx data validation and a sort (#358)', () => {
  const FILE =
    '<dataValidations count="2"><dataValidation type="list" sqref="A1"><formula1>"b,x"</formula1></dataValidation>' +
    '<dataValidation type="custom" sqref="B2:B3"><formula1>B2&lt;&gt;$D$1</formula1></dataValidation></dataValidations>'
  const sorting = async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['b', 1], ['c', 2], ['a', 3], ['d', 4]]), tail: FILE }] }))
    await op(o, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 1 }, col: 0 })
    return o
  }
  const sqrefs = async (o: Opened) => [...(await sheetXml(o)).matchAll(/<dataValidation\b[^>]*sqref="([^"]*)"/g)].map((m) => m[1])

  test('the validations of the sorted cells go with their rows, and come back with Undo', async () => {
    const o = await sorting()
    // rows were b, c, a, d: now a, b, c, d
    expect(await sqrefs(o)).toEqual(['A2', 'B1 B3'])
    expect((await rule(o, 'A2'))?.values).toEqual(['b', 'x'])
    expect(await rule(o, 'A1')).toBeUndefined()
    // (a formula that reads its own row reads it still)
    expect(await sheetXml(o)).toContain('<formula1>B1&lt;&gt;$D$1</formula1>')
    await o.engine.call('xlsx.undo', [])
    expect(await sqrefs(o)).toEqual(['A1', 'B2:B3'])
    expect(await sheetXml(o)).toContain('<formula1>B2&lt;&gt;$D$1</formula1>')
    await o.engine.call('xlsx.redo', [])
    expect(await sqrefs(o)).toEqual(['A2', 'B1 B3'])
    const again = await openBook((await o.save()).blob)
    expect((await rule(again, 'A2'))?.values).toEqual(['b', 'x'])
  })

  test('cells of one validation that a sort parts and brings together again are one range', async () => {
    const tail = '<dataValidations count="1"><dataValidation type="list" sqref="A1:A3"><formula1>"b,x"</formula1></dataValidation></dataValidations>'
    // by column A the ruled rows part (rows 1, 3, 5); by column B they are as they were
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['a', 1], ['c', 2], ['e', 3], ['b', 4], ['d', 5]]), tail }] }))
    const sort = (col: number) => op(o, { op: 'sort', range: { r0: 0, c0: 0, r1: 4, c1: 1 }, col })
    await sort(0)
    expect(await sqrefs(o)).toEqual(['A1 A3 A5'])
    await sort(1)
    expect(await sqrefs(o)).toEqual(['A1:A3'])
  })

  test('one over the whole of the sorted rows stays as it is written', async () => {
    const tail = '<dataValidations count="1"><dataValidation type="list" sqref="A1:A9"><formula1>"b,x"</formula1></dataValidation></dataValidations>'
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['b'], ['a']]), tail }] }))
    await op(o, { op: 'sort', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, col: 0 })
    expect(await sqrefs(o)).toEqual(['A1:A9'])
  })
})
