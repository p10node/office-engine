/** Pictures, shapes, text boxes and charts in the lines of a paragraph, for the tests of how high they make the line (#1624) */
import { listParts, type DocxParts } from './docx-builder'
import { buildFont } from './font-tables'

/** a font of 0.9 em over the baseline and 0.3 below it, with a line gap of 0.2: at 10 pt a line is 14 pt high */
export const LINE_FONT = buildFont({
  family: 'Line Test',
  advances: [500, 250, ...Array.from({ length: 94 }, () => 500), 250],
  chars: [...Array.from({ length: 95 }, (_, i): [number, number] => [0x20 + i, i + 1]), [0xa0, 96]],
  hhea: [900, -300, 200],
  win: [900, 300],
  typo: [900, -300, 200],
})

const URI = 'http://schemas.openxmlformats.org/drawingml/2006'
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const inline = (w: number, h: number, uri: string, content: string) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${w * 12700}" cy="${h * 12700}"/><wp:docPr id="1" name="o"/><a:graphic><a:graphicData uri="${uri}">${content}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const frame = (w: number, h: number) => `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${w * 12700}" cy="${h * 12700}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
const wps = (w: number, h: number, text: string) =>
  inline(w, h, WPS, `<wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr/><wps:spPr>${frame(w, h)}<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></wps:spPr>${text}<wps:bodyPr/></wps:wsp>`)

/** each in a run of its own, `w` × `h` pt large */
export const OBJECTS = {
  picture: (w: number, h: number) =>
    inline(w, h, `${URI}/picture`, `<pic:pic xmlns:pic="${URI}/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${frame(w, h)}</pic:spPr></pic:pic>`),
  shape: (w: number, h: number) => wps(w, h, ''),
  box: (w: number, h: number) => wps(w, h, '<wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx>'),
  chart: (w: number, h: number) => inline(w, h, `${URI}/chart`, `<c:chart xmlns:c="${URI}/chart" r:id="rIdC"/>`),
}

const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
const list = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>')
/** the parts of a document that has them */
export const objectParts: DocxParts = {
  rPrDefault: '<w:rFonts w:ascii="Line Test" w:hAnsi="Line Test" w:eastAsia="Line Test" w:cs="Line Test"/><w:sz w:val="20"/>',
  files: {
    ...list.files,
    'word/media/p.png': new Uint8Array(PNG),
    'word/charts/chart1.xml': `<c:chartSpace xmlns:c="${URI}/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
  },
  rels: `${list.rels}<Relationship Id="rIdP" Type="${R}/image" Target="media/p.png"/><Relationship Id="rIdC" Type="${R}/chart" Target="charts/chart1.xml"/>`,
  types: `${list.types}<Default Extension="png" ContentType="image/png"/><Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
}

/** the line spacing of a paragraph: a multiple, or `exactly` / `at least` so many pt */
export const spacing = (n: number, rule: 'auto' | 'exact' | 'atLeast' = 'auto') => `<w:spacing w:line="${n * (rule === 'auto' ? 240 : 20)}" w:lineRule="${rule}"/>`
