/** A sheet full of numbers with a chart, pictures and shapes over them (#1252) */
import { zlibSync } from 'fflate'
import { book, rows } from './xlsx-builder'

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** a PNG of `w` × `h` pixels, RGBA by `at` */
export function rgba(w: number, h: number, at: (x: number, y: number) => number[]): Uint8Array {
  const raw = new Uint8Array(h * (1 + w * 4))
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) raw.set(at(x, y), y * (1 + w * 4) + 1 + x * 4)
  const crc = (b: Uint8Array) => {
    let c = ~0
    for (const v of b) {
      c ^= v
      for (let k = 0; k < 8; k++) c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1
    }
    return ~c >>> 0
  }
  const chunk = (type: string, data: Uint8Array) => {
    const out = new Uint8Array(12 + data.length)
    const v = new DataView(out.buffer)
    v.setUint32(0, data.length)
    out.set([...type].map((x) => x.charCodeAt(0)), 4)
    out.set(data, 8)
    v.setUint32(8 + data.length, crc(out.subarray(4, 8 + data.length)))
    return out
  }
  const head = new Uint8Array(13)
  new DataView(head.buffer).setUint32(0, w)
  new DataView(head.buffer).setUint32(4, h)
  head.set([8, 6], 8)
  return new Uint8Array(Buffer.concat([Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10), chunk('IHDR', head), chunk('IDAT', zlibSync(raw)), chunk('IEND', new Uint8Array())]))
}

const fill = (rgb: string, alpha?: number) => `<a:solidFill><a:srgbClr val="${rgb}">${alpha === undefined ? '' : `<a:alpha val="${alpha * 1000}"/>`}</a:srgbClr></a:solidFill>`
const line = (rgb: string) => `<a:ln w="19050">${fill(rgb)}</a:ln>`
const anchor = ([c0, r0, c1, r1]: number[], body: string) => {
  const at = (tag: string, c: number, r: number) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`
  return `<xdr:twoCellAnchor>${at('from', c0, r0)}${at('to', c1, r1)}${body}<xdr:clientData/></xdr:twoCellAnchor>`
}
const LINK = '<a:hlinkClick r:id="rId9"/>'
const shape = (id: number, geom: string, look: string, text = '', rot = 0, link = false) =>
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="s${id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${rot ? `<a:xfrm rot="${rot * 60000}"/>` : ''}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${look}</xdr:spPr>${text ? `<xdr:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r>${link ? `<a:rPr>${LINK}</a:rPr>` : ''}<a:t>${text}</a:t></a:r></a:p></xdr:txBody>` : ''}</xdr:sp>`
const pic = (id: number, rel: string, link = false, look = '') =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="p${id}">${link ? LINK : ''}</xdr:cNvPr><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${look}</xdr:spPr></xdr:pic>`
const chart = (rel: string) =>
  `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="20" name="c"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="${rel}"/></a:graphicData></a:graphic></xdr:graphicFrame>`

/**
 * A1 adds up the numbers of C1:P20, each 1. Over them: a chart (C2:F8), a picture (H2:I5) and one that is clear on its
 * right half (K2:N5), an oval with a fill (C11:F16), an outline without one (H11:I14), a text box (K11:N14), a marker
 * that is half clear (H16:I18). `link`: where the first picture and the text of the box lead to; `ground`: the fill of
 * the picture that is clear on one half.
 */
export function overBook(o: { head?: string; tail?: string; link?: string; ground?: string } = {}): Promise<Blob> {
  const ns = `xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A}" xmlns:r="${R}"`
  const drawing =
    `<xdr:wsDr ${ns}>` +
    anchor([2, 1, 6, 8], chart('rId1')) +
    anchor([7, 1, 9, 5], pic(2, 'rId2', !!o.link)) +
    anchor([10, 1, 14, 5], pic(3, 'rId3', false, o.ground)) +
    anchor([2, 10, 6, 16], shape(4, 'ellipse', fill('5B9BD5') + line('1F4E79'))) +
    anchor([7, 10, 9, 14], shape(5, 'rect', '<a:noFill/>' + line('FF0000'))) +
    anchor([10, 10, 14, 14], shape(6, 'rect', fill('FFFFFF') + line('000000'), 'Figures are provisional', 0, !!o.link)) +
    anchor([7, 15, 9, 18], shape(7, 'rect', fill('FFFF00', 40))) +
    '</xdr:wsDr>'
  const ser = '<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$B$1:$B$3</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>5</c:v></c:pt><c:pt idx="2"><c:v>4</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>'
  const rel = (id: string, type: string, to: string) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${to}"/>`
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`
  const grid = Array.from({ length: 20 }, (_, r) => Array.from({ length: 16 }, (_, c) => (c > 1 ? 1 : r || c ? (c === 1 && r < 3 ? [3, 5, 4][r] : null) : { f: 'SUM(C1:P20)', v: 280 })))
  return book({
    sheets: [{ name: 'S', head: o.head, rows: rows(grid), tail: (o.tail ?? '') + '<drawing r:id="rId1"/>' }],
    types:
      '<Default Extension="png" ContentType="image/png"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels(rel('rId1', 'drawing', '../drawings/drawing1.xml')),
      'xl/drawings/drawing1.xml': drawing,
      'xl/drawings/_rels/drawing1.xml.rels': rels(rel('rId1', 'chart', '../charts/chart1.xml') + rel('rId2', 'image', '../media/a.png') + rel('rId3', 'image', '../media/b.png') + (o.link ? `<Relationship Id="rId9" Type="${R}/hyperlink" Target="${o.link}" TargetMode="External"/>` : '')),
      'xl/charts/chart1.xml': `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
      'xl/media/a.png': rgba(8, 8, () => [40, 120, 80, 255]),
      'xl/media/b.png': rgba(8, 8, (x) => [200, 60, 40, x < 4 ? 255 : 0]),
    },
  })
}
