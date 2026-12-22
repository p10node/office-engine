/** Where a sheet's charts are (their MSODRAWING records, [MS-ODRAW]) → the XLSX drawing part that places them. */
import type { SheetModel } from './sheet'

/** a cell corner: 0-based column and row, the offset into them in 1/1024 of the column's width and 1/256 of the row's height */
interface Corner {
  c: number
  dx: number
  r: number
  dy: number
}

export interface Anchor {
  from: Corner
  to: Corner
  /** 0 moves and sizes with the cells, 2 moves only, 3 neither */
  flags: number
}

export interface SheetChart {
  anchor: Anchor
  /** where the chart's substream starts (its BOF) */
  pos: number
}

const CLIENT_ANCHOR = 0xf010
const EMU_PER_PX = 9525
const EMU_PER_PT = 12700

/** the anchor of the shape in an MSODRAWING record (each holds the shape of the OBJ record after it) */
export function readAnchor(b: Uint8Array): Anchor | undefined {
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength)
  let anchor: Anchor | undefined
  for (let p = 0; p + 8 <= b.length; ) {
    const type = dv.getUint16(p + 2, true)
    const len = dv.getUint32(p + 4, true)
    const container = (b[p] & 0xf) === 0xf
    p += 8
    if (type === CLIENT_ANCHOR && len >= 18 && p + 18 <= b.length) {
      const [flags, c1, dx1, r1, dy1, c2, dx2, r2, dy2] = Array.from({ length: 9 }, (_, i) => dv.getUint16(p + i * 2, true))
      anchor = { flags: flags & 3, from: { c: c1, dx: dx1, r: r1, dy: dy1 }, to: { c: c2, dx: dx2, r: r2, dy: dy2 } }
    }
    // a container's records follow its header
    if (!container) p += len
  }
  return anchor
}

/** the drawing part placing charts; chart k is relationship rId(k + 1) */
export function drawingXml(m: SheetModel, anchors: Anchor[]): string {
  /** a column's width as the XLSX reader takes it, px */
  const colPx = (c: number) => {
    const info = m.cols.find((x) => c >= x.first && c <= x.last)
    if (info) return info.hidden ? 0 : Math.round(info.width * 7)
    return m.stdWidth ? Math.round(m.stdWidth * 7) : (m.defColWidth ?? 8) * 7 + 8
  }
  const rowPt = (r: number) => {
    const info = m.rows.get(r)
    return info?.hidden ? 0 : (info?.ht ?? m.defRowHeight ?? 12.75)
  }
  const corner = (tag: string, p: Corner) =>
    `<xdr:${tag}><xdr:col>${p.c}</xdr:col><xdr:colOff>${Math.round((Math.min(p.dx, 1024) / 1024) * colPx(p.c) * EMU_PER_PX)}</xdr:colOff>` +
    `<xdr:row>${p.r}</xdr:row><xdr:rowOff>${Math.round((Math.min(p.dy, 256) / 256) * rowPt(p.r) * EMU_PER_PT)}</xdr:rowOff></xdr:${tag}>`
  const frames = anchors.map(
    (a, k) =>
      `<xdr:twoCellAnchor editAs="${a.flags === 3 ? 'absolute' : a.flags === 2 ? 'oneCell' : 'twoCell'}">${corner('from', a.from)}${corner('to', a.to)}` +
      `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${k + 2}" name="Chart ${k + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      `<c:chart r:id="rId${k + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`,
  )
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `${frames.join('')}</xdr:wsDr>`
  )
}
