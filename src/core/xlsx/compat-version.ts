/**
 * Excel's *Formulas > Calculation Options > Compatibility Version* ([MS-XLSX] 2.4.107, 2.6.259): what a workbook keeps
 * so that functions Excel has improved since compute in it as they did. In version 2 LEN, LEFT, RIGHT, MID, REPLACE,
 * FIND and SEARCH count a character of two UTF-16 units (most emoji) as one, in version 1 as two; each later version
 * has the changes of those before it. A workbook that says none is from before there were any: version 1. What the file
 * says is kept as it is when it is saved.
 */
import type { OpcPackage } from '../opc'
import { kid, kids, parseXml } from '../xml'

const URI = '{D14903EA-33C4-47F7-8F05-3474C54BE107}'

export async function readCompatVersion(pkg: OpcPackage, mainPath: string): Promise<number> {
  // (read again, as parts are read without their extensions; few workbooks have this one)
  const text = await pkg.text(mainPath)
  if (!text.includes(URI.slice(1, -1))) return 1
  const ext = kids(kid(parseXml(text), 'extLst'), 'ext').find((x) => x.a.uri === URI)
  return Math.max(1, Number(kid(ext, 'version')?.a.setVersion) || 1)
}
