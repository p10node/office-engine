/** A package that says Office 2007 wrote it, as many programs do: what its charts leave out is off then, not on */
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'

const TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties'
const APP = 'docProps/app.xml'

/** `file` with the application's version `version` (undefined: none) and its name `app` (empty: none) in its properties */
export async function ofVersion(file: Blob, version: string | undefined, app = 'Microsoft Excel'): Promise<Blob> {
  const zip = await ZipArchive.open(new BlobSource(file))
  const rels = await zip.text('_rels/.rels')
  const types = await zip.text('[Content_Types].xml')
  const files = new Map<string, string>()
  files.set(APP, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">${app ? `<Application>${app}</Application>` : ''}${version === undefined ? '' : `<AppVersion>${version}</AppVersion>`}</Properties>`)
  if (!rels.includes(TYPE)) files.set('_rels/.rels', rels.replace('</Relationships>', `<Relationship Id="rIdApp" Type="${TYPE}" Target="${APP}"/></Relationships>`))
  if (!types.includes(`/${APP}`)) files.set('[Content_Types].xml', types.replace('</Types>', `<Override PartName="/${APP}" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`))
  return rebuildZip(zip, files, file.type)
}

export const of2007 = (file: Blob) => ofVersion(file, '12.0000')
