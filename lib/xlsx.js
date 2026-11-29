/**
 * A very small .xlsx writer: enough for plain report sheets (header row,
 * typed columns, optional totals row) with no third-party dependency.
 *
 * Numbers are written as numeric cells so Excel can sum them; dates are
 * written as serial values with a date format; everything else is an inline
 * string (no sharedStrings part needed).
 *
 * @module dsh-data-export/xlsx
 */

import { deflateRawSync } from 'node:zlib'

/* ------------------------------------------------------------------ zip ---- */

let crcTable = null

function crc32(buf) {
  if (crcTable === null) {
    crcTable = new Int32Array(256)
    for (let i = 0; i < 256; i += 1) {
      let c = i
      for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
      crcTable[i] = c
    }
  }
  let crc = -1
  for (let i = 0; i < buf.length; i += 1) crc = (crc >>> 8) ^ crcTable[(crc ^ buf[i]) & 0xff]
  return (crc ^ -1) >>> 0
}

function dosTime(date) {
  const time = (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1)
  const day = ((date.getFullYear() - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate()
  return { time, day }
}

/**
 * Build a ZIP archive from named entries.
 * @param {{name: string, data: Buffer | string}[]} entries
 * @returns {Buffer}
 */
export function zipSync(entries) {
  const chunks = []
  const central = []
  let offset = 0
  const { time, day } = dosTime(new Date())
  for (const entry of entries) {
    const name = Buffer.from(entry.name, 'utf8')
    const raw = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(entry.data, 'utf8')
    const deflated = deflateRawSync(raw)
    const useDeflate = deflated.length < raw.length
    const body = useDeflate ? deflated : raw
    const method = useDeflate ? 8 : 0
    const crc = crc32(raw)

    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0)
    local.writeUInt16LE(20, 4)
    local.writeUInt16LE(0x0800, 6)
    local.writeUInt16LE(method, 8)
    local.writeUInt16LE(time, 10)
    local.writeUInt16LE(day, 12)
    local.writeUInt32LE(crc, 14)
    local.writeUInt32LE(body.length, 18)
    local.writeUInt32LE(raw.length, 22)
    local.writeUInt16LE(name.length, 26)
    local.writeUInt16LE(0, 28)
    chunks.push(local, name, body)

    const header = Buffer.alloc(46)
    header.writeUInt32LE(0x02014b50, 0)
    header.writeUInt16LE(20, 4)
    header.writeUInt16LE(20, 6)
    header.writeUInt16LE(0x0800, 8)
    header.writeUInt16LE(method, 10)
    header.writeUInt16LE(time, 12)
    header.writeUInt16LE(day, 14)
    header.writeUInt32LE(crc, 16)
    header.writeUInt32LE(body.length, 20)
    header.writeUInt32LE(raw.length, 24)
    header.writeUInt16LE(name.length, 28)
    header.writeUInt16LE(0, 30)
    header.writeUInt16LE(0, 32)
    header.writeUInt16LE(0, 34)
    header.writeUInt16LE(0, 36)
    header.writeUInt32LE(0, 38)
    header.writeUInt32LE(offset, 42)
    central.push(header, name)

    offset += local.length + name.length + body.length
  }
  const directory = Buffer.concat(central)
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0)
  end.writeUInt16LE(0, 4)
  end.writeUInt16LE(0, 6)
  end.writeUInt16LE(entries.length, 8)
  end.writeUInt16LE(entries.length, 10)
  end.writeUInt32LE(directory.length, 12)
  end.writeUInt32LE(offset, 16)
  end.writeUInt16LE(0, 20)
  return Buffer.concat([...chunks, directory, end])
}

/* --------------------------------------------------------------- styles ---- */

const NUM_FMT = {
  usd: 164,
  cny: 165,
  datetime: 166,
  token: 167,
  pct: 168,
}

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="5">
<numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.000000"/>
<numFmt numFmtId="165" formatCode="&quot;\u00a5&quot;#,##0.000000"/>
<numFmt numFmtId="166" formatCode="yyyy-mm-dd hh:mm:ss"/>
<numFmt numFmtId="167" formatCode="#,##0"/>
<numFmt numFmtId="168" formatCode="0.0%"/>
</numFmts>
<fonts count="3">
<font><sz val="11"/><name val="Calibri"/></font>
<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
<font><b/><sz val="11"/><name val="Calibri"/></font>
</fonts>
<fills count="4">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF4176E6"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="15">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
<xf numFmtId="${NUM_FMT.usd}" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="${NUM_FMT.cny}" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="${NUM_FMT.token}" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="${NUM_FMT.datetime}" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="${NUM_FMT.usd}" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="${NUM_FMT.cny}" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="${NUM_FMT.token}" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="${NUM_FMT.pct}" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="${NUM_FMT.pct}" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`

const BODY_XF = { text: 2, usd: 3, cny: 4, token: 5, datetime: 6, duration: 11, pct: 12, longtext: 14 }
const TOTAL_XF = { text: 7, usd: 8, cny: 9, token: 10, datetime: 7, duration: 7, pct: 13, longtext: 7 }

/* ------------------------------------------------------------- worksheets -- */

const ILLEGAL_XML = /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g

function xmlText(value) {
  return String(value).replace(ILLEGAL_XML, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

function columnName(index) {
  let name = ''
  let n = index + 1
  while (n > 0) {
    const rem = (n - 1) % 26
    name = String.fromCharCode(65 + rem) + name
    n = Math.floor((n - 1) / 26)
  }
  return name
}

/** Excel serial date for a millisecond timestamp (UTC based, 1900 system). */
export function excelDate(atMs) {
  return atMs / 86400000 + 25569
}

function cellXml(ref, value, type, style) {
  if (value !== null && typeof value === 'object' && typeof value.f === 'string') {
    return `<c r="${ref}" s="${style}"><f>${xmlText(value.f)}</f></c>`
  }
  if (value === null || value === undefined || value === '') {
    return `<c r="${ref}" s="${style}"/>`
  }
  if (type === 'text' || type === 'longtext') {
    return `<c r="${ref}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${xmlText(value)}</t></is></c>`
  }
  const num = Number(value)
  if (!Number.isFinite(num)) return `<c r="${ref}" s="${style}"/>`
  return `<c r="${ref}" s="${style}"><v>${num}</v></c>`
}

function sheetXml(sheet) {
  const columns = sheet.columns
  const rows = []
  const header = columns.map((column, index) => cellXml(`${columnName(index)}1`, column.label, 'text', 1)).join('')
  rows.push(`<row r="1" ht="30" customHeight="1">${header}</row>`)
  sheet.rows.forEach((row, rowIndex) => {
    const number = rowIndex + 2
    const cells = row.map((value, columnIndex) => {
      const type = columns[columnIndex]?.type ?? 'text'
      const rendered = type === 'datetime' && typeof value === 'number' ? excelDate(value) : value
      return cellXml(`${columnName(columnIndex)}${number}`, rendered, type, BODY_XF[type] ?? 2)
    }).join('')
    rows.push(`<row r="${number}">${cells}</row>`)
  })
  if (Array.isArray(sheet.total) && sheet.total.length > 0) {
    const number = sheet.rows.length + 2
    const cells = sheet.total.map((value, columnIndex) => {
      const type = typeof value === 'string' && typeof value !== 'number'
        ? 'text'
        : (columns[columnIndex]?.type ?? 'text')
      const rendered = type === 'datetime' && typeof value === 'number' ? excelDate(value) : value
      return cellXml(`${columnName(columnIndex)}${number}`, rendered, type, TOTAL_XF[type] ?? 7)
    }).join('')
    rows.push(`<row r="${number}">${cells}</row>`)
  }
  const widths = columns.map((column, index) => `<col min="${index + 1}" max="${index + 1}" width="${column.width ?? 14}" customWidth="1"/>`).join('')
  const lastColumn = columnName(columns.length - 1)
  const lastRow = sheet.rows.length + 1 + (Array.isArray(sheet.total) ? 1 : 0)
  const drawing = sheet.chart === undefined ? '' : '<drawing r:id="rId1"/>'
  const freeze = Number.isInteger(sheet.freeze) && sheet.freeze > 0 ? sheet.freeze : 0
  const pane = freeze === 0
    ? '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/>'
    : `<pane xSplit="${freeze}" ySplit="1" topLeftCell="${columnName(freeze)}2" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="${columnName(freeze)}2" sqref="${columnName(freeze)}2"/>`
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<dimension ref="A1:${lastColumn}${Math.max(lastRow, 1)}"/>
<sheetViews><sheetView workbookViewId="0" tabSelected="${sheet.selected === true ? 1 : 0}">${pane}</sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="18"/>
<cols>${widths}</cols>
<sheetData>${rows.join('')}</sheetData>
<autoFilter ref="A1:${lastColumn}${Math.max(sheet.rows.length + 1, 1)}"/>
${drawing}
</worksheet>`
}

/* ---------------------------------------------------------------- build ---- */

const SHEET_TITLE_SAFE = /[\\/?*[\]:]/g

/**
 * Build an .xlsx workbook.
 * @param {{name: string, columns: {label: string, type?: string, width?: number}[], rows: any[][], total?: any[], selected?: boolean, freeze?: number}[]} sheets
 * @returns {Buffer}
 */
function chartXml(chart) {
  const series = (Array.isArray(chart.series) ? chart.series : []).map((item, index) => {
    const title = item.name === undefined
      ? ''
      : `<c:tx><c:strRef><c:f>${xmlText(item.name)}</c:f></c:strRef></c:tx>`
    const labels = item.categories === undefined
      ? ''
      : `<c:cat><c:strRef><c:f>${xmlText(item.categories)}</c:f></c:strRef></c:cat>`
    return `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${title}${labels}`
      + `<c:val><c:numRef><c:f>${xmlText(item.values)}</c:f></c:numRef></c:val></c:ser>`
  }).join('')
  const title = chart.title === undefined
    ? ''
    : `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xmlText(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
  const format = xmlText(chart.format ?? '"$"#,##0.0000')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<c:chart>${title}<c:plotArea><c:layout/><c:barChart><c:barDir val="${xmlText(chart.direction ?? 'col')}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}
<c:axId val="111111"/><c:axId val="222222"/></c:barChart>
<c:catAx><c:axId val="111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>
<c:valAx><c:axId val="222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="${format}" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>
<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart>
<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings>
</c:chartSpace>`
}

function drawingXml(chart) {
  const from = chart.from ?? { col: 1, row: 0 }
  const to = chart.to ?? { col: 10, row: (from.row ?? 0) + 18 }
  const anchor = (side, cell) => `<xdr:${side}><xdr:col>${cell.col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${cell.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${side}>`
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<xdr:twoCellAnchor editAs="oneCell">${anchor('from', from)}${anchor('to', to)}
<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic>
</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>
</xdr:wsDr>`
}

/**
 * Build an .xlsx workbook.
 * @param {{name: string, columns: {label: string, type?: string, width?: number}[], rows: any[][], total?: any[], selected?: boolean, chart?: any}[]} sheets
 * @returns {Buffer}
 */
export function buildXlsx(sheets) {
  const entries = []
  const sheetNames = sheets.map((sheet, index) => {
    const name = String(sheet.name ?? `Sheet${index + 1}`).replace(SHEET_TITLE_SAFE, ' ').slice(0, 31) || `Sheet${index + 1}`
    return name
  })
  const charts = sheets.map((sheet, index) => sheet.chart === undefined ? null : { index, chart: sheet.chart })
    .filter(item => item !== null)
  entries.push({
    name: '[Content_Types].xml',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
${sheets.map((_, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('\n')}
${charts.map((item, chartIndex) => `<Override PartName="/xl/drawings/drawing${chartIndex + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
<Override PartName="/xl/charts/chart${chartIndex + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join('\n')}
</Types>`,
  })
  entries.push({
    name: '_rels/.rels',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
  })
  entries.push({
    name: 'xl/workbook.xml',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>${sheetNames.map((name, index) => `<sheet name="${xmlText(name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('')}</sheets>
</workbook>`,
  })
  entries.push({
    name: 'xl/_rels/workbook.xml.rels',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${sheets.map((_, index) => `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('\n')}
<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
  })
  entries.push({ name: 'xl/styles.xml', data: STYLES })
  sheets.forEach((sheet, index) => {
    entries.push({ name: `xl/worksheets/sheet${index + 1}.xml`, data: sheetXml(sheet) })
  })
  charts.forEach((item, chartIndex) => {
    const number = item.index + 1
    entries.push({
      name: `xl/worksheets/_rels/sheet${number}.xml.rels`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${chartIndex + 1}.xml"/>
</Relationships>`,
    })
    entries.push({ name: `xl/drawings/drawing${chartIndex + 1}.xml`, data: drawingXml(item.chart) })
    entries.push({
      name: `xl/drawings/_rels/drawing${chartIndex + 1}.xml.rels`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${chartIndex + 1}.xml"/>
</Relationships>`,
    })
    entries.push({ name: `xl/charts/chart${chartIndex + 1}.xml`, data: chartXml(item.chart) })
  })
  return zipSync(entries)
}
