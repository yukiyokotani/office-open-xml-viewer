// Self-authored benchmark workbook for #2138: one sheet with many classic
// charts that all draw from one large data sheet. Every number is synthetic.
//
// Sheets: "Summary" (small, opened first), "Charts" (the chart grid) and
// "Data" (the large source). Each chart is a three-series line chart over its
// own window of Data rows, with the numCache/strCache Excel writes and
// source-linked axis number formats, so the parser resolves visibility and
// source styles from the Data sheet just as it does for Excel output.
import { deflateRawSync } from 'node:zlib';
import { crc32 } from '../corpus/lib/zip.mjs';

/** Deflated ZIP (method 8): a large data sheet is compressed in real files. */
function deflatedZip(entries) {
  const locals = [];
  const central = [];
  let offset = 0;
  for (const [name, contents] of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const data = Buffer.from(contents, 'utf8');
    const packed = deflateRawSync(data);
    const checksum = crc32(data);
    const local = Buffer.alloc(30 + nameBytes.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(8, 8);
    local.writeUInt16LE(0x0021, 12);
    local.writeUInt32LE(checksum, 14);
    local.writeUInt32LE(packed.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    nameBytes.copy(local, 30);
    locals.push(local, packed);
    const directory = Buffer.alloc(46 + nameBytes.length);
    directory.writeUInt32LE(0x02014b50, 0);
    directory.writeUInt16LE(20, 4);
    directory.writeUInt16LE(20, 6);
    directory.writeUInt16LE(8, 10);
    directory.writeUInt16LE(0x0021, 14);
    directory.writeUInt32LE(checksum, 16);
    directory.writeUInt32LE(packed.length, 20);
    directory.writeUInt32LE(data.length, 24);
    directory.writeUInt16LE(nameBytes.length, 28);
    directory.writeUInt32LE(offset, 42);
    nameBytes.copy(directory, 46);
    central.push(directory);
    offset += local.length + packed.length;
  }
  const centralSize = central.reduce((sum, entry) => sum + entry.length, 0);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(centralSize, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, ...central, end]);
}

function columnName(index) {
  let name = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  }
  return name;
}

/**
 * @param {{ charts?: number, dataRows?: number, dataCols?: number,
 *   pointsPerChart?: number, chartsPerRow?: number }} [options]
 */
export function manyChartsXlsxBytes(options = {}) {
  const charts = options.charts ?? 120;
  const dataRows = options.dataRows ?? 10_000;
  const dataCols = options.dataCols ?? 40;
  const points = options.pointsPerChart ?? 250;
  const chartsPerRow = options.chartsPerRow ?? 4;
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pkg = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const c = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

  // Deterministic synthetic values: column k of row r.
  const value = (row, col) => Math.round((Math.sin(row / 37 + col) * 500 + col * 40 + row % 97) * 100) / 100;
  const dataXml = [`<worksheet xmlns="${main}"><sheetData>`];
  dataXml.push('<row r="1">');
  for (let col = 0; col < dataCols; col++) {
    dataXml.push(`<c r="${columnName(col)}1" t="inlineStr"><is><t>${col === 0 ? 'Day' : `Metric ${col}`}</t></is></c>`);
  }
  dataXml.push('</row>');
  for (let row = 2; row <= dataRows + 1; row++) {
    dataXml.push(`<row r="${row}">`);
    // Column A: a serial date shown with the date style (s="1").
    dataXml.push(`<c r="A${row}" s="1"><v>${44927 + row}</v></c>`);
    for (let col = 1; col < dataCols; col++) {
      dataXml.push(`<c r="${columnName(col)}${row}" s="2"><v>${value(row, col)}</v></c>`);
    }
    dataXml.push('</row>');
  }
  dataXml.push('</sheetData></worksheet>');

  const ref = (col, top, bottom) => `Data!$${columnName(col)}$${top}:$${columnName(col)}$${bottom}`;
  const numCache = (col, top, format) => {
    const pts = [];
    for (let i = 0; i < points; i++) {
      const row = top + i;
      pts.push(`<c:pt idx="${i}"><c:v>${col === 0 ? 44927 + row : value(row, col)}</c:v></c:pt>`);
    }
    return `<c:numCache><c:formatCode>${format}</c:formatCode><c:ptCount val="${points}"/>${pts.join('')}</c:numCache>`;
  };
  const chartXml = (index) => {
    const top = 2 + ((index * 61) % Math.max(1, dataRows - points));
    const bottom = top + points - 1;
    const series = [0, 1, 2].map((s) => {
      const col = 1 + ((index * 3 + s) % (dataCols - 1));
      return `<c:ser><c:idx val="${s}"/><c:order val="${s}"/>`
        + `<c:tx><c:strRef><c:f>Data!$${columnName(col)}$1</c:f><c:strCache><c:ptCount val="1"/>`
        + `<c:pt idx="0"><c:v>Metric ${col}</c:v></c:pt></c:strCache></c:strRef></c:tx>`
        + '<c:marker><c:symbol val="none"/></c:marker>'
        + `<c:cat><c:numRef><c:f>${ref(0, top, bottom)}</c:f>${numCache(0, top, 'm/d/yyyy')}</c:numRef></c:cat>`
        + `<c:val><c:numRef><c:f>${ref(col, top, bottom)}</c:f>${numCache(col, top, '#,##0.00')}</c:numRef></c:val>`
        + '<c:smooth val="0"/></c:ser>';
    }).join('');
    return `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}" xmlns:r="${rel}"><c:chart>`
      + `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Chart ${index + 1}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
      + '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>'
      + `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}`
      + '<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>'
      + '<c:dateAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
      + '<c:axPos val="b"/><c:numFmt formatCode="m/d/yyyy" sourceLinked="1"/><c:tickLblPos val="nextTo"/>'
      + '<c:crossAx val="2"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblOffset val="100"/><c:baseTimeUnit val="days"/></c:dateAx>'
      + '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
      + '<c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="#,##0.00" sourceLinked="1"/>'
      + '<c:tickLblPos val="nextTo"/><c:crossAx val="1"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'
      + '</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/>'
      + '<c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>';
  };

  const anchors = [];
  const chartRels = [];
  const chartParts = [];
  for (let index = 0; index < charts; index++) {
    const fromCol = (index % chartsPerRow) * 8;
    const fromRow = 1 + Math.floor(index / chartsPerRow) * 16;
    anchors.push(`<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${fromCol}</xdr:col><xdr:colOff>0</xdr:colOff>`
      + `<xdr:row>${fromRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${fromCol + 7}</xdr:col>`
      + `<xdr:colOff>400000</xdr:colOff><xdr:row>${fromRow + 15}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`
      + `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${index + 2}" name="Chart ${index + 1}"/>`
      + '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
      + `<a:graphic><a:graphicData uri="${c}"><c:chart r:id="c${index + 1}"/></a:graphicData></a:graphic>`
      + '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>');
    chartRels.push(`<Relationship Id="c${index + 1}" Type="${rel}/chart" Target="../charts/chart${index + 1}.xml"/>`);
    chartParts.push([`xl/charts/chart${index + 1}.xml`, chartXml(index)]);
  }

  const overrides = [
    ['/xl/workbook.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'],
    ['/xl/styles.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'],
    ['/xl/worksheets/sheet1.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'],
    ['/xl/worksheets/sheet2.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'],
    ['/xl/worksheets/sheet3.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'],
    ['/xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'],
    ...chartParts.map(([name]) => [`/${name}`, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml']),
  ].map(([name, type]) => `<Override PartName="${name}" ContentType="${type}"/>`).join('');

  return deflatedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Default Extension="xml" ContentType="application/xml"/>${overrides}</Types>`],
    ['_rels/.rels', `<Relationships xmlns="${pkg}"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets>`
      + '<sheet name="Summary" sheetId="1" r:id="s1"/><sheet name="Charts" sheetId="2" r:id="s2"/>'
      + '<sheet name="Data" sheetId="3" r:id="s3"/></sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels', `<Relationships xmlns="${pkg}">`
      + `<Relationship Id="s1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/>`
      + `<Relationship Id="s2" Type="${rel}/worksheet" Target="worksheets/sheet2.xml"/>`
      + `<Relationship Id="s3" Type="${rel}/worksheet" Target="worksheets/sheet3.xml"/>`
      + `<Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', `<styleSheet xmlns="${main}"><numFmts count="1"><numFmt numFmtId="164" formatCode="m/d/yyyy"/></numFmts>`
      + '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>'
      + '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>'
      + '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
      + '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>'
      + '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'],
    ['xl/worksheets/sheet1.xml', `<worksheet xmlns="${main}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>`
      + `${charts} charts on the Charts sheet draw from ${dataRows} rows of the Data sheet.</t></is></c></row></sheetData></worksheet>`],
    ['xl/worksheets/sheet2.xml', `<worksheet xmlns="${main}" xmlns:r="${rel}"><sheetData/><drawing r:id="d1"/></worksheet>`],
    ['xl/worksheets/_rels/sheet2.xml.rels', `<Relationships xmlns="${pkg}"><Relationship Id="d1" Type="${rel}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`],
    ['xl/worksheets/sheet3.xml', dataXml.join('')],
    ['xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:r="${rel}" xmlns:c="${c}">${anchors.join('')}</xdr:wsDr>`],
    ['xl/drawings/_rels/drawing1.xml.rels', `<Relationships xmlns="${pkg}">${chartRels.join('')}</Relationships>`],
    ...chartParts,
  ]);
}
