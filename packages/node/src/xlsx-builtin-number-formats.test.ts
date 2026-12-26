import { describe, expect, it } from 'vitest';
import { formatChartValWithCode } from '../../core/src/chart/chart-number-format.ts';
import { formatCellValue } from '../../xlsx/src/number-format.ts';
import { storedZip } from './test-ooxml-package.ts';
import { materializeXlsxWorkbook } from './xlsx.ts';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument';
const rels = (entries: readonly (readonly [string, string, string])[]): string =>
  `<Relationships xmlns="${PKG}">${entries.map(([id, type, target]) =>
    `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

/** A sheet with one row (12345.678, -12345.678, 0) per id, each the source of a
 *  column chart with a linked value axis. `cache` is the c:numCache, if any. */
function builtinFormatsXlsx(ids: readonly number[], numFmts = '', cache = ''): Uint8Array {
  const chart = (row: number) => `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls><c:showVal val="1"/></c:dLbls><c:val><c:numRef><c:f>S!$A$${row}:$C$${row}</c:f>${cache}</c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="1"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`;
  const anchor = (i: number) => `<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${i * 10}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${i * 10 + 9}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Chart ${i}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="c${i}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
  return storedZip({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="${CT}.drawing+xml"/>${ids.map((_, i) => `<Override PartName="/xl/charts/chart${i}.xml" ContentType="${CT}.drawingml.chart+xml"/>`).join('')}</Types>`,
    '_rels/.rels': rels([['r1', 'officeDocument', 'xl/workbook.xml']]),
    'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': rels([['r1', 'worksheet', 'worksheets/sheet1.xml'], ['r2', 'styles', 'styles.xml']]),
    'xl/styles.xml': `<styleSheet xmlns="${MAIN}">${numFmts}<fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="${ids.length}">${ids.map((id) => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>`).join('')}</cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>${ids.map((_, i) => `<row r="${i + 1}">${[12345.678, -12345.678, 0].map((n, c) => `<c r="${'ABC'[c]}${i + 1}" s="${i}"><v>${n}</v></c>`).join('')}</row>`).join('')}</sheetData><drawing r:id="d"/></worksheet>`,
    'xl/worksheets/_rels/sheet1.xml.rels': rels([['d', 'drawing', '../drawings/drawing1.xml']]),
    'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}">${ids.map((_, i) => anchor(i)).join('')}</xdr:wsDr>`,
    'xl/drawings/_rels/drawing1.xml.rels': rels(ids.map((_, i) => [`c${i}`, 'chart', `../charts/chart${i}.xml`] as const)),
    ...Object.fromEntries(ids.map((_, i) => [`xl/charts/chart${i}.xml`, chart(i + 1)])),
  });
}

/** Per row: the cells' texts, and those of the chart's axis and data labels. */
async function texts(buffer: Uint8Array) {
  const { workbookIndex, worksheets: [sheet] } = await materializeXlsxWorkbook(buffer);
  return sheet.rows.map((row, i) => {
    const { chart } = sheet.charts[i];
    const values = chart.series[0].values;
    const label = (code: string | null | undefined) =>
      values.map((v) => formatChartValWithCode(v!, code, false, undefined, 'en-US'));
    return {
      cells: row.cells.map((cell) => formatCellValue(cell, workbookIndex.styles, null, false, 'en-US')),
      axis: label(chart.valAxisFormatCode),
      labels: label(chart.series[0].valFormatCode),
    };
  });
}

describe('XLSX built-in number formats without a numFmt (§18.8.30)', () => {
  // The cells and the chart parser have a table each; this holds them together.
  // Spaces are left out: a cell keeps one for a `* ` fill, a chart text none.
  it('shows a cell, a linked axis and a data label of the cell alike', async () => {
    const ids = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 37, 38, 39, 40, 41, 42, 43, 44, 48];
    const solid = (shown: string[]) => shown.map((text) => text.replaceAll(' ', ''));
    const rows = await texts(builtinFormatsXlsx(ids));
    for (const [i, { cells, axis, labels }] of rows.entries()) {
      expect(solid(axis), `axis of ${ids[i]}`).toEqual(solid(cells));
      expect(solid(labels), `labels of ${ids[i]}`).toEqual(solid(cells));
    }
    const cellsOf = (id: number) => rows[ids.indexOf(id)].cells;
    expect(cellsOf(5)).toEqual(['$12,346 ', '($12,346)', '$0 ']);
    expect(cellsOf(8)).toEqual(['$12,345.68 ', '($12,345.68)', '$0.00 ']);
    expect(cellsOf(41)).toEqual(['  12,346 ', '  (12,346)', '  - ']);
    expect(cellsOf(44)).toEqual([' $ 12,345.68 ', ' $ (12,345.68)', ' $ -   ']);
  });

  it('prefers a numFmt of the file, and the cell to a General chart cache', async () => {
    const [row] = await texts(builtinFormatsXlsx(
      [44], '<numFmts count="1"><numFmt numFmtId="44" formatCode="0.0&quot; EUR&quot;"/></numFmts>',
      '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache>',
    ));
    expect(row.cells[2]).toBe('0.0 EUR');
    expect([row.axis[0], row.labels[0]]).toEqual(['2.0 EUR', '2.0 EUR']);
  });
});
