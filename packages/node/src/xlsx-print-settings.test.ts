import { describe, expect, it } from 'vitest';
import { storedZip } from './test-ooxml-package.ts';
import { materializeXlsxWorkbook, materializeXlsxWorksheet } from './xlsx.ts';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

/** Two sheets of `rows` rows; only the first has print settings. */
function printedXlsx(rows: number): Uint8Array {
  const data = `<sheetData>${Array.from({ length: rows }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c></row>`).join('')}</sheetData>`;
  return storedZip({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${CT}.worksheet+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${PKG}"><Relationship Id="r1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="A" sheetId="1" r:id="r1"/><sheet name="B" sheetId="2" r:id="r2"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">A!$A$1:$C$40</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">A!$1:$2</definedName></definedNames></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG}"><Relationship Id="r1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Type="${REL}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>${data}<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" fitToHeight="0" orientation="landscape"/><headerFooter><oddFooter>&amp;CPage &amp;P</oddFooter></headerFooter><rowBreaks count="1" manualBreakCount="1"><brk id="20" max="16383" man="1"/></rowBreaks></worksheet>`,
    'xl/worksheets/sheet2.xml': `<worksheet xmlns="${MAIN}">${data}</worksheet>`,
  });
}

const PRINTED = {
  fitToPage: true,
  pageMargins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
  pageSetup: { paperSize: 9, fitToHeight: 0, orientation: 'landscape' },
  headerFooter: { oddFooter: '&CPage &P' },
  rowBreaks: [{ id: 20, max: 16383, man: true }],
};

describe('print settings of a worksheet', () => {
  // The elements follow sheetData, whose rows arrive in batches of 128.
  it.each([1, 300])('are read after %i streamed rows', async (rows) => {
    const { worksheets: [printed, plain] } = await materializeXlsxWorkbook(printedXlsx(rows));
    expect(printed!.rows).toHaveLength(rows);
    expect(printed!.printSettings).toEqual(PRINTED);
    expect(plain!.rows).toHaveLength(rows);
    expect(plain).not.toHaveProperty('printSettings');
  });

  it('leave the print area and titles to the defined names', async () => {
    const sheet = await materializeXlsxWorksheet(printedXlsx(1), 0);
    expect(sheet.definedNames).toEqual([
      { name: '_xlnm.Print_Area', formula: 'A!$A$1:$C$40' },
      { name: '_xlnm.Print_Titles', formula: 'A!$1:$2' },
    ]);
  });
});
