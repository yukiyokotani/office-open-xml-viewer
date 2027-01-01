import { readFileSync } from 'node:fs';
import { storedZip } from '@silurus/ooxml-core/testing';
import { beforeAll, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import type { NoteLayout } from './layout/types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { initSync, parse_docx } from './wasm/docx_parser.js';

// Footnote admission beside body content that already fills its region:
// an oversized indivisible table in a vertical section, a frame row in it,
// and a note band that exactly fills the space below its reference line.
// Each used to end layout with an exception.

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(() => {
  initSync({ module: readFileSync(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

const exact = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>';
const para = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const ref = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const note = (id: number, paragraphs: number) => `<w:footnote w:id="${id}">${
  Array.from({ length: paragraphs }, (_, i) => para(`Note ${id} paragraph ${i + 1}`)).join('')}</w:footnote>`;
const margins = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1135" w:bottom="1304" w:left="1417" w:header="0" w:footer="0" w:gutter="0"/>';

function layout(body: string, notes: string) {
  const bytes = storedZip([
    ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>'],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="notes" Type="${rel}/footnotes" Target="footnotes.xml"/>
      <Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>
    </Relationships>`],
    ['word/document.xml', `<w:document xmlns:w="${w}"><w:body>${body}</w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${w}"><w:docDefaults>
      <w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault>
      <w:pPrDefault><w:pPr>${exact}</w:pPr></w:pPrDefault>
    </w:docDefaults></w:styles>`],
    ['word/footnotes.xml', `<w:footnotes xmlns:w="${w}">
      <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
      <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
      ${notes}</w:footnotes>`],
  ]);
  const { document } = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(parse_docx(bytes))));
  const measureContext = {
    font: '10px serif', letterSpacing: '0px', fontKerning: 'none',
    measureText(this: { font: string }, text: string) {
      const em = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
      return {
        width: [...text].length * em / 2,
        fontBoundingBoxAscent: em * 0.8, fontBoundingBoxDescent: em * 0.2,
        actualBoundingBoxAscent: em * 0.8, actualBoundingBoxDescent: em * 0.2,
      };
    },
  } as unknown as CanvasRenderingContext2D;
  const services = createLayoutServices(document, { measureContext, allowFootnoteContinuation: true });
  return layoutDocument(document, services, { currentDateMs: 0 }).pages;
}

/** Footnote ids of each page's note band, in band order. */
const notesByPage = (pages: ReturnType<typeof layout>) => pages.map((page) => page.layers.notes
  .filter((node): node is NoteLayout => node.kind === 'note')
  .map((note) => note.source.storyInstance));

/** A 330 mm table: wider than the 254 mm line extent of a vertical A4 page,
 * so in a tbRl section it is one block-axis unit larger than any page. */
function wideTable(rows: readonly string[][]): string {
  const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="9354" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="18708" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
    <w:tblGrid><w:gridCol w:w="9354"/><w:gridCol w:w="9354"/></w:tblGrid>
    ${rows.map((row) => `<w:tr>${row.map(cell).join('')}</w:tr>`).join('')}</w:tbl>`;
}

const tbRl = `<w:sectPr>${margins}<w:textDirection w:val="tbRl"/></w:sectPr>`;

it('overflows a fresh page with a vertical-section table larger than any page', () => {
  const pages = layout(
    `${para('Before')}${wideTable([[para('A1'), para('A2')], [para('B1'), para('B2')]])}${para('After')}${tbRl}`,
    '',
  );
  expect(pages.length).toBeGreaterThanOrEqual(2);
});

it('keeps a frame row and its note in the overflowed table it belongs to', () => {
  const frame = '<w:framePr w:w="2126" w:h="2126" w:hRule="exact" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="3826" w:y="5934"/>';
  const pages = layout(
    `${para('Before')}${wideTable([
      [`<w:p><w:r><w:t>A1</w:t></w:r>${ref(1)}</w:p>`, para('A2')],
      [`${para('Frame', frame)}<w:p><w:r><w:t>B1</w:t></w:r></w:p>`, `<w:p><w:r><w:t>B2</w:t></w:r>${ref(2)}</w:p>`],
      [para('C1'), para('C2')],
    ])}${para('After')}${tbRl}`,
    `${note(1, 2)}${note(2, 2)}`,
  );
  // The table starts its page and cannot move, and its frame row stays in
  // it (`word-vertical-section-cell-frame-stays-in-cell`). The table leaves
  // its pages no room past or below it
  // (`word-vertical-section-upright-footnote-band`): both notes start, in
  // reference order, on the first page that has room for them.
  const bands = notesByPage(pages);
  const notePage = bands.findIndex((ids) => ids.length > 0);
  expect(notePage).toBeGreaterThan(0);
  expect(bands.flat().filter((id, at, all) => all.indexOf(id) === at)).toEqual(['1', '2']);
});

it('admits a continued note band that exactly fills the space below its reference', () => {
  // 12 pt exact lines: 12 body lines from the 56.7 pt top margin, then the
  // reference line at 200.7-212.7 pt. The note band fills the 564 pt left
  // to the 776.7 pt block end, and its top, block end minus that reserve,
  // rounds half an ULP of the block end away from the line bottom.
  const body = Array.from({ length: 12 }, (_, i) => para(`Line ${i + 1}`)).join('');
  const pages = layout(
    `${body}<w:p><w:r><w:t>Reference</w:t></w:r>${ref(1)}</w:p>${para('After')}<w:sectPr>${margins}</w:sectPr>`,
    note(1, 100),
  );
  const bands = notesByPage(pages);
  expect(bands[0]).toEqual(['1']);
  expect(bands.flat().every((id) => id === '1')).toBe(true);
});
