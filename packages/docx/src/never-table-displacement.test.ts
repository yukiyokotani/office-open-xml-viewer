import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { canvas, initParser, lineText, parseBody } from './test-support/one-paragraph-layout.test-support.js';

// `word-never-table-page-displacement`, `word-text-table-earlier-line-push`
// and `word-space-before-below-float`, on a page whose text area is
// x 20..280, y 20..320: 30 lines of 10pt, every character 5pt wide. The Word
// positions of the same constructions are the issue #2454 controls.

beforeAll(initParser);

const SECTION = '<w:pgSz w:w="6000" w:h="6800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0"/>';
const tw = (pt: number) => Math.round(pt * 20);

const p = (text: string, properties = '') =>
  `<w:p><w:pPr>${properties}</w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const lines = (count: number) => Array.from({ length: count }, (_, i) => p(`t${i + 1}`)).join('');
/** The anchor paragraph of the frame, then a caption with 10pt before. */
const ANCHOR = p('A');
const CAPTION = p('C', '<w:spacing w:before="200"/>');
const NEXT = p('N');

interface FrameOptions {
  y?: number; h?: number; x?: number; w?: number; wrap?: string; vAnchor?: string; vSpace?: number;
}
/** A frame, y from the page top (from the text top with vAnchor text). */
const frame = ({ y = 260, h = 20, x = 100, w = 80, wrap = 'around', vAnchor = 'page', vSpace = 0 }: FrameOptions = {}) =>
  p('F', `<w:framePr w:w="${tw(w)}" w:h="${tw(h)}" w:hRule="exact" w:vSpace="${tw(vSpace)}" w:wrap="${wrap}" w:vAnchor="${vAnchor}" w:hAnchor="page" w:x="${tw(x)}" w:y="${tw(y)}"/>`);

interface TableOptions {
  rows?: number; overlap?: 'never' | 'overlap'; w?: number; y?: number; vAnchor?: string; bottomFromText?: number; label?: string;
}
/** A table of exact 20pt rows at the left margin, y from its anchor. */
const table = ({
  rows = 6, overlap = 'never', w = 260, y = 0, vAnchor = 'text', bottomFromText = 0, label = 'R',
}: TableOptions = {}) => `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="0" w:rightFromText="0" w:bottomFromText="${
  tw(bottomFromText)}" w:vertAnchor="${vAnchor}" w:horzAnchor="margin" w:tblpX="0" w:tblpY="${tw(y)}"/><w:tblOverlap w:val="${
  overlap}"/><w:tblW w:w="${tw(w)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${
  tw(w)}"/></w:tblGrid>${Array.from({ length: rows }, (_, i) =>
  `<w:tr><w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${tw(w)}" w:type="dxa"/></w:tcPr>${
    p(i === 0 ? label : '')}</w:tc></w:tr>`).join('')}</w:tbl>`;

const picture = (allowOverlap: 0 | 1) => {
  const emu = (pt: number) => pt * 12700;
  return '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
    + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" distT="0" distB="0" distL="0" distR="0" simplePos="0"'
    + ` relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="${allowOverlap}"><wp:simplePos x="0" y="0"/>`
    + `<wp:positionH relativeFrom="page"><wp:posOffset>${emu(100)}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="page"><wp:posOffset>${emu(260)}</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${emu(80)}" cy="${emu(20)}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="s"/>`
    + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
    + '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm>'
    + `<a:off x="0" y="0"/><a:ext cx="${emu(80)}" cy="${emu(20)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>`
    + '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
};

/** `[page, top]`, and x for tables, of the first occurrence of each text. */
function places(body: string, compatibilityMode = 15): Record<string, readonly number[]> {
  const doc = parseBody(body, SECTION, { compatibilityMode });
  const layout = layoutDocument(doc, createLayoutServices(doc, { measureContext: canvas() }));
  const out: Record<string, readonly number[]> = {};
  for (const page of layout.pages) {
    for (const node of page.layers.body) {
      if (node.kind === 'paragraph') {
        for (const line of node.lines) out[lineText(line)] ??= [page.pageIndex + 1, line.bounds.yPt];
      } else if (node.kind === 'table') {
        const first = node.rows[0]?.cells[0]?.blocks[0]?.layout;
        const label = first?.kind === 'paragraph' && first.lines[0] ? lineText(first.lines[0]) : '';
        // An unlabelled fragment continues the table before it.
        out[label || `R/${page.pageIndex + 1}`] ??= [page.pageIndex + 1, node.flowBounds.yPt, node.flowBounds.xPt];
      }
    }
  }
  return out;
}

/** Ten lines (20..120), the frame, A (120), C (140) and the table at 150. */
const page = (f: FrameOptions, t: TableOptions = {}) =>
  places(lines(10) + frame(f) + ANCHOR + CAPTION + table(t) + NEXT);

describe('a tblOverlap="never" table and a text frame before it', () => {
  it('moves directly above the frame, and the caption it reaches below it', () => {
    // The table spans 150..270 where it stands, 280..400 below the frame.
    expect(page({})).toMatchObject({ F: [1, 260], R: [1, 140, 20], t10: [1, 110], A: [1, 120], C: [1, 270], N: [1, 280] });
  });

  it('stays where the table permits overlap, or compatibility mode is 14', () => {
    expect(page({}, { overlap: 'overlap' })).toMatchObject({ R: [1, 150, 20], C: [1, 140] });
    expect(places(lines(10) + frame() + ANCHOR + CAPTION + table() + NEXT, 14)).toMatchObject({ R: [1, 150, 20] });
  });

  it('treats page-, margin- and text-anchored frames alike', () => {
    expect(page({ vAnchor: 'margin', y: 240 })).toMatchObject({ F: [1, 260], R: [1, 140, 20] });
    expect(page({ vAnchor: 'text', y: 140 })).toMatchObject({ F: [1, 260], R: [1, 140, 20] });
  });

  it('is blocked by every wrap but none', () => {
    expect(page({ wrap: 'notBeside' })).toMatchObject({ R: [1, 140, 20], C: [1, 290] });
    expect(page({ wrap: 'none' })).toMatchObject({ R: [1, 150, 20], C: [1, 140] });
  });

  it('keeps the distances of the frame and of the table from text', () => {
    expect(page({ vSpace: 5 })).toMatchObject({ R: [1, 135, 20] });
    expect(page({}, { bottomFromText: 5 })).toMatchObject({ R: [1, 135, 20] });
  });

  it('moves below when all of it ends inside the text area', () => {
    expect(page({ y: 160 }, { rows: 2 })).toMatchObject({ R: [1, 180, 20], C: [1, 140], N: [1, 150] });
  });

  it('moves right only inside the right margin', () => {
    // The frame ends at x 180; the text area ends at 280, the page at 300.
    expect(page({ y: 160 }, { rows: 2, w: 100 })).toMatchObject({ R: [1, 150, 180] });
    expect(page({ y: 160 }, { rows: 2, w: 110 })).toMatchObject({ R: [1, 180, 20] });
  });

  it('leaves a table that fits below it, or a frame on an earlier page, alone', () => {
    expect(page({ y: 120, x: 190 }, { rows: 2 })).toMatchObject({ R: [1, 150, 20] });
    expect(places(lines(2) + frame() + p('B') + lines(28) + ANCHOR + table({ rows: 3 }) + NEXT))
      .toMatchObject({ F: [1, 260], A: [2, 30], R: [2, 40, 20] });
  });

  it('stays when the frame follows it in the document', () => {
    expect(places(lines(11) + CAPTION + table() + NEXT + frame() + ANCHOR)).toMatchObject({ R: [1, 150, 20] });
  });

  it('clears two frames', () => {
    expect(places(lines(10) + frame() + ANCHOR + frame({ y: 240, h: 10 }) + CAPTION + table() + NEXT))
      .toMatchObject({ R: [1, 120, 20], A: [1, 240] });
  });

  it('goes to the next page when above it would start over the top margin', () => {
    // Above: 160 - 150 = 10. Below: 230 + 160 > 320.
    expect(page({ y: 170, h: 60 }, { rows: 8 })).toMatchObject({ A: [1, 120], C: [1, 140], R: [2, 20, 20], N: [2, 180] });
  });

  it('stays over the frame when no place is on the page and it fits where it stands', () => {
    expect(page({ y: 155, h: 60 }, { rows: 8 })).toMatchObject({ R: [1, 150, 20], C: [1, 140] });
  });

  it('starts the next page undivided when it would be divided, and divides only a table taller than a page', () => {
    expect(page({}, { rows: 9 })).toMatchObject({ t10: [1, 110], A: [1, 120], C: [1, 140], R: [2, 20, 20], N: [2, 200] });
    const tall = page({}, { rows: 20 });
    expect(tall).toMatchObject({ C: [1, 140], R: [2, 20, 20], N: [3, 120] });
    expect(tall['R/3']).toEqual([3, 20, 20]);
  });

  it('starts a table taller than a page after a frame that opens the document', () => {
    expect(places(frame({ y: 40 }) + table({ rows: 20 }) + NEXT)).toMatchObject({ F: [1, 40], R: [2, 20, 20], N: [3, 120] });
  });
});

describe('a tblOverlap="never" table and other floating objects', () => {
  it('avoids a wrapped drawing whatever its allowOverlap', () => {
    const body = (allow: 0 | 1) => lines(10) + `<w:p>${picture(allow)}<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>A</w:t></w:r></w:p>`
      + CAPTION + table() + NEXT;
    expect(places(body(1))).toMatchObject({ R: [1, 140, 20], C: [1, 270] });
    expect(places(body(0))).toMatchObject({ R: [1, 140, 20], C: [1, 270] });
  });

  it('avoids a floating table, and lays out one taller than the page', () => {
    const blocked = (rows: number) => places(lines(10)
      + table({ rows: 1, overlap: 'overlap', vAnchor: 'page', y: 260, label: 'B' }) + ANCHOR + CAPTION + table({ rows }) + NEXT);
    expect(blocked(6)).toMatchObject({ B: [1, 260, 20], R: [1, 140, 20], A: [1, 120], C: [1, 290] });
    // The lines it would push down no longer fit, so they stay.
    expect(blocked(8)).toMatchObject({ B: [1, 260, 20], R: [2, 20, 20], t10: [1, 110], A: [1, 120], C: [1, 140] });
    expect(blocked(20)).toMatchObject({ B: [1, 260, 20], R: [2, 20, 20], C: [1, 140], N: [3, 120] });
  });
});

describe('a tblOverlap="never" table with nothing before it', () => {
  it('starts its page and is divided there, whatever it meets', () => {
    expect(places(table({ rows: 20 }) + table({ rows: 1, overlap: 'overlap', vAnchor: 'page', y: 200, label: 'B' }) + NEXT))
      .toMatchObject({ R: [1, 20, 20], B: [2, 200, 20], N: [2, 120] });
  });
});

describe('a text-anchored table over the lines before it', () => {
  const over = (y: number, t: TableOptions = {}, before = 10, mode = 15) =>
    places(lines(before) + ANCHOR + CAPTION + table({ rows: 2, overlap: 'overlap', y, ...t }) + NEXT, mode);

  it('keeps its place and moves the lines it covers below it', () => {
    expect(over(-30)).toMatchObject({ t10: [1, 110], R: [1, 120, 20], A: [1, 160], C: [1, 180], N: [1, 190] });
    expect(over(-30, { overlap: 'never' })).toEqual(over(-30));
  });

  it('leaves a line that only touches it', () => {
    expect(over(-10)).toMatchObject({ A: [1, 120], R: [1, 140, 20], C: [1, 190] });
    expect(over(-20)).toMatchObject({ A: [1, 120], R: [1, 130, 20] });
  });

  it('takes the space before a moved paragraph again below the table', () => {
    expect(over(-10).C).toEqual([1, 190]);
    // Unmeasured in the other modes, which keep the line at the table's end.
    expect(over(-10, {}, 10, 14).C).toEqual([1, 180]);
  });

  it('starts the next page, not over its top, when the lines it covers would leave the page', () => {
    // Lines 20..290, A 290, C 310..320: the table would start at 270.
    expect(over(-50, { rows: 1 }, 27)).toMatchObject({ t27: [1, 280], A: [1, 290], C: [1, 310], R: [2, 0, 20], N: [2, 20] });
  });

  it('settles several such tables one after another', () => {
    const table2 = (label: string) => table({ rows: 1, overlap: 'overlap', y: -10, label });
    expect(places(lines(3) + table2('R') + p('x') + p('y') + table2('S') + NEXT))
      .toMatchObject({ t2: [1, 30], R: [1, 40, 20], t3: [1, 60], x: [1, 70], S: [1, 80, 20], y: [1, 100], N: [1, 110] });
  });
});
