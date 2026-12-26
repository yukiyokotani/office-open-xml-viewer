import { COLOR, DOCX } from '../lib/grid.mjs';
import { A_NS, PIC_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../lib/docx.mjs';
import { R as E, TA_BASELINE as EMF_TA_BASELINE, emf } from '../lib/emf.mjs';
import {
  ANSI_CHARSET, BLACKNESS, PATCOPY, R, SRCCOPY, TA_BASELINE, UNITS_PER_MM, WHITENESS,
  embeddedEmf, packedDib, wmf,
} from '../lib/wmf.mjs';

// The records of a WMF that Office converts from an EMF. Every picture is one
// grid column by nine baselines, in logical units of 0.1 mm (375 × 381).
// A: comment records (META_ESCAPE_ENHANCED_METAFILE) that hold the EMF of the
//    same drawing, then the drawing itself in WMF records: a cross and text.
// B: META_INTERSECTCLIPRECT to a small square, META_SELECTCLIPREGION with
//    index 0, which removes the clip, then a fill.
// C: META_PATBLT with PATCOPY: the brush fills the rectangle.
// D: META_DIBBITBLT with SRCCOPY: a bitmap of one pixel per logical unit.
// E: META_DIBSTRETCHBLT with SRCCOPY: a bitmap of 4 × 4 pixels, enlarged.
// F: META_DIBBITBLT without a bitmap: BLACKNESS, WHITENESS within it, and
//    PATCOPY within that.
// G: META_DIBSTRETCHBLT of a part: 3 × 2 pixels from (1, 0) of a 4 × 4 bitmap
//    of 16 bits per pixel that is cyan where x = y. The part has one cyan
//    pixel, at its lower left; counted from the lower left of the bitmap, the
//    part would have two.
// H: META_DIBCREATEPATTERNBRUSH selected after a solid brush, 8 × 8 pixels of
//    2 × 2 fields, for META_PATBLT and, in the lower half, META_RECTANGLE.
const { span, gutterAfter, emu, LINE } = DOCX;
const TW_PER_MM = 1440 / 25.4;
const W = Math.round((span(1, 1) / TW_PER_MM) * UNITS_PER_MM);
const H = Math.round(((9 * LINE) / TW_PER_MM) * UNITS_PER_MM);
const CX = emu(span(1, 1));
const CY = emu(9 * LINE);
const EM = 80; // 8 mm em height
const X = Math.round(W / 8);
const BASELINE = Math.round(H / 2);
const TEXT = 'Text';
const FACE = 'Noto Sans';
const SIDE = 300; // the filled square of B to F
const INNER = 200;
const DOT = 100;
/** A square of the given side about the middle of the picture. */
const box = (side) => [Math.round((W - side) / 2), Math.round((H - side) / 2), side, side];
const square = (side) => { const [x, y] = box(side); return [x, y, x + side, y + side]; };

const withBrush = (...records) => wmf({
  width: W, height: H, objects: 1,
  records: [R.createBrush(COLOR.accent), R.select(0), ...records],
});

const EMF = emf({
  width: W, height: H, handles: 2,
  records: [
    E.pen(1, 10, COLOR.accent), E.select(1), E.moveTo(0, 0), E.lineTo(W, H), E.moveTo(0, H), E.lineTo(W, 0),
    E.setBkMode(), E.setTextAlign(EMF_TA_BASELINE),
    E.createFont({ ih: 2, height: -EM, face: FACE }), E.select(2), E.extTextOut(X, BASELINE, TEXT),
  ],
});

const PICTURES = [
  ['A. EMF in comments', 'then lines and text', wmf({
    width: W, height: H, objects: 2,
    records: [
      ...embeddedEmf(EMF),
      R.createPen(10, COLOR.accent), R.select(0), R.moveTo(0, 0), R.lineTo(W, H), R.moveTo(0, H), R.lineTo(W, 0),
      R.setBkMode(), R.setTextAlign(TA_BASELINE),
      R.createFont({ height: -EM, charset: ANSI_CHARSET, pitchAndFamily: 0x22, face: FACE }), R.select(1),
      R.extTextOut(X, BASELINE, TEXT),
    ],
  })],
  ['B. Clip to 10 mm, removed', 'then a fill of 30 mm', withBrush(
    R.intersectClipRect(square(DOT)), R.selectClipRegion(0), R.patBlt(PATCOPY, ...box(SIDE)),
  )],
  ['C. PatBlt', 'fill of 30 mm', withBrush(R.patBlt(PATCOPY, ...box(SIDE)))],
  ['D. DibBitBlt', '3 × 3 fields', withBrush(
    R.dibBitBlt(SRCCOPY, ...box(SIDE), packedDib(SIDE, SIDE, [COLOR.ink, COLOR.accent], (x, y) => ((Math.floor(x / DOT) + Math.floor(y / DOT)) % 2) === 0)),
  )],
  ['E. DibStretchBlt', '4 × 4 fields', withBrush(
    R.dibStretchBlt(SRCCOPY, ...box(SIDE), [0, 0, 4, 4], packedDib(4, 4, [COLOR.ink, COLOR.accent], (x, y) => ((x + y) % 2) === 0)),
  )],
  ['F. DibBitBlt, no bitmap', 'black, white, brush', withBrush(
    R.dibBitBlt(BLACKNESS, ...box(SIDE)), R.dibBitBlt(WHITENESS, ...box(INNER)), R.dibBitBlt(PATCOPY, ...box(DOT)),
  )],
  ['G. DibStretchBlt, a part', '3 × 2 fields, one cyan', withBrush(
    R.dibStretchBlt(SRCCOPY, ...box(SIDE), [1, 0, 3, 2], packedDib(4, 4, [COLOR.ink, COLOR.accent], (x, y) => x === y, 16)),
  )],
  ['H. Pattern brush', 'PatBlt above Rectangle', wmf({
    width: W, height: H, objects: 3,
    records: [
      R.createBrush(COLOR.ink), R.select(0),
      R.createDibPatternBrush(packedDib(8, 8, [COLOR.paper, COLOR.accent], (x, y) => ((x >> 2) + (y >> 2)) % 2 === 0)), R.select(1),
      R.createPen(4, COLOR.ink), R.select(2),
      R.patBlt(PATCOPY, ...box(SIDE).slice(0, 2), SIDE, DOT),
      R.rectangle([square(SIDE)[0], square(SIDE)[1] + INNER, ...square(SIDE).slice(2)]),
    ],
  })],
].map(([title, note, bytes], i) => ({ title, note, rId: `rId${3 + i}`, file: `media/image${i + 1}.wmf`, bytes }));

function inline(id, { title, rId }) {
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${CX}" cy="${CY}"/>`
    + `<wp:docPr id="${id}" name="${title}"/>`
    + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${title}"/><pic:cNvPicPr/></pic:nvPicPr>`
    + `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${CX}" cy="${CY}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
    + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
}

const colW = (c) => span(c, c) + (c < 4 ? gutterAfter(c) : 0);
const textP = (text, bold) => `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (c, content) => `<w:tc><w:tcPr><w:tcW w:w="${colW(c)}" w:type="dxa"/></w:tcPr>${content || '<w:p/>'}</w:tc>`;
const row = (first) => '<w:tr>'
  + [1, 2, 3, 4].map((c, i) => {
    const p = PICTURES[first + i];
    return cell(c, p && `<w:p><w:pPr><w:spacing w:line="${LINE}" w:lineRule="auto"/></w:pPr>${inline(1 + first + i, p)}</w:p>${textP(p.title, true)}${textP(p.note)}<w:p/>`);
  }).join('') + '</w:tr>';
const TABLE = '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${DOCX.LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid>${[1, 2, 3, 4].map((c) => `<w:gridCol w:w="${colW(c)}"/>`).join('')}</w:tblGrid>`
  + row(0) + row(4)
  + '</w:tbl>';

export default {
  id: 'docx-182',
  slug: 'wmf-records-from-emf',
  format: 'docx',
  title: 'WMF records from an EMF',
  covers: [
    'word/document.xml|a:blip@r:embed',
    'word/media/|*.wmf',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-182',
      title: 'WMF records from an EMF',
      verify: [
        'Verify: A shows a cross and the word "Text",',
        'B and C a cyan square, D and E cyan and black fields,',
        'F three squares: black, white, cyan;',
        'G one cyan field, H two patterned rectangles.',
      ],
    }),
    { kind: 'raw', at: DOCX.rowLine(2), xml: TABLE },
  ], {
    ns: [R_NS, WP_NS, A_NS, PIC_NS],
    parts: Object.fromEntries(PICTURES.map((p) => [`word/${p.file}`, p.bytes])),
    rels: PICTURES.map((p) => [p.rId, 'image', p.file]),
    defaults: { wmf: 'image/x-wmf' },
  }),
};
