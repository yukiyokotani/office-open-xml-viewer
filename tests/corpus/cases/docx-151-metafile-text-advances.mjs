import { COLOR, DOCX } from '../lib/grid.mjs';
import { A_NS, PIC_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../lib/docx.mjs';
import { R as E, TA_BASELINE as EMF_BASELINE, emf } from '../lib/emf.mjs';
import { ANSI_CHARSET, ETO_PDY, R as M, TA_BASELINE, UNITS_PER_MM, wmf } from '../lib/wmf.mjs';

// Character advances of metafile text. EMR_EXTTEXTOUTW (MS-EMF 2.2.5 EmrText)
// and META_EXTTEXTOUT (MS-WMF 2.3.3.5) carry a Dx array: character i starts at
// the sum of the advances before it. With ETO_PDY every WMF advance is a pair
// Dx, Dy. A vertical line marks the start of the first and of the last letter
// where the array puts it.
//   A. EMF without Dx: the font's own advances.
//   B. EMF, wide Dx. C. EMF, narrow Dx.
//   D. WMF, wide Dx.
//   E. WMF, ETO_PDY, Dy positive. F. The same, Dy negative. MS-WMF does not
//      say which way a positive Dy goes; GDI negates it (#2524), so E rises
//      from left to right and F falls. The PDF is to confirm it.
// Both formats have 0.1 mm units here.
const { span, gutterAfter, emu, LINE } = DOCX;
const TW_PER_MM = 1440 / 25.4;
const ROW_LINES = 7;
const W = Math.round((span(1, 1) / TW_PER_MM) * UNITS_PER_MM);
const H = Math.round(((ROW_LINES * LINE) / TW_PER_MM) * UNITS_PER_MM);
const CX = emu(span(1, 1));
const CY = emu(ROW_LINES * LINE);
const EM = 50;
const X = 30;
const BASELINE = Math.round(H / 2);
const TEXT = 'HHHHHH'; // one letter: 0.741 em, 37 units
const WIDE = 52;
const NARROW = 32;
const DY = 10;
const advances = (dx) => new Array(TEXT.length).fill(dx);
const FACE = 'Noto Sans';

const marks = (draw, dx) => [0, ...(dx ? [TEXT.length - 1] : [])]
  .flatMap((i) => [draw.moveTo(X + i * dx, 10), draw.lineTo(X + i * dx, H - 10)]);
const emfPicture = (dx = 0) => emf({
  width: W, height: H, handles: 2,
  records: [
    E.setBkMode(), E.setTextAlign(EMF_BASELINE),
    E.pen(1, 0, COLOR.accent), E.select(1), ...marks(E, dx),
    E.createFont({ ih: 2, height: -EM, face: FACE }), E.select(2),
    E.extTextOut(X, BASELINE, TEXT, dx ? advances(dx) : undefined),
  ],
});
const wmfPicture = (dy) => wmf({
  width: W, height: H, objects: 2,
  records: [
    M.setBkMode(), M.setTextAlign(TA_BASELINE),
    M.createPen(0, COLOR.accent), M.select(0), ...marks(M, WIDE),
    M.createFont({ height: -EM, charset: ANSI_CHARSET, pitchAndFamily: 0x22, face: FACE }), M.select(1),
    dy ? M.extTextOut(X, BASELINE, TEXT, { options: ETO_PDY, dx: advances(WIDE).flatMap((dx) => [dx, dy]) })
      : M.extTextOut(X, BASELINE, TEXT, { dx: advances(WIDE) }),
  ],
});
const PICTURES = [
  ['A. EMF, no Dx', 'natural spacing', 'emf', emfPicture()],
  ['B. EMF, wide Dx', 'the last H starts at the line', 'emf', emfPicture(WIDE)],
  ['C. EMF, narrow Dx', 'the last H starts at the line', 'emf', emfPicture(NARROW)],
  ['D. WMF, wide Dx', 'the last H starts at the line', 'wmf', wmfPicture(0)],
  ['E. WMF, Dy positive', 'each H higher than the last', 'wmf', wmfPicture(DY)],
  ['F. WMF, Dy negative', 'each H lower than the last', 'wmf', wmfPicture(-DY)],
].map(([title, note, ext, bytes], i) => ({ title, note, rId: `rId${3 + i}`, file: `media/image${i + 1}.${ext}`, bytes }));

function inline(id, { title, rId }) {
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${CX}" cy="${CY}"/>`
    + `<wp:docPr id="${id}" name="${title}"/>`
    + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
    + `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${title}"/><pic:cNvPicPr/></pic:nvPicPr>`
    + `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${CX}" cy="${CY}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
    + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
}
const colW = (c) => span(c, c) + gutterAfter(c);
const textP = (text, bold) => `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const row = (from) => '<w:tr>' + [1, 2, 3].map((c) => {
  const p = PICTURES[from + c - 1];
  return `<w:tc><w:tcPr><w:tcW w:w="${colW(c)}" w:type="dxa"/></w:tcPr>`
    + `<w:p><w:pPr><w:spacing w:line="${LINE}" w:lineRule="auto"/></w:pPr>${inline(from + c, p)}</w:p>${textP(p.title, true)}${textP(p.note)}<w:p/></w:tc>`;
}).join('') + '</w:tr>';
const TABLE = '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${colW(1) + colW(2) + colW(3)}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid>${[1, 2, 3].map((c) => `<w:gridCol w:w="${colW(c)}"/>`).join('')}</w:tblGrid>`
  + row(0) + row(3) + '</w:tbl>';

export default {
  id: 'docx-151',
  slug: 'metafile-text-advances',
  format: 'docx',
  title: 'Character advances of metafile text',
  covers: [
    'word/document.xml|a:blip@r:embed',
    'word/media/|*.emf',
    'word/media/|*.wmf',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-151',
      title: 'Metafile advances',
      verify: [
        'Verify: six letters H in every picture. The first and,',
        'in B-F, the last start at a vertical line. E rises',
        'and F falls from left to right.',
      ],
    }),
    { kind: 'raw', at: DOCX.rowLine(2), xml: TABLE },
  ], {
    ns: [R_NS, WP_NS, A_NS, PIC_NS],
    parts: Object.fromEntries(PICTURES.map((p) => [`word/${p.file}`, p.bytes])),
    rels: PICTURES.map((p) => [p.rId, 'image', p.file]),
    defaults: { emf: 'image/x-emf', wmf: 'image/x-wmf' },
  }),
};
