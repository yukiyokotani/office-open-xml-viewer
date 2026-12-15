import { DOCX } from '../lib/grid.mjs';
import { A_NS, PIC_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../lib/docx.mjs';
import { DEFAULT_CHARSET, R, SYMBOL_CHARSET, TA_BASELINE, UNITS_PER_MM, wmf } from '../lib/wmf.mjs';

// Windows Metafile text under DEFAULT_CHARSET (MS-WMF 2.1.1.5). Every
// picture is one grid column by nine baselines and plays one text record
// of the bytes "a+b=g" (61 2B 62 3D 67) in a font whose FaceName and
// CharSet the caption names. DEFAULT_CHARSET names no code page of its own:
// the font realizes in its own character set, so a symbol-encoded face
// (Symbol) plays the bytes as symbol codes (α+β=γ) under CharSet 1 exactly
// as under SYMBOL_CHARSET, and a Unicode face plays them as ANSI text.
// Logical units are 0.1 mm (37.5 × 38.1 mm = 375 × 381 units).
const { span, gutterAfter, emu, LINE } = DOCX;
const TW_PER_MM = 1440 / 25.4;
const W = Math.round((span(1, 1) / TW_PER_MM) * UNITS_PER_MM);
const H = Math.round(((9 * LINE) / TW_PER_MM) * UNITS_PER_MM);
const CX = emu(span(1, 1));
const CY = emu(9 * LINE);
const EM = 80; // 8 mm em height
const X = Math.round(W / 8);
const BASELINE = Math.round(H / 2);
const TEXT = 'a+b=g';

const picture = (face, charset, pitchAndFamily, draw) => wmf({
  width: W, height: H, objects: 1,
  records: [
    R.setBkMode(), R.setTextAlign(TA_BASELINE),
    R.createFont({ height: -EM, charset, pitchAndFamily, face }), R.select(0),
    draw(X, BASELINE, TEXT),
    R.remove(0),
  ],
});
// FF_ROMAN | VARIABLE_PITCH for Symbol, FF_SWISS | VARIABLE_PITCH for Noto Sans.
const PICTURES = [
  ['A. Symbol, CharSet 2', 'SYMBOL_CHARSET, ExtTextOut: α+β=γ', picture('Symbol', SYMBOL_CHARSET, 0x12, R.extTextOut)],
  ['B. Symbol, CharSet 1', 'DEFAULT_CHARSET, ExtTextOut: α+β=γ', picture('Symbol', DEFAULT_CHARSET, 0x12, R.extTextOut)],
  ['C. Symbol, CharSet 1', 'DEFAULT_CHARSET, TextOut: α+β=γ', picture('Symbol', DEFAULT_CHARSET, 0x12, R.textOut)],
  ['D. Noto Sans, CharSet 1', 'DEFAULT_CHARSET, ExtTextOut: a+b=g', picture('Noto Sans', DEFAULT_CHARSET, 0x22, R.extTextOut)],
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
const ROW = '<w:tr>'
  + [1, 2, 3, 4].map((c, i) => {
    const p = PICTURES[i];
    return cell(c, `<w:p><w:pPr><w:spacing w:line="${LINE}" w:lineRule="auto"/></w:pPr>${inline(1 + i, p)}</w:p>${textP(p.title, true)}${textP(p.note)}`);
  }).join('') + '</w:tr>';
const TABLE = '<w:tbl><w:tblPr>'
  + `<w:tblW w:w="${DOCX.LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid>${[1, 2, 3, 4].map((c) => `<w:gridCol w:w="${colW(c)}"/>`).join('')}</w:tblGrid>`
  + ROW
  + '</w:tbl>';

export default {
  id: 'docx-116',
  slug: 'wmf-default-charset',
  format: 'docx',
  title: 'WMF text under DEFAULT_CHARSET',
  covers: [
    'word/document.xml|a:blip@r:embed',
    'word/media/|*.wmf',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-116',
      title: 'WMF text under DEFAULT_CHARSET',
      verify: [
        'Verify: each WMF plays the bytes "a+b=g" in the font named below',
        'it; Symbol draws α+β=γ under CharSet 1 as under CharSet 2, and',
        'Noto Sans under CharSet 1 draws a+b=g. No picture is blank.',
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
