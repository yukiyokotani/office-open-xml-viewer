import { DOCX, FONT } from '../lib/grid.mjs';
import { A_NS } from '../lib/drawing.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { esc } from '../lib/xml.mjs';

// Punctuation compressed at the start of a line (w:topLinePunct, ECMA-376
// §17.3.1.43) in table cells, in a text box and beside tabs. 10pt Japanese
// text; each pair has topLinePunct on the first paragraph only.
//   A. Cells of a fixed table one column wide: the text wraps.
//   B. An AutoFit table: the first column is as wide as its text, so the
//      half cell taken off the bracket narrows it.
//   C. A bracket before a tab, a bracket behind a tab, and a number at a
//      right stop: the stops keep their places.
//   D. A text box one column wide.
const { colStart, colEnd, emu, GUTTER, LINE } = DOCX;
const colW = colEnd(1);
const INSET = Math.round(GUTTER / 2);
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}"/><w:sz w:val="20"/>`;
const TAB = '<w:r><w:tab/></w:r>';
const r = (text) => text.split('\t')
  .map((part) => part && `<w:r><w:rPr>${JA}</w:rPr><w:t xml:space="preserve">${esc(part)}</w:t></w:r>`).join(TAB);
const p = (text, top, pPr = '') => `<w:p><w:pPr>${top ? '<w:topLinePunct/>' : ''}${pPr}</w:pPr>${r(text)}</w:p>`;
const caption = (value) => ({ kind: 'p', style: 'caption', bold: true, lines: [value], before: 1, after: 1 });

const RULES = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((n) => `<w:${n} w:val="single" w:sz="8" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>';
const table = (type, widths, rows) => ({
  kind: 'raw',
  xml: `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${RULES}<w:tblLayout w:type="${type}"/>`
    + `<w:tblCellMar><w:left w:w="${INSET}" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>`
    + `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
    + rows.map((cells) => `<w:tr>${cells.map((cell, i) => `<w:tc><w:tcPr><w:tcW w:w="${type === 'fixed' ? widths[i] : 0}" w:type="${type === 'fixed' ? 'dxa' : 'auto'}"/></w:tcPr>${cell}</w:tc>`).join('')}</w:tr>`).join('')
    + '</w:tbl>',
});
const WRAP = '（用紙の寸法は幅と高さの順に書く）「縦横比は変わらない」';
const STOPS = `<w:tabs><w:tab w:val="left" w:pos="${colStart(2)}"/><w:tab w:val="right" w:pos="${colEnd(3)}"/></w:tabs>`;

const NS = [
  A_NS,
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
];
const BOX_H = 8 * LINE;
const BOX = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${emu(colW)}" cy="${emu(BOX_H)}"/>`
  + '<wp:docPr id="1" name="Text box 1"/><wp:cNvGraphicFramePr/>'
  + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>'
  + `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(colW)}" cy="${emu(BOX_H)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>`
  + `<wps:txbx><w:txbxContent>${p(WRAP, true)}${p(WRAP, false)}</w:txbxContent></wps:txbx>`
  + `<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="${emu(INSET)}" tIns="0" rIns="0" bIns="0" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr>`
  + '</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

export default {
  id: 'docx-168',
  slug: 'top-line-punctuation-places',
  format: 'docx',
  title: 'Line-start brackets in cells',
  covers: [
    'word/document.xml|w:pPr>w:topLinePunct',
    'word/document.xml|w:tc>w:p',
    'word/document.xml|w:tabs>w:tab',
    'word/document.xml|wps:txbx>w:txbxContent',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-168',
      title: 'Line-start brackets in cells',
      verify: [
        'Verify: the first text of each pair has its brackets half',
        'a cell further left at a line start. In B its column is',
        'half a cell narrower; in C the text at the stops lines up.',
      ],
    }),
    caption('A. Cells of a fixed table'),
    table('fixed', [colW, colW], [[p(WRAP, true), p(WRAP, false)]]),
    caption('B. AutoFit columns'),
    table('autofit', [colW, colW], [[p('（用紙の寸法）', true), p('次の列', false)]]),
    { kind: 'p', lines: [' '] },
    table('autofit', [colW, colW], [[p('（用紙の寸法）', false), p('次の列', false)]]),
    caption('C. Tabs'),
    { kind: 'raw', xml: p('（幅\t高さ）\t420', true, STOPS) + p('（幅\t高さ）\t420', false, STOPS) + p('\t（幅）', true, STOPS) + p('\t（幅）', false, STOPS) },
    caption('D. Text box'),
    { kind: 'raw', xml: `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>${BOX}</w:p>` },
  ], {
    ns: NS,
    settings: '<w:characterSpacingControl w:val="compressPunctuation"/>',
  }),
};
