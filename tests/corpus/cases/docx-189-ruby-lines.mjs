import { DOCX, FONT, LANG } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS, wpsShape } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header, run } from '../lib/docx.mjs';
import { p } from '../lib/wml.mjs';

// The height of the lines beside a line with ruby (w:ruby, ECMA-376
// §17.3.3.25). Every paragraph has four lines of 25 characters and ruby in the
// second one only: 4.5 pt raised 9 pt in A to D, 9 pt raised 18 pt in E.
//   A. In the body, B. in a table cell and C. in a text box: the second line
//      is higher, the others keep the distance of a paragraph without ruby.
//   D. On a document grid of 24 pt the ruby fits its line: four equal lines.
//   E. The larger ruby does not: its line takes two cells.
const { LINE, LIVE_W, colEnd, colStart, emu, span } = DOCX;
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}" w:hint="eastAsia"/>`;
const ruby = (sz, raise) => '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/>'
  + `<w:hps w:val="${sz}"/><w:hpsRaise w:val="${raise}"/><w:hpsBaseText w:val="18"/><w:lid w:val="${LANG.eastAsia}"/></w:rubyPr>`
  + `<w:rt><w:r><w:rPr>${JA}<w:sz w:val="${sz}"/></w:rPr><w:t>ぎょう</w:t></w:r></w:rt>`
  + `<w:rubyBase><w:r><w:rPr>${JA}</w:rPr><w:t>二行</w:t></w:r></w:rubyBase></w:ruby></w:r>`;
const text = (sz, raise) => run('この段落の一行目には読み仮名がなく行の間はふつうの幅になる', JA) + ruby(sz, raise)
  + run('目にだけ小さな読み仮名があるのでその行だけが高くなり三行目と四行目はまた一行目と同じ間で並ぶことを確かめるための文章です', JA);
const HALF = `<w:ind w:right="${LIVE_W - colEnd(2)}"/>`;
const SINGLE = `<w:spacing w:line="${LINE}" w:lineRule="auto"/>`;
const raw = (xml) => ({ kind: 'raw', xml, height: NaN });
const label = (value) => ({ kind: 'p', style: 'caption', bold: true, before: 1, lines: [value], height: NaN });
const CELL = `<w:tbl><w:tblPr><w:tblW w:w="${span(1, 2)}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${span(1, 2)}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${span(1, 2)}" w:type="dxa"/></w:tcPr>`
  + `${p(SINGLE, text(9, 18))}</w:tc></w:tr></w:tbl>`;
const BOX = wpsShape({
  id: 1, x: emu(colStart(3)), y: 0, cx: emu(span(3, 4)), cy: emu(9 * LINE),
  text: p('<w:pStyle w:val="Caption"/>', run('C. In a text box', '<w:b/>')) + p(SINGLE, text(9, 18)),
});

export default {
  id: 'docx-189',
  slug: 'ruby-lines',
  format: 'docx',
  title: 'Lines beside a line with ruby',
  covers: [
    'word/document.xml|w:r>w:ruby',
    'word/document.xml|w:tc>w:p',
    'word/document.xml|w:txbxContent>w:p',
    'word/document.xml|w:docGrid@w:type=lines',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-189',
      title: 'Lines beside ruby',
      verify: [
        'Verify: ruby in the second line of each paragraph;',
        'A to C only that line is higher; D four lines at',
        'equal distances; E that line takes two cells.',
      ],
    }),
    raw(p(`<w:pStyle w:val="Caption"/><w:spacing w:before="${LINE}"/>`, BOX + run('A. In the body', '<w:b/>'))),
    raw(p(SINGLE + HALF, text(9, 18))),
    label('B. In a table cell'),
    raw(CELL),
    { kind: 'p', before: 1, lines: ['The lines below stand on a document grid of 24 pt.'], height: NaN },
    { kind: 'section', type: 'continuous', docGrid: `<w:docGrid w:type="lines" w:linePitch="${2 * LINE}"/>` },
    label('D. On a grid, ruby that fits'),
    raw(p(SINGLE + HALF, text(9, 18))),
    label('E. On a grid, ruby that does not fit'),
    raw(p(SINGLE + HALF, text(18, 36))),
  ], { ns: [R_NS, WP_NS, A_NS, WPS_NS, MC_NS] }),
};
