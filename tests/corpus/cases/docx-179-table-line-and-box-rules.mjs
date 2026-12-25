import { COLOR, DOCX, OUTLINED_INSET } from '../lib/grid.mjs';
import { A_NS, MC_NS, PIC_NS, WPS_NS, WP_NS, inlinePicture, wpsShape } from '../lib/drawing.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { ORIENT_PNG, VML_NS, p, r, spacing } from '../lib/wml.mjs';

// Places where the text of ECMA-376 leaves the geometry open and Word gives
// it (each names the compatibility rule of the renderer):
//   A. The room a table border of several lines takes (§17.4.66,
//      word-table-compound-border-band).
//   B. The borders of the corner cells of a table style (§17.7.6,
//      word-table-corner-cell-borders).
//   C. A percentage table width above 100% (§17.4.63, word-table-percent-width).
//   D. w:wordWrap off in Latin text (§17.3.1.45, word-wrap-off-character-breaks).
//   E. Justified words with a hyphen at the line end
//      (word-justified-interword-compression).
//   F. The line of a VML horizontal rule (Part 4 §19.1.2,
//      word-vml-horizontal-rule-line-box).
//   G. An unwrapped text box is as wide as its text
//      (word-unwrapped-text-box-extent).
//   H. Text in the text rectangle of a preset shape (§20.1.9.22), flipped.
//   I. Punctuation of vertical justified Japanese text gives way only to keep
//      a character on the line (word-mode15-justified-punctuation-on-demand).
//   J. A paragraph of one picture that overflows to a new page loses its
//      space before (word-automatic-paragraph-top-spacing).
//   K. A frame with w:y and no w:vAnchor counts from the top margin
//      (§17.3.1.11, word-frame-placement-defaults).
const { LINE, colStart, colEnd, span, emu, rowLine } = DOCX;
let nextId = 1;
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, ...extra });
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const at = (c1, c2 = c1) => `<w:ind w:left="${colStart(c1)}" w:right="${DOCX.LIVE_W - colEnd(c2)}"/>`;
const border = (edge, val, sz) => `<w:${edge} w:val="${val}" w:sz="${sz}" w:space="0" w:color="${COLOR.ink}"/>`;
const EDGES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];

const table = ({ rows, widths, style = '', borders = '', look = '0000', w = widths.reduce((a, b) => a + b, 0), type = 'dxa' }) =>
  `<w:tbl><w:tblPr>${style ? `<w:tblStyle w:val="${style}"/>` : ''}<w:tblW w:w="${w}" w:type="${type}"/>`
  + `${borders ? `<w:tblBorders>${borders}</w:tblBorders>` : ''}<w:tblLayout w:type="fixed"/>`
  + `<w:tblCellMar><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="${look}"/></w:tblPr>`
  + `<w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>`
  + `${rows.map((cells) => `<w:tr>${cells.map((text, i) => `<w:tc><w:tcPr><w:tcW w:w="${widths[i]}" w:type="dxa"/></w:tcPr>${p('', r(text))}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
const ruled = (val, sz) => table({
  widths: [span(1, 1), span(1, 1)], borders: EDGES.map((edge) => border(edge, val, sz)).join(''),
  rows: [[`${val} ${sz / 8} pt`, 'second'], ['next row', 'second']],
});

const conditional = (type, tcPr) => `<w:tblStylePr w:type="${type}"><w:rPr><w:b/></w:rPr><w:tcPr><w:tcBorders>${tcPr}</w:tcBorders></w:tcPr></w:tblStylePr>`;
const STYLES = '<w:style w:type="table" w:styleId="RowBeforeColumn"><w:name w:val="Row before column"/><w:tblPr/>'
  + conditional('firstRow', `<w:top w:val="nil"/><w:left w:val="nil"/>${border('bottom', 'single', 18)}<w:right w:val="nil"/>`)
  + conditional('lastRow', `${border('top', 'single', 18)}<w:right w:val="nil"/>`)
  + conditional('firstCol', `<w:top w:val="nil"/><w:bottom w:val="nil"/>${border('right', 'single', 18)}`)
  + '</w:style>';

const outline = `<a:ln w="12700"><a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill></a:ln>`;
const line = (text, jc = '') => p(jc ? `<w:jc w:val="${jc}"/>` : '', r(text));
const box = ({ col, cols = 1, lines, text, ...rest }) => wpsShape({
  id: nextId++, x: emu(colStart(col)), y: 0, cx: emu(span(1, cols)), cy: emu(lines * LINE), outline, text,
  insets: [OUTLINED_INSET, 0, OUTLINED_INSET, 0], ...rest,
});
const boxes = (shapes, lines) => [
  { kind: 'p', lines: [''], runs: shapes, height: 1 },
  { kind: 'p', lines: Array(lines - 1).fill(''), height: lines - 1 },
];

const rule = `<w:r><w:pict><v:rect id="_x0000_i1025" style="width:0;height:3pt" o:hrstd="t" o:hrnoshade="t" o:hr="t" fillcolor="#${COLOR.ink}" stroked="f"/></w:pict></w:r>`;
const auto = (text) => p(spacing(LINE, 'auto'), r(text));
const WORDS = 'Many of the fine old maps out in the tower are a hand-painted copy of a sheet that nobody has seen for years.';
const TOKEN = 'See Donaudampfschifffahrtsgesellschaft 0123456789-0123456789-0123456789 and https://example.com/a/path.';
const TATE = '春の山道を歩くと、鳥の声が聞こえ、川の音も近い。「もう少し先だ」と案内の人が言い、皆は黙ってうなずいた。橋を渡ると、道は二つに分かれる。';

const parts = () => {
  nextId = 1;
  return docxPackage([
    ...header({
      id: 'docx-179',
      title: 'Lines, tables and boxes',
      verify: [
        'Verify: each caption tells what its sample shows.',
        'The frame K, in column 4, stands one line below',
        'the top margin.',
      ],
    }),
    {
      kind: 'raw', height: 0,
      xml: p(`<w:pStyle w:val="Caption"/><w:framePr w:w="${span(1, 1)}" w:wrap="around" w:hAnchor="margin" w:x="${colStart(4)}" w:y="${LINE}"/>`,
        r('K. Frame with w:y of one line')),
    },
    caption('A. Compound borders: every line and gap adds to the rows', { at: rowLine(2), before: 0 }),
    raw(ruled('double', 12)),
    caption('Triple'),
    raw(ruled('triple', 6)),
    caption('B. Style borders: no rule beside the head of column 1; the last row has its top rule in full'),
    raw(table({
      widths: [span(1, 1), span(1, 1), span(1, 1)], style: 'RowBeforeColumn', look: '04E0',
      rows: [['Head', 'Head', 'Head'], ['Row 1', 'cell', 'cell'], ['Row 2', 'cell', 'cell'], ['Total', 'cell', 'cell']],
    })),
    caption('C. Width 110%: past the right margin'),
    raw(table({ widths: [span(1, 4)], w: 5500, type: 'pct', borders: EDGES.map((edge) => border(edge, 'single', 4)).join(''), rows: [['110%']] })),
    caption('D. Word wrap off: every line is full; below, on: words stay whole'),
    raw(p(`<w:wordWrap w:val="0"/>${at(1, 2)}`, r(TOKEN))),
    raw(p(at(1, 2), r(TOKEN))),
    caption('E. Justified: "hand-" ends the first line, its spaces are narrowed for it'),
    raw(p(`${at(1, 2)}<w:jc w:val="both"/>`, r(WORDS))),
    caption('F. Rule in a line as high as a text line; between words it stands 2.5 pt clear', { pageBreakBefore: true, before: 0 }),
    raw(auto('Text above')),
    raw(p(spacing(LINE, 'auto'), rule)),
    raw(auto('Text below')),
    raw(p(spacing(LINE, 'auto'), r('Before') + rule + r('After'))),
    caption('G. No wrap: each box is as wide as its longest line'),
    ...boxes([
      box({ col: 1, lines: 2, text: line('Short') + line('centred', 'center'), bodyWrap: 'none' }),
      box({ col: 2, lines: 2, text: line('This line is longer than its box') + line('right', 'right'), bodyWrap: 'none' }),
    ], 3),
    caption('H. Text inside the text rectangle of its shape: ellipse, pentagon; turned over, a triangle\'s text leaves the outline'),
    ...boxes([
      box({ col: 1, lines: 6, prst: 'ellipse', text: line('Text within the ellipse'), insets: [0, 0, 0, 0] }),
      box({ col: 2, lines: 6, prst: 'homePlate', text: line('at the right edge', 'right'), insets: [0, 0, 0, 0] }),
      box({ col: 3, lines: 6, prst: 'triangle', text: line('text upside'), insets: [0, 0, 0, 0], flipV: true }),
    ], 7),
    caption('I. Vertical justified text: marks keep their cells'),
    ...boxes([box({
      col: 1, cols: 2, lines: 15, vert: 'eaVert', text: p('<w:jc w:val="both"/>', r(TATE, '<w:lang w:eastAsia="ja-JP"/>')),
      insets: [0, OUTLINED_INSET, 0, OUTLINED_INSET],
    })], 16),
    caption('J. The picture on the next page starts at its top margin'),
    { kind: 'raw', height: NaN, xml: p(`<w:spacing w:before="${2 * LINE}" w:line="${LINE}" w:lineRule="auto"/>`, inlinePicture({
      id: 90, name: 'Picture', rId: 'rId3', cx: emu(span(1, 2)), cy: emu(24 * LINE),
    })) },
  ], {
    ns: [A_NS, WP_NS, WPS_NS, MC_NS, PIC_NS, ...VML_NS, 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'],
    styles: STYLES,
    settings: '<w:characterSpacingControl w:val="compressPunctuation"/>',
    parts: { 'word/media/image1.png': ORIENT_PNG.bytes ?? ORIENT_PNG },
    rels: [['rId3', 'image', 'media/image1.png']],
    defaults: { png: 'image/png' },
  });
};

export default {
  id: 'docx-179',
  slug: 'table-line-and-box-rules',
  format: 'docx',
  title: 'Geometry of table borders, frames, lines and text boxes',
  covers: [
    'word/document.xml|w:tblBorders>w:insideH',
    'word/document.xml|w:tblW@w:type=pct',
    'word/document.xml|w:pPr>w:wordWrap',
    'word/document.xml|w:pPr>w:framePr',
    'word/document.xml|v:rect@o:hr=t',
    'word/document.xml|wps:bodyPr@wrap=none',
    'word/document.xml|wps:bodyPr@vert=eaVert',
    'word/document.xml|a:prstGeom@prst=ellipse',
    'word/document.xml|a:prstGeom@prst=homePlate',
    'word/document.xml|a:prstGeom@prst=triangle',
    'word/document.xml|a:xfrm@flipV',
    'word/styles.xml|w:style>w:tblStylePr',
    'word/settings.xml|w:characterSpacingControl@w:val=compressPunctuation',
  ],
  parts,
};
