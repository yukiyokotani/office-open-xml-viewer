import { DOCX, FONT } from '../lib/grid.mjs';
import { W, docxPackage, header, run } from '../lib/docx.mjs';
import { p } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// A closing mark at the end of a line on a document grid (w:docGrid
// w:type="linesAndChars", ECMA-376 §17.6.5), compatibility mode 14. The cells
// are widened (w:charSpace) so that a line holds fifty characters and half of
// one more.
//   A. One mark after the fiftieth character hangs past the line end.
//   B. Of two marks none hangs: the fiftieth character moves down with them.
//   C. Two spaces after a mark that hangs start no line.
//   D. Nor do they before further text.
// E. A continuous section that restarts its page numbers (w:pgNumType
// w:start) and opens with a page break restarts on the page the break stands
// on, so its text takes the second number.
const SETTINGS = `${XML_DECL}<w:settings ${W}><w:characterSpacingControl w:val="doNotCompress"/><w:compat>`
  + '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/>'
  + '</w:compat></w:settings>';
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}" w:hint="eastAsia"/>`;
const CELL_PT = DOCX.span(1, 4) / 20 / 50.5;
const CHAR_SPACE = Math.round((CELL_PT - 9) * 4096);
const raw = (xml) => ({ kind: 'raw', xml, height: NaN });
const ja = (text) => raw(p('', run(text, JA)));
const label = (text) => ({ kind: 'p', style: 'caption', bold: true, before: 1, lines: [text], height: NaN });
const FIFTY = '一行に五十字を並べるとき、終わりの字の次に来る約物がどこに立つかを、この四つの例で順に見せるための文';
const page = (text) => raw(p('', run(text) + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
  + '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>0</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'));

export default {
  id: 'docx-187',
  slug: 'line-end-marks-restart',
  format: 'docx',
  title: 'Marks at a line end and a page number restart',
  covers: [
    'word/document.xml|w:docGrid@w:type=linesAndChars',
    'word/document.xml|w:pgNumType@w:start',
    'word/document.xml|w:br@w:type=page',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-187',
      title: 'Marks at a line end',
      verify: [
        'Verify: one mark hangs in A, C and D, none in B;',
        'no empty line in C; the text of D goes on at the',
        'line start; page 2 has the number 51.',
      ],
    }),
    { kind: 'section', type: 'continuous', docGrid: `<w:docGrid w:type="linesAndChars" w:linePitch="${DOCX.LINE}" w:charSpace="${CHAR_SPACE}"/>` },
    label('A. One closing mark'),
    ja(`${FIFTY}。`),
    label('B. Two closing marks'),
    ja(`${FIFTY}。）`),
    label('C. Two spaces after the mark'),
    ja(`${FIFTY}。  `),
    label('D. Two spaces and text after the mark'),
    ja(`${FIFTY}。  次の文。`),
    label('E. The next section restarts at 50 and opens with a page break'),
    page('This page has the number '),
    { kind: 'p', lines: ['The last text of the section.'], height: NaN },
    { kind: 'section', type: 'continuous', pgNumType: '<w:pgNumType w:start="50"/>' },
    raw(p('', '<w:r><w:br w:type="page"/></w:r>')),
    page('This page has the number '),
  ], { parts: { 'word/settings.xml': SETTINGS } }),
};
