import { DOCX, FONT } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, W, docxPackage, header, run } from '../lib/docx.mjs';
import { inlineShape, p, spacing } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// Where an aligned line stands (w:jc, ECMA-376 §17.18.44), compatibility mode
// 14. The text of every example runs from column 2 to the end of column 3.
//   A. A shape in the line (wp:inline) one column wide: it stands in the
//      middle, at the right and at the left.
//   B. A shape three columns wide, wider than the text: all three start at
//      column 2 and end at the end of column 4.
//   C. A distributed line of one character stands in the middle; two
//      characters stand at both ends.
const { LINE, LIVE_W, colEnd, colStart, emu, span } = DOCX;
const SETTINGS = `${XML_DECL}<w:settings ${W}><w:compat>`
  + '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/>'
  + '</w:compat></w:settings>';
const JA = `<w:rFonts w:ascii="${FONT.eastAsia}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.eastAsia}" w:hint="eastAsia"/>`;
const BAND = `<w:ind w:left="${colStart(2)}" w:right="${LIVE_W - colEnd(3)}"/>`;
const raw = (xml) => ({ kind: 'raw', xml, height: NaN });
const line = (jc, content) => raw(p(`${spacing(2 * LINE, 'exact')}${BAND}<w:jc w:val="${jc}"/>`, content));
const label = (text) => ({ kind: 'p', style: 'caption', bold: true, before: 1, lines: [text], height: NaN });
const shapes = (first, columns) => ['center', 'right', 'left'].map((jc, i) => line(jc, inlineShape({
  id: first + i, cx: emu(span(2, 1 + columns)), cy: emu(LINE),
})));

export default {
  id: 'docx-188',
  slug: 'wide-lines-lone-character',
  format: 'docx',
  title: 'Aligned lines wider than their text width',
  covers: [
    'word/document.xml|w:jc@w:val=center',
    'word/document.xml|w:jc@w:val=right',
    'word/document.xml|w:jc@w:val=distribute',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-188',
      title: 'Wide aligned lines',
      verify: [
        'Verify: A middle, right, left of columns 2 and 3;',
        'B all three from column 2 to the end of column 4;',
        'C one character in the middle, two at both ends.',
      ],
    }),
    label('A. One column wide: centre, right, left'),
    ...shapes(1, 1),
    label('B. Three columns wide: centre, right, left'),
    ...shapes(4, 3),
    label('C. Distributed: one character, two characters'),
    line('distribute', run('４', JA)),
    line('distribute', run('４５', JA)),
  ], { ns: [R_NS, WP_NS, A_NS, WPS_NS, MC_NS], parts: { 'word/settings.xml': SETTINGS } }),
};
