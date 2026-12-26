import { DOCX } from '../lib/grid.mjs';
import { W, docxPackage, header, run } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// A Latin full stop or comma at the line end in compatibility mode 14, in a
// document whose default East Asian font is a Japanese one (w:overflowPunct,
// ECMA-376 §17.3.1.21, is on by default). There the mark hangs past the text
// limit (docx-099 has mode 15, where it does not). An accented letter and a
// curly apostrophe take the high-ANSI font slot (§17.3.2.26), the letters
// beside them the ASCII slot; the word must hang its mark all the same.
// Each row sets seven groups in grid columns 1-2, the last one the word under
// test. Character spacing (w:spacing) on the first space moves the rest, so
// the mark ends at the same distance from the limit in each group of rows:
//   row 1: 1.5 pt inside the limit;
//   rows 2-4: the mark crosses the limit, the word itself still fits;
//   row 5: the word no longer fits either and starts the second line.
// Spaces keep their width: w:characterSpacingControl is absent.

// Advances of the corpus Latin face in 1/1000 em. No run has w:kern, so no
// pair is kerned.
const ADVANCE = { H: 741, ' ': 260, '.': 268, ',': 268, é: 564, '’': 175 };
const SIZE_PT = DOCX.TYPE.text.sz / 2;
const widthOf = (text) => ([...text].reduce((sum, ch) => sum + ADVANCE[ch], 0) * SIZE_PT * 20) / 1000;
const FIELD = DOCX.colEnd(2);
/** Limit minus mark edge per row, in twips; the mark is about 48 twips wide. */
const OFFSETS = [30, -14, -24, -34, -62];
const LEAD = 'HHHH '.repeat(6);

const row = (word, jc) => (offset, index) => ({
  kind: 'raw',
  height: NaN,
  xml: `<w:p><w:pPr><w:ind w:right="${DOCX.LIVE_W - FIELD}"/>${jc ? `<w:jc w:val="${jc}"/>` : ''}</w:pPr>`
    + run('HHHH')
    + run(' ', `<w:spacing w:val="${Math.round(FIELD - offset - widthOf(LEAD + word))}"/>`)
    + run(`${LEAD.slice(5)}${word} ${String(index + 1).repeat(4)}`)
    + '</w:p>',
});
const GROUPS = [
  ['A. Plain word, full stop', 'HHHH.'],
  ['B. Accented letter inside the word, full stop', 'HéHH.'],
  ['C. Accented letter at the end of the word, comma', 'HHHé,'],
  ['D. Curly apostrophe, full stop, justified', 'H’HHH.', 'both'],
];
const caption = (text) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1 });

export default {
  id: 'docx-181',
  slug: 'accented-line-end-marks-mode-14',
  format: 'docx',
  title: 'Accented words at the line end, mode 14',
  covers: [
    'word/document.xml|w:rPr>w:spacing',
    'word/document.xml|w:jc@w:val=both',
    'word/settings.xml|w:compat>w:compatSetting',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-181',
      title: 'Accented words, mode 14',
      verify: [
        'Verify: in every group rows 1 to 4 keep seven words',
        'on the first line, the marks of 2 to 4 past the limit;',
        'row 5 starts its second line with the seventh.',
      ],
    }),
    ...GROUPS.flatMap(([title, word, jc]) => [caption(title), ...OFFSETS.map(row(word, jc))]),
  ], {
    parts: {
      'word/settings.xml': `${XML_DECL}<w:settings ${W}><w:compat>`
        + '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/>'
        + '</w:compat></w:settings>',
    },
  }),
};
