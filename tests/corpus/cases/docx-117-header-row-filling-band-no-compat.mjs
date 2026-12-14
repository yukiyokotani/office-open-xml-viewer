import { DOCX } from '../lib/grid.mjs';
import { W, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// A repeated header row (w:tblHeader, ECMA-376 §17.4.49) as tall as the
// page band: 60 lines on pages of 60, above rows of 2, 4 and 1 lines. The
// specification does not say where a row goes when the repeated header row
// leaves it no room. The settings part states no compatibility mode.
// Expected in Word, from controls on a smaller page (#2505) and not yet
// verified for this file (its Office reference PDFs are pending): the
// header row fills page 2; every later page repeats it and holds one row
// below it, whole and unclipped, past the bottom margin; the sentence after
// the table is on a page of its own after row 3. The renderer does not
// place it so yet: without a compatibility mode it keeps its earlier
// pagination until that placement is modelled (word-over-band-cell-unit
// covers mode 15 only).
const { LINES, LIVE_W } = DOCX;

const tr = (trPr, content) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}`
  + `<w:tc><w:tcPr><w:tcW w:w="${LIVE_W}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
const lines = (name, count) => Array.from({ length: count }, (_, i) => p('', r(`${name}, line ${i + 1} of ${count}`))).join('');
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="${LIVE_W}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
  + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
  + `<w:tblGrid><w:gridCol w:w="${LIVE_W}"/></w:tblGrid>`
  + tr('<w:tblHeader/>', lines('Header row', LINES))
  + tr('', lines('Row 1', 2))
  + tr('', lines('Row 2', 4))
  + tr('', lines('Row 3', 1))
  + '</w:tbl>';

export default {
  id: 'docx-117',
  slug: 'header-row-filling-band-no-compat',
  format: 'docx',
  title: 'Repeated header row as tall as the page band, no compatibility mode',
  covers: [
    'word/document.xml|w:trPr>w:tblHeader',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-117',
      title: 'Header row filling the band (no compat mode)',
      verify: [
        `Verify: the ${LINES}-line header row fills page 2.`,
        'Pages 3-5 repeat it, each with one row below it',
        'past the bottom margin; the sentence after the',
        'table is alone on page 6.',
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', xml: TABLE },
    { kind: 'p', lines: ['This sentence follows the table.'] },
  ], {
    parts: {
      'word/settings.xml': `${XML_DECL}<w:settings ${W}/>`,
    },
  }),
};
