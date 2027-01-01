import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { NOTE_PARTS, NOTE_STYLES, footnotesXml, noteRef } from '../lib/notegrid.mjs';
import { p, r } from '../lib/wml.mjs';

// A paragraph whose lines stay together (w:keepLines, ECMA-376 §17.3.1.14)
// with footnote references on two of its lines, near the end of the first of
// two columns. The lines alone fit below the filler; with the notes they do
// not. Word was not measured (#2654 fixed an error of the library here): the
// PDF shows the column of the paragraph and of its notes.
const { LINES } = DOCX;
const PARA_LINES = 6;
const FILL = LINES - PARA_LINES - 2;
const BREAK = '<w:r><w:br/></w:r>';
const KEPT = Array.from({ length: PARA_LINES }, (_, i) => r(`Kept, line ${i + 1} of ${PARA_LINES}`)
  + (i === 1 ? noteRef(1) : i === 4 ? noteRef(2) : '')).join(BREAK);

export default {
  id: 'docx-148',
  slug: 'keep-lines-two-footnotes',
  format: 'docx',
  title: 'Kept lines with two footnotes in columns',
  covers: [
    'word/document.xml|w:pPr>w:keepLines',
    'word/document.xml|w:r>w:footnoteReference',
    'word/document.xml|w:cols@w:num',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-148',
      title: 'Kept lines, two notes',
      verify: [
        `Verify (page 2): the ${PARA_LINES} kept lines are in one column and`,
        'both notes are at the foot of the page. Under which',
        'column each note is: compare the PDF.',
      ],
    }),
    { kind: 'section', type: 'nextPage', cols: { num: 2, space: DOCX.GUTTER } },
    ...Array.from({ length: FILL }, (_, i) => ({ kind: 'p', text: `Filler, line ${i + 1} of ${FILL}.` })),
    { kind: 'raw', xml: p('<w:keepLines/>', KEPT) },
    { kind: 'p', text: 'This sentence follows the kept lines.' },
  ], {
    styles: NOTE_STYLES,
    parts: {
      'word/footnotes.xml': footnotesXml([
        [1, 'Note 1, first paragraph.', 'Note 1, second paragraph.'],
        [2, 'Note 2, first paragraph.', 'Note 2, second paragraph.'],
      ]),
    },
    ...NOTE_PARTS,
  }),
};
