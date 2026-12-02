import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';
import { NOTES_STYLES, fillerRuns, fnRef, notesParts, notesSettings, notesXml } from '../lib/notes-parts.mjs';

// Footnotes longer than the space under their reference (issues #2330,
// #2414, #2386). Five pages:
//   1    one column: note 2 has 100 one-line paragraphs; its head fills the
//        rest of page 1 and its tail continues on pages 2 and 3 under the
//        continuation separator. The continuationNotice story (id 1) is
//        printed where a note breaks.
//   2    two columns: a table in column 1 whose second row refers to note 3
//        while the tail of note 2 is still waiting; note 3 follows the tail.
//        No note id is referenced twice: Word (Mac and Windows) rejects a
//        document with a second w:footnoteReference to one note as corrupt.
//   3    two columns: the reference to note 4 (50 paragraphs) sits low in
//        column 2, so the head of note 4 fills what is left of the column
//        and the rest continues on page 4.
//   4-5  one column: a table of six rows, each 6 lines tall with a note
//        reference, breaks between rows to page 5; a continuous section of
//        two columns follows on page 5 with two more notes. Each note is
//        printed once, on the page of its reference.
// Where Word puts each split and how wide a note is in a two-column section
// is Word's decision: compare the Office PDF.
const { span, gutterAfter } = DOCX;
const COLS2 = { num: 2, space: gutterAfter(2) };
const BORDERS = { top: 4, left: 4, bottom: 4, right: 4, insideH: 4, insideV: 4 };

const cap = (text, extra = {}) => ({ kind: 'p', style: 'caption', runs: [run(text, '<w:b/>')], ...extra });
const para = (runs, extra = {}) => ({ kind: 'p', runs, ...extra });
const filler = (from, to, what, extra = {}) => para(fillerRuns(from, to, what), extra);
const cell = (runs) => ({ runs });
const long = (id, n, what) => [id, Array.from({ length: n }, (_, k) => `Note ${id}, paragraph ${k + 1} of ${n}: ${what}`)];

const NOTES = [
  long(2, 100, 'one paragraph of the long note referred to on page 1.'),
  [3, ['Note 3, from row 2 of the table on page 2, set while the tail of note 2 waits.']],
  long(4, 50, 'the head of this note fills column 2 of page 3.'),
  ...[5, 6, 7, 8, 9, 10].map((id) => [id, [`Note ${id}, from row ${id - 4} of the table on pages 4 and 5.`]]),
  [11, ['Note 11, from the two-column section on page 5.']],
  [12, ['Note 12, from the two-column section on page 5.']],
];
const NOTICE = 'The note continues on the next page.';
const extras = notesParts({ footnotes: notesXml('footnote', NOTES, { notice: NOTICE }) });

export default {
  id: 'docx-077',
  slug: 'long-notes',
  format: 'docx',
  title: 'Long notes',
  covers: [
    'word/document.xml|w:r>w:footnoteReference',
    'word/document.xml|w:tc>w:p',
    'word/document.xml|w:cols@w:num',
    'word/document.xml|w:br@w:type=column',
    'word/document.xml|w:type@w:val=continuous',
    'word/footnotes.xml|w:footnote@w:type=continuationSeparator',
    'word/footnotes.xml|w:footnote@w:type=continuationNotice',
    'word/footnotes.xml|w:r>w:continuationSeparator',
    'word/settings.xml|w:footnotePr>w:footnote',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-077',
      title: 'Long notes',
      verify: [
        'Verify: note 2 runs from page 1 over pages 2-3 under the',
        'continuation separator; note 3 from the table follows',
        'that tail; every note of the table on pages 4-5 prints once.',
      ],
    }),
    cap('A. One column: note 2 has 100 paragraphs and continues on the following pages.', { at: DOCX.rowLine(2), before: 0 }),
    para([run('This paragraph refers to the long note 2'), fnRef(2), run('.')], { before: 1 }),
    filler(14, 24, 'body text on page 1 above the head of note 2.', { before: 1 }),
    { kind: 'section', type: 'nextPage', cols: COLS2 },
    cap('B. Two columns, while the tail of note 2 waits.', { after: 1 }),
    {
      kind: 'table', grid: [span(1, 1), span(2, 2)], borders: BORDERS,
      rows: [
        { lines: 3, cells: [cell([run('Row 1')]), cell([run('No reference')])] },
        { lines: 3, cells: [cell([run('Row 2: note 3'), fnRef(3)]), cell([run('Note reference in a row')])] },
        { lines: 3, cells: [cell([run('Row 3')]), cell([run('No reference')])] },
      ],
    },
    para([run('Note 3 waits behind the tail of note 2.')], { before: 1 }),
    cap('C. The reference to note 4 sits low in column 2.', { pageBreakBefore: true }),
    filler(2, 12, 'column 1 on page 3.'),
    filler(1, 30, 'column 2 above the reference to note 4.', { columnBreakBefore: true }),
    para([run('Note 4 starts here'), fnRef(4), run('.')]),
    { kind: 'section', type: 'nextPage' },
    cap('D. One column: a table whose rows carry note references breaks to page 5.'),
    filler(2, 12, 'body text above the table on page 4.', { before: 1, after: 1 }),
    {
      kind: 'table', grid: [span(1, 1), span(2, 4)], borders: BORDERS,
      rows: [5, 6, 7, 8, 9, 10].map((id) => ({
        lines: 6,
        cells: [cell([run(`Row ${id - 4}`)]), cell([run(`Six lines tall; refers to note ${id}`), fnRef(id)])],
      })),
    },
    para([run('The table ends above this paragraph; a two-column section follows.')], { before: 1 }),
    { kind: 'section', type: 'continuous', cols: COLS2 },
    para([run('Column text with note 11'), fnRef(11), run('.')]),
    para([run('Column text with note 12'), fnRef(12), run('.')], { columnBreakBefore: true }),
  ], {
    styles: NOTES_STYLES,
    settings: notesSettings({ notice: true }),
    ...extras,
  }),
};
