import { DOCX } from '../lib/grid.mjs';
import { docxPackage, headerSection } from '../lib/docx.mjs';

// A section of two columns, its text in column 1 only, followed by a section
// of one full-width column that starts with w:type w:val="nextColumn"
// (ECMA-376 §17.18.77: the section begins in the following column on the
// page). The one column of the incoming section is not the second column of
// the outgoing one, so there is no following column for it on this page
// (#2620).
// Expected, not yet verified in Word (the Office reference PDFs are
// pending): the layout completes and no text is lost. This library starts
// the one-column section at the top of page 2, as it starts a nextColumn
// section from the last column of a page.
const COLS = { num: 2, space: DOCX.gutterAfter(2) };

export default {
  id: 'docx-126',
  slug: 'next-column-into-one-column',
  format: 'docx',
  title: 'nextColumn section into one column',
  covers: [
    'word/document.xml|w:type@w:val=nextColumn',
    'word/document.xml|w:sectPr>w:cols',
  ],
  parts: () => docxPackage([
    ...headerSection({
      id: 'docx-126',
      title: 'nextColumn section',
      verify: [
        'Verify: section 2 has two columns, its text in',
        'column 1. Section 3, one column, starts with a',
        'nextColumn break and is laid out after it.',
      ],
    }, { cols: COLS }),
    { kind: 'p', lines: ['Section 2, two columns: this text is in column 1.'] },
    { kind: 'section', type: 'nextColumn' },
    { kind: 'p', lines: ['Section 3, one full-width column, starts with a nextColumn section break.'] },
  ]),
};
