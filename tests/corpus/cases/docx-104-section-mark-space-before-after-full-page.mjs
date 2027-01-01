import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// An empty paragraph that carries a section break (w:sectPr in w:pPr,
// ECMA-376 §17.6.18) and has space before (w:spacing@w:before, §17.3.1.33),
// right after a page that is exactly full. Neither the space nor the mark has
// room left. Word keeps the mark on the full page, as it does for a mark
// without space before (docx-101), and starts the third section on the next
// page, so the document has three pages. A consumer that places the mark
// after its space before puts it below the bottom margin.
const { LINES } = DOCX;

export default {
  id: 'docx-104',
  slug: 'section-mark-space-before-after-full-page',
  format: 'docx',
  title: 'Section mark with space before after a full page',
  covers: [
    'word/document.xml|w:pPr>w:sectPr',
    'word/document.xml|w:type@w:val=nextPage',
    'word/document.xml|w:spacing@w:before',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-104',
      title: 'Spaced section mark',
      verify: [
        'Verify: the document has three pages. Page 2',
        `ends with line ${LINES} at the bottom margin;`,
        'page 3 starts with the last sentence. No page',
        'is empty.',
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    // One paragraph per line, written raw: the composer counts lines per
    // document, not per page.
    { kind: 'raw', xml: Array.from({ length: LINES }, (_, i) => p('', r(`Line ${i + 1} of ${LINES}`))).join('') },
    { kind: 'p', lines: [''], before: 1 },
    { kind: 'section', type: 'nextPage' },
    { kind: 'p', lines: ['The third section starts at the top of page 3.'] },
  ]),
};
