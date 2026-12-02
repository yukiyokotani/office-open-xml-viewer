import { DOCX } from '../lib/grid.mjs';
import { docxPackage, headerSection } from '../lib/docx.mjs';
import { t } from '../lib/wml.mjs';

// Space before at the top of a column that automatic overflow opened. Each
// two-column part fills its left column to the page foot, so the paragraph
// after it moves to the right column by overflow, not by a column break, and
// no part is balanced: each ends at a next-page section break or the end of
// the document. Every paragraph that opens a right column carries one line of
// space before. Pages 1 to 3 start the two-column part with a continuous
// section break below one-column text, so the columns start mid-page; their
// left column opens with a heading that also has one line of space before.
// Page 4 is one two-column section from the page top. The right columns open
// with a keep-with-next heading (page 1), an empty paragraph (page 2) and a
// plain text paragraph (pages 3 and 4), so the plain paragraph is set once
// in a region opened mid-page and once in a region at the page top.
const COLS = { num: 2, space: DOCX.gutterAfter(2) };
const FIRST_BODY_LINE = DOCX.rowLine(2);

const heading = (text, extra = {}) => ({ kind: 'p', bold: true, lines: [text], before: 1, ...extra });
// One paragraph of written lines that ends on the last grid line. It gives no
// height, so the composer does not place the overflowing blocks after it on
// lines past the page foot.
const leftColumnFill = (page, fromLine) => ({
  kind: 'p',
  runs: [`<w:r>${Array.from(
    { length: DOCX.LINES - fromLine + 1 },
    (_, i) => t(`Page ${page}, left column, grid line ${fromLine + i}.`),
  ).join('<w:br/>')}</w:r>`],
});

export default {
  id: 'docx-097',
  slug: 'column-top-spacing',
  format: 'docx',
  title: 'Column top spacing',
  covers: [
    'word/document.xml|w:cols@w:num',
    'word/document.xml|w:type@w:val=continuous',
    'word/document.xml|w:type@w:val=nextPage',
    'word/document.xml|w:spacing@w:before',
    'word/document.xml|w:pPr>w:keepNext',
  ],
  parts: () => docxPackage([
    ...headerSection({
      id: 'docx-097',
      title: 'Column top spacing',
      verify: [
        'Verify: each right column opens with a paragraph',
        'moved there by overflow, with one line of space',
        'before. Compare its first line with the left',
        'column: pages 1-3 start the columns below one-',
        'column text, page 4 starts them at the page top.',
      ],
    }, { cols: COLS }),
    heading('Left heading, space before 1 line'),
    leftColumnFill(1, FIRST_BODY_LINE + 2),
    heading('Right heading, space before 1 line', { pPrMid: '<w:keepNext/>' }),
    { kind: 'p', text: 'The heading above reached this column by overflow. It keeps with this paragraph.' },
    { kind: 'section', type: 'nextPage' },
    {
      kind: 'p',
      lines: [
        'Page 2 starts with this one-column paragraph. A continuous section break',
        'follows it, and the two-column part below starts on the same page. Its left',
        'column again fills to the page foot. The right column opens with an empty',
        'paragraph whose space before is one line.',
      ],
      after: FIRST_BODY_LINE - 1 - 4,
    },
    { kind: 'section', type: 'continuous', cols: COLS },
    heading('Left heading, space before 1 line'),
    leftColumnFill(2, FIRST_BODY_LINE + 2),
    { kind: 'p', lines: [''], before: 1 },
    { kind: 'p', text: 'An empty paragraph with one line of space before reached the top of this column by overflow.' },
    { kind: 'section', type: 'nextPage' },
    {
      kind: 'p',
      lines: [
        'Page 3 repeats the layout of page 2. Its right column opens with a plain text',
        'paragraph: not empty, not kept with the next one, one line of space before.',
      ],
      after: FIRST_BODY_LINE - 1 - 2,
    },
    { kind: 'section', type: 'continuous', cols: COLS },
    heading('Left heading, space before 1 line'),
    leftColumnFill(3, FIRST_BODY_LINE + 2),
    { kind: 'p', text: 'Plain paragraph, space before 1 line. It reached the top of this column by overflow.', before: 1 },
    { kind: 'section', type: 'nextPage', cols: COLS },
    leftColumnFill(4, 1),
    { kind: 'p', text: 'Plain paragraph, space before 1 line. It reached the top of this column by overflow; the columns start at the page top.', before: 1 },
  ]),
};
