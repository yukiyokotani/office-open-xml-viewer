import { DOCX } from '../lib/grid.mjs';
import { docxPackage, headerSection } from '../lib/docx.mjs';
import { t } from '../lib/wml.mjs';

// Space before at the top of a column that automatic overflow opened, in a
// two-column region that a continuous section starts below one-column text on
// the same page. Each two-column part fills its left column to the page foot,
// so the paragraph after it moves to the right column by overflow, not by a
// column break, and neither part is balanced: page 1's part ends at a
// next-page section break and page 2's part ends the document. The right
// column of page 1 opens with a keep-with-next heading, that of page 2 with
// an empty paragraph; both carry one line of space before, like the heading
// that opens the left column.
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
        'Verify: a paragraph that overflows into the right',
        'column of a two-column part started below other',
        'text keeps its space before: on page 1 the two',
        'headings share a line; on page 2 the right text',
        'starts one line below the left heading.',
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
  ]),
};
