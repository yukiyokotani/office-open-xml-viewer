import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';

// A paragraph whose only content is a page break (w:br w:type="page",
// ECMA-376 §17.3.3.1) right after a full page. The specification says the
// break moves the text after it to the next page; it does not say where the
// break itself sits when its own line no longer fits. Word gives that line
// room like any other line: after a page of 60 lines the break paragraph
// moves to the next page and breaks there, so that page stays empty (A).
// With one line of room left it breaks where it is (B). The line is the one
// the paragraph mark makes, so a break paragraph with auto double spacing
// needs its single line, which a full page does not hold either (C).
// Windows Word controls of #2505 (rounds 8-12; compatibility modes 12, 14,
// 15 and none alike) show all three; this specimen's own Office reference
// PDFs are pending.
const { LINES } = DOCX;
const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const DOUBLE_BREAK = '<w:p><w:pPr><w:spacing w:line="480" w:lineRule="auto"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>';
// Each group starts a page (w:pageBreakBefore on its first line).
const lines = (name, count) => Array.from({ length: count }, (_, i) => ({
  kind: 'p', lines: [`${name}, line ${i + 1} of ${count}.`], ...(i === 0 ? { pageBreakBefore: true } : {}),
}));

export default {
  id: 'docx-118',
  slug: 'page-break-line-occupancy',
  format: 'docx',
  title: 'Page break line on a full page',
  covers: [
    'word/document.xml|w:br@w:type=page',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-118',
      title: 'Page break line on a full page',
      verify: [
        `Verify: A fills page 2 (${LINES} lines); page 3 is empty;`,
        'the A sentence opens page 4. B fills page 5 but one',
        'line; the B sentence opens page 6. C fills page 7;',
        'page 8 is empty; the C sentence opens page 9.',
      ],
    }),
    ...lines('A', LINES),
    { kind: 'raw', xml: BREAK },
    { kind: 'p', lines: ['A: this sentence follows the page break paragraph.'] },
    ...lines('B', LINES - 1),
    { kind: 'raw', xml: BREAK },
    { kind: 'p', lines: ['B: this sentence follows the page break paragraph.'] },
    ...lines('C', LINES),
    { kind: 'raw', xml: DOUBLE_BREAK },
    { kind: 'p', lines: ['C: this sentence follows the double-spaced page break paragraph.'] },
  ]),
};
