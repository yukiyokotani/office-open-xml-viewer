import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A paragraph that holds only preserved spaces before a page break
// (w:br w:type="page", ECMA-376 §17.3.3.1) near the end of a page. docx-118
// shows that a paragraph holding only the break needs room for the line of
// its paragraph mark. With spaces before the break Word (#2661) also counts
// the space before the paragraph; it still takes the height from the mark,
// not from the spaces. When the line does not fit, it moves to the next page
// and breaks there, so that page stays empty. Each group follows the closing
// sentence of the one before it on the same page.
//   A. Spaces, 12 pt before, one line left: the line needs two.
//   B. The break alone, 12 pt before, one line left: it fits.
//   C. Spaces of 9 pt, a mark of 24 pt (32.7 pt high), two lines left.
//   D. Spaces of 24 pt, a mark of 9 pt (12.3 pt high), two lines left.
//   E. Spaces and the break in the paragraph that ends a nextPage section:
//      the section starts one page later, not two.
const { LINE, LINES } = DOCX;
const SPACES = '    ';
const SMALL = `<w:sz w:val="${DOCX.TYPE.text.sz}"/>`;
const LARGE = `<w:sz w:val="${DOCX.TYPE.title.sz}"/>`;
const BREAK = '<w:r><w:br w:type="page"/></w:r>';
const SINGLE = `<w:spacing w:line="${LINE}" w:lineRule="auto"/>`;
const BEFORE = `<w:spacing w:before="${LINE}"/>`;
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const say = (text) => ({ kind: 'p', text });
/** Numbered lines that fill the page up to `left` lines from its end, after
 * `used` lines already on it. */
const fill = (name, used, left) => Array.from({ length: LINES - used - left }, (_, i) => say(`${name}, line ${i + 1} of ${LINES - used - left}.`));

export default {
  id: 'docx-141',
  slug: 'spaces-before-page-break',
  format: 'docx',
  title: 'Spaces before a page break',
  covers: [
    'word/document.xml|w:br@w:type=page',
    'word/document.xml|w:spacing@w:before',
    'word/document.xml|w:type@w:val=nextPage',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-141',
      title: 'Spaces and a page break',
      verify: [
        'Verify: pages 3 and 6 are empty. A fills page 2, B',
        'page 4, C page 5, D page 7; the sentence after each',
        'group opens the page of the next one. E is on page 8',
        'and the last section on page 9.',
      ],
    }),
    { kind: 'section', type: 'nextPage' },
    ...fill('A', 0, 1),
    raw(p(BEFORE, r(SPACES) + BREAK)),
    say('A: this sentence follows the spaces and the break.'),
    ...fill('B', 1, 1),
    raw(p(BEFORE, BREAK)),
    say('B: this sentence follows the break alone.'),
    ...fill('C', 1, 2),
    raw(p(`${SINGLE}<w:rPr>${LARGE}</w:rPr>`, r(SPACES, SMALL) + BREAK)),
    say('C: this sentence follows small spaces with a large mark.'),
    ...fill('D', 1, 2),
    raw(p(`${SINGLE}<w:rPr>${SMALL}</w:rPr>`, r(SPACES, LARGE) + BREAK)),
    say('D: this sentence follows large spaces with a small mark.'),
    say('E: the next paragraph holds spaces, a page break and the section end.'),
    { kind: 'p', runs: [r(SPACES), BREAK] },
    { kind: 'section', type: 'nextPage' },
    say('E: this sentence starts the next section.'),
  ]),
};
