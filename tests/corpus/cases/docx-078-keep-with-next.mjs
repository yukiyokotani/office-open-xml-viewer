import { DOCX } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';
import { anchor } from '../lib/wml.mjs';

// Keep with next near the page foot (issues #2383, #2395). Every line is
// counted, so the filler lines name the page line they stand on.
//   A. Page 1, control without keepNext: heading H on line 45, paragraph P
//      on line 46 anchoring a top-and-bottom float of 14 lines (lines 47-60,
//      one line below the top of P). The successor S no longer fits and
//      starts page 2; H, P and the float stay on page 1.
//   B. Page 2, the same with w:keepNext on H and P: S is pushed to page 3 by
//      the float, P keeps with S and H with P, so H, P, the float and S all
//      start page 3.
//   C. Page 3, a keepNext paragraph K on line 41 directly before a table of
//      30 lines (ten rows of 3 lines), taller than the 19 lines left on the
//      page. Rows may break between pages; where K and the first row go is
//      Word's decision: compare the Office PDF.
const { LINE, span, emu } = DOCX;
const BORDERS = { top: 4, left: 4, bottom: 4, right: 4, insideH: 4, insideV: 4 };
const KEEP = '<w:keepNext/>';
let floatId = 0;

const para = (runs, extra = {}) => ({ kind: 'p', runs, ...extra });
const line = (text, extra = {}) => para([run(text)], extra);
const filler = (from, to, what) => para([`<w:r>${Array.from({ length: to - from + 1 }, (_, k) => `${k ? '<w:br/>' : ''}<w:t>Line ${from + k}: ${what}</w:t>`).join('')}</w:r>`]);
const float = () => {
  floatId += 1;
  return anchor({
    id: floatId, h: { from: 'column', offset: 0 }, v: { from: 'paragraph', offset: emu(LINE) },
    cx: emu(span(1, 2)), cy: emu(14 * LINE), wrap: '<wp:wrapTopAndBottom/>',
  });
};
/** H, P with its float, S; keep: w:keepNext on H and P. */
const group = (label, keep) => [
  para([run(`H (${label}): heading${keep ? ' with keepNext' : ', no keepNext'}`, '<w:b/>')], { pPrMid: keep ? KEEP : undefined }),
  para([float(), run(`P (${label}): anchors the 14-line float below it${keep ? '; keepNext' : ''}.`)], { pPrMid: keep ? KEEP : undefined }),
  para([run(`S (${label}): the successor, two lines long. The float leaves no room for it`), '<w:r><w:br/></w:r>', run('on the page of P, so it starts the next page.')]),
];
const cap = (text, extra = {}) => para([run(text, '<w:b/>')], { style: 'caption', ...extra });

export default {
  id: 'docx-078',
  slug: 'keep-with-next',
  format: 'docx',
  title: 'Keep with next',
  covers: [
    'word/document.xml|w:pPr>w:keepNext',
    'word/document.xml|wp:anchor>wp:wrapTopAndBottom',
    'word/document.xml|wp:positionV@relativeFrom=paragraph',
    'word/document.xml|w:body>w:tbl',
  ],
  parts: () => {
    floatId = 0;
    return docxPackage([
      ...header({
        id: 'docx-078',
        title: 'Keep with next',
        verify: [
          'Verify: page 1 ends with H, P and the float (control);',
          'page 3 starts with H, P, the float and S (keepNext);',
          'K on page 3 line 41 and the table: see the Office PDF.',
        ],
      }),
      cap('A. Control: H and P without keepNext; the float fills lines 47-60.', { at: DOCX.rowLine(2), before: 0 }),
      filler(12, 44, 'filler down to the heading on line 45.'),
      ...group('A', false),
      cap('B. H and P with keepNext; the same geometry as page 1.'),
      filler(4, 44, 'filler down to the heading on line 45.'),
      ...group('B', true),
      cap('C. K with keepNext on line 41, then a table of 30 lines; 19 lines are left.'),
      filler(20, 40, 'filler down to K on line 41.'),
      line('K: keepNext, directly before the table.', { pPrMid: KEEP }),
      {
        kind: 'table', grid: [span(1, 1), span(2, 4)], borders: BORDERS,
        rows: Array.from({ length: 10 }, (_, k) => ({
          lines: 3,
          cells: [{ runs: [run(`Row ${k + 1}`)] }, { runs: [run('Three lines tall; the rows may break between pages.')] }],
        })),
      },
      line('The paragraph after the table.'),
    ], { ns: [A_NS, WP_NS, WPS_NS, MC_NS] });
  },
};
