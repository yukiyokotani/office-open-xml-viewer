import { DOCX } from '../lib/grid.mjs';
import { A_NS, MC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { W, docxPackage, header } from '../lib/docx.mjs';
import { anchor, p, r } from '../lib/wml.mjs';
import { XML_DECL } from '../lib/xml.mjs';

// The paragraph that ends a section (w:pPr>w:sectPr, ECMA-376 §17.6.17) holds
// nothing but a floating rectangle, and the next section starts on the same
// page. Compatibility mode 14: the paragraph takes no line, the next section
// starts in its place and the rectangle stands beside its first line.
//   A. wp:wrapNone.
//   B. wp:wrapTopAndBottom: the next section starts below the rectangle.
//      Windows Word also puts the line above the rectangle below it: the line
//      box is exactly as high as its text, and Word's own rounding lets the two
//      overlap by less than a point. With single spacing it stays above.
//   C. A space before and after in the paragraph: neither is laid out.
//   D. One space of text beside the rectangle: the paragraph keeps its line.
//   E. The rectangle in a paragraph before an empty one that ends the
//      section: the first keeps its line.
//   F. Two columns follow.
const { GUTTER, LINE, colStart, emu, span } = DOCX;
const SETTINGS = `${XML_DECL}<w:settings ${W}><w:compat>`
  + '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/>'
  + '</w:compat></w:settings>';

let nextId = 1;
const box = (wrap) => anchor({
  id: nextId++, h: { from: 'margin', offset: emu(colStart(3)) }, v: { from: 'paragraph', offset: 0 },
  cx: emu(span(3, 3)), cy: emu(2 * LINE), ...(wrap ? { wrap } : {}),
});
const line = (text, extra) => ({ kind: 'p', lines: [text], height: NaN, ...extra });
const sectionCase = (title, mark, { cols, extra, kept = [] } = {}) => [
  line(title, { style: 'caption', bold: true, before: 2 }),
  line('The last text of the section.'),
  ...kept,
  { kind: 'p', runs: mark, height: NaN, ...extra },
  { kind: 'section', type: 'continuous', ...(cols ? { cols } : {}) },
  line('The first line of the next section.'),
  line('Its second line.'),
];

export default {
  id: 'docx-185',
  slug: 'section-mark-drawings',
  format: 'docx',
  title: 'Section marks with floating drawings',
  covers: [
    'word/document.xml|w:pPr>w:sectPr',
    'word/document.xml|w:sectPr>w:type',
    'word/document.xml|wp:anchor>wp:wrapNone',
    'word/document.xml|wp:anchor>wp:wrapTopAndBottom',
    'word/document.xml|wp:positionV@relativeFrom=paragraph',
  ],
  parts: () => {
    nextId = 1;
    return docxPackage([
      ...header({
        id: 'docx-185',
        title: 'Drawings at a section end',
        verify: [
          'Verify: no empty line between the sections in A, C',
          'and F; one line in D and E; the second section',
          'below the rectangle in B.',
        ],
      }),
      ...sectionCase('A. Only a rectangle', [box()]),
      ...sectionCase('B. A rectangle with text above and below', [box('<wp:wrapTopAndBottom/>')]),
      ...sectionCase('C. A line of space before and after', [box()], { extra: { before: 1, after: 1 } }),
      ...sectionCase('D. A rectangle and one space', [box(), r(' ')]),
      ...sectionCase('E. The rectangle one paragraph earlier', [], { kept: [{ kind: 'raw', height: NaN, xml: p('', box()) }] }),
      ...sectionCase('F. Two columns follow', [box()], { cols: { num: 2, space: GUTTER } }),
    ], { ns: [A_NS, WP_NS, WPS_NS, MC_NS], parts: { 'word/settings.xml': SETTINGS } });
  },
};
