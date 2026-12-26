import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';

// The two places of a drop cap (w:framePr, §17.18.20), as Word writes them:
//   A. w:dropCap="margin" with w:hAnchor="page": the cap ends where the text
//      begins, in the page margin, and all lines keep the margin of the text.
//   B. w:dropCap="drop" with w:hAnchor="text": the first three lines stand
//      beside the cap.
const LINES = 3;
const cap = (dropCap, hAnchor) => ({
  kind: 'raw',
  height: 0, // The frame stands beside the lines of the paragraph after it.
  xml: `<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap="${dropCap}" w:lines="${LINES}" w:wrap="around" w:vAnchor="text" w:hAnchor="${hAnchor}"/>`
    + `<w:spacing w:line="${LINES * DOCX.LINE}" w:lineRule="exact"/></w:pPr>${run('T', '<w:position w:val="-14"/><w:sz w:val="72"/>')}</w:p>`,
});
const caption = (text, at) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], at });

export default {
  id: 'docx-191',
  slug: 'margin-drop-cap',
  format: 'docx',
  title: 'Drop cap in the margin',
  covers: [
    'word/document.xml|w:framePr@w:dropCap=margin',
    'word/document.xml|w:framePr@w:dropCap=drop',
    'word/document.xml|w:framePr@w:hAnchor=page',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-191',
      title: 'Drop cap in the margin',
      verify: [
        'Verify: in A the letter T stands left of the text,',
        'in the page margin, and all lines begin at one edge;',
        'in B it stands within the text, beside three lines.',
      ],
    }),
    caption('A. In the margin, three lines high', DOCX.rowLine(2)),
    cap('margin', 'page'),
    { kind: 'p', lines: [
      'he letter beside this paragraph is three lines high and',
      'stands in the page margin. It ends where the text begins,',
      'so it takes no room from the lines beside it:',
      'the fourth line, below the letter, begins at the same edge',
      'as the first three.',
    ] },
    caption('B. In the text, three lines high', DOCX.rowLine(3)),
    cap('drop', 'text'),
    { kind: 'p', lines: [
      'he letter beside this paragraph is three lines high and',
      'stands at the edge of the text. The first three lines',
      'begin after it:',
      'the fourth line, below the letter, begins at the edge',
      'of the text.',
    ] },
  ]),
};
