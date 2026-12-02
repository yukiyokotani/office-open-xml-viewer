import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A text frame shared by two paragraphs with identical w:framePr, the first
// of them an empty paragraph whose mark is vanished (w:rPr>w:vanish, no runs).
//   A. Vanished first member: ECMA-376 §17.3.1.11 groups adjacent paragraphs
//      with the same frame properties in one frame, and a hidden paragraph
//      takes no height, so the frame holds the three lines of "Framed text"
//      only. The frame stands at the margin, one grid column wide, wrap
//      around; the unframed paragraph after it wraps beside it, starting at
//      margin + frame width + the 5 mm distance (hSpace).
//   B. Control: the same frame with a visible first member.
// Spec reading; no Office PDF yet, the export will show what Word does.
// Issue #2382, fix #2397.
const { LINE, GUTTER, span, lineTop, rowLine } = DOCX;
const frame = (line) => `<w:framePr w:w="${span(1, 1)}" w:hSpace="${GUTTER}" w:wrap="around" w:vAnchor="margin" w:hAnchor="margin" w:x="0" w:y="${lineTop(line)}"/>`;
const raw = (xml, height = 0) => ({ kind: 'raw', height, xml });
const framed = (line, first, firstRPr) => [
  raw(p(`${frame(line)}${firstRPr ?? ''}`, first ? r(first) : '')),
  raw(p(frame(line), `${r('Framed text')}<w:r><w:br/></w:r>${r('one column wide,')}<w:r><w:br/></w:r>${r('three lines high')}`)),
];
const after = (label) => ({
  kind: 'p',
  lines: [
    `${label} The paragraph after the frame is not framed.`,
    'Lines beside the frame start 42.5 mm in: the frame',
    'width plus the 5 mm distance. Lines below the frame',
    'return to the left margin.',
    'Line five, below the frame in B.',
    'Line six.',
  ],
});
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });

export default {
  id: 'docx-072',
  slug: 'frame-vanished-member',
  format: 'docx',
  title: 'Vanished frame member',
  covers: [
    'word/document.xml|w:pPr>w:framePr',
    'word/document.xml|w:framePr@w:wrap=around',
    'word/document.xml|w:framePr@w:hAnchor=margin',
    'word/document.xml|w:framePr@w:vAnchor=margin',
    'word/document.xml|w:framePr@w:hSpace',
    'word/document.xml|w:pPr>w:rPr',
    'word/document.xml|w:rPr>w:vanish',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-072',
      title: 'Vanished frame member',
      verify: [
        'Verify: the frame stands at the left margin; text after',
        'it starts 42.5 mm in beside it. A is 3 lines high, B 4',
        '(one visible member more). Spec reading.',
      ],
    }),
    caption('A. Two paragraphs, one frame; the first is vanished and empty', { at: rowLine(2), before: 0 }),
    ...framed(rowLine(2) + 1, '', '<w:rPr><w:vanish/></w:rPr>'),
    { ...after('A.'), at: rowLine(2) + 1 },
    caption('B. Control: the first member is visible', { at: rowLine(3), before: 0 }),
    ...framed(rowLine(3) + 1, 'Frame member 1', ''),
    { ...after('B.'), at: rowLine(3) + 1 },
  ]),
};
