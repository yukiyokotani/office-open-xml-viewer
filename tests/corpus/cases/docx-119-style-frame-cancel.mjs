import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { p, r } from '../lib/wml.mjs';

// A style that cancels the frame it inherits (issue #2618). The style Framed
// is a text frame two columns wide; each Sub style is based on it and writes
// its own w:framePr. Word for Mac lays a paragraph out without a frame only
// when its style writes all four of w:w="0", w:hRule="auto", w:wrap="auto"
// and w:yAlign="inline" (A); without any one of them (B to G) the paragraph
// stays a frame, and a w:w of 0 sizes that frame to its text, which keeps one
// line. Each group is a framed heading, a Sub paragraph and a body paragraph.
//   A. All four: Sub is an ordinary paragraph below the framed heading.
//   B. Without w:w: Sub is a frame with the inherited two-column width.
//   C. Without w:hRule, D. without w:wrap, E. without w:yAlign,
//   F. w:w="0" only: Sub is a frame as wide as its one line.
//   G. w:yAlign="inline" only: Sub is a frame with the inherited width.
// Word for Mac 16.115.3 PDFs of the issue's seven files; no corpus PDF yet.
const { LINE, span } = DOCX;
const FRAMED = `w:w="${span(1, 2)}" w:h="${2 * LINE}" w:wrap="notBeside" w:hAnchor="text" w:y="0" w:anchorLock="1"`;
const VARIANTS = [
  ['A', 'w:w="0" w:hRule="auto" w:wrap="auto" w:yAlign="inline"', 'all four; an ordinary paragraph'],
  ['B', 'w:hRule="auto" w:wrap="auto" w:yAlign="inline"', 'no w:w; a frame two columns wide'],
  ['C', 'w:w="0" w:wrap="auto" w:yAlign="inline"', 'no w:hRule; a frame, one line'],
  ['D', 'w:w="0" w:hRule="auto" w:yAlign="inline"', 'no w:wrap; a frame, one line'],
  ['E', 'w:w="0" w:hRule="auto" w:wrap="auto"', 'no w:yAlign; a frame, one line'],
  ['F', 'w:w="0"', 'w:w 0 only; a frame, one line'],
  ['G', 'w:yAlign="inline"', 'w:yAlign inline only; a frame two columns wide'],
];
const STYLES = `<w:style w:type="paragraph" w:styleId="Framed"><w:name w:val="Framed"/><w:basedOn w:val="Normal"/><w:pPr><w:framePr ${FRAMED}/></w:pPr></w:style>`
  + VARIANTS.map(([id, attrs]) => `<w:style w:type="paragraph" w:styleId="Sub${id}"><w:name w:val="Sub ${id}"/><w:basedOn w:val="Framed"/><w:pPr><w:framePr ${attrs}/></w:pPr></w:style>`).join('');
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], ...extra });
const raw = (xml, height) => ({ kind: 'raw', height, xml });
const styled = (style, text) => p(`<w:pStyle w:val="${style}"/>`, r(text));
const group = ([id, attrs, expected], index) => [
  caption(`${id}. Sub w:framePr ${attrs}`, { before: index === 0 ? 0 : 1 }),
  raw(styled('Framed', `${id} framed heading, two columns wide`), 2),
  raw(styled(`Sub${id}`, `${id} Sub: ${expected}`), 1),
  raw(p('', r(`${id} body paragraph in the flow.`)), 1),
];

export default {
  id: 'docx-119',
  slug: 'style-frame-cancel',
  format: 'docx',
  title: 'Style that cancels a frame',
  covers: [
    'word/styles.xml|w:pPr>w:framePr',
    'word/styles.xml|w:style>w:basedOn',
    'word/styles.xml|w:framePr@w:w',
    'word/styles.xml|w:framePr@w:h',
    'word/styles.xml|w:framePr@w:y',
    'word/styles.xml|w:framePr@w:anchorLock',
    'word/styles.xml|w:framePr@w:hAnchor=text',
    'word/styles.xml|w:framePr@w:hRule=auto',
    'word/styles.xml|w:framePr@w:wrap=auto',
    'word/styles.xml|w:framePr@w:wrap=notBeside',
    'word/styles.xml|w:framePr@w:yAlign=inline',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-119',
      title: 'Style that cancels a frame',
      verify: [
        'Verify: A Sub is an ordinary paragraph; B-G Sub stay',
        'frames, a zero width keeping the text on one line.',
      ],
    }),
    { ...caption('Each Sub style is based on Framed and writes its own w:framePr'), at: DOCX.rowLine(2) },
    ...VARIANTS.flatMap(group),
  ], { styles: STYLES }),
};
