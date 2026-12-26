import { docxPackage, header } from '../lib/docx.mjs';

// The line of an empty paragraph that ends a section before a continuous start
// (w:type continuous, ECMA-376 §17.6.22). After text it takes no line; alone in
// its section it keeps one, also where that section starts a page. Every line
// is 12 pt high and no paragraph has space before or after.
const text = (...lines) => ({ kind: 'p', lines, height: NaN });
const MARK = text('');
const start = (type) => ({ kind: 'section', type });

export default {
  id: 'docx-190',
  slug: 'lone-section-mark',
  format: 'docx',
  title: 'Section mark alone in its section',
  covers: [
    'word/document.xml|w:pPr>w:sectPr',
    'word/document.xml|w:sectPr>w:type',
    'word/document.xml|w:type@w:val=continuous',
    'word/document.xml|w:type@w:val=nextPage',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-190',
      title: 'Lone section marks',
      verify: [
        'Verify: A and B stand on neighbouring lines;',
        'one empty line between B and C;',
        'page 2 starts with one empty line, then D.',
      ],
    }),
    { ...text('A. An empty paragraph after this line ends the section.'), before: 1 },
    MARK,
    start('continuous'),
    text('B. The next section holds an empty paragraph only.'),
    start('continuous'),
    MARK,
    start('continuous'),
    text('C. The next section starts a page and holds an empty paragraph only.'),
    start('nextPage'),
    MARK,
    start('continuous'),
    text('D. The second line of page 2.'),
  ]),
};
