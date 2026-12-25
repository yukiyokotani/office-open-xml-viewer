import { DOCX } from '../lib/grid.mjs';
import { W, docxPackage, header, run } from '../lib/docx.mjs';
import { NOTE_PARTS, NOTE_STYLES, noteRef } from '../lib/notegrid.mjs';
import { XML_DECL } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// Widow control (ECMA-376 §17.3.1.44, on by default) in a footnote that
// continues on the next page: its paragraph leaves two lines and takes two.
// Each case is a page of its own whose last line has the reference; `room`
// lines and a half are left for the note below its separator, of one line.
//   A. 8 lines, room for 7: 6 lines stay, 2 go on.
//   B. as A, w:widowControl off in the note: 7 and 1.
//   C. 8 lines, room for 1: the line with the reference moves too.
//   D. 3 lines, room for 2: as C, a note of three lines is not cut.
//   E. a paragraph of 2 and one of 6 lines, room for 3: 2 stay.
//   F. the last line above a note of one line has a space of one line after
//      it (w:spacing after, §17.3.1.33) that does not fit: the line moves.
//   G. as F without a note: the space may cross the page end, the line stays.
const { LINE, LINES } = DOCX;
const EXACT = `<w:spacing w:before="0" w:after="0" w:line="${LINE}" w:lineRule="exact"/>`;
const BREAK = '<w:r><w:br/></w:r>';
const line = (text) => p(EXACT, r(text));

const CASES = [
  { name: 'A', title: 'eight lines, room for seven', room: 7, note: [8] },
  { name: 'B', title: 'eight lines, no widow control', room: 7, note: [8], off: true },
  { name: 'C', title: 'eight lines, room for one', room: 1, note: [8] },
  { name: 'D', title: 'three lines, room for two', room: 2, note: [3] },
  { name: 'E', title: 'two and six lines, room for three', room: 3, note: [2, 6] },
];

const noteXml = ({ name, note, off }, id) => {
  let count = 0;
  return `<w:footnote w:id="${id}">` + note.map((lines) => p(
    `<w:pStyle w:val="FootnoteText"/>${off ? '<w:widowControl w:val="0"/>' : ''}`,
    Array.from({ length: lines }, () => {
      count += 1;
      return (count === 1 ? '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' : '')
        + r(`${count === 1 ? ' ' : ''}note ${name}, line ${count}`);
    }).join(BREAK),
  )).join('') + '</w:footnote>';
};

const casePage = ({ name, title, room }, id) => {
  const body = LINES - 1 - room;
  return [
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', height: NaN, xml: line(`${name}. A note of ${title}`)
      + Array.from({ length: body - 3 }, (_, i) => line(`filler ${i + 1}`)).join('')
      + p(EXACT.replace(`w:line="${LINE}"`, `w:line="${LINE / 2}"`), '') },
    { kind: 'p', runs: [run('the last line refers to the note'), noteRef(id)] },
    { kind: 'section', type: 'nextPage' },
    { kind: 'p', lines: [`After ${name}.`] },
  ];
};

const spacePage = (name, title, note) => {
  const body = LINES - (note ? 2 : 0);
  return [
    { kind: 'section', type: 'nextPage' },
    { kind: 'raw', height: NaN, xml: p(EXACT, r(`${name}. ${title}`) + (note ? noteRef(note) : ''))
      + Array.from({ length: body - 2 }, (_, i) => line(`filler ${i + 1}`)).join('') },
    { kind: 'p', lines: ['the last line, one line of space after it'], after: 1 },
    { kind: 'p', lines: [`After ${name}.`] },
  ];
};

export default {
  id: 'docx-173',
  slug: 'footnote-widow-control',
  format: 'docx',
  title: 'Widow control in footnotes',
  covers: [
    'word/document.xml|w:r>w:footnoteReference',
    'word/document.xml|w:spacing@w:after',
    'word/footnotes.xml|w:footnote>w:p',
    'word/footnotes.xml|w:pPr>w:widowControl',
    'word/footnotes.xml|w:r>w:br',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-173',
      title: 'Footnotes, widow control',
      verify: [
        'Verify: note A breaks after line 6, note B after 7,',
        'note E after 2; the reference lines of C and D are',
        'on the next page with the whole note. The last line of F',
        'is on the next page, that of G is not.',
      ],
    }),
    ...CASES.flatMap((item, i) => casePage(item, i + 1)),
    ...spacePage('F', 'Space after above a note', CASES.length + 1),
    ...spacePage('G', 'Space after without a note'),
  ], {
    styles: NOTE_STYLES,
    parts: {
      'word/footnotes.xml': `${XML_DECL}<w:footnotes ${W}>`
        + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
        + [...CASES, { name: 'F', note: [1] }].map((item, i) => noteXml(item, i + 1)).join('') + '</w:footnotes>',
    },
    ...NOTE_PARTS,
  }),
};
