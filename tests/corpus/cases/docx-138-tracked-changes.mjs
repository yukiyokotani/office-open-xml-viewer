import { COLOR, DOCX } from '../lib/grid.mjs';
import { W, WML, docxPackage, header } from '../lib/docx.mjs';
import { XML_DECL, attrs, esc } from '../lib/xml.mjs';

// Tracked changes (ECMA-376 §17.13.5) as Word shows them with all markup. The
// specification defines no display. Word for Windows (#2680, #2682) paints an
// insertion underlined and a deletion struck through in one colour per author,
// given in order of first appearance from a palette of twelve; a move is
// double struck at its source and double underlined at its destination, in one
// green for every author. A move counts as one only when a move range encloses
// each side and both ranges have the same w:name.
//   A. Thirteen authors, each inserting one line, then the first author again
//      and a revision with an empty w:author. What the thirteenth author gets
//      was not measured before; the PDF shows it.
//   B. An insertion, a deletion and a move by one author.
//   C. Move containers that are no pair: without ranges, with ranges of
//      different names, and with one side only.
//   D. Revisions of formatted text: a coloured and underlined insertion, a
//      double-struck deletion, a deletion inside the insertion of another
//      author.
//   E. A list item whose paragraph mark is inserted: its number is a revision.
// The reference PDFs are exported with markup. The library's default view, and
// so the VRT, shows the document with every change accepted: the deleted and
// moved-from words are then absent.
const DATE = '2024-01-01T00:00:00Z'; // w:date is required on move ranges
const AUTHORS = Array.from({ length: 13 }, (_, i) => `Reviewer ${i + 1}`);

let nextId = 0;
const mark = (author, extra = {}) => { nextId += 1; return attrs({ 'w:id': nextId, 'w:author': author, 'w:date': DATE, ...extra }); };
const r = (text, rPr = '', tag = 'w:t') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<${tag} xml:space="preserve">${esc(text)}</${tag}></w:r>`;
const ins = (author, runs) => `<w:ins${mark(author)}>${runs}</w:ins>`;
const del = (author, text, rPr) => `<w:del${mark(author)}>${r(text, rPr, 'w:delText')}</w:del>`;
/** A move container; name: that of the range around it, or none. */
function move(side, author, text, name) {
  const body = `<w:move${side}${mark(author)}>${r(text)}</w:move${side}>`;
  if (!name) return body;
  const start = `<w:move${side}RangeStart${mark(author, { 'w:name': name })}/>`;
  const id = nextId;
  return `${start}${body}<w:move${side}RangeEnd w:id="${id}"/>`;
}
const raw = (content, pPr = '') => ({ kind: 'raw', height: 1, xml: `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>` });
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, ...extra });

const NUMBERING = XML_DECL + `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>`
  + '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
  + `<w:pPr><w:ind w:left="${DOCX.GUTTER}" w:hanging="${DOCX.GUTTER}"/></w:pPr></w:lvl></w:abstractNum>`
  + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';

function blocks() {
  nextId = 0;
  const [one, two, three] = AUTHORS;
  return [
    caption('A. One inserted word per author, in order of appearance', { at: DOCX.rowLine(2), before: 0 }),
    ...AUTHORS.map((author, i) => raw(r(`Author ${i + 1}: `) + ins(author, r(`inserted by ${author}`)) + r('.'))),
    raw(r('Author 1 again: ') + ins(one, r(`inserted by ${one}`)) + r('.')),
    raw(r('No author: ') + ins('', r('inserted with an empty author')) + r('.')),
    caption('B. Insertion, deletion and a move, all by Reviewer 2', { pageBreakBefore: true, before: 0 }),
    raw(r('An insertion: ') + ins(two, r('these words are inserted')) + r('.')),
    raw(r('A deletion: ') + del(two, 'these words are deleted') + r('.')),
    raw(r('The source: ') + move('From', two, 'these words are moved', 'move1') + r('.')),
    raw(r('The destination: ') + move('To', two, 'these words are moved', 'move1') + r('.')),
    caption('C. Move containers without a partner, by Reviewer 2'),
    raw(r('Source without a range: ') + move('From', two, 'no range here') + r('.')),
    raw(r('Destination without a range: ') + move('To', two, 'no range here') + r('.')),
    raw(r('Source named move2: ') + move('From', two, 'names that differ', 'move2') + r('.')),
    raw(r('Destination named move3: ') + move('To', two, 'names that differ', 'move3') + r('.')),
    raw(r('Source named move4, no destination: ') + move('From', two, 'only a source', 'move4') + r('.')),
    raw(r('Destination named move5, no source: ') + move('To', two, 'only a destination', 'move5') + r('.')),
    caption('D. Revisions of formatted text'),
    raw(r('Inserted, authored colour and wavy underline: ') + ins(two, r('coloured and underlined', `<w:color w:val="${COLOR.accent}"/><w:u w:val="wave"/>`)) + r('.')),
    raw(r('Deleted, authored double strike: ') + del(two, 'double-struck text', '<w:dstrike/>') + r('.')),
    raw(r('Inserted by Reviewer 2, middle deleted by Reviewer 3: ')
      + ins(two, r('first ') + del(three, 'second ') + r('third')) + r('.')),
    caption('E. The second item is inserted by Reviewer 3, its mark too'),
    raw(r('First item, not revised.'), NUM),
    raw(ins(three, r('Second item, inserted.')), `${NUM}<w:rPr><w:ins${mark(three)}/></w:rPr>`),
    raw(r('Third item, not revised.'), NUM),
  ];
}

export default {
  id: 'docx-138',
  slug: 'tracked-changes',
  format: 'docx',
  title: 'Tracked changes',
  covers: [
    'word/document.xml|w:p>w:ins',
    'word/document.xml|w:p>w:del',
    'word/document.xml|w:ins>w:del',
    'word/document.xml|w:p>w:moveFrom',
    'word/document.xml|w:p>w:moveTo',
    'word/document.xml|w:p>w:moveFromRangeStart',
    'word/document.xml|w:p>w:moveFromRangeEnd',
    'word/document.xml|w:p>w:moveToRangeStart',
    'word/document.xml|w:p>w:moveToRangeEnd',
    'word/document.xml|w:moveFromRangeStart@w:name',
    'word/document.xml|w:r>w:delText',
    'word/document.xml|w:rPr>w:ins',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-138',
      title: 'Tracked changes',
      verify: [
        'Verify (all markup): A one colour per author; B moves',
        'double-lined in green; C drawn as plain insertions and',
        'deletions; D in revision colours; E number 2 revised.',
        'Changes accepted: no deleted or moved-from words.',
      ],
    }),
    ...blocks(),
  ], {
    parts: { 'word/numbering.xml': NUMBERING },
    rels: [['rId3', 'numbering', 'numbering.xml']],
    overrides: { 'word/numbering.xml': `${WML}.numbering+xml` },
  }),
};
