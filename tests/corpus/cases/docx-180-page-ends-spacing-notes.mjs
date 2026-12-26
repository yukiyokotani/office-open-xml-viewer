import { DOCX } from '../lib/grid.mjs';
import { W, docxPackage, header, run } from '../lib/docx.mjs';
import { NOTE_PARTS, NOTE_STYLES, noteRef } from '../lib/notegrid.mjs';
import { M_NS, SP, oMath, oMathPara } from '../lib/omml.mjs';
import { XML_DECL, esc } from '../lib/xml.mjs';
import { p, r } from '../lib/wml.mjs';

// Page ends, space before, footnotes and equations in compatibility mode 15.
// Every line of text is exactly 12 pt, a page holds 60 of them, and the filler
// lines are numbered, so the last number on a page is the place of its end.
//   A. Equations (page 1): one behind a centred tab with its number behind a
//      right tab; m:brk (ECMA-376 §22.1.2.15) in a paragraph with and without
//      room for the whole equation; the overline of m:acc beside that of m:bar.
//   B. B1 the footnote separator: word/settings.xml does not list it in
//      w:footnotePr (§17.11.9), on purpose. Word then ignores its story in
//      footnotes.xml and prints one single line of the Normal font, 12.26 pt
//      and not the exact 12 pt of docDefaults, so the last of 58 lines above
//      a note of one line opens page 3. B2 the empty paragraph with borders
//      that ends a section before a nextPage section has no line left on a
//      full page; it takes no page of its own.
//   C. Two lines of space before (§17.3.1.33) at the top of a page or column:
//      C1 nextPage section: kept. C2 automatic page break: dropped. C3 behind a
//      page break of its own paragraph: dropped. C4 automatic column break in
//      columns that start below other text: kept less the one line of space
//      after above it. C5 a paragraph that starts with a column break: the space
//      stands above the break. C6 behind a paragraph of nothing but a column
//      break, whose mark takes line 1 of the column (docx-059): kept. C7
//      nextPage section, one line of space after above it: one line is left.
//   D. Footnotes. D1 two references on one line, notes of 5 and 3 lines, room
//      for 2 lines: the second note cannot start, so the line moves. D2 a note
//      of 62 lines and one of 2 on one line at a page top: the first fills the
//      page and ends on the next one, the second follows it there. The long
//      note has a PAGE field in its first and last line. D3 the last line that
//      fits above those notes has one line of space after it that does not fit:
//      the line moves.
const { LINE, LINES, LIVE_W, colStart, gutterAfter, rowLine } = DOCX;
const BREAK = '<w:r><w:br/></w:r>';
const COLUMN_BREAK = '<w:r><w:br w:type="column"/></w:r>';
const PAGE = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>0</w:t></w:r></w:fldSimple>';
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const line = (text, pPr = '') => p(pPr, r(text));
const filler = (from, to) => Array.from({ length: to - from + 1 }, (_, i) => line(`line ${from + i}`)).join('');
const space = ({ before = 0, after = 0 }) => `<w:spacing w:before="${before * LINE}" w:after="${after * LINE}"/>`;
const label = (text) => p('', run(text, '<w:b/>'));
const nextPage = (extra) => ({ kind: 'section', type: 'nextPage', ...extra });

// A.
const FACE = '<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>';
const m = (text, mRPr = '') => `<m:r>${mRPr ? `<m:rPr>${mRPr}</m:rPr>` : ''}<w:rPr>${FACE}<w:i/><w:sz w:val="24"/></w:rPr><m:t xml:space="preserve">${esc(text)}</m:t></m:r>`;
const over = (kind, props, text) => `<m:${kind}><m:${kind}Pr>${props}</m:${kind}Pr><m:e>${m(text)}</m:e></m:${kind}>`;
const accent = (text) => over('acc', '<m:chr m:val="&#x305;"/>', text);
const bar = (text) => over('bar', '<m:pos m:val="top"/>', text);
const SUM = ['s=a+b+c+d+e+f+g', '+', 'h+i+j+k+l+m+n'];
const broken = oMathPara([[m(SUM[0]), m(SUM[1], '<m:brk/>'), m(SUM[2])]], 'left');
const equations = [
  { kind: 'p', style: 'caption', bold: true, lines: ['A1. Equation at a centred tab, its number at a right tab'], at: rowLine(2) },
  { kind: 'p', lineAuto: true, tabs: [['center', colStart(3)], ['right', LIVE_W]],
    runs: [run('\t'), oMath(m('v='), `<m:f><m:num>${m('s')}</m:num><m:den>${m('t')}</m:den></m:f>`), run('\t(1)')] },
  { kind: 'p', style: 'caption', bold: true, lines: ['A2. Manual break: the equation fits, one line'], before: 1 },
  { kind: 'p', lineAuto: true, runs: [broken] },
  { kind: 'p', style: 'caption', bold: true, lines: ['A3. The same equation in columns 1 and 2: two lines'], before: 1 },
  { kind: 'p', lineAuto: true, cols: [1, 2], runs: [broken] },
  { kind: 'p', style: 'caption', bold: true, lines: ['A4. Overline as an accent, then as a bar: x, x + y'], before: 1 },
  { kind: 'p', lineAuto: true, runs: [oMathPara([[accent('x'), m(SP), bar('x'), m(SP), accent('x+y'), m(SP), bar('x+y')]], 'left')] },
];

// B. A note of one line and its separator take a little more than two lines.
const BORDERS = `<w:pBdr>${['top', 'bottom'].map((n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')}</w:pBdr>`;
const marks = [
  raw(p('', run('B1. The unlisted footnote separator is higher than 12 pt: line 58 opens page 3', '<w:b/>') + noteRef(1)) + filler(2, LINES - 2)),
  { kind: 'p', lines: [''] },
  nextPage(),
  raw(label('B2. A full page; an empty paragraph with borders ends the section') + filler(2, LINES)),
  { kind: 'p', lines: [''], pBdr: BORDERS },
];

// C. The columns of page 7 start below the five lines above them.
const COLUMNS_TOP = 6;
const spaces = [
  nextPage(),
  raw(line('C1. Opens a nextPage section, two lines of space before: stands on line 3', space({ before: 2 }))
    + filler(4, LINES)
    + line('C2. Moved here by an automatic break, two lines of space before: stands on line 1', space({ before: 2 }))
    + line('A page break follows this line.')
    + p('', '<w:r><w:br w:type="page"/></w:r>')
    + line('C3. Behind a page break, two lines of space before: stands on line 1', space({ before: 2 }))
    + line('Four columns follow. Each paragraph C has two lines of space before.')
    + line('C4. The text above it, at the foot of column 1, has one line after.')),
  { kind: 'p', lines: ['C5 starts with a column break, C6 stands behind a break and its mark.', ''] },
  { kind: 'section', type: 'continuous', cols: { num: 4, space: gutterAfter(1) } },
  raw(filler(COLUMNS_TOP, LINES - 1) + line(`line ${LINES}, 1 after`, space({ after: 1 }))
    + line('C4: line 2', space({ before: 2 }))
    + p(space({ before: 2 }), COLUMN_BREAK + r('C5: line 1'))
    + p('', COLUMN_BREAK)
    + line('C6: line 4', space({ before: 2 }))),
  { kind: 'p', lines: ['The end, 1 after'], after: 1 },
  nextPage(),
  raw(line('C7. Opens a nextPage section, two lines before, one line after above it: stands on line 2', space({ before: 2 }))),
];

// D. `D1_LINE` leaves the separator and two lines below it. A separator takes
// two of the body's lines, as it is a little higher than one.
const SEPARATOR = 2;
const D1_LINE = LINES - 4;
const LONG = 62;
const SHORT = 2;
// Page 10 holds one line, the separator and the head of the long note.
const TAIL = LONG - (LINES - 1 - SEPARATOR);
const D3_LINE = LINES - SEPARATOR - TAIL - SHORT;
const notes = [
  raw(label('D1. Two references on one line; the second note cannot start on this page')
    + filler(4, D1_LINE - 1)
    + p('', r('Reference line of D1: it stands at the top of a page') + noteRef(2) + r(' with both notes') + noteRef(3))
    + p('<w:pageBreakBefore/>', run('D2. A long and a short note on one line', '<w:b/>') + noteRef(4) + r(' ') + noteRef(5))
    + filler(1, D3_LINE - 1)
    + line(`D3. Line ${D3_LINE} would fit here, its space after does not: it opens the next page`, space({ after: 1 }))),
  { kind: 'p', lines: ['The last line of the document.'] },
];

const note = (id, lines) => `<w:footnote w:id="${id}">${p('<w:pStyle w:val="FootnoteText"/>',
  '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' + r(' ') + lines.join(BREAK))}</w:footnote>`;
const noteLines = (name, count) => Array.from({ length: count }, (_, i) => r(`${name}, line ${i + 1} of ${count}`));
const paged = (lines) => lines.map((xml, i) => (i === 0 || i === lines.length - 1 ? xml + r(', on page ') + PAGE : xml));

export default {
  id: 'docx-180',
  slug: 'page-ends-spacing-notes',
  format: 'docx',
  title: 'Page ends, spacing, notes',
  covers: [
    'word/document.xml|w:pPr>w:sectPr',
    'word/document.xml|w:pPr>w:pBdr',
    'word/document.xml|w:spacing@w:before',
    'word/document.xml|w:br@w:type=column',
    'word/document.xml|w:br@w:type=page',
    'word/document.xml|w:r>w:footnoteReference',
    'word/document.xml|m:rPr>m:brk',
    'word/document.xml|m:accPr>m:chr',
    'word/document.xml|w:p>m:oMath',
    'word/footnotes.xml|w:p>w:fldSimple',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-180',
      title: 'Page ends, spacing, notes',
      verify: [
        'Verify: 12 pages, none empty; page 3 has line 58 alone.',
        'Each label C names the line it stands on. The line of',
        'D1 is on page 9 with both notes, that of D3 on page 12.',
      ],
    }),
    ...equations,
    nextPage(),
    ...marks,
    ...spaces,
    ...notes,
  ], {
    ns: [M_NS],
    styles: NOTE_STYLES,
    parts: {
      'word/footnotes.xml': `${XML_DECL}<w:footnotes ${W}>`
        + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
        + note(1, noteLines('Note of B1', 1))
        + note(2, noteLines('First note of D1', 5)) + note(3, noteLines('Second note of D1', 3))
        + note(4, paged(noteLines('Long note of D2', LONG))) + note(5, noteLines('Short note of D2', SHORT))
        + '</w:footnotes>',
    },
    ...NOTE_PARTS,
  }),
};
