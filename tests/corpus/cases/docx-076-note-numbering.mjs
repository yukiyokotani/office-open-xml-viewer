import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header, run } from '../lib/docx.mjs';
import { NOTES_STYLES, enRef, fillerRuns, fnRef, notesParts, notesSettings, notesXml } from '../lib/notes-parts.mjs';

// Footnote and endnote numbering, set per section in w:sectPr/w:footnotePr
// (issues #2335, #2330). Eight pages:
//   1-3  section 1: decimal, w:numRestart eachPage; three references on
//        pages 1 and 2, two on page 3, so the labels restart at 1 on every
//        page. Page 3 is also the control of page 7: its last line ends with
//        the reference labelled 2 and fits on the page with its note.
//   4-5  section 2: upperLetter, w:numStart 3, eachPage; two references a page.
//   6    section 3: w:numFmt bullet and w:numRestart continuous after the
//        eachPage sections; Word numbers bullet as decimal. The two endnote
//        references sit here; w:endnotePr has no w:numFmt, so Word labels the
//        endnotes lowerRoman (i, ii) at the end of the document.
//   7-8  section 4: lowerRoman from 88, eachPage. Page 7 is filled like
//        page 3, but the last reference is labelled lxxxix: that label is
//        wide enough to wrap the line's last word and the reference onto a
//        second line, and that line no longer fits with its note, so it
//        moves to page 8 (where the label restarts).
// The critical line is 457.9 pt of 9 pt Noto Sans in the 467.7 pt measure:
// a one-figure superscript label (about 3.4 pt) fits, lxxxix (about 15.8 pt)
// does not. A spacer of a third of a line before it puts the line's foot
// 6 pt clear of the page body limit with two one-line notes below, so the
// fit decision does not hang on the exact height of the separator.
const { LINE } = DOCX;
const SPACER = Math.round(LINE / 3);
const fp = (numFmt, numStart, numRestart) => `<w:footnotePr>${numFmt ? `<w:numFmt w:val="${numFmt}"/>` : ''}`
  + `${numStart ? `<w:numStart w:val="${numStart}"/>` : ''}<w:numRestart w:val="${numRestart}"/></w:footnotePr>`;

const cap = (text, extra = {}) => ({ kind: 'p', style: 'caption', runs: [run(text, '<w:b/>')], cols: [1, 4], ...extra });
const ref = (text, id, extra = {}) => ({ kind: 'p', runs: [run(text), fnRef(id)], cols: [1, 4], before: 1, ...extra });
const CRITICAL = 'The last line on this page ends with a reference: a label one figure wide fits within the measure; a wider label';
/** A page filled to its foot: a first reference on line 1, filler, a spacer
 * and the critical line on line 56 ending with the second reference. */
const fitPage = (first, firstId, criticalId, start) => [
  { kind: 'p', runs: [run(first), fnRef(firstId)], ...start },
  { kind: 'p', runs: fillerRuns(2, 55, 'filler that brings the last reference line to the foot of the page.') },
  { kind: 'p', runs: [], pPrMid: `<w:spacing w:line="${SPACER}" w:lineRule="exact"/>` },
  { kind: 'p', runs: [run(CRITICAL), fnRef(criticalId)] },
];

const NOTES = [
  [1, 'Note 1, first reference on page 1: label 1.'],
  [2, 'Note 2, second reference on page 1: label 2.'],
  [3, 'Note 3, third reference on page 1: label 3.'],
  [4, 'Note 4, first reference on page 2: the label restarts at 1.'],
  [5, 'Note 5, second reference on page 2: label 2.'],
  [6, 'Note 6, third reference on page 2: label 3.'],
  [7, 'Note 7, first reference on page 3: label 1.'],
  [8, 'Note 8, the reference at the foot of page 3: label 2; its line fits on the page.'],
  [9, 'Note 9, section 2, upperLetter from 3: label C.'],
  [10, 'Note 10, section 2: label D.'],
  [11, 'Note 11, page 5: eachPage restarts the letters.'],
  [12, 'Note 12, page 5, second reference.'],
  [13, 'Note 13, section 3, w:numFmt bullet: Word prints a decimal label.'],
  [14, 'Note 14, section 3, continuous numbering after the eachPage sections.'],
  [15, 'Note 15, section 4, lowerRoman from 88: label lxxxviii.'],
  [16, 'Note 16, the reference that moved from the foot of page 7 to page 8 with its line.'],
].map(([id, text]) => [id, [text]]);
const ENDNOTES = [
  [1, ['Endnote 1: w:endnotePr has no w:numFmt, so the label is lowerRoman i.']],
  [2, ['Endnote 2: label ii.']],
];

const extras = notesParts({ footnotes: notesXml('footnote', NOTES), endnotes: notesXml('endnote', ENDNOTES) });

export default {
  id: 'docx-076',
  slug: 'note-numbering',
  format: 'docx',
  title: 'Note numbering',
  covers: [
    'word/document.xml|w:sectPr>w:footnotePr',
    'word/document.xml|w:numRestart@w:val=eachPage',
    'word/document.xml|w:numRestart@w:val=continuous',
    'word/document.xml|w:footnotePr>w:numStart',
    'word/document.xml|w:numFmt@w:val=upperLetter',
    'word/document.xml|w:numFmt@w:val=lowerRoman',
    'word/document.xml|w:numFmt@w:val=bullet',
    'word/document.xml|w:r>w:footnoteReference',
    'word/document.xml|w:r>w:endnoteReference',
    'word/footnotes.xml|w:footnote@w:type=separator',
    'word/footnotes.xml|w:r>w:continuationSeparator',
    'word/endnotes.xml|w:endnotes>w:endnote',
    'word/endnotes.xml|w:endnote@w:type=separator',
    'word/endnotes.xml|w:endnote@w:type=continuationSeparator',
    'word/endnotes.xml|w:r>w:endnoteRef',
    'word/settings.xml|w:endnotePr>w:endnote',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-076',
      title: 'Note numbering',
      verify: [
        'Verify: labels restart at 1 on pages 2 and 3, letters',
        'restart on page 5; bullet prints decimal on page 6;',
        'the foot line of page 7 moves to page 8 with its note;',
        'endnotes i and ii end the document.',
      ],
    }),
    cap('A. Section 1: decimal, w:numRestart eachPage. Three references on pages 1 and 2, two on page 3.', { at: DOCX.rowLine(2), before: 0 }),
    ref('First reference on page 1', 1),
    ref('Second reference on page 1', 2),
    ref('Third reference on page 1', 3),
    ref('First reference on page 2', 4, { pageBreakBefore: true, before: 0 }),
    ref('Second reference on page 2', 5),
    ref('Third reference on page 2', 6),
    ...fitPage('Page 3: the first reference is on line 1, the second at the foot of the page.', 7, 8, { pageBreakBefore: true }),
    { kind: 'section', type: 'nextPage', refs: fp('upperLetter', 3, 'eachPage') },
    cap('B. Section 2: upperLetter, w:numStart 3, eachPage.'),
    ref('First reference in section 2', 9),
    ref('Second reference in section 2', 10),
    ref('First reference on page 5', 11, { pageBreakBefore: true, before: 0 }),
    ref('Second reference on page 5', 12),
    { kind: 'section', type: 'nextPage', refs: fp('bullet', 0, 'continuous') },
    cap('C. Section 3: w:numFmt bullet, numRestart continuous; two endnote references.'),
    ref('First reference in section 3', 13),
    ref('Second reference in section 3', 14),
    { kind: 'p', runs: [run('Two endnote references, labelled i and ii'), enRef(1), run(' and'), enRef(2), run('.')], cols: [1, 4], before: 1 },
    { kind: 'section', type: 'nextPage', refs: fp('lowerRoman', 88, 'eachPage') },
    ...fitPage('D. Section 4: lowerRoman from 88, eachPage; the foot line moves to page 8.', 15, 16, {}),
    { kind: 'p', runs: [run('The line above moved here from the foot of page 7 with its reference.')], before: 1 },
  ], {
    styles: NOTES_STYLES,
    firstSection: { refs: fp('', 0, 'eachPage') },
    settings: notesSettings({ endnotes: true }),
    ...extras,
  }),
};
