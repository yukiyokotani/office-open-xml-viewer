import { DOCX } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { langEl, line, sample, tableBlock } from '../lib/langspec.mjs';
import { NOTES_STYLES, notesParts, notesSettings, notesXml } from '../lib/notes-parts.mjs';
import { p, r, spacing } from '../lib/wml.mjs';

// w:lang (ECMA-376 17.3.2.20) of a phonetic guide and of a note reference.
// The test letter is б: Noto Sans draws its Serbian form (locl SRB) for a run
// tagged sr-Cyrl-RS and its default form for ru-RU. The language is that of
// the run that holds the letter: the w:rt run of a guide, not the base run
// under it, and the run of w:footnoteReference, not the text before it.
//   A. guide Serbian over a Russian base, and the reverse;
//      a guide of two runs, Serbian then Russian, and the reverse.
//   B. footnotes numbered russianLower from 2, so the label is б; typed
//      copies of the letter in both languages follow it.
const { LINE, colStart, span } = DOCX;
const SR = { val: 'sr-Cyrl-RS' };
const RU = { val: 'ru-RU' };
const BASE = 48; // half-points
const GUIDE = 32;
const size = (sz) => `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`;
const ruby = (guide, base) => '<w:r><w:ruby><w:rubyPr>'
  + `<w:rubyAlign w:val="left"/><w:hps w:val="${GUIDE}"/><w:hpsRaise w:val="${BASE}"/><w:hpsBaseText w:val="${BASE}"/>`
  + `<w:lid w:val="${RU.val}"/></w:rubyPr>`
  + `<w:rt>${guide.map(([text, lang]) => r(text, size(GUIDE) + langEl(lang))).join('')}</w:rt>`
  + `<w:rubyBase>${r(base[0], size(BASE) + langEl(base[1]))}</w:rubyBase></w:ruby></w:r>`;
const W = [colStart(3), span(3, 4)];
const cell = (run, label) => p(spacing(4 * LINE, 'exact'), run) + line(label, true);
const row = (left, leftLabel, right, rightLabel) => ({ lines: 5, left: cell(left, leftLabel), right: cell(right, rightLabel) });

const GUIDES = [
  row(ruby([['ббб', SR]], ['ббб', RU]), 'guide sr-Cyrl-RS, base ru-RU',
    ruby([['ббб', RU]], ['ббб', SR]), 'guide ru-RU, base sr-Cyrl-RS'),
  row(ruby([['бб', SR], ['бб', RU]], ['ббб', RU]), 'guide runs: бб sr-Cyrl-RS | бб ru-RU',
    ruby([['бб', RU], ['бб', SR]], ['ббб', RU]), 'guide runs: бб ru-RU | бб sr-Cyrl-RS'),
];
const raised = `<w:vertAlign w:val="superscript"/>`;
const reference = (id, lang) => '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/>'
  + `${size(BASE)}${langEl(lang)}</w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const copies = [SR, RU].map((lang) => r(' б', size(BASE) + raised + langEl(lang))).join('');
const NOTES = [{
  lines: 4,
  left: p(spacing(3 * LINE, 'exact'), sample('б', { lang: RU }) + reference(1, SR) + copies)
    + line('б ru-RU | reference sr-Cyrl-RS | copies sr, ru', true),
  right: p(spacing(3 * LINE, 'exact'), sample('бб', { lang: SR }) + copies)
    + line('бб sr-Cyrl-RS | copies sr, ru', true),
}];
const caption = (text, extra = {}) => ({ kind: 'p', style: 'caption', bold: true, lines: [text], before: 1, height: NaN, ...extra });

export default {
  id: 'docx-193',
  slug: 'ruby-note-language',
  format: 'docx',
  title: 'Ruby and note language',
  covers: [
    'word/document.xml|w:rt>w:r',
    'word/document.xml|w:rPr>w:lang',
    'word/document.xml|w:lang@w:val',
    'word/document.xml|w:r>w:footnoteReference',
    'word/document.xml|w:numFmt@w:val=russianLower',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-193',
      title: 'Ruby and note language',
      verify: [
        'Verify: each б has the form of its own run\'s',
        'language, the Serbian б where the label says sr;',
        'the footnote label equals the first copy after it.',
      ],
    }),
    caption('A. w:lang on the runs of w:rt', { at: DOCX.rowLine(2), before: 0 }),
    tableBlock(W, GUIDES),
    caption('B. w:lang on the run of a footnote reference, numbered russianLower from 2'),
    tableBlock(W, NOTES),
  ], {
    styles: NOTES_STYLES,
    firstSection: { refs: '<w:footnotePr><w:numFmt w:val="russianLower"/><w:numStart w:val="2"/></w:footnotePr>' },
    settings: notesSettings(),
    ...notesParts({ footnotes: notesXml('footnote', [[1, ['The label of this note is б.']]]) }),
  }),
};
