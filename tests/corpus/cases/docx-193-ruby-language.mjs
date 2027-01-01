import { DOCX, FONT } from '../lib/grid.mjs';
import { docxPackage, header } from '../lib/docx.mjs';
import { langEl, line, tableBlock } from '../lib/langspec.mjs';
import { p, r, spacing } from '../lib/wml.mjs';

// w:lang (ECMA-376 17.3.2.20) on the runs of a phonetic guide. The test
// letters are the digits ۴ ۶ ۷ in right-to-left runs, whose language is
// w:bidi: Noto Sans Arabic draws their Urdu forms (locl URD) for ur-PK and
// its default forms for ar-SA, and Word selects them by w:bidi in body text
// (docx-067, section B). Word draws Cyrillic б and the Devanagari digits
// alike in every language there, so they could not show whose language a
// guide takes.
//   Row 1: guide Urdu over an Arabic base, and the reverse.
//   Row 2: a guide of two runs, Urdu then Arabic, and the reverse. Word draws
//   the whole guide in the language of its first run. Each run starts with
//   the letter ص, so the first run stands on the right.
// w:rubyPr/w:lid (17.3.3.14) is ar-SA throughout: a guide that took its
// language from there would show no Urdu form.
const { LINE, colStart, span } = DOCX;
const UR = { bidi: 'ur-PK' };
const AR = { bidi: 'ar-SA' };
const BASE = 48; // half-points
const GUIDE = 32;
const run = (text, sz, lang) => r(text, `<w:rFonts w:cs="${FONT.arabic}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/><w:rtl/>${langEl(lang)}`);
const ruby = (guide, baseLang) => '<w:r><w:ruby><w:rubyPr>'
  + `<w:rubyAlign w:val="center"/><w:hps w:val="${GUIDE}"/><w:hpsRaise w:val="${BASE}"/><w:hpsBaseText w:val="${BASE}"/>`
  + `<w:lid w:val="${AR.bidi}"/></w:rubyPr>`
  + `<w:rt>${guide.map(([text, lang]) => run(text, GUIDE, lang)).join('')}</w:rt>`
  + `<w:rubyBase>${run('ص ۴ ۶ ۷', BASE, baseLang)}</w:rubyBase></w:ruby></w:r>`;
const W = [colStart(3), span(3, 4)];
const cell = (content, label) => p(spacing(4 * LINE, 'exact'), content) + line(label);
const row = (left, leftLabel, right, rightLabel) => ({ lines: 5, left: cell(left, leftLabel), right: cell(right, rightLabel) });
const GUIDES = [
  row(ruby([['ص ۴ ۶ ۷', UR]], AR), 'guide ur-PK, base ar-SA',
    ruby([['ص ۴ ۶ ۷', AR]], UR), 'guide ar-SA, base ur-PK'),
  row(ruby([['ص ۴ ', UR], ['ص ۴', AR]], AR), 'first run ur-PK, second ar-SA: all ur-PK',
    ruby([['ص ۴ ', AR], ['ص ۴', UR]], AR), 'first run ar-SA, second ur-PK: all ar-SA'),
];

export default {
  id: 'docx-193',
  slug: 'ruby-language',
  format: 'docx',
  title: 'Ruby language',
  covers: [
    'word/document.xml|w:rt>w:r',
    'word/document.xml|w:rubyPr>w:lid',
    'word/document.xml|w:rPr>w:lang',
    'word/document.xml|w:lang@w:bidi',
    'word/document.xml|w:rPr>w:rtl',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-193',
      title: 'Ruby language',
      verify: [
        'Verify: a guide has the digits of its own w:bidi, not',
        'of its base; a guide of two runs takes the language',
        'of its first run.',
      ],
    }),
    { kind: 'p', style: 'caption', bold: true, lines: ['w:lang on the runs of w:rt'], at: DOCX.rowLine(2), before: 0, height: NaN },
    tableBlock(W, GUIDES),
  ]),
};
