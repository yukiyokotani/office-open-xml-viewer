// The footnote separator specimen, listed (docx-070) or not (docx-071) in
// settings.xml. Page 1 has no grid (reference); pages 2 and 3 are sections
// with a line grid, left to right and tbRl.

import { DOCX } from './grid.mjs';
import { docxPackage, header, run } from './docx.mjs';
import { NOTE_PARTS, NOTE_STYLES, footnotesXml, noteRef } from './notegrid.mjs';

const GRID = '<w:docGrid w:type="lines" w:linePitch="360"/>';
const cap = (lines, extra = {}) => ({ kind: 'p', style: 'caption', lines, cols: [1, 4], height: NaN, ...extra });
const body = (text, id) => ({ kind: 'p', runs: [run(text), noteRef(id), run('.')], cols: [1, 4] });

export const noteSeparatorCase = ({ id, slug, title, listed }) => ({
  id,
  slug,
  format: 'docx',
  title,
  // The 18 pt line pitch (360 twips) is the subject: it is not the 12 pt
  // corpus baseline, so the case leaves the grid on purpose.
  offGrid: true,
  covers: [
    'word/footnotes.xml|w:footnote@w:type=separator',
    'word/footnotes.xml|w:footnote@w:type=continuationSeparator',
    'word/footnotes.xml|w:r>w:continuationSeparator',
    'word/document.xml|w:docGrid@w:type=lines',
    'word/document.xml|w:docGrid@w:linePitch',
    'word/document.xml|w:textDirection@w:val=tbRl',
    ...(listed ? ['word/settings.xml|w:footnotePr>w:footnote'] : []),
  ],
  parts: () => docxPackage([
    ...header({
      id,
      title,
      verify: [
        'Verify: pages 2-3 match the Office figures below:',
        'rule above the separator baseline, note lines on',
        'the 18 pt pitch. Pages of 070 and 071 are identical.',
      ],
    }),
    cap([`A. Page 1, no grid (reference); settings.xml ${listed ? 'lists' : 'does not list'} the separators.`], { at: DOCX.rowLine(2), before: 0, bold: true }),
    cap(['Office: first note baseline 13.68 pt after the separator baseline.']),
    body('Page 1 text ends with note 1', 1),
    { kind: 'section', type: 'nextPage', docGrid: GRID },
    cap(['B. Page 2, left to right, docGrid lines, linePitch 18 pt.'], { bold: true }),
    cap([
      'Office: rule 2.76 pt above the separator baseline; first note baseline',
      '15.96 pt after it; the separator paragraph is not grid-snapped (single',
      'line height); note lines snap to the 18 pt pitch.',
    ]),
    body('Page 2 text ends with note 2', 2),
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl', docGrid: GRID },
    cap(['C. 3 ページ目、縦書き、行グリッド 18 pt。'], { bold: true }),
    cap([
      'Office: 区切り線は区切り段落の基準線より 3.84 pt 手前、',
      '最初の脚注の基準線は 16.08 pt 後（行グリッドなしは 14.04 pt）。',
      '区切り段落は行グリッドに揃えず、脚注の各行は 18 pt に揃う。',
    ]),
    { kind: 'p', runs: [run('本文は脚注 3 の参照で終わる'), noteRef(3), run('。')] },
  ], {
    styles: NOTE_STYLES,
    settings: listed ? '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>' : '',
    parts: {
      'word/footnotes.xml': footnotesXml([
        [1, 'Note 1, first paragraph, on the page without a grid.', 'Note 1, second paragraph.'],
        [2, 'Note 2, first paragraph, under the 18 pt line grid.', 'Note 2, second paragraph.'],
        [3, '注 3、第一段落。縦書きの行グリッドの下。', '注 3、第二段落。'],
      ]),
    },
    ...NOTE_PARTS,
  }),
});
