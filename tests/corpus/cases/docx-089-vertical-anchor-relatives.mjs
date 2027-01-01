import { DOCX, FONT } from '../lib/grid.mjs';
import { A_NS, MC_NS, PIC_NS, WPS_NS, WP_NS } from '../lib/drawing.mjs';
import { R_NS, docxPackage, header } from '../lib/docx.mjs';
import { anchor, p, r, spacing } from '../lib/wml.mjs';

// Anchors whose position is relative to the column, paragraph, character or
// line, in vertical sections (the page and margin kinds are in docx-053).
//   Page 2, tbRl, default margins; page 3, tbLrV, margins 50 mm left and
//   10 mm right. Each has four paragraphs (one column of text each) holding
//   a 24 pt square: column + paragraph, character + line, column + line,
//   character + paragraph. A late paragraph holds a banner as wide as the
//   text area (relativeFrom column, posOffset 0), low on the page.
const { emu, LINE, PAGE_W, MARGIN } = DOCX;
const JA = `<w:rFonts w:ascii="${FONT.latin}" w:eastAsia="${FONT.eastAsia}" w:hAnsi="${FONT.latin}"/>`;
const ASYM = { top: MARGIN.top, bottom: MARGIN.bottom, left: 2835, right: 567, header: 0, footer: 0 };
const SQUARE = emu(2 * LINE);
const raw = (xml) => ({ kind: 'raw', height: NaN, xml });
const line = (content) => raw(p(spacing(LINE, 'auto'), content));

let nextId = 1;
const square = (h, v) => anchor({ id: nextId++, h, v, cx: SQUARE, cy: SQUARE });

const COMBOS = [
  ['水平は段、垂直は段落を基準とする。', { from: 'column', offset: emu(4 * LINE) }, { from: 'paragraph', offset: emu(8 * LINE) }],
  ['水平は文字、垂直は行を基準とする。', { from: 'character', offset: emu(4 * LINE) }, { from: 'line', offset: emu(8 * LINE) }],
  ['水平は段、垂直は行を基準とする。', { from: 'column', offset: emu(8 * LINE) }, { from: 'line', offset: emu(4 * LINE) }],
  ['水平は文字、垂直は段落を基準とする。', { from: 'character', offset: emu(8 * LINE) }, { from: 'paragraph', offset: emu(4 * LINE) }],
];

const body = (textWidth) => {
  nextId = 1;
  const out = COMBOS.map(([label, h, v]) => line(r(label.slice(0, 5), JA) + square(h, v) + r(label.slice(5), JA)));
  for (let i = 0; i < 6; i += 1) out.push(line(r(`${i + 1} 番目の段落である。`, JA)));
  out.push(line(anchor({
    id: nextId++, h: { from: 'column', offset: 0 }, v: { from: 'margin', offset: emu(30 * LINE) }, cx: emu(textWidth), cy: emu(2 * LINE),
  }) + r('この段落に本文幅の帯を固定する。', JA)));
  out.push({ kind: 'p', lines: ['ページの終わり。'] });
  return out;
};

export default {
  id: 'docx-089',
  slug: 'vertical-anchor-relatives',
  format: 'docx',
  title: 'Anchors in vertical sections',
  // The tbLrV page uses asymmetric margins, as docx-053 does.
  offGrid: true,
  covers: [
    'word/document.xml|w:textDirection@w:val=tbRl',
    'word/document.xml|w:textDirection@w:val=tbLrV',
    'word/document.xml|wp:positionH@relativeFrom=column',
    'word/document.xml|wp:positionH@relativeFrom=character',
    'word/document.xml|wp:positionV@relativeFrom=paragraph',
    'word/document.xml|wp:positionV@relativeFrom=line',
    'word/document.xml|wp:positionV@relativeFrom=margin',
  ],
  parts: () => docxPackage([
    ...header({
      id: 'docx-089',
      title: 'Anchors in vertical sections',
      verify: [
        'Verify: p.2 tbRl and p.3 tbLrV each show four cyan squares',
        'and, low on the page, a banner as wide as the text area',
        'that stays inside both page edges.',
      ],
    }),
    { kind: 'p', style: 'caption', lines: ['Pages 2 and 3 are vertical sections.'], at: DOCX.rowLine(2) },
    { kind: 'section', type: 'nextPage', textDirection: 'tbRl' },
    ...body(DOCX.LIVE_W),
    { kind: 'section', type: 'nextPage', textDirection: 'tbLrV', pgMar: ASYM },
    ...body(PAGE_W - ASYM.left - ASYM.right),
  ], { ns: [R_NS, WP_NS, A_NS, PIC_NS, WPS_NS, MC_NS] }),
};
