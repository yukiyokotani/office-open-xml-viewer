import { COLOR, FONT, LANG, PPTX } from '../lib/grid.mjs';
import { field, header, pptxPackage, textBox } from '../lib/pptx.mjs';
import { attrs, esc } from '../lib/xml.mjs';

// Text filled with a gradient: a:rPr/a:gradFill. The gradient runs left to
// right (a:lin ang 0, scaled 0) across each run. Cyan to black keeps the
// direction readable on white; the solid runs are black.
const stop = (pos, rgb) => `<a:gs pos="${pos}"><a:srgbClr val="${rgb}"/></a:gs>`;
const grad = (...stops) => `<a:gradFill><a:gsLst>${stops.map(([pos, rgb]) => stop(pos, rgb)).join('')}</a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>`;
const TWO = grad([0, COLOR.accent], [100000, COLOR.ink]);
const THREE = grad([0, COLOR.ink], [50000, COLOR.accent], [100000, COLOR.ink]);
const SOLID = `<a:solidFill><a:srgbClr val="${COLOR.ink}"/></a:solidFill>`;

const SZ = PPTX.TYPE.text.sz;
const LEAD = PPTX.TYPE.text.leading;
// rPr children in schema order: fill, uFillTx.
const run = (text, fill, o = {}) => `<a:r><a:rPr${attrs({ lang: o.lang ?? LANG.latin, sz: SZ, u: o.u })}>${fill}${o.uFillTx ? '<a:uFillTx/>' : ''}</a:rPr><a:t>${esc(text)}</a:t></a:r>`;
const exactLead = `<a:lnSpc><a:spcPts val="${LEAD}"/></a:lnSpc>`;
const para = (runs, pPrInner = exactLead, pAttrs = {}) => ({ xml: `<a:p><a:pPr${attrs(pAttrs)}>${pPrInner}</a:pPr>${runs}</a:p>` });
const BR = `<a:br><a:rPr lang="${LANG.latin}" sz="${SZ}"/></a:br>`;

const A = textBox(3, 'Gradient runs', field(1, 6, 2, 2), [
  para(run('Two stops: cyan to black', TWO)),
  para(run('Three stops: black, cyan, black', THREE)),
  para(run('Solid black, ', SOLID) + run('gradient run', TWO) + run(', solid black', SOLID)),
  para(run('Underline follows the text fill', TWO, { u: 'sng', uFillTx: true })),
]);

// pPr children in schema order: lnSpc, bullet colour, bullet font, bullet char.
const BULLET = `<a:buFont typeface="${FONT.latin}"/><a:buChar char="&#x2022;"/>`;
const hang = { marL: PPTX.STEP, indent: -PPTX.STEP };
const B = textBox(4, 'Bullets', field(7, 12, 2, 2), [
  para(run('buClrTx: follows the fill', TWO), `${exactLead}<a:buClrTx/>${BULLET}`, hang),
  para(run('no bullet colour set', TWO), `${exactLead}${BULLET}`, hang),
  para(run('buClr black: own colour', TWO), `${exactLead}<a:buClr><a:srgbClr val="${COLOR.ink}"/></a:buClr>${BULLET}`, hang),
]);

const C = textBox(5, 'Line spacing 150 percent', field(1, 6, 3, 3), [
  para(run('Gradient text at 150 % line', THREE) + BR + run('spacing, second line', TWO), '<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>'),
]);

// Two vertical lines of East Asian text, right to left.
const JA = { lang: LANG.eastAsia };
const D = textBox(6, 'Vertical text', field(7, 8, 3, 4), [
  para(run('縦書き', TWO, JA)),
  para(run('文字列', THREE, JA)),
], '', { vert: 'eaVert' });

const note = (id, name, box, lines) => textBox(id, name, box, lines.map((text, i) => ({ style: 'caption', bold: i === 0, text })));

export default {
  id: 'pptx-022',
  slug: 'gradient-text-fill',
  format: 'pptx',
  title: 'Gradient-filled text',
  covers: [
    'ppt/slides/slide1.xml|a:rPr>a:gradFill',
    'ppt/slides/slide1.xml|a:gradFill>a:gsLst',
    'ppt/slides/slide1.xml|a:gs@pos',
    'ppt/slides/slide1.xml|a:gradFill>a:lin',
    'ppt/slides/slide1.xml|a:lin@ang',
    'ppt/slides/slide1.xml|a:lin@scaled',
    'ppt/slides/slide1.xml|a:rPr>a:solidFill',
    'ppt/slides/slide1.xml|a:rPr>a:uFillTx',
    'ppt/slides/slide1.xml|a:rPr@u=sng',
    'ppt/slides/slide1.xml|a:pPr>a:buClrTx',
    'ppt/slides/slide1.xml|a:pPr>a:buClr',
    'ppt/slides/slide1.xml|a:pPr>a:buChar',
    'ppt/slides/slide1.xml|a:lnSpc>a:spcPct',
    'ppt/slides/slide1.xml|a:bodyPr@vert=eaVert',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-022',
      title: 'Gradient-filled text',
      verify: [
        'Verify: every gradient run fades from its first to its last stop across the run, left to right, and is not drawn',
        'solid; bullets, underline and vertical text take the same fill where a caption says so.',
      ],
    }),
    A, B, C, D,
    note(7, 'Caption 1', field(1, 12, 4, 4), [
      'Row 2 left: a:rPr/a:gradFill, a:lin ang 0, scaled 0.',
      'Line 1: two stops, cyan (0 %) to black (100 %). Line 2: three stops, black, cyan at 50 %, black.',
      'Line 3: solid black, a gradient run, solid black: only the middle run fades.',
      'Line 4: a:rPr u=sng with a:uFillTx: the underline carries the same gradient as the text.',
    ]),
    note(8, 'Caption 2', field(9, 12, 3, 3), [
      'Row 3 left: a:lnSpc spcPct 150 %,',
      'two lines joined by a:br, 3 and 2 stops.',
      'Row 3 centre: a:bodyPr vert=eaVert.',
      'Two columns, right to left: 3 and 2 stops.',
      'Row 2 right: bullets, in order:',
      'buClrTx (bullet takes the fill),',
      'no bullet colour (same), buClr black.',
    ]),
  ]),
};
