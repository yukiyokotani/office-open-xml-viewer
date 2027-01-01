import { COLOR, FONT, LANG, PPTX } from '../lib/grid.mjs';
import { NO_LINE, field, header, pptxPackage, solid, textBox, xfrm } from '../lib/pptx.mjs';

// Where a line starts and ends inside a text box: the marker and the text of a
// list paragraph (ECMA-376 §21.1.2.2.7 marL and indent), the same margins in a
// right-to-left paragraph, tab stops beside a hanging first line
// (§21.1.2.2.13), the spaces that end an aligned line, and insets larger than
// the shape (§21.1.2.1.1).
const { STEP, GUTTER, LINE } = PPTX;
const ARABIC = 'أبجد هوز حطي كلمن';
const NUMBER = '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod" startAt="100"/>';
const DASH = `<a:buFont typeface="${FONT.latin}"/><a:buChar char="–"/>`;
const tabs = (...stops) => `<a:tabLst>${stops.map(([pos, algn]) => `<a:tab pos="${pos}" algn="${algn}"/>`).join('')}</a:tabLst>`;

const para = ({ marL = 0, marR = 0, indent = 0, algn = 'l', rtl = 0, bullet = '<a:buNone/>', stops = '', runs, text }) => {
  const rPr = rtl
    ? `<a:rPr lang="ar-SA" sz="1000"><a:cs typeface="${FONT.arabic}"/></a:rPr>`
    : `<a:rPr lang="${LANG.latin}" sz="1000"/>`;
  const run = (t) => (t === '\n' ? `<a:br>${rPr}</a:br>` : `<a:r>${rPr}<a:t>${t}</a:t></a:r>`);
  return `<a:p><a:pPr marL="${marL}" marR="${marR}" indent="${indent}" algn="${algn}" rtl="${rtl}">`
    + `<a:lnSpc><a:spcPts val="${PPTX.TYPE.caption.leading}"/></a:lnSpc>${bullet}${stops}</a:pPr>${(runs ?? [text]).map(run).join('')}</a:p>`;
};

const framed = (id, name, box, paragraphs, body = 'wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"', anchor = 't') => (
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>`
  + `<p:spPr>${xfrm(box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${solid(COLOR.accent)}${NO_LINE}</p:spPr>`
  + `<p:txBody><a:bodyPr ${body} anchor="${anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${paragraphs.map(para).join('')}</p:txBody></p:sp>`);

const column = (i, row) => field(1 + 3 * i, 3 + 3 * i, row, row);
const LIST = 'Text of the first line, which wraps on to a second line';
const CROSSED = { tIns: 5 * LINE, bIns: 6 * LINE };

export default {
  id: 'pptx-032',
  slug: 'paragraph-regions',
  format: 'pptx',
  title: 'Margins, tabs and line ends',
  insets: true,
  covers: [
    'ppt/slides/slide1.xml|a:pPr@marR',
    'ppt/slides/slide1.xml|a:pPr@rtl',
    'ppt/slides/slide1.xml|a:pPr@algn=just',
    'ppt/slides/slide1.xml|a:buAutoNum@startAt',
    'ppt/slides/slide1.xml|a:bodyPr@wrap=none',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-032',
      title: 'Margins, tabs and line ends',
      verify: [
        'Verify: no marker covers its text and no line starts outside its box; the text after “100.” begins where the number ends.',
        'Row 3 counts the margins and stops from the right. Row 4: aligned lines ignore the spaces at their ends if the box wraps.',
      ],
    }),
    framed(3, 'Wide marker', column(0, 2), [
      { marL: GUTTER, indent: -GUTTER, bullet: NUMBER, text: LIST },
      { marL: GUTTER, indent: GUTTER, bullet: DASH, text: 'marL 12 pt, indent 12 pt' },
    ]),
    framed(4, 'Hanging past the edge', column(1, 2), [
      { marL: 0, indent: -STEP, bullet: DASH, text: LIST },
      { marL: GUTTER, indent: -STEP, text: LIST },
    ]),
    framed(5, 'Aligned lists', column(2, 2), [
      { marL: STEP, indent: -STEP, algn: 'ctr', bullet: DASH, text: 'algn ctr' },
      { marL: STEP, indent: -STEP, algn: 'r', bullet: DASH, text: 'algn r' },
      { marL: GUTTER, indent: -GUTTER, algn: 'just', bullet: NUMBER, text: LIST },
    ]),
    framed(6, 'Tabs of a hanging line', column(3, 2), [
      { marL: STEP, indent: -STEP, stops: tabs([STEP / 2, 'l'], [2 * STEP, 'l']), text: 'A\tstop\tmarL\tstop' },
      { marL: STEP, indent: -STEP, bullet: DASH, stops: tabs([STEP / 2, 'l'], [2 * STEP, 'l']), text: 'text\tstop' },
    ]),
    framed(7, 'Right-to-left margins', column(0, 3), [
      { algn: 'r', rtl: 1, marL: STEP, text: ARABIC },
      { algn: 'r', rtl: 1, marR: GUTTER, indent: STEP, text: ARABIC },
    ]),
    framed(8, 'Right-to-left lists', column(1, 3), [
      { algn: 'r', rtl: 1, marL: STEP, indent: -STEP, bullet: DASH, text: ARABIC },
      { algn: 'r', rtl: 1, marL: GUTTER, indent: -GUTTER, bullet: NUMBER, text: ARABIC },
    ]),
    framed(9, 'Right-to-left alignment', column(2, 3), [
      { algn: 'ctr', rtl: 1, marL: STEP, indent: -STEP, bullet: DASH, text: ARABIC },
      { algn: 'l', rtl: 1, marR: STEP, text: ARABIC },
    ]),
    framed(10, 'Right-to-left tabs', column(3, 3), [
      { algn: 'r', rtl: 1, stops: tabs([STEP, 'l'], [2 * STEP, 'l']), text: 'أ\tب\tج' },
      { algn: 'r', rtl: 1, stops: tabs([STEP, 'r'], [2 * STEP, 'r']), text: 'أ\tب\tج' },
      { algn: 'r', rtl: 1, marL: STEP, indent: -STEP, stops: tabs([2 * STEP, 'r']), text: 'أ\tب\tج' },
    ]),
    framed(11, 'Spaces at line ends', column(0, 4), [
      { algn: 'ctr', runs: ['six spaces, a:br      ', '\n', 'centred'] },
      { algn: 'r', runs: ['six spaces, a:br      ', '\n', 'flush right'] },
      { algn: 'r', text: 'no-break spaces\u00a0\u00a0\u00a0\u00a0' },
    ]),
    framed(12, 'Spaces without wrapping', column(1, 4), [
      { algn: 'ctr', text: 'wrap none, six spaces      ' },
      { algn: 'r', text: 'wrap none, six spaces      ' },
    ], 'wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"'),
    ...['t', 'ctr', 'b'].map((anchor, i) => framed(13 + i, `Crossed insets ${anchor}`, field(7 + i, 7 + i, 4, 4),
      [{ text: anchor }], `wrap="square" lIns="0" tIns="${CROSSED.tIns}" rIns="0" bIns="${CROSSED.bIns}"`, anchor)),
    textBox(16, 'Caption', field(10, 12, 4, 4), [
      { style: 'caption', text: 'Column module 75 pt, gutter 12 pt.' },
      { style: 'caption', text: 'Columns 7 to 9: tIns 60 pt and bIns' },
      { style: 'caption', text: '72 pt in a box of 108 pt, anchors t,' },
      { style: 'caption', text: 'ctr and b: the edges cross at 48 pt.' },
    ]),
  ]),
};
