import { LANG, PPTX } from '../lib/grid.mjs';
import { bodyPr, field, header, pptxPackage, table, textBox, xfrm } from '../lib/pptx.mjs';
import { attrs } from '../lib/xml.mjs';

// Where a tab character stops depends on the list-style tier that authors
// defTabSz or a:tabLst, resolved per property, nearest tier first:
//   paragraph a:pPr, then shape or cell a:lstStyle, then
//   - placeholder: layout slot, master placeholder, p:txStyles class;
//   - other shape: p:defaultTextStyle (not p:otherStyle);
//   - table cell: master p:otherStyle (not p:defaultTextStyle).
// Every line is "0 TAB 1 ...": digit n sits at the nth tab stop, measured from
// the left edge of the text (zero inset), so the stops can be read off the
// slide against the grid. A baseline is 152400 EMU (12 pt).
const LINE = PPTX.LINE;
const SZ = PPTX.TYPE.text.sz;
const LEAD = PPTX.TYPE.text.leading;
const SHAPE_TAB = 3 * LINE; // 36 pt: shape lstStyle defTabSz
const BODY_TAB = 9 * LINE; // 108 pt: master bodyStyle a:tab
const OTHER_TAB = 4 * LINE; // 48 pt: master otherStyle defTabSz
const DEFAULT_TAB = 914400; // 72 pt: the application default, 1 in
const pt = (emu) => emu / 12700;

const ROW_PITCH = 3 * LINE; // each item: label (2 lines of 10 pt) and a 24 pt tab line
const itemY = (i) => PPTX.y(2) + i * ROW_PITCH;
const labelBox = (i) => ({ x: PPTX.x(1), y: itemY(i), cx: PPTX.w(1, 5), cy: 2 * LINE });
const tabBox = (i) => ({ x: PPTX.x(6), y: itemY(i), cx: PPTX.w(6, 12), cy: 2 * LINE });

const pPrKids = `<a:lnSpc><a:spcPts val="${LEAD}"/></a:lnSpc>`;
const tabPara = (text, pAttrs = {}) => ({ xml: `<a:p><a:pPr${attrs(pAttrs)}>${pPrKids}</a:pPr><a:r><a:rPr lang="${LANG.latin}" sz="${SZ}"/><a:t>${text}</a:t></a:r></a:p>` });
const label = (id, i, title, expect) => textBox(id, `Label ${i + 1}`, labelBox(i), [
  { style: 'caption', bold: true, text: title },
  { style: 'caption', text: expect },
]);

const ph = (id, name, phXml, box) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/>`
  + `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml}</p:nvPr></p:nvSpPr>`
  + `<p:spPr>${box ? xfrm(box) : ''}</p:spPr>`
  + `<p:txBody>${box ? bodyPr() : '<a:bodyPr/>'}<a:lstStyle/><a:p><a:endParaRPr lang="${LANG.latin}"/></a:p></p:txBody></p:sp>`;

const FONTS = '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/>';
const defRPr = `<a:defRPr sz="${SZ}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>${FONTS}</a:defRPr>`;
// pPr children in schema order: lnSpc, bullets, tabLst, defRPr.
const TX_STYLES = '<p:txStyles>'
  + `<p:titleStyle><a:lvl1pPr marL="0" indent="0" algn="l">${defRPr}</a:lvl1pPr></p:titleStyle>`
  + `<p:bodyStyle><a:lvl1pPr marL="0" indent="0" algn="l"><a:buNone/><a:tabLst><a:tab pos="${BODY_TAB}" algn="l"/></a:tabLst>${defRPr}</a:lvl1pPr></p:bodyStyle>`
  + `<p:otherStyle><a:lvl1pPr marL="0" indent="0" algn="l" defTabSz="${OTHER_TAB}">${defRPr}</a:lvl1pPr></p:otherStyle>`
  + '</p:txStyles>';

const SHAPE_LST = `<a:lvl1pPr defTabSz="${SHAPE_TAB}"/>`;

// Item 2 is a body placeholder bound to the layout slot idx 1.
const bodyPlaceholder = `<p:sp><p:nvSpPr><p:cNvPr id="5" name="Body placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>`
  + `<p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm(tabBox(1))}</p:spPr>`
  + `<p:txBody>${bodyPr()}<a:lstStyle/>${tabPara('0\t1').xml}</p:txBody></p:sp>`;

const slide = [
  header({
    id: 'pptx-023',
    title: 'Tab stops through the list-style chain',
    verify: [
      'Verify: digit n sits at the nth stop named in the left column, measured from the left edge of the text; the nearest tier',
      'that authors defTabSz or a:tabLst decides. Item 3: tab advance is zero (0 and 1 touch). Item 5: otherStyle is ignored.',
    ],
  }),
  // 1: shape lstStyle
  label(3, 0, '1  Shape a:lstStyle, defTabSz 457200', `Stops every ${pt(SHAPE_TAB)} pt: digits at 0, 36, 72, 108 pt.`),
  textBox(4, 'Tabs 1', tabBox(0), [tabPara('0\t1\t2\t3')], SHAPE_LST),
  // 2: master bodyStyle tab list through a placeholder
  label(6, 1, '2  Body placeholder, master bodyStyle a:tabLst', `One stop at 1371600 EMU, algn l: digits at 0 and ${pt(BODY_TAB)} pt.`),
  bodyPlaceholder,
  // 3: explicit defTabSz 0
  label(7, 2, '3  Paragraph defTabSz 0 over a shape defTabSz 457200', 'Authored zero: the tab advances nothing; 0 and 1 touch.'),
  textBox(8, 'Tabs 3', tabBox(2), [tabPara('0\t1', { defTabSz: 0 })], SHAPE_LST),
  // 4: table cell through the master otherStyle
  label(9, 3, '4  Table cell, master otherStyle defTabSz 609600', `Stops every ${pt(OTHER_TAB)} pt: digits at 0, 48, 96 pt.`),
  table(10, 'Cell tabs', { x: PPTX.x(6), y: itemY(3), cx: PPTX.w(6, 12), cy: 2 * LINE }, [PPTX.w(6, 12)], [
    { h: 2 * LINE, cells: [{ text: '0\t1\t2' }] },
  ]),
  // 5: plain shape, defaultTextStyle
  label(11, 4, '5  Plain text box, no lstStyle', `defaultTextStyle sets none: stop at ${pt(DEFAULT_TAB)} pt (1 in); otherStyle unused.`),
  textBox(12, 'Tabs 5', tabBox(4), [tabPara('0\t1')]),
];

export default {
  id: 'pptx-023',
  slug: 'tab-stops-list-style-chain',
  format: 'pptx',
  title: 'Tab stops through the list-style chain',
  covers: [
    'ppt/slides/slide1.xml|a:lstStyle>a:lvl1pPr',
    'ppt/slides/slide1.xml|a:lvl1pPr@defTabSz',
    'ppt/slides/slide1.xml|a:pPr@defTabSz',
    'ppt/slides/slide1.xml|p:ph@idx',
    'ppt/slidemasters/slidemaster1.xml|p:bodyStyle>a:lvl1pPr',
    'ppt/slidemasters/slidemaster1.xml|a:lvl1pPr>a:tabLst',
    'ppt/slidemasters/slidemaster1.xml|a:tabLst>a:tab',
    'ppt/slidemasters/slidemaster1.xml|a:tab@pos',
    'ppt/slidemasters/slidemaster1.xml|a:tab@algn=l',
    'ppt/slidemasters/slidemaster1.xml|p:otherStyle>a:lvl1pPr',
    'ppt/slidemasters/slidemaster1.xml|a:lvl1pPr@defTabSz',
    'ppt/slides/slide1.xml|a:tbl>a:tr',
  ],
  parts: () => pptxPackage(slide, {
    master: { shapes: ph(3, 'Body', '<p:ph type="body" idx="1"/>', field(6, 12, 2, 4)), txStyles: TX_STYLES },
    layout: { type: 'obj', name: 'Body', shapes: ph(3, 'Body', '<p:ph idx="1"/>') },
  }),
};
