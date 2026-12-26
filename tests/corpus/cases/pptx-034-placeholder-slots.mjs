import { PPTX } from '../lib/grid.mjs';
import { bodyPr, field, header, pptxPackage, textBox, xfrm } from '../lib/pptx.mjs';

// A layout with two body slots. Only the first sets an anchor, an alignment and
// run properties; the second leaves them out and must not take them from its
// sibling (ECMA-376 §19.3.1.36: idx names the slot).
const lvl = (n, type, extra = '') => `<a:lvl${n}pPr marL="${(n - 1) * PPTX.STEP}" indent="0">`
  + `<a:lnSpc><a:spcPts val="${type.leading}"/></a:lnSpc><a:buNone/>`
  + `<a:defRPr sz="${type.sz}"${extra}><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl${n}pPr>`;
const TX_STYLES = '<p:txStyles>'
  + `<p:titleStyle>${lvl(1, PPTX.TYPE.title, ' b="1"')}</p:titleStyle>`
  + `<p:bodyStyle>${lvl(1, PPTX.TYPE.text)}</p:bodyStyle>`
  + `<p:otherStyle>${lvl(1, PPTX.TYPE.text)}</p:otherStyle>`
  + '</p:txStyles>';

const LEFT = field(1, 6, 2, 2);
const RIGHT = field(7, 12, 2, 2);
const LEFT_BELOW = field(1, 6, 3, 3);
const RIGHT_BELOW = field(7, 12, 3, 3);
const RULE = '<a:ln w="12700"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln>';

const shape = (id, name, phXml, spPr, body, listStyle, paragraph) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/>`
  + `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml}</p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr>`
  + `<p:txBody>${body}${listStyle ? `<a:lstStyle>${listStyle}</a:lstStyle>` : '<a:lstStyle/>'}<a:p>${paragraph}</a:p></p:txBody></p:sp>`;
const bodyAt = (anchor) => bodyPr().replace(' anchor="t"', anchor && ` anchor="${anchor}"`);
const EMPTY = '<a:endParaRPr lang="en-GB"/>';
const slot = (id, name, idx, box, body, listStyle) =>
  shape(id, name, `<p:ph type="body" sz="quarter" idx="${idx}"/>`, xfrm(box), body, listStyle, EMPTY);
const slidePh = (id, name, idx, text, box) =>
  shape(id, name, `<p:ph type="body" sz="quarter" idx="${idx}"/>`, (box ? xfrm(box) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' : '') + RULE,
    '<a:bodyPr/>', '', `<a:r><a:rPr lang="en-GB"/><a:t>${text}</a:t></a:r>`);

export default {
  id: 'pptx-034',
  slug: 'placeholder-slots',
  format: 'pptx',
  title: 'Two layout slots of one type',
  covers: [
    'ppt/slides/slide1.xml|p:ph@type=body',
    'ppt/slides/slide1.xml|p:ph@idx',
    'ppt/slidelayouts/slidelayout1.xml|a:bodyPr@anchor=ctr',
    'ppt/slidelayouts/slidelayout1.xml|a:lvl1pPr@algn=ctr',
    'ppt/slidelayouts/slidelayout1.xml|a:defRPr@b',
    'ppt/slidelayouts/slidelayout1.xml|a:defRPr@i',
    'ppt/slidelayouts/slidelayout1.xml|a:defRPr@cap=all',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-034',
      title: 'Two layout slots of one type',
      verify: [
        'Verify: the left boxes are centred both ways, bold italic capitals; the right boxes start',
        'top left in regular lower case.',
      ],
    }),
    slidePh(3, 'First slot', 10, 'Slot idx 10'),
    slidePh(4, 'Second slot', 11, 'Slot idx 11'),
    slidePh(5, 'First slot moved', 10, 'Slot idx 10, own position', LEFT_BELOW),
    slidePh(6, 'Second slot moved', 11, 'Slot idx 11, own position', RIGHT_BELOW),
    textBox(7, 'Caption', field(1, 12, 4, 4), [
      { style: 'caption', text: 'Layout: two body slots. idx 10 sets anchor="ctr", algn="ctr", b, i and cap="all"; idx 11 sets none of them.' },
      { style: 'caption', text: 'Slide: every placeholder names its slot by idx and sets no text property of its own.' },
    ]),
  ], {
    master: {
      shapes: shape(2, 'Body', '<p:ph type="body" idx="1"/>', xfrm(field(1, 12, 2, 3)), bodyAt(''), '', EMPTY),
      txStyles: TX_STYLES,
    },
    layout: {
      type: 'obj',
      name: 'Two body slots',
      shapes: slot(2, 'First slot', 10, LEFT, bodyAt('ctr'),
        '<a:lvl1pPr algn="ctr"><a:defRPr b="1" i="1" cap="all"/></a:lvl1pPr>')
        + slot(3, 'Second slot', 11, RIGHT, bodyAt(''), ''),
    },
  }),
};
