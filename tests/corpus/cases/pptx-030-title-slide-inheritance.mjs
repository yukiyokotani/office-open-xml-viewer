import { COLOR, PPTX } from '../lib/grid.mjs';
import { png } from '../lib/png.mjs';
import { NO_LINE, field, header, pptxPackage, shape, solid, textBox, xfrm } from '../lib/pptx.mjs';

// What a title slide takes from its layout and master: the bodyPr of the
// master's title and body for ctrTitle and subTitle, the geometry of a picture
// placeholder, and no artwork at all under showMasterSp="0".
const PICTURE = field(9, 12, 2, 3);
// Two cyan and two black quarters, so the clip shows at every corner.
// Half a point per pixel.
const W = PICTURE.cx / 25400;
const H = PICTURE.cy / 25400;
const QUARTERS = png(W, H, [COLOR.accent, COLOR.ink], [[0, 0, W / 2, H / 2, 1], [W / 2, H / 2, W / 2, H / 2, 1]]);

const lvl1 = (type, extra = '') => `<a:lvl1pPr marL="0" indent="0"><a:lnSpc><a:spcPts val="${type.leading}"/></a:lnSpc><a:buNone/>`
  + `<a:defRPr sz="${type.sz}"${extra}><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr>`;
const TX_STYLES = `<p:txStyles><p:titleStyle>${lvl1(PPTX.TYPE.title, ' b="1"')}</p:titleStyle>`
  + `<p:bodyStyle>${lvl1(PPTX.TYPE.text)}</p:bodyStyle><p:otherStyle>${lvl1(PPTX.TYPE.text)}</p:otherStyle></p:txStyles>`;

const placeholder = (id, name, ph, spPr, body, runs = '<a:endParaRPr lang="en-GB"/>') => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/>`
  + `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr>`
  + `<p:txBody><a:bodyPr${body}/><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp>`;
const run = (text, props = '') => `<a:r><a:rPr lang="en-GB">${props}</a:rPr><a:t>${text}</a:t></a:r>`;
const ROUND = '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst></a:prstGeom>';

const TITLE = field(1, 8, 2, 2);
const SUBTITLE = field(1, 8, 3, 3);
const picture = `<p:pic><p:nvPicPr><p:cNvPr id="5" name="Picture"/><p:cNvPicPr><a:picLocks noGrp="1"/></p:cNvPicPr><p:nvPr><p:ph type="pic" idx="13"/></p:nvPr></p:nvPicPr>`
  + `<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(PICTURE)}</p:spPr></p:pic>`;

export default {
  id: 'pptx-030',
  slug: 'title-slide-inheritance',
  format: 'pptx',
  title: 'Title slide inheritance',
  insets: true,
  covers: [
    'ppt/slides/slide1.xml|p:sld@showMasterSp',
    'ppt/slides/slide1.xml|p:ph@type=ctrTitle',
    'ppt/slides/slide1.xml|p:ph@type=subTitle',
    'ppt/slides/slide1.xml|p:ph@type=pic',
    'ppt/slides/slide1.xml|a:rPr>a:hlinkClick',
    'ppt/slides/slide1.xml|a:rPr>a:solidFill',
    'ppt/slidemasters/slidemaster1.xml|a:bodyPr@anchor',
    'ppt/slidemasters/slidemaster1.xml|a:bodyPr@lIns',
  ],
  parts: () => {
    const parts = pptxPackage([
      header({
        id: 'pptx-030',
        title: 'Title slide inheritance',
        verify: [
          'Verify: the title stands at the foot of row 2 and the subtitle in the middle of row 3, both on column 2; the picture',
          'has round corners; the link is black and underlined; no cyan band crosses the foot of the slide.',
        ],
      }),
      placeholder(3, 'Title', 'type="ctrTitle"', '', '', run('ctrTitle: master title')),
      placeholder(4, 'Subtitle', 'type="subTitle" idx="1"', '', '', run('subTitle: master body. ')
        + run('A linked run', `${solid(COLOR.accent)}<a:hlinkClick r:id="rId3"/>`)),
      picture,
      textBox(6, 'Caption', field(1, 8, 4, 4), [
        { style: 'caption', text: `Master: title anchor b, body anchor ctr, both lIns ${PPTX.STEP} EMU. The layout and the slide leave a:bodyPr empty.` },
        { style: 'caption', text: 'Picture: its own a:xfrm and no geometry; the layout slot is a roundRect, adj 25 %.' },
        { style: 'caption', text: `Link: a:solidFill ${COLOR.accent} on the run gives way to the theme hyperlink colour ${COLOR.ink}.` },
        { style: 'caption', text: 'p:sld showMasterSp="0": the band belongs to the layout and is hidden with the master shapes.' },
      ]),
    ], {
      parts: { 'ppt/media/image1.png': QUARTERS },
      defaults: { png: 'image/png' },
      rels: [['rId2', 'image', '../media/image1.png'], ['rId3', 'hyperlink', 'https://example.com/', 'External']],
      master: {
        shapes: placeholder(2, 'Title', 'type="title"', xfrm(field(1, 12, 2, 2)), ` lIns="${PPTX.STEP}" tIns="0" rIns="0" bIns="0" anchor="b"`)
          + placeholder(3, 'Body', 'type="body" idx="1"', xfrm(field(1, 12, 3, 4)), ` lIns="${PPTX.STEP}" tIns="0" rIns="0" bIns="0" anchor="ctr"`),
        txStyles: TX_STYLES,
      },
      layout: {
        type: 'title',
        name: 'Title slide',
        shapes: shape(6, 'Band', { ...field(1, 12, 4, 4), y: PPTX.y(4) + PPTX.ROW - PPTX.LINE, cy: PPTX.LINE }, 'rect', solid(COLOR.accent), NO_LINE)
          + placeholder(2, 'Title', 'type="ctrTitle"', xfrm(TITLE), '')
          + placeholder(3, 'Subtitle', 'type="subTitle" idx="1"', xfrm(SUBTITLE), '')
          + placeholder(4, 'Picture', 'type="pic" idx="13"', xfrm(PICTURE) + ROUND, ''),
      },
    });
    parts['ppt/slides/slide1.xml'] = parts['ppt/slides/slide1.xml'].replace('<p:sld ', '<p:sld showMasterSp="0" ');
    return parts;
  },
};
