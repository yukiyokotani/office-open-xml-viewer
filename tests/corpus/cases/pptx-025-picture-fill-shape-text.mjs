import { COLOR, OUTLINED_INSET, PPTX } from '../lib/grid.mjs';
import { png } from '../lib/png.mjs';
import { field, header, line, paragraph, pptxPackage, solid, textBox, xfrm } from '../lib/pptx.mjs';

// A p:sp whose spPr carries a:blipFill is a shape with a picture fill
// (ECMA-376 §20.1.8.14): its text body, outline and placeholder inheritance
// stay with the picture. Every card is outlined, so its text is inset by
// OUTLINED_INSET.
const PT = 12700;
const CARD = field(1, 3, 2, 2);
const W = Math.round(CARD.cx / PT);
const H = Math.round(CARD.cy / PT);
// Stretched picture: paper, a cyan band one column wide on the left edge and
// a 2 px ink frame, so the stretch to the geometry is visible at every edge.
const BAND = Math.round(PPTX.COL / PT);
const STRETCHED = png(W, H, [COLOR.paper, COLOR.ink, COLOR.accent], [
  [0, 0, BAND, H, 2],
  [0, 0, W, 2, 1], [0, H - 2, W, 2, 1], [0, 0, 2, H, 1], [W - 2, 0, 2, H, 1],
]);
// Tiled picture: a 12 px square with a 2 px cyan rule on its left edge;
// tiled at its native size it draws evenly spaced vertical rules.
const TILE_PX = PPTX.LINE / PT;
const TILE = png(TILE_PX, TILE_PX, [COLOR.paper, COLOR.accent], [[0, 0, 2, TILE_PX, 1]]);

const STRETCH = '<a:stretch><a:fillRect/></a:stretch>';
const blipFill = (rId, mode) => `<a:blipFill><a:blip r:embed="${rId}"/>${mode}</a:blipFill>`;
const OUTLINE = line(PT);
const INSET = OUTLINED_INSET;
const insetBodyPr = `<a:bodyPr wrap="square" lIns="${INSET}" tIns="${INSET}" rIns="${INSET}" bIns="${INSET}" anchor="t"><a:noAutofit/></a:bodyPr>`;
const cardText = (title, lines) => [
  paragraph({ style: 'text', bold: true, text: title }),
  ...lines.map((text) => paragraph({ style: 'caption', text })),
].join('');

const card = (id, name, box, geometry, fill, title, lines, txBox = true) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/>`
  + `<p:cNvSpPr${txBox ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr>`
  + `<p:spPr>${xfrm(box)}${geometry}${fill}${OUTLINE}</p:spPr>`
  + `<p:txBody>${insetBodyPr}<a:lstStyle/>${cardText(title, lines)}</p:txBody></p:sp>`;

const ROUND_RECT = '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>';
const RECT = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
// A pentagon pointing right: the path is in the shape's own coordinates.
const PENTAGON = (box) => {
  const tip = box.cx - PPTX.STEP;
  return '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
    + `<a:pathLst><a:path w="${box.cx}" h="${box.cy}">`
    + '<a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
    + `<a:lnTo><a:pt x="${tip}" y="0"/></a:lnTo>`
    + `<a:lnTo><a:pt x="${box.cx}" y="${box.cy / 2}"/></a:lnTo>`
    + `<a:lnTo><a:pt x="${tip}" y="${box.cy}"/></a:lnTo>`
    + `<a:lnTo><a:pt x="0" y="${box.cy}"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>`;
};

// The layout's body slot carries the picture fill, the outline and the
// insets; the slide placeholder has an empty spPr and only its own text.
const LAYOUT_SLOT = field(1, 6, 3, 3);
const layoutSlot = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Picture-filled body"/>`
  + '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="10"/></p:nvPr></p:nvSpPr>'
  + `<p:spPr>${xfrm(LAYOUT_SLOT)}${RECT}${blipFill('rId2', STRETCH)}${OUTLINE}</p:spPr>`
  + `<p:txBody>${insetBodyPr}<a:lstStyle><a:lvl1pPr marL="0" indent="0"><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/></a:lvl1pPr></a:lstStyle>`
  + '<a:p><a:endParaRPr lang="en-GB"/></a:p></p:txBody></p:sp>';
const slidePlaceholder = '<p:sp><p:nvSpPr><p:cNvPr id="8" name="Body"/>'
  + '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="10"/></p:nvPr></p:nvSpPr><p:spPr/>'
  + `<p:txBody><a:bodyPr/><a:lstStyle/>${cardText('E  Placeholder, layout picture fill', [
    'The layout body slot carries the stretched picture, the outline and the insets.',
    'The slide placeholder has an empty p:spPr and gives only this text.',
  ])}</p:txBody></p:sp>`;

export default {
  id: 'pptx-025',
  slug: 'picture-fill-shape-text',
  format: 'pptx',
  title: 'Picture-filled shapes with text',
  covers: [
    'ppt/slides/slide1.xml|p:spPr>a:blipFill',
    'ppt/slides/slide1.xml|a:blipFill>a:blip',
    'ppt/slides/slide1.xml|a:blipFill>a:stretch',
    'ppt/slides/slide1.xml|a:blipFill>a:tile',
    'ppt/slides/slide1.xml|a:tile@algn',
    'ppt/slides/slide1.xml|p:spPr>a:custGeom',
    'ppt/slides/slide1.xml|p:cNvSpPr@txBox',
    'ppt/slides/slide1.xml|p:sp>p:txBody',
    'ppt/slidelayouts/slidelayout1.xml|p:spPr>a:blipFill',
    'ppt/slidelayouts/slidelayout1.xml|p:ph@idx',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-025',
      title: 'Picture-filled shapes with text',
      verify: [
        'Verify: every card shows its text over its fill, inset 12 pt from the outline. A, C and E stretch a framed picture',
        'with a cyan band on the left to their outline; D and F repeat a cyan rule across the shape; B is the solid control.',
      ],
    }),
    card(3, 'Picture-filled text box', CARD, ROUND_RECT, blipFill('rId2', STRETCH), 'A  Picture fill', [
      'roundRect text box,',
      'a:blipFill with a:stretch.',
      'Text, insets and outline as in B.',
    ]),
    card(4, 'Solid control', field(4, 6, 2, 2), ROUND_RECT, solid(COLOR.accent), 'B  Solid fill', [
      'Control: the same text box',
      'with a solid cyan fill.',
      'Text, insets and outline as in A.',
    ]),
    card(5, 'Picture-filled free form', field(7, 9, 2, 2), PENTAGON(field(7, 9, 2, 2)), blipFill('rId2', STRETCH),
      'C  Free form', [
        'a:custGeom pentagon;',
        'the picture is clipped to it.',
        'Text rectangle: the full frame.',
      ], false),
    card(6, 'Tiled picture', field(10, 12, 2, 2), RECT, blipFill('rId3', '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>'),
      'D  Tiled picture', [
        'a:tile at 100 %: a 12 × 12 px',
        'picture repeated from',
        'the top-left corner.',
      ], false),
    slidePlaceholder,
    // MS-OI29500 §20.1.8(a): with no fill mode anywhere in its chain, a picture
    // fill takes the base default tile (algn=tl, 100 %, no offset), as in D.
    card(10, 'Picture fill without a mode', field(7, 9, 3, 3), RECT, blipFill('rId3', ''),
      'F  No fill mode', [
        'a:blipFill with neither',
        'a:stretch nor a:tile;',
        'drawn like D.',
      ], false),
    textBox(9, 'Caption', field(10, 12, 3, 3), [
      { style: 'caption', text: `Stretched picture: ${W} × ${H} px, ${BAND} px cyan band, 2 px ink frame.` },
      { style: 'caption', text: `Tiled picture: ${TILE_PX} × ${TILE_PX} px, 2 px cyan rule on its left edge.` },
    ]),
  ], {
    parts: { 'ppt/media/image1.png': STRETCHED, 'ppt/media/image2.png': TILE },
    rels: [['rId2', 'image', '../media/image1.png'], ['rId3', 'image', '../media/image2.png']],
    defaults: { png: 'image/png' },
    layout: {
      type: 'obj',
      name: 'Picture-filled body',
      shapes: layoutSlot,
      rels: [['rId2', 'image', '../media/image1.png']],
    },
  }),
};
