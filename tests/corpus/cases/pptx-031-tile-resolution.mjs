import { COLOR, OUTLINED_INSET, PPTX } from '../lib/grid.mjs';
import { png } from '../lib/png.mjs';
import { field, header, line, paragraph, pptxPackage, solid, xfrm } from '../lib/pptx.mjs';

// The size of a picture tile (ECMA-376 §20.1.8.14, §20.1.8.58): its pixels at
// a:blipFill@dpi, or, where that is absent or zero, at the resolution the
// picture itself states. One picture of one inch at 72 DPI, 72 × 72 px with a
// cyan rule on its left and top edges, is stored four times and differs only
// in the resolution its header states.
const PX = 72;
const RULE = 2;
const PICTURES = [72, 150, 300, undefined].map((dpi, i) => ({
  dpi,
  path: `image${i + 1}.png`,
  rId: `rId${i + 2}`,
  bytes: png(PX, PX, [COLOR.paper, COLOR.accent], [[0, 0, RULE, PX, 1], [0, 0, PX, RULE, 1]], dpi),
}));
const [AT_72, , AT_300, UNSTATED] = PICTURES;
const STATED = 150;
const rel = (picture, rId = picture.rId) => [rId, 'image', `../media/${picture.path}`];

const tiled = (rId, dpi) => `<a:blipFill${dpi === undefined ? '' : ` dpi="${dpi}"`} rotWithShape="1"><a:blip r:embed="${rId}"/><a:srcRect/>`
  + '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>';

const labels = (picture, dpi) => [
  picture.dpi ? `Picture: ${picture.dpi} DPI` : 'Picture: none stated',
  dpi === undefined ? 'a:blipFill without dpi' : `a:blipFill dpi="${dpi}"`,
  // The unstated resolution is 96 DPI.
  `Period: ${PX * 72 / (dpi || picture.dpi || 96)} pt`,
];

const card = (id, box, fill, texts) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${texts[0].replace(': ', ' ')}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
  + `<p:spPr>${xfrm(box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}${line(12700)}</p:spPr>`
  + `<p:txBody><a:bodyPr wrap="square" ${['lIns', 'tIns', 'rIns', 'bIns'].map((side) => `${side}="${OUTLINED_INSET}"`).join(' ')} anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>`
  + `${texts.map((text, i) => paragraph({ style: 'caption', bold: i === 0, text })).join('')}</p:txBody></p:sp>`;

const background = (n, picture, dpi) => ({
  bg: `<p:bg><p:bgPr>${tiled('rId2', dpi)}<a:effectLst/></p:bgPr></p:bg>`,
  rels: [rel(picture, 'rId2')],
  shapes: [card(2, field(1, 3, 1, 1), solid(COLOR.paper), [
    `pptx-031, slide ${n}: background`, ...labels(picture, dpi),
    'Verify: a tile starts in the top',
    'left corner of the slide.',
  ])],
});

export default {
  id: 'pptx-031',
  slug: 'tile-resolution',
  format: 'pptx',
  title: 'Tile resolution',
  covers: [
    'ppt/slides/slide1.xml|a:blipFill@dpi',
    'ppt/slides/slide1.xml|a:blipFill>a:tile',
    'ppt/slides/slide2.xml|p:bgPr>a:blipFill',
    'ppt/slides/slide2.xml|a:blipFill>a:tile',
    'ppt/slides/slide3.xml|a:blipFill@dpi',
    'ppt/slides/slide4.xml|a:blipFill@dpi',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-031',
      title: 'Tile resolution',
      verify: [
        `Verify: the cyan rules repeat at the period each field names. One ${PX} × ${PX} px picture, stored with four resolutions: without`,
        `dpi (row 2) or with dpi="0" (row 3) its own resolution sets the period; with dpi="${STATED}" (row 4) all four are alike.`,
      ],
    }),
    ...[undefined, 0, STATED].flatMap((dpi, r) => PICTURES.map((picture, c) => (
      card(3 + r * PICTURES.length + c, field(1 + 3 * c, 3 + 3 * c, 2 + r, 2 + r), tiled(picture.rId, dpi), labels(picture, dpi))))),
  ], {
    parts: Object.fromEntries(PICTURES.map((picture) => [`ppt/media/${picture.path}`, picture.bytes])),
    rels: PICTURES.map((picture) => rel(picture)),
    defaults: { png: 'image/png' },
    slides: [background(2, AT_72), background(3, AT_300, 0), background(4, UNSTATED, STATED)],
  }),
};
