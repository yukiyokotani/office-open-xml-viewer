import { COLOR, PPTX } from '../lib/grid.mjs';
import { field, header, pptxPackage, solid, textBox } from '../lib/pptx.mjs';

// Filled cells without vertical rules on a dark slide: the fills of
// neighbouring cells meet without a gap, wherever the column edge falls
// between device pixels. Thirteen columns divide the width of the slide area
// into lengths that are whole at no usual scale.
const COLUMNS = 13;
const TOTAL = PPTX.w(1, 12);
const WIDTH = Math.floor(TOTAL / COLUMNS);
const ROWS = 6;
const HEIGHT = 3 * PPTX.LINE;
const white = (text) => ({
  xml: `<a:p><a:pPr><a:lnSpc><a:spcPts val="${PPTX.TYPE.caption.leading}"/></a:lnSpc></a:pPr>`
    + `<a:r><a:rPr lang="en-GB" sz="${PPTX.TYPE.caption.sz}">${solid(COLOR.paper)}</a:rPr><a:t>${text}</a:t></a:r></a:p>`,
});

const cell = (row, column) => {
  const none = (edge) => `<a:ln${edge}><a:noFill/></a:ln${edge}>`;
  const rule = (edge) => `<a:ln${edge} w="12700">${solid(COLOR.ink)}</a:ln${edge}>`;
  return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB" sz="${PPTX.TYPE.caption.sz}">${solid(COLOR.ink)}<a:latin typeface="+mn-lt"/></a:rPr>`
    + `<a:t>${row * column}</a:t></a:r></a:p></a:txBody>`
    + `<a:tcPr marL="${PPTX.GUTTER}" marR="0" marT="0" marB="0" anchor="ctr">${none('L')}${none('R')}${rule('T')}${rule('B')}`
    + `${solid(row === 1 ? COLOR.accent : COLOR.paper)}</a:tcPr></a:tc>`;
};
const at = field(1, 12, 2, 3);
const range = (n) => Array.from({ length: n }, (_, i) => i + 1);
const TABLE = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Products"/>'
  + '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
  + `<p:xfrm><a:off x="${at.x}" y="${at.y}"/><a:ext cx="${TOTAL}" cy="${ROWS * HEIGHT}"/></p:xfrm>`
  + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
  + `<a:tbl><a:tblPr/><a:tblGrid>${`<a:gridCol w="${WIDTH}"/>`.repeat(COLUMNS - 1)}<a:gridCol w="${TOTAL - (COLUMNS - 1) * WIDTH}"/></a:tblGrid>`
  + range(ROWS).map((row) => `<a:tr h="${HEIGHT}">${range(COLUMNS).map((column) => cell(row, column)).join('')}</a:tr>`).join('')
  + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';

export default {
  id: 'pptx-040',
  slug: 'table-fills-dark-slide',
  format: 'pptx',
  title: 'Filled cells on a dark slide',
  covers: [
    'ppt/slides/slide1.xml|p:bgPr>a:solidFill',
    'ppt/slides/slide1.xml|a:tcPr>a:solidFill',
    'ppt/slides/slide1.xml|a:lnL>a:noFill',
    'ppt/slides/slide1.xml|a:lnR>a:noFill',
  ],
  parts: () => pptxPackage([
    header({
      id: 'pptx-040',
      title: 'Filled cells on a dark slide',
      verify: [
        'Verify: each row of the table is one unbroken band. No dark line stands between two of its columns,',
        'at any size of the slide; the only lines are the rules between the rows.',
      ],
    })
      .replaceAll(/<a:rPr([^>]*)\/>/g, `<a:rPr$1>${solid(COLOR.paper)}</a:rPr>`),
    TABLE,
    textBox(4, 'Caption', field(1, 12, 4, 4), [
      white(`Rows 1 to ${ROWS} times columns 1 to ${COLUMNS}; a column is ${WIDTH} EMU wide, the last takes the rest.`),
      white('Each cell: a:solidFill, a:lnL and a:lnR a:noFill, a:lnT and a:lnB 1 pt in the colour of the slide.'),
    ]),
  ], { slideBg: `<p:bg><p:bgPr>${solid(COLOR.ink)}<a:effectLst/></p:bgPr></p:bg>` }),
};
