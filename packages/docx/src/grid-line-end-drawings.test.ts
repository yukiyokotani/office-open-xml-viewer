import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

// WORD_GRID_LINE_CONTENT_FIT_ADMISSION for lines that hold a picture or only
// anchors: on a grid, half of the cells' spare room may hang below the page.
beforeAll(() => initParser());

const EMU = 12700;
const graphic = (cx: number, cy: number) => '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
  + '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr>'
  + `<pic:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`
  + '<a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic>';
const inline = (heightPt: number) => '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
  + `<wp:extent cx="${20 * EMU}" cy="${heightPt * EMU}"/><wp:docPr id="1" name="P"/>${graphic(20 * EMU, heightPt * EMU)}</wp:inline></w:drawing>`;
const anchored = '<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
  + '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
  + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
  + `<wp:extent cx="${20 * EMU}" cy="${5 * EMU}"/><wp:wrapNone/><wp:docPr id="1" name="P"/>${graphic(20 * EMU, 5 * EMU)}</wp:anchor></w:drawing>`;

/** Whether the paragraph of `drawing` stays on a page with `leftPt` left. */
async function stays(drawing: string, leftPt: number): Promise<boolean> {
  const { pictures } = await paintedDocument(
    `<w:p><w:pPr><w:spacing w:line="${(648 - leftPt) * 20}" w:lineRule="exact"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>`
    + `<w:p><w:pPr><w:rPr><w:sz w:val="22"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="22"/></w:rPr>${drawing}</w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p>`, {
      section: '<w:docGrid w:type="lines" w:linePitch="360"/>',
      parts: { 'word/media/p.png': 'x' },
      relationships: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>',
      contentTypes: '<Default Extension="png" ContentType="image/png"/>',
    });
  return pictures.length > 0;
}

describe('the last grid line of a page', () => {
  // Cells of 72, 54 and 36pt: the line needs (cells + picture) / 2.
  it.each([[56, 64], [40, 47], [20, 28]])('holds a %dpt picture with %dpt left', async (heightPt, needPt) => {
    expect(await stays(inline(heightPt), needPt - 1)).toBe(false);
    expect(await stays(inline(heightPt), needPt)).toBe(true);
  });

  it('holds a paragraph of one anchor as it holds an empty one', async () => {
    expect(await stays(anchored, 13)).toBe(false);
    expect(await stays(anchored, 17)).toBe(true);
  });
});

describe('the grid cells of a picture line', () => {
  /** The advance of a picture line; `position` is the raise in half-points. */
  async function advance(position: number, spacing: string, heightPt = 20, text = '', vertical = false): Promise<number> {
    const line = `<w:p><w:pPr>${spacing}</w:pPr><w:r><w:rPr><w:position w:val="${position}"/></w:rPr>${inline(heightPt)}</w:r>${text}</w:p>`;
    const { pictures } = await paintedDocument(line + line, {
      section: (vertical ? '<w:textDirection w:val="tbRl"/>' : '') + '<w:docGrid w:type="lines" w:linePitch="360"/>',
      parts: { 'word/media/p.png': 'x' },
      relationships: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>',
      contentTypes: '<Default Extension="png" ContentType="image/png"/>',
    });
    const [first, second] = pictures.map(({ box }) => box);
    return vertical ? first!.left - second!.left : second!.top - first!.top;
  }
  const spacing = (line: number, rule: string) => `<w:spacing w:line="${line}" w:lineRule="${rule}"/>`;

  it.each([0, 6, 12, 24, -6, -12, -24])('gives a picture raised by %d half-points two cells', async (position) => {
    for (const each of ['', spacing(276, 'auto'), spacing(200, 'atLeast'), spacing(600, 'atLeast')]) {
      expect(await advance(position, each)).toBeCloseTo(36, 6);
    }
  });

  it('keeps a larger minimum as authored', async () => {
    expect(await advance(0, spacing(800, 'atLeast'))).toBeCloseTo(40, 6);
  });

  it('holds the raised picture and the descent of East Asian text beside it', async () => {
    const text = '<w:r><w:t>文字</w:t></w:r>';
    for (const each of ['', spacing(200, 'atLeast'), spacing(600, 'atLeast')]) {
      expect(await advance(0, each, 36)).toBeCloseTo(36, 6);
      expect(await advance(0, each, 36, text)).toBeCloseTo(54, 6);
      expect(await advance(-12, each, 36, text)).toBeCloseTo(36, 6);
      expect(await advance(12, each, 50, text)).toBeCloseTo(72, 6);
    }
    expect(await advance(0, spacing(900, 'atLeast'), 20, text)).toBeCloseTo(45, 6);
    expect(await advance(0, spacing(900, 'atLeast'), 36, text)).toBeCloseTo(54, 6);
  });

  // WORD_VERTICAL_INLINE_OBJECT_AXIS
  it('ignores the raise of a picture alone in vertical text', async () => {
    for (const each of ['', spacing(200, 'atLeast'), spacing(600, 'atLeast')]) {
      for (const position of [0, 24, -24]) {
        expect(await advance(position, each, 20, '', true)).toBeCloseTo(36, 6);
      }
    }
    expect(await advance(0, spacing(900, 'atLeast'), 20, '', true)).toBeCloseTo(45, 6);
  });

  it.each([
    // Word: the picture's middle and the text's axis, from the head of the line.
    [0, 20, '', 18, 18], [6, 20, '', 18, 21], [6, 30, '', 18, 21], [-6, 30, '', 18, 15],
    // The 9pt over the two cells lie before the line.
    [0, 20, spacing(900, 'atLeast'), 27, 27],
  ])('centres a picture on the axis of vertical text (%d, %d, %s)', async (position, size, each, picture, axis) => {
    const { pictures, glyphs } = await paintedDocument(
      `<w:p><w:pPr>${each}</w:pPr><w:r><w:rPr><w:position w:val="${position}"/></w:rPr>${inline(size)}</w:r>`
      + '<w:r><w:t>文</w:t></w:r></w:p>', {
        section: '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
          + '<w:textDirection w:val="tbRl"/><w:docGrid w:type="lines" w:linePitch="360"/>',
        parts: { 'word/media/p.png': 'x' },
        relationships: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>',
        contentTypes: '<Default Extension="png" ContentType="image/png"/>',
      });
    const middle = ({ left, right }: { left: number; right: number }) => 612 - 72 - (left + right) / 2;
    expect(middle(pictures[0]!.box)).toBeCloseTo(picture, 0);
    expect(middle(glyphs.find(({ character }) => character === '文')!.box)).toBeCloseTo(axis, 0);
  });

  it.each([
    // The 20pt picture reaches 22pt from the axis and the text half its box to
    // the other side: two cells, or that height in a cell off the grid.
    ['eaVert', 24, 36], ['mongolianVert', 24, 36], ['tbRlV', 24, 27.225],
    ['eaVert', 0, 36], ['mongolianVert', -24, 36], ['tbRlV', -24, 27.225],
  ])('centres a picture in a %s container (raise %d)', async (kind, position, expected) => {
    const line = `<w:p><w:r><w:rPr><w:position w:val="${position}"/></w:rPr>${inline(20)}</w:r><w:r><w:t>文字</w:t></w:r></w:p>`;
    const content = line + line;
    const container = kind === 'tbRlV'
      ? '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="2000" w:hRule="exact"/></w:trPr>'
        + `<w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/><w:textDirection w:val="tbRlV"/></w:tcPr>${content}</w:tc></w:tr></w:tbl><w:p/>`
      : `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${300 * EMU}" cy="${100 * EMU}"/><wp:docPr id="9" name="B"/>`
        + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/>'
        + `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${300 * EMU}" cy="${100 * EMU}"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>`
        + `<wps:bodyPr vert="${kind}" lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    const { pictures } = await paintedDocument(container, {
      section: '<w:docGrid w:type="lines" w:linePitch="360"/>',
      parts: { 'word/media/p.png': 'x' },
      relationships: '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>',
      contentTypes: '<Default Extension="png" ContentType="image/png"/>',
    });
    expect(Math.abs(pictures[0]!.box.left - pictures[1]!.box.left)).toBeCloseTo(expected, 6);
  });
});
