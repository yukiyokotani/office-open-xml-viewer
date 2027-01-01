import { beforeAll, describe, expect, it } from 'vitest';
import { ANCHOR, CAPTION, NEXT, frame, lines, p, places, table } from './test-support/floating-table-page.test-support.js';
import { initParser } from './test-support/one-paragraph-layout.test-support.js';

// `word-never-table-page-displacement`. The Word positions of the same
// constructions are the issue #2454 controls.

beforeAll(initParser);

const picture = (allowOverlap: 0 | 1) => {
  const emu = (pt: number) => pt * 12700;
  return '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
    + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" distT="0" distB="0" distL="0" distR="0" simplePos="0"'
    + ` relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="${allowOverlap}"><wp:simplePos x="0" y="0"/>`
    + `<wp:positionH relativeFrom="page"><wp:posOffset>${emu(100)}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="page"><wp:posOffset>${emu(260)}</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${emu(80)}" cy="${emu(20)}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="s"/>`
    + '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
    + '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm>'
    + `<a:off x="0" y="0"/><a:ext cx="${emu(80)}" cy="${emu(20)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>`
    + '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
};

/** Ten lines (20..120), the frame, A (120), C (140) and the table at 150. */
const page = (f: Parameters<typeof frame>[0], t: Parameters<typeof table>[0] = {}) =>
  places(lines(10) + frame(f) + ANCHOR + CAPTION + table(t) + NEXT);

describe('a tblOverlap="never" table and a text frame before it', () => {
  it('moves directly above the frame, and the caption it reaches below it', () => {
    // The table spans 150..270 where it stands, 280..400 below the frame.
    expect(page({})).toMatchObject({ F: [1, 260], R: [1, 140, 20], t10: [1, 110], A: [1, 120], C: [1, 270], N: [1, 280] });
  });

  it('stays where the table permits overlap, or compatibility mode is 14', () => {
    expect(page({}, { overlap: 'overlap' })).toMatchObject({ R: [1, 150, 20], C: [1, 140] });
    expect(places(lines(10) + frame() + ANCHOR + CAPTION + table() + NEXT, 14)).toMatchObject({ R: [1, 150, 20] });
  });

  it('treats page-, margin- and text-anchored frames alike', () => {
    expect(page({ vAnchor: 'margin', y: 240 })).toMatchObject({ F: [1, 260], R: [1, 140, 20] });
    expect(page({ vAnchor: 'text', y: 140 })).toMatchObject({ F: [1, 260], R: [1, 140, 20] });
  });

  it('is blocked by every wrap but none', () => {
    expect(page({ wrap: 'notBeside' })).toMatchObject({ R: [1, 140, 20], C: [1, 290] });
    expect(page({ wrap: 'none' })).toMatchObject({ R: [1, 150, 20], C: [1, 140] });
  });

  it('keeps the distances of the frame and of the table from text', () => {
    expect(page({ vSpace: 5 })).toMatchObject({ R: [1, 135, 20] });
    expect(page({}, { bottomFromText: 5 })).toMatchObject({ R: [1, 135, 20] });
  });

  it('moves below when all of it ends inside the text area', () => {
    expect(page({ y: 160 }, { rows: 2 })).toMatchObject({ R: [1, 180, 20], C: [1, 140], N: [1, 150] });
  });

  it('moves right only inside the right margin', () => {
    // The frame ends at x 180; the text area ends at 280, the page at 300.
    expect(page({ y: 160 }, { rows: 2, w: 100 })).toMatchObject({ R: [1, 150, 180] });
    expect(page({ y: 160 }, { rows: 2, w: 110 })).toMatchObject({ R: [1, 180, 20] });
  });

  it('leaves a table that fits below it, or a frame on an earlier page, alone', () => {
    expect(page({ y: 120, x: 190 }, { rows: 2 })).toMatchObject({ R: [1, 150, 20] });
    expect(places(lines(2) + frame() + p('B') + lines(28) + ANCHOR + table({ rows: 3 }) + NEXT))
      .toMatchObject({ F: [1, 260], A: [2, 30], R: [2, 40, 20] });
  });

  it('stays when the frame follows it in the document', () => {
    expect(places(lines(11) + CAPTION + table() + NEXT + frame() + ANCHOR)).toMatchObject({ R: [1, 150, 20] });
  });

  it('clears two frames', () => {
    expect(places(lines(10) + frame() + ANCHOR + frame({ y: 240, h: 10 }) + CAPTION + table() + NEXT))
      .toMatchObject({ R: [1, 120, 20], A: [1, 240] });
  });

  it('goes to the next page when above it would start over the top margin', () => {
    // Above: 160 - 150 = 10. Below: 230 + 160 > 320.
    expect(page({ y: 170, h: 60 }, { rows: 8 })).toMatchObject({ A: [1, 120], C: [1, 140], R: [2, 20, 20], N: [2, 180] });
  });

  it('stays over the frame when no place is on the page and it fits where it stands', () => {
    expect(page({ y: 155, h: 60 }, { rows: 8 })).toMatchObject({ R: [1, 150, 20], C: [1, 140] });
  });

  it('stays over the frame when an earlier frame leaves no place above on the page', () => {
    // Above F it would span 90..250, over E (120..130), and above E start at -40.
    const body = (rows: number) => lines(10) + frame({ y: 120, h: 10 }).replace('>F<', '>E<') + ANCHOR + frame({ y: 250 })
      + CAPTION + table({ rows }) + NEXT;
    expect(places(body(8))).toMatchObject({ F: [1, 250], A: [1, 120], C: [1, 140], R: [1, 150, 20], N: [1, 310] });
    // Where it would be divided it starts the next page, as without E.
    expect(places(body(9))).toMatchObject({ C: [1, 140], R: [2, 20, 20] });
  });

  it('goes to the next page when a table takes the place above, or the page has room above both frames', () => {
    const over = (y: number, label: string) => table({ rows: 1, w: 80, x: 150, y, vAnchor: 'page', overlap: 'overlap', label });
    const before = (first: string, second: string) => places(lines(10) + first + ANCHOR + second + CAPTION + table({ rows: 8 }) + NEXT);
    const early = frame({ y: 120, h: 10 }).replace('>F<', '>E<');
    expect(before(over(115, 'X'), over(250, 'Y'))).toMatchObject({ R: [2, 20, 20] });
    expect(before(over(115, 'X') + early, frame({ y: 250 }))).toMatchObject({ R: [2, 20, 20] });
    // The table would stand over T, or T is met above E.
    for (const overlap of ['overlap', 'never'] as const) {
      expect(before(early, table({ rows: 1, w: 80, x: 100, y: 250, vAnchor: 'page', overlap, label: 'T' }))).toMatchObject({ R: [2, 20, 20] });
    }
    expect(places(lines(2) + over(50, 'T') + lines(8) + early + ANCHOR + frame({ y: 250 }) + CAPTION + table({ rows: 8 }) + NEXT))
      .toMatchObject({ T: [1, 50, 170], R: [2, 20, 20] });
    // Above F 170..270 meets E (180..190); above E 80..180 is on the page.
    expect(places(lines(16) + frame({ y: 180, h: 10 }) + ANCHOR + frame({ y: 270 }) + CAPTION + table({ rows: 5 }) + NEXT))
      .toMatchObject({ R: [2, 20, 20] });
  });

  it('moves only the lines before it that it reaches, each with its space before', () => {
    // The frame 6pt lower: the anchor's line ends above the table.
    expect(page({ y: 266 })).toMatchObject({ R: [1, 146, 20], A: [1, 120], C: [1, 276], N: [1, 286] });
    // A table authored 10pt lower goes to the same place, and so do the lines.
    expect(page({}, { y: 10 })).toEqual(page({}));
  });

  it('starts the next page undivided when it would be divided, and divides only a table taller than a page', () => {
    expect(page({}, { rows: 9 })).toMatchObject({ t10: [1, 110], A: [1, 120], C: [1, 140], R: [2, 20, 20], N: [2, 200] });
    const tall = page({}, { rows: 20 });
    expect(tall).toMatchObject({ C: [1, 140], R: [2, 20, 20], N: [3, 120] });
    expect(tall['R/3']).toEqual([3, 20, 20]);
  });

  it('starts a table taller than a page after a frame that opens the document', () => {
    expect(places(frame({ y: 40 }) + table({ rows: 20 }) + NEXT)).toMatchObject({ F: [1, 40], R: [2, 20, 20], N: [3, 120] });
  });
});

describe('a tblOverlap="never" table and other floating objects', () => {
  it('avoids a wrapped drawing whatever its allowOverlap', () => {
    const body = (allow: 0 | 1) => lines(10) + `<w:p>${picture(allow)}<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>A</w:t></w:r></w:p>`
      + CAPTION + table() + NEXT;
    expect(places(body(1))).toMatchObject({ R: [1, 140, 20], C: [1, 270] });
    expect(places(body(0))).toMatchObject({ R: [1, 140, 20], C: [1, 270] });
  });

  it('avoids a floating table, and lays out one taller than the page', () => {
    const blocked = (rows: number) => places(lines(10)
      + table({ rows: 1, overlap: 'overlap', vAnchor: 'page', y: 260, label: 'B' }) + ANCHOR + CAPTION + table({ rows }) + NEXT);
    expect(blocked(6)).toMatchObject({ B: [1, 260, 20], R: [1, 140, 20], A: [1, 120], C: [1, 290] });
    // The lines it would push down no longer fit, so they stay.
    expect(blocked(8)).toMatchObject({ B: [1, 260, 20], R: [2, 20, 20], t10: [1, 110], A: [1, 120], C: [1, 140] });
    expect(blocked(20)).toMatchObject({ B: [1, 260, 20], R: [2, 20, 20], C: [1, 140], N: [3, 120] });
  });
});

describe('a tblOverlap="never" table with nothing before it', () => {
  it('starts its page and is divided there, whatever it meets', () => {
    expect(places(table({ rows: 20 }) + table({ rows: 1, overlap: 'overlap', vAnchor: 'page', y: 200, label: 'B' }) + NEXT))
      .toMatchObject({ R: [1, 20, 20], B: [2, 200, 20], N: [2, 120] });
  });
});

describe('a tblOverlap="never" table whose first place is taken', () => {
  /** Ten lines (20..120), two blockers, and the table at 120. */
  const between = (first: string, second: string, t: Parameters<typeof table>[0], mode = 15) =>
    places(lines(10) + first + second + p('A') + table({ y: -10, ...t }) + NEXT, mode);
  const block = (label: string, options: Parameters<typeof table>[0]) =>
    table({ label, overlap: 'overlap', vAnchor: 'page', ...options });

  it('goes down below a second one on the right', () => {
    const table2 = { rows: 3, w: 100 };
    // X 20..120 x 120..240, Y 130..280 x 140..180.
    expect(between(block('X', { rows: 6, w: 100, y: 120 }), block('Y', { rows: 2, w: 150, y: 140, x: 110 }), table2))
      .toMatchObject({ R: [1, 180, 120] });
    expect(between(frame({ x: 20, w: 100, y: 120, h: 120 }), frame({ x: 130, w: 150, y: 140, h: 40 }), table2))
      .toMatchObject({ R: [1, 180, 120] });
  });

  it('goes right of a second one below', () => {
    expect(between(block('X', { rows: 2, y: 120 }), block('Y', { rows: 6, w: 100, y: 170 }), { rows: 3, w: 100 }))
      .toMatchObject({ R: [1, 160, 120] });
  });

  it('goes to the next page when the place above is taken', () => {
    // Above X (260) it would span 180..260, over Y (190..210).
    const body = lines(24) + block('X', { rows: 2, y: 270 }) + block('Y', { rows: 1, w: 80, y: 200 }) + table({ rows: 4, w: 100, y: -10 }) + NEXT;
    expect(places(body)).toMatchObject({ t24: [1, 250], R: [2, 10, 20], N: [2, 20] });
  });

  it('ends inside its column, not inside the text area', () => {
    const columns = (w: number) => places(lines(5) + block('X', { rows: 2, w: 60, y: 70 }) + p('A') + table({ rows: 2, w, y: -10, hAnchor: 'text' }) + NEXT,
      15, '<w:cols w:num="2" w:space="200"/>');
    expect(columns(60)).toMatchObject({ R: [1, 70, 80] });
    expect(columns(80)).toMatchObject({ R: [1, 110, 20] });
  });

  it('continues on the next page as far right as it was moved', () => {
    const places2 = places(lines(24) + block('X', { rows: 2, w: 100, y: 270 }) + table({ rows: 5, w: 100 }) + NEXT);
    expect(places2).toMatchObject({ R: [1, 260, 120], 'R/2': [2, 20, 120] });
  });

  it('starts the next column when the lines it would push down no longer fit', () => {
    const at = places(lines(24) + frame({ y: 290, x: 20, w: 125 }) + ANCHOR + table({ rows: 4, w: 125, hAnchor: 'text' }) + NEXT,
      15, '<w:cols w:num="2" w:space="200"/>');
    expect(at).toMatchObject({ F: [1, 290], A: [1, 260], R: [1, 20, 155], N: [1, 100] });
  });

  it('keeps clear of two never tables in every measured mode', () => {
    const body = lines(6) + table({ rows: 12, w: 120, y: 20, vAnchor: 'page', label: 'A' }) + lines(2)
      + table({ rows: 3, w: 120, y: 60, label: 'B' }) + table({ rows: 5, w: 120, y: 20, label: 'C' }) + p('end');
    for (const mode of [12, 14, 15]) {
      expect(places(body, mode)).toMatchObject({ A: [1, 20, 20], B: [1, 160, 140], C: [1, 220, 140] });
    }
  });

  it('only goes right of tables that permit overlap in modes 12 and 14', () => {
    for (const mode of [12, 14]) {
      const one = (w: number) => between(block('X', { rows: 2, w: 100, y: 120 }), '', { rows: 3, w }, mode);
      expect(one(150)).toMatchObject({ R: [1, 120, 120] });
      expect(one(180)).toMatchObject({ R: [1, 120, 20] });
      expect(between(block('X', { rows: 6, w: 100, y: 120 }), block('Y', { rows: 2, w: 150, y: 140, x: 110 }), { rows: 3, w: 100 }, mode))
        .toMatchObject({ R: [1, 120, 20] });
    }
  });
});

describe('page-owned tables in two columns', () => {
  it('lay out where one that must not overlap moves its own source on', () => {
    const at = places(lines(7) + table({ rows: 5, w: 125, label: 'A' }) + lines(2)
      + table({ rows: 1, w: 80, vAnchor: 'margin', label: 'B' }) + lines(2)
      + table({ rows: 5, w: 140, vAnchor: 'page', label: 'C' }) + p('end'), 15, '<w:cols w:num="2" w:space="200"/>');
    expect([at.A![0], at.B![0], at.C![0], at.end![0]]).toEqual([1, 1, 1, 1]);
  });
});
