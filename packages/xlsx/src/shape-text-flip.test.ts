/// <reference types="node" />
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it } from 'vitest';
// @ts-ignore — shared synthetic ZIP fixture is a plain JavaScript module.
import { storedZip } from '../../../tests/fixtures/chart-ex-packages.mjs';
import { renderViewport } from './renderer.js';
import type { ParsedWorkbook, ShapeInfo, ShapeText, Styles, Worksheet } from './types.js';
import { initSync, XlsxArchive } from './wasm/xlsx_parser.js';

type M = [number, number, number, number, number, number];

/** A canvas stub that tracks the full 2D transform. It records every glyph
 * (pen position and transform) with the page points of the path stroked last
 * before it: for the shape's text, that is the shape outline. */
function record() {
  let m: M = [1, 0, 0, 1, 0, 0];
  const stack: M[] = [];
  const mul = (n: M) => {
    const [a, b, c, d, e, f] = m;
    m = [a * n[0] + c * n[1], b * n[0] + d * n[1], a * n[2] + c * n[3], b * n[2] + d * n[3],
      a * n[4] + c * n[5] + e, b * n[4] + d * n[5] + f];
  };
  const page = (x: number, y: number) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]] as const;
  type P = readonly [number, number];
  const glyphs: { text: string; x: number; y: number; m: M; outline: P[] }[] = [];
  let path: P[] = [];
  let stroked: P[] = [];
  let font = '10px Arial';
  const state = {
    get font() { return font; }, set font(value: string) { font = value; },
    measureText: (text: string) => ({ width: text.length * 6, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }),
    fillText(text: string, x: number, y: number) {
      const [px, py] = page(x, y);
      glyphs.push({ text, x: px, y: py, m: [...m] as M, outline: stroked });
    },
    save() { stack.push([...m] as M); },
    restore() { m = stack.pop()!; },
    translate(x: number, y: number) { mul([1, 0, 0, 1, x, y]); },
    rotate(r: number) { mul([Math.cos(r), Math.sin(r), -Math.sin(r), Math.cos(r), 0, 0]); },
    scale(x: number, y: number) { mul([x, 0, 0, y, 0, 0]); },
    beginPath() { path = []; },
    moveTo(x: number, y: number) { path.push(page(x, y)); },
    lineTo(x: number, y: number) { path.push(page(x, y)); },
    rect(x: number, y: number, w: number, h: number) { path.push(page(x, y), page(x + w, y), page(x + w, y + h), page(x, y + h)); },
    stroke() { stroked = path; },
    setTransform() {}, getTransform: () => ({ a: m[0], b: m[1], c: m[2], d: m[3], e: m[4], f: m[5] }),
    canvas: { width: 800, height: 400 },
    textAlign: 'left', textBaseline: 'alphabetic', fillStyle: '#000',
  };
  const ctx = new Proxy(state, { get: (target, key) => target[key as keyof typeof target] ?? (() => {}) }) as unknown as CanvasRenderingContext2D;
  return { ctx, glyphs };
}

// Unequal insets (2 pt left/top, 20 pt right/bottom), anchor t, flush left.
const body = (vert: string): ShapeText => ({
  vert, anchor: 't', wrap: 'none', lIns: 25400, rIns: 254000, tIns: 25400, bIns: 254000,
  paragraphs: [{ align: 'l', runs: [{ type: 'text', text: 'Zx', size: 10,
    bold: false, italic: false, fontFace: 'Arial' }] }],
} as ShapeText);

const STYLES = { fonts: [{ size: 11, name: 'Arial', bold: false, italic: false }],
  fills: [], borders: [], cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 }],
  numFmts: [], dxfs: [] } as unknown as Styles;

function sheetWith(shapes: Partial<ShapeInfo>[]): Worksheet {
  return { name: 'Sheet1', rows: [], colWidths: {}, rowHeights: {}, showGridlines: false,
    defaultColWidth: 8.43, defaultRowHeight: 15, mergeCells: [], freezeRows: 0, freezeCols: 0,
    conditionalFormats: [], images: [], charts: [], defaultFontFamily: 'Arial', defaultFontSize: 11,
    shapeGroups: [{ fromCol: 1, fromColOff: 0, fromRow: 1, fromRowOff: 0,
      toCol: 3, toColOff: 0, toRow: 8, toRowOff: 0, nativeExtCx: 0, nativeExtCy: 0, shapes }] } as unknown as Worksheet;
}

/** Paint one worksheet; return its first glyph, the glyph's angle in degrees
 * (0..360, clockwise on the page), whether it is mirrored, and the side of the
 * frame centre it lies on, measured in the frame's own (rotated) axes. */
function paint(ws: Worksheet, rot = 0) {
  const { ctx, glyphs } = record();
  renderViewport(ctx, ws, STYLES, { row: 1, col: 1, rows: 20, cols: 10 });
  // The body's first glyph (no header label starts with Z in columns A-J).
  const glyph = glyphs.find((g) => g.text.startsWith('Z'));
  expect(glyph).toBeDefined();
  const outline = glyph!.outline;
  expect(outline.length).toBeGreaterThan(0);
  const xs = outline.map((p) => p[0]), ys = outline.map((p) => p[1]);
  const cx = (Math.min(...xs) + Math.max(...xs)) / 2, cy = (Math.min(...ys) + Math.max(...ys)) / 2;
  const [a, b, c, d] = glyph!.m;
  const angle = Math.round((Math.atan2(b, a) * 180 / Math.PI + 360) % 360);
  const r = -rot * Math.PI / 180;
  const dx = glyph!.x - cx, dy = glyph!.y - cy;
  const fx = dx * Math.cos(r) - dy * Math.sin(r), fy = dx * Math.sin(r) + dy * Math.cos(r);
  const corner = `${fy < 0 ? 'top' : 'bottom'}-${fx < 0 ? 'left' : 'right'}`;
  return { angle, mirrored: a * d - b * c < 0, corner, glyph: glyph! };
}

const shape = (vert: string, rot: number, flipH: boolean, flipV: boolean): Partial<ShapeInfo> => ({
  x: 0, y: 0, w: 1, h: 1, rot, flipH, flipV, strokeWidth: 12700, strokeColor: '000000',
  geom: { type: 'preset', name: 'rect' }, text: body(vert),
} as Partial<ShapeInfo>);

// Read from the Excel for Mac export of the public specimen xlsx-030: the
// glyph angle (clockwise) and the frame corner where the first line starts.
// flipH changes nothing; flipV (alone or with flipH) turns the body 180°;
// rot 30 + flipH equals rot 30.
const EXCEL: Record<string, Record<string, [number, string]>> = {
  horz: { none: [0, 'top-left'], flipH: [0, 'top-left'], flipV: [180, 'bottom-right'], both: [180, 'bottom-right'], rot30flipH: [30, 'top-left'] },
  vert: { none: [90, 'top-right'], flipH: [90, 'top-right'], flipV: [270, 'bottom-left'], both: [270, 'bottom-left'], rot30flipH: [120, 'top-right'] },
  vert270: { none: [270, 'bottom-left'], flipH: [270, 'bottom-left'], flipV: [90, 'top-right'], both: [90, 'top-right'], rot30flipH: [300, 'bottom-left'] },
  eaVert: { none: [90, 'top-right'], flipH: [90, 'top-right'], flipV: [270, 'bottom-left'], both: [270, 'bottom-left'], rot30flipH: [120, 'top-right'] },
};
const TRANSFORMS: Record<string, [number, boolean, boolean]> = {
  none: [0, false, false], flipH: [0, true, false], flipV: [0, false, true], both: [0, true, true], rot30flipH: [30, true, false],
};

describe('XLSX shape text under a:xfrm flips, as Excel draws it (#2533)', () => {
  for (const [vert, cells] of Object.entries(EXCEL)) {
    for (const [name, [angle, corner]] of Object.entries(cells)) {
      it(`${vert} ${name}: ${angle}°, unmirrored, starting ${corner}`, () => {
        const [rot, flipH, flipV] = TRANSFORMS[name];
        const got = paint(sheetWith([shape(vert, rot, flipH, flipV)]), rot);
        expect(got.mirrored).toBe(false);
        expect(got.angle).toBe(angle);
        expect(got.corner).toBe(corner);
      });
    }
  }

  it('applies rot + 180° for flipV with a rotation too', () => {
    const got = paint(sheetWith([shape('horz', 30, false, true)]), 30);
    expect(got.mirrored).toBe(false);
    expect(got.angle).toBe(210);
    expect(got.corner).toBe('bottom-right');
  });
});

describe('grouped shape text', () => {
  beforeAll(() => {
    initSync({ module: new Uint8Array(readFileSync(new URL('./wasm/xlsx_parser_bg.wasm', import.meta.url))) });
  });

  const NS = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const EXT = '<a:off x="0" y="0"/><a:ext cx="1828800" cy="1828800"/>';
  const sp = (flip: string) => `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="3" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>`
    + `<xdr:spPr><a:xfrm${flip}>${EXT}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
    + '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr>'
    + '<xdr:txBody><a:bodyPr lIns="25400" tIns="25400" rIns="254000" bIns="254000" anchor="t" wrap="none"/><a:lstStyle/>'
    + '<a:p><a:r><a:rPr sz="1000"><a:latin typeface="Arial"/></a:rPr><a:t>Zx</a:t></a:r></a:p></xdr:txBody></xdr:sp>';
  const anchor = (inner: string) => '<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
    + '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
    + `${inner}<xdr:clientData/></xdr:twoCellAnchor>`;
  // A group with flipV holding a child with flipH: the flattened leaf is a
  // reflection in both axes, which Excel draws like flipV, 180°.
  const GROUPED = anchor('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
    + `<xdr:grpSpPr><a:xfrm flipV="1">${EXT}<a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="1828800"/></a:xfrm></xdr:grpSpPr>`
    + `${sp(' flipH="1"')}</xdr:grpSp>`);

  function parse(drawing: string): Worksheet {
    const bytes = storedZip([
      ['[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        + '<Default Extension="xml" ContentType="application/xml"/>'
        + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        + '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
        + '</Types>'],
      ['_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        + '</Relationships>'],
      ['xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        + '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + '</Relationships>'],
      ['xl/styles.xml', '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + '<fonts count="1"><font><name val="Arial"/><sz val="11"/></font></fonts>'
        + '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        + '<borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>'],
      ['xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        + '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetData/><drawing r:id="rId1"/></worksheet>'],
      ['xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
        + '</Relationships>'],
      ['xl/drawings/drawing1.xml', `<xdr:wsDr ${NS}>${drawing}</xdr:wsDr>`],
    ]) as Uint8Array;
    const archive = new XlsxArchive(bytes, undefined, undefined, undefined);
    const decode = (data: Uint8Array) => JSON.parse(new TextDecoder().decode(data));
    try {
      decode(archive.parse()) as ParsedWorkbook;
      archive.open_sheet_cursor(0, 'Sheet1');
      for (let pull = 0; pull < 8; pull++) {
        const unit = decode(archive.pull_sheet_cursor(128)) as { kind: string; worksheet?: Worksheet };
        if (unit.kind === 'finished') return unit.worksheet!;
      }
      throw new Error('worksheet did not finish');
    } finally {
      archive.free();
    }
  }

  it('draws a flipV group holding a flipH child at 180°, like flipV', () => {
    const grouped = parse(GROUPED);
    const got = paint(grouped);
    expect(got.mirrored).toBe(false);
    expect(got.angle).toBe(180);
    expect(got.corner).toBe('bottom-right');
    // Same placement as the ungrouped flipV shape on the same anchor.
    const direct = paint(parse(anchor(sp(' flipV="1"'))));
    expect(got.glyph.x).toBeCloseTo(direct.glyph.x);
    expect(got.glyph.y).toBeCloseTo(direct.glyph.y);
  });
});

describe('XLSX shape text rectangle (§20.1.9.22), as Excel places it', () => {
  // rtTriangle: 1/12 to 7/12 of the width, 7/12 to 11/12 of the height. The
  // pen starts at its left edge, or at its right edge where flipV turns the text.
  it.each([
    ['none', 1 / 12, 1], ['flipH', 5 / 12, 1], ['flipV', 7 / 12, -1], ['both', 11 / 12, -1],
  ] as const)('of an rtTriangle, %s', (name, left, half) => {
    const [rot, flipH, flipV] = TRANSFORMS[name];
    const text = { ...body('horz'), lIns: 0, tIns: 0, rIns: 0, bIns: 0 };
    const { glyph } = paint(sheetWith([{ ...shape('horz', rot, flipH, flipV), text,
      geom: { type: 'preset', name: 'rtTriangle' } } as Partial<ShapeInfo>]));
    const xs = glyph.outline.map((p) => p[0]), ys = glyph.outline.map((p) => p[1]);
    const x0 = Math.min(...xs), w = Math.max(...xs) - x0;
    const y0 = Math.min(...ys), h = Math.max(...ys) - y0;
    expect((glyph.x - x0) / w).toBeCloseTo(left, 3);
    // The text starts in the lower half, or the upper one when flipped over.
    expect(Math.sign(glyph.y - (y0 + h / 2))).toBe(half);
  });

  it('shows no text in a box squashed by hidden rows', () => {
    const { ctx, glyphs } = record();
    const ws = sheetWith([shape('horz', 0, false, false)]);
    renderViewport(ctx, ws, STYLES, { row: 1, col: 1, rows: 20, cols: 10 });
    expect(glyphs.some((g) => g.text.startsWith('Z'))).toBe(true);
    glyphs.length = 0;
    const hidden = { ...ws, rowHeights: Object.fromEntries([2, 3, 4, 5, 6, 7, 8].map((r) => [r, r === 2 ? 3 : 0])) };
    renderViewport(ctx, hidden as Worksheet, STYLES, { row: 1, col: 1, rows: 20, cols: 10 });
    expect(glyphs.some((g) => g.text.startsWith('Z'))).toBe(false);
  });
});
