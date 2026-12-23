/// <reference types="node" />

import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import type { DocxDocumentModel } from './types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { storeZip } from './conformance/generate.js';

// WORD_TOP_LINE_PUNCTUATION_COMPRESSION through the parser and the production
// layout, with a measurer giving every character half an em: 20pt text has
// 10pt cells, so a compressed opening mark starts 5pt before its line start.
// Each case reports where the first opening mark of the document is drawn.

const EMU = 12700;
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
  0x89, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x44, 0x41, 0x54, 0x08, 0xd7, 0x63, 0xf8, 0xcf, 0xc0, 0xf0,
  0x1f, 0x00, 0x05, 0x00, 0x01, 0xff, 0x89, 0x99, 0x3d, 0x1d, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45,
  0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
]);
const encoder = new TextEncoder();
const xml = (body: string) => encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${body}`);

/** A text run of 20pt text in East Asian language `lang`. */
const run = (text: string, lang = 'ja-JP', extra = '') =>
  `<w:r><w:rPr><w:rFonts w:ascii="Face" w:eastAsia="Face" w:hAnsi="Face" w:cs="Face"/>${extra}<w:sz w:val="40"/><w:lang w:val="en-US" w:eastAsia="${lang}"/></w:rPr>`
  + `<w:t xml:space="preserve">${text}</w:t></w:r>`;
const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
const tab = '<w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:tab/></w:r>';

/** A square-wrapped picture `widthPt` wide, `offsetPt` from the left margin. */
function picture(offsetPt: number, widthPt: number): string {
  const size = widthPt * EMU;
  return '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
    + 'relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${offsetPt * EMU}</wp:posOffset></wp:positionH>`
    + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    + `<wp:extent cx="${size}" cy="${size}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + '<wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Picture 1"/>'
    + `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/>`
    + '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>'
    + `</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${size}" cy="${size}"/></a:xfrm>`
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
    + '</wp:anchor></w:drawing></w:r>';
}

/** One paragraph of `runs`; `bandPt` narrows it with a right indent. */
function paragraph(runs: string, { top = true, bandPt, pPr = '' }: { top?: boolean; bandPt?: number; pPr?: string } = {}) {
  const indent = bandPt === undefined ? '' : `<w:ind w:right="${(468 - bandPt) * 20}"/>`;
  return `<w:p><w:pPr>${top ? '<w:topLinePunct/>' : ''}${pPr}${indent}</w:pPr>${runs}</w:p>`;
}

function layout(body: string, sectPr = '', settings?: string, numbering?: string) {
  const document = `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:m="${M}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}">`
    + `<w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>`
    + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
    + `${sectPr}</w:sectPr></w:body></w:document>`;
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const archive = new DocxArchive(storeZip(new Map([
    ['[Content_Types].xml', xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + (settings === undefined ? '' : '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>')
      + (numbering === undefined ? '' : '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>')
      + '</Types>')],
    ['_rels/.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rIdImg" Type="${rel}/image" Target="media/p.png"/>`
      + (settings === undefined ? '' : `<Relationship Id="rIdSet" Type="${rel}/settings" Target="settings.xml"/>`)
      + (numbering === undefined ? '' : `<Relationship Id="rIdNum" Type="${rel}/numbering" Target="numbering.xml"/>`)
      + '</Relationships>')],
    ['word/document.xml', xml(document)],
    ...(settings === undefined ? [] : [['word/settings.xml', xml(`<w:settings xmlns:w="${W}">${settings}</w:settings>`)] as [string, Uint8Array]]),
    ...(numbering === undefined ? [] : [['word/numbering.xml', xml(numbering)] as [string, Uint8Array]]),
    ['word/media/p.png', PNG],
  ])));
  let model: DocxDocumentModel;
  try {
    model = normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document;
  } finally {
    archive.free();
  }
  return layoutDocument(model, createLayoutServices(model, { measureContext: measureContext() }), { currentDateMs: 0 }).pages;
}

/** Every character is half an em wide, zero-width controls aside. */
function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'normal',
    measureText: (text: string) => {
      const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        // Zero-width controls take no room, as in a real face.
        width: [...text.replace(/[\u200b-\u200d\u2060\ufeff]/g, '')].length * px * 0.5,
        fontBoundingBoxAscent: px * 0.8,
        fontBoundingBoxDescent: px * 0.2,
        actualBoundingBoxAscent: px * 0.8,
        actualBoundingBoxDescent: px * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

/** Start (pt from the left margin) of the first text piece on page
 * `pageIndex` that starts with `mark`, and its line in its paragraph. */
function markStart(body: string, mark = '（', pageIndex = 0, sectPr = ''): { xPt: number; line: number } {
  const page = layout(body, sectPr)[pageIndex]!;
  for (const node of page.layers.body) {
    if (node.kind !== 'paragraph') continue;
    for (const [line, placed] of node.lines.entries()) {
      for (const piece of placed.placements) {
        if (piece.kind !== 'text' || !piece.text.startsWith(mark)) continue;
        return { xPt: piece.origin.xPt + (piece.clusters[0]?.offset.xPt ?? 0) - 72, line };
      }
    }
  }
  throw new Error(`no ${mark}`);
}

/** The text of each line of the first paragraph on the first page. */
function lineTexts(body: string): string[] {
  const node = layout(body)[0]!.layers.body.find((item) => item.kind === 'paragraph');
  if (node?.kind !== 'paragraph') throw new Error('no paragraph');
  return node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join(''));
}

/** Each line of the first paragraph on the first page: its text, with
 * every other placement shown by its kind. */
function lineContents(body: string, settings?: string): string[] {
  const node = layout(body, '', settings)[0]!.layers.body.find((item) => item.kind === 'paragraph');
  if (node?.kind !== 'paragraph') throw new Error('no paragraph');
  return node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : `[${piece.kind}]`).join(''));
}

/** An inline picture `widthPt` square. */
function inlinePicture(widthPt: number): string {
  const size = widthPt * EMU;
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${size}" cy="${size}"/>`
    + '<wp:docPr id="2" name="Picture 2"/>'
    + `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="p.png"/>`
    + '<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>'
    + `</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${size}" cy="${size}"/></a:xfrm>`
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
    + '</wp:inline></w:drawing></w:r>';
}

/** A simple field whose cached result is `runs`. */
const simpleField = (instr: string, runs: string) => `<w:fldSimple w:instr="${instr}">${runs}</w:fldSimple>`;

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

describe('topLinePunct through the parser and layout', () => {
  it('starts a paragraph-leading Japanese bracket half a cell early', () => {
    expect(markStart(paragraph(run('（乙乙')))).toEqual({ xPt: -5, line: 0 });
    expect(markStart(paragraph(run('（乙乙'), { top: false }))).toEqual({ xPt: 0, line: 0 });
  });

  it('reads the language of a wrapped line at its own first character', () => {
    // Three cells fit the 35pt band; the bracket starts the second line.
    expect(markStart(paragraph(run('甲甲甲') + run('（乙乙'), { bandPt: 35 }))).toEqual({ xPt: -5, line: 1 });
    expect(markStart(paragraph(run('甲甲甲') + run('（乙乙', 'en-US'), { bandPt: 35 }))).toEqual({ xPt: 0, line: 1 });
    expect(markStart(paragraph(run('甲甲甲', 'en-US') + run('（乙乙'), { bandPt: 35 }))).toEqual({ xPt: -5, line: 1 });
  });

  it('leaves a right-to-left run alone in a left-to-right paragraph', () => {
    // The run reads from the right: its bracket stands after the two characters.
    expect(markStart(paragraph(run('（乙乙', 'ja-JP', '<w:rtl/><w:szCs w:val="40"/>')))).toEqual({ xPt: 20, line: 0 });
  });

  it('keeps the positional tab exclusion of the source paragraph across a page break', () => {
    const positional = '<w:r><w:ptab w:relativeTo="margin" w:alignment="left" w:leader="none"/></w:r>';
    expect(markStart(paragraph(run('甲') + pageBreak + run('（乙乙')), '（', 1)).toEqual({ xPt: -5, line: 0 });
    expect(markStart(paragraph(run('甲') + positional + run('甲') + pageBreak + run('（乙乙')), '（', 1))
      .toEqual({ xPt: 0, line: 0 });
  });

  it('leaves the stops of a tab in their places', () => {
    const pPr = '<w:tabs><w:tab w:val="left" w:pos="1200"/></w:tabs>';
    const text = paragraph(run('（甲') + tab + run('乙'), { pPr });
    expect(markStart(text)).toEqual({ xPt: -5, line: 0 });
    expect(markStart(text, '乙')).toEqual({ xPt: 60, line: 0 });
    // A mark after a tab does not start the line.
    expect(markStart(paragraph(tab + run('（乙'), { pPr }))).toEqual({ xPt: 60, line: 0 });
    // One cell more fits before the stop: the text starts half a cell early.
    expect(markStart(paragraph(run('（甲甲甲甲甲') + tab + run('乙'), { pPr }), '乙')).toEqual({ xPt: 60, line: 0 });
  });

  it('compresses in a table cell, and an AutoFit column needs half a cell less', () => {
    const table = (cell: string, layoutType: string) => '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>'
      + `<w:tblLayout w:type="${layoutType}"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>`
      + '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>'
      + `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${cell}</w:tc>`
      + `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${paragraph(run('丁'))}</w:tc></w:tr></w:tbl>${paragraph('')}`;
    const laidOut = (top: boolean, layoutType: string) => {
      const node = layout(table(paragraph(run('（乙乙'), { top }), layoutType))[0]!.layers.body.find((item) => item.kind === 'table');
      if (node?.kind !== 'table') throw new Error('no table');
      const cell = node.rows[0]!.cells[0]!.blocks[0]!.layout;
      const piece = cell.kind === 'paragraph' ? cell.lines[0]!.placements[0] : undefined;
      return { xPt: piece?.kind === 'text' ? piece.origin.xPt : NaN, columnPt: node.columnWidthsPt[0]! };
    };
    expect(laidOut(true, 'fixed').xPt - laidOut(false, 'fixed').xPt).toBe(-5);
    expect(laidOut(true, 'autofit')).toEqual({ xPt: -5, columnPt: 25 });
    expect(laidOut(false, 'autofit')).toEqual({ xPt: 0, columnPt: 30 });
  });

  it.each(['tab', 'space', 'nothing'] as const)('keeps the list label where the line starts and moves the text (suffix %s)', (suff) => {
    const numbering = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>`
      + `<w:suff w:val="${suff}"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="800" w:hanging="800"/></w:pPr></w:lvl></w:abstractNum>`
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
    const starts = (top: boolean, jc: string) => {
      const pPr = `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:jc w:val="${jc}"/>`;
      const page = layout(`<w:p><w:pPr>${top ? '<w:topLinePunct/>' : ''}${pPr}</w:pPr>${run('（一二）')}</w:p>`, '', undefined, numbering)[0]!;
      const node = page.layers.body.find((item) => item.kind === 'paragraph');
      if (node?.kind !== 'paragraph') throw new Error('no paragraph');
      return ['1.', '（'].map((start) => {
        const piece = node.lines[0]!.placements.find((item) => item.kind === 'text' && item.text.startsWith(start));
        if (piece?.kind !== 'text') throw new Error(`no ${start}`);
        return piece.origin.xPt;
      });
    };
    const moved = (jc: string) => starts(true, jc).map((at, index) => at - starts(false, jc)[index]!);
    // The line is half a cell (5pt) shorter: the text starts that much
    // earlier and the alignment shares the rest.
    expect(moved('left')).toEqual([0, -5]);
    expect(moved('center')).toEqual([2.5, -2.5]);
    expect(moved('right')).toEqual([5, 0]);
  });

  it('leaves a line beside a float alone', () => {
    // A 100pt picture 100pt from the margin: ten cells fill the left gap and
    // the bracket starts the right one, at the picture's right edge.
    expect(markStart(paragraph(picture(100, 100) + run('甲'.repeat(10) + '（乙乙')))).toEqual({ xPt: 200, line: 0 });
    // A picture at the margin moves the paragraph's first line start.
    expect(markStart(paragraph(picture(0, 100) + run('（乙乙')))).toEqual({ xPt: 100, line: 0 });
  });

  it('counts a tab in a field result', () => {
    const field = simpleField(' SEQ Figure ', run('1') + tab + run('2'));
    expect(markStart(paragraph(run('甲') + '<w:r><w:br/></w:r>' + run('（乙乙')))).toEqual({ xPt: -5, line: 1 });
    expect(markStart(paragraph(field + '<w:r><w:br/></w:r>' + run('（乙乙')))).toEqual({ xPt: 0, line: 1 });
    expect(markStart(paragraph(field + pageBreak + run('（乙乙')), '（', 1)).toEqual({ xPt: 0, line: 0 });
  });

  it('leaves a fitText field result alone', () => {
    const fitted = simpleField(' SEQ Figure ', run('（乙乙', 'ja-JP', '<w:fitText w:val="1200"/>'));
    expect(markStart(paragraph(fitted))).toEqual({ xPt: 0, line: 0 });
  });

  it('gives half of the spaced cell where the run has character spacing', () => {
    expect(markStart(paragraph(run('（乙乙', 'ja-JP', '<w:spacing w:val="0"/>')))).toEqual({ xPt: -5, line: 0 });
    expect(markStart(paragraph(run('（乙乙', 'ja-JP', '<w:spacing w:val="40"/>')))).toEqual({ xPt: -6, line: 0 });
  });

  it('gives kinsoku retraction no half cell beside a float', () => {
    // A 100pt picture at the margin leaves a 36pt gap beside it. The opener
    // after 甲甲 moves down with ABC as on main; no line holds it alone.
    const texts = lineTexts(paragraph(picture(0, 100) + run('甲甲（') + run('ABC') + run(' 甲'), { bandPt: 136 }));
    expect(texts).not.toContain('（');
    expect(texts).toEqual(lineTexts(paragraph(picture(0, 100) + run('甲甲（') + run('ABC') + run(' 甲'),
      { bandPt: 136, top: false })));
  });

  it('leaves a paragraph with field result text alone', () => {
    // A simple field's result is flattened onto its first run's formatting,
    // and a complex field's result runs are ordinary runs: neither keeps
    // what the rule's run scope reads, so such paragraphs keep their starts.
    expect(markStart(paragraph(simpleField(' SEQ Figure ', run('（乙乙') + run('丙', 'en-US'))))).toEqual({ xPt: 0, line: 0 });
    const complex = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SEQ Figure </w:instrText></w:r>'
      + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run('（乙乙') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
    expect(markStart(paragraph(complex))).toEqual({ xPt: 0, line: 0 });
    expect(markStart(paragraph(run('（乙乙')))).toEqual({ xPt: -5, line: 0 });
  });

  it('keeps the field result exclusion of the source paragraph', () => {
    // Across a page break, and in a paragraph lying inside a complex field's
    // result that started in an earlier paragraph.
    expect(markStart(paragraph(simpleField(' SEQ Figure ', run('1')) + pageBreak + run('（乙乙')), '（', 1))
      .toEqual({ xPt: 0, line: 0 });
    const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SEQ Figure </w:instrText></w:r>'
      + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>';
    const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
    expect(markStart(paragraph(begin + run('甲')) + paragraph(run('（乙乙')) + paragraph(run('丙') + end)))
      .toEqual({ xPt: 0, line: 0 });
  });

  it('compresses on a linesAndChars grid only a mark one character pitch wide', () => {
    // The pitch is the 10pt Normal size: a 20pt mark has 10pt cells here.
    const grid = '<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="0"/>';
    expect(markStart(paragraph(run('（乙乙')), '（', 0, grid)).toEqual({ xPt: -5, line: 0 });
    const smaller = run('（乙乙').replace('<w:sz w:val="40"/>', '<w:sz w:val="30"/>');
    expect(markStart(paragraph(smaller), '（', 0, grid)).toEqual({ xPt: 0, line: 0 });
    expect(markStart(paragraph(smaller), '（')).toEqual({ xPt: -3.75, line: 0 });
  });

  it.each(['lowKashida', 'mediumKashida', 'highKashida'])('leaves a %s paragraph alone', (jc) => {
    // Kashida justification reserves room in the line fit; it was not
    // measured with topLinePunct, so the paragraph keeps its cells.
    const pPr = `<w:jc w:val="${jc}"/>`;
    expect(markStart(paragraph(run('（乙乙'), { pPr }))).toEqual({ xPt: 0, line: 0 });
    const body = run('（甲甲（') + run('ABCD') + run(' 甲') + '<w:r><w:br/></w:r>' + run('（甲甲甲');
    expect(lineContents(paragraph(body, { bandPt: 36, pPr })))
      .toEqual(lineContents(paragraph(body, { bandPt: 36, pPr, top: false })));
  });

  it('leaves a kashida paragraph alone where a wider measure would hold more', () => {
    // A 44pt band: with the half cell the kashida line fit would hold all
    // four cells, which the paragraph without the rule does not even in a
    // band half a cell wider.
    const body = (top: boolean) => `<w:p><w:pPr><w:ind w:left="8480"/><w:jc w:val="highKashida"/>${top ? '<w:topLinePunct/>' : ''}</w:pPr>`
      + run('（甲甲甲') + '</w:p>';
    expect(lineContents(body(true))).toEqual(lineContents(body(false)));
    expect(lineContents(body(true))).toEqual(['（甲甲', '甲']);
  });

  it('draws a mark that leads a line ended by a manual break as its measure was decided', () => {
    const br = '<w:r><w:br/></w:r>';
    const bold = (text: string) => run(text, 'ja-JP', '<w:b/>');
    expect(markStart(paragraph(run('甲') + br + run('（') + br + run('乙')))).toEqual({ xPt: -5, line: 1 });
    expect(markStart(paragraph(run('甲') + br + run('（') + br + bold('︀乙')))).toEqual({ xPt: -5, line: 1 });
    expect(markStart(paragraph(run('（') + br + bold('\u{1f3fb}')))).toEqual({ xPt: -5, line: 0 });
  });

  it('compresses nothing on a linesAndChars grid with no positive pitch', () => {
    // charSpace -40960 takes the whole 10pt Normal size off the pitch (and
    // -50000 more); a 40pt mark still has an advance left to halve.
    for (const charSpace of ['-40960', '-50000']) {
      const grid = `<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="${charSpace}"/>`;
      const large = run('（乙乙').replace('<w:sz w:val="40"/>', '<w:sz w:val="80"/>');
      expect(markStart(paragraph(large), '（', 0, grid)).toEqual({ xPt: 0, line: 0 });
    }
  });

  it('decides the half cell at the first inked grapheme past zero-width controls', () => {
    const bold = (text: string) => run(text, 'ja-JP', '<w:b/>');
    for (const control of ['​', '‌', '‍', '⁠', '﻿']) {
      expect(markStart(paragraph(bold(control) + run('（乙乙')))).toEqual({ xPt: -5, line: 0 });
      expect(markStart(paragraph(run(`${control}（乙乙`)), '（')).toEqual({ xPt: -5, line: 0 });
    }
    // The line is laid out as the paragraph without the rule half a cell wider.
    const body = (bandPt: number, top: boolean) => paragraph(bold('​') + run('（甲甲甲'), { bandPt, top });
    expect(lineContents(body(36, true))).toEqual(lineContents(body(41, false)));
    expect(lineContents(body(36, true))).not.toEqual(lineContents(body(36, false)));
  });

  it('leaves a justified mode-15 line led by a zero-width space at the plain measure (known gap)', () => {
    // Justified admission takes the ZWSP and the opener as one candidate
    // before the line-start decision sees the opener, so the line is laid
    // out in the plain measure, as without the rule: under-compression.
    const mode15 = '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
    const rPr = (extra = '') => `<w:rPr>${extra}<w:sz w:val="40"/><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr>`;
    const body = (top: boolean) => `<w:p><w:pPr>${top ? '<w:topLinePunct/>' : ''}<w:ind w:right="8640"/><w:jc w:val="both"/></w:pPr>`
      + `<w:r>${rPr('<w:b/>')}<w:t>​</w:t></w:r><w:r>${rPr()}<w:t xml:space="preserve">（甲 </w:t></w:r>`
      + `<w:r>${rPr()}<w:t>乙</w:t></w:r></w:p>`;
    expect(lineContents(body(true), mode15)).toEqual(lineContents(body(false), mode15));
  });

  it('compresses only a mark that is a grapheme cluster of its own', () => {
    // A variation selector or modifier after the mark extends its cluster,
    // whether a segment or run boundary lies between them or not.
    const bold = (text: string) => run(text, 'ja-JP', '<w:b/>');
    expect(markStart(paragraph(run('（\ufe00甲')))).toEqual({ xPt: 0, line: 0 });
    expect(markStart(paragraph(run('（') + bold('\ufe00甲')))).toEqual({ xPt: 0, line: 0 });
    expect(markStart(paragraph(run('（') + bold('\u{1f3fb}甲')))).toEqual({ xPt: 0, line: 0 });
    expect(markStart(paragraph(run('（') + bold('甲')))).toEqual({ xPt: -5, line: 0 });
    expect(markStart(paragraph(run('（')))).toEqual({ xPt: -5, line: 0 });
  });

  // Every way a line can end. Compression gives a line led by a compressed
  // mark a measure wider by its half cell, and nothing else: each line is the
  // first line the paragraph without the rule sets from the same start with
  // that measure (expectedLines). Where that differs from the paragraph
  // without the rule, the case name says so.
  const opener4 = text('（甲甲（');
  /** A 2pt run of differently formatted text: one 1pt cell. */
  const mark = (value: string) => text(value, 4, '<w:b/>');
  const math = (value: string): Token => ({ kind: 'object', xml: `<m:oMath><m:r><m:t>${value}</m:t></m:r></m:oMath>` });
  it.each<[string, Token[], number, string?]>([
    ['text overflow (wider than without the rule)', [opener4, text('ABCD'), text(' 甲')], 36],
    ['an inline equation (wider than without the rule)', [opener4, math('xyz'), text('甲')], 36],
    ['an inline picture (wider than without the rule)', [opener4, { kind: 'object', xml: inlinePicture(15) }, text('甲')], 36],
    ['a manual line break (wider than without the rule)', [opener4, BREAK, text('甲')], 36],
    ['the paragraph end (wider than without the rule)', [opener4], 36],
    ['an optional hyphen (wider than without the rule)', [opener4, { kind: 'whole', text: 'ab', xml: run('a').replace('</w:t></w:r>', '</w:t><w:softHyphen/><w:t>b</w:t></w:r>') }, text(' 甲')], 36],
    ['a justified Latin word (wider than without the rule)', [opener4, text('ABCD'), text(' 甲')], 36, '<w:jc w:val="both"/>'],
    ['white space before a manual break (wider than without the rule)', [opener4, text(' ', 40, '', 'en-US'), BREAK, text('甲')], 35],
    ['a smaller opener after content (wider than without the rule)', [text('（甲甲'), text('乙', 28), text('（', 12)], 35],
    ['a variation selector in its own run (wider than without the rule)', [opener4, mark('︀')], 39],
    ['a combining mark in its own run (wider than without the rule)', [opener4, mark('゙')], 39],
    ['a joiner in its own run (wider than without the rule)', [opener4, mark('‍')], 39],
    ['an emoji modifier in its own run (wider than without the rule)', [opener4, mark('\u{1f3fb}')], 39],
    ['an emoji modifier in the same run', [text('（甲甲（\u{1f3fb}')], 39],
    ['a joiner sequence in its own run (wider than without the rule)', [opener4, mark('\u{1f466}‍\u{1f466}')], 39],
    ['a keycap sequence (wider than without the rule)', [text('（甲甲甲'), mark('#️⃣')], 39],
    ['a regional-indicator pair (wider than without the rule)', [text('（甲甲甲'), mark('\u{1f1ef}\u{1f1f5}')], 39],
    ['a zero-width space after an opener (wider than without the rule)', [opener4, mark('​'), text('甲')], 39],
    ['seventeen regional indicators in their own run (wider than without the rule)', [opener4, mark('\u{1f1ef}'.repeat(17))], 39],
    ['an opener moved down with a non-breaking hyphen unit (wider than without the rule)', [text('甲甲'), text('（', 40, '<w:b/>'),
      { kind: 'whole', text: '-乙', xml: run('乙').replace('<w:t xml:space="preserve">', '<w:noBreakHyphen/><w:t xml:space="preserve">') }, text('甲')], 36],
    ['an opener in its own run before a Latin word (wider than without the rule)', [text('甲甲甲'), text('（', 40, '<w:b/>'), text('ABC'), text(' 甲')], 36],
  ])('breaks a line led by a compressed mark as the paragraph without the rule breaks it a half cell wider: %s', (_path, tokens, bandPt, pPr = '') => {
    const on = lineContents(paragraph(tokensXml(tokens), { bandPt, pPr }));
    expect(on).toEqual(expectedLines(tokens, bandPt, pPr));
    const off = lineContents(paragraph(tokensXml(tokens), { bandPt, pPr, top: false }));
    expect(_path.includes('wider than without the rule')).toBe(JSON.stringify(on) !== JSON.stringify(off));
  });

  it('breaks every line as the paragraph without the rule breaks it from the same start (randomized)', () => {
    let seed = 0x2630;
    const random = () => {
      seed = (seed + 0x6d2b79f5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    const pick = <T,>(items: readonly T[]): T => items[Math.floor(random() * items.length)]!;
    const characters = ['（', '（', '「', '甲', '乙', 'あ', '）', '、', ' ', '︀', '\u{1f3fb}'];
    const separate = ['︀', '゙', '‍', '​', '\u{1f3fb}', '‍\u{1f466}', '#️⃣',
      '\u{1f1ef}\u{1f1f5}', '\u{1f1ef}'.repeat(5)];
    const sample = (): Token[] => {
      const tokens: Token[] = [text(pick(['（', '「', '（甲']))];
      for (let count = 3 + Math.floor(random() * 6); count > 0; count -= 1) {
        const roll = random();
        if (roll < 0.08) tokens.push(BREAK);
        else if (roll < 0.14) tokens.push(math('x'));
        else if (roll < 0.22) tokens.push(text(pick(separate), pick([40, 4]), '<w:b/>'));
        else {
          let value = '';
          for (let length = 1 + Math.floor(random() * 3); length > 0; length -= 1) value += pick(characters);
          tokens.push(value.trim() === '' ? text(value, 40, '', 'en-US') : text(value, pick([40, 40, 28, 12])));
        }
      }
      return tokens;
    };
    const failures: string[] = [];
    let compressedLines = 0;
    for (let index = 0; index < 40; index += 1) {
      const tokens = sample();
      for (const bandPt of [22, 31, 36, 47]) {
        const on = lineContents(paragraph(tokensXml(tokens), { bandPt }));
        const expected = expectedLines(tokens, bandPt, '', () => { compressedLines += 1; });
        if (JSON.stringify(on) !== JSON.stringify(expected)) {
          failures.push(`${bandPt}pt ${JSON.stringify(tokens.map((t) => t.kind === 'text' ? [t.text, /w:val="(\d+)"/.exec(t.xml('x'))?.[1]] : t.kind))} ${JSON.stringify(expected)} / ${JSON.stringify(on)}`);
        }
      }
    }
    expect(failures).toEqual([]);
    expect(compressedLines).toBeGreaterThan(50);
  }, 120_000);

  it('reproduces the paragraph without the rule through its own oracle', () => {
    // The oracle's line-by-line restart is faithful: without compression it
    // sets exactly the lines the whole paragraph sets.
    const tokens = [text('（甲'), text('乙（', 28), BREAK, text('（あ︀', 12), math('x'), text(' 「甲'), mark('\u{1f3fb}'), text('甲乙あ')];
    for (const bandPt of [22, 31, 47]) {
      expect(expectedLines(tokens, bandPt, '', undefined, false))
        .toEqual(lineContents(paragraph(tokensXml(tokens), { bandPt, top: false })));
    }
  });
});

/** A piece of a test paragraph: a run of text (splittable at any character,
 * keeping its formatting), an unsplittable run shown as `text`, an object
 * shown as one non-text placement, or a manual line break. */
type Token =
  | { kind: 'text'; text: string; xml: (value: string) => string }
  | { kind: 'whole'; text: string; xml: string }
  | { kind: 'object'; xml: string }
  | { kind: 'break' };

const BREAK: Token = { kind: 'break' };

/** A text run of `value` at `halfPoints` (40: 10pt cells). */
function text(value: string, halfPoints = 40, extra = '', lang = 'ja-JP'): Token {
  return {
    kind: 'text',
    text: value,
    xml: (part) => run(part, lang, extra).replace('<w:sz w:val="40"/>', `<w:sz w:val="${halfPoints}"/>`),
  };
}

function tokensXml(tokens: readonly Token[]): string {
  return tokens.map((token) => token.kind === 'text' ? token.xml(token.text)
    : token.kind === 'break' ? '<w:r><w:br/></w:r>' : token.xml).join('');
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

/** The half cell (pt) of a line starting at `tokens`: half the cell of a
 * leading full-width opener of a Japanese run that is a grapheme cluster of
 * its own, read across the runs after it (the measurer gives every
 * character half an em). */
function halfCellAt(tokens: readonly Token[]): number {
  const head = tokens[0];
  if (head?.kind !== 'text' || !'（「'.includes(head.text.charAt(0))) return 0;
  if (!head.xml('x').includes('w:eastAsia="ja-JP"')) return 0;
  let following = head.text;
  for (const token of tokens.slice(1)) {
    if (following.length > 1 || token.kind !== 'text') break;
    following += token.text;
  }
  if ([...graphemes.segment(following)][0]!.segment.length !== 1) return 0;
  const halfPoints = Number(/<w:sz w:val="(\d+)"\/>/.exec(head.xml('x'))![1]);
  return halfPoints / 2 / 2 / 2;
}

/** The lines the paragraph of `tokens` should set under topLinePunct: from
 * each line's start, the first line the paragraph without the rule sets from
 * there in a band wider by that line's half cell. */
function expectedLines(
  tokens: readonly Token[],
  bandPt: number,
  pPr: string,
  onCompressed?: () => void,
  compress = true,
): string[] {
  const lines: string[] = [];
  let rest = [...tokens];
  while (rest.length > 0) {
    const half = compress ? halfCellAt(rest) : 0;
    if (half > 0) onCompressed?.();
    const line = lineContents(paragraph(tokensXml(rest), { bandPt: bandPt + half, pPr, top: false }))[0] ?? '';
    lines.push(line);
    rest = consumeLine(rest, line);
    if (rest[0]?.kind === 'break') {
      rest = rest.slice(1);
      if (rest.length === 0) lines.push('');
    }
  }
  return lines;
}

/** The tokens after a line of content `line` (lineContents) taken from the
 * start of `tokens`; a text run the line ends inside is split there. */
function consumeLine(tokens: readonly Token[], line: string): Token[] {
  let remaining = line;
  const rest = [...tokens];
  while (remaining.length > 0) {
    const token = rest[0];
    if (token === undefined) throw new Error(`line ${line} runs past the paragraph`);
    if (token.kind === 'object') {
      const marker = /^\[[a-z-]+\]/.exec(remaining);
      if (!marker) throw new Error(`line ${line} has no object at ${remaining}`);
      remaining = remaining.slice(marker[0].length);
      rest.shift();
    } else if (token.kind === 'whole') {
      if (!remaining.startsWith(token.text)) throw new Error(`line ${line} ends inside ${token.text}`);
      remaining = remaining.slice(token.text.length);
      rest.shift();
    } else if (token.kind === 'text') {
      const shared = Math.min(remaining.length, token.text.length);
      if (remaining.slice(0, shared) !== token.text.slice(0, shared)) throw new Error(`line ${line} differs at ${token.text}`);
      remaining = remaining.slice(shared);
      if (shared === token.text.length) rest.shift();
      else rest[0] = { ...token, text: token.text.slice(shared) };
    } else {
      throw new Error(`line ${line} runs into a break`);
    }
  }
  return rest;
}
