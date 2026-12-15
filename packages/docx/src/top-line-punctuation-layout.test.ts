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

function layout(body: string, sectPr = '') {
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
      + '</Types>')],
    ['_rels/.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rIdImg" Type="${rel}/image" Target="media/p.png"/></Relationships>`)],
    ['word/document.xml', xml(document)],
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
        width: [...text].length * px * 0.5,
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
function lineContents(body: string): string[] {
  const node = layout(body)[0]!.layers.body.find((item) => item.kind === 'paragraph');
  if (node?.kind !== 'paragraph') throw new Error('no paragraph');
  return node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : `[${piece.kind}]`).join(''));
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

/** Each line of the first paragraph on the first page: its content (as
 * lineContents), where it starts and where its last visible cluster ends (pt
 * from the left margin), and whether its last grapheme cluster, read across
 * its text pieces, starts with a line-end-forbidden opener. */
function lineGeometry(body: string): { text: string; startPt: number; visibleEndPt: number; forbiddenEnd: boolean }[] {
  const node = layout(body)[0]!.layers.body.find((item) => item.kind === 'paragraph');
  if (node?.kind !== 'paragraph') throw new Error('no paragraph');
  return node.lines.map((line) => {
    let startPt = Number.POSITIVE_INFINITY;
    let visibleEndPt = 0;
    let text = '';
    for (const piece of line.placements) {
      if (piece.kind === 'text') {
        const first = piece.clusters[0];
        if (first) startPt = Math.min(startPt, piece.origin.xPt + first.offset.xPt - 72);
        text += piece.text;
        const visible = piece.text.replace(/[\s\u3000]+$/u, '');
        const trailing = [...piece.text].length - [...visible].length;
        const last = piece.clusters[piece.clusters.length - 1 - trailing];
        if (visible.length > 0 && last) visibleEndPt = piece.origin.xPt + last.offset.xPt + last.advancePt - 72;
      } else if ('bounds' in piece && piece.bounds) {
        startPt = Math.min(startPt, piece.bounds.xPt - 72);
        visibleEndPt = piece.bounds.xPt + piece.bounds.widthPt - 72;
        text = '';
      }
    }
    const clusters = [...graphemes.segment(text.replace(/[\s\u3000]+$/u, ''))];
    const forbiddenEnd = '（「'.includes(clusters.at(-1)?.segment.charAt(0) || 'x');
    return {
      text: line.placements.map((piece) => piece.kind === 'text' ? piece.text : `[${piece.kind}]`).join(''),
      startPt: Number.isFinite(startPt) ? startPt : 0,
      visibleEndPt,
      forbiddenEnd,
    };
  });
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
    expect(markStart(paragraph(run('（乙乙', 'ja-JP', '<w:rtl/>')))).toEqual({ xPt: 0, line: 0 });
  });

  it('keeps the tab exclusion of the source paragraph across a page break', () => {
    expect(markStart(paragraph(run('甲') + pageBreak + run('（乙乙')), '（', 1)).toEqual({ xPt: -5, line: 0 });
    expect(markStart(paragraph(run('甲') + tab + run('甲') + pageBreak + run('（乙乙')), '（', 1))
      .toEqual({ xPt: 0, line: 0 });
  });

  it('leaves a line beside a float alone', () => {
    // A 100pt picture 100pt from the margin: ten cells fill the left gap and
    // the bracket starts the right one, at the picture's right edge.
    expect(markStart(paragraph(picture(100, 100) + run('甲'.repeat(10) + '（乙乙')))).toEqual({ xPt: 200, line: 0 });
    // A picture at the margin moves the paragraph's first line start.
    expect(markStart(paragraph(picture(0, 100) + run('（乙乙')))).toEqual({ xPt: 100, line: 0 });
  });

  it('keeps an opener its allowance admitted off the line end (kinsoku)', () => {
    // Four cells fit the 36pt band only with the half cell; the Latin word
    // after the last opener does not fit, and the opener moves down with it.
    const texts = lineTexts(paragraph(run('（甲甲（') + run('ABC') + run(' 甲'), { bandPt: 36 }));
    expect(texts[0]).toBe('（甲甲');
    expect(texts[1]?.startsWith('（ABC')).toBe(true);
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

  it('leaves a run with any authored character spacing alone', () => {
    expect(markStart(paragraph(run('（乙乙', 'ja-JP', '<w:spacing w:val="0"/>')))).toEqual({ xPt: 0, line: 0 });
  });

  it('gives kinsoku retraction no half cell beside a float', () => {
    // A 100pt picture at the margin leaves a 36pt gap beside it. The opener
    // after 甲甲 moves down with ABC as on main; no line holds it alone.
    const texts = lineTexts(paragraph(picture(0, 100) + run('甲甲（') + run('ABC') + run(' 甲'), { bandPt: 136 }));
    expect(texts).not.toContain('（');
    expect(texts).toEqual(lineTexts(paragraph(picture(0, 100) + run('甲甲（') + run('ABC') + run(' 甲'),
      { bandPt: 136, top: false })));
  });

  it('counts a tab character in run text across a page break', () => {
    expect(markStart(paragraph(run('甲\t甲') + pageBreak + run('（乙乙')), '（', 1)).toEqual({ xPt: 0, line: 0 });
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

  // Every way a line can end: wherever the half cell is all that lets a
  // line-end-forbidden character onto a line, that line is laid out as
  // without the rule (performFlush refuses the half cell), so the breaks are
  // those without the rule. Tabs and fields keep a paragraph out of scope.
  const sized = (text: string, halfPoints: number) => run(text).replace('<w:sz w:val="40"/>', `<w:sz w:val="${halfPoints}"/>`);
  const opener4 = run('（甲甲（');
  /** A 2pt run of differently formatted text: one 1pt cell. */
  const mark = (text: string) => run(text, 'ja-JP', '<w:b/>').replace('<w:sz w:val="40"/>', '<w:sz w:val="4"/>');
  it.each([
    ['text overflow', opener4 + run('ABCD') + run(' 甲'), 36, ''],
    ['an inline equation', opener4 + '<m:oMath><m:r><m:t>xyz</m:t></m:r></m:oMath>' + run('甲'), 36, ''],
    ['an inline picture', opener4 + inlinePicture(15) + run('甲'), 36, ''],
    ['a manual line break', opener4 + '<w:r><w:br/></w:r>' + run('甲'), 36, ''],
    ['the paragraph end', opener4, 36, ''],
    ['an optional hyphen', opener4 + run('a').replace('</w:t></w:r>', '</w:t><w:softHyphen/><w:t>b</w:t></w:r>') + run(' 甲'), 36, ''],
    ['a justified Latin word', opener4 + run('ABCD') + run(' 甲'), 36, '<w:jc w:val="both"/>'],
    ['white space before a manual break', opener4 + run(' ', 'en-US') + '<w:r><w:br/></w:r>' + run('甲'), 35, ''],
    ['a smaller opener after content the half cell let on', run('（甲甲') + sized('乙', 28) + sized('（', 12), 35, ''],
    ['a variation selector in its own run', opener4 + mark('\ufe00'), 39, ''],
    ['a combining mark in its own run', opener4 + mark('\u3099'), 39, ''],
    ['a joiner in its own run', opener4 + mark('\u200d'), 39, ''],
    ['an emoji modifier in its own run', opener4 + mark('\u{1f3fb}'), 39, ''],
    ['an emoji modifier in the same run', run('（甲甲（\u{1f3fb}'), 39, ''],
    ['a joiner sequence in its own run', opener4 + mark('\u{1f466}\u200d\u{1f466}'), 39, ''],
    ['a keycap sequence', run('（甲甲甲') + mark('#\ufe0f\u20e3'), 39, ''],
    ['a regional-indicator pair', run('（甲甲甲') + mark('\u{1f1ef}\u{1f1f5}'), 39, ''],
  ])('never ends a line with an opener only its half cell let on: %s', (_path, runs, bandPt, pPr) => {
    const body = (top: boolean) => paragraph(runs, { bandPt, top, pPr });
    const off = lineContents(body(false));
    expect(off[0]?.startsWith('（甲甲')).toBe(true);
    expect(lineContents(body(true))).toEqual(off);
  });

  it('breaks as without the rule wherever the half cell does not lead a line (randomized)', () => {
    let seed = 0x2630;
    const random = () => {
      seed = (seed + 0x6d2b79f5) | 0;
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
    const pick = <T,>(items: readonly T[]): T => items[Math.floor(random() * items.length)]!;
    const characters = ['（', '（', '「', '甲', '乙', 'あ', '）', '、', ' ', '\ufe00', '\u{1f3fb}'];
    const tokens = () => {
      const count = 3 + Math.floor(random() * 6);
      let xml = '';
      for (let index = 0; index < count; index += 1) {
        const roll = random();
        if (roll < 0.08) xml += '<w:r><w:br/></w:r>';
        else if (roll < 0.14) xml += '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';
        else if (roll < 0.22) {
          const text = pick(['\ufe00', '\u3099', '\u200d', '\u{1f3fb}', '\u200d\u{1f466}', '#\ufe0f\u20e3', '\u{1f1ef}\u{1f1f5}']);
          xml += pick([run(text, 'ja-JP', '<w:b/>'), sized(text, 4).replace('<w:rPr>', '<w:rPr><w:b/>')]);
        }
        else {
          let text = '';
          for (let length = 1 + Math.floor(random() * 3); length > 0; length -= 1) text += pick(characters);
          xml += text.trim() === '' ? run(text, 'en-US') : sized(text, pick([40, 40, 28, 12]));
        }
      }
      return xml;
    };
    const failures: string[] = [];
    for (let sample = 0; sample < 60; sample += 1) {
      const runs = run(pick(['（', '「', '（甲'])) + tokens();
      for (const bandPt of [22, 31, 36, 47]) {
        const on = lineGeometry(paragraph(runs, { bandPt }));
        const off = lineGeometry(paragraph(runs, { bandPt, top: false }));
        const label = `${bandPt}pt ${JSON.stringify(off.map((line) => line.text))} / ${JSON.stringify(on.map((line) => line.text))}`;
        // No line ends, at its visible end, with a line-end-forbidden
        // character it could not hold without its half cell, unless the
        // paragraph without the rule sets that same line (an overlong unit).
        for (const line of on) {
          if (line.forbiddenEnd && line.visibleEndPt - line.startPt > bandPt + 0.01
            && !off.some((other) => other.text === line.text)) failures.push(`forbidden end: ${label}`);
        }
        // The breaks are those without the rule up to the first line the half
        // cell legitimately changed: a line that kept its half cell, which is
        // broken by the same paths in its wider room (where a cluster that
        // overflows it may move more of it down than the narrower room did).
        const first = on.findIndex((line, index) => line.text !== off[index]?.text);
        if (first < 0) {
          if (on.length !== off.length) failures.push(`line count: ${label}`);
          continue;
        }
        if (!(on[first]!.startPt < 0)) failures.push(`breaks: ${label}`);
      }
    }
    expect(failures).toEqual([]);
  }, 60_000);
});
