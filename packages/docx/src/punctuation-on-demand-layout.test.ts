/// <reference types="node" />

import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import type { DocxDocumentModel } from './types.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { distributeLineSlack, justifiedGapCharacters } from './text-distribute.js';
import { storeZip } from './conformance/generate.js';

const prefixSetups = vi.hoisted(() => ({ count: 0 }));
vi.mock('./line-breaker/punctuation-on-demand.js', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./line-breaker/punctuation-on-demand.js')>();
  return {
    ...actual,
    onDemandPrefixFacts: (...args: Parameters<typeof actual.onDemandPrefixFacts>) => {
      prefixSetups.count += 1;
      return actual.onDemandPrefixFacts(...args);
    },
  };
});

// WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND through the parser and the
// production layout. The measurer gives ideographs and 、 a full em, ASCII
// half an em, and 、 ink in the left quarter of its cell, so 20pt text has
// 20pt cells and a compressible 、.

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

/** One paragraph of `runs`, justified unless `jc` says otherwise; `bandPt` narrows it with a right indent. */
function paragraph(runs: string, { bandPt, pPr = '', jc = 'both' }: { bandPt?: number; pPr?: string; jc?: string } = {}) {
  const indent = bandPt === undefined ? '' : `<w:ind w:right="${(468 - bandPt) * 20}"/>`;
  return `<w:p><w:pPr>${pPr}${indent}<w:jc w:val="${jc}"/></w:pPr>${runs}</w:p>`;
}

const settings = (control = 'compressPunctuation', mode = 15) => `<w:characterSpacingControl w:val="${control}"/>`
  + `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat>`;

function layout(body: string, sectPr = '', settings?: string, styles?: string) {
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
      + (styles === undefined ? '' : '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>')
      + '</Types>')],
    ['_rels/.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + `<Relationship Id="rIdImg" Type="${rel}/image" Target="media/p.png"/>`
      + (settings === undefined ? '' : `<Relationship Id="rIdSet" Type="${rel}/settings" Target="settings.xml"/>`)
      + (styles === undefined ? '' : `<Relationship Id="rIdSty" Type="${rel}/styles" Target="styles.xml"/>`)
      + '</Relationships>')],
    ['word/document.xml', xml(document)],
    ...(settings === undefined ? [] : [['word/settings.xml', xml(`<w:settings xmlns:w="${W}">${settings}</w:settings>`)] as [string, Uint8Array]]),
    ...(styles === undefined ? [] : [['word/styles.xml', xml(`<w:styles xmlns:w="${W}">${styles}</w:styles>`)] as [string, Uint8Array]]),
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

/** Marks whose ink ends a quarter em into their cell when they end a text. */
let inkEndsEarly = /[、）]$/u;
/** With this set, ` .,i` have a quarter of an em and a lone opening bracket
 * or ・：； the blank of a Japanese face before its ink. */
let narrowLatin = false;
/** With this set, ・：； stand in the middle of their cell. */
let centredMarks = false;
const blankBeforeInk = (text: string) => centredMarks && /^[・：；]$/u.test(text) ? 0.375 : !narrowLatin ? 0
  : /^[（「『【［｛〔〈《“‘]$/u.test(text) ? 0.5 : /^[・：；]$/u.test(text) ? 0.375 : 0;

/** Ideographs and marks a full em, ASCII half an em; the ink of a trailing 、
 * or ） (and of the marks of {@link inkEndsEarly}) ends a quarter em into
 * its cell. */
function measureContext(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'normal',
    measureText: (text: string) => {
      const px = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      const width = [...text.replace(/[\u200b-\u200d\u2060\ufeff]/g, '')]
        .reduce((sum, character) => sum + (character.charCodeAt(0) < 0x80 ? (narrowLatin && ' .,i'.includes(character) ? 0.25 : 0.5) : 1) * px, 0);
      return {
        width,
        actualBoundingBoxLeft: -blankBeforeInk(text) * px,
        actualBoundingBoxRight: inkEndsEarly.test(text) ? width - 0.75 * px : width,
        fontBoundingBoxAscent: px * 0.8,
        fontBoundingBoxDescent: px * 0.2,
        actualBoundingBoxAscent: px * 0.8,
        actualBoundingBoxDescent: px * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

/** Advance (pt) of the first text placement holding 、 on the first page,
 * in body paragraphs or table cells. */
function markAdvance(body: string, control?: string, mode?: number): number | undefined {
  const find = (value: unknown): number | undefined => {
    if (Array.isArray(value)) {
      for (const item of value) {
        const found = find(item);
        if (found !== undefined) return found;
      }
      return undefined;
    }
    if (!value || typeof value !== 'object') return undefined;
    const record = value as Record<string, unknown>;
    if (record.kind === 'text' && typeof record.text === 'string' && record.text.includes('、')) {
      return record.advancePt as number;
    }
    for (const child of Object.values(record)) {
      const found = find(child);
      if (found !== undefined) return found;
    }
    return undefined;
  };
  return find(layout(body, '', settings(control, mode))[0]!.layers);
}

const cell = (text: string, tcPr = '', width = 4000) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${tcPr}</w:tcPr>${paragraph(run(text))}</w:tc>`;
const table = (cells: string, tblPr = '') => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tr><w:trPr><w:trHeight w:val="4000"/></w:trPr>${cells}</w:tr></w:tbl><w:p/>`;

const run10 = (text: string, extra = '') =>
  `<w:r><w:rPr><w:rFonts w:ascii="Face" w:eastAsia="Face" w:hAnsi="Face" w:cs="Face"/>${extra}<w:sz w:val="20"/><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr>`
  + `<w:t xml:space="preserve">${text}</w:t></w:r>`;

describe('WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND through the parser and layout', () => {
  it('keeps the cells of a line that fits', () => {
    for (const control of ['compressPunctuation', 'compressPunctuationAndJapaneseKana']) {
      for (const mode of [12, 14, 15]) {
        expect(markAdvance(paragraph(run('甲甲甲、かな甲'), { bandPt: 200 }), control, mode), `${control} ${mode}`).toBe(140);
      }
    }
  });

  it('sizes an autofit cell with the same gate', () => {
    const columns = (control: string) => {
      const page = layout(table(cell('甲甲甲、甲甲甲', '', 0), '<w:tblW w:w="0" w:type="auto"/>'), '', settings(control))[0]!;
      const node = page.layers.body.find((item) => item.kind === 'table');
      if (node?.kind !== 'table') throw new Error('no table');
      return node.columnWidthsPt[0]!;
    };
    expect(columns('compressPunctuation')).toBeCloseTo(columns('doNotCompress'), 6);
  });

  it('compresses the marks of a rotated table cell only on demand', () => {
    for (const direction of ['tbRl', 'btLr', 'tbRlV']) {
      const tcPr = `<w:textDirection w:val="${direction}"/>`;
      expect(markAdvance(table(cell('甲甲甲、甲甲甲', tcPr)))).toBe(140);
      expect(markAdvance(table(cell('甲甲甲、甲甲甲', tcPr, 0), '<w:tblW w:w="0" w:type="auto"/>'))).toBe(140);
      // A row 5pt shorter than the seven cells keeps them on one line.
      const low = table(cell('甲甲甲、甲甲甲', tcPr)).replace('<w:trHeight w:val="4000"/>', '<w:trHeight w:val="2700" w:hRule="exact"/>');
      expect(markAdvance(low)).toBeCloseTo(135, 6);
    }
  });

  it('places an admitted head in the gap beside a float', () => {
    // 22 cells of 10pt (220pt) with two 、 in the 219pt gap a 81pt float
    // leaves: admitted with 1pt of compression, beside the float.
    const text = `${'甲'.repeat(4)}、${'甲'.repeat(4)}、${'甲'.repeat(12)}${'乙'.repeat(10)}`;
    const node = layout(paragraph(run10(text) + picture(0, 81), { bandPt: 300 }), '', settings())[0]!
      .layers.body.find((item) => item.kind === 'paragraph');
    if (node?.kind !== 'paragraph') throw new Error('no paragraph');
    const first = node.lines[0]!.placements.find((piece) => piece.kind === 'text');
    if (first?.kind !== 'text') throw new Error('no text');
    expect(first.text).toBe(text.slice(0, 22));
    expect(first.origin.xPt).toBeCloseTo(72 + 81, 6);
    expect(first.advancePt).toBeCloseTo(219, 6);
  });

  it('takes a Latin word split by a formatting seam as one word', () => {
    // 40 cells with one 、 and the word 1111 after its automatic gap overflow
    // a 415pt band by the mark's and the gap's room: the word stays.
    const cjk = `${'甲'.repeat(20)}、${'甲'.repeat(19)}`;
    const texts = (runs: string) => {
      const node = layout(paragraph(runs, { bandPt: 415 }), '', settings())[0]!
        .layers.body.find((item) => item.kind === 'paragraph');
      if (node?.kind !== 'paragraph') throw new Error('no paragraph');
      return node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join(''));
    };
    const expected = [`${cjk}1111`, '乙乙'];
    expect(texts(run10(`${cjk}1111乙乙`))).toEqual(expected);
    expect(texts(run10(cjk) + run10('11') + run10('11', '<w:kern w:val="2"/>') + run10('乙乙'))).toEqual(expected);
  });

  it('admits a Latin word by its visible text before a hanging space', () => {
    // The space after 1111 hangs at the line end: neither the fit nor the
    // admission (its cells and candidate cell) sees it.
    const cjk = `${'甲'.repeat(20)}、${'甲'.repeat(19)}`;
    const texts = (runs: string) => {
      const node = layout(paragraph(runs, { bandPt: 418 }), '', settings())[0]!
        .layers.body.find((item) => item.kind === 'paragraph');
      if (node?.kind !== 'paragraph') throw new Error('no paragraph');
      return node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join(''));
    };
    expect(texts(run10(`${cjk}1111 乙乙`))[0]).toMatch(/1111 ?$/);
    expect(texts(run10(cjk) + run10('11') + run10('11 ', '<w:kern w:val="2"/>') + run10('乙乙'))[0]).toMatch(/1111 ?$/);
  });

  it('admits a unit holding the first compressible mark of the paragraph', () => {
    // 19 cells, then the unit 1111） (the paragraph's only mark) overflow a
    // 218pt band by less than its room: the unit stays on line 1.
    const node = layout(paragraph(run10(`${'甲'.repeat(19)}1111）乙乙`), { bandPt: 218 }), '', settings())[0]!
      .layers.body.find((item) => item.kind === 'paragraph');
    if (node?.kind !== 'paragraph') throw new Error('no paragraph');
    const texts = node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join(''));
    expect(texts[0]).toBe(`${'甲'.repeat(19)}1111）`);
  });

  it('hangs the last mark after a number and compresses the marks before it', () => {
    // Windows controls (mode 14): 甲乙12、」 is 40pt without its 」.
    const first = (text: string, bandPt: number) => {
      const node = layout(paragraph(run10(text), { bandPt, jc: 'left', pPr: '<w:autoSpaceDN w:val="0"/>' }), '', settings('compressPunctuation', 14))[0]!
        .layers.body.find((item) => item.kind === 'paragraph');
      if (node?.kind !== 'paragraph') throw new Error('no paragraph');
      return node.lines[0]!.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join('');
    };
    expect(first('甲乙12、」丙', 41)).toBe('甲乙12、」');
    expect(first('甲乙12、」丙', 39)).toBe('甲乙12、」');
    expect(first('甲乙12、」丙', 34)).toBe('甲乙');
  });

  it('breaks a joined unit the marks cannot admit at its hyphen', () => {
    // a abc-def）） in an 89pt band: the whole unit overflows by more than
    // its marks can give, so the line ends at the hyphen. overflowPunct off:
    // the last ） hangs otherwise.
    const lead = run('a ').replace('<w:sz w:val="40"/>', '<w:sz w:val="16"/>');
    const body = paragraph(lead + run('abc-def') + run('）', 'ja-JP', '<w:b/>') + run('）'), { bandPt: 89, pPr: '<w:overflowPunct w:val="0"/>' });
    const node = layout(body, '', settings())[0]!.layers.body.find((item) => item.kind === 'paragraph');
    if (node?.kind !== 'paragraph') throw new Error('no paragraph');
    const texts = node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join(''));
    expect(texts).toEqual(['a abc-', 'def））']);
  });

  it('admits a joined unit by the pieces it measured, not their whole segments', () => {
    // 1111 and ） (joined across a kerning seam) overflow a 216pt band by
    // more than the room of the one mark inside the unit; the 、 later in
    // the segment of ） are not on the candidate line. overflowPunct off: ）
    // hangs otherwise.
    const node = layout(paragraph(run10(`${'甲'.repeat(19)}1111`)
      + run10('）乙、乙、乙、乙、乙、乙', '<w:kern w:val="2"/>'), { bandPt: 216, pPr: '<w:overflowPunct w:val="0"/>' }), '', settings())[0]!
      .layers.body.find((item) => item.kind === 'paragraph');
    if (node?.kind !== 'paragraph') throw new Error('no paragraph');
    const texts = node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join(''));
    expect(texts[0]).toBe('甲'.repeat(19));
  });

  it('admits a closing mark after spaces by what the spaces and marks of the line give', () => {
    // Bracketed words with kept spaces in a justified paragraph: 甲甲甲（ 幅
    // ）甲甲、甲甲（ mm ） is 160pt; its spaces (5pt), ） and 、 (5pt each) take
    // the 12-14pt it exceeds a 146-148pt band by, so that the last ） stands
    // inside with its whole cell (WORD_MODE15_JUSTIFIED_SHARES) and the
    // bracketed word ends line 1, and the paragraph keeps the per-language tables: （ ends no line
    // (WORD_KINSOKU_TABLES across U+0020 spaces) but moves down with 1 ）.
    for (const bandPt of [146, 147, 148]) {
      const node = layout(paragraph(run10(`甲甲甲（ 幅 ）甲甲、甲甲（ mm ）とする。${'甲'.repeat(9)}（ 1 ）で変わらない。`), { bandPt }), '', settings())[0]!
        .layers.body.find((item) => item.kind === 'paragraph');
      if (node?.kind !== 'paragraph') throw new Error('no paragraph');
      const texts = node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join(''));
      expect(texts).toEqual(['甲甲甲（ 幅 ）甲甲、甲甲（ mm ）', `とする。${'甲'.repeat(9)}`, '（ 1 ）で変わらない。']);
      const mark = node.lines[0]!.placements.at(-1)!;
      if (mark.kind !== 'text' || mark.text !== '）') throw new Error('no mark of its own');
      expect(mark.origin.xPt).toBeCloseTo(72 + bandPt - 10, 6);
    }
  });

  it('keeps U+3000 of another font on the line it does not fit', () => {
    const spaces = run10('\u3000\u3000').replaceAll('"Face"', '"Other"');
    for (const text of ['甲甲甲甲甲甲甲', '甲甲甲 甲甲甲甲', '甲甲甲、甲甲。']) {
      // 68pt: the marks of the last text give the 2pt it is too wide.
      for (const [after, bandPt] of [['', 75], ['', 79], ['乙乙乙', 68], ['乙乙乙', 75], ['乙乙乙', 79]] as const) {
        const node = layout(paragraph(run10(text) + spaces + (after && run10(after)), { bandPt }), '', settings())[0]!
          .layers.body.find((item) => item.kind === 'paragraph');
        if (node?.kind !== 'paragraph') throw new Error('no paragraph');
        const texts = node.lines.map((line) => line.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join(''));
        expect(texts.filter((line) => line.startsWith('\u3000')), `${text}|${after} ${bandPt}`).toEqual([]);
        if (!after) expect(texts).toHaveLength(1);
      }
    }
  });

  it('hangs a mark after spaces only with the compression the line takes', () => {
    // （ mm ） （ mm ）。 （ 幅 ） in an 81pt band (overflowPunct on): the line
    // paints at most its one hanging final mark past the band, never content
    // the marks' compression would admit but the line does not take.
    inkEndsEarly = /[、）。]$/u;
    try {
      const node = layout(paragraph(run10('（ mm ） （ mm ）。 （ 幅 ）'), { bandPt: 81 }), '', settings())[0]!
        .layers.body.find((item) => item.kind === 'paragraph');
      if (node?.kind !== 'paragraph') throw new Error('no paragraph');
      const lines = node.lines.map((line) => line.placements
        .filter((piece) => piece.kind === 'text' && piece.text.trim().length > 0));
      for (const line of lines) {
        // Ink end of the line, less its trailing spaces and one final mark.
        const last = line.at(-1)!;
        if (last.kind !== 'text') continue;
        const end = last.origin.xPt + last.advancePt * last.text.trimEnd().length / last.text.length;
        const markPt = /[）。]$/u.test(last.text.trimEnd()) ? 10 : 0;
        expect(end - markPt).toBeLessThanOrEqual(72 + 81 + 1e-6);
      }
    } finally {
      inkEndsEarly = /[、）]$/u;
    }
  });

  it('gives every pair of a narrow character and a mark a finite, non-negative width', () => {
    // Justified paragraphs of 24 cells with the pair at four places, split at
    // every seam or in one run, in bands that ask each mark for its room.
    const advances = (value: unknown): number[] => {
      if (Array.isArray(value)) return value.flatMap(advances);
      if (!value || typeof value !== 'object') return [];
      const record = value as Record<string, unknown>;
      return [...(record.kind === 'text' ? [record.advancePt as number] : []), ...Object.values(record).flatMap(advances)];
    };
    let seed = 1;
    const random = (count: number) => (seed = seed * 48271 % 2147483647) % count;
    narrowLatin = true;
    inkEndsEarly = /[、。，．）」』】］｝〕〉》”’]$/u;
    try {
      for (const mode of [14, 15]) {
        let body = '';
        for (const narrow of [' ', '.', ',', 'i', '1', '. ']) {
          for (const mark of '（「『【［｛〔〈《“‘）」』】］｝〕〉》”’、。，．・：；') {
            const pieces = Array.from({ length: 24 }, () => '甲');
            for (let count = 0; count < 4; count += 1) pieces.splice(1 + random(pieces.length - 1), 0, ...(random(2) ? [narrow, mark] : [mark, narrow]));
            const extra = random(3) === 0 ? '<w:spacing w:val="-10"/>' : '';
            const runs = random(2) ? pieces.map((piece) => run10(piece, extra)).join('') : run10(pieces.join(''), extra);
            body += paragraph(runs, { bandPt: 200 + random(80) / 2 });
          }
        }
        const pages = layout(body, '', settings().replace('w:val="15"', `w:val="${mode}"`));
        const found = advances(pages.map((page) => page.layers));
        expect(found.length).toBeGreaterThan(300);
        expect(found.filter((advancePt) => !(advancePt >= 0 && Number.isFinite(advancePt)))).toEqual([]);
      }
    } finally {
      narrowLatin = false;
      inkEndsEarly = /[、）]$/u;
    }
  }, 30_000);

  it('takes nothing from 、 。 and ・ of a Korean run', () => {
    // A line 2pt too wide, without spaces: only its mark can give way.
    const first = (mark: string, lang: string) => {
      const node = layout(paragraph(run10(`甲甲甲甲甲${mark}甲甲甲甲甲甲甲甲甲乙丙丙丙`).replace('"ja-JP"', `"${lang}"`),
        { bandPt: 158, pPr: '<w:wordWrap w:val="0"/>' }), '', settings())[0]!.layers.body.find((item) => item.kind === 'paragraph');
      if (node?.kind !== 'paragraph') throw new Error('no paragraph');
      return node.lines[0]!.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join('').at(-1);
    };
    narrowLatin = true;
    inkEndsEarly = /[、。，．）」』】〕〉》]$/u;
    try {
      for (const mark of '、。・，．：；）」』】〕〉》（「『【〔〈《') {
        expect(first(mark, 'ja-JP'), mark).toBe('乙');
        expect(first(mark, 'ko-KR'), mark).toBe('、。・'.includes(mark) ? '甲' : '乙');
      }
    } finally {
      narrowLatin = false;
      inkEndsEarly = /[、）]$/u;
    }
  });

  it('sets up prefix facts only where a mark can compress', () => {
    // One 、 opens a paragraph of 2000 ideographs, 20 to a line: the lines
    // after the first hold no mark, so their unit and split checks skip the
    // setup; only the first line pays it, a constant number of times.
    prefixSetups.count = 0;
    const node = layout(paragraph(run10(`甲、${'甲'.repeat(2000)}`), { bandPt: 200 }), '', settings())[0]!
      .layers.body.find((item) => item.kind === 'paragraph');
    if (node?.kind !== 'paragraph') throw new Error('no paragraph');
    expect(node.lines.length).toBeGreaterThan(10);
    expect(prefixSetups.count).toBeLessThanOrEqual(4);
  });
});

describe('WORD_LINE_END_PUNCTUATION_OVERHANG', () => {
  /** The text of the first line of `cells` and 丁, `overflow` short of the
   * natural 10pt cells of `cells` (5pt for ASCII), and that line's advance. */
  const first = (cells: string, overflow: number, { mode = 14, jc = 'both', control = 'compressPunctuation', gapPt = 0, after = '丁丁丁丁丁', sectPr = '' } = {}) => {
    const natural = [...cells].reduce((sum, cell) => sum + (cell < '\x80' ? 5 : 10), gapPt);
    const body = paragraph(run10(`${cells}${after}`), {
      bandPt: natural - overflow, jc, pPr: '<w:adjustRightInd w:val="0"/>' + (gapPt > 0 ? '' : '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>'),
    });
    const node = layout(body, sectPr, settings(control, mode))[0]!.layers.body.find((item) => item.kind === 'paragraph');
    if (node?.kind !== 'paragraph') throw new Error('no paragraph');
    return node.lines[0]!.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join('');
  };
  /** The line up to its last unit, with `marks` 、 inside. */
  const line = (marks: number) => `甲甲${'、甲'.repeat(marks)}${'甲'.repeat(16 - 2 * marks)}`;

  it.each([
    // The cell over the line end passes it by half of the cell before it.
    ['丙', 1, 5], ['丙', 4, 5], ['1丙', 4, 2.5],
    // What is bound to it follows, as far as the marks give way.
    ['1234', 1, 5], ['1234', 2, 10], ['1234', 4, 15], ['12345678', 7, 35],
    // A closing mark hangs besides.
    ['丙）', 1, 15], ['丙）', 4, 15],
  ])('keeps %s behind %i marks up to %f pt', (unit, marks, limit) => {
    const text = line(marks) + unit;
    expect(first(text, limit)).toBe(text);
    expect(first(text, limit + 0.5)).not.toContain(unit);
  });

  it('is the same in every alignment and mode before 15, and not in 15', () => {
    const text = `${line(4)}丙`;
    for (const jc of ['left', 'center', 'right', 'both', 'distribute']) {
      expect(first(text, 5, { jc }), jc).toBe(text);
      expect(first(text, 5.5, { jc }), jc).not.toBe(text);
    }
    for (const mode of [11, 12]) expect(first(text, 5.5, { mode })).not.toBe(text);
    // A later mode is taken with 15.
    for (const mode of [15, 16]) {
      expect(first(text, 5.5, { mode })).toBe(text);
      expect(first(text, 1, { mode, jc: 'left' })).not.toBe(text);
    }
    expect(first(text, 1, { control: 'doNotCompress' })).not.toBe(text);
  });

  /** Runs `check` with the ink of real faces: ・ in the middle of its cell, 」。 in its first quarter. */
  const withInk = (check: () => void) => {
    inkEndsEarly = /[、）」。・]$/u;
    centredMarks = true;
    try {
      check();
    } finally {
      inkEndsEarly = /[、）]$/u;
      centredMarks = false;
    }
  };
  const GRID = '<w:docGrid w:type="linesAndChars" w:linePitch="360"/>';

  it.each([['no grid', ''], ['a linesAndChars grid', GRID]])(
    'adds the half cell of an East Asian mark to the Latin mark that hangs after it, on %s', (_, sectPr) => withInk(() => {
      for (const mark of ['・', '」', '、', '。']) {
        for (const latin of ['.', ',']) {
          const text = `${'甲'.repeat(16)}${mark}${latin}`;
          for (const jc of ['left', 'both']) {
            expect(first(text, 9.5, { jc, sectPr }), `${text} ${jc}`).toBe(text);
            expect(first(text, 10.5, { jc, sectPr }), `${text} ${jc}`).not.toContain(latin);
          }
        }
      }
      // Beside an ideograph it hangs alone.
      expect(first(`${'甲'.repeat(17)}.`, 5.5, { sectPr })).not.toContain('.');
      // At the end of the paragraph it stays inside.
      const last = `${'甲'.repeat(16)}・.`;
      expect(first(last, 4.5, { after: '', sectPr })).toBe(last);
      expect(first(last, 5.5, { after: '', sectPr })).not.toContain('.');
    }));

  it('takes the half cell of a ・ for the bracket that must follow it', () => withInk(() => {
    // A bracket of 6pt is narrower (3pt) than the half cell, so the ・ is over the line end itself.
    const kept = (overflow: number, following: string) => {
      const body = paragraph(run10(`${'甲'.repeat(16)}・`) + run10(following).replace('w:sz w:val="20"', 'w:sz w:val="12"') + run10('丁丁丁'), {
        bandPt: 173 - overflow, jc: 'left', pPr: '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>',
      });
      const node = layout(body, '', settings('compressPunctuation', 14))[0]!.layers.body.find((item) => item.kind === 'paragraph');
      if (node?.kind !== 'paragraph') throw new Error('no paragraph');
      return node.lines[0]!.placements.map((piece) => piece.kind === 'text' ? piece.text : '').join('').slice(16);
    };
    expect(kept(3, ')')).toBe('・)');
    expect(kept(4.5, ')')).toBe('・)');
    expect(kept(5.5, ')')).toBe('');
    // Where the line may end after it, it gives nothing.
    expect(kept(4.5, '1')).toBe('');
  }));

  it('keeps no more of a word behind an automatic gap', () => {
    // The gap before 1234 is a quarter of the em; the first digit must stand
    // inside the line whatever the marks and the gap could give.
    const text = `${line(4)}1234`;
    expect(first(text, 14, { gapPt: 2.5 })).toContain('1234');
    expect(first(text, 15.5, { gapPt: 2.5 })).not.toContain('1');
  });

  it('takes a sixteenth of the em from a kana under its setting', () => {
    const text = `${'かな'.repeat(4)}甲甲甲甲丙`;
    const control = 'compressPunctuationAndJapaneseKana';
    expect(first(text, 5, { control })).toBe(text);
    expect(first(`かな${text.slice(8)}`, 1.25, { control })).toBe(`かな${text.slice(8)}`);
    expect(first(`かな${text.slice(8)}`, 1.5, { control })).not.toContain('丙');
    expect(first(text, 1)).not.toBe(text);
  });
});

describe('WORD_MODE15_JUSTIFIED_SHARES', () => {
  // Word's own numbers: 12pt MS Mincho has the cells of this measurer, 12pt
  // for an ideograph or a mark and 6pt for U+0020.
  const run12 = (text: string, extra = '') => run(text, 'ja-JP', extra).replace('w:sz w:val="40"', 'w:sz w:val="24"');
  const naturalPt = (text: string) => [...text].reduce((sum, character) => sum + (character === ' ' ? 6 : 12), 0);
  const firstLine = (runs: string, bandPt: number, options: { jc?: string; pPr?: string; control?: string; styles?: string } = {}) => {
    const node = layout(paragraph(runs, { bandPt, ...options }), '', settings(options.control), options.styles)[0]!
      .layers.body.find((item) => item.kind === 'paragraph');
    if (node?.kind !== 'paragraph') throw new Error('no paragraph');
    const pieces = node.lines[0]!.placements.flatMap((piece) => piece.kind === 'text' ? [piece] : []);
    // What the fit took is given: only a mark that ends the line passes the band.
    const last = pieces.filter((piece) => piece.text.trim() !== '').at(-1)!;
    const cell = last.clusters.filter((cluster) => last.text.slice(cluster.range.start - last.range.start, cluster.range.end - last.range.start) !== ' ').at(-1)!;
    const markPt = /[、）]\s*$/u.test(last.text) ? 12 : 0;
    expect(last.origin.xPt + cell.offset.xPt + cell.advancePt - markPt, `${last.text} ${bandPt}`).toBeLessThanOrEqual(72 + bandPt + 1e-6);
    return pieces.map((piece) => ({ text: piece.text, x: piece.origin.xPt }));
  };
  const keeps = (text: string, overPt: number, options?: Parameters<typeof firstLine>[2], runs = run12(`${text}\u5348\u672a\u7533\u9149`)) =>
    firstLine(runs, naturalPt(text) - overPt, options).map((piece) => piece.text).join('').trimEnd() === text;

  const LINES: readonly (readonly [string, number, number])[] = [
    // The line, the largest overflow Word keeps and the smallest it does not.
    ['甲乙丙丁戊己庚辛 壬癸子丑寅卯辰巳', 1.5, 1.75],
    ['甲乙丙 丁戊己 庚辛壬 癸子丑 寅卯辰巳', 3.25, 3.5],
    ['甲乙丙 丁戊己 庚辛壬 癸子丑 寅卯辰 巳', 6, 6.25],
    ['甲乙丙丁戊己、辛 壬癸子丑寅卯辰巳', 6.75, 7],
    ['甲乙丙 丁、己 庚、壬 癸子丑 寅卯辰巳', 6.5, 6.75],
    ['甲乙丙丁 戊、庚辛 壬、子 丑寅卯辰 巳', 10.75, 11],
  ];

  it.each(LINES)('keeps the last character of %s as far as Word does', (text, kept, moved) => {
    expect(keeps(text, kept)).toBe(true);
    expect(keeps(text, moved)).toBe(false);
    expect(keeps(text, kept, { jc: 'distribute' })).toBe(true);
    expect(keeps(text, moved, { jc: 'distribute' })).toBe(false);
  });

  it('counts the boundary of an ideograph with a space after it, not before it', () => {
    // Word keeps the third 丙 of each at 3.5pt and moves it at 3.75pt: 1.5pt
    // of each space, and seven boundaries, those after 甲 and 乙 among them.
    const off = { pPr: '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/><w:overflowPunct w:val="0"/>' };
    for (const text of ['甲甲甲甲 a 乙乙 b 丙丙丙', '甲甲甲甲 + 乙乙 + 丙丙丙', '甲甲甲甲 abc 乙乙 def 丙丙丙']) {
      const line = (overPt: number) => firstLine(run12(`${text}丙丙丙`), naturalPt(text) - 6 * (text.match(/[!-~]/gu)!.length) - overPt, off)
        .map((piece) => piece.text).join('');
      expect(line(3.5), text).toBe(text);
      expect(line(3.75), text).toBe(text.slice(0, -1));
    }
  });

  it('takes the em of such a boundary from the ideograph', () => {
    // 12pt ideographs with 24pt spaces of a quarter em, 204pt: Word keeps 辰
    // on 200.5pt and moves it on 200.25pt.
    const text = '甲乙丙 丁戊己庚 辛壬癸 子丑寅 卯辰';
    const runs = text.split(' ').map((part) => run12(part)).join(run12(' ').replace('w:sz w:val="24"', 'w:sz w:val="48"')) + run12('巳午未申');
    const line = (bandPt: number) => firstLine(runs, bandPt, { pPr: '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>' })
      .map((piece) => piece.text).join('');
    narrowLatin = true;
    try {
      expect(line(200.5)).toBe(text);
      expect(line(200.25)).toBe(text.slice(0, -1));
    } finally {
      narrowLatin = false;
    }
  });

  it('counts the boundaries of a symbol beside ideographs like theirs', () => {
    // Every symbol is a full em wide here, so the line ends as in LINES.
    const text = '甲①丙→戊×、辛 壬±子℃寅Ⅳ辰巳';
    expect(keeps(text, 6.75)).toBe(true);
    expect(keeps(text, 7)).toBe(false);
  });

  const defaultLanguage = (language: string) =>
    `<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US" w:eastAsia="${language}"/></w:rPr></w:rPrDefault></w:docDefaults>`;

  it('counts no boundary of Hangul', () => {
    // Word keeps the last syllable of each at 4pt and moves it at 4.5pt: 0.75pt
    // of each space of 3pt. With the boundaries it would move at 3.5pt.
    const pPr = '<w:wordWrap w:val="0"/><w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>';
    narrowLatin = true;
    try {
      for (const text of ['위원회는 새로운 보고서를 다음 달에 발표할 예정이다', '위원회는 새로운 보고서를 다음 달에 발표할 예정이']) {
        const line = (overPt: number) => firstLine(run12(`${text}라고밝혔다`), naturalPt(text) - 3 * 6 - overPt, { pPr, styles: defaultLanguage('ko-KR') })
          .map((piece) => piece.text).join('');
        expect(line(4), text).toBe(text);
        expect(line(4.5), text).toBe(text.slice(0, -1));
      }
    } finally {
      narrowLatin = false;
    }
  });

  it.each([
    ['both', 'ja-JP'], ['both', 'ko-KR'], ['distribute', 'ja-JP'], ['distribute', 'ko-KR'],
  ])('counts the boundaries that paint opens (%s, default language %s)', (jc, language) => {
    const characters = justifiedGapCharacters(jc, language === 'ko-KR');
    for (const text of ['甲乙丙 丁戊己庚 辛壬癸 子丑寅卯辰巳', '한국어 문서 甲乙丙 丁한戊글己 庚辛①壬癸', '한국어로 작성한 문서 한글과한자 甲乙']) {
      // C / shrink <= (12 - C) / stretch for the line without its last character.
      const spaces = text.match(/ /gu)!.length;
      const opened = distributeLineSlack([{ text: text.slice(0, -1) }], 1, 0, 1, -Infinity, true, false, undefined, characters)!
        .perSeg.get(0)!.splitBefore.length - spaces;
      const shrink = spaces * 1.5;
      const twips = Math.floor(20 * shrink * 12 / (shrink + spaces * 3 + opened * 12 / 64) + 1e-6);
      expect(keeps(text, twips / 20, { jc, styles: defaultLanguage(language) }), `${text} ${opened}`).toBe(true);
      expect(keeps(text, (twips + 1) / 20, { jc, styles: defaultLanguage(language) }), `${text} ${opened}`).toBe(false);
    }
  });

  it('does not depend on formatting seams', () => {
    for (const [text, kept, moved] of LINES) {
      const runs = [...`${text}午未申酉`].map((character, index) => run12(character, index % 2 ? '<w:color w:val="C00000"/>' : '')).join('');
      expect(keeps(text, kept, {}, runs), text).toBe(true);
      expect(keeps(text, moved, {}, runs), text).toBe(false);
    }
  });

  it('judges the last character of a run like any other', () => {
    // 寅 ends its run (bold, so that the runs stay apart). The gaps of 12 make
    // the line refuse it at 8pt, where its marks alone would keep it.
    const head = '甲、乙丙、丁戊、己庚辛壬癸甲乙丙丁戊己庚辛壬癸甲乙丙丁戊己庚辛12';
    for (const rest of ['卯辰巳午', '」卯辰巳午', '、卯辰巳午']) {
      for (const overPt of [5, 7.5, 8, 8.5, 9]) {
        // 12 is 12pt wide with a gap of 3pt on each side.
        const line = (runs: string) => firstLine(run12(head) + runs, naturalPt(`${head}子丑寅`) - 6 - overPt)
          .map((piece) => piece.text).join('');
        expect(line(run12('子丑寅', '<w:b/>') + run12(rest)), `${rest} ${overPt}`).toBe(line(run12(`子丑寅${rest}`)));
      }
    }
  });

  it('takes a number after an ideograph whole', () => {
    // 3 spaces give 4.5; without the number the line leaves 18 - C.
    const text = '甲乙丙 丁戊己庚 辛壬癸 子丑寅123';
    const off = { pPr: '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>' };
    const line = (overPt: number) => firstLine(run12(`${text}午未申酉`), naturalPt(text) - 18 - overPt, off).map((piece) => piece.text).join('');
    expect(line(4.5)).toBe(text);
    expect(line(4.75)).toBe('甲乙丙 丁戊己庚 辛壬癸 子丑寅');
  });

  // The same with automatic gaps in place of U+0020: 10.5pt MS Mincho, a gap
  // of 2.625pt on each side of a number.
  const run105 = (text: string) => run12(text).replace('w:sz w:val="24"', 'w:sz w:val="21"');
  const gapped = (text: string, overPt: number, after = '東西南北') => {
    const numbers = text.match(/\d+/gu)!;
    const sides = numbers.length * 2 - (/\d$/u.test(text) ? 1 : 0);
    const natural = [...text].reduce((sum, character) => sum + (character < '\u0080' ? 5.25 : 10.5), sides * 2.625);
    return firstLine(run105(text + after), natural - overPt).map((piece) => piece.text).join('').trimEnd() === text;
  };

  it.each([
    ['甲乙丙丁戊己庚辛壬癸12子丑寅卯辰巳午未申酉', 2.5, 3],
    ['甲乙丙丁戊己12庚辛壬癸子丑12寅卯辰巳午未申酉', 3, 3.5],
    ['甲乙丙丁戊己庚辛壬癸子丑寅卯辰巳午未申酉12戌亥天地玄黄宇宙洪荒日月盈昃辰宿列張寒来', 1.5, 2],
    ['甲乙丙丁戊己庚辛12壬癸子丑寅卯辰巳12午未申酉戌亥天地12玄黄宇宙洪荒日月12盈昃辰宿列張寒来', 2.5, 3],
    ['甲乙丙丁戊己12庚辛壬癸子丑、寅卯辰巳午未申酉', 5, 5.5],
    ['甲乙丙丁戊己庚辛12壬癸子丑寅卯辰巳、午未申酉戌亥天地12玄黄宇宙洪荒日月、盈昃辰宿列張寒来', 5, 5.5],
  ])('narrows the automatic gaps of %s as far as Word does', (text, kept, moved) => {
    expect(gapped(text, kept)).toBe(true);
    expect(gapped(text, moved)).toBe(false);
  });

  it('counts the gap to an ideograph that would start the next line', () => {
    const text = '甲乙丙丁戊己庚辛壬癸子丑寅12';
    expect(gapped(text, 2.5)).toBe(true);
    expect(gapped(text, 2.75)).toBe(false);
    expect(gapped(text, 1.25, ' 東西南北')).toBe(true);
    expect(gapped(text, 1.5, ' 東西南北')).toBe(false);
  });

  // Windows Word, 825 lines with East Asian and 192 with Latin text only: the
  // text after the tab stands on the stop, and it breaks and is narrowed as
  // after a head without gaps and spaces. 1 has a gap of 3pt on each side.
  it.each([
    ['第一条', ['第1条', '第 一 条', '第1条 '], '甲乙丙丁戊己庚辛壬癸子丑寅卯辰巳午未申酉戌亥'],
    ['第一条', ['第1条', '第 一 条', '第1条 '], '甲乙丙丁 戊己庚、辛壬癸 子丑寅12卯辰巳午未申酉戌亥'],
    ['第一条\t乙', ['第 1 条\t乙', '第一条\t1 乙'], '甲乙丙丁戊己庚辛壬癸子丑寅卯辰巳午未申酉戌亥'],
    ['Art1', ['A 1 b 2'], 'determination and representations of classifications'],
  ])('takes nothing from what stands before the last tab (%j, %j, %s)', (plain, heads, tail) => {
    const tab = '<w:r><w:tab/></w:r>';
    const pPr = '<w:tabs><w:tab w:val="left" w:pos="1200"/><w:tab w:val="left" w:pos="2000"/></w:tabs>';
    const stop = 72 + (plain.includes('\t') ? 100 : 60);
    for (let bandPt = 200; bandPt < 224; bandPt += 0.75) {
      const after = (head: string) => {
        const line = firstLine(head.split('\t').map((part) => run12(part) + tab).join('') + run12(tail), bandPt, { pPr });
        return line.slice(line.findIndex((piece) => piece.x >= stop - 6));
      };
      const expected = after(plain);
      expect(expected[0]!.x).toBeCloseTo(stop, 6);
      for (const head of heads) expect.soft(after(head), `${head} ${tail} ${bandPt}`).toEqual(expected);
    }
  }, 20_000);

  it('narrows no cell of an aligned tab that reaches past the right indent', () => {
    // The line ends at the text margin there, so a last line stays as it is.
    const text = '甲乙 丙丁戊己 庚辛壬癸子丑寅卯辰巳）';
    for (const alignment of ['right', 'center', 'decimal']) {
      for (const overPt of [1, 3, 9]) {
        const node = layout(paragraph(run12('一') + '<w:r><w:tab/></w:r>' + run12(text), {
          bandPt: 12 + naturalPt(text) - overPt, pPr: `<w:tabs><w:tab w:val="${alignment}" w:pos="1200"/></w:tabs>`,
        }), '', settings())[0]!.layers.body.find((item) => item.kind === 'paragraph');
        if (node?.kind !== 'paragraph') throw new Error('no paragraph');
        expect(node.lines).toHaveLength(1);
        const pieces = node.lines[0]!.placements.flatMap((piece) => piece.kind === 'text' ? [[piece.text, piece.origin.xPt]] : []);
        expect(pieces, `${alignment} ${overPt}`).toEqual([['一', 72], ['甲乙', 84], [' ', 108], ['丙丁戊己', 114], [' ', 162], ['庚辛壬癸子丑寅卯辰巳）', 168]]);
      }
    }
  });

  // Hanging or not, the overflow, and Word's x of 丙, of the second U+0020 and
  // of 己.
  it.each([
    [true, 3, [103.6, 139.6, 147.1]], // half of ）, the rest widens the spaces
    [true, 7.5, [100.5, 134.2, 138.6]], // the spaces, then 、
    [true, 16.5, [100.5, 132.7, 137.2]], // half of ）, the spaces, then 、
    [true, 18, [100.5, 132, 136.5]], // ） hangs
    [false, 3, [102, 138, 144]], // ） alone
    [false, 7.5, [101.3, 137.3, 142.6]], // half of ）, then the spaces
    [false, 16.5, [100.5, 132.7, 137.2]],
  ])('sets the parts of a narrowed line (overflowPunct %s, %d pt)', (hang, overPt, expected) => {
    const text = '甲乙 丙、戊 己、辛壬癸子丑寅卯辰巳）';
    const line = firstLine(run12(`${text}午未申酉`), naturalPt(text) - overPt, { pPr: hang ? '' : '<w:overflowPunct w:val="0"/>' });
    expect(line.map((piece) => piece.text)).toEqual(['甲乙', ' ', '丙、戊', ' ', '己、辛壬癸子丑寅卯辰巳）']);
    expected.forEach((x, order) => expect(Math.abs(line[order + 2]!.x - x)).toBeLessThan(0.25));
  });
});
