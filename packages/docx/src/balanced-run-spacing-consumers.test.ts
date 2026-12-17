import { readFile } from 'node:fs/promises';
import { beforeAll, describe, expect, it } from 'vitest';
import init, { DocxArchive } from './wasm/docx_parser.js';
import { storeZip } from './conformance/generate.js';
import { layoutDocument } from './document-layout.js';
import { createLayoutServices } from './layout-runtime.js';
import { normalizeInternalDocumentModel } from './parser-model.js';
import { makeRecordingCanvas } from './test-support/recording-canvas.test-support.js';
import type { TextPlacement } from './layout/types.js';
import type { DocxDocumentModel } from './types.js';

// WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH gives a double-width cluster its
// second run spacing as a per-cluster adjustment. These are the consumers
// that read the run's spacing: the condensed-advance floor, the automatic
// gap, on-demand punctuation capacity, paint grouping and AutoFit merging.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const O = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

beforeAll(async () => {
  await init({ module_or_path: await readFile(new URL('./wasm/docx_parser_bg.wasm', import.meta.url)) });
});

function parsed(body: string, options: { balanced?: boolean; settings?: string; sectPr?: string } = {}): DocxDocumentModel {
  const compat = `<w:compat>${options.balanced === false ? '' : '<w:balanceSingleByteDoubleByteWidth/>'}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>`;
  const files = new Map<string, string>([
    ['word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${O}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/>${options.sectPr ?? ''}</w:sectPr></w:body></w:document>`],
    ['word/settings.xml', `<w:settings xmlns:w="${W}">${options.settings ?? ''}${compat}</w:settings>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="settings" Type="${O}/settings" Target="settings.xml"/></Relationships>`],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${O}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`],
  ]);
  const archive = new DocxArchive(storeZip(new Map([...files].map(([name, xml]) => [name, new TextEncoder().encode(xml)]))));
  try { return normalizeInternalDocumentModel(JSON.parse(new TextDecoder().decode(archive.parse()))).document; }
  finally { archive.free(); }
}

function layout(doc: DocxDocumentModel, context: CanvasRenderingContext2D) {
  return layoutDocument(doc, createLayoutServices(doc, { measureContext: context }), { currentDateMs: 0 });
}

const recording = (options: Parameters<typeof makeRecordingCanvas>[0] = {}) =>
  makeRecordingCanvas(options).canvas.getContext('2d') as CanvasRenderingContext2D;

/** Text placements of the first page: text, x and advance. */
function placements(doc: DocxDocumentModel, context: CanvasRenderingContext2D): TextPlacement[] {
  return layout(doc, context).pages[0]!.layers.body.flatMap((node) => node.kind === 'paragraph'
    ? node.lines.flatMap((line) => line.placements.filter((placement): placement is TextPlacement => placement.kind === 'text'))
    : []);
}

const run = (text: string, rPr: string) => `<w:r><w:rPr><w:rFonts w:hint="eastAsia"/>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

describe('WORD_BALANCED_RUN_SPACING_DOUBLE_WIDTH consumers', () => {
  it('floors a doubled negative spacing at a zero advance', () => {
    // 10 pt ideographs at w:w 50 (5 pt), -6 pt spacing and a +6 pt grid
    // delta: the uniform pitch leaves 5 pt, the second spacing would take
    // each ideograph to -1 pt, so it floors at zero.
    const doc = parsed(`<w:p>${run('永永永', '<w:w w:val="50"/><w:spacing w:val="-120"/><w:sz w:val="20"/>')}</w:p>`,
      { sectPr: '<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="24576"/>' });
    const [placement] = placements(doc, recording());
    expect(placement!.advancePt).toBe(0);
  });

  it('keeps the automatic gap non-negative where the spacing floors the ideograph', () => {
    // A 10 pt ideograph and a 5 pt Latin letter both floor at zero under
    // -6 pt spacing; (10 - 2 x 6) / 4 would be a negative gap.
    const context = recording();
    const measureText = context.measureText.bind(context);
    context.measureText = (text: string) => {
      const metrics = measureText(text);
      const latin = [...text].filter((character) => character.charCodeAt(0) < 0x80).length;
      const width = metrics.width - latin * metrics.width / Math.max(1, [...text].length) / 2;
      return { ...metrics, width, actualBoundingBoxRight: width } as TextMetrics;
    };
    const doc = parsed(`<w:p>${run('永A', '<w:spacing w:val="-120"/><w:sz w:val="20"/>')}</w:p>`);
    const texts = placements(doc, context);
    expect(texts.every((placement) => placement.advancePt >= 0)).toBe(true);
    expect(texts.map((placement) => placement.text)).toEqual(['永', 'A']);
  });

  it('counts the doubled spacing of a mark in its on-demand capacity', () => {
    // Ten 10 pt cells with +2.5 pt after each (5 pt after each double-width
    // one) need 150 pt; the 148 pt band takes the 2 pt from 、, whose blank
    // capacity is half its 5 pt spacing.
    const doc = parsed(`<w:p><w:pPr><w:ind w:right="${(468 - 148) * 20}"/><w:jc w:val="both"/></w:pPr>${run('甲甲、甲甲甲甲甲甲甲', '<w:spacing w:val="50"/><w:sz w:val="20"/>')}</w:p>`,
      { settings: '<w:characterSpacingControl w:val="compressPunctuation"/>' });
    const context = recording({ fullStopInkRightPx: 5 });
    const [paragraph] = layout(doc, context).pages[0]!.layers.body.filter((node) => node.kind === 'paragraph');
    if (!paragraph || paragraph.kind !== 'paragraph') throw new Error('Expected a paragraph');
    expect(paragraph.lines[0]!.placements.filter((placement): placement is TextPlacement => placement.kind === 'text')
      .map((placement) => placement.text).join('')).toBe('甲甲、甲甲甲甲甲甲甲');
  });

  it('never paints the cluster after a kerned mark from the mark isolated advance', () => {
    // 。） kerns 5 pt; ） is drawn from its retained origin, and 次 must not
    // follow ）'s isolated advance in one fillText.
    const doc = parsed(`<w:p>${run('本文。）次', '<w:spacing w:val="20"/><w:sz w:val="20"/>')}${run('後', '<w:color w:val="FF0000"/><w:spacing w:val="20"/><w:sz w:val="20"/>')}</w:p>`);
    const ops = placements(doc, recording({ closingPunctuationPairKerningPx: 5 }))
      .flatMap((placement) => placement.paintOps.map((op) => op.text));
    expect(ops.some((text) => text.startsWith('）') && text.length > 1)).toBe(false);
  });


  it('never paints the cluster after a context-dependent unadjusted cluster from its isolated advance', () => {
    // ）｠ advance 15 pt together and 10 + 10 pt apart. ） takes a second
    // spacing, ｠ and ｶ do not: the unadjusted group begins with ｠, which is
    // drawn from its retained origin, and ｶ must not follow ｠'s isolated
    // advance in one fillText.
    const context = recording();
    const measureText = context.measureText.bind(context);
    context.measureText = (text: string) => {
      const metrics = measureText(text);
      const width = metrics.width - (text.match(/）｠/gu)?.length ?? 0) * metrics.width / Math.max(1, [...text].length) / 2;
      return { ...metrics, width, actualBoundingBoxRight: width } as TextMetrics;
    };
    const doc = parsed(`<w:p>${run('本文）｠ｶ', '<w:spacing w:val="20"/><w:sz w:val="20"/>')}${run('後', '<w:color w:val="FF0000"/><w:spacing w:val="20"/><w:sz w:val="20"/>')}</w:p>`);
    const ops = placements(doc, context).flatMap((placement) => placement.paintOps.map((op) => op.text));
    expect(ops.some((text) => text.startsWith('｠') && text.length > 1)).toBe(false);
  });

  it('places the split operations of right-to-left resolved text in visual order', () => {
    // （±） between two right-to-left runs resolves right-to-left. Its
    // brackets take a second spacing and ± does not, so it paints as three
    // operations; one fillText would have ordered them right to left.
    const hebrew = (text: string) => `<w:r><w:rPr><w:rtl/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>${text}</w:t></w:r>`;
    const doc = parsed(`<w:p>${hebrew('אברהם')}${run('（±）', '<w:spacing w:val="20"/><w:sz w:val="20"/>')}${hebrew('שלום')}</w:p>`);
    const middle = placements(doc, recording()).find((placement) => placement.text === '（±）');
    if (!middle) throw new Error('Expected the bracketed placement');
    const at = (text: string) => middle.paintOps.find((op) => op.text === text)!;
    expect(middle.paintOps.map((op) => op.text)).toEqual(['（', '±', '）']);
    expect(middle.paintOps.every((op) => op.direction === 'rtl')).toBe(true);
    expect(at('（').offset.xPt).toBeGreaterThan(at('±').offset.xPt);
    expect(at('±').offset.xPt).toBeGreaterThan(at('）').offset.xPt);
  });
});
