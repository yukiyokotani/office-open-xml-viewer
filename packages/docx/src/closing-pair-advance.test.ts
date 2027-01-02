import { compatProfile } from './test-support/compat-environment.test-support.js';
import { describe, expect, it, vi } from 'vitest';
// Counts the per-range w:eastAsia reads of eligibility (segments crossing
// language ranges only).
const rangeLanguageReads = vi.hoisted(() => ({ count: 0 }));
vi.mock('./line-breaker/language-parts.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./line-breaker/language-parts.js')>();
  return {
    ...original,
    segmentPunctuationRange: (...args: Parameters<typeof original.segmentPunctuationRange>) => {
      rangeLanguageReads.count += 1;
      return original.segmentPunctuationRange(...args);
    },
  };
});
import { createFontResolver } from './layout/font-service.js';
import { createTextLayoutService } from './layout/text.js';
import { createLayoutServices } from './layout-runtime.js';
import { createLayoutServicesRuntimeView } from './layout/runtime-state.js';
import { paragraphAcquisitionInput } from './parser-model.js';
import { acquireParagraphResult } from './layout/paragraph.js';
import type { ParagraphAcquisitionOptions } from './layout/paragraph-acquisition-options.js';
import { createParagraphAcquisitionCacheServicesView } from './layout/runtime-state.js';
import { layoutDocument } from './document-layout.js';
import { paintLayoutPage } from './paint/canvas-page.js';
import { buildSegments, segAdvanceWidth } from './line-layout.js';
import { measureParagraphIntrinsicWidths } from './layout/intrinsic-width.js';
import { DEFAULT_KINSOKU_RULES } from '@silurus/ooxml-core';
import type { ParagraphLayoutContext } from './layout-context.js';
import type { ParagraphPlacement } from './layout/types.js';
import type { DocParagraph, DocxDocumentModel, DocTable } from './types.js';
import { makeRecordingCanvas } from './test-support/recording-canvas.test-support.js';

type Variant = 'fixed' | 'proportional' | 'native-pair' | 'native-inexact' | 'native-opening' | 'missing-proof' | 'admitting' | 'opening-ink' | 'narrow-corner' | 'narrow-trimmed' | 'narrow-closer' | 'narrow-before';
function service(variant: Variant = 'fixed', measured?: string[], proofs?: string[]) {
  return createTextLayoutService({
    fonts: createFontResolver(['Pair Face', 'Following Face'].map(family => ({
      requestedFamily: family, resolvedFamily: `${family} Loaded`, source: 'local',
      resourceIdentity: `local:${family}`, weight: 400, style: 'normal',
    }))),
    measurer: {
      fingerprint: `closing-pair:${variant}`,
      // The pair face's named families draw every cluster (the closing-pair
      // proof, which a browser without Canvas `lang` also gives); `admitting`
      // also lets run languages reach Canvas.
      // A face no host has is never drawn by its name.
      ...(variant === 'missing-proof' ? {} : { namedFamilyDrawsCluster: (r: { fontRoute: { familyList: string } }) => {
        proofs?.push('draw'); return !r.fontRoute.familyList.includes('Unavailable Face');
      } }),
      ...(variant === 'admitting' ? { namedFamiliesDraw: () => true } : {}),
      measure(r) {
        measured?.push(r.text);
        let advancePt = [...r.text].reduce((sum, c) => sum + r.fontSizePt
          * (variant === 'proportional' && c === '。' ? 0.6 : 1), 0);
        // The corner brackets of the following face are half as wide.
        if ((variant === 'narrow-corner' || variant === 'narrow-trimmed') && r.fontRoute.familyList.includes('Following Face')) {
          advancePt -= (r.text.match(/[「」]/gu)?.length ?? 0) * r.fontSizePt / 2;
        }
        if (variant === 'narrow-closer') advancePt -= (r.text.match(/」/gu)?.length ?? 0) * r.fontSizePt / 2;
        // Something other than the closing of a pair narrows 。 after 甲.
        if (variant === 'narrow-before') advancePt -= (r.text.match(/甲。/gu)?.length ?? 0) * r.fontSizePt / 4;
        // The platform takes half an em between two of them even so.
        if (variant === 'narrow-trimmed') advancePt -= (r.text.match(/」「/gu)?.length ?? 0) * r.fontSizePt / 2;
        if (variant === 'native-opening') advancePt -= (r.text.match(/」「/gu)?.length ?? 0) * r.fontSizePt / 2;
        // Chromium measures a full-width cell of some sizes a little too wide.
        if (variant === 'native-inexact') advancePt += r.text.length * 0.00006;
        if (variant === 'native-pair' || variant === 'native-inexact') advancePt -= (r.text.match(/。」/gu)?.length ?? 0) * r.fontSizePt / 2;
        return { advancePt, ascentPt: r.fontSizePt * 0.8, descentPt: r.fontSizePt * 0.2,
          // (opening-ink: an opening mark measured alone fills the second half of its cell.)
          inkBounds: { ...(variant === 'opening-ink' && /^[「（]$/u.test(r.text)
            ? { xMinPt: advancePt / 2, xMaxPt: advancePt } : { xMinPt: 0, xMaxPt: advancePt / 2 }), ascentPt: r.fontSizePt * 0.8, descentPt: r.fontSizePt * 0.2 },
          horizontalInkBoundsAreTight: true };
      },
    },
  });
}
/** Source range of each cluster and its distance to the next one's origin. */
function cells(lines: readonly { readonly placements: readonly ParagraphPlacement[] }[]): number[][] {
  return lines.flatMap(({ placements }) => {
    const clusters = placements.flatMap((piece) => piece.kind !== 'text' ? [] : piece.clusters.map((cluster) =>
      ({ range: cluster.range, xPt: piece.origin.xPt + cluster.offset.xPt })));
    const last = placements.at(-1)!;
    const endPt = last.kind === 'text' ? last.origin.xPt + last.advancePt : 0;
    return clusters.map(({ range, xPt }, index) => [range.start, range.end, (clusters[index + 1]?.xPt ?? endPt) - xPt]);
  });
}
function run(text: string, extra: Record<string, unknown> = {}) {
  return { type: 'text', text, fontSize: 12, fontFamily: 'Pair Face', fontFamilyEastAsia: 'Pair Face',
    bold: false, italic: false, underline: false, strikethrough: false, kerning: 1, ...extra } as DocParagraph['runs'][number];
}
function paragraph(runs: DocParagraph['runs']): DocParagraph {
  return { alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs, defaultFontSize: 12, defaultFontFamily: 'Pair Face', widowControl: false, kinsoku: false } as DocParagraph;
}
function model(p: DocParagraph): DocxDocumentModel {
  return { body: [{ type: 'paragraph', ...p }], settings: { compatibilityMode: 15 },
    section: { pageWidth: 468, pageHeight: 600, marginLeft: 0, marginRight: 0, marginTop: 0, marginBottom: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false },
    headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null } } as DocxDocumentModel;
}
/** Whether any pair of the runs (one run of a string) closes. */
function closedSegments(variant: Variant, runs: string | DocParagraph['runs'], measured?: string[]): boolean {
  return buildSegments(typeof runs === 'string' ? [run(runs)] : runs, { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }),
    closingPairAdvanceAdmitted: true, layoutServices: { text: service(variant, measured) } as never })
    .some((seg) => 'text' in seg && (seg.autoSpaceBeforePt !== undefined || (seg.punctuationCompressions?.length ?? 0) > 0));
}
const intrinsicContext = {
  lineGrid: { active: false, pitchPt: null }, characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
  rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true }, physicalIndentLeftPt: 0, physicalIndentRightPt: 0,
  firstIndentPt: 0, lineSpacing: null, spaceBeforePt: 0, spaceAfterPt: 0, baseRtl: false, isJustified: false,
  stretchLastLine: false, tabStops: [], hasRuby: false, hasEastAsianText: true, kinsoku: DEFAULT_KINSOKU_RULES, defaultTabPt: 36,
} as ParagraphLayoutContext;

describe('first-owner closing-pair allocation', () => {
  it('shares acquisition advance through intrinsic width, a carried line and published paint', async () => {
    const p = paragraph([run('あ'.repeat(39) + 'り。」い')]);
    const doc = model(p); const { canvas, fills } = makeRecordingCanvas();
    const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service() });
    const layout = layoutDocument(doc, services);
    const published = layout.pages[0].layers.body.find(node => node.kind === 'paragraph');
    if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
    expect(published.lines.map(l => l.placements.filter(p => p.kind === 'text').map(p => p.text).join('')))
      .toEqual(['あ'.repeat(39), 'り。」い']);
    const tail = published.lines[1].placements.filter(p => p.kind === 'text');
    const clusters = tail.flatMap(p => p.clusters);
    expect(clusters.map(c => c.advancePt)).toEqual([12, 6, 12, 12]);
    expect(tail.flatMap(p => p.paintOps).map(op => op.text).join('')).toBe('り。」い');
    await paintLayoutPage(layout, 0, canvas, { scale: 1, dpr: 1 });
    const period = fills.find(f => f.text === '。'); const close = fills.find(f => f.text.startsWith('」'));
    expect(period).toBeDefined(); expect(close).toBeDefined();
    expect((close?.x ?? 0) - (period?.x ?? 0)).toBe(6);
    const widths = measureParagraphIntrinsicWidths(p, intrinsicContext, 10000,
      { context: canvas.getContext('2d') as CanvasRenderingContext2D, fontFamilyClasses: {} },
      { pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb', documentHasEastAsianText: true,
        compat: compatProfile({ compatibilityMode: 15 }), layoutServices: services });
    expect(widths.maxWidthPt).toBe(510);
  });


  it.each([['fixed', 100, 12], ['fixed', 40, 6], ['native-pair', 100, 12], ['native-pair', 40, 6], ['admitting', 40, 6], ['admitting', 100, 12]] as const)('defers the settled pair compression (%s face) in a mode-15 justified %spt band', (variant, band, periodPt) => {
    // WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND: a roomy line keeps 。 at
    // its cell; an admitted line takes at most what the pair retention left
    // (its ink spans half the cell), never that and the capacity again.
    const p = { ...paragraph([run('あ。」い', { kerning: undefined })]), alignment: 'justify' } as DocParagraph;
    const doc = model(p);
    doc.settings = { compatibilityMode: 15, characterSpacingControl: 'compressPunctuation' } as DocxDocumentModel['settings'];
    doc.section.pageWidth = band;
    const { canvas } = makeRecordingCanvas();
    const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service(variant) });
    const published = layoutDocument(doc, services).pages[0].layers.body.find(node => node.kind === 'paragraph');
    if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
    const clusters = published.lines[0].placements.filter(piece => piece.kind === 'text').flatMap(piece => piece.clusters);
    expect(clusters.map(c => c.advancePt)[1]).toBeGreaterThanOrEqual(periodPt - 1e-9);
    if (band === 100) expect(clusters.map(c => c.advancePt)[1]).toBe(12);
  });

  it('closes a pair in every story, through exact and reusable line cache hits', () => {
    const p = paragraph([run('。」')]), doc = model(p);
    const { canvas } = makeRecordingCanvas();
    const services = createParagraphAcquisitionCacheServicesView(createLayoutServicesRuntimeView(
      createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service() }));
    const source = { story: 'body', storyInstance: 'body', path: [0] } as const;
    const input = paragraphAcquisitionInput(p, source);
    const options: ParagraphAcquisitionOptions = {
      id: 'root', source, flowDomainId: 'body', ordinaryFlow: true, context: intrinsicContext,
      placement: { startYPt: 0, paragraphXPt: 0, availableWidthPt: 468, maximumYPt: 600, suppressSpaceBefore: true },
      measurer: { context: canvas.getContext('2d') as CanvasRenderingContext2D, fontFamilyClasses: {} },
      environment: { pageIndex: 0, totalPages: 1, pageWritingMode: 'horizontal-tb', documentHasEastAsianText: true,
        compat: compatProfile({ compatibilityMode: 15 }), layoutServices: services },
      exclusions: [], paragraphBorderEdges: { top: 'top', bottom: 'bottom' }, trailingExtentPt: 0,
    };
    const width = (o: ParagraphAcquisitionOptions) => acquireParagraphResult(input, o).layout.lines[0]!.placements
      .filter(piece => piece.kind === 'text').reduce((sum, piece) => sum + piece.advancePt, 0);
    expect(width(options)).toBe(18);
    expect(width({ ...options, id: 'nested', source: { story: 'header', storyInstance: 'header:1', path: [0] },
      placement: { ...options.placement, startYPt: 20 } })).toBe(18);
    expect(width({ ...options, id: 'rebase', placement: { ...options.placement, startYPt: 30 } })).toBe(18);
  });


  it('keeps full cells in Kashida alignments, not in Thai or left ones', () => {
    const source = 'あ。」い';
    const low = { ...paragraph([run(source)]), alignment: 'lowKashida' } as DocParagraph;
    const thai = { ...paragraph([run(source)]), alignment: 'thaiDistribute' } as DocParagraph;
    const left = paragraph([run(source)]);
    const doc = model(low);
    doc.body.push({ type: 'paragraph', ...thai }, { type: 'paragraph', ...left });
    doc.section.pageWidth = 48;
    const { canvas } = makeRecordingCanvas();
    const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service() });
    const published = layoutDocument(doc, services).pages.flatMap(page => page.layers.body)
      .filter(node => node.kind === 'paragraph');
    expect(published).toHaveLength(3);
    const advances = published.map(p => p.lines.flatMap(line => line.placements)
      .filter(piece => piece.kind === 'text').flatMap(piece => piece.clusters)
      .map(cluster => [cluster.range.start, cluster.range.end, cluster.advancePt]));
    expect(advances).toEqual([
      [[0, 1, 12], [1, 2, 12], [2, 3, 12], [3, 4, 12]],
      [[0, 1, 12], [1, 2, 6], [2, 3, 12], [3, 4, 12]],
      [[0, 1, 12], [1, 2, 6], [2, 3, 12], [3, 4, 12]],
    ]);
  });

  it('projects all seven measured closing boundaries and preserves an opening counter', () => {
    const source = 'あ。」い、」う」」え」。お」、か」「き）（く「」';
    const doc = model(paragraph([run(source)]));
    const { canvas } = makeRecordingCanvas();
    const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service() });
    const published = layoutDocument(doc, services).pages[0].layers.body.find(n => n.kind === 'paragraph');
    if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
    const clusters = cells(published.lines);
    // Each source-owned boundary is independent: losing a closing projection
    // cannot be hidden by accidentally projecting the opening at source22.
    const firstOwners = [1, 4, 7, 10, 13, 16, 19];
    expect(clusters)
      .toEqual(Array.from({ length: 24 }, (_, start) => [start, start + 1, firstOwners.includes(start) ? 6 : 12]));
  });

  it('projects closing, stop and comma pairs by class, not only the sampled seven (#2144)', () => {
    // w2144-pairs: Word sets the first of every closing bracket, full stop or
    // comma followed by another of them or an opening bracket at half a cell.
    const source = 'あ』」い）」う。）え」（お，「か';
    const doc = model(paragraph([run(source)]));
    const { canvas } = makeRecordingCanvas();
    const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service() });
    const published = layoutDocument(doc, services).pages[0].layers.body.find(n => n.kind === 'paragraph');
    if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
    const clusters = cells(published.lines);
    const firstOwners = [1, 4, 7, 10, 13];
    expect(clusters)
      .toEqual(Array.from({ length: 16 }, (_, start) => [start, start + 1, firstOwners.includes(start) ? 6 : 12]));
  });

  it('preserves identical-format source ownership across a split pair', () => {
    const doc = model(paragraph([run('あ。'), run('」い')]));
    const { canvas } = makeRecordingCanvas();
    const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service() });
    const published = layoutDocument(doc, services).pages[0].layers.body.find(n => n.kind === 'paragraph');
    if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
    const pieces = published.lines.flatMap(l => l.placements).filter(p => p.kind === 'text');
    expect(pieces.map(p => p.text).join('')).toBe('あ。」い');
    expect(pieces.reduce((sum, p) => sum + p.advancePt, 0)).toBe(42);
    expect(pieces.flatMap(p => p.clusters).map(c => [c.range.start, c.range.end, c.advancePt]))
      .toEqual([[0, 1, 12], [1, 2, 6], [2, 3, 12], [3, 4, 12]]);
    expect(pieces.flatMap(p => p.sourceRuns ?? []).map(r => [r.sourceRunIndex, r.range.start, r.range.end]))
      .toEqual([[0, 0, 2], [1, 2, 4]]);
  });

  it('probes a pair in the language state of the range holding it, across a language seam', () => {
    const clusters = (runs: DocParagraph['runs']) => {
      const doc = model(paragraph(runs));
      const { canvas } = makeRecordingCanvas();
      const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }),
        { text: service('admitting') });
      const published = layoutDocument(doc, services).pages[0].layers.body.find(n => n.kind === 'paragraph');
      if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
      return published.lines.flatMap(l => l.placements).filter(p => p.kind === 'text')
        .flatMap(p => p.clusters).map(c => [c.range.start, c.range.end, c.advancePt]);
    };
    const expected = [[0, 1, 12], [1, 2, 6], [2, 3, 12], [3, 4, 12]];
    rangeLanguageReads.count = 0;
    expect(clusters([run('あ。」い')])).toEqual(expected);
    // Untagged eligibility reads the segment's one w:eastAsia directly.
    expect(rangeLanguageReads.count).toBe(0);
    // The same regional value on both sides; only the applied Canvas
    // language differs (an automatic w:eastAsia shapes untagged). The
    // advances are equal, so the pair is projected as without the seam.
    expect(clusters([run('あ', { langEastAsia: 'ja-jp' }),
      run('。」い', { langEastAsia: 'ja-jp', langEastAsiaAutomatic: true })])).toEqual(expected);
    expect(rangeLanguageReads.count).toBeGreaterThan(0);
    // The seam between the marks: the pair and follower probes stand in for
    // the first mark and take its language state (first owner); the
    // contextual advance is still checked against the actual first mark.
    expect(clusters([run('あ。', { langEastAsia: 'ja-jp' }),
      run('」い', { langEastAsia: 'ja-jp', langEastAsiaAutomatic: true })])).toEqual(expected);
    expect(clusters([run('あ。', { langEastAsia: 'ja-jp', langEastAsiaAutomatic: true }),
      run('」い', { langEastAsia: 'ja-jp' })])).toEqual(expected);
  });

  it('takes closing-pair eligibility from the first mark\'s own language range', () => {
    const clusters = (runs: DocParagraph['runs']) => {
      const doc = model(paragraph(runs));
      const { canvas } = makeRecordingCanvas();
      const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }),
        { text: service('admitting') });
      const published = layoutDocument(doc, services).pages[0].layers.body.find(n => n.kind === 'paragraph');
      if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
      return published.lines.flatMap(l => l.placements).filter(p => p.kind === 'text')
        .flatMap(p => p.clusters).map(c => [c.range.start, c.range.end, c.advancePt]);
    };
    // ja-jp first mark, en-us follower: the first mark owns the pair.
    expect(clusters([run('あ。', { langEastAsia: 'ja-jp' }), run('」い', { langEastAsia: 'en-us' })]))
      .toEqual([[0, 1, 12], [1, 2, 6], [2, 3, 12], [3, 4, 12]]);
    // Reversed: an en-us first mark is not eligible (control).
    expect(clusters([run('あ。', { langEastAsia: 'en-us' }), run('」い', { langEastAsia: 'ja-jp' })]))
      .toEqual([[0, 1, 12], [1, 2, 12], [2, 3, 12], [3, 4, 12]]);
  });

  it('counts the closed pair in the width of an AutoFit cell', () => {
    const p = paragraph([run('。」')]);
    const borders = { top: null, right: null, bottom: null, left: null, insideH: null, insideV: null };
    const table = { type: 'table', layout: 'autofit', colWidths: [1], widthPt: 1, borders, jc: 'left',
      cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
      rows: [{ rowHeight: null, rowHeightRule: 'auto', isHeader: false,
        cells: [{ content: [{ type: 'paragraph', ...p }], colSpan: 1, vMerge: null, borders,
          background: null, vAlign: 'top', widthPt: null, widthPct: null,
          marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0 }] }] } as unknown as DocTable & { type: 'table' };
    const doc = { ...model(p), body: [table] };
    const { canvas } = makeRecordingCanvas();
    const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service() });
    const published = layoutDocument(doc, services).pages[0].layers.body.find(n => n.kind === 'table');
    if (!published || published.kind !== 'table') throw Error('Missing table');
    expect(published.columnWidthsPt).toEqual([18]);
  });

  it('closes a pair across a field', () => {
    const text = service();
    const field = { ...run('unused'), type: 'field', fieldType: 'other', instruction: 'UNKNOWN', fallbackText: '」' } as DocParagraph['runs'][number];
    const segments = buildSegments([run('。'), field], { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }),
      closingPairAdvanceAdmitted: true, layoutServices: { text } as never });
    expect(segments.map(s => 'text' in s ? s.text : '').join('')).toBe('。」');
    expect(segments.reduce((sum, seg) => sum + ('text' in seg ? segAdvanceWidth(seg,
      text.shape({ ...seg.textShapeRequest!, measure: true, clusterGeometry: false }).advancePt, undefined, 1) : 0), 0)).toBe(18);
  });

  it('closes a pair whatever characterSpacingControl says, and only where both marks are kerned', () => {
    const text = service();
    const width = (env: Record<string, unknown>, runs = [run('。」')]) => buildSegments(runs, { pageIndex: 0, totalPages: 1,
      compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true,
      characterSpacingKeepsPunctuationCells: true, layoutServices: { text } as never, ...env })
      .reduce((sum, seg) => sum + ('text' in seg ? segAdvanceWidth(seg,
        text.shape({ ...seg.textShapeRequest!, measure: true, clusterGeometry: false }).advancePt, undefined, 1) : 0), 0);
    for (const characterSpacingControl of [undefined, 'doNotCompress', 'compressPunctuation', 'compressPunctuationAndJapaneseKana']) {
      expect(width({ characterSpacingControl })).toBe(18);
    }
    expect(width({}, [run('。」', { kerning: undefined })])).toBe(24);
    expect(width({}, [run('。」', { kerning: 12.5 })])).toBe(24);
    expect(width({}, [run('。', { kerning: undefined }), run('」')])).toBe(24);
    expect(width({}, [run('。'), run('」', { kerning: undefined })])).toBe(24);
    expect(width({}, [run('。'), run('」', { bold: true })])).toBe(18);
    // Half of the cell with its spacing: 2 x 13 pt less 6.5 pt.
    expect(width({}, [run('。」', { charSpacing: 1 })])).toBe(19.5);
  });

  it('divides a segment where the platform closes a pair that Word keeps apart', () => {
    // Canvas closes 。」 of a face with the halt or chws features by itself.
    const text = service('native-pair');
    const build = (runs: DocParagraph['runs'], extra: Record<string, unknown> = {}) => buildSegments(runs, { pageIndex: 0, totalPages: 1,
      compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true, layoutServices: { text } as never, ...extra })
      .map((seg) => 'text' in seg ? { text: seg.text, width: segAdvanceWidth(seg,
        text.shape({ ...seg.textShapeRequest!, measure: true, clusterGeometry: false }).advancePt, undefined, 1) } : seg);
    expect(build([run('甲。」乙。」', { kerning: undefined })])).toEqual([
      { text: '甲。', width: 24 }, { text: '」乙。', width: 36 }, { text: '」', width: 12 }]);
    expect(build([run('甲。」乙', { langEastAsia: 'zh-TW' })])).toEqual([{ text: '甲。', width: 24 }, { text: '」乙', width: 24 }]);
    // Kerned, the platform's own closing stands and is not repeated.
    expect(build([run('甲。」乙')])).toEqual([{ text: '甲。」乙', width: 42 }]);
    // Half of a 13 pt cell, not the 6 pt the platform gives.
    expect(build([run('甲。」乙', { charSpacing: 1 })])).toEqual([{ text: '甲。', width: 19.5 }, { text: '」乙', width: 26 }]);
    // The mark after a pair the platform closed still pairs with a mark of another face.
    const seams = buildSegments([run('甲。」'), run('「乙', { fontFamily: 'Following Face', fontFamilyEastAsia: 'Following Face' })],
      { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true, layoutServices: { text } as never });
    expect(seams.map((seg) => 'text' in seg ? [seg.text, seg.autoSpaceBeforePt] : [])).toEqual([['甲。」', undefined], ['「乙', -6]]);
  });

  it('closes no pair of a face whose corner bracket is narrower than the ideographic cell', () => {
    const text = service('narrow-corner');
    const closed = (...runs: DocParagraph['runs']) => buildSegments(runs, { pageIndex: 0, totalPages: 1,
      compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true, layoutServices: { text } as never })
      .some((seg) => 'text' in seg && (seg.autoSpaceBeforePt !== undefined || (seg.punctuationCompressions?.length ?? 0) > 0));
    const narrow = { fontFamily: 'Following Face', fontFamilyEastAsia: 'Following Face' };
    // Pairs of two full cells, and of a full and a narrow one.
    for (const pair of ['）（', '．（', '．「']) {
      expect(closed(run(`甲${pair}乙`)), pair).toBe(true);
      expect(closed(run(`甲${pair}乙`, narrow)), pair).toBe(false);
      // Both faces of a pair have to close pairs.
      expect(closed(run(`甲${pair[0]}`, narrow), run(`${pair[1]}乙`)), pair).toBe(false);
      expect(closed(run(`甲${pair[0]}`), run(`${pair[1]}乙`, narrow)), pair).toBe(false);
      expect(closed(run(`甲${pair[0]}`), run(`${pair[1]}乙`, { bold: true })), pair).toBe(true);
    }
  });

  it('leaves a pair the platform has closed in one piece where its cells measure inexactly (docx-152)', () => {
    expect(closedSegments('native-inexact', 'あ。」い')).toBe(false);
  });

  it('judges a face by its 「, not its 」', () => {
    expect(closedSegments('narrow-closer', '甲）（乙')).toBe(true);
  });

  it('leaves a mark alone whose width in the text neither its cell nor the marks beside it explain', () => {
    expect(closedSegments('narrow-before', '乙。」乙')).toBe(true);
    expect(closedSegments('narrow-before', '甲。」乙')).toBe(false);
  });

  it('charges the corner bracket of a face once for a segment, not for every pair', () => {
    // 236 of these pairs exhaust the work quota when each is charged for it.
    expect(closedSegments('fixed', '。」'.repeat(280))).toBe(true);
  });

  it('charges a segment with one pair for no more than that pair', () => {
    // 391 of these runs exhaust the work quota when each is also charged for a following face.
    expect(closedSegments('fixed', Array.from({ length: 440 }, (_, i) => run('甲。」乙', { bold: i % 2 === 1 })))).toBe(true);
  });

  it.each([1, undefined])('keeps narrow brackets apart where the platform trims them (kerning %s)', (kerning) => {
    const text = service('narrow-trimmed');
    const segments = buildSegments([run('甲」「乙', { fontFamily: 'Following Face', fontFamilyEastAsia: 'Following Face', kerning })],
      { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true, layoutServices: { text } as never });
    expect(segments.map((seg) => 'text' in seg ? [seg.text, seg.autoSpaceBeforePt] : [])).toEqual([['甲」', undefined], ['「乙', 0]]);
  });

  it('keeps the closed half at a line end only below mode 15, and only after a closing mark or stop', () => {
    // The first line of ああ<pair>ああ in a band of `bandPt`; three cells need 36pt.
    const firstLine = (pair: string, bandPt: number, compatibilityMode: number | undefined, variant: Variant = 'fixed') => {
      const base = model({ ...paragraph([run(`ああ${pair}ああ`)]), kinsoku: true } as DocParagraph);
      const doc = { ...base, settings: { compatibilityMode }, section: { ...base.section, pageWidth: bandPt } } as DocxDocumentModel;
      const { canvas } = makeRecordingCanvas();
      const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service(variant) });
      const published = layoutDocument(doc, services).pages[0].layers.body.find(n => n.kind === 'paragraph');
      if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
      expect(published.lines.flatMap(line => line.placements).map(piece => piece.kind === 'text' ? piece.text : '').join('')).toBe(`ああ${pair}ああ`);
      return cells([published.lines[0]!]).map(([,, width]) => width).join(' ');
    };
    for (const pair of ['」「', '、（', '・「']) {
      expect([firstLine(pair, 36, 15), firstLine(pair, 54, 15), firstLine(pair, 48, 15)], pair)
        .toEqual(['12 12 12', '12 12 6 12 12', '12 12 12']);
    }
    // The first mark closes with a line end after it as well.
    for (const mode of [14, 12, undefined]) {
      expect([firstLine('」「', 30, mode), firstLine('、（', 30, mode), firstLine('・「', 36, mode)], `${mode}`)
        .toEqual(['12 12 6', '12 12 6', '12 12 12']);
      expect([firstLine('」「', 54, mode), firstLine('・「', 54, mode)], `${mode}`).toEqual(['12 12 6 12 12', '12 12 6 12 12']);
    }
    // The platform's own closing gives the same lines.
    for (const [bandPt, mode] of [[36, 15], [54, 15], [30, 14], [54, 14]] as const) {
      expect(firstLine('」「', bandPt, mode, 'native-opening'), `${bandPt} ${mode}`).toBe(firstLine('」「', bandPt, mode));
    }
  });

  it('takes the half from the cell whose blank lies between the marks', () => {
    // 18 pt and 9 pt marks on either side of a run boundary: half of the first
    // cell after a closing mark or stop, of the second after an opening or
    // middle mark; the run spacing of that mark counts.
    const widths = (pair: string, first: number, second: number, compatibilityMode: number, spacing: readonly [number, number] = [0, 0]) => {
      const base = model(paragraph([run(`あ${pair[0]}`, { fontSize: first, charSpacing: spacing[0] }),
        run(`${pair[1]}あ`, { fontSize: second, charSpacing: spacing[1] })]));
      const doc = { ...base, settings: { compatibilityMode } } as DocxDocumentModel;
      const services = createLayoutServicesRuntimeView(createLayoutServices(doc,
        { measureContext: makeRecordingCanvas().canvas.getContext('2d') }), { text: service() });
      const published = layoutDocument(doc, services).pages[0].layers.body.find(node => node.kind === 'paragraph');
      if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
      return cells(published.lines)[1]![2];
    };
    for (const mode of [15, 14]) {
      for (const pair of ['」「', '、「', '。」', '」・']) {
        expect([widths(pair, 18, 9, mode), widths(pair, 9, 18, mode)], `${pair} ${mode}`).toEqual([9, 4.5]);
        expect([widths(pair, 12, 12, mode, [1, 0]), widths(pair, 12, 12, mode, [0, 1])], `${pair} ${mode}`).toEqual([6.5, 6]);
      }
      for (const pair of ['（（', '・「', '：（']) {
        expect([widths(pair, 18, 9, mode), widths(pair, 9, 18, mode)], `${pair} ${mode}`).toEqual([13.5, 0]);
        expect([widths(pair, 12, 12, mode, [1, 0]), widths(pair, 12, 12, mode, [0, 1])], `${pair} ${mode}`).toEqual([7, 5.5]);
      }
    }
  });

  it('closes a pair of unequal sizes and compresses the line at many widths', () => {
    // The second mark alone in its segment, between text of another size.
    for (const [first, second] of [[24, 9], [9, 24]] as const) {
      for (const pair of ['、「', '（「']) {
        for (const compatibilityMode of [15, 14]) {
          const plain = { kerning: undefined, fontSize: first };
          const texts = [`甲乙丙、丁${pair[0]}`, pair[1]!, '戊」己', '庚、辛壬癸。子丑'];
          const p = { ...paragraph([run(texts[0]!, { fontSize: first }), run(texts[1]!, { fontSize: second }),
            run(texts[2]!, { ...plain, fontSize: second }), run(texts[3]!, plain)]), alignment: 'justify', kinsoku: true } as DocParagraph;
          for (let bandPt = 2 * Math.max(first, second); bandPt < 9 * first + 4 * second; bandPt += 11.25) {
            const base = model(p);
            const doc = { ...base, settings: { compatibilityMode, characterSpacingControl: 'compressPunctuation' },
              section: { ...base.section, pageWidth: bandPt } } as DocxDocumentModel;
            const services = createLayoutServicesRuntimeView(createLayoutServices(doc,
              { measureContext: makeRecordingCanvas().canvas.getContext('2d') }), { text: service('opening-ink') });
            const at = `${pair} ${first} ${second} mode ${compatibilityMode} ${bandPt}pt`;
            const lines = layoutDocument(doc, services).pages.flatMap((page) => page.layers.body)
              .flatMap((node) => node.kind === 'paragraph' ? node.lines : []);
            expect(lines.flatMap((line) => line.placements).map((piece) => piece.kind === 'text' ? piece.text : '').join(''), at)
              .toBe(texts.join(''));
            // A mark moves back by the blank before its ink at most.
            for (const line of lines) for (const [,, width] of cells([line])) expect(width, at).toBeGreaterThan(-second / 2);
          }
        }
      }
    }
  });

  it('paints a spaced pair closed also where the platform closes it by itself', async () => {
    // 12pt cells with 1pt of spacing: the second mark starts one and a half cells in.
    for (const variant of ['fixed', 'native-pair'] as const) {
      const doc = model(paragraph([{ ...run('あ。」あ'), charSpacing: 1 } as DocParagraph['runs'][number]]));
      const { canvas, fills } = makeRecordingCanvas();
      const services = createLayoutServicesRuntimeView(createLayoutServices(doc, { measureContext: canvas.getContext('2d') }), { text: service(variant) });
      await paintLayoutPage(layoutDocument(doc, services), 0, canvas, { scale: 1, dpr: 1 });
      expect(fills.find(f => f.text.startsWith('」'))?.x, variant).toBe(19.5);
    }
  });

  it('closes what the platform closes alike in one run and across a format boundary, also in a face no name proves', () => {
    const width = (variant: Variant, first: string, second: string, extra: object, boundary: object) => {
      const face = { fontFamilyEastAsia: 'Unavailable Face', ...extra };
      const doc = model(paragraph(Object.keys(boundary).length > 0
        ? [run(`甲${first}`, face), run(`${second}乙`, { ...face, ...boundary })] : [run(`甲${first}${second}乙`, face)]));
      const services = createLayoutServicesRuntimeView(createLayoutServices(doc,
        { measureContext: makeRecordingCanvas().canvas.getContext('2d') }), { text: service(variant) });
      const published = layoutDocument(doc, services).pages[0].layers.body.find(node => node.kind === 'paragraph');
      if (!published || published.kind !== 'paragraph') throw Error('Missing paragraph');
      return cells(published.lines).reduce((sum, cell) => sum + cell[2]!, 0);
    };
    for (const boundary of [{}, { color: 'FF0000' }, { bold: true }]) {
      expect(width('native-opening', '」', '「', { charSpacing: 2 }, boundary)).toBe(49);
      expect(width('native-opening', '」', '「', {}, boundary)).toBe(42);
      expect(width('native-pair', '。', '」', {}, boundary)).toBe(42);
      // Nothing closes the pair of a face that neither name nor platform proves.
      expect(width('fixed', '」', '「', {}, boundary)).toBe(48);
    }
  });

  it('looks at each mark that can lend room once, however many pairs close', () => {
    let visits = 0;
    const filter = Array.prototype.filter;
    const spy = vi.spyOn(Array.prototype, 'filter').mockImplementation(function (this: unknown[], ...args: Parameters<typeof filter>) {
      if ((this[0] as { adjustmentPt?: number } | undefined)?.adjustmentPt !== undefined) visits += this.length;
      return filter.apply(this, args);
    });
    try {
      const perPair = [40, 160].map((pairs) => {
        visits = 0;
        const segments = buildSegments([run('文章です。」'.repeat(pairs))], { pageIndex: 0, totalPages: 1,
          compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true,
          characterSpacingControl: 'compressPunctuation', punctuationCompressionOnDemand: 'gaps',
          layoutServices: { text: service() } as never });
        // 。 has given its half to the pair; only 」 can still lend.
        const ends = segments.flatMap((segment) => 'text' in segment
          ? segment.punctuationCompressionCapacities?.map((entry) => segment.text[entry.end - 1]) ?? [] : []);
        expect(ends).toEqual(Array(pairs).fill('」'));
        return visits / pairs;
      });
      expect(perPair[0]).toBeGreaterThan(0);
      expect(perPair[1]).toBe(perPair[0]);
    } finally {
      spy.mockRestore();
    }
  });

  it('keeps the seam of a mark pair in the least and natural width', () => {
    const text = service();
    const width = (runs: DocParagraph['runs']) => measureParagraphIntrinsicWidths(paragraph(runs), intrinsicContext, 500,
      { context: makeRecordingCanvas().canvas.getContext('2d')!, fontFamilyClasses: {} },
      { pageIndex: 0, totalPages: 1, documentHasEastAsianText: true, pageWritingMode: 'horizontal-tb', compat: compatProfile({ compatibilityMode: 15 }),
        closingPairAdvanceAdmitted: true, layoutServices: { text } as never }).maxWidthPt;
    expect(width([run('あ」「あ')])).toBe(42);
    expect(width([run('あ」'), run('「あ')])).toBe(42);
    expect(width([run('あ」「あ', { kerning: undefined })])).toBe(48);
  });

  it('closes the measured pairs of each language only', () => {
    const text = service('admitting');
    const closes = (pair: string, first: string, second = first) => buildSegments(
      [run(pair[0]!, { langEastAsia: first, fontHint: 'eastAsia' }), run(pair[1]!, { langEastAsia: second, fontHint: 'eastAsia' })], { pageIndex: 0, totalPages: 1,
        compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true, layoutServices: { text } as never })
      .some((seg) => 'text' in seg && (seg.punctuationCompressions !== undefined || (seg.autoSpaceBeforePt ?? 0) < 0));
    const tight = (pairs: string, first: string, second?: string) => pairs.split(' ').filter((pair) => closes(pair, first, second)).join(' ');
    const all = '。」 、」 」、 」「 ）（ 「「 （「 ・「 」・ ：「 」： ；「 〉《 ”「 ．」 ，「 、・ “「 「“ 」” ”、 ”。 、“ ’」 ”“ 〔『 ］［ ｝｛ 』、 、、 。。 、。 。、 ．． ，， ・（ 」；';
    expect(tight(all, 'ja-JP')).toBe(all);
    expect(tight('「」 「、 ・・ ・」 「・ ・、 ：」 「： ：、 ；」 ：： ：・ 「； （・ 〗〖 〙〘 ？「 ！「 ？」 」！ …。 」… 」― ―「 」～ 々「 ー「 」ー 「　 　「 ／「 ＝「 」％ 〝「 」〟', 'ja-JP')).toBe('');
    const base = '。」 、」 」、 」「 ）（';
    expect(tight(base, 'zh-CN')).toBe(base);
    expect(tight(base, 'zh-TW')).toBe('」、 」「 ）（');
    expect(tight(base, 'zh-HK')).toBe('」、 」「 ）（');
    for (const lang of ['zh-CN', 'zh-TW', 'zh-HK']) expect(tight('、「 ，「 ：「 （（', lang), lang).toBe('、「 ，「 ：「 （（');
    expect(tight(base, 'en-US')).toBe('」「 ）（');
    expect(tight(base, 'fr-FR')).toBe('」「 ）（');
    expect(tight(base, 'ko-KR')).toBe('');
    // Each mark counts in the language of its own run.
    expect(tight(base, 'ja-JP', 'en-US')).toBe('。」 、」 」「 ）（');
    expect(tight(base, 'en-US', 'ja-JP')).toBe('」、 」「 ）（');
  });

  it('preflights huge unselected font metadata before new native or proof work', () => {
    const measured: string[] = [], proofs: string[] = [], text = service('fixed', measured, proofs);
    const segments = buildSegments([run('。」', { fontSlots: { direct: { ascii: 'unused'.repeat(200000), eastAsia: 'Pair Face' }, theme: {}, themePresent: {} } })],
      { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true, layoutServices: { text } as never });
    expect(measured).toEqual([]); expect(proofs).toEqual([]);
    expect(segments.reduce((sum, seg) => sum + ('text' in seg ? segAdvanceWidth(seg, seg.text.length * 12, undefined, 1) : 0), 0)).toBe(24);
  });


  it('does not spend optional native work on an unavailable selected route', () => {
    const measured: string[] = [], proofs: string[] = [], text = service('fixed', measured, proofs);
    const segments = buildSegments([run('。」', { fontFamilyEastAsia: 'Unavailable Face' })],
      { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true, layoutServices: { text } as never });
    // Only the drawing proof of the planned route runs.
    expect(measured).toEqual([]); expect(proofs).toEqual(['draw']);
    expect(segments.reduce((sum, seg) => sum + ('text' in seg ? segAdvanceWidth(seg, seg.text.length * 12, undefined, 1) : 0), 0)).toBe(24);
  });

  it('uses the first owner across a size and family seam, preserving source text', () => {
    const text = service();
    const segments = buildSegments([run('あ。', { fontSize: 20 }), run('」い', { fontSize: 8, fontFamily: 'Following Face', fontFamilyEastAsia: 'Following Face' })],
      { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true, layoutServices: { text } as never });
    const ctx = makeRecordingCanvas().canvas.getContext('2d') as CanvasRenderingContext2D;
    expect(segments.map(s => 'text' in s ? s.text : '').join('')).toBe('あ。」い');
    expect(segments.reduce((sum, s) => sum + ('text' in s ? segAdvanceWidth(s, text.shape({ ...s.textShapeRequest!, measure: true, clusterGeometry: false }).advancePt, undefined, 1) : 0), 0)).toBe(46);
  });


  it('declines a dense over-budget acquisition atomically before optional native work', () => {
    const measured: string[] = [];
    const text = service('fixed', measured);
    const source = '。」'.repeat(4096);
    const segments = buildSegments([run(source)], { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }),
      closingPairAdvanceAdmitted: true, layoutServices: { text } as never });
    expect(measured).toEqual([]);
    expect(segments.reduce((sum, s) => sum + ('text' in s
      ? segAdvanceWidth(s, s.text.length * 12, undefined, 1) : 0), 0)).toBe(source.length * 12);
  });

  it('bounds the direct contextual batch endpoint work independently of pair proof metadata', () => {
    const measured: string[] = [], text = service('fixed', measured);
    const request = { text: '。」'.repeat(4096), fontSizePt: 12, fonts: { eastAsia: 'Pair Face' } };
    const result = text.acquireContextualAdvances?.([{ request, additionalWorkUtf16: 0,
      ranges: Array.from({ length: 4096 }, (_, i) => ({ start: 2 * i, end: 2 * i + 1 })) }]);
    expect(result).toBeUndefined();
    expect(measured).toEqual([]);
  });

  it('retains exact full-shape contextual rounding after another selected span', () => {
    const text = createTextLayoutService({ fonts: createFontResolver([]), measurer: {
      fingerprint: 'multispan-rounding', measure(r) {
        return { advancePt: r.text === 'X' ? 1e16 : r.text.length * 1.5, ascentPt: 1, descentPt: 0 };
      },
    } });
    const request = { text: 'X。」', fontSizePt: 12, fonts: { ascii: 'Latin', eastAsia: 'CJK' } };
    const full = text.shape({ ...request, measure: true, clusterGeometry: true });
    const sparse = text.acquireContextualAdvances?.([{ request, ranges: [{ start: 1, end: 2 }] }]);
    expect(full.spans).toHaveLength(2);
    expect(sparse?.[0].clusters).toEqual(full.clusters?.filter(c => c.range.start === 1));
    expect(sparse?.[0].clusters[0].advancePt).toBe(2);
  });

  it.each(['english', 'proportional', 'native-pair', 'missing-proof', 'prior-CSC', 'tab', 'unknown-service'] as const)('preserves the independent %s refusal', kind => {
    const text = service(kind === 'proportional' || kind === 'native-pair' || kind === 'missing-proof' ? kind : 'fixed');
    const runs = [run(kind === 'tab' ? '。\t」' : '。」', kind === 'english' ? { langEastAsia: 'en-US' } : {})];
    const env = { pageIndex: 0, totalPages: 1, compat: compatProfile({ compatibilityMode: 15 }), closingPairAdvanceAdmitted: true,
      ...(kind === 'prior-CSC' ? { characterSpacingControl: 'compressPunctuation' } : {}), layoutServices: { text: kind === 'unknown-service' ? { ...text, acquireContextualAdvances: undefined } : text } as never };
    const withPair = buildSegments(runs, env);
    const withoutPair = buildSegments(runs, { ...env, closingPairAdvanceAdmitted: false });
    const ctx = makeRecordingCanvas().canvas.getContext('2d') as CanvasRenderingContext2D;
    expect(withPair.map(s => 'text' in s ? segAdvanceWidth(s, text.shape({ ...s.textShapeRequest!, measure: true, clusterGeometry: false }).advancePt, undefined, 1) : 0))
      .toEqual(withoutPair.map(s => 'text' in s ? segAdvanceWidth(s, text.shape({ ...s.textShapeRequest!, measure: true, clusterGeometry: false }).advancePt, undefined, 1) : 0));
  });
});
