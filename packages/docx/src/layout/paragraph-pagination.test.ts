import { describe, expect, it } from 'vitest';
import { wordGridLeadingWrapExclusionOverlaps, wordGridLineAdmissionExtentPt } from './body-pagination-compatibility.js';
import { selectParagraphFragment } from './paragraph-pagination.js';
import type { LineLayout, ParagraphLayout } from './types.js';

const splittable = (lineEndBoundaries: readonly { segIndex: number; charOffset: number }[]) => ({
  kind: 'splittable' as const,
  lineEndBoundaries,
});

const paragraph = (): ParagraphLayout => ({
  kind: 'paragraph', id: 'p', source: { story: 'body', storyInstance: 'body', path: [0] },
  flowDomainId: 'body', ordinaryFlow: true,
  flowBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 30 },
  inkBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 30 }, advancePt: 30,
  spacing: { beforePt: 0, afterPt: 0 }, contextualSpacing: false,
  lines: Array.from({ length: 3 }, (_, index) => ({
    range: { start: index, end: index + 1 },
    bounds: { xPt: 0, yPt: index * 10, widthPt: 100, heightPt: 10 },
    baselinePt: index * 10 + 8, advancePt: 10,
    placements: [{
      kind: 'text', text: 'A', range: { start: index, end: index + 1 },
      origin: { xPt: 0, yPt: index * 10 + 8 },
      bounds: { xPt: 0, yPt: index * 10, widthPt: 5, heightPt: 10 },
      advancePt: 5, clusters: [], paintOps: [],
      color: { kind: 'default' },
      fontRoute: { familyList: 'serif', scope: 'native', fingerprint: 'serif' },
      fontSizePt: 10, fontWeight: 400, fontStyle: 'normal',
      direction: 'ltr', writingMode: 'horizontal-tb', decorations: [],
    }],
  })) as LineLayout[],
  borders: [], resources: [], drawings: [], textBoxes: [], events: [], exclusions: [],
});

const twoLineParagraph = (
  authoredSpaceAfterPt: number,
  retainedTrailingExtentPt: number = authoredSpaceAfterPt,
): ParagraphLayout => ({
  ...paragraph(),
  flowBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 20 + retainedTrailingExtentPt },
  inkBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 20 },
  advancePt: 20 + retainedTrailingExtentPt,
  spacing: { beforePt: 0, afterPt: retainedTrailingExtentPt },
  lines: paragraph().lines.slice(0, 2),
});

const twoLineBoundaries = [
  { segIndex: 0, charOffset: 1 },
  { segIndex: 0, charOffset: 2 },
];

const verticalEdgeParagraph = (
  writingMode: 'horizontal-tb' | 'vertical-rl',
  baselinePt: number,
  visibleResourceEndPt?: number,
  visibleInkDescentPt?: number,
  blockAxisInkEndPt?: number,
  transformedGlyph = false,
): ParagraphLayout => ({
  ...paragraph(),
  flowBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 25 },
  inkBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 25 },
  advancePt: 25,
  lines: [{
    range: { start: 0, end: 1 },
    bounds: { xPt: 0, yPt: 0, widthPt: 10, heightPt: 25 },
    baselinePt,
    advancePt: 25,
    placements: [
      {
        kind: 'text', text: 'A', range: { start: 0, end: 1 },
        origin: { xPt: 0, yPt: baselinePt },
        bounds: { xPt: 0, yPt: 0, widthPt: 10, heightPt: 25 },
        advancePt: 10, clusters: [], paintOps: visibleInkDescentPt === undefined ? [] : [{
          text: 'A', range: { start: 0, end: 1 }, offset: { xPt: 0, yPt: 0 },
          letterSpacingPt: 0, scaleX: 1, direction: 'ltr', kerning: 'auto',
          writingMode,
          ...(transformedGlyph ? { glyphOrientation: 'upright' as const } : {}),
          inkBounds: {
            xMinPt: 0, xMaxPt: 7, ascentPt: 7, descentPt: visibleInkDescentPt,
          },
          ...(blockAxisInkEndPt === undefined ? {} : {
            blockAxisInkBounds: { startPt: -7, endPt: blockAxisInkEndPt },
          }),
        }],
        color: { kind: 'default' },
        fontRoute: { familyList: 'serif', scope: 'native', fingerprint: 'serif' },
        fontSizePt: 10, fontWeight: 400, fontStyle: 'normal',
        direction: 'ltr', writingMode, decorations: [],
      },
      ...(visibleResourceEndPt === undefined ? [] : [{
        kind: 'resource' as const,
        range: { start: 1, end: 2 },
        resourceKey: 'visible-resource', resourceKind: 'image' as const,
        bounds: { xPt: 10, yPt: visibleResourceEndPt - 1, widthPt: 1, heightPt: 1 },
        advancePt: 1,
      }]),
    ],
  }] as LineLayout[],
});

describe('paragraph page-local reserve selection', () => {
  it('does not require a source boundary for a single retained marker-only line', () => {
    const retained = {
      ...paragraph(),
      flowBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 10 },
      inkBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 10 },
      advancePt: 10,
      lines: paragraph().lines.slice(0, 1).map(line => ({ ...line, placements: [] })),
    };

    const selected = selectParagraphFragment(
      retained,
      { boundary: null },
      { kind: 'indivisible' },
      20,
      40,
      true,
      { keepLines: false, widowControl: false },
    );

    expect(selected.fragment?.lines).toHaveLength(1);
    expect(selected.nextCursor).toBeNull();
  });

  it.each([
    // 60 exact 12pt advances from 56.6pt leave a 60pt remainder measured as
    // 59.999999999999886pt (docx-019-mixed-columns page 2, column 2).
    ['accumulated binary64 drift', 20 - 1.1368683772161603e-13, 2],
    ['one EMU, a distinct authored length', 20 - 1 / 12700, 1],
  ] as const)('decides line fit at layout resolution: %s short', (_label, availablePt, expectedLines) => {
    const selected = selectParagraphFragment(
      paragraph(), { boundary: null },
      splittable([
        { segIndex: 0, charOffset: 1 },
        { segIndex: 0, charOffset: 2 },
        { segIndex: 0, charOffset: 3 },
      ]),
      availablePt, 40, true, { keepLines: false, widowControl: false },
    );
    expect(selected.fragment?.lines).toHaveLength(expectedLines);
  });

  // Word's page-fit control r24: shading does not count.
  it.each([false, true])('admits a continuing grid line while retaining preceding cells, shading=%s', shaded => {
    const retained = paragraph();
    const selected = selectParagraphFragment(
      { ...retained,
        ...(shaded ? { shading: { color: '#EEEEEE' } } : {}),
        lines: retained.lines.map(line => ({ ...line, gridAfterLeadingPt: 2 })) },
      { boundary: null },
      splittable([
        { segIndex: 0, charOffset: 1 },
        { segIndex: 0, charOffset: 2 },
        { segIndex: 0, charOffset: 3 },
      ]),
      18, 40, true,
      { keepLines: false, widowControl: false, unreservedBodyBottomPt: 18 },
    );
    expect(selected.fragment?.lines).toHaveLength(2);
    expect(selected.fragment?.advancePt).toBe(20);
    expect(selected.admissionExtentPt).toBe(18);
    expect(selected.nextCursor?.boundary).toEqual({ segIndex: 0, charOffset: 2 });
  });

  it('admits a visible grid prefix even when the following break line is blank', () => {
    const retained = twoLineParagraph(0);
    const selected = selectParagraphFragment({
      ...retained,
      lines: retained.lines.map((line, index) => ({
        ...line, gridAfterLeadingPt: 2,
        placements: index === 0 ? line.placements : [],
      })),
    }, { boundary: null }, splittable(twoLineBoundaries), 8, 40, true, {
      keepLines: false, widowControl: false, unreservedBodyBottomPt: 8,
    });
    expect(selected.fragment?.lines).toHaveLength(1);
    expect(selected.admissionExtentPt).toBe(8);
    expect(selected.nextCursor?.boundary).toEqual(twoLineBoundaries[0]);
  });

  it.each([
    ['candidate note band', 18, 2, false],
    ['existing reservation or shortened column', undefined, 0, false],
    ['bottom wrap exclusion', 18, 0, true],
  ] as const)('charges continuing grid cells against a %s', (_label, bodyBottomPt, reservePt, excluded) => {
    const retained = paragraph();
    const selected = selectParagraphFragment({
      ...retained,
      lines: retained.lines.map(line => ({ ...line, gridAfterLeadingPt: 2 })),
      exclusions: excluded ? [{ id: 'bottom', wrap: 'topAndBottom',
        bounds: { xPt: 0, yPt: 17, widthPt: 100, heightPt: 1 }, polygon: [] }] : [],
    }, { boundary: { segIndex: 0, charOffset: 0 } }, splittable([
      { segIndex: 0, charOffset: 1 },
      { segIndex: 0, charOffset: 2 },
      { segIndex: 0, charOffset: 3 },
    ]), 18 + reservePt, 40, true, {
      keepLines: false, widowControl: false,
      ...(bodyBottomPt === undefined ? {} : { unreservedBodyBottomPt: bodyBottomPt }),
    }, () => reservePt);
    // A discounted second cell would fit exactly, but the retained 20pt
    // prefix cannot cross a reservation even on a continued paragraph.
    expect(selected.fragment?.lines).toHaveLength(1);
    expect(selected.admissionExtentPt).toBe(10);
    expect(selected.nextCursor?.boundary).toEqual({ segIndex: 0, charOffset: 1 });
  });

  it.each([[4, 8, 'page'], [17, 10, 'page'], [14, 10, 'host']] as const)('checks exclusions at the keep-next successor position for exclusion top %s, extent %s, owner %s', (exclusionTop, expectedExtent, verticalOwnership) => {
    const retained = paragraph();
    const successor = {
      ...retained,
      flowBounds: { ...retained.flowBounds, yPt: 10 },
      lines: [{
        ...retained.lines[0],
        bounds: { ...retained.lines[0]!.bounds, yPt: 10 },
        gridAfterLeadingPt: 2,
      }],
      exclusions: [{ id: 'float', wrap: 'topAndBottom' as const, verticalOwnership,
        bounds: { xPt: 0, yPt: exclusionTop, widthPt: 100, heightPt: 5 }, polygon: [] }],
    };
    // The successor starts after a 10pt heading. A page-owned exclusion
    // ending at 9pt is above it; a host-owned exclusion starts at y=14.
    expect(wordGridLineAdmissionExtentPt(successor, true, 10, 18)).toBe(expectedExtent);
  });

  it('lets a mode-15 float beside the trailing line keep the grid relief', () => {
    const retained = paragraph();
    const candidate = {
      ...retained,
      lines: [{ ...retained.lines[0], gridAfterLeadingPt: 2 }],
      exclusions: [{ id: 'float', wrap: 'square' as const,
        bounds: { xPt: 0, yPt: 0, widthPt: 40, heightPt: 9 }, polygon: [] }],
    };
    // word-grid-line-content-fit-admission: the mode-15 flag keeps the relief.
    expect(wordGridLineAdmissionExtentPt(candidate, true, 10, 9)).toBe(10);
    expect(wordGridLineAdmissionExtentPt(candidate, true, 10, 9, 0, true)).toBe(8);
  });

  it('counts a float starting at the body bottom beside the line cell', () => {
    const retained = paragraph();
    const candidate = {
      ...retained,
      lines: [{ ...retained.lines[0], gridAfterLeadingPt: 2 }],
      exclusions: [{ id: 'float', wrap: 'square' as const,
        bounds: { xPt: 0, yPt: 9, widthPt: 40, heightPt: 20 }, polygon: [] }],
    };
    // Body bottom 9pt, cell 0-10pt: the band is the whole cell
    // (word-grid-line-content-fit-admission).
    expect(wordGridLineAdmissionExtentPt(candidate, true, 10, 9)).toBe(10);
  });

  it.each(['paragraph', 'line', 'text', 'glyph'] as const)(
    'charges the full cell for an unknown %s paint capability', owner => {
      const retained = verticalEdgeParagraph('horizontal-tb', 8, undefined, 2);
      const line = { ...retained.lines[0]!, gridAfterLeadingPt: 2 };
      const candidate = { ...retained, lines: [line] };
      expect(wordGridLineAdmissionExtentPt(candidate, true, 10, 18)).toBe(8);
      // New retained paint must be reviewed before it joins the plain-text
      // observation, even when an older admission implementation cannot paint it.
      Object.assign(owner === 'paragraph' ? candidate
        : owner === 'line' ? line
          : owner === 'text' ? line.placements[0]!
            : (line.placements[0]! as import('./types.js').TextPlacement).paintOps[0]!,
      { futureDecoration: {} });
      expect(wordGridLineAdmissionExtentPt(candidate, true, 10, 18)).toBe(10);
    },
  );

  it('fails closed when a splittable retained paragraph lacks a continuation boundary', () => {
    expect(() => selectParagraphFragment(
      paragraph(),
      { boundary: null },
      splittable([{ segIndex: 0, charOffset: 1 }]),
      20,
      40,
      true,
      { keepLines: false, widowControl: false },
    )).toThrow(/align with retained lines/i);
  });

  it('relocates a vertical-rl final text line whose retained line box crosses the block end', () => {
    // WORD_VERTICAL_RL_FINAL_LINE_BASELINE_ADMISSION.
    const selected = selectParagraphFragment(
      verticalEdgeParagraph('vertical-rl', 17.5),
      { boundary: null }, splittable([{ segIndex: 0, charOffset: 1 }]),
      20, 40, true,
      { keepLines: false, widowControl: false, writingMode: 'vertical-rl' },
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it.each([
    ['horizontal final line', 'horizontal-tb', 17.5, undefined],
    ['vertical final baseline beyond the edge', 'vertical-rl', 21, undefined],
    ['vertical final retained resource ink beyond the edge', 'vertical-rl', 17.5, 21],
  ] as const)('relocates a %s', (_label, writingMode, baselinePt, resourceEndPt) => {
    const selected = selectParagraphFragment(
      verticalEdgeParagraph(writingMode, baselinePt, resourceEndPt),
      { boundary: null }, splittable([{ segIndex: 0, charOffset: 1 }]),
      20, 40, true,
      { keepLines: false, widowControl: false, writingMode },
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it('relocates a vertical final line whose selected-face ink crosses the edge', () => {
    const selected = selectParagraphFragment(
      verticalEdgeParagraph('vertical-rl', 17.5, undefined, 0, 3, true),
      { boundary: null }, splittable([{ segIndex: 0, charOffset: 1 }]),
      20, 40, true,
      { keepLines: false, widowControl: false, writingMode: 'vertical-rl' },
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it('fails closed when transformed final-line ink metrics are unavailable', () => {
    const selected = selectParagraphFragment(
      verticalEdgeParagraph('vertical-rl', 17.5, undefined, 0, undefined, true),
      { boundary: null }, splittable([{ segIndex: 0, charOffset: 1 }]),
      20, 40, true,
      { keepLines: false, widowControl: false, writingMode: 'vertical-rl' },
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it('relocates when a retained decoration stroke crosses the block edge', () => {
    const retained = verticalEdgeParagraph('vertical-rl', 17.5);
    const text = retained.lines[0]!.placements[0]!;
    if (text.kind !== 'text') throw new Error('Expected a text fixture');
    const withStroke: ParagraphLayout = {
      ...retained,
      lines: [{
        ...retained.lines[0]!,
        placements: [{
          ...text,
          decorations: [{
            kind: 'underline', from: { xPt: 0, yPt: 19 }, to: { xPt: 10, yPt: 19 },
            color: '#000', widthPt: 4, style: 'solid',
          }],
        }],
      }],
    };

    const selected = selectParagraphFragment(
      withStroke,
      { boundary: null }, splittable([{ segIndex: 0, charOffset: 1 }]),
      20, 40, true,
      { keepLines: false, widowControl: false, writingMode: 'vertical-rl' },
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it('admits final visible content when only authored spaceAfter crosses the region edge', () => {
    const selected = selectParagraphFragment(
      twoLineParagraph(10), { boundary: null }, splittable(twoLineBoundaries),
      20, 40, true,
      { keepLines: false, widowControl: true, authoredSpaceAfterPt: 10 },
    );

    expect(selected.fragment?.lines).toHaveLength(2);
    expect(selected.fragment?.advancePt).toBe(30);
    expect(selected).toMatchObject({
      nextCursor: null,
      requiresFreshFlowRegion: false,
      admittedBlockExtentPt: 20,
    });
  });

  it.each([
    { name: 'a footnote area on the page', policy: { besideNoteArea: true, noteSpaceAfterPt: 10 }, reservePt: 0, admitted: false },
    { name: 'a footnote the fragment brings', policy: { noteSpaceAfterPt: 10 }, reservePt: 5, admitted: false },
    { name: 'a footnote area below a contextualSpacing neighbour', policy: { besideNoteArea: true, noteSpaceAfterPt: 0 }, reservePt: 0, admitted: true },
    { name: 'no footnote', policy: { besideNoteArea: false, noteSpaceAfterPt: 10 }, reservePt: 0, admitted: true },
  ])('keeps the authored spaceAfter clear of footnotes: $name', ({ policy, reservePt, admitted }) => {
    const selected = selectParagraphFragment(
      twoLineParagraph(10), { boundary: null }, splittable(twoLineBoundaries),
      20 + reservePt, 60, true,
      { keepLines: false, widowControl: true, authoredSpaceAfterPt: 10, ...policy },
      () => reservePt,
    );
    expect(selected.requiresFreshFlowRegion).toBe(!admitted);
    expect(selected.fragment?.lines.length).toBe(admitted ? 2 : undefined);
  });

  it('relocates when final visible content itself crosses the region edge', () => {
    const selected = selectParagraphFragment(
      twoLineParagraph(10), { boundary: null }, splittable(twoLineBoundaries),
      19, 40, true,
      { keepLines: false, widowControl: true, authoredSpaceAfterPt: 10 },
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it('keeps retained trailing border extent in the final-fragment fit decision', () => {
    const selected = selectParagraphFragment(
      twoLineParagraph(5, 12), { boundary: null }, splittable(twoLineBoundaries),
      25, 40, true,
      { keepLines: false, widowControl: true, authoredSpaceAfterPt: 5 },
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it('keeps page-local reserve in the final-fragment fit decision', () => {
    const selected = selectParagraphFragment(
      twoLineParagraph(10), { boundary: null }, splittable(twoLineBoundaries),
      20, 40, true,
      { keepLines: false, widowControl: true, authoredSpaceAfterPt: 10 },
      () => 1,
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it('re-evaluates widow removal until the fragment satisfies orphan control', () => {
    const selected = selectParagraphFragment(
      paragraph(), { boundary: null }, splittable([
        { segIndex: 0, charOffset: 1 },
        { segIndex: 0, charOffset: 2 },
        { segIndex: 0, charOffset: 3 },
      ]), 20, 40, true, { keepLines: false, widowControl: true },
    );

    expect(selected).toMatchObject({
      fragment: null,
      nextCursor: { boundary: null },
      requiresFreshFlowRegion: true,
    });
  });

  it('admits only the fresh-region extent when an indivisible first line must make progress', () => {
    const selected = selectParagraphFragment(
      paragraph(), { boundary: null }, splittable([
        { segIndex: 0, charOffset: 1 },
        { segIndex: 0, charOffset: 2 },
        { segIndex: 0, charOffset: 3 },
      ]), 5, 5, false, { keepLines: false, widowControl: false },
    );

    expect(selected.fragment?.advancePt).toBe(10);
    expect(selected.admittedBlockExtentPt).toBe(5);
  });

  it('selects against the reserve owned by each candidate slice', () => {
    const selected = selectParagraphFragment(
      paragraph(), { boundary: null }, splittable([
        { segIndex: 0, charOffset: 1 },
        { segIndex: 0, charOffset: 2 },
        { segIndex: 0, charOffset: 3 },
      ]), 25, 40, false, { keepLines: false, widowControl: false },
      (fragment) => fragment.lines.length >= 2 ? 10 : 0,
    );

    expect(selected.fragment?.lines).toHaveLength(1);
    expect(selected.additionalReservePt).toBe(0);
  });

  it('keeps a note-bearing slice out of a page whose global reserve cannot grow', () => {
    const selected = selectParagraphFragment(
      paragraph(), { boundary: null }, splittable([
        { segIndex: 0, charOffset: 1 },
        { segIndex: 0, charOffset: 2 },
        { segIndex: 0, charOffset: 3 },
      ]), 40, 40, false, { keepLines: false, widowControl: false },
      (fragment) => fragment.lines.length >= 2 ? 10 : 0,
      undefined,
      (reservePt) => reservePt <= 5,
    );

    expect(selected.fragment?.lines).toHaveLength(1);
    expect(selected.additionalReservePt).toBe(0);
  });

  it('carries the uniform ruby advance into the exact next source cursor', () => {
    const selected = selectParagraphFragment(
      paragraph(), { boundary: null }, splittable([
        { segIndex: 0, charOffset: 1 },
        { segIndex: 0, charOffset: 2 },
        { segIndex: 0, charOffset: 3 },
      ]), 15, 40, false, { keepLines: false, widowControl: false },
      undefined,
      30,
    );

    expect(selected.nextCursor).toEqual({
      boundary: { segIndex: 0, charOffset: 1 },
      sourceRangeStart: 1,
      uniformRubyAdvancePt: 30,
      wholeParagraphHasPlacements: true,
    });
  });

  it('keeps an anchor-line limit when completion has a smaller reserve than its prefix', () => {
    const retained = twoLineParagraph(0);
    const selected = selectParagraphFragment(
      retained, { boundary: null }, splittable(twoLineBoundaries),
      40, 80, true, { keepLines: false, widowControl: false, lineEndLimit: 1 },
      (fragment) => fragment.continuation?.continuesOnNext ? 46 : 16,
    );
    expect(selected.fragment).toBeNull();
    expect(selected.requiresFreshFlowRegion).toBe(true);
  });

  it('finalizes a completing continuation through the source slice metadata', () => {
    const retained = twoLineParagraph(0);
    const resumed = { ...retained, lines: retained.lines.map((line, index) => ({
      ...line, range: { start: 4 + index, end: 5 + index },
    })) };
    const selected = selectParagraphFragment(
      resumed, { boundary: { segIndex: 0, charOffset: 4 }, sourceRangeStart: 4 },
      splittable([{ segIndex: 0, charOffset: 5 }, { segIndex: 0, charOffset: 6 }]), 40, 80, true,
      { keepLines: false, widowControl: false },
      (fragment) => fragment.continuation?.continuesOnNext ? 46 : 16,
    );
    expect(selected.fragment?.continuation?.continuesFromPrevious).toBe(true);
    expect(selected.fragment?.continuation?.continuesOnNext).toBe(false);
    expect(selected.fragment?.lines.map(line => line.range)).toEqual([{ start: 4, end: 5 }, { start: 5, end: 6 }]);
    expect(selected.nextCursor).toBeNull();
    expect(selected.additionalReservePt).toBe(16);
  });
});

describe('grid leading relief beside wrap exclusions (WORD_GRID_LINE_CONTENT_FIT_ADMISSION)', () => {
  // A trailing empty mark's cell at 752-772pt in a 72-540pt column.
  const paragraph = (yPt: number, heightPt: number, xPt = 72) => ({
    flowBounds: { xPt: 72, yPt: 752, widthPt: 468, heightPt: 20 },
    exclusions: [{ id: 'float', wrap: 'square' as const,
      bounds: { xPt, yPt, widthPt: 200, heightPt }, polygon: [] }],
  });
  it('keeps the relief for a float higher on the page', () => {
    expect(wordGridLeadingWrapExclusionOverlaps(paragraph(150, 100), 752, 772)).toBe(false);
  });
  it('cancels the relief for a float beside the mark', () => {
    expect(wordGridLeadingWrapExclusionOverlaps(paragraph(700, 60), 752, 772)).toBe(true);
  });
  it('keeps the relief for a float beside the band but outside the column', () => {
    expect(wordGridLeadingWrapExclusionOverlaps(paragraph(700, 60, 560), 752, 772)).toBe(false);
  });
});
