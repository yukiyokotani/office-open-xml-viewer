import { describe, expect, it } from 'vitest';
import type { SectionLayoutContext } from '../layout-context.js';
import type {
  BodyLayoutInput,
  BodySectionLayoutInput,
  BodyStoryReferenceSet,
} from './body-layout-input.js';
import type { SyntheticBodyLayoutKernel } from './body-layout-kernel.test-support.js';
import { attachSyntheticBodyLayoutKernel } from './body-layout-kernel.test-support.js';
import { paginateBody } from './body-paginator.js';
import { LayoutVariantStore } from './variant-store.js';
import {
  fieldAcquisitionContextOf,
} from './runtime-state.js';
import type {
  LayoutOptions,
} from './options.js';
import type {
  LayoutServices,
  ParagraphLayout,
  SourceRef,
} from './types.js';

const emptyFlowRegistrySnapshot = () => ({
  floats: {
    coordinateSpace: 'logical-page-points' as const,
    flowDomainId: 'body',
    entries: [],
    nextParagraphId: 0,
  },
  drawingCollisions: {
    coordinateSpace: 'logical-page-points' as const,
    flowDomainId: 'body',
    entries: [],
  },
});

const bodySource = (index: number): SourceRef => ({
  story: 'body', storyInstance: 'body', path: [index],
});

const storySource = (storyInstance: string): SourceRef => ({
  story: 'header', storyInstance, path: [],
});

const noStories = (): BodyStoryReferenceSet => ({
  default: null, first: null, even: null,
});

const section: SectionLayoutContext = {
  geometry: {
    pageWidth: 200, pageHeight: 100,
    marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
    headerDistance: 5, footerDistance: 5,
  },
  columns: [{ xPt: 10, wPt: 180 }],
  columnSeparator: false,
  grid: { kind: 'none', linePitchPt: null, charSpacePt: null },
  textDirection: 'lrTb', verticalAlignment: 'top',
};

function owner(
  sectionOccurrenceId: string,
  overrides: Partial<BodySectionLayoutInput> = {},
): BodySectionLayoutInput {
  return {
    sectionOccurrenceId,
    source: bodySource(100),
    startType: 'nextPage',
    context: section,
    pageNumbering: { start: null, format: null },
    titlePage: false,
    evenAndOddHeaders: false,
    headers: noStories(),
    footers: noStories(),
    pageBordersAuthored: false,
    pageBorders: null,
    pageLayout: {
      physicalGeometry: section.geometry,
      columns: null,
      textDirection: 'lrTb',
      gutterPt: 0,
      rtlGutter: false,
      sheetOrientation: 'portrait' as const,
      mirrorMargins: false,
      gutterAtTop: false,
      bookFoldPrinting: false,
      bookFoldRevPrinting: false,
      printTwoOnOne: false,
    },
    ...overrides,
  };
}

const bodyBlock = (index: number) => ({
  kind: 'body-block' as const,
  block: {
    kind: 'paragraph' as const,
    source: bodySource(index),
    pageBreakBefore: false,
    keepLines: false,
    keepNext: false,
    widowControl: true,
    spaceBeforePt: 0,
    spaceAfterPt: 0,
    contextualSpacing: false,
    styleId: null,
  },
});

function paragraph(index: number, heightPt: number): ParagraphLayout {
  return {
    kind: 'paragraph',
    id: `paragraph:${index}`,
    source: bodySource(index),
    flowDomainId: 'acquisition',
    flowBounds: { xPt: 0, yPt: 0, widthPt: 180, heightPt },
    inkBounds: { xPt: 0, yPt: 0, widthPt: 180, heightPt },
    advancePt: heightPt,
    ordinaryFlow: true,
    spacing: { beforePt: 0, afterPt: 0 },
    contextualSpacing: false,
    lines: [],
    borders: [],
    resources: [],
    drawings: [],
    textBoxes: [],
    events: [],
    exclusions: [],
  };
}

interface PageFieldObservation {
  readonly sourceIndex: number;
  readonly physicalPageIndex: number;
  readonly totalPages: number;
  readonly displayPageNumber: number | undefined;
  readonly pageNumberFormat: string | undefined;
}

interface StoryObservation {
  readonly storyInstance: string;
  readonly physicalPageIndex: number;
}

function createServices(input: Readonly<{
  heights: ReadonlyMap<number, number>;
  hasPaginationFields?: boolean;
  onPass?: () => void;
  fieldObservations?: PageFieldObservation[];
  storyObservations?: StoryObservation[];
}>): LayoutServices {
  const services = Object.freeze({
    text: { fingerprint: 'text' },
    images: { fingerprint: 'images' },
    math: { fingerprint: 'math' },
  }) as LayoutServices;
  const kernel: SyntheticBodyLayoutKernel = {
    openBodyLayoutSession: (_sessionInput, iterationServices) => ({
      hasPaginationFields: input.hasPaginationFields ?? false,
      measureParagraph: ({ input: paragraphInput, location }) => {
        const sourceIndex = paragraphInput.source.path[0]!;
        const context = fieldAcquisitionContextOf(iterationServices);
        const page = context.resolveDestinationPage?.(location.pageIndex);
        input.fieldObservations?.push({
          sourceIndex,
          physicalPageIndex: location.pageIndex,
          totalPages: context.totalPages,
          displayPageNumber: page?.displayPageNumber,
          pageNumberFormat: page?.pageNumberFormat,
        });
        const heightPt = input.heights.get(sourceIndex) ?? 10;
        return {
          layout: paragraph(sourceIndex, heightPt),
          blockExtentPt: heightPt,
          fragmentation: { kind: 'indivisible' },
        };
      },
      measureTable: () => { throw new Error('unused'); },
      measureStoryExtent: ({ source, pageIndex }) => {
        input.storyObservations?.push({
          storyInstance: source.storyInstance,
          physicalPageIndex: pageIndex,
        });
        return 0;
      },
      measureFootnoteReserve: () => 0,
      measureFollowingBlock: ({ input: following }) => {
        const heightPt = input.heights.get(following.source.path[0]!) ?? 10;
        return { fullExtentPt: heightPt, leadContentExtentPt: heightPt };
      },
      measureLineNumberGlyph: () => ({ widthPt: 0, ascentPt: 0, descentPt: 0 }),
      resetPageAcquisition: () => undefined,
      moveAcquisitionCursor: () => undefined,
      flowRegistrySnapshot: emptyFlowRegistrySnapshot,
      commitFlowRegistryDelta: () => undefined,
    }),
  };
  attachSyntheticBodyLayoutKernel(services, {
    openBodyLayoutSession(...args) {
      input.onPass?.();
      return kernel.openBodyLayoutSession(...args);
    },
  });
  return services;
}

function paginate(
  initialSection: BodySectionLayoutInput,
  sequence: BodyLayoutInput['sequence'],
  heights: ReadonlyMap<number, number>,
  extras: Readonly<{
    hasPaginationFields?: boolean;
    onPass?: () => void;
    fieldObservations?: PageFieldObservation[];
    storyObservations?: StoryObservation[];
  }> = {},
) {
  const services = createServices({ heights, ...extras });
  return paginateBody({
    source: { story: 'body', storyInstance: 'body', path: [] },
    initialSection,
    sequence,
  }, services, { currentDateMs: 0 });
}

describe('canonical physical-page numbering', () => {
  it.each([
    {
      display: 'firstPage',
      parity: 'odd' as const,
      coverBlockCount: 1,
      blankVisible: true,
      followingVisible: false,
    },
    {
      display: 'notFirstPage',
      parity: 'odd' as const,
      coverBlockCount: 1,
      blankVisible: false,
      followingVisible: true,
    },
    {
      display: 'firstPage',
      parity: 'even' as const,
      coverBlockCount: 2,
      blankVisible: true,
      followingVisible: false,
    },
    {
      display: 'notFirstPage',
      parity: 'even' as const,
      coverBlockCount: 2,
      blankVisible: false,
      followingVisible: true,
    },
  ] as const)(
    'treats a forced $parity parity blank as the first page owned by a continuous section for $display',
    ({ display, parity, coverBlockCount, blankVisible, followingVisible }) => {
      const cover = owner('section:cover');
      const continued = owner('section:continued', {
        startType: 'continuous',
        pageBordersAuthored: true,
        pageBorders: {
          offsetFrom: 'page',
          display,
          zOrder: 'front',
          top: { style: 'single', width: 1, space: 4 },
        },
      });
      const coverBlocks = Array.from(
        { length: coverBlockCount },
        (_, index) => bodyBlock(index),
      );
      const continuedBlockIndex = coverBlockCount;
      const layout = paginate(cover, [
        ...coverBlocks,
        { kind: 'begin-section', source: bodySource(10), section: continued },
        {
          kind: 'authored-break',
          source: bodySource(11),
          break: 'page',
          parity,
        },
        bodyBlock(continuedBlockIndex),
      ], new Map([
        ...coverBlocks.map((_, index) => [index, coverBlockCount === 1 ? 20 : 60] as const),
        [continuedBlockIndex, 20],
      ]));

      expect(layout.pages.slice(-2).map((page) => ({
        owner: page.sectionOccurrenceId,
        parityBlank: page.parityBlank,
        border: page.pageBorder !== null,
      }))).toEqual([
        { owner: 'section:continued', parityBlank: true, border: blankVisible },
        { owner: 'section:continued', parityBlank: false, border: followingVisible },
      ]);
      expect(layout.pages.at(-3)?.sectionOccurrenceId).toBe('section:cover');
    },
  );

  it('numbers physical pages monotonically when no section declares pgNumType', () => {
    const layout = paginate(
      owner('section:default'),
      [bodyBlock(0), bodyBlock(1), bodyBlock(2)],
      new Map([[0, 60], [1, 60], [2, 60]]),
    );

    expect(layout.pages.map((page) => page.pageNumber)).toEqual([
      { displayNumber: 1, format: 'decimal', sectionOccurrenceId: 'section:default' },
      { displayNumber: 2, format: 'decimal', sectionOccurrenceId: 'section:default' },
      { displayNumber: 3, format: 'decimal', sectionOccurrenceId: 'section:default' },
    ]);
  });

  it.each([0, 1, 25])('starts the first section at %i and increments physical pages', (start) => {
    const layout = paginate(
      owner('section:numbered', {
        pageNumbering: { start, format: null },
      }),
      [bodyBlock(0), bodyBlock(1), bodyBlock(2)],
      new Map([[0, 60], [1, 60], [2, 60]]),
    );

    expect(layout.pages.map((page) => page.pageNumber.displayNumber))
      .toEqual([start, start + 1, start + 2]);
  });

  it('continues numbering when an incoming section omits w:start', () => {
    const front = owner('section:front', {
      pageNumbering: { start: 5, format: null },
    });
    const body = owner('section:body');
    const layout = paginate(front, [
      bodyBlock(0),
      bodyBlock(1),
      { kind: 'begin-section', source: bodySource(10), section: body },
      bodyBlock(2),
      bodyBlock(3),
    ], new Map([[0, 60], [1, 60], [2, 60], [3, 60]]));

    expect(layout.pages.map((page) => page.pageNumber.displayNumber))
      .toEqual([5, 6, 7, 8]);
  });

  it('defaults an omitted incoming format to decimal instead of inheriting it', () => {
    const front = owner('section:front', {
      pageNumbering: { start: 1, format: 'lowerRoman' },
    });
    const body = owner('section:body', {
      pageNumbering: { start: 1, format: null },
    });
    const layout = paginate(front, [
      bodyBlock(0),
      { kind: 'begin-section', source: bodySource(10), section: body },
      bodyBlock(1),
    ], new Map([[0, 20], [1, 20]]));

    expect(layout.pages.map((page) => page.pageNumber.format))
      .toEqual(['lowerRoman', 'decimal']);
  });

  it('restarts and reformats numbering on the nextPage owned by the incoming section', () => {
    const front = owner('section:front');
    const body = owner('section:body', {
      pageNumbering: { start: 5, format: 'lowerRoman' },
    });
    const layout = paginate(front, [
      bodyBlock(0),
      bodyBlock(1),
      { kind: 'begin-section', source: bodySource(10), section: body },
      bodyBlock(2),
      bodyBlock(3),
    ], new Map([[0, 60], [1, 60], [2, 60], [3, 60]]));

    expect(layout.pages.map(({ pageNumber }) => [
      pageNumber.displayNumber,
      pageNumber.format,
      pageNumber.sectionOccurrenceId,
    ])).toEqual([
      [1, 'decimal', 'section:front'],
      [2, 'decimal', 'section:front'],
      [5, 'lowerRoman', 'section:body'],
      [6, 'lowerRoman', 'section:body'],
    ]);
  });

  it('keeps shared-page display ownership at the page top and anchors a continuous restart there', () => {
    const outgoing = owner('section:outgoing');
    const incoming = owner('section:incoming', {
      startType: 'continuous',
      pageNumbering: { start: 50, format: 'upperRoman' },
    });
    const layout = paginate(outgoing, [
      bodyBlock(0),
      { kind: 'begin-section', source: bodySource(10), section: incoming },
      bodyBlock(1),
      bodyBlock(2),
    ], new Map([[0, 20], [1, 60], [2, 30]]));

    expect(layout.pages[0]!.sectionRegions.map((region) => region.sectionOccurrenceId))
      .toEqual(['section:outgoing', 'section:incoming']);
    expect(layout.pages.map((page) => page.sectionOccurrenceId))
      .toEqual(['section:outgoing', 'section:incoming']);
    expect(layout.pages.map((page) => page.pageNumber)).toEqual([
      { displayNumber: 1, format: 'decimal', sectionOccurrenceId: 'section:outgoing' },
      { displayNumber: 51, format: 'upperRoman', sectionOccurrenceId: 'section:incoming' },
    ]);
  });

  it('does not consume a continuous restart on an exhausted shared page', () => {
    const outgoing = owner('section:outgoing');
    const incoming = owner('section:incoming', {
      startType: 'continuous',
      pageNumbering: { start: 2, format: null },
    });
    const layout = paginate(outgoing, [
      bodyBlock(0),
      { kind: 'begin-section', source: bodySource(10), section: incoming },
      bodyBlock(1),
    ], new Map([[0, 80], [1, 20]]));

    expect(layout.pages[0]!.sectionRegions.map((region) => ({
      owner: region.sectionOccurrenceId,
      height: region.blockEndPt - region.blockStartPt,
    }))).toEqual([
      { owner: 'section:outgoing', height: 80 },
      { owner: 'section:incoming', height: 0 },
    ]);
    expect(layout.pages.map((page) => page.pageNumber.displayNumber)).toEqual([1, 2]);
  });

  it.each([['page', 'authored', 51], ['pageBreakBefore', undefined, 50]] as const)(
    'anchors a continuous restart to the page a leading %s break stands on: %s, %i', (kind, origin, second) => {
      const incoming = owner('section:incoming', {
        startType: 'continuous', pageNumbering: { start: 50, format: null },
      });
      const layout = paginate(owner('section:outgoing'), [
        bodyBlock(0),
        { kind: 'begin-section', source: bodySource(10), section: incoming },
        { kind: 'authored-break', source: bodySource(1), break: kind, ...(origin ? { origin } : {}) },
        bodyBlock(2),
      ], new Map([[0, 20], [2, 20]]));
      expect(layout.pages.map((page) => page.pageNumber.displayNumber)).toEqual([1, second]);
    });

  it('does not consume a continuous restart on an empty shared region before pageBreakBefore', () => {
    const outgoing = owner('section:outgoing');
    const incoming = owner('section:incoming', {
      startType: 'continuous',
      pageNumbering: { start: 2, format: null },
    });
    const forced = bodyBlock(1);
    const layout = paginate(outgoing, [
      bodyBlock(0),
      { kind: 'begin-section', source: bodySource(10), section: incoming },
      { ...forced, block: { ...forced.block, pageBreakBefore: true } },
    ], new Map([[0, 20], [1, 20]]));

    expect(layout.pages[0]!.sectionRegions.map((region) => ({
      owner: region.sectionOccurrenceId,
      height: region.blockEndPt - region.blockStartPt,
    }))).toEqual([
      { owner: 'section:outgoing', height: 20 },
      { owner: 'section:incoming', height: 60 },
    ]);
    expect(layout.pages.map((page) => page.pageNumber.displayNumber)).toEqual([1, 2]);
  });

  it.each([
    [1, [1, 2, 1]],
    [2, [1, 2, null, 2]],
  ] as const)('uses the retained restart after a leading page break before nextPage start %i without fields', (start, expected) => {
    const numbered = (id: string, start: number) => owner(id, {
      evenAndOddHeaders: true, pageNumbering: { start, format: null },
    });
    const layout = paginate(numbered('out', 2), [
      { kind: 'authored-break', source: bodySource(0), break: 'page' },
      bodyBlock(1),
      { kind: 'begin-section', source: bodySource(10), section: numbered('in', start) },
      bodyBlock(2),
    ], new Map());

    expect(layout.pages.map(page => page.parityBlank ? null : page.pageNumber.displayNumber)).toEqual(expected);
  });

  it.each([
    ['nextColumn', 16], ['nextColumn', 40],
    ['continuous', 16], ['continuous', 40],
  ] as const)('paginates %s with %i leading-break restarts in one pass', (startType, count) => {
    const initial = owner('initial', { evenAndOddHeaders: true });
    const restart = { evenAndOddHeaders: true, pageNumbering: { start: 2, format: null } };
    const sequence: BodyLayoutInput['sequence'][number][] = [bodyBlock(0)];
    const expected: (number | null)[] = [1];
    for (let i = 0; i < count; i++) {
      const index = sequence.length;
      const outgoing = owner(`out:${i}`, {
        ...restart, startType,
        pageLayout: {
          ...initial.pageLayout,
          physicalGeometry: { ...section.geometry, pageWidth: startType === 'continuous' ? 220 : 200 },
        },
      });
      sequence.push(
        { kind: 'begin-section', source: bodySource(index), section: outgoing },
        { kind: 'authored-break', source: bodySource(index + 1), break: 'page' },
        bodyBlock(index + 2),
        { kind: 'begin-section', source: bodySource(index + 3), section: owner(`in:${i}`, restart) },
        bodyBlock(index + 4),
      );
      expected.push(1, 2, null, 2);
    }
    let passes = 0;
    const layout = paginate(initial, sequence, new Map(), { onPass: () => { passes++; } });
    expect(layout.pages.map(page => page.parityBlank ? null : page.pageNumber.displayNumber)).toEqual(expected);
    expect(passes).toBe(1);
  });

  // Windows Word #2545. First section pages, incoming type/start, PDF order.
  it.each([
    ['eo', [1], 'nextPage', 1, '1 _ 1 2'],
    ['eo', [1], 'nextPage', 2, '1 2 3'],
    ['eo', [1], 'nextPage', null, '1 2 3'],
    ['eo', [1], 'oddPage', 1, '1 _ 1 2'],
    ['eo', [1], 'oddPage', 2, '1 _ 3 4'],
    ['eo', [1, 2], 'oddPage', 2, '1 2 3 4'],
    ['eo', [1], 'evenPage', 1, '1 2 3'],
    ['eo', [1, 2], 'nextPage', 1, '1 2 1 2'],
    ['eo', [1, 2], 'nextPage', 2, '1 2 _ 2 3'],
    ['eo', [2], 'nextPage', 2, '2 _ 2 3'],
    ['eo', [2], 'nextPage', 3, '2 3 4'],
    ['eo', [1], 'continuous', 1, '1 2'],
    ['eo', [1], 'nextPage', 3, '1 _ 3 4'],
    ['eo', [1, 2, 3], 'nextPage', 1, '1 2 3 _ 1 2'],
    ['eo', [0], 'nextPage', 1, '0 1 2'],
    ['eo', [2], 'oddPage', null, '2 3 4'],
    ['mirror', [1], 'nextPage', 1, '1 _ 1 2'],
    ['mirror', [1], 'oddPage', 2, '1 _ 3 4'],
    ['mirror', [1, 2], 'nextPage', 2, '1 2 _ 2 3'],
    ['eo-title', [1], 'nextPage', 1, '1 _ 1 2'],
    ['eo-nohdr', [1], 'nextPage', 1, '1 _ 1 2'],
    ['noeo', [1], 'nextPage', 1, '1 1 2'],
    ['noeo', [1], 'oddPage', 1, '1 1 2'],
    ['noeo', [1], 'oddPage', 2, '1 3 4'],
    ['noeo', [1, 2], 'oddPage', 1, '1 2 1 2'],
    ['noeo', [1, 2], 'oddPage', 2, '1 2 3 4'],
    ['noeo', [1], 'evenPage', 1, '1 2 3'],
    ['noeo', [1], 'evenPage', 2, '1 2 3'],
    ['noeo', [2], 'oddPage', null, '2 3 4'],
    ['noeo-nohdr', [1], 'oddPage', 2, '1 3 4'],
    ['eo', [1], 'nextColumn', 1, '1 1 2'],
    ['eo', [1], 'oddPage', null, '1 _ 3 4'],
    ['eo', [2], 'evenPage', null, '2 _ 4 5'],
    ['noeo', [1], 'oddPage', null, '1 _ 3 4'],
    ['noeo', [2], 'evenPage', null, '2 _ 4 5'],
    ['eo', [1], 'evenPage', null, '1 2 3'],
    ['noeo', [1], 'evenPage', null, '1 2 3'],
  ] as const)('%s after %j with %s start %s displays %s', (settings, before, startType, start, expected) => {
    const stories: StoryObservation[] = [];
    const fields: PageFieldObservation[] = [];
    const shared = {
      evenAndOddHeaders: settings.startsWith('eo'),
      titlePage: settings === 'eo-title',
      headers: settings.endsWith('nohdr') ? noStories() : {
        default: storySource('default'), even: storySource('even'), first: storySource('first'),
      },
      pageLayout: { ...owner('base').pageLayout, mirrorMargins: settings === 'mirror' },
    };
    const outgoing = owner('out', { ...shared, pageNumbering: { start: before[0], format: 'upperRoman' } });
    const incoming = owner('in', { ...shared, startType, pageNumbering: { start, format: 'decimal' } });
    const layout = paginate(outgoing, [
      ...before.map((_, index) => bodyBlock(index)),
      { kind: 'begin-section', source: bodySource(10), section: incoming },
      bodyBlock(3), bodyBlock(4),
    ], new Map([[0, 60], [1, 60], [2, 60], [3, 20], [4, 70]]), {
      hasPaginationFields: true, fieldObservations: fields, storyObservations: stories,
    });
    const pages = layout.pages;
    expect(pages.map(page => page.parityBlank ? '_' : page.pageNumber.displayNumber).join(' ')).toBe(expected);
    const blank = pages.find(page => page.parityBlank);
    if (blank) {
      expect(blank).toMatchObject({
        sectionOccurrenceId: 'out', sectionRegions: [], pageBorder: null,
        pageNumber: { displayNumber: before.at(-1)! + (start === null ? 1 : 0), format: 'upperRoman' },
        layers: { roots: [] },
      });
      expect(stories.some(story => story.physicalPageIndex === blank.pageIndex)).toBe(false);
    }
    expect(fields).toContainEqual(expect.objectContaining({
      sourceIndex: 4, physicalPageIndex: pages.length - 1, totalPages: pages.length,
      displayPageNumber: Number(expected.split(' ').at(-1)), pageNumberFormat: 'decimal',
    }));
  });

  it('leaves only page 5 empty in the docx-023-breaks Windows and Mac Word sequence', () => {
    let passes = 0;
    const { pages } = paginate(owner('first'), [
      bodyBlock(0), bodyBlock(1), bodyBlock(2),
      { kind: 'begin-section', source: bodySource(3), section: owner('next') },
      bodyBlock(4),
      { kind: 'begin-section', source: bodySource(5), section: owner('even', { startType: 'evenPage' }) },
      bodyBlock(6),
      { kind: 'begin-section', source: bodySource(7), section: owner('odd', { startType: 'oddPage' }) },
      bodyBlock(8),
    ], new Map([[0, 60], [1, 60], [2, 60]]), { onPass: () => { passes++; } });
    expect(pages.map(page => page.pageNumber.displayNumber)).toEqual([1, 2, 3, 4, 5, 6, 7]);
    expect(pages.map(page => page.parityBlank ? null : page.sectionOccurrenceId))
      .toEqual(['first', 'first', 'first', 'next', null, 'even', 'odd']);
    expect(pages[4]).toMatchObject({ sectionRegions: [], layers: { roots: [] } });
    expect(passes).toBe(1);
  });

  it('uses the rounded number for header selection and the next section boundary', () => {
    const stories: StoryObservation[] = [];
    const settings = {
      evenAndOddHeaders: true,
      headers: { default: storySource('odd'), first: null, even: storySource('even') },
    };
    const second = owner('second', {
      ...settings, startType: 'oddPage', pageNumbering: { start: 2, format: null },
    });
    const third = owner('third', { ...settings, pageNumbering: { start: 1, format: null } });
    const layout = paginate(owner('first', { ...settings, pageNumbering: { start: 2, format: null } }), [
      bodyBlock(0),
      { kind: 'begin-section', source: bodySource(10), section: second },
      bodyBlock(1),
      { kind: 'begin-section', source: bodySource(11), section: third },
      bodyBlock(2),
    ], new Map(), { storyObservations: stories });
    expect(layout.pages.map(page => page.parityBlank ? null : page.pageNumber.displayNumber))
      .toEqual([2, 3, null, 1]);
    expect(new Set(stories.map(s => [s.physicalPageIndex, s.storyInstance].join('/'))))
      .toEqual(new Set(['0/even', '1/odd', '3/odd']));
  });

  it('converges PAGE and NUMPAGES acquisition against final canonical page metadata', () => {
    const observations: PageFieldObservation[] = [];
    const layout = paginate(
      owner('section:fields'),
      [bodyBlock(0), bodyBlock(1)],
      new Map([[0, 60], [1, 60]]),
      { hasPaginationFields: true, fieldObservations: observations },
    );
    const finalPass = observations.filter(({ totalPages }) => totalPages === layout.pages.length);

    expect(layout.pages.map((page) => page.pageNumber.displayNumber)).toEqual([1, 2]);
    expect(finalPass).toEqual(expect.arrayContaining([
      expect.objectContaining({
        physicalPageIndex: 0,
        totalPages: 2,
        displayPageNumber: 1,
        pageNumberFormat: 'decimal',
      }),
      expect.objectContaining({
        physicalPageIndex: 1,
        totalPages: 2,
        displayPageNumber: 2,
        pageNumberFormat: 'decimal',
      }),
    ]));
  });

  it('retains an authored parity blank in physical order and NUMPAGES structure', () => {
    const observations: PageFieldObservation[] = [];
    const numberedOwner = owner('section:authored-parity', {
      pageNumbering: { start: 50, format: 'decimal' },
    });
    const layout = paginate(numberedOwner, [
      bodyBlock(0),
      {
        kind: 'authored-break',
        source: bodySource(1),
        break: 'page',
        parity: 'odd',
      },
      bodyBlock(2),
    ], new Map([[0, 20], [2, 20]]), {
      hasPaginationFields: true,
      fieldObservations: observations,
    });
    const finalPass = observations.filter(({ totalPages }) => totalPages === layout.pages.length);

    expect(layout.pages.map((page) => ({
      pageIndex: page.pageIndex,
      displayNumber: page.pageNumber.displayNumber,
      owner: page.sectionOccurrenceId,
      parityBlank: page.parityBlank,
    }))).toEqual([
      { pageIndex: 0, displayNumber: 50, owner: 'section:authored-parity', parityBlank: false },
      { pageIndex: 1, displayNumber: 51, owner: 'section:authored-parity', parityBlank: true },
      { pageIndex: 2, displayNumber: 52, owner: 'section:authored-parity', parityBlank: false },
    ]);
    expect(layout.pages[1]).toMatchObject({
      sectionRegions: [],
      layers: {
        roots: [],
        background: [],
        behindText: [],
        header: [],
        body: [],
        notes: [],
        front: [],
        footer: [],
      },
      readingOrder: [],
    });
    expect(layout.pages.map((page) => page.layers.body.map((node) => node.source.path[0])))
      .toEqual([[0], [], [2]]);
    expect(finalPass).toEqual(expect.arrayContaining([
      expect.objectContaining({ sourceIndex: 0, physicalPageIndex: 0, totalPages: 3 }),
      expect.objectContaining({ sourceIndex: 2, physicalPageIndex: 2, totalPages: 3 }),
    ]));
  });

  it('keeps selected page-number metadata immutable across keyed layout variants', () => {
    const heights = new Map([[0, 20]]);
    const services = createServices({ heights });
    const store = new LayoutVariantStore(
      services,
      { currentDateMs: 100 },
      (options: LayoutOptions) => paginateBody({
        source: { story: 'body', storyInstance: 'body', path: [] },
        initialSection: owner('section:variant', {
          pageNumbering: {
            start: options.currentDateMs === 100 ? 1 : 20,
            format: null,
          },
        }),
        sequence: [bodyBlock(0)],
      }, services, options),
    );
    const defaultPageNumber = store.defaultLayout.pages[0]!.pageNumber;
    const selected = store.selectPage({ currentDateMs: 200 }, 0);

    expect(defaultPageNumber.displayNumber).toBe(1);
    expect(selected.page.pageNumber.displayNumber).toBe(20);
    expect(store.defaultLayout.pages[0]!.pageNumber).toBe(defaultPageNumber);
    expect(Object.isFrozen(defaultPageNumber)).toBe(true);
    expect(Object.isFrozen(selected.page.pageNumber)).toBe(true);
  });

  it('separates continuous content numbering from the first owned story page', () => {
    const observations: StoryObservation[] = [];
    const outgoing = owner('section:outgoing', {
      headers: { default: storySource('outgoing-default'), first: null, even: null },
    });
    const incoming = owner('section:incoming', {
      startType: 'continuous',
      pageNumbering: { start: 50, format: null },
      titlePage: true,
      evenAndOddHeaders: true,
      headers: {
        default: storySource('incoming-default'),
        first: storySource('incoming-first'),
        even: storySource('incoming-even'),
      },
    });
    const layout = paginate(outgoing, [
      bodyBlock(0),
      { kind: 'begin-section', source: bodySource(10), section: incoming },
      bodyBlock(1),
      bodyBlock(2),
    ], new Map([[0, 20], [1, 60], [2, 30]]), { storyObservations: observations });

    expect(layout.pages.map((page) => page.pageNumber.displayNumber)).toEqual([1, 51]);
    expect(new Set(observations.map(({ physicalPageIndex, storyInstance }) => (
      `${physicalPageIndex}:${storyInstance}`
    )))).toEqual(new Set([
      '0:outgoing-default',
      '1:incoming-first',
    ]));
  });

  it('selects the even story from the resolved displayed page number', () => {
    const observations: StoryObservation[] = [];
    const layout = paginate(owner('section:even-story', {
      pageNumbering: { start: 2, format: null },
      evenAndOddHeaders: true,
      headers: {
        default: storySource('default'),
        first: null,
        even: storySource('even'),
      },
    }), [bodyBlock(0)], new Map([[0, 20]]), { storyObservations: observations });

    expect(layout.pages[0]!.pageNumber.displayNumber).toBe(2);
    expect(new Set(observations.map(({ storyInstance }) => storyInstance)))
      .toEqual(new Set(['even']));
  });
});
