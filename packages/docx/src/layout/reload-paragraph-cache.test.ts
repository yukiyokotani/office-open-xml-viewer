import { DEFAULT_KINSOKU_RULES, resetBidiEngine } from '@silurus/ooxml-core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { ParagraphLayoutContext } from '../layout-context.js';
import { createLayoutServices } from '../layout-runtime.js';
import { layoutSourceStore } from '../layout-source-model-adapter.js';
import { paragraphAcquisitionInput } from '../parser-model.js';
import { compatProfile } from '../test-support/compat-environment.test-support.js';
import type { DocParagraph, DocRun, DocxDocumentModel } from '../types.js';
import { acquireParagraphResult } from './paragraph.js';
import type { ParagraphAcquisitionOptions } from './paragraph-acquisition-options.js';
import {
  attachReloadParagraphSession,
  MAX_RETAINED_BYTES,
  type ReloadParagraphSession,
  reloadParagraphCacheUsage,
  RETENTION_MS,
} from './reload-paragraph-cache.js';
import { createParagraphAcquisitionCacheServicesView } from './runtime-state.js';
import { snapshotFontMetrics } from './text.js';
import type { LayoutServices, SourceRef } from './types.js';

const source: SourceRef = { story: 'body', storyInstance: 'body', path: [0] };
const SETTLED_MS = 5_000;

const model = {
  section: {
    pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72,
    headerDistance: 36, footerDistance: 36, titlePage: false, evenAndOddHeaders: false,
  },
  body: [],
  headers: { default: null, first: null, even: null },
  footers: { default: null, first: null, even: null },
} as unknown as DocxDocumentModel;

type Face = Partial<FontFace>;

function fontSet(faces: Face[]): FontFaceSet {
  return { forEach: (visit: (face: Face) => void) => faces.forEach(visit) } as unknown as FontFaceSet;
}

const fontFamilyClasses = Object.freeze({});

/** One loaded document: its own services, canvas and paragraph cache. */
interface Loaded {
  readonly services: LayoutServices;
  readonly session: ReloadParagraphSession;
  readonly measureContext: CanvasRenderingContext2D;
  /** Texts its canvas has measured. */
  readonly measured: string[];
}

const loaded: Loaded[] = [];

function load(input: {
  faces?: Face[];
  ambient?: unknown[];
  serviceFacts?: unknown;
  usesReferenceEm?: (font: string) => boolean;
  charWidth?: number;
} = {}): Loaded {
  const measured: string[] = [];
  const measureContext = {
    font: '', letterSpacing: '0px', fontKerning: 'auto',
    measureText: (text: string) => {
      measured.push(text);
      return {
        width: [...text].length * (input.charWidth ?? 5),
        actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      };
    },
  } as unknown as CanvasRenderingContext2D;
  const services = createLayoutServices(model, { measureContext });
  const session = attachReloadParagraphSession({
    text: services.text,
    measureContext,
    fonts: fontSet(input.faces ?? []),
    ambient: () => input.ambient ?? [],
    serviceFacts: input.serviceFacts,
    usesReferenceEm: input.usesReferenceEm ?? (() => false),
  })!;
  const result = { services: createParagraphAcquisitionCacheServicesView(services), session, measureContext, measured };
  loaded.push(result);
  return result;
}

const run = (text: string, extra: object = {}): DocRun => ({
  type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false, fontSize: 10,
  color: null, fontFamily: 'Test Sans', isLink: false, background: null, vertAlign: null, hyperlink: null, ...extra,
} as DocRun);

const paragraphOf = (runs: DocRun[] = [run('Several words that are broken over a few lines of text')], extra: object = {}): DocParagraph => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0, spaceBefore: 0, spaceAfter: 0,
  lineSpacing: null, numbering: null, tabStops: [], runs, ...extra,
} as DocParagraph);

const baseContext: ParagraphLayoutContext = {
  lineGrid: { active: false, pitchPt: null },
  characterGrid: { active: false, kind: null, pitchPt: null, deltaPt: 0 },
  rightIndentGrid: { pitchPt: null, paragraphAllowsAdjustment: true },
  physicalIndentLeftPt: 0, physicalIndentRightPt: 0, firstIndentPt: 0, lineSpacing: null,
  spaceBeforePt: 0, spaceAfterPt: 0, baseRtl: false, isJustified: false, stretchLastLine: false,
  tabStops: [], hasRuby: false, hasEastAsianText: false, kinsoku: DEFAULT_KINSOKU_RULES, defaultTabPt: 36,
};
const lineGrid: Partial<ParagraphLayoutContext> = { lineGrid: { active: true, pitchPt: 18 } };

interface Variation {
  context?: Partial<ParagraphLayoutContext>;
  placement?: Partial<ParagraphAcquisitionOptions['placement']>;
  environment?: Partial<ParagraphAcquisitionOptions['environment']>;
  options?: Partial<ParagraphAcquisitionOptions>;
}

function optionsOf(document: Loaded, variation: Variation = {}): ParagraphAcquisitionOptions {
  const at = variation.options?.source ?? source;
  return {
    id: 'paragraph:0', source: at, flowDomainId: 'body:page:0:column:0', ordinaryFlow: true,
    context: { ...baseContext, ...variation.context },
    placement: {
      startYPt: 72, paragraphXPt: 72, availableWidthPt: 100, maximumYPt: 720, suppressSpaceBefore: false,
      ...variation.placement,
    },
    measurer: { context: document.measureContext, fontFamilyClasses },
    environment: {
      pageIndex: 0, totalPages: 1, displayPageNumber: 1, pageNumberFormat: 'decimal', currentDateMs: 100,
      noteNumbers: new Map(), pageWritingMode: 'horizontal-tb', documentHasEastAsianText: false,
      layoutServices: document.services, ...variation.environment,
    },
    exclusions: [], paragraphBorderEdges: { top: 'top', bottom: 'bottom' }, trailingExtentPt: 0,
    ...variation.options,
  };
}

function acquire(document: Loaded, paragraph: DocParagraph, variation: Variation = {}) {
  const options = optionsOf(document, variation);
  return acquireParagraphResult(paragraphAcquisitionInput(paragraph, options.source), options);
}

/** Whether the paragraph text was measured since `from`. */
const measuredWords = (document: Loaded, from = 0): boolean =>
  document.measured.slice(from).some((text) => text.includes('words'));

/** What a document that shares nothing makes of it. */
function uncached(paragraph: DocParagraph, variation?: Variation): string {
  const measureContext = load().measureContext;
  const services = createParagraphAcquisitionCacheServicesView(createLayoutServices(model, { measureContext }));
  return JSON.stringify(acquire({ services, measureContext, measured: [], session: undefined! }, paragraph, variation).layout);
}

beforeEach(() => { vi.useFakeTimers(); });

afterEach(() => {
  for (const document of loaded.splice(0)) document.session.release();
  vi.advanceTimersByTime(SETTLED_MS + RETENTION_MS + 1);
  expect(reloadParagraphCacheUsage()).toEqual({ paragraphs: 0, bytes: 0 });
  vi.useRealTimers();
  resetBidiEngine();
});

describe('reuse of paragraph measurements by the next document', () => {
  it('measures nothing again, wherever the paragraph moved', () => {
    acquire(load(), paragraphOf());
    const next = load();
    const same = acquire(next, paragraphOf());
    const moved = acquire(next, paragraphOf(), {
      placement: { startYPt: 300 }, options: { id: 'paragraph:4', source: { ...source, path: [4] } },
    });
    expect(measuredWords(next)).toBe(false);
    expect(JSON.stringify(same.layout)).toBe(uncached(paragraphOf()));
    expect(moved.layout.lines[0]!.bounds.yPt).toBeGreaterThan(same.layout.lines[0]!.bounds.yPt);
  });

  it('reuses a paragraph with a tab, whose measured tab can lay out a character', () => {
    const tabbed = () => paragraphOf([run('Several words that\tare broken over a few lines of text')]);
    acquire(load(), tabbed());
    const next = load();
    const result = acquire(next, tabbed(), { placement: { startYPt: 200 } });
    expect(measuredWords(next)).toBe(false);
    expect(JSON.stringify(result.layout)).toBe(uncached(tabbed(), { placement: { startYPt: 200 } }));
  });

  it('reuses a paragraph on a line grid only at the same place', () => {
    acquire(load(), paragraphOf(), { context: lineGrid });
    const next = load();
    acquire(next, paragraphOf(), { context: lineGrid });
    expect(measuredWords(next)).toBe(false);
    acquire(next, paragraphOf(), { context: lineGrid, placement: { startYPt: 73 } });
    expect(measuredWords(next)).toBe(true);
  });

  const stale: Record<string, readonly [Variation, Variation]> = {
    'the available width': [{}, { placement: { availableWidthPt: 101 } }],
    'the horizontal position': [{}, { placement: { paragraphXPt: 73 } }],
    'the line grid': [{}, { context: lineGrid }],
    'the line pitch': [{ context: lineGrid }, { context: { lineGrid: { active: true, pitchPt: 19 } } }],
    'an indent': [{}, { context: { firstIndentPt: 12 } }],
    justification: [{}, { context: { isJustified: true } }],
    'line spacing': [{}, { context: { lineSpacing: { value: 2, rule: 'auto' } } }],
    'line break rules': [{}, { context: { kinsoku: { ...DEFAULT_KINSOKU_RULES, lineStartForbidden: new Set([0x77]) } } }],
    'the default tab': [{}, { context: { defaultTabPt: 35 } }],
    'the compatibility mode': [
      { environment: { compat: compatProfile({ compatibilityMode: 14 }) } },
      { environment: { compat: compatProfile({ compatibilityMode: 15 }) } },
    ],
    'installed fonts': [{}, { environment: { resolvedLocalFonts: new Map([['a', 'b']]) as never } }],
    'East Asian text elsewhere': [{}, { environment: { documentHasEastAsianText: true } }],
    'the character spacing control': [{}, { environment: { characterSpacingControl: 'compressPunctuation' } }],
    'an environment fact this file does not know': [{}, { environment: { laterAddition: 1 } as never }],
    'an option this file does not know': [{}, { options: { laterAddition: 1 } as never }],
    'the story': [{}, { options: { source: { story: 'header', storyInstance: 'header1', path: [0] } } }],
    'a frame group': [{}, { options: { frameGroupMember: true } }],
  };
  for (const [name, [before, after]] of Object.entries(stale)) {
    it(`does not reuse it when ${name} changed`, () => {
      acquire(load(), paragraphOf(), before);
      const next = load();
      acquire(next, paragraphOf(), after);
      expect(measuredWords(next)).toBe(true);
    });
  }

  it("keys the line break tables of a document's sealed settings, not that it has some", () => {
    const tables = (noLineBreaksBefore?: string): Partial<ParagraphLayoutContext> => {
      const { kinsoku, establishedKinsoku } = layoutSourceStore({
        ...model,
        settings: { noLineBreaksBefore },
      } as unknown as DocxDocumentModel).documentLayoutSettings;
      return { kinsoku, established: { kinsoku: establishedKinsoku!.kinsoku } };
    };
    acquire(load(), paragraphOf(), { context: tables() });
    const same = load();
    acquire(same, paragraphOf(), { context: tables() });
    expect(measuredWords(same)).toBe(false);
    // No line may begin with "a": "that" goes to the next line with "are".
    const custom = load();
    const result = acquire(custom, paragraphOf(), { context: tables('a') });
    expect(measuredWords(custom)).toBe(true);
    expect(JSON.stringify(result.layout)).toBe(uncached(paragraphOf(), { context: tables('a') }));
    expect(JSON.stringify(result.layout)).not.toBe(uncached(paragraphOf(), { context: tables() }));
    // The rules a document falls back to are a part of the context's own.
    const fallback = load();
    acquire(fallback, paragraphOf(), { context: { ...tables(), established: tables('a').established } });
    expect(measuredWords(fallback)).toBe(true);
  });

  it('reuses a paragraph under the font metrics of a document, which carry a brand', () => {
    const metrics = (lineHeightRatio: number): Variation => ({
      environment: { resolvedLocalFonts: snapshotFontMetrics({ 'other sans': { family: 'Other Sans', lineHeightRatio } }) },
    });
    acquire(load(), paragraphOf(), metrics(1.2));
    const same = load();
    acquire(same, paragraphOf(), metrics(1.2));
    expect(measuredWords(same)).toBe(false);
    const other = load();
    acquire(other, paragraphOf(), metrics(1.3));
    expect(measuredWords(other)).toBe(true);
  });

  it('measures a paragraph whose context hides a property from the walk', () => {
    const hidden = (value: number) => ({
      context: { laterAddition: Object.defineProperty({}, 'value', { value }) } as never,
    });
    acquire(load(), paragraphOf(), hidden(1));
    const next = load();
    acquire(next, paragraphOf(), hidden(2));
    expect(measuredWords(next)).toBe(true);
  });

  it('does not reuse it when its own content or formatting changed', () => {
    acquire(load(), paragraphOf());
    for (const changed of [
      paragraphOf([run('Several words that are broken over a few lines of texts')]),
      paragraphOf([run('Several words that are broken over a few lines of text', { bold: true })]),
      paragraphOf([run('Several words that are broken over a few lines of text', { fontFamily: 'Other Sans' })]),
      paragraphOf([run('Several words that are broken over a few lines of text', { langs: { val: 'de-de' } })]),
      paragraphOf(undefined, { spaceAfter: 6 }),
    ]) {
      const next = load();
      acquire(next, changed);
      expect(measuredWords(next)).toBe(true);
    }
  });

  it('keys what only a paragraph repeats: the anchors its page collides with', () => {
    const collision = (yPt: number) => ({ context: lineGrid, options: { anchorCollisions: [{
      occurrenceId: 'a', bounds: { xPt: 0, yPt, widthPt: 1, heightPt: 1 },
    }] as never } });
    acquire(load(), paragraphOf(), collision(1));
    const next = load();
    const result = acquire(next, paragraphOf(), collision(2));
    expect(measuredWords(next)).toBe(true);
    expect(JSON.stringify(result.layout)).toBe(uncached(paragraphOf(), collision(2)));
  });

  it('keys page facts only for a field and note numbers only for a reference', () => {
    const field = () => paragraphOf([run('Several words '), {
      ...run(''), type: 'field', fieldType: 'page', instruction: 'PAGE', fallbackText: '1',
    } as unknown as DocRun]);
    const note = () => paragraphOf([run('Several words '), run('1', { noteRef: { kind: 'footnote', id: '2' } })]);
    const page = { environment: { pageIndex: 6, displayPageNumber: 7 } };
    const numbers = { environment: { noteNumbers: new Map([['footnote:2', 5]]) } };
    const first = load();
    for (const paragraph of [paragraphOf(), field(), note()]) acquire(first, paragraph);
    const reuses = (paragraph: DocParagraph, variation: Variation) => {
      const next = load();
      acquire(next, paragraph, variation);
      return !measuredWords(next);
    };
    expect(reuses(paragraphOf(), page)).toBe(true);
    expect(reuses(paragraphOf(), numbers)).toBe(true);
    expect(reuses(field(), page)).toBe(false);
    expect(reuses(field(), {})).toBe(true);
    expect(reuses(note(), numbers)).toBe(false);
    expect(reuses(note(), {})).toBe(true);
  });

  it('writes the number formats of all notes once, not once for every note', () => {
    let visited = 0;
    class Formats extends Map<string, string> {
      override *[Symbol.iterator]() { for (const entry of super.entries()) { visited++; yield entry; } return undefined; }
    }
    const note = (index: number) => paragraphOf([run(`Several words ${index} `), run('1', { noteRef: { kind: 'footnote', id: '2' } })]);
    const formats = (format = 'decimal') => new Formats(Array.from({ length: 50 }, (_, index) => [`footnote:${index}`, format]));
    // As every note story does: a numbering of its own around the same formats.
    const open = (all: Formats, own: object = {}) => {
      const document = load();
      for (let index = 0; index < 50; index++) {
        acquire(document, note(index), { environment: { noteNumbering: {
          footnote: { format: 'decimal', start: 1, ...own }, endnote: { format: 'lowerRoman', start: 1 }, formats: all,
        } } as never });
      }
      vi.advanceTimersByTime(SETTLED_MS);
      return document;
    };
    open(formats());
    expect(visited).toBe(50);
    expect(measuredWords(open(formats()))).toBe(false);
    expect(visited).toBe(100);
    expect(measuredWords(open(formats('lowerRoman')))).toBe(true);
    expect(measuredWords(open(formats(), { format: 'upperRoman' }))).toBe(true);
  });

  it('keeps nothing whose key it cannot complete', () => {
    const first = load();
    acquire(first, paragraphOf(), { environment: { showTrackedChanges: true } });
    acquire(first, paragraphOf(), { environment: { verticalFrameLines: true } as never });
    acquire(first, paragraphOf(), { environment: { unknown: () => 1 } as never });
    acquire(first, paragraphOf([run('words'), { type: 'image', imagePath: 'a.png', mimeType: 'image/png', widthPt: 5, heightPt: 5 } as never]));
    acquire(first, paragraphOf(), { options: { exclusions: [{
      id: 'f', wrap: 'square', polygon: [], bounds: { xPt: 72, yPt: 72, widthPt: 20, heightPt: 20 },
    }] as never } });
    vi.advanceTimersByTime(SETTLED_MS);
    expect(reloadParagraphCacheUsage().paragraphs).toBe(0);
  });

  it('measures a paragraph whose input has a cycle or a value it cannot write down', () => {
    const cycle: { self?: unknown } = {};
    cycle.self = [cycle, cycle];
    for (const [paragraph, variation] of [
      [paragraphOf(), { options: { laterAddition: cycle } as never }],
      [paragraphOf(), { environment: { laterAddition: cycle } as never }],
      [paragraphOf(undefined, { laterAddition: new Date(0) }), {}],
    ] as const) {
      acquire(load(), paragraphOf());
      acquire(load(), paragraph, variation);
      const next = load();
      acquire(next, paragraph, variation);
      expect(measuredWords(next)).toBe(true);
    }
  });

  it('tells apart the maps and sets of a paragraph', () => {
    acquire(load(), paragraphOf(undefined, { laterAddition: new Map([['a', 1]]) }));
    const next = load();
    acquire(next, paragraphOf(undefined, { laterAddition: new Map([['a', 2]]) }));
    expect(measuredWords(next)).toBe(true);
  });

  it('separates services and the faces of the page', () => {
    const face: Face = { family: 'Test Sans', status: 'loaded', weight: '400', style: 'normal' };
    acquire(load({ faces: [face] }), paragraphOf());
    const reuses = (input: Parameters<typeof load>[0]) => {
      const next = load(input);
      acquire(next, paragraphOf());
      return !measuredWords(next);
    };
    expect(reuses({ faces: [face] })).toBe(true);
    // Another face under the same name and descriptors, as a page that swaps
    // its web font registers.
    expect(reuses({ faces: [{ ...face }] })).toBe(false);
    expect(reuses({ faces: [] })).toBe(false);
    expect(reuses({ faces: [face], serviceFacts: ['other'] })).toBe(false);
    expect(reuses({ faces: [face], ambient: ['ja'] })).toBe(false);
    // The library's private faces are named by the route that uses them.
    expect(reuses({ faces: [face, { family: '__ooxml_docx_embedded_0_0', status: 'loaded' }] })).toBe(true);
  });

  it('stops for a document during which a font of the page finished loading', () => {
    const face: Face = { family: 'Test Sans', status: 'loading', weight: '400', style: 'normal' };
    acquire(load({ faces: [face] }), paragraphOf());
    const next = load({ faces: [face] });
    vi.advanceTimersByTime(SETTLED_MS);
    const { paragraphs } = reloadParagraphCacheUsage();
    return Promise.resolve().then(() => {
      Object.assign(face, { status: 'loaded' });
      acquire(next, paragraphOf());
      acquire(next, paragraphOf([run('Other words')]));
      expect(measuredWords(next)).toBe(true);
      vi.advanceTimersByTime(SETTLED_MS);
      expect(reloadParagraphCacheUsage().paragraphs).toBe(paragraphs);
      // A document made after the load keeps and reuses again.
      acquire(load({ faces: [face] }), paragraphOf());
      const later = load({ faces: [face] });
      acquire(later, paragraphOf());
      expect(measuredWords(later)).toBe(false);
    });
  });

  it('keeps nothing measured while a descriptor of a page face was rewritten', () => {
    const face = { family: 'Host', status: 'loaded', ascentOverride: 'normal' } as Face & { ascentOverride: string };
    const first = load({ faces: [face] });
    acquire(first, paragraphOf());
    face.ascentOverride = '50%';
    vi.advanceTimersByTime(SETTLED_MS);
    expect(reloadParagraphCacheUsage().paragraphs).toBe(0);
  });

  it('reuses nothing once a descriptor of a page face was rewritten during the load', async () => {
    const face = { family: 'Host', status: 'loaded', unicodeRange: 'U+0-10FFFF' } as Face & { unicodeRange: string };
    const paragraphs = [paragraphOf(), paragraphOf([run('More words')]), paragraphOf([run('Last words')])] as const;
    const first = load({ faces: [face] });
    for (const paragraph of paragraphs) acquire(first, paragraph);
    const next = load({ faces: [face] });
    acquire(next, paragraphs[0]);
    await Promise.resolve();
    acquire(next, paragraphs[1]);
    expect(measuredWords(next)).toBe(false);
    await Promise.resolve();
    face.unicodeRange = 'U+41';
    acquire(next, paragraphs[2]);
    expect(measuredWords(next)).toBe(true);
  });

  it('reads no descriptor again for a document that shares only the content of a paragraph', async () => {
    let reads = 0;
    const face = { family: 'Host', status: 'loaded', get unicodeRange() { reads++; return 'U+0-10FFFF'; } } as Face;
    acquire(load({ faces: [face] }), paragraphOf());
    const next = load({ faces: [face], serviceFacts: ['other'] });
    const opened = reads;
    acquire(next, paragraphOf());
    await Promise.resolve();
    acquire(next, paragraphOf());
    expect(reads).toBe(opened);
  });

  it('keeps nothing while another document is being laid out, and leaves no timer behind', () => {
    const now = vi.spyOn(performance, 'now');
    let clock = 0;
    now.mockImplementation(() => clock += 3);
    const first = load();
    for (let index = 0; index < 100; index++) acquire(first, paragraphOf([run(`words ${index}`)]));
    first.session.noteReferenceFont('10px Test Sans');
    const next = load();
    const { paragraphs } = reloadParagraphCacheUsage();
    for (let turn = 0; turn < 20; turn++) {
      acquire(next, paragraphOf([run(`other ${turn}`)]));
      vi.advanceTimersByTime(100);
    }
    expect(reloadParagraphCacheUsage().paragraphs).toBe(paragraphs);
    first.session.discardNoted();
    next.session.discardNoted();
    expect(vi.getTimerCount()).toBe(0);
    now.mockRestore();
  });

  it('decides the reference em again for every shorthand a result depends on', () => {
    const first = load();
    first.session.noteReferenceFont('10px Test Sans');
    acquire(first, paragraphOf());
    const asked: string[] = [];
    const next = load({ usesReferenceEm: (font) => { asked.push(font); return true; } });
    acquire(next, paragraphOf());
    expect(asked).toEqual(['10px Test Sans']);
    expect(measuredWords(next)).toBe(false);
    // Noted by a document that is open at the same time.
    first.session.noteReferenceFont('12px Test Sans');
    acquire(first, paragraphOf([run('More words')]));
    vi.advanceTimersByTime(SETTLED_MS);
    acquire(next, paragraphOf([run('More words')]));
    expect(asked).toEqual(['10px Test Sans', '10px Test Sans', '12px Test Sans']);
    const differs = load({ usesReferenceEm: () => false });
    acquire(differs, paragraphOf());
    expect(measuredWords(differs)).toBe(true);
  });

  it('keeps plain data only, bound to no document', () => {
    const first = load();
    acquire(first, paragraphOf());
    const next = load();
    const moved = acquire(next, paragraphOf(), { placement: { startYPt: 90 } });
    for (const line of moved.measured.lines) {
      for (const segment of line.layout.segments!) {
        if ('text' in segment && segment.textShapeRequest) expect(segment.textLayoutService).toBe(next.services.text);
      }
    }
  });

  it('does its work after the load, and forgets a while after the document', () => {
    const first = load();
    acquire(first, paragraphOf());
    expect(reloadParagraphCacheUsage().paragraphs).toBe(0);
    vi.advanceTimersByTime(10 * RETENTION_MS);
    expect(reloadParagraphCacheUsage().paragraphs).toBe(1);
    first.session.release();
    // A second destroy() starts no other time.
    vi.advanceTimersByTime(RETENTION_MS - 1);
    first.session.release();
    expect(reloadParagraphCacheUsage().paragraphs).toBe(1);
    vi.advanceTimersByTime(1);
    expect(reloadParagraphCacheUsage()).toEqual({ paragraphs: 0, bytes: 0 });
  });

  it('forgets a closed document while another stays open, except what that one used', () => {
    const shared = () => paragraphOf([run('Shared words')]);
    const first = load();
    acquire(first, shared());
    acquire(first, paragraphOf());
    const open = load();
    acquire(open, shared());
    acquire(open, paragraphOf([run('Own words')]));
    vi.advanceTimersByTime(SETTLED_MS);
    expect(reloadParagraphCacheUsage().paragraphs).toBe(3);
    first.session.release();
    vi.advanceTimersByTime(RETENTION_MS - 1);
    // Reopened within the time: found, and its own from here on.
    const again = load();
    acquire(again, paragraphOf());
    expect(measuredWords(again)).toBe(false);
    vi.advanceTimersByTime(RETENTION_MS);
    expect(reloadParagraphCacheUsage().paragraphs).toBe(3);
    again.session.release();
    vi.advanceTimersByTime(RETENTION_MS);
    expect(reloadParagraphCacheUsage().paragraphs).toBe(2);
    const last = load();
    acquire(last, shared());
    acquire(last, paragraphOf([run('Own words')]));
    expect(measuredWords(last)).toBe(false);
  });

  it('drops what a destroyed document still had to keep when its time is over', () => {
    const now = vi.spyOn(performance, 'now');
    // Every reading of the clock ends a slice, as slow as a throttled tab.
    let clock = 0;
    now.mockImplementation(() => clock += 1_000);
    const first = load();
    for (let index = 0; index < 60; index++) acquire(first, paragraphOf([run(`words ${index}`)]));
    first.session.release();
    acquire(first, paragraphOf([run('words after the end')]));
    vi.setSystemTime(Date.now());
    vi.advanceTimersByTime(RETENTION_MS + 1);
    now.mockRestore();
    vi.advanceTimersByTime(10 * RETENTION_MS);
    expect(reloadParagraphCacheUsage()).toEqual({ paragraphs: 0, bytes: 0 });
  });

  it('drops what a destroyed document noted once another one is laid out', () => {
    const now = vi.spyOn(performance, 'now');
    // One paragraph is kept in a slice.
    let clock = 0;
    now.mockImplementation(() => clock += 3);
    for (const releasedFirst of [true, false]) {
      const first = load();
      for (let index = 0; index < 60; index++) acquire(first, paragraphOf([run(`${releasedFirst} words ${index}`)]));
      if (releasedFirst) first.session.release();
      const next = load();
      const { paragraphs } = reloadParagraphCacheUsage();
      first.session.release();
      for (let turn = 0; turn < 5; turn++) {
        acquire(next, paragraphOf([run(`${releasedFirst} other ${turn}`)]));
        vi.advanceTimersByTime(200);
      }
      vi.advanceTimersByTime(SETTLED_MS);
      expect(reloadParagraphCacheUsage().paragraphs).toBe(paragraphs + 5);
    }
    now.mockRestore();
  });

  it('counts the shorthands it keeps for the reference em, and drops them with the rest', () => {
    const fonts = Array.from({ length: 100 }, (_, index) => `10px ${'x'.repeat(10_000)}${index}`);
    let most = 0;
    for (let round = 0; round < 12; round++) {
      const document = load({ serviceFacts: round, usesReferenceEm: () => true });
      for (const font of fonts) document.session.noteReferenceFont(font);
      const before = reloadParagraphCacheUsage().bytes;
      acquire(document, paragraphOf());
      vi.advanceTimersByTime(SETTLED_MS);
      const { bytes } = reloadParagraphCacheUsage();
      if (round === 0) expect(bytes - before).toBeGreaterThan(1_000_000);
      most = Math.max(most, bytes);
    }
    // Twelve such sets are 12 MB, more than the quarter that facts may take.
    expect(most).toBeLessThan(MAX_RETAINED_BYTES / 4 + 500_000);
  });

  it('does not run the numbers of two facts together', async () => {
    // A module of its own, so that the numbers are known: services 1 with
    // classes 22 and services 12 with classes 2 differ.
    vi.resetModules();
    const own = await import('./reload-paragraph-cache.js');
    const { attestEngineOwnedServiceComponent } = await import('./plain-data.js');
    const base = load();
    attestEngineOwnedServiceComponent(base.services.text);
    const paragraph = paragraphAcquisitionInput(paragraphOf(), source);
    const open = (facts: unknown) => own.attachReloadParagraphSession({
      text: base.services.text, measureContext: base.measureContext, fonts: fontSet([]), ambient: () => [],
      serviceFacts: facts, usesReferenceEm: () => true,
    })!;
    const optionsWith = (classes: object) => ({
      id: 'p', source, flowDomainId: 'f', ordinaryFlow: true, context: baseContext, exclusions: [],
      placement: { startYPt: 1, paragraphXPt: 1, availableWidthPt: 100, maximumYPt: 700, suppressSpaceBefore: false },
      measurer: { context: base.measureContext, fontFamilyClasses: classes },
      environment: { layoutServices: base.services },
    }) as unknown as ParagraphAcquisitionOptions;
    const result = acquire(base, paragraphOf());
    const keep = (session: ReloadParagraphSession, classes: object) => {
      session.record(paragraph, optionsWith(classes), true, undefined, undefined, result);
      vi.advanceTimersByTime(SETTLED_MS);
    };
    const shared = { family: 'shared' };
    const sessions = [open(0)];
    keep(sessions[0]!, shared);
    // A round uses up one number for its services and two for its classes, so
    // that both reach every remainder.
    for (let round = 1; round <= 30; round++) {
      const later = open(round);
      sessions.push(later);
      keep(later, shared);
      for (const family of [`${round}a`, `${round}b`]) {
        expect(sessions[0]!.find(paragraph, optionsWith({ family }), true)?.placed, family).toBeUndefined();
      }
    }
    for (const session of sessions) session.release();
    vi.advanceTimersByTime(RETENTION_MS);
  });

  it('counts once what the parts of one result share', () => {
    const facts = Array.from({ length: 1000 }, (_, index) => index);
    const bytesOf = (part: () => number[]): number => {
      const document = load();
      const before = reloadParagraphCacheUsage().bytes;
      const lines = Array.from({ length: 40 }, () => ({ layout: { segments: [], part: part() } }));
      document.session.record(paragraphAcquisitionInput(paragraphOf([run(String(before))]), source),
        optionsOf(document), true, undefined, undefined, { measured: { lines } } as never);
      vi.advanceTimersByTime(SETTLED_MS);
      return reloadParagraphCacheUsage().bytes - before;
    };
    expect(bytesOf(() => facts) * 10).toBeLessThan(bytesOf(() => [...facts]));
  });

  it('stays within its size, half of it for one document, and prefers the document in use', () => {
    const link = 'x'.repeat(MAX_RETAINED_BYTES / 20);
    const open = (name: string) => {
      const document = load();
      for (let index = 0; index < 40; index++) acquire(document, paragraphOf([run(`${name} ${index}`, { hyperlink: link })]));
      vi.advanceTimersByTime(SETTLED_MS);
      return reloadParagraphCacheUsage();
    };
    const { bytes, paragraphs } = open('first');
    expect(paragraphs).toBeLessThan(20);
    expect(bytes).toBeLessThanOrEqual(MAX_RETAINED_BYTES / 2);
    // The next long document takes the rest, and room from the older one.
    for (const name of ['second', 'third']) {
      expect(open(name).bytes).toBeGreaterThan(MAX_RETAINED_BYTES / 2);
      expect(reloadParagraphCacheUsage().bytes).toBeLessThanOrEqual(MAX_RETAINED_BYTES);
    }
    const next = load();
    acquire(next, paragraphOf([run('third 0', { hyperlink: link })]));
    expect(measuredWords(next)).toBe(false);
    expect(next.measured.some((text) => text.includes('third'))).toBe(false);
    acquire(next, paragraphOf([run('first 0', { hyperlink: link })]));
    expect(next.measured.some((text) => text.includes('first'))).toBe(true);
  });
});
