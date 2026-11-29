import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ModelSource } from '@silurus/ooxml-core';

// Issue #1989 paints text whose parsed chain authors no colour in
// PowerPoint's hard default (black). Only slides from this package's own
// parser have that proven chain; a caller-supplied model source keeps the
// 0.89.7 theme or `defaultTextColor` fallback, so white default text on a dark
// slide does not turn invisible.
const rendered = vi.hoisted(() => ({ opts: [] as Array<{ parsedTextChain?: boolean; tableRowHeightRule?: string; tableCellTextColumns?: string; loneTabAtLeftStop?: boolean }> }));
vi.mock('./renderer', async (importOriginal) => ({
  ...await importOriginal<typeof import('./renderer')>(),
  renderSlideWithEmbeddedFonts: async (...args: unknown[]) => {
    rendered.opts.push(args[4] as { parsedTextChain?: boolean; tableRowHeightRule?: string; tableCellTextColumns?: string; loneTabAtLeftStop?: boolean });
  },
}));
const posted = vi.hoisted(() => ({ messages: [] as Array<Record<string, unknown>> }));
vi.mock('./render-worker-host', () => ({
  createRenderWorker: () => ({
    postMessage: (message: Record<string, unknown>) => { posted.messages.push(message); },
    addEventListener() {}, removeEventListener() {}, terminate() {},
  }),
}));
vi.mock('./font-requests', async (importOriginal) => ({
  ...await importOriginal<typeof import('./font-requests')>(),
  pptxSlideOfficeFontRequests: () => [],
}));

const { PptxPresentation } = await import('./presentation');

class SilentWorker {
  postMessage(): void {}
  addEventListener(): void {}
  removeEventListener(): void {}
  terminate(): void {}
}

const G = globalThis as Record<string, unknown>;
const ORIGINAL = { Worker: G.Worker, location: G.location, OffscreenCanvas: G.OffscreenCanvas };
afterEach(() => {
  G.Worker = ORIGINAL.Worker;
  G.location = ORIGINAL.location;
  G.OffscreenCanvas = ORIGINAL.OffscreenCanvas;
  rendered.opts = [];
  vi.restoreAllMocks();
});

type Internals = {
  _parse(): Promise<void>;
  _waitForSlide(): Promise<void>;
  _assertSlideIndex(): void;
  _officeRoutesForRequests(): Promise<{ routes: Map<string, string>; installed: Set<string> }>;
};

type Variant = 'parser' | 'model-source' | 'odp' | 'both';

const testSource = (): ModelSource<'pptx'> => ({ target: 'pptx', claim: () => true, beginLoad: () => ({
  module: { protocol: 'ooxml-model-source-module/v2', target: 'pptx', moduleUrl: 'https://example.test/source.mjs', config: {} },
  release: () => undefined,
}) });

const sourceOptions = (variant: Variant, source: ModelSource<'pptx'>) =>
  variant === 'model-source' ? { legacyPpt: source }
    : variant === 'odp' ? { odp: source }
      : variant === 'both' ? { legacyPpt: source, odp: source } : {};

async function renderOptionsFor(variant: Variant): Promise<{ parsedTextChain?: boolean; tableRowHeightRule?: string; tableCellTextColumns?: string; loneTabAtLeftStop?: boolean } | undefined> {
  G.Worker = SilentWorker;
  G.location = { href: 'http://localhost/' };
  const proto = PptxPresentation.prototype as unknown as Internals;
  vi.spyOn(proto, '_parse').mockImplementationOnce(async function (this: object) {
    Object.assign(this, {
      _preflight: {
        slideCount: 1, slideWidth: 914400, slideHeight: 914400,
        defaultTextColor: 'FFFFFF', majorFont: null, minorFont: null,
        hlinkColor: null, folHlinkColor: null, embeddedFonts: [], slides: [],
        fontPreloadNames: [],
      },
      _slides: { withSlide: (_index: number, use: (slide: object) => unknown) => use({}), clear: () => undefined },
    });
  });
  vi.spyOn(proto, '_waitForSlide').mockResolvedValue(undefined);
  vi.spyOn(proto, '_assertSlideIndex').mockReturnValue(undefined);
  vi.spyOn(proto, '_officeRoutesForRequests').mockResolvedValue({ routes: new Map(), installed: new Set() });
  const presentation = await PptxPresentation.load(new ArrayBuffer(0), sourceOptions(variant, testSource()));
  const canvas = { width: 0, height: 0 } as unknown as OffscreenCanvas;
  await presentation.renderSlide(canvas, 0, { width: 100, dpr: 1 });
  presentation.destroy();
  return rendered.opts.at(-1);
}

async function parsedTextChainFor(variant: 'parser' | 'model-source'): Promise<boolean | undefined> {
  return (await renderOptionsFor(variant))?.parsedTextChain;
}

describe('table row sizing provenance', () => {
  // Tables of a LoadOptions.odp source are sized fixedUnlessSlack even when
  // the provider's model omits TableElement.rowHeightRule; the policy
  // follows the source the application selected.
  it('sizes the tables of slides from the odp option fixedUnlessSlack, whatever they carry', async () => {
    expect((await renderOptionsFor('odp'))?.tableRowHeightRule).toBe('fixedUnlessSlack');
  });

  it('leaves slides from the parser and from other sources unmarked', async () => {
    expect((await renderOptionsFor('parser'))?.tableRowHeightRule).toBeUndefined();
    expect((await renderOptionsFor('model-source'))?.tableRowHeightRule).toBeUndefined();
  });

  it('follows the claiming option when one provider fills both', async () => {
    // legacyPpt claims first, so the load is a legacy one.
    expect((await renderOptionsFor('both'))?.tableRowHeightRule).toBeUndefined();
  });

  it.each([['odp', true], ['both', false], ['model-source', false]] as const)(
    'marks the render worker parse message for %s', async (variant, expected) => {
      G.Worker = SilentWorker;
      G.OffscreenCanvas = class {};
      G.location = { href: 'http://localhost/' };
      posted.messages = [];
      const proto = PptxPresentation.prototype as unknown as Internals;
      // The real parse posts through the presentation's (source-wired) worker.
      vi.spyOn(proto, '_parse').mockImplementationOnce(async function (this: { _worker: Worker }) {
        this._worker.postMessage({ kind: 'parse', id: 1, buffer: new ArrayBuffer(0) });
        Object.assign(this, {
          _preflight: { slideCount: 0, slideWidth: 914400, slideHeight: 914400, fontPreloadNames: [] },
        });
      });
      const presentation = await PptxPresentation.load(new ArrayBuffer(0),
        { mode: 'worker', ...sourceOptions(variant, testSource()) });
      presentation.destroy();
      const parse = posted.messages.find((message) => message.kind === 'parse');
      expect(parse?.source).toBeDefined();
      expect(parse?.tableRowHeightRule === 'fixedUnlessSlack').toBe(expected);
    },
  );
});

describe('table cell text-column provenance', () => {
  // PowerPoint lays a table cell out as one text column whatever its
  // bodyPr@numCol; that is a PPTX parser rule. A caller-supplied model
  // through legacyPpt or odp keeps its cells' authored columns.
  it('lays out the parser\'s table cells as one column', async () => {
    expect((await renderOptionsFor('parser'))?.tableCellTextColumns).toBe('single');
  });

  it.each(['model-source', 'odp', 'both'] as const)('keeps the authored columns for a %s load', async (variant) => {
    expect((await renderOptionsFor(variant))?.tableCellTextColumns).toBeUndefined();
  });
});

describe('lone-tab line break provenance', () => {
  // A tab that reaches its stop with no room after it stays alone on its
  // line for PPTX parser input only (pptx-021 slide 5, control9).
  it('enables the lone-tab break for the parser', async () => {
    expect((await renderOptionsFor('parser'))?.loneTabAtLeftStop).toBe(true);
  });

  it.each(['model-source', 'odp', 'both'] as const)('keeps the earlier tab partition for a %s load', async (variant) => {
    expect((await renderOptionsFor(variant))?.loneTabAtLeftStop).toBe(false);
  });
});

describe('parsed text-colour chain provenance', () => {
  it('marks slides from the built-in parser as a parsed chain', async () => {
    expect(await parsedTextChainFor('parser')).toBe(true);
  });

  it('keeps the 0.89.7 fallback for a caller-supplied model source', async () => {
    expect(await parsedTextChainFor('model-source')).toBe(false);
  });
});
