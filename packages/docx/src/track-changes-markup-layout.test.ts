import { describe, it, expect } from 'vitest';
import type {
  BodyElement, DocParagraph, DocxTextRun, DocxDocumentModel, RunRevision, SectionProps,
} from './types';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { DeepReadonly, DocumentLayout, PaintNode, TextPlacement } from './layout/types.js';
import { WORD_TRACK_CHANGE_AUTHOR_COLORS } from './layout/paint-compatibility.js';
import {
  bodyLayoutKernelOf,
  createFieldAcquisitionServicesView,
  createParagraphAcquisitionCacheServicesView,
  layoutSourceStoreOf,
} from './layout/runtime-state.js';

// ECMA-376 §17.13.5 markup view rendering (`word-track-change-decoration` +
// `word-track-change-author-palette` + `word-track-change-bar`): insertions
// are underlined and deletions struck through, moved-in/moved-away text gets
// the double variant of the same line, both in the stable per-author colour
// (first appearance in document run order indexes the eight-colour palette),
// and every line containing revision content gets a vertical change bar in
// the left page margin. The default final-view variant carries none of this.

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, fillText() {}, strokeText() {}, beginPath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fillRect() {}, drawImage() {},
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    letterSpacing: '0px',
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

(globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class {
  getContext() { return makeCtx(); }
};

type DocRun = DocParagraph['runs'][number];
function textRun(text: string, revision?: RunRevision): DocRun {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
    ...(revision ? { revision } : {}),
  } as unknown as DocxTextRun;
  return { type: 'text', ...run } as DocRun;
}
function para(...runs: DocRun[]): BodyElement {
  const p: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs,
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics', widowControl: false,
  } as unknown as DocParagraph;
  return { type: 'paragraph', ...p } as BodyElement;
}

function doc(body: BodyElement[]): DocxDocumentModel {
  const section: SectionProps = {
    pageWidth: 600, pageHeight: 400,
    marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
  } as SectionProps;
  return {
    section, body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: {},
  } as unknown as DocxDocumentModel;
}

function revisionDoc(): DocxDocumentModel {
  return doc([
    para(
      textRun('kept '),
      textRun('added', { kind: 'insertion', author: 'Alice' }),
      textRun('gone', { kind: 'deletion', author: 'Bob' }),
      textRun('moved-away', { kind: 'moveFrom', author: 'Bob' }),
      textRun('moved-in', { kind: 'moveTo', author: 'Bob' }),
    ),
    para(textRun('plain paragraph')),
  ]);
}

function layoutOf(model: DocxDocumentModel, showTrackedChanges?: boolean): DeepReadonly<DocumentLayout> {
  return layoutDocument(
    model,
    createLayoutServices(model, { measureContext: makeCtx() }),
    { currentDateMs: 0, ...(showTrackedChanges === undefined ? {} : { showTrackedChanges }) },
  ) as DeepReadonly<DocumentLayout>;
}

function textPlacements(layout: DeepReadonly<DocumentLayout>): DeepReadonly<TextPlacement>[] {
  return layout.pages.flatMap((page) =>
    page.layers.body.flatMap((node) => node.kind === 'paragraph'
      ? node.lines.flatMap((line) =>
          line.placements.filter((placement) => placement.kind === 'text'))
      : [])) as DeepReadonly<TextPlacement>[];
}

function placementByText(layout: DeepReadonly<DocumentLayout>, text: string): DeepReadonly<TextPlacement> {
  const placement = textPlacements(layout).find((candidate) => candidate.text === text);
  if (!placement) throw new Error(`No text placement "${text}"`);
  return placement;
}

const [ALICE_COLOR, BOB_COLOR] = WORD_TRACK_CHANGE_AUTHOR_COLORS;

function storyRevisionDoc(story: 'header' | 'footer'): DocxDocumentModel {
  const model = doc([
    para(textRun('first page')),
    { type: 'pageBreak' } as BodyElement,
    para(textRun('second page')),
  ]);
  model[story === 'header' ? 'headers' : 'footers'].default = {
    body: [
      para(textRun('Alice', { kind: 'insertion', author: 'Alice' })),
      para({
        ...textRun('', { kind: 'insertion', author: 'Bob' }),
        type: 'field', fieldType: 'numPages', instruction: 'NUMPAGES', fallbackText: '1',
      } as DocRun),
    ],
  };
  return model;
}

function revisionUnderlines(nodes: readonly DeepReadonly<PaintNode>[]) {
  return nodes.flatMap(node => node.kind === 'paragraph'
    ? node.lines.flatMap(line => line.placements.flatMap(placement => placement.kind === 'text'
      ? [{ text: placement.text, decorations: placement.decorations.map(({ kind, color }) => ({ kind, color })) }]
      : []))
    : []);
}

describe('story revision colours across paragraph acquisition passes', () => {
  it('registers the text-only header author again when a fresh session resolves NUMPAGES 1 → 2', () => {
    const model = storyRevisionDoc('header');
    const services = createParagraphAcquisitionCacheServicesView(
      createLayoutServices(model, { measureContext: makeCtx() }),
    );
    const section = layoutSourceStoreOf(services)!.bodyLayoutInput.initialSection.context;
    const bounds = { xPt: 20, yPt: 0, widthPt: 560, heightPt: 400 };
    const atTotal = (totalPages: number) => {
      const view = createFieldAcquisitionServicesView(services, { totalPages });
      const session = bodyLayoutKernelOf(view)!.openBodyLayoutSession({
        source: { story: 'body', storyInstance: 'body', path: [] },
        section,
        initialLocation: {
          pageIndex: 0, columnIndex: 0, flowDomainId: 'body:page:0:column:0',
          section, cursorPt: { xPt: 20, yPt: 20 }, availableBounds: bounds,
        },
      }, view, { currentDateMs: 0, showTrackedChanges: true });
      return session.layoutStory!({
        source: { story: 'header', storyInstance: 'default', path: [] },
        pageIndex: 0, section,
        container: { id: 'header:default:page:0', kind: 'header', bounds },
      });
    };

    // Both authors live outside the resolver's eager main-story walk. The
    // first paragraph must register Alice even though only Bob reads NUMPAGES.
    expect(revisionUnderlines(atTotal(1).blocks)).toEqual([
      { text: 'Alice', decorations: [{ kind: 'underline', color: ALICE_COLOR }] },
      { text: '1', decorations: [{ kind: 'underline', color: BOB_COLOR }] },
    ]);
    expect(revisionUnderlines(atTotal(2).blocks)).toEqual([
      { text: 'Alice', decorations: [{ kind: 'underline', color: ALICE_COLOR }] },
      { text: '2', decorations: [{ kind: 'underline', color: BOB_COLOR }] },
    ]);
  });

  it('keeps footer author underlines stable through full two-page field convergence', () => {
    const layout = layoutOf(storyRevisionDoc('footer'), true);
    expect(layout.pages).toHaveLength(2);
    for (const page of layout.pages) {
      expect(revisionUnderlines(page.layers.footer)).toEqual([
        { text: 'Alice', decorations: [{ kind: 'underline', color: ALICE_COLOR }] },
        { text: '2', decorations: [{ kind: 'underline', color: BOB_COLOR }] },
      ]);
    }
  });
});

describe('markup-view revision decorations (§17.13.5)', () => {
  it('underlines insertions and strikes deletions with single lines, moves with double lines, in first-appearance author colours', () => {
    const layout = layoutOf(revisionDoc(), true);
    const revisionParagraph = layout.pages[0]?.layers.body.find((node) => node.kind === 'paragraph');
    if (!revisionParagraph || revisionParagraph.kind !== 'paragraph') throw new Error('missing revision paragraph');
    const placements = revisionParagraph.lines.flatMap((line) =>
      line.placements.filter((placement) => placement.kind === 'text'));
    const decorationsOf = (text: string) => {
      const runIndex = ['kept ', 'added', 'gone', 'moved-away', 'moved-in'].indexOf(text);
      const fragments = placements.filter((placement) =>
        placement.sourceRunIndex === runIndex);
      // A legal hyphen can acquire separate placements. Revision ownership
      // must survive each fragment, regardless of how a run is partitioned.
      expect(fragments.map((placement) => placement.text).join('')).toBe(text);
      const decorations = fragments.map((placement) =>
        placement.decorations.map(({ kind, color }) => ({ kind, color })));
      for (const value of decorations) expect(value).toEqual(decorations[0]);
      return decorations[0];
    };
    expect(decorationsOf('added')).toEqual([{ kind: 'underline', color: ALICE_COLOR }]);
    expect(decorationsOf('gone')).toEqual([{ kind: 'strikethrough', color: BOB_COLOR }]);
    expect(decorationsOf('moved-away')).toEqual([
      { kind: 'strikethrough', color: BOB_COLOR },
      { kind: 'strikethrough', color: BOB_COLOR },
    ]);
    expect(decorationsOf('moved-in')).toEqual([
      { kind: 'underline', color: BOB_COLOR },
      { kind: 'underline', color: BOB_COLOR },
    ]);
    expect(decorationsOf('kept ')).toEqual([]);
  });

  it('an authorless revision still receives a stable palette colour', () => {
    const layout = layoutOf(doc([para(textRun('anon', { kind: 'insertion' }))]), true);
    expect(placementByText(layout, 'anon').decorations).toEqual([
      expect.objectContaining({ kind: 'underline', color: ALICE_COLOR }),
    ]);
  });

  it('the default final view carries no revision decorations', () => {
    const layout = layoutOf(revisionDoc());
    for (const placement of textPlacements(layout)) {
      expect(placement.decorations).toEqual([]);
    }
  });
});

describe('markup-view margin change bars (word-track-change-bar)', () => {
  it('emits one margin change bar per line containing revision text in the markup view', () => {
    const layout = layoutOf(revisionDoc(), true);
    const page = layout.pages[0]!;
    const bars = page.changeBars ?? [];
    // Every actual revision line owns one bar. Legal ordinary-hyphen
    // wrapping may split the paragraph; the plain paragraph owns no bar.
    const revisionLines = page.layers.body.flatMap((node) => node.kind === 'paragraph'
      ? node.lines.filter((line) => line.placements.some((placement) =>
        placement.kind === 'text' && placement.decorations.some((decoration) =>
          decoration.color === ALICE_COLOR || decoration.color === BOB_COLOR)))
      : []);
    expect(bars).toHaveLength(revisionLines.length);
    expect(revisionLines.length).toBeGreaterThan(0);
    for (const [index, bar] of bars.entries()) {
      // Centered in the 20pt left margin at the fixed 0.75pt convention width.
      expect(bar.bounds.widthPt).toBeCloseTo(0.75, 6);
      expect(bar.bounds.xPt).toBeCloseTo(20 / 2 - 0.75 / 2, 6);
      // Every bar spans its own revision line, including a wrapped tail.
      expect(bar.bounds.yPt).toBeCloseTo(revisionLines[index]!.bounds.yPt, 6);
      expect(bar.bounds.heightPt).toBeCloseTo(revisionLines[index]!.bounds.heightPt, 6);
    }
  });

  it('the default final view attaches no change bars', () => {
    const layout = layoutOf(revisionDoc());
    expect(layout.pages[0]!.changeBars).toBeUndefined();
  });
});
