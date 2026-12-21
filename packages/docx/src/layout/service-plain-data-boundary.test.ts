import { describe, expect, it, vi } from 'vitest';
import { layoutDocument } from '../document-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { installStubCanvas, syntheticDocxModel } from '../testing/synthetic-document.js';
import { deepFreezePlainData, layoutServicesYieldOwnedPlainData } from './plain-data.js';
import { layoutTable } from './table.js';
import type { CanvasFontRoute } from '@silurus/ooxml-core';
import type { DocumentLayout, LayoutServices, ParagraphLayout, TableLayout, TableLayoutInput } from './types.js';

// The strict development pre-pass rejects accessors outright; these cases
// cover the production walks that run without it.
vi.mock('./validation-policy.js', () => ({ documentLayoutValidationEnabled: vi.fn(() => false) }));

// What a caller-supplied text service returns is not engine-owned: a paragraph
// acquired through it must not be sealed as processed plain data in place, so
// the table snapshot still copies it (reading through proxies and accessors
// into own data properties) exactly as an unbranded root always was.

installStubCanvas();

function servicesWithRoutes(
  model: ReturnType<typeof syntheticDocxModel>,
  route: (fontRoute: CanvasFontRoute) => CanvasFontRoute,
): LayoutServices {
  const base = createLayoutServices(model);
  return {
    ...base,
    text: {
      ...base.text,
      shape(request) {
        const result = base.text.shape(request);
        return { ...result, spans: result.spans.map((span) => ({ ...span, fontRoute: route(span.fontRoute) })) };
      },
    },
  };
}

function fontRoutesOf(layout: DocumentLayout): CanvasFontRoute[] {
  const routes: CanvasFontRoute[] = [];
  const seen = new Set<object>();
  const walk = (value: unknown): void => {
    if (value === null || typeof value !== 'object' || seen.has(value)) return;
    seen.add(value);
    for (const [key, child] of Object.entries(value)) {
      if (key === 'fontRoute' && child && typeof child === 'object') routes.push(child as CanvasFontRoute);
      walk(child);
    }
  };
  walk(layout.pages);
  return routes;
}

describe('caller-supplied services at the processed plain-data boundary', () => {
  it('attests only the components the engine built', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    const base = createLayoutServices(model);
    expect(layoutServicesYieldOwnedPlainData(base)).toBe(true);
    expect(layoutServicesYieldOwnedPlainData({ ...base, text: { ...base.text } })).toBe(false);
  });

  it('keeps a layout structured-clone-safe when the service returns a proxied font route', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    const services = servicesWithRoutes(model, (fontRoute) => new Proxy(fontRoute, {}));
    const layout = layoutDocument(model, services);
    expect(fontRoutesOf(layout).length).toBeGreaterThan(0);
    expect(() => structuredClone(layout)).not.toThrow();
  });

  it('copies a font route accessor into a data property', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    const services = servicesWithRoutes(model, (fontRoute) => Object.defineProperty(
      { ...fontRoute },
      'familyList',
      { get: () => fontRoute.familyList, enumerable: true, configurable: true },
    ));
    const routes = fontRoutesOf(layoutDocument(model, services));
    expect(routes.length).toBeGreaterThan(0);
    for (const route of routes) {
      expect(Object.getOwnPropertyDescriptor(route, 'familyList')).toHaveProperty('value');
    }
  });

  it('keeps the value an accessor answered when the table was snapshot', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    let familyList: string | undefined;
    const services = servicesWithRoutes(model, (fontRoute) => Object.defineProperty(
      { ...fontRoute },
      'familyList',
      { get: () => familyList ?? fontRoute.familyList, enumerable: true, configurable: true },
    ));
    const layout = layoutDocument(model, services);
    const before = fontRoutesOf(layout).map((route) => route.familyList);
    expect(before.length).toBeGreaterThan(0);
    familyList = 'changed-after-snapshot';
    expect(fontRoutesOf(layout).map((route) => route.familyList)).toEqual(before);
  });

  it('reads an accessor afresh on each later layout through the same services', () => {
    const model = syntheticDocxModel('tables', { paragraphs: 1 });
    let current: string | undefined;
    const services = servicesWithRoutes(model, (fontRoute) => Object.defineProperty(
      { ...fontRoute },
      'familyList',
      { get: () => current ?? fontRoute.familyList, enumerable: true, configurable: true },
    ));
    current = 'first';
    expect(new Set(fontRoutesOf(layoutDocument(model, services)).map((route) => route.familyList)))
      .toEqual(new Set(['first']));
    current = 'second';
    expect(new Set(fontRoutesOf(layoutDocument(model, services)).map((route) => route.familyList)))
      .toEqual(new Set(['second']));
  });

  it('copies a freeze-only cell paragraph afresh on each table layout', () => {
    // A paragraph acquired through a caller-supplied service is freeze-only:
    // every table snapshot copies it again, as each reads it then.
    let current = 'first';
    const paragraph = deepFreezePlainData(Object.defineProperty({
      kind: 'paragraph', id: 'p0',
      source: { story: 'body', storyInstance: 'body', path: [0, 0, 0] },
      flowDomainId: 'cell-0', ordinaryFlow: true,
      flowBounds: { xPt: 0, yPt: 0, widthPt: 20, heightPt: 10 },
      inkBounds: { xPt: 0, yPt: 0, widthPt: 10, heightPt: 10 },
      advancePt: 10, spacing: { beforePt: 0, afterPt: 0 }, contextualSpacing: false,
      lines: [], borders: [], resources: [], drawings: [], textBoxes: [], events: [], exclusions: [],
    }, 'styleId', { get: () => current, enumerable: true, configurable: true }) as ParagraphLayout);
    const noBorders = { top: null, right: null, bottom: null, left: null, insideH: null, insideV: null };
    const input = {
      kind: 'table', id: 'table-0',
      source: { story: 'body', storyInstance: 'body', path: [0] },
      flowDomainId: 'body', ordinaryFlow: true,
      alignment: 'left', indentPt: 0, bidiVisual: false,
      columnWidthsPt: [100], borders: noBorders,
      rows: [{
        logicalRowIndex: 0, id: 'row-0',
        source: { story: 'body', storyInstance: 'body', path: [0, 0] },
        heightPt: 20, heightRule: 'atLeast',
        cells: [{
          id: 'cell-0', source: { story: 'body', storyInstance: 'body', path: [0, 0] },
          columnStart: 0, columnSpan: 1, verticalMerge: 'none',
          margins: { topPt: 0, rightPt: 0, bottomPt: 0, leftPt: 0 },
          vAlign: 'top', borders: noBorders, blocks: [{ layout: paragraph }],
        }],
      }],
    } as unknown as TableLayoutInput;
    const placement = {
      container: { id: 'body', kind: 'body' as const, bounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 200 } },
      cursor: { xPt: 0, yPt: 0 },
      availableBounds: { xPt: 0, yPt: 0, widthPt: 100, heightPt: 200 },
    };
    const services = createLayoutServices(syntheticDocxModel('plain', { paragraphs: 1 }));
    const styleOf = (layout: TableLayout) => (
      layout.rows[0]!.cells[0]!.blocks[0]!.layout as ParagraphLayout).styleId;
    const first = layoutTable(input, placement, services).layout;
    current = 'second';
    expect(styleOf(first)).toBe('first');
    expect(styleOf(layoutTable(input, placement, services).layout)).toBe('second');
  });
});
