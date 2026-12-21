import { describe, expect, it } from 'vitest';
import { layoutDocument } from '../document-layout.js';
import { createLayoutServices } from '../layout-runtime.js';
import { installStubCanvas, syntheticDocxModel } from '../testing/synthetic-document.js';
import { layoutServicesYieldOwnedPlainData } from './plain-data.js';
import type { CanvasFontRoute } from '@silurus/ooxml-core';
import type { DocumentLayout, LayoutServices } from './types.js';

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

  it('copies proxied font routes of body paragraphs too', () => {
    const model = syntheticDocxModel('plain', { paragraphs: 3 });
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
});
