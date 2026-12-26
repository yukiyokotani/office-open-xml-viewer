import { describe, expect, it, vi } from 'vitest';
import {
  attachBodyLayoutKernel,
  attachDocumentLayoutRuntime,
  attachPaintResourceRegistry,
  attachPrivateResourceLookup,
  createFieldAcquisitionServicesView,
  createImmutableResourceLookup,
  createParagraphAcquisitionCacheServicesView,
  documentLayoutRuntimeOf,
  fieldAcquisitionContextOf,
  footnoteAcquisitionWorkBudgetOf,
  paragraphAcquisitionCacheOf,
  PARAGRAPH_ACQUISITION_MISS_BUDGET,
  paintResourceRegistryOf,
  privateResourceLookupOf,
} from './runtime-state.js';
import { createPaintResourceRegistry } from './paint-resources.js';
import type { BodyLayoutKernel } from './body-layout-kernel.js';
import type { FieldAcquisitionContext } from './runtime-state.js';
import type { LayoutServices } from './types.js';

const fieldAcquisitionContractIsReduced: Exclude<
  keyof FieldAcquisitionContext,
  'totalPages' | 'resolveDestinationPage' | 'footnoteNumbering' | 'references' | 'pageStoryReferences'
> extends never ? true : false = true;

function attachUnusedKernel(services: LayoutServices): void {
  attachBodyLayoutKernel(services, {
    openBodyLayoutSession() { throw new Error('unused'); },
  } as BodyLayoutKernel);
}

describe('document layout runtime state', () => {
  it('requires explicit deterministic attachment', () => {
    expect(() => documentLayoutRuntimeOf({})).toThrow(/runtime.*not initialized/i);

    const owner = {};
    attachDocumentLayoutRuntime(owner, 123);
    expect(documentLayoutRuntimeOf(owner).defaultCurrentDateMs).toBe(123);
  });

  it('hides mutable handles behind immutable, fixed membership', () => {
    const first = { id: 'first' };
    const entries = new Map<string, object>([['math:a', first]]);
    const lookup = createImmutableResourceLookup(entries);
    entries.set('math:b', { id: 'late' });

    expect(lookup.keys).toEqual(['math:a']);
    expect(Object.isFrozen(lookup.keys)).toBe(true);
    expect(lookup.resolve('math:a')).toBe(first);
    expect(() => lookup.resolve('math:b')).toThrow(/Unknown runtime resource/);
  });

  it('attaches a private lookup once and enforces exact declared membership', () => {
    const owner = {};
    const handle = { id: 'a' };
    attachPrivateResourceLookup(owner, new Map([['a', handle]]), ['a']);
    expect(privateResourceLookupOf(owner)?.resolve('a')).toBe(handle);
    expect(() => attachPrivateResourceLookup(owner, new Map([['a', handle]]), ['a']))
      .toThrow(/already attached/i);

    expect(() => attachPrivateResourceLookup({}, new Map(), ['a']))
      .toThrow(/membership.*missing/i);
    expect(() => attachPrivateResourceLookup({}, new Map([['extra', handle]]), []))
      .toThrow(/membership.*extra/i);
  });

  it('attaches one typed paint resource registry without widening its owner', () => {
    const owner = {};
    const registry = createPaintResourceRegistry([{
      kind: 'math', resourceKey: 'math:a',
    }]);

    attachPaintResourceRegistry(owner, registry);

    expect(paintResourceRegistryOf(owner)).toBe(registry);
    expect(Object.keys(owner)).toEqual([]);
    expect(() => attachPaintResourceRegistry(owner, registry)).toThrow(/already attached/i);
    expect(() => paintResourceRegistryOf({})).toThrow(/not attached/i);
  });

  it('isolates immutable field-acquisition context per service view', () => {
    const services = {
      text: {}, images: {}, math: {},
    } as unknown as LayoutServices;
    attachUnusedKernel(services);
    const first = createFieldAcquisitionServicesView(services, { totalPages: 2 });
    const second = createFieldAcquisitionServicesView(services, { totalPages: 12 });

    expect(first).not.toBe(services);
    expect(second).not.toBe(first);
    expect(first.text).toBe(services.text);
    expect(fieldAcquisitionContextOf(first)).toEqual({ totalPages: 2 });
    expect(fieldAcquisitionContextOf(second)).toEqual({ totalPages: 12 });
    expect(fieldAcquisitionContextOf(services)).toEqual({ totalPages: 1 });
    expect(fieldAcquisitionContractIsReduced).toBe(true);
    expect(Object.isFrozen(fieldAcquisitionContextOf(first))).toBe(true);
    expect(Object.isFrozen(first)).toBe(true);
    expect(Object.keys(services)).toEqual(['text', 'images', 'math']);
    expect(() => createFieldAcquisitionServicesView(services, { totalPages: 0 }))
      .toThrow(/positive integer/i);
  });

  it('shares one private paragraph cache with field views but not another pagination scope', () => {
    const services = {
      text: {}, images: {}, math: {},
    } as unknown as LayoutServices;
    attachUnusedKernel(services);

    const firstScope = createParagraphAcquisitionCacheServicesView(services);
    const fieldView = createFieldAcquisitionServicesView(firstScope, { totalPages: 12 });
    const secondScope = createParagraphAcquisitionCacheServicesView(services);

    expect(paragraphAcquisitionCacheOf(firstScope)).toBeDefined();
    expect(paragraphAcquisitionCacheOf(fieldView))
      .toBe(paragraphAcquisitionCacheOf(firstScope));
    expect(paragraphAcquisitionCacheOf(secondScope))
      .not.toBe(paragraphAcquisitionCacheOf(firstScope));
    expect(paragraphAcquisitionCacheOf(services)).toBeUndefined();
    expect(Object.keys(firstScope)).toEqual(['text', 'images', 'math']);
  });

  it('keys note numbering once per pair of maps, by exact value', () => {
    const services = {
      text: {}, images: {}, math: {},
    } as unknown as LayoutServices;
    attachUnusedKernel(services);
    const cache = paragraphAcquisitionCacheOf(createParagraphAcquisitionCacheServicesView(services))!;
    const numbers = new Map(Array.from({ length: 40 }, (_, index) => [`footnote:${index}`, index + 1] as const));
    const formats = new Map([...numbers.keys()].map((key) => [key, 'custom:001'] as const));
    const stringify = vi.spyOn(JSON, 'stringify');
    const first = cache.noteNumberingKey(numbers, formats);
    for (let index = 0; index < 40; index += 1) expect(cache.noteNumberingKey(numbers, formats)).toBe(first);
    expect(stringify).toHaveBeenCalledTimes(1);
    stringify.mockRestore();
    // Equal values in other maps share the ordinal; a different value does not.
    expect(cache.noteNumberingKey(new Map(numbers), new Map(formats))).toBe(first);
    expect(cache.noteNumberingKey(new Map([...numbers, ['footnote:0', 9]]), formats)).not.toBe(first);
  });

  it('shares one acquisition-miss budget across field convergence views', () => {
    const services = {
      text: {}, images: {}, math: {},
    } as unknown as LayoutServices;
    attachUnusedKernel(services);
    const scope = createParagraphAcquisitionCacheServicesView(services);
    const fieldView = createFieldAcquisitionServicesView(scope, { totalPages: 12 });
    const scopeCache = paragraphAcquisitionCacheOf(scope)!;
    const fieldCache = paragraphAcquisitionCacheOf(fieldView)!;

    for (let index = 0; index < PARAGRAPH_ACQUISITION_MISS_BUDGET; index += 1) {
      (index % 2 === 0 ? scopeCache : fieldCache).noteMiss();
    }

    expect(() => fieldCache.noteMiss())
      .toThrow(/NON_CONVERGENCE.*operational miss budget 25000/i);
  });

  it('shares full-note work across field views and starts fresh for a new pagination execution', () => {
    const services = { text: {}, images: {}, math: {},
      allowFootnoteContinuation: true } as unknown as LayoutServices;
    attachUnusedKernel(services);
    // Exactly one million source units: container + property + UTF16 string.
    const root = Object.freeze({ text: 'x'.repeat(999_998) });
    const otherNote = Object.freeze({ text: 'y'.repeat(999_998) });
    const scope = createParagraphAcquisitionCacheServicesView(services);
    const field = createFieldAcquisitionServicesView(scope, { totalPages: 100 });
    for (let index = 0; index < 32; index++) {
      footnoteAcquisitionWorkBudgetOf(index % 2 ? field : scope)!.charge(index % 3 ? root : otherNote);
    }
    expect(() => footnoteAcquisitionWorkBudgetOf(field)!.charge(root))
      .toThrow('Footnote acquisition cumulative work budget exceeded');
    const retry = createParagraphAcquisitionCacheServicesView(services);
    expect(() => footnoteAcquisitionWorkBudgetOf(retry)!.charge(root)).not.toThrow();
    expect(footnoteAcquisitionWorkBudgetOf(services)).toBeUndefined();
  });

  it('keeps destination-page resolution private to its immutable pagination iteration view', () => {
    const services = {
      text: {}, images: {}, math: {},
    } as unknown as LayoutServices;
    attachUnusedKernel(services);
    const first = createFieldAcquisitionServicesView(services, {
      totalPages: 2,
      resolveDestinationPage: (pageIndex) => pageIndex === 1
        ? { pageIndex: 1, displayPageNumber: 50, pageNumberFormat: 'upperRoman' }
        : undefined,
    });

    const context = fieldAcquisitionContextOf(first);
    expect(context.resolveDestinationPage?.(1)).toEqual({
      pageIndex: 1, displayPageNumber: 50, pageNumberFormat: 'upperRoman',
    });
    expect(context.resolveDestinationPage?.(0)).toBeUndefined();
    expect(Object.isFrozen(context)).toBe(true);
    expect(fieldAcquisitionContextOf(services)).toEqual({ totalPages: 1 });
  });

  it('rejects a field-acquisition view without a body layout owner', () => {
    const services = {
      text: {}, images: {}, math: {},
    } as unknown as LayoutServices;

    expect(() => createFieldAcquisitionServicesView(services, { totalPages: 2 }))
      .toThrow(/kernel is not attached/i);
  });
});
