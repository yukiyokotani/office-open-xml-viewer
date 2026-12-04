import { describe, expect, it, vi } from 'vitest';
import { CopyController, legacyDocumentCopy } from './copy-controller.js';
import type { Worksheet } from '../../types.js';
import type { XlsxSelectionState } from '../../selection.js';

const ws = {
  name: 'S', rows: [{ index: 1, cells: [
    { row: 1, col: 1, styleIndex: 0, value: { type: 'text', text: 'a' } },
    { row: 1, col: 2, styleIndex: 0, value: { type: 'number', number: 2 } },
  ] }],
} as unknown as Worksheet;
const selection = {
  areas: [{ kind: 'cells', top: 1, bottom: 1, left: 1, right: 2 }],
} as unknown as XlsxSelectionState;

function controller(legacyCopy?: (text: string) => boolean) {
  return new CopyController({
    worksheet: () => ws, selection: () => selection, workbook: () => null,
    clipboard: () => undefined, legacyCopy,
  });
}

describe('copy without the async Clipboard API (#2472)', () => {
  it('writes the TSV through the document copy command', async () => {
    const legacy = vi.fn(() => true);
    await expect(controller(legacy).copy()).resolves.toMatchObject({ status: 'copied', cellCount: 2 });
    expect(legacy).toHaveBeenCalledWith('a\t2');
  });

  it('reports clipboard-unavailable when the copy command fails', async () => {
    await expect(controller(() => false).copy()).resolves.toEqual({ status: 'clipboard-unavailable' });
    await expect(controller().copy()).resolves.toEqual({ status: 'clipboard-unavailable' });
  });

  it('supplies the exact text to the copy event the command fires', () => {
    let listener: ((event: unknown) => void) | null = null;
    const data = new Map<string, string>();
    const event = {
      clipboardData: { setData: (type: string, value: string) => data.set(type, value) },
      preventDefault: vi.fn(), stopImmediatePropagation: vi.fn(),
    };
    const doc = {
      addEventListener: (_: string, fn: (event: unknown) => void) => { listener = fn; },
      removeEventListener: vi.fn(() => { listener = null; }),
      execCommand: vi.fn(() => { listener?.(event); return true; }),
    } as unknown as Document;
    expect(legacyDocumentCopy(doc, 'x\ry\r\nz')).toBe(true);
    expect(data.get('text/plain')).toBe('x\ry\r\nz');
    expect(event.preventDefault).toHaveBeenCalled();
    expect(listener).toBeNull();
  });

  it('reports success when the event took the text but the command returns false (WebKit)', () => {
    let listener: ((event: unknown) => void) | null = null;
    const event = { clipboardData: { setData: vi.fn() }, preventDefault: vi.fn(), stopImmediatePropagation: vi.fn() };
    const doc = {
      addEventListener: (_: string, fn: (event: unknown) => void) => { listener = fn; },
      removeEventListener: vi.fn(),
      execCommand: vi.fn(() => { listener?.(event); return false; }),
    } as unknown as Document;
    expect(legacyDocumentCopy(doc, 'x')).toBe(true);
  });

  it('reports failure when the command fires no copy event', () => {
    const doc = {
      addEventListener: vi.fn(), removeEventListener: vi.fn(),
      execCommand: vi.fn(() => true),
    } as unknown as Document;
    expect(legacyDocumentCopy(doc, 'x')).toBe(false);
  });

  it('returns false without a document copy command', () => {
    expect(legacyDocumentCopy(undefined, 'x')).toBe(false);
    expect(legacyDocumentCopy({} as unknown as Document, 'x')).toBe(false);
  });
});
