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

  it('copies through a temporary textarea and restores focus', () => {
    const removed: unknown[] = [];
    const area = {
      value: '', style: { cssText: '' }, setAttribute: vi.fn(), focus: vi.fn(), select: vi.fn(),
      remove: () => removed.push(area),
    };
    const active = { focus: vi.fn() };
    let copiedText = '';
    const doc = {
      body: { appendChild: vi.fn() },
      activeElement: active,
      getSelection: () => null,
      createElement: () => area,
      execCommand: vi.fn(() => { copiedText = area.value; return true; }),
    } as unknown as Document;
    expect(legacyDocumentCopy(doc, 'x\ty')).toBe(true);
    expect(copiedText).toBe('x\ty');
    expect(removed).toEqual([area]);
    expect(active.focus).toHaveBeenCalled();
  });

  it('returns false without a document copy command', () => {
    expect(legacyDocumentCopy(undefined, 'x')).toBe(false);
    expect(legacyDocumentCopy({ body: {} } as unknown as Document, 'x')).toBe(false);
  });
});
