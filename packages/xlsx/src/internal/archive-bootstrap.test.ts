import { describe, expect, it, vi } from 'vitest';
import { readXlsxArchiveBootstrap } from './archive-bootstrap.js';

const usageBytes = new TextEncoder().encode(JSON.stringify({
  archiveEntryCount: 1,
  declaredInflatedBytes: 2,
  largestInflatedEntryBytes: 2,
  distinctInflatedBytes: 2,
  operationInflatedBytes: 2,
}));

describe('readXlsxArchiveBootstrap', () => {
  it('returns decoded usage for a healthy archive', () => {
    const workbook = new Uint8Array([1, 2, 3]);

    expect(readXlsxArchiveBootstrap(() => workbook, () => usageBytes)).toEqual({
      workbook,
      usage: {
        archiveEntryCount: 1,
        declaredInflatedBytes: 2,
        largestInflatedEntryBytes: 2,
        distinctInflatedBytes: 2,
        operationInflatedBytes: 2,
      },
    });
  });

  it('reports no usage for a model source without ZIP accounting', () => {
    expect(readXlsxArchiveBootstrap(() => 'workbook', () => undefined)).toEqual({
      workbook: 'workbook',
      usage: undefined,
    });
  });

  it('does not downgrade parse or unrelated usage failures', () => {
    const parseError = new Error('parse failed');
    const readUsage = vi.fn(() => usageBytes);
    expect(() => readXlsxArchiveBootstrap(
      () => { throw parseError; },
      readUsage,
    )).toThrow(parseError);
    expect(readUsage).not.toHaveBeenCalled();

    const usageError = new TypeError('usage checkpoint is malformed');
    expect(() => readXlsxArchiveBootstrap(
      () => ({ workbook: {} }),
      () => { throw usageError; },
    )).toThrow(usageError);
  });
});
