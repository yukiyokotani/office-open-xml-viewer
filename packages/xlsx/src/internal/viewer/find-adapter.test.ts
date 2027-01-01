import { describe, expect, it, vi } from 'vitest';
import type { Worksheet } from '../../types.js';
import { FindAdapter, type FindAdapterHost } from './find-adapter.js';

/** An adapter over `matches` in column A whose overlay records, in order, each
 *  geometry read and each box attached. */
function adapterWith(matches: number) {
  const log: string[] = [];
  const boxes: { style: { cssText: string } }[] = [];
  const host = {
    ownerDocument: { createElement: () => ({ style: { cssText: '' } }) },
    overlayHost: {
      clearFind: () => { boxes.length = 0; log.push('attach'); },
      appendFind: (box: (typeof boxes)[number]) => { boxes.push(box); log.push('attach'); },
    },
    workbook: () => null,
    sheetCount: () => 1,
    worksheet: () => ({ rows: [], colWidths: {}, rowHeights: {}, defaultColWidth: 8, defaultRowHeight: 15 }) as unknown as Worksheet,
    currentSheet: () => 0,
    scale: () => 1,
    highlightColors: () => undefined,
    cellRect: (row: number) => { log.push('read'); return { x: 100, y: 100 + 20 * row, w: 50, h: 20 }; },
    screenX: (x: number) => x,
  } as unknown as FindAdapterHost;
  const adapter = new FindAdapter(host);
  vi.spyOn(adapter.controller, 'sheetHighlights').mockReturnValue(
    Array.from({ length: matches }, (_, i) => ({ row: i + 1, col: 1, active: i === 0 })),
  );
  return { adapter, log, boxes };
}

describe('the find-highlight overlay', () => {
  it('reads the geometry of every match before it attaches the first box', () => {
    // In a browser each read after an attached box forces a layout of all the
    // boxes so far, so alternating the two costs matches².
    const { adapter, log, boxes } = adapterWith(200);
    adapter.updateOverlay();
    const forcedLayouts = log.filter((entry, i) => entry === 'read' && log[i - 1] === 'attach').length;
    expect(forcedLayouts).toBe(1);
    expect(boxes).toHaveLength(200);
    expect(boxes[0].style.cssText).toContain('top:120px');
    expect(boxes[199].style.cssText).toContain('top:4100px');
  });
});
