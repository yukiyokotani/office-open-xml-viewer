import { describe, expect, it } from 'vitest';
import type { PrintSettings, Styles, Worksheet } from '../../xlsx/src/types.js';
import { planPrint } from '../../xlsx/src/internal/print/print-plan.js';
import { paintHeaderFooter } from '../../xlsx/src/internal/print/paint-header-footer.js';
import { bindXlsxCanvasFonts } from '../../xlsx/src/renderer.js';
import { loadSkiaForTests } from './test-imports';

const skia = await loadSkiaForTests();
const FACTS = { page: 1, pages: 1, sheet: 'S', file: 'f', path: '', date: '', time: '' };
const MARGINS = { left: 1, right: 2, top: 1, bottom: 1, header: 0.5, footer: 0.25 };

/** The box of the ink in pixels of 1/100 inch on A4 (827 by 1169). */
function inkBox(headerFooter: PrintSettings['headerFooter'], more: PrintSettings = {}) {
  const printSettings: PrintSettings = { pageSetup: { paperSize: 9 }, pageMargins: MARGINS, headerFooter, ...more };
  const worksheet = {
    name: 'S', rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, value: { type: 'text', text: 'x' } }] }],
    colWidths: {}, rowHeights: {}, defaultColWidth: 9, defaultRowHeight: 15, mergeCells: [], freezeRows: 0, freezeCols: 0,
    conditionalFormats: [], images: [], charts: [], printSettings,
  } as unknown as Worksheet;
  const plan = planPrint(worksheet, { fonts: [], fills: [], borders: [], cellXfs: [], numFmts: [], dxfs: [] } as unknown as Styles,
    { screenDigit: 7, printDigit: 47, screenDefaultRow: 15, printDefaultRow: 15 });
  const canvas = new skia!.Canvas(827, 1169);
  (canvas as unknown as { gpu: boolean }).gpu = false;
  const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
  ctx.scale(100 / 96, 100 / 96);
  bindXlsxCanvasFonts(ctx, worksheet);
  paintHeaderFooter(ctx, printSettings, plan, 0, FACTS, { font: { name: 'Arial', size: 12 } });
  const { data } = ctx.getImageData(0, 0, 827, 1169);
  let [left, top, right, bottom] = [827, 1169, 0, 0];
  for (let y = 0; y < 1169; y++) {
    for (let x = 0; x < 827; x++) {
      if (data[(y * 827 + x) * 4 + 3] < 100) continue;
      [left, top, right, bottom] = [Math.min(left, x), Math.min(top, y), Math.max(right, x + 1), Math.max(bottom, y + 1)];
    }
  }
  return { left, top, right, bottom, width: right - left, height: bottom - top };
}
const near = (value: number, wanted: number, by = 4) => expect(Math.abs(value - wanted), `${value} for ${wanted}`).toBeLessThanOrEqual(by);

describe.skipIf(!skia)('headers and footers on paper', () => {
  it('stand between the side margins, or the edges of the paper', () => {
    near(inkBox({ oddHeader: '&LHHH' }).left, 100);
    near(inkBox({ oddHeader: '&RHHH' }).right, 627);
    const center = inkBox({ oddHeader: '&CHHH' });
    near((center.left + center.right) / 2, (100 + 627) / 2);
    near(inkBox({ oddHeader: '&LHHH', alignWithMargins: false }).left, 0);
    near(inkBox({ oddHeader: '&RHHH', alignWithMargins: false }).right, 827);
  });
  it('begin at the distance of the header and end at that of the footer', () => {
    const header = inkBox({ oddHeader: '&LH' });
    expect(header.top).toBeGreaterThanOrEqual(50);
    near(header.top, 50, 6);
    const footer = inkBox({ oddFooter: '&LH' });
    expect(footer.bottom).toBeLessThanOrEqual(1169 - 25);
    near(footer.bottom, 1169 - 25, 6);
    // More lines go down from a header and up from a footer.
    near(inkBox({ oddHeader: '&LH\nH' }).top, header.top, 3);
    expect(inkBox({ oddHeader: '&LH\nH' }).bottom).toBeGreaterThan(header.bottom + 10);
    near(inkBox({ oddFooter: '&LH\nH' }).bottom, footer.bottom, 4);
    expect(inkBox({ oddFooter: '&LH\nH' }).top).toBeLessThan(footer.top - 10);
  });
  it('scale with the sheet unless told not to', () => {
    const full = inkBox({ oddHeader: '&L&24HHHH' }).width;
    const half = { pageSetup: { paperSize: 9, scale: 50 } };
    near(inkBox({ oddHeader: '&L&24HHHH' }, half).width, full / 2, 2);
    expect(inkBox({ oddHeader: '&L&24HHHH', scaleWithDoc: false }, half).width).toBe(full);
  });
  it('keep a long text on one line', () => {
    const long = inkBox({ oddHeader: `&L${'H '.repeat(60)}` });
    expect([long.right, long.height < 20]).toEqual([827, true]);
  });
});
