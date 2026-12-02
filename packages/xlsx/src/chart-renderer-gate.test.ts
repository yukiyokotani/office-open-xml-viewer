import { describe, expect, it } from 'vitest';
import type { ChartModel } from '@silurus/ooxml-core';
import { renderWorksheetViewport } from './render-orchestrator.js';
import type { Styles, Worksheet } from './types.js';

// No preload here: this file's module registry starts with the lazily loaded
// chart renderer absent (core classic-chart-runtime), so the paint entry
// itself must load it before it paints the chart.
const EMU_PER_PX = 9525;

const STYLES: Styles = {
  fonts: [{ bold: false, italic: false, underline: false, strike: false, size: 11, color: null, name: null }],
  fills: [],
  borders: [],
  cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 } as Styles['cellXfs'][number]],
  numFmts: [],
  dxfs: [],
};

const CHART: ChartModel = {
  chartType: 'clusteredBar',
  title: null,
  categories: [],
  series: [],
  showDataLabels: false,
  valMin: null,
  valMax: null,
  catAxisTitle: null,
  valAxisTitle: null,
  catAxisHidden: false,
  valAxisHidden: false,
  catAxisLineHidden: false,
  valAxisLineHidden: false,
  plotAreaBg: null,
  chartBg: 'ABCDEF',
  showLegend: false,
  legendPos: null,
  catAxisCrossBetween: 'between',
  valAxisMajorTickMark: 'out',
  catAxisMajorTickMark: 'out',
  titleFontSizeHpt: null,
  titleFontColor: null,
  titleFontFace: null,
  catAxisFontSizeHpt: null,
  valAxisFontSizeHpt: null,
  dataLabelFontSizeHpt: null,
  subtotalIndices: [],
};

function context(width = 320, height = 180): {
  ctx: CanvasRenderingContext2D;
  fills: Array<{ x: number; y: number; w: number; h: number; color: string }>;
  texts: string[];
} {
  const fills: Array<{ x: number; y: number; w: number; h: number; color: string }> = [];
  const texts: string[] = [];
  const state: Record<string, unknown> = {
    canvas: { width, height },
    fillStyle: '#000000',
    strokeStyle: '#000000',
    lineWidth: 1,
    font: '11px sans-serif',
    textAlign: 'left',
    textBaseline: 'alphabetic',
    direction: 'ltr',
    globalAlpha: 1,
    measureText: (text: string) => ({ width: [...text].length * 7 }),
    fillRect(x: number, y: number, w: number, h: number) {
      fills.push({ x, y, w, h, color: String(state.fillStyle) });
    },
    fillText(text: string) { texts.push(text); },
    createLinearGradient: () => ({ addColorStop: () => {} }),
  };
  const noop = () => {};
  const ctx = new Proxy(state, {
    get(target, property) { return property in target ? target[property as string] : noop; },
    set(target, property, value) { target[property as string] = value; return true; },
  });
  return { ctx: ctx as unknown as CanvasRenderingContext2D, fills, texts };
}

function chartSheet(): Worksheet {
  return {
    name: 'Chart1',
    isChartSheet: true,
    rows: [],
    colWidths: {},
    rowHeights: {},
    defaultColWidth: 8.43,
    defaultRowHeight: 15,
    mergeCells: [],
    freezeRows: 0,
    freezeCols: 0,
    conditionalFormats: [],
    images: [],
    charts: [{
      fromCol: 0, fromColOff: 0, fromRow: 0, fromRowOff: 0,
      toCol: 0, toColOff: 240 * EMU_PER_PX, toRow: 0, toRowOff: 140 * EMU_PER_PX,
      chart: CHART,
    }],
    defaultFontFamily: 'Calibri',
    defaultFontSize: 11,
  } as Worksheet;
}

describe('XLSX classic chart renderer gate', () => {
  it('loads the chart renderer before the first frame that paints a chart', async () => {
    const recording = context();
    const target = { width: 320, height: 180, getContext: () => recording.ctx } as unknown as OffscreenCanvas;
    await renderWorksheetViewport({ ws: chartSheet(), styles: STYLES }, target,
      { row: 1, col: 1, rows: 20, cols: 20 }, { width: 320, height: 180, dpr: 1 });
    expect(recording.fills).toContainEqual({ x: 0, y: 0, w: 240, h: 140, color: '#ABCDEF' });
  });
});
