import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartRect, ChartSeries, SecondaryValueAxis } from '../types/chart';
import { renderChart } from './renderer.js';
import { fitValueLabelWidths } from './shared/axis.js';

interface Painted { op: 'fill' | 'stroke' | 'text'; style: string; text?: string; x?: number }

// Measures every glyph as 0.55 em of the current font size, so a long
// number-format literal is proportionally long at any size.
function recordingContext(): { ctx: CanvasRenderingContext2D; painted: Painted[] } {
  const painted: Painted[] = [];
  const state: Record<string, unknown> = {
    font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'start', textBaseline: 'alphabetic', globalAlpha: 1,
  };
  const fontPx = (): number => Number(/(\d+(?:\.\d+)?)px/.exec(String(state.font))?.[1] ?? 10);
  const handler: ProxyHandler<Record<string, unknown>> = {
    get(_target, prop: string) {
      if (prop in state && typeof state[prop] !== 'function') return state[prop];
      switch (prop) {
        case 'measureText': return (text: string) => ({ width: String(text).length * fontPx() * 0.55 });
        case 'fill':
        case 'fillRect': return () => { painted.push({ op: 'fill', style: String(state.fillStyle).toLowerCase() }); };
        case 'stroke':
        case 'strokeRect': return () => { painted.push({ op: 'stroke', style: String(state.strokeStyle).toLowerCase() }); };
        case 'fillText': return (text: string, x: number) => {
          painted.push({ op: 'text', style: String(state.fillStyle).toLowerCase(), text: String(text), x });
        };
        case 'getLineDash': return () => [];
        case 'createLinearGradient':
        case 'createRadialGradient': return () => ({ addColorStop() {} });
        default: return () => undefined;
      }
    },
    set(_target, prop: string, value) { state[prop] = value; return true; },
  };
  return { ctx: new Proxy(state, handler) as unknown as CanvasRenderingContext2D, painted };
}

function series(over: Partial<ChartSeries>): ChartSeries {
  return { name: '', color: null, values: [], ...over };
}

const LONG_FORMAT = '0" cumulative revenue in thousands of Canadian dollars"';

function secondaryAxis(formatCode: string): SecondaryValueAxis {
  return {
    min: null, max: null, title: null, hidden: false, lineHidden: false,
    majorTickMark: 'out', formatCode, fontSizeHpt: 1800,
  };
}

function comboModel(formatCode: string, over: Partial<ChartModel> = {}): ChartModel {
  return {
    chartType: 'clusteredBar',
    title: null,
    categories: ['Q1', 'Q2', 'Q3'],
    series: [
      series({ name: 'Revenue', color: '1696D2', values: [10, 20, 30] }),
      series({
        name: 'Cumulative', color: 'EC008C', lineColor: 'EC008C', values: [10, 30, 60],
        seriesType: 'line', useSecondaryAxis: true,
      }),
    ],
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
    chartBg: null,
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
    secondaryValAxis: secondaryAxis(formatCode),
    ...over,
  };
}

const SMALL: ChartRect = { x: 0, y: 0, w: 480, h: 288 };

describe('automatic value-axis label band budget (#2635)', () => {
  it('returns fitting widths unchanged and narrows only the widest to half the room', () => {
    expect(fitValueLabelWidths([40, 60], 200)).toEqual([40, 60]);
    expect(fitValueLabelWidths([30, 300], 200)).toEqual([30, 70]);
    expect(fitValueLabelWidths([300, 30], 200)).toEqual([70, 30]);
    expect(fitValueLabelWidths([100, 300], 200)).toEqual([50, 50]);
    expect(fitValueLabelWidths([10], -5)).toEqual([0]);
  });

  it('keeps an area combo plot when its secondary labels are too wide', () => {
    const rec = recordingContext();
    renderChart(rec.ctx, comboModel(LONG_FORMAT, {
      chartType: 'area',
      series: [
        series({ name: 'A', color: '1696D2', values: [10, 20, 30] }),
        series({ name: 'B', color: 'EC008C', values: [10, 30, 60], useSecondaryAxis: true }),
      ],
    }), SMALL, 1);
    expect(rec.painted.some(p => p.op === 'fill' && p.style === '#1696d2')).toBe(true);
  });

  it('keeps the bar-combo plot and elides secondary labels wider than the budget', () => {
    const rec = recordingContext();
    renderChart(rec.ctx, comboModel(LONG_FORMAT), SMALL, 1);
    expect(rec.painted.some(p => p.op === 'fill' && p.style === '#1696d2')).toBe(true);
    expect(rec.painted.some(p => p.op === 'stroke' && p.style === '#ec008c')).toBe(true);
    const secondaryLabels = rec.painted.filter(p => p.op === 'text' && /cumulative|…/.test(p.text ?? ''));
    expect(secondaryLabels.length).toBeGreaterThan(0);
    // The short primary labels keep their complete text.
    expect(rec.painted.filter(p => p.op === 'text' && /^\d+$/.test(p.text ?? '')).length).toBeGreaterThan(0);
    expect(rec.painted.some(p => p.op === 'text' && p.text === '…')).toBe(false);
    for (const label of secondaryLabels) {
      expect(label.text).toMatch(/…$/);
      const width = (label.text?.length ?? 0) * 18 * 0.55;
      expect((label.x ?? 0) + width).toBeLessThanOrEqual(SMALL.w + 0.5);
    }
  });

  it('leaves a combo whose labels fit unchanged', () => {
    const rec = recordingContext();
    renderChart(rec.ctx, comboModel('0'), SMALL, 1);
    expect(rec.painted.some(p => p.op === 'fill' && p.style === '#1696d2')).toBe(true);
    expect(rec.painted.some(p => p.op === 'text' && p.text?.includes('…'))).toBe(false);
  });

  it('keeps a line combo plot when its secondary labels are too wide', () => {
    const rec = recordingContext();
    renderChart(rec.ctx, comboModel(LONG_FORMAT, {
      chartType: 'line',
      series: [
        series({ name: 'A', color: '1696D2', lineColor: '1696D2', values: [10, 20, 30] }),
        series({ name: 'B', color: 'EC008C', lineColor: 'EC008C', values: [10, 30, 60], useSecondaryAxis: true }),
      ],
    }), SMALL, 1);
    expect(rec.painted.some(p => p.op === 'stroke' && p.style === '#1696d2')).toBe(true);
    expect(rec.painted.some(p => p.op === 'stroke' && p.style === '#ec008c')).toBe(true);
  });

  it('keeps a column plot when its primary labels are too wide', () => {
    const rec = recordingContext();
    renderChart(rec.ctx, comboModel(LONG_FORMAT, {
      series: [series({ name: 'Revenue', color: '1696D2', values: [10, 20, 30] })],
      secondaryValAxis: null,
      valAxisFormatCode: LONG_FORMAT,
      valAxisFontSizeHpt: 1800,
    }), SMALL, 1);
    expect(rec.painted.some(p => p.op === 'fill' && p.style === '#1696d2')).toBe(true);
    const primaryLabels = rec.painted.filter(p => p.op === 'text' && /cumulative|…/.test(p.text ?? ''));
    expect(primaryLabels.length).toBeGreaterThan(0);
    for (const label of primaryLabels) {
      expect(label.text).toMatch(/…$/);
      const width = (label.text?.length ?? 0) * 18 * 0.55;
      expect((label.x ?? 0) - width).toBeGreaterThanOrEqual(-0.5);
    }
  });

  // Review cases: charts main already lays out keep main's exact geometry.
  const CAD = '0" Canadian dollars"';
  const texts = (rec: ReturnType<typeof recordingContext>): string[] =>
    rec.painted.filter(p => p.op === 'text').map(p => p.text ?? '');

  it('a 320 px combo whose 18 pt labels fit keeps them whole', () => {
    const rec = recordingContext();
    renderChart(rec.ctx, comboModel(CAD), { x: 0, y: 0, w: 320, h: 240 }, 1);
    expect(rec.painted.some(p => p.op === 'fill' && p.style === '#1696d2')).toBe(true);
    const all = texts(rec);
    expect(all.some(text => /^\d+ Canadian dollars$/.test(text))).toBe(true);
    expect(all.some(text => text.includes('…'))).toBe(false);
  });

  it('an authored inner plot keeps labels whole in its own gutter', () => {
    const rec = recordingContext();
    renderChart(rec.ctx, comboModel(CAD, {
      plotAreaManualLayout: {
        layoutTarget: 'inner', xMode: 'edge', yMode: 'edge', x: 0.1, y: 0.1, w: 0.25, h: 0.7,
      },
    }), { x: 0, y: 0, w: 400, h: 240 }, 1);
    const all = texts(rec);
    expect(all.some(text => /^\d+ Canadian dollars$/.test(text))).toBe(true);
    expect(all.some(text => text.includes('…'))).toBe(false);
  });
});
