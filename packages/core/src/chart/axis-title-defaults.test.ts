import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartRect, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';

interface TextCall {
  text: string;
  font: string;
  rotation: number;
  translateX: number;
  translateY: number;
  fillStyle: string;
}

function recordingContext(): {
  ctx: CanvasRenderingContext2D; texts: TextCall[]; frameWidths: number[];
  frameRects: number[][];
} {
  const texts: TextCall[] = [];
  const frameWidths: number[] = [];
  const frameRects: number[][] = [];
  const state: Record<string, unknown> = {
    font: '10px sans-serif',
    fillStyle: '#000',
    strokeStyle: '#000',
    lineWidth: 1,
    textAlign: 'start',
    textBaseline: 'alphabetic',
    rotation: 0,
    translateX: 0,
    translateY: 0,
  };
  const stack: Array<{ rotation: number; translateX: number; translateY: number }> = [];
  const handler: ProxyHandler<Record<string, unknown>> = {
    get(_target, prop: string) {
      if (prop in state && typeof state[prop] !== 'function') return state[prop];
      switch (prop) {
        case 'measureText':
          // Line box of 1.2 em, as of common fonts.
          return (text: string) => {
            const px = Number.parseFloat(/([\d.]+)px/.exec(String(state.font))![1]);
            return { width: String(text).length * 7, fontBoundingBoxAscent: 0.95 * px, fontBoundingBoxDescent: 0.25 * px };
          };
        case 'fillText':
          return (text: string) => texts.push({
            text,
            font: String(state.font),
            rotation: Number(state.rotation),
            translateX: Number(state.translateX),
            translateY: Number(state.translateY),
            fillStyle: String(state.fillStyle),
          });
        case 'save':
          return () => stack.push({
            rotation: Number(state.rotation),
            translateX: Number(state.translateX),
            translateY: Number(state.translateY),
          });
        case 'restore':
          return () => {
            const restored = stack.pop();
            state.rotation = restored?.rotation ?? 0;
            state.translateX = restored?.translateX ?? 0;
            state.translateY = restored?.translateY ?? 0;
          };
        case 'rotate':
          return (angle: number) => { state.rotation = Number(state.rotation) + angle; };
        case 'beginPath': case 'closePath': case 'fill': case 'stroke':
        case 'moveTo': case 'lineTo': case 'arc': case 'rect': case 'clip':
        case 'strokeRect':
          return (...rect: number[]) => {
            if (state.strokeStyle === '#FF0000') frameRects.push(rect);
            if (state.strokeStyle === '#FF0000') frameWidths.push(Number(state.lineWidth));
          };
        case 'fillRect': case 'clearRect': case 'strokeText':
          return () => undefined;
        case 'translate':
          return (x: number, y: number) => {
            state.translateX = Number(state.translateX) + x;
            state.translateY = Number(state.translateY) + y;
          };
        case 'scale': case 'setLineDash': case 'setTransform':
        case 'resetTransform':
          return () => undefined;
        default:
          return undefined;
      }
    },
    set(_target, prop: string, value) {
      state[prop] = value;
      return true;
    },
  };
  return {
    ctx: new Proxy(state, handler) as unknown as CanvasRenderingContext2D,
    texts,
    frameWidths,
    frameRects,
  };
}

function series(overrides: Partial<ChartSeries> = {}): ChartSeries {
  return { name: 'Series', color: null, values: [1, 2], ...overrides };
}

function model(overrides: Partial<ChartModel> = {}): ChartModel {
  return {
    chartType: 'clusteredBar',
    title: null,
    categories: ['A', 'B'],
    series: [series()],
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
    ...overrides,
  };
}

function titleCall(texts: TextCall[], text: string): TextCall {
  const call = texts.find(candidate => candidate.text === text);
  expect(call, `missing title ${text}`).toBeDefined();
  return call as TextCall;
}

const WIDE: ChartRect = { x: 0, y: 0, w: 800, h: 260 };
const TALL: ChartRect = { x: 0, y: 0, w: 260, h: 800 };

describe('axis-title compatibility defaults', () => {
  it('keeps omitted axis-title text at a fixed 10pt for wide and tall charts', () => {
    for (const rect of [WIDE, TALL]) {
      const { ctx, texts } = recordingContext();
      renderChart(ctx, model({ valAxisTitle: 'Value' }), rect, 4 / 3);
      expect(titleCall(texts, 'Value').font).toContain('13.333333333333332px');
    }
  });

  it('uses side-aware defaults for left, right, and horizontal value axes', () => {
    const primary = recordingContext();
    renderChart(primary.ctx, model({ valAxisTitle: 'Left' }), WIDE, 1);
    expect(titleCall(primary.texts, 'Left').rotation).toBeCloseTo(-Math.PI / 2);

    const horizontal = recordingContext();
    renderChart(horizontal.ctx, model({
      chartType: 'clusteredBarH',
      catAxisTitle: 'Categories',
      valAxisTitle: 'Horizontal value',
    }), WIDE, 1);
    expect(titleCall(horizontal.texts, 'Categories').rotation).toBeCloseTo(-Math.PI / 2);
    expect(titleCall(horizontal.texts, 'Horizontal value').rotation).toBeCloseTo(0);

    const secondary = recordingContext();
    renderChart(secondary.ctx, model({
      series: [
        series(),
        series({ name: 'Secondary', values: [10, 20], seriesType: 'line', useSecondaryAxis: true }),
      ],
      secondaryValAxis: {
        min: null,
        max: null,
        title: 'Right',
        hidden: false,
        lineHidden: false,
        majorTickMark: 'out',
      },
    }), WIDE, 1);
    expect(titleCall(secondary.texts, 'Right').rotation).toBeCloseTo(-Math.PI / 2);
  });

  it('keeps authored size/orientation and theme face authoritative', () => {
    const { ctx, texts } = recordingContext();
    renderChart(ctx, model({
      valAxisTitle: 'Authored',
      valAxisTitleFontSizeHpt: 1200,
      valAxisTitleRotation: 1_800_000,
      valAxisTitleManualLayout: {
        xMode: 'edge', yMode: 'edge', x: 0.2, y: 0.1,
      },
      themeMajorFontLatin: 'Aptos Display',
      plotAreaManualLayout: {
        xMode: 'edge', yMode: 'edge', x: 0.2, y: 0.1, w: 0.6, h: 0.7,
      },
    }), WIDE, 1);
    const call = titleCall(texts, 'Authored');
    expect(call.font).toContain('12px');
    expect(call.font).toContain('Aptos Display');
    expect(call.rotation).toBeCloseTo(Math.PI / 6);
    // Turned by 30 degrees: a frame of 62 x 17.4 round a text of 56 x 12.
    expect(call.translateX).toBeCloseTo(160 + (62 * Math.cos(Math.PI / 6) + 17.4 / 2) / 2, 5);
    expect(call.translateY).toBeCloseTo(26 + (62 / 2 + 17.4 * Math.cos(Math.PI / 6)) / 2, 5);
  });

  it('keeps authored rot and vertical mode independent at paint time', () => {
    const { ctx, texts } = recordingContext();
    renderChart(ctx, model({
      valAxisTitle: 'Combined',
      valAxisTitleRotation: 1_800_000,
      valAxisTitleVerticalMode: 'vert270',
    }), WIDE, 1);
    expect(titleCall(texts, 'Combined').rotation).toBeCloseTo(-Math.PI / 3);
  });

  it('positions a manual vertical title by its rotated bounding box', () => {
    const { ctx, texts } = recordingContext();
    renderChart(ctx, model({
      valAxisTitle: 'Vertical',
      valAxisTitleRotation: -5_400_000,
      valAxisTitleVerticalMode: 'horz',
      valAxisTitleManualLayout: {
        xMode: 'edge', yMode: 'edge', x: 0.01, y: 0.1,
      },
    }), WIDE, 1);

    const call = titleCall(texts, 'Vertical');
    // 8 glyphs × 7px = 56px. After a quarter turn, the frame of the title is
    // 15×62, so edge coordinates (8,26) place its centre at (15.5,57).
    expect(call.translateX).toBeCloseTo(15.5);
    expect(call.translateY).toBeCloseTo(57);
  });

  it('keeps the frame of a manual title inside the chart', () => {
    const centre = (x: number, y: number, xMode: 'edge' | 'factor' = 'edge') => {
      const { ctx, texts } = recordingContext();
      renderChart(ctx, model({
        catAxisTitle: 'Category', catAxisTitleManualLayout: { xMode, yMode: xMode, x, y },
      }), WIDE, 1);
      const call = titleCall(texts, 'Category');
      return [call.translateX, call.translateY];
    };
    const [x, y] = centre(0.99, 0.99);
    expect(x).toBeCloseTo(WIDE.w - 31);
    expect(y).toBeCloseTo(WIDE.h - 7.5);
    // An offset of nothing leaves the title at its automatic place.
    const { ctx, texts } = recordingContext();
    renderChart(ctx, model({ catAxisTitle: 'Category' }), WIDE, 1);
    const automatic = titleCall(texts, 'Category');
    expect(centre(0, 0, 'factor')).toEqual([automatic.translateX, automatic.translateY]);
  });
});

describe('filled title frames', () => {
  const frame = {
    fillColors: ['FFF2CC'], fillPaintAuthored: true,
    lineColors: ['FF0000'], linePaintAuthored: true, lineWidthEmu: 25_400,
  };

  const chartStyleRoles = { title: {}, axisTitle: {} };

  it('paints each title in its text color over its own fill', () => {
    const { ctx, texts } = recordingContext();
    renderChart(ctx, model({
      chartStyleRoles,
      title: 'Chart title', titleFontColor: '112233', titleStyle: frame,
      catAxisTitle: 'Category title', catAxisTitleFontColor: '445566', catAxisTitleStyle: frame,
      valAxisTitle: 'Value title', valAxisTitleFontColor: '778899', valAxisTitleStyle: frame,
    }), WIDE, 1);
    expect(titleCall(texts, 'Chart title').fillStyle).toBe('#112233');
    expect(titleCall(texts, 'Category title').fillStyle).toBe('#445566');
    expect(titleCall(texts, 'Value title').fillStyle).toBe('#778899');
  });

  it.each([null, 2_000])('strokes the axis-title outline in points at font size %s', size => {
    const { ctx, frameWidths } = recordingContext();
    renderChart(ctx, model({
      chartStyleRoles,
      catAxisTitle: 'Category title', catAxisTitleStyle: frame, catAxisTitleFontSizeHpt: size,
    }), WIDE, 2);
    expect(frameWidths).toEqual([4]);
  });

  it('sizes the frame of a mixed title by its tallest run', () => {
    const { ctx, frameRects } = recordingContext();
    renderChart(ctx, model({
      chartStyleRoles, title: 'Big small', titleStyle: frame, titleFontSizeHpt: 1000,
      titleRichRuns: [{ text: 'Big', fontSizeHpt: 4000 }, { text: ' small' }],
    }), WIDE, 1);
    expect(frameRects[0]![3]).toBeCloseTo(40 * 1.2 + 3);
  });

  // PowerPoint control exports (chart-2332-titles): 3 pt beside the text, 1.5 pt
  // above and below the line box of the font.
  it.each([1, 2])('keeps the frame clear of the text at %i px per point', ptToPx => {
    const { ctx, texts, frameRects } = recordingContext();
    renderChart(ctx, model({
      chartStyleRoles,
      title: 'Chart title', titleStyle: frame, titleFontSizeHpt: 1000,
      catAxisTitle: 'Category title', catAxisTitleStyle: frame, catAxisTitleFontSizeHpt: 1000,
    }), WIDE, ptToPx);
    expect(frameRects).toHaveLength(2);
    for (const title of ['Chart title', 'Category title']) {
      const call = texts.find(text => text.text === title)!;
      ctx.font = call.font;
      const width = ctx.measureText(title).width;
      const rect = frameRects.find(([, , w]) => Math.abs(w - width - 6 * ptToPx) < 0.001);
      expect(rect).toBeDefined();
      expect(rect![3]).toBeCloseTo((12 + 3) * ptToPx);
    }
  });
});
