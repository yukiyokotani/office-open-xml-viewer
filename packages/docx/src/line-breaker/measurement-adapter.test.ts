import { describe, expect, it, vi } from 'vitest';
import type { LayoutTextSeg } from '../line-layout.js';
import type { MeasurementTextContext, VerticalGlyphMeasurementService } from '../layout/measurement-capabilities.js';
import { LineMeasurementAdapter } from './measurement-adapter.js';

describe('LineMeasurementAdapter', () => {
  it('measures interleaved faces with each run kerning rule and restores the caller state', () => {
    const context: MeasurementTextContext = {
      font: 'initial',
      fontKerning: 'auto',
      letterSpacing: '0px',
      measureText(text) {
        return {
          width: text.length * (this.font === 'wide' ? 20 : 10)
            + (this.fontKerning === 'normal' ? 5 : 0),
        } as TextMetrics;
      },
    };
    const adapter = new LineMeasurementAdapter(
      context,
      1,
      (segment) => segment.fontFamily ?? 'initial',
    );
    const narrow = {
      text: 'AB', fontFamily: 'narrow', fontSize: 10, kerning: 12,
    } as LayoutTextSeg;
    const wide = {
      text: 'AB', fontFamily: 'wide', fontSize: 10, kerning: 8,
    } as LayoutTextSeg;

    expect(adapter.measureSegment(narrow).width).toBe(20);
    expect(adapter.measureSegment(wide).width).toBe(45);
    expect(adapter.measureRunText(narrow, 'A').width).toBe(10);
    expect(adapter.measureWithFont('wide', 'A').width).toBe(20);
    expect(context.font).toBe('narrow');
    expect(context.fontKerning).toBe('auto');
  });

  it('measures untagged vertical text directly, without language stretches', () => {
    const context: MeasurementTextContext = {
      font: 'initial', fontKerning: 'auto', letterSpacing: '0px',
      measureText: (text) => ({ width: text.length * 10 } as TextMetrics),
    };
    const planned: string[] = [];
    const vertical: VerticalGlyphMeasurementService = {
      fingerprint: 'vertical-direct',
      measureRunInkExtra: () => 1,
      planRun: (input) => {
        planned.push(input.text);
        return Array.from(input.text, (character, index) => ({
          range: { start: index, end: index + 1 }, text: character, advancePt: 10,
        })) as unknown as ReturnType<VerticalGlyphMeasurementService['planRun']>;
      },
    };
    const adapter = new LineMeasurementAdapter(context, 1, () => 'face', vertical);
    const stretches = vi.spyOn(adapter as unknown as { languageStretches: () => unknown }, 'languageStretches');
    const segment = {
      text: '縦書き', fontFamily: 'face', fontSize: 10, verticalRun: true, charSpacing: -4,
    } as unknown as LayoutTextSeg;
    expect(adapter.verticalInkExtra(segment, segment.text)).toBe(1);
    const units = adapter.condensedAdvanceUnits(segment, segment.text, 0, undefined, () => {});
    expect(units?.kind).toBe('vertical-cells');
    expect(planned).toEqual([segment.text]);
    // Neither path takes the per-stretch branch for a segment of one language.
    expect(stretches).not.toHaveBeenCalled();
  });

  it('probes vertical cells of a segment with many language stretches in linear part reads', () => {
    const context: MeasurementTextContext = {
      font: 'initial', fontKerning: 'auto', letterSpacing: '0px', lang: 'inherit',
      measureText: (text) => ({ width: text.length * 10 } as TextMetrics),
    } as MeasurementTextContext;
    const vertical: VerticalGlyphMeasurementService = {
      fingerprint: 'vertical-parts',
      measureRunInkExtra: () => 1,
      planRun: (input) => Array.from(input.text, (character, index) => ({
        range: { start: index, end: index + 1 }, text: character, advancePt: 10,
      })) as unknown as ReturnType<VerticalGlyphMeasurementService['planRun']>,
    };
    // One `漢` per stretch, alternating two applied languages; every cell
    // is probed on its own, as character-grid layout does.
    const work = (count: number) => {
      let reads = 0;
      const parts = new Proxy(Array.from({ length: count }, (_, index) => Object.freeze({
        end: index + 1, lang: index % 2 ? 'zh-cn' : 'ja-jp',
      })), {
        get(target, key, receiver) {
          if (typeof key === 'string' && /^\d+$/u.test(key)) reads += 1;
          return Reflect.get(target, key, receiver);
        },
      });
      const text = '\u6f22'.repeat(count);
      const segment = {
        text, fontFamily: 'face', fontSize: 10, verticalRun: true, charSpacing: -4,
        textShapeRequest: { text, fontSizePt: 10, fonts: {}, substituteContext: { text, offset: 0 },
          canvasLanguagePin: { group: 'eastAsia', route: 'route', lang: 'ja-jp', parts } },
      } as unknown as LayoutTextSeg;
      const adapter = new LineMeasurementAdapter(context, 1, () => 'face', vertical);
      let extra = 0;
      let cells = 0;
      for (let index = 0; index < count; index += 1) {
        extra += adapter.verticalInkExtra(segment, text.slice(index, index + 1), index);
        const units = adapter.condensedAdvanceUnits(segment, text.slice(index, index + 1), index, undefined, () => {});
        cells += units?.kind === 'vertical-cells' ? units.cells.length : 0;
      }
      expect(extra).toBe(count);
      expect(cells).toBe(count);
      return reads;
    };
    const small = work(100);
    const large = work(400);
    // Binary search plus the intersecting part, per probe: about
    // log(parts) reads, never the whole list.
    expect(large).toBeLessThan(small * 6);
    expect(large).toBeLessThan(400 * 2 * 16);
  });
});
