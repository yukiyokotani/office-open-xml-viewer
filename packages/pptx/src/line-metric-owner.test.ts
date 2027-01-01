import { describe, expect, it, vi } from 'vitest';
import type { TextRunData } from '@silurus/ooxml-core';
import { parseFamilyList, SENTINELS, SENTINEL_UPM } from '@silurus/ooxml-core/internal/font-sources';
import { layoutParagraph, prepareSlideMath, renderTextBody, type RenderContext } from './renderer.js';
import type { Paragraph, TextBody } from './types.js';
import { powerPointCompatOffNaturalLine } from './powerpoint-line-metrics.js';
import { renderShape } from './render/shape.js';

// The line metric of a run is the box of the face that paints its text in the
// stack the renderer builds, proven with the route sentinels; the Far East
// class applies only to the face recorded by the DrawingML charset.

vi.mock('@silurus/ooxml-core/internal/font-sources', async (load) => {
  const actual = await load<typeof import('@silurus/ooxml-core/internal/font-sources')>();
  return { ...actual, fontFamilyKey: vi.fn(actual.fontFamilyKey) };
});
vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: async () => ({ source: {} }),
  tintMathRaster: () => ({}),
}));

const SENTINEL_NAMES: readonly string[] = SENTINELS.map((s) => s.family);
const GENERIC = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui']);

/** A realm with an installed Latin-only face, a served face under a private
 * family and library faces that draw everything. Boxes are distinct per face. */
interface FakeFace { family: string; style: string; weight: string; unicodeRange: string }

function realm(
  installedLatin: string, served: string, libraryFaces = true, latinBox: [number, number] = [0.8, 0.2],
  faces: FakeFace[] = [], lacks: readonly string[] = [],
) {
  const covers = (family: string, ch: string) => {
    if (SENTINEL_NAMES.includes(family)) return true;
    if (lacks.includes(family)) return false;
    if (family === installedLatin) return ch.codePointAt(0)! < 0x80;
    if (family === served) return true;
    // Generic faces, and library faces when the host has them, draw every
    // character.
    return GENERIC.has(family) || (libraryFaces && !family.startsWith('Absent'));
  };
  const box = (family: string) => family === installedLatin ? latinBox
    : family === served ? [0.9, 0.3] : GENERIC.has(family) ? [0.7, 0.3] : [1.0, 0.25];
  const ctx = {
    font: '',
    textBaseline: 'alphabetic',
    // Each realm is its own document with its own font set.
    canvas: { ownerDocument: { fonts: { forEach: (fn: (face: FakeFace) => void) => faces.forEach(fn) } } },
    measureText(text: string) {
      const split = /^(.*?)(\d*\.?\d+)px\s+(.+)$/su.exec(ctx.font)!;
      const size = Number(split[2]);
      const families = (parseFamilyList(split[3]!) ?? []).map((e) => e.name);
      const lead = families.find((f) => SENTINEL_NAMES.includes(f) || f === served || f === installedLatin
        || GENERIC.has(f) || (libraryFaces && !f.startsWith('Absent')))!;
      const sentinelLead = SENTINELS.find((s) => s.family === lead);
      let width = 0;
      let up = 0;
      let down = 0;
      for (const ch of text) {
        const family = families.find((f) => covers(f, ch));
        const sentinel = SENTINELS.find((s) => s.family === family);
        if (sentinel) {
          width += sentinel.advance * size / SENTINEL_UPM;
          up = Math.max(up, sentinel.inkUp * size / SENTINEL_UPM);
          down = Math.max(down, sentinel.inkDown * size / SENTINEL_UPM);
        } else {
          width += (0.5 + (family ? families.indexOf(family) : 9) / 100) * size;
          up = Math.max(up, 0.6 * size);
        }
      }
      const [ascent, descent] = sentinelLead
        ? [sentinelLead.ascent / SENTINEL_UPM, sentinelLead.descent / SENTINEL_UPM] : box(lead);
      // Canvas reports the font box from the current textBaseline.
      const shift = ctx.textBaseline === 'top' ? -ascent! * size
        : ctx.textBaseline === 'middle' ? -(ascent! - descent!) * size / 2 : 0;
      return {
        width, actualBoundingBoxAscent: up, actualBoundingBoxDescent: down,
        actualBoundingBoxLeft: 0, actualBoundingBoxRight: width,
        fontBoundingBoxAscent: ascent! * size + shift, fontBoundingBoxDescent: descent! * size - shift,
      } as TextMetrics;
    },
  };
  return new Proxy(ctx, {
    get: (target, key) => (key in target ? target[key as keyof typeof target] : () => undefined),
    set: (target, key, value) => { (target as Record<string | symbol, unknown>)[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
}

function paragraph(text: string, font: string, charset?: string): Paragraph {
  return {
    alignment: 'l', marL: 0, marR: 0, indent: 0, spaceBefore: null, spaceAfter: null,
    spaceLine: { type: 'pct', val: 100000 }, lvl: 0, bullet: { type: 'none' },
    defFontSize: null, defColor: null, defBold: null, defItalic: null, defFontFamily: null,
    tabStops: [], eaLnBrk: true,
    runs: [{
      type: 'text', text, bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 24, color: '000000', fontFamily: font,
      characterChildAttributes: { latin: { typeface: font, ...(charset ? { charset } : {}) } },
    } as TextRunData],
  } as Paragraph;
}

const metricOf = (ctx: CanvasRenderingContext2D, para: Paragraph, rc: RenderContext, text: string) => {
  const [line] = layoutParagraph(ctx, para, 1e6, 24, '#000', 1 / 12700, 0, false, false, 1, undefined, rc);
  return line!.segments.find((segment) => segment.text.includes(text))?.lineMetric;
};

describe('PowerPoint line metric of the painting face', () => {
  it('measures the fallback face that paints CJK after an installed Latin face', () => {
    const ctx = realm('Latin Face', '__served');
    const rc = { themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['latin face'] };
    const latin = metricOf(ctx, paragraph('Ab', 'Latin Face'), rc, 'A');
    expect(latin?.glyph).toEqual({ ascent: 0.8, descent: 0.2 });
    // The installed Latin face lacks the ideograph: a library face of the
    // stack paints it, and its box is the cluster's line metric.
    const cjk = metricOf(ctx, paragraph('一', 'Latin Face', '-128'), rc, '一');
    expect(cjk?.glyph).toEqual({ ascent: 1, descent: 0.25 });
    expect(cjk?.excel).toEqual(cjk?.glyph);
  });

  it('measures a served face of an absent family and applies the authored Far East class', () => {
    const ctx = realm('Latin Face', '__served');
    const rc = {
      themeMajorFont: null, themeMinorFont: null, dpr: 1,
      fontSources: { substitutions: new Map(), families: new Map([['absent face', '__served']]) },
    } as unknown as RenderContext;
    const metric = metricOf(ctx, paragraph('Ab', 'Absent Face', '-128'), rc, 'A');
    expect(metric?.glyph).toEqual({ ascent: 0.9, descent: 0.3 });
    // Far East class from the authored charset: 1.3 × the box, centred.
    expect(metric?.excel?.ascent).toBeCloseTo(0.9 + 0.18, 6);
    expect(metric?.excel?.descent).toBeCloseTo(0.3 + 0.18, 6);
    const latinClass = metricOf(ctx, paragraph('Ab', 'Absent Face', '0'), rc, 'A');
    expect(latinClass?.excel).toEqual({ ascent: 0.9, descent: 0.3 });
  });

  it('reads an embedded face\'s charset under its authored typeface', () => {
    const ctx = realm('Latin Face', '__served');
    const rc = {
      themeMajorFont: null, themeMinorFont: null, dpr: 1,
      embeddedFontAliases: new Map([['embedded face', '__embedded_face']]),
      embeddedFontAuthoredFamilies: new Map([['__embedded_face', 'Embedded Face']]),
    } as unknown as RenderContext;
    const metric = metricOf(ctx, paragraph('Ab', 'Embedded Face', '-128'), rc, 'A');
    // The private alias paints; the authored record's SHIFTJIS charset gives
    // the Far East box (1.3 × 1.25 em, centred).
    expect(metric?.glyph).toEqual({ ascent: 1, descent: 0.25 });
    expect(metric?.excel?.ascent).toBeCloseTo(1 + 0.1875, 6);
    expect(metric?.excel?.descent).toBeCloseTo(0.25 + 0.1875, 6);
    // Without a record, as from a theme font, a face that draws East Asian
    // letters has the class in a body of natural lines, for Latin text too.
    const excel = (text: string, natural: RenderContext, charset?: string) =>
      metricOf(ctx, paragraph(text, 'Embedded Face', charset), natural, text)?.excel;
    const natural = { ...rc, naturalLines: true } as RenderContext;
    expect(excel('一', natural)).toEqual(metric?.excel);
    expect(excel('Ab', natural)).toEqual(metric?.excel);
    expect(excel('Ab', natural, '0')).toEqual({ ascent: 1, descent: 0.25 });
    expect(excel('Ab', rc)).toEqual({ ascent: 1, descent: 0.25 });
    // A face without East Asian letters stays outside.
    const latin = { ...natural, officeInstalledFamilies: ['latin face'] } as RenderContext;
    expect(metricOf(ctx, paragraph('Ab', 'Latin Face'), latin, 'A')?.excel).toEqual({ ascent: 0.8, descent: 0.2 });
  });

  it('sizes a line with a symbol by the symbol font, so its text box keeps the metric lines', () => {
    const arrow = (sym: string) => {
      const para = paragraph('Ab ', 'Latin Face');
      return { ...para, runs: [...para.runs, { ...para.runs[0], text: '\uf0df', fontFamilySym: sym }] } as Paragraph;
    };
    const rc = {
      themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['latin face'],
    } as RenderContext;
    // No Wingdings on the host: the arrow is converted, its line is not.
    const converted = metricOf(realm('Latin Face', '__served'), arrow('Wingdings'), rc, '←');
    expect(converted?.share).toBeCloseTo(1841 / (1841 + 432), 6);
    // The host's own face is measured.
    const kept = { ...rc, symbolFaces: {
      draws: () => true, segments: (text: string) => [{ text, mapped: false }],
    } } as unknown as RenderContext;
    expect(metricOf(realm('Latin Face', 'Wingdings'), arrow('Wingdings'), kept, '\uf0df')?.glyph)
      .toEqual({ ascent: 0.9, descent: 0.3 });
    // An arrow in the second line does not move the first one.
    const baselines = (second: Paragraph, context = rc) => {
      const ctx = realm('Latin Face', '__served');
      const at: number[] = [];
      ctx.fillText = (_text: string, _x: number, y: number) => { at.push(y); };
      renderTextBody(ctx, {
        verticalAnchor: 't', paragraphs: [paragraph('Ab', 'Latin Face'), second],
        defaultFontSize: 24, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'none', vert: 'horz', autoFit: 'sp',
      } as unknown as TextBody, 0, 0, 400, 100, 1 / 12700, null, 0, false, false, '#000000', undefined, context);
      return at;
    };
    expect(baselines(arrow('Wingdings'))[0]).toBeCloseTo(baselines(paragraph('Ab', 'Latin Face'))[0]!, 6);
    // A larger symbol between runs opens the line by the symbol font alone:
    // the descent of a 24 pt line and the ascent of a 38.4 pt line of Symbol.
    const large = arrow('Symbol');
    const text = large.runs[0]!;
    large.runs = [text, { ...large.runs[1]!, fontSize: 38.4 } as TextRunData, text];
    const convert = { ...rc, symbolFaces: {
      draws: () => false, segments: () => [{ text: '⇓', mapped: true }],
    } } as unknown as RenderContext;
    const [first, second] = baselines(large, convert);
    expect(second! - first!).toBeCloseTo(1.2 * (24 * 0.2 + 38.4 * (2059 / 2509)), 4);
    // At the end of the paragraph, its mark has the run's latin face.
    large.runs = large.runs.slice(0, 2);
    const [above, last] = baselines(large, convert);
    expect(last! - above!).toBeCloseTo(1.2 * (24 * 0.2 + 38.4 * (2059 / 2509) / (2059 / 2509 + 0.2)), 4);
  });

  it('keeps answers per render, so another canvas or replaced faces are measured afresh', () => {
    const render = (): RenderContext => ({
      themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['latin face'],
    });
    const first = metricOf(realm('Latin Face', '__served'), paragraph('Ab', 'Latin Face'), render(), 'A');
    // Same font string, another realm (a foreign canvas, or the same family
    // replaced by a face of another box): the next render measures it.
    const second = metricOf(realm('Latin Face', '__served', true, [0.75, 0.25]), paragraph('Ab', 'Latin Face'), render(), 'A');
    expect(first?.glyph).toEqual({ ascent: 0.8, descent: 0.2 });
    expect(second?.glyph).toEqual({ ascent: 0.75, descent: 0.25 });
  });

  /** `ctx` with its measurements counted. */
  const counting = (ctx: CanvasRenderingContext2D) => {
    const count = { calls: 0 };
    const measure = ctx.measureText.bind(ctx);
    ctx.measureText = (text: string) => { count.calls += 1; return measure(text); };
    return count;
  };
  const renderContext = (extra: Partial<RenderContext> = {}): RenderContext => ({
    themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['latin face'], ...extra,
  });

  it('proves the face of Latin text once per font, not once per character', () => {
    const measurements = (text: string) => {
      const ctx = realm('Latin Face', '__served');
      const count = counting(ctx);
      metricOf(ctx, paragraph(text, 'Latin Face'), renderContext(), text[0]!);
      return count.calls;
    };
    // Each further character costs its own advance at most.
    const few = measurements('ab');
    expect(measurements('abcdefghijklmnopqrstuvwxyz') - few).toBeLessThanOrEqual(24);
  });

  it('takes the East Asian letters of a web font in parts from its ranges, without measuring them', () => {
    const asked = (...ranges: string[]) => {
      const faces = ranges.map((unicodeRange) => ({ family: 'Web Face', style: 'normal', weight: '400', unicodeRange }));
      const ctx = realm('Latin Face', 'Web Face', true, [0.8, 0.2], faces);
      const measure = ctx.measureText.bind(ctx);
      let probed = false;
      ctx.measureText = (text: string) => { probed ||= /[\u4e00\uac00]/u.test(text); return measure(text); };
      const rc = renderContext({ officeInstalledFamilies: ['web face'], naturalLines: true });
      const box = metricOf(ctx, paragraph('Ab', 'Web Face'), rc, 'A')!;
      return { farEast: box.excel!.ascent > box.glyph!.ascent, probed };
    };
    expect(asked('U+0-FF', 'U+4E00-4EFF')).toEqual({ farEast: true, probed: false });
    expect(asked('U+0-FF', 'U+AC00-ACFF')).toEqual({ farEast: true, probed: false });
    expect(asked('U+0-FF', 'U+100-17F')).toEqual({ farEast: false, probed: false });
    // No range stated, or no registered face: the face is measured.
    expect(asked('U+0-10FFFF')).toEqual({ farEast: true, probed: true });
    expect(asked()).toEqual({ farEast: true, probed: true });
  });

  it('takes a fitted line from the authored face or its declared substitute, not from another of the stack', () => {
    const line = (family: string, charset?: string, substitutions = new Map(), natural = true) => metricOf(
      realm('Latin Face', '__served'), paragraph('Ab', family, charset), renderContext({
        officeInstalledFamilies: ['latin face'], ...(natural ? { naturalLines: 'fitted' as const } : {}),
        fontSources: { substitutions, families: new Map([['served face', '__served']]) } as never,
      }), 'A')!.excel!;
    const height = (box: { ascent: number; descent: number }) => +(box.ascent + box.descent).toFixed(6);
    expect(height(line('Served Face', '0'))).toBe(1.2);
    expect(line('Served Face', '0')).toEqual({ ascent: 0.9, descent: 0.3 });
    expect(line('Absent Face', '0', new Map([['absent face', { family: 'Served Face' }]]))).toEqual({ ascent: 0.9, descent: 0.3 });
    // The stack ends in a library face or a generic with a box of its own.
    for (const charset of [undefined, '0', '-128']) {
      const box = line('Absent Face', charset);
      expect(height(box)).toBe(1.2);
      const measured = line('Absent Face', charset, new Map(), false);
      expect(metricOf(realm('Latin Face', '__served'), paragraph('Ab', 'Absent Face', charset),
        renderContext({ naturalLines: true }), 'A')!.excel).toEqual(measured);
      expect(height(measured)).not.toBe(1.2);
      expect(box.ascent / 1.2).toBeCloseTo(measured.ascent / height(measured), 6);
    }
  });

  it('keeps a line of natural height that mixes faces within the higher of its known and its assumed box', () => {
    const face = (ascent: number, descent: number, standIn?: true) =>
      ({ share: ascent / (ascent + descent), glyph: { ascent, descent }, excel: { ascent, descent }, standIn });
    const line = (...runs: [number, ReturnType<typeof face>][]) => {
      const box = powerPointCompatOffNaturalLine(runs.map(([sizePx, metrics]) => ({ sizePx, face: metrics })));
      return [box.ascent, box.ascent + box.descent].map((value) => +value.toFixed(6));
    };
    const [high, low] = [face(1.0, 0.2, true), face(0.8, 0.4, true)];
    // Two absent faces share one line of 1.2 × size, split where both reach.
    expect(line([10, high], [10, low])).toEqual([+(12 * 10 / 14).toFixed(6), 12]);
    expect(line([10, high], [20, low])[1]).toBe(24);
    // A known face beside one: the higher of the two.
    expect(line([10, face(0.8, 0.3)], [10, high])[1]).toBe(12);
    expect(line([10, face(0.7, 0.6)], [10, high])[1]).toBe(13);
    expect(line([10, face(1.1, 0.5)], [10, high])).toEqual([11, 16]);
    // Known faces alone keep their union.
    expect(line([10, face(1.0, 0.2)], [10, face(0.8, 0.4)])).toEqual([10, 14]);
  });

  it.each([undefined, 't', 'ctr', 'b'] as const)('spaces the lines of a present face with a symbol of a fallback face by 1.2 × size, fontAlgn %s', (fontAlgn) => {
    const ctx = realm('Latin Face', '__served', true, [0.7, 0.3]);
    const tops: number[] = [];
    ctx.fillText = (piece: string, _x: number, y: number) => { if (piece.startsWith('Step')) tops.push(y); };
    const body = {
      verticalAnchor: 't', paragraphs: Array.from({ length: 3 }, () => ({ ...paragraph('Step \u25a0 gyp', 'Latin Face'), fontAlgn })),
      defaultFontSize: 24, defaultBold: null, defaultItalic: null, compatLnSpc: false,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
    } as unknown as TextBody;
    renderTextBody(ctx, body, 0, 0, 4000, 400, 1 / 12700, null, 0, false, false, '#000000', undefined, renderContext({ naturalLines: 'fitted' }));
    expect(tops).toHaveLength(3);
    expect(tops[1]! - tops[0]!).toBeCloseTo(1.2 * 24, 5);
    expect(tops[2]! - tops[1]!).toBeCloseTo(1.2 * 24, 5);
  });

  // `textRect` is dsp:txXfrm, which only SmartArt drawings have.
  it('keeps the assumed line to SmartArt text; another body takes the line of the painting face', () => {
    const pitch = (textRect?: object) => {
      const ctx = Object.assign(realm('Latin Face', '__served'), { getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }) });
      const tops: number[] = [];
      ctx.fillText = (_text: string, _x: number, y: number) => { tops.push(y); };
      const px = 12700;
      renderShape(ctx, {
        type: 'shape', x: 0, y: 0, width: 400 * px, height: 200 * px, rotation: 0, flipH: false, flipV: false,
        geometry: 'rect', fill: null, stroke: null, custGeom: null, textRect,
        textBody: {
          verticalAnchor: 't', paragraphs: [paragraph('Ab', 'Absent Face'), paragraph('Ab', 'Absent Face')],
          defaultFontSize: 24, defaultBold: null, defaultItalic: null, compatLnSpc: false,
          lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
        },
      } as never, 1 / px, '#000000', undefined, renderContext());
      return tops[1]! - tops[0]!;
    };
    expect(pitch({ x: 0, y: 0, width: 400 * 12700, height: 200 * 12700 })).toBeCloseTo(1.2 * 24, 5);
    expect(pitch()).not.toBeCloseTo(1.2 * 24, 1);
  });

  it('asks an installed face for East Asian letters once in the process, with one measurement', () => {
    const render = (family: string, faces: FakeFace[] = [], realmFaces = {}) => {
      const ctx = realm('Latin Face', '__served', true, [0.8, 0.2], faces);
      const measure = ctx.measureText.bind(ctx);
      let asked = 0;
      ctx.measureText = (text: string) => { asked += /[\u4e00\uac00]/u.test(text) ? 1 : 0; return measure(text); };
      const rc = renderContext({
        officeInstalledFamilies: [family.toLowerCase()], naturalLines: true, realmFaces: () => realmFaces,
      });
      const box = metricOf(ctx, paragraph('Ab', family), rc, 'A')!;
      return { farEast: box.excel!.ascent > box.glyph!.ascent, asked };
    };
    const one = {};
    // Both route sentinels alone, once per state of the realm's faces, then the face.
    expect(render('Library Face', [], one)).toEqual({ farEast: true, asked: 3 });
    expect(render('Second Library Face', [], one)).toEqual({ farEast: true, asked: 1 });
    // Another presentation, whose own state of the faces is a new one.
    expect(render('Library Face')).toEqual({ farEast: true, asked: 0 });
    // A registered face may be another one in each presentation.
    const embedded = [{ family: 'Library Face', style: 'normal', weight: '400', unicodeRange: 'U+0-10FFFF' }];
    expect(render('Library Face', embedded)).toEqual({ farEast: true, asked: 3 });
    expect(render('Library Face', embedded)).toEqual({ farEast: true, asked: 3 });
  });

  it('compares the names of a painting face once per render in bodies of natural lines', async () => {
    const compared = async (bodies: number, natural: boolean, charset?: string) => {
      const { fontFamilyKey } = await import('@silurus/ooxml-core/internal/font-sources');
      const calls = vi.mocked(fontFamilyKey).mock.calls;
      const before = calls.length;
      const [ctx, rc] = [realm('Latin Face', '__served'), renderContext()];
      const body = {
        verticalAnchor: 't', paragraphs: Array.from({ length: 5 }, () => paragraph('Some words of text', 'Latin Face', charset)),
        defaultFontSize: 24, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
        ...(natural && { compatLnSpc: false }),
      } as TextBody;
      for (let i = 0; i < bodies; i += 1) {
        renderTextBody(ctx, body, 0, 0, 4000, 400, 1 / 12700, null, 0, false, false, '#000000', undefined, rc);
      }
      return calls.length - before;
    };
    for (const charset of [undefined, '-128']) {
      const extra = await compared(20, true, charset) - await compared(20, false, undefined);
      expect(extra).toBeLessThanOrEqual(2);
    }
  });

  it('proves a named face once for all renders while the realm\'s faces are unchanged', () => {
    const measurements = (family: string, ...renders: Partial<RenderContext>[]) => {
      const ctx = realm('Latin Face', '__served', false);
      const count = counting(ctx);
      return renders.map((extra) => {
        const before = count.calls;
        expect(metricOf(ctx, paragraph('Ab', family), renderContext(extra), 'A')).toBeDefined();
        return count.calls - before;
      });
    };
    const [faces, changed] = [{}, {}];
    const kept = { realmFaces: () => faces };
    const [first, second, third] = measurements('Latin Face', kept, kept, { realmFaces: () => changed });
    expect(second).toBeLessThan(first! / 3);
    // Another state of the faces: asked afresh.
    expect(third).toBe(first);
    // Faces that cannot be followed: every render asks.
    expect(measurements('Latin Face', {}, { realmFaces: () => undefined })).toEqual([first, first]);
    // A generic family is another face in another canvas language, which one
    // canvas inherits and another does not: every render asks.
    const [once, again] = measurements('Absent Face', kept, kept);
    expect(again).toBe(once);
  });

  it('asks again for a face named after a generic, which another canvas may draw with', () => {
    // The CJK library faces follow the generic for a mark of no script. This
    // canvas's generic lacks it; that of a canvas in another language has it.
    const faces = {};
    const glyph = (lacks: string[], extra: Partial<RenderContext>) =>
      metricOf(realm('Latin Face', '__served', true, [0.8, 0.2], [], ['Noto Sans', 'Arial', ...lacks]),
        paragraph('※', 'Latin Face'), renderContext(extra), '※')?.glyph;
    const kept = { realmFaces: () => faces };
    const [lacking, drawing] = [glyph(['sans-serif'], {}), glyph([], {})];
    expect(lacking).not.toEqual(drawing);
    expect(glyph(['sans-serif'], kept)).toEqual(lacking);
    expect(glyph([], kept)).toEqual(drawing);
  });

  it('measures a family registered in unicode-range parts by the part with the space', () => {
    const rc = (): RenderContext => ({
      themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['latin face'],
    });
    const split: FakeFace[] = [
      { family: 'Latin Face', style: 'normal', weight: '400', unicodeRange: 'U+0-7F' },
      { family: 'Latin Face', style: 'normal', weight: '400', unicodeRange: 'U+3000-9FFF' },
    ];
    const partOf = (faces: FakeFace[]) =>
      metricOf(realm('Latin Face', '__served', true, [0.8, 0.2], faces), paragraph('Ab', 'Latin Face'), rc(), 'A');
    expect(partOf(split)?.glyph).toEqual({ ascent: 0.8, descent: 0.2 });
    // Another part than the one with the space paints the run: the box may be
    // another design's, so the ordinary line model stays.
    expect(partOf([{ ...split[0]!, unicodeRange: 'U+0-40' }, { ...split[1]!, unicodeRange: 'U+41-7F' }])).toBeUndefined();
    // One registered face for the run's style and weight: its box is the run's.
    const one: FakeFace[] = [split[0]!, { ...split[1]!, style: 'italic' }];
    expect(metricOf(realm('Latin Face', '__served', true, [0.8, 0.2], one), paragraph('Ab', 'Latin Face'),
      rc(), 'A')?.glyph).toEqual({ ascent: 0.8, descent: 0.2 });
  });

  describe('with letters outside the measured unicode-range part', () => {
    const part = (unicodeRange: string): FakeFace => ({ family: 'Web Face', style: 'normal', weight: '400', unicodeRange });
    const parts = [part('U+400-4FF'), part('U+100-17F'), part('U+0-FF')];
    const context = () => realm('Latin Face', 'Web Face', true, [0.8, 0.2], parts);
    const rc = (): RenderContext => ({
      themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['web face'],
    });
    const runsOf = (...runs: { text: string; color?: string; highlight?: string }[]): Paragraph => {
      const para = paragraph('', 'Web Face');
      return { ...para, runs: runs.map((run) => ({ ...para.runs[0], ...run }) as TextRunData) };
    };
    const segments = (para: Paragraph, width = 1e6) =>
      layoutParagraph(context(), para, width, 24, '#000', 1 / 12700, 0, false, false, 1, undefined, rc())
        .flatMap((line) => line.segments);

    it('keeps each word whole, without a metric', () => {
      for (const text of ['Zażółć gęślą jaźń', 'Мир Zazolc и труд']) {
        const drawn = segments(runsOf({ text }));
        expect(drawn.map((segment) => segment.text)).toEqual([text]);
        expect(drawn[0]!.lineMetric).toBeUndefined();
      }
      const [plain] = segments(runsOf({ text: 'Zazolc gesla' }));
      expect(plain!.lineMetric?.glyph).toEqual({ ascent: 0.9, descent: 0.3 });
    });

    it('decides for the whole paragraph, across run and line boundaries', () => {
      expect(segments(runsOf({ text: 'Zazol' }, { text: 'ć' })).map((segment) => segment.text)).toEqual(['Zazolć']);
      const drawn = segments(runsOf({ text: 'Lodz i ' }, { text: 'świat', color: 'FF0000' }), 60);
      expect(drawn.length).toBeGreaterThan(1);
      expect(drawn.every((segment) => segment.lineMetric === undefined)).toBe(true);
    });

    it('justifies and highlights a word as one piece', () => {
      const text = 'Zażółć gęślą jaźń Łódź świat oraz inne słowa';
      const body = {
        verticalAnchor: 't', paragraphs: [{ ...runsOf({ text, highlight: 'FFFF00' }), alignment: 'just' }],
        defaultFontSize: 24, defaultBold: null, defaultItalic: null,
        lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
      } as TextBody;
      const ctx = context();
      const words: string[] = [];
      const bands: { y: number; height: number }[] = [];
      ctx.fillText = (piece: string) => { words.push(...piece.trim().split(' ')); };
      ctx.fillRect = (_x: number, y: number, _w: number, height: number) => { bands.push({ y, height }); };
      renderTextBody(ctx, body, 0, 0, 260, 400, 1 / 12700, null, 0, false, false, '#000000', undefined, rc());
      expect(words.filter(Boolean)).toEqual(text.split(' '));
      // One band height, and one top per line.
      expect(new Set(bands.map((band) => band.height)).size).toBe(1);
      expect(new Set(bands.map((band) => band.y)).size).toBeLessThan(5);
    });

    it('stacks a word in even cells', () => {
      const pitches = (text: string) => {
        const body = {
          verticalAnchor: 't', paragraphs: [runsOf({ text })],
          defaultFontSize: 24, defaultBold: null, defaultItalic: null,
          lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'wordArtVert', autoFit: 'none',
        } as TextBody;
        const ctx = context();
        const tops: number[] = [];
        ctx.fillText = (_piece: string, _x: number, y: number) => { tops.push(y); };
        renderTextBody(ctx, body, 0, 0, 260, 400, 1 / 12700, null, 0, false, false, '#000000', undefined, rc());
        return tops.slice(1).map((y, index) => +(y - tops[index]!).toFixed(3));
      };
      // 7/6 of the library box (1.15 em), and of the measured one (1.2 em).
      expect(pitches('aż bó')).toEqual([32.2, 64.4, 32.2]);
      expect(pitches('ab bo')).toEqual([33.6, 67.2, 33.6]);
    });
  });

  it('measures the box under the alphabetic baseline whatever the caller left set', () => {
    for (const baseline of ['top', 'middle'] as const) {
      const ctx = realm('Latin Face', '__served');
      ctx.textBaseline = baseline;
      const rc = { themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['latin face'] };
      expect(metricOf(ctx, paragraph('Ab', 'Latin Face'), rc, 'A')?.glyph).toEqual({ ascent: 0.8, descent: 0.2 });
      expect(ctx.textBaseline).toBe(baseline);
    }
  });

  it('uses the measured generic owner for both the hard default and a missing face', () => {
    const ctx = realm('Latin Face', '__served', false);
    const rc = { themeMajorFont: null, themeMinorFont: null, dpr: 1 };
    for (const family of ['sans-serif', 'Absent Face']) {
      const metric = metricOf(ctx, paragraph('Ab', family, '-128'), rc, 'A');
      expect(metric?.share).toBeCloseTo(0.7);
      expect(metric?.excel).toEqual({ ascent: 0.7, descent: 0.3 });
    }
  });
});

it('keeps the lines of a body with an equation, but for the height of a tall one', async () => {
  const baselines = async (ascentEm?: number) => {
    const math = {
      loadMathJax: async () => {},
      mathMLToSvg: async () => ({ svg: '<svg/>', widthEm: 1, ascentEm, descentEm: 0.1 }),
    };
    const paragraphs = ['One', 'Two', 'End'].map((text) => paragraph(text, 'Latin Face'));
    if (ascentEm) {
      paragraphs[1]!.runs.push({ type: 'math', nodes: [{ kind: 'run', text: 'x', style: 'italic' }], display: false, fontSize: 24 } as never);
    }
    const body = {
      verticalAnchor: 't', paragraphs, defaultFontSize: 24, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'sp', numCol: 1, spcCol: 0,
    } as unknown as TextBody;
    await prepareSlideMath({ elements: [{ type: 'shape', textBody: body }] } as never, math as never);
    // The font box is taller than 1.2 em, which the ordinary spAutoFit rule follows.
    const ys: number[] = [];
    const ctx = new Proxy(realm('Latin Face', '__served', true, [1.2, 0.3]), {
      get: (target, key) => (key === 'fillText'
        ? (_text: string, _x: number, y: number) => { ys.push(Math.round(y * 10) / 10); }
        : target[key as keyof typeof target]),
    });
    renderTextBody(ctx, body, 0, 0, 300, 300, 1 / 12700, null, 0, false, false, '#000000', undefined,
      { themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['latin face'], math } as never);
    return ys;
  };
  // 1.2 em lines split at 80 % (1.2 of 1.5 em).
  const plain = await baselines();
  expect(plain).toEqual([23, 51.8, 80.6]);
  expect(await baselines(0.7)).toEqual(plain);
  // 1.5 em and the leading of .15 em stand above the baseline instead of .96 em.
  expect(await baselines(1.5)).toEqual([23, 68.4, 97.2]);
});

it('gives a line the height of its larger equation wherever that stands', () => {
  const equation = (fontSize: number) => ({ type: 'math', nodes: [], display: false, fontSize }) as never;
  const baselines = (size: number, arrange: (runs: Paragraph['runs']) => void) => {
    const paragraphs = [0, 1].map(() => {
      const para = paragraph('Hg', 'Latin Face');
      (para.runs[0] as TextRunData).fontSize = size;
      arrange(para.runs);
      return para;
    });
    const body = {
      verticalAnchor: 't', paragraphs, defaultFontSize: size, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none', numCol: 1, spcCol: 0,
    } as unknown as TextBody;
    const ys: number[] = [];
    const ctx = new Proxy(realm('Latin Face', '__served', true, [0.75, 0.25]), {
      get: (target, key) => (key === 'fillText'
        ? (text: string, _x: number, y: number) => { if (text === 'Hg') ys.push(Math.round(y * 10) / 10); }
        : target[key as keyof typeof target]),
    });
    renderTextBody(ctx, body, 0, 0, 300, 300, 1 / 12700, null, 0, false, false, '#000000', undefined,
      { themeMajorFont: null, themeMinorFont: null, dpr: 1, officeInstalledFamilies: ['latin face'] } as never);
    return ys;
  };
  const text = baselines(32, () => {});
  expect(text).toEqual([28.8, 67.2]);
  expect(baselines(12, (runs) => runs.push(equation(32)))).toEqual(text);
  expect(baselines(12, (runs) => runs.unshift(equation(32)))).toEqual(text);
  // A smaller equation leaves the line to the text.
  expect(baselines(32, (runs) => runs.unshift(equation(12)))).toEqual(text);
});
