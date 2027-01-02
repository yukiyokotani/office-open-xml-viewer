import { describe, it, expect } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { installImageBitmapShim, installOffscreenCanvasShim, type NodeCanvasFactory } from './render.ts';
import { importForTests, loadSkiaForTests } from './test-imports';
import { storedZip } from './test-ooxml-package.ts';

/**
 * IX2 findText END-TO-END on the real demo pptx: parse → render each slide
 * capturing real `onTextRun` runs → PptxFindController → find a known word →
 * assert its `{ slide }` + reconstructed text, then feed the real match slices
 * to buildPptxHighlightLayer with a REAL skia measurer and assert the box lands
 * inside its shape group on the drawn glyph run.
 */
const skia = await loadSkiaForTests();
type Skia = typeof import('skia-canvas');
const { Canvas } = (skia ?? {}) as Skia;

const factory: NodeCanvasFactory = {
  createCanvas: (w, h) => new Canvas(w, h) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
  loadImage: (async () => {
    throw new Error('unused');
  }) as unknown as NodeCanvasFactory['loadImage'],
};

const HERE = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(HERE, '../../..');
const RENDERER_PATH = resolve(ROOT, 'packages/pptx/src/renderer.ts');
const FIND_PATH = resolve(ROOT, 'packages/pptx/src/find.ts');
const HIGHLIGHT_PATH = resolve(ROOT, 'packages/pptx/src/find-highlight-layer.ts');

const pptxMod = skia ? await importForTests(() => import('./pptx.ts'), './pptx.ts (pptx WASM)') : null;
const rendererMod = skia
  ? await importForTests(() => import(RENDERER_PATH), 'packages/pptx/src/renderer.ts')
  : null;
const findMod = skia ? await importForTests(() => import(FIND_PATH), 'packages/pptx/src/find.ts') : null;
const highlightMod = skia
  ? await importForTests(() => import(HIGHLIGHT_PATH), 'packages/pptx/src/find-highlight-layer.ts')
  : null;

const DEMO = resolve(ROOT, 'packages/pptx/public/demo/sample-1.pptx');
const haveDemo = existsSync(DEMO);

interface FakeEl {
  innerHTML: string;
  style: Record<string, string> & { cssText: string };
  children: FakeEl[];
  appendChild(c: FakeEl): void;
}
function makeEl(): FakeEl {
  const style: Record<string, string> = {};
  return {
    innerHTML: '',
    children: [],
    style: new Proxy(style as Record<string, string> & { cssText: string }, {
      set(t, p: string, v: string) {
        if (p === 'cssText') {
          for (const d of v.split(';')) {
            const i = d.indexOf(':');
            if (i > 0) t[d.slice(0, i).trim()] = d.slice(i + 1).trim();
          }
          t.cssText = v;
        } else t[p] = v;
        return true;
      },
    }),
    appendChild(c: FakeEl) {
      this.children.push(c);
    },
  };
}

type Run = {
  text: string;
  inShapeX: number;
  inShapeY: number;
  w: number;
  h: number;
  font: string;
  fontSize: number;
  shapeX: number;
  shapeY: number;
  shapeW: number;
  shapeH: number;
  rotation: number;
};

describe.skipIf(!skia || !pptxMod || !rendererMod || !findMod || !highlightMod || !haveDemo)(
  'IX2 pptx findText + highlight on the demo fixture',
  () => {
    async function collectSlides(bytes: Uint8Array = readFileSync(DEMO)): Promise<Run[][]> {
      const restore = [installOffscreenCanvasShim(factory), installImageBitmapShim(factory)];
      try {
        const { materializePptxPresentation } = pptxMod as { materializePptxPresentation: (b: Uint8Array) => Promise<{ slides: unknown[]; slideWidth: number; slideHeight: number; defaultTextColor?: string; majorFont?: unknown; minorFont?: unknown; hlinkColor?: unknown }> };
        const { renderSlide } = rendererMod as {
          renderSlide: (
            canvas: unknown,
            slide: unknown,
            sw: number,
            sh: number,
            opts: Record<string, unknown>,
            onTextRun?: (r: Run) => void,
          ) => Promise<unknown>;
        };
        const pres = await materializePptxPresentation(bytes);
        const out: Run[][] = [];
        for (let s = 0; s < pres.slides.length; s++) {
          const canvas = new Canvas(960, 540);
          const runs: Run[] = [];
          await renderSlide(
            canvas,
            pres.slides[s],
            pres.slideWidth,
            pres.slideHeight,
            {
              width: 960,
              dpr: 1,
              defaultTextColor: pres.defaultTextColor,
              majorFont: pres.majorFont,
              minorFont: pres.minorFont,
              hlinkColor: pres.hlinkColor ?? null,
              fetchMedia: async () => new Blob([]),
              fetchImage: async () => new Blob([]),
              skipMediaControls: true,
            },
            (r: Run) => runs.push(r),
          );
          out.push(runs);
        }
        return out;
      } finally {
        restore.forEach((r) => r());
      }
    }

    it('finds a known word and reports its slide + original-case text', async () => {
      const slides = await collectSlides();
      const { PptxFindController } = findMod as {
        PptxFindController: new (
          count: () => number,
          collect: (s: number) => Promise<Run[]>,
        ) => {
          find: (q: string) => Promise<{ text: string; location: { slide: number } }[]>;
          next: () => unknown;
          slideHighlights: (s: number) => { slices: { runIndex: number; start: number; end: number }[]; active: boolean }[];
        };
      };
      const ctrl = new PptxFindController(
        () => slides.length,
        (s) => Promise.resolve(slides[s] ?? []),
      );
      const matches = await ctrl.find('forest');
      expect(matches.length).toBeGreaterThanOrEqual(1);
      expect(matches[0].text.toLowerCase()).toBe('forest');
      expect(matches[0].location.slide).toBeGreaterThanOrEqual(0);
    });

    it('places the highlight box inside its shape group on the drawn run', async () => {
      const slides = await collectSlides();
      const { PptxFindController } = findMod as {
        PptxFindController: new (
          count: () => number,
          collect: (s: number) => Promise<Run[]>,
        ) => {
          find: (q: string) => Promise<{ location: { slide: number } }[]>;
          slideHighlights: (s: number) => { slices: { runIndex: number; start: number; end: number }[]; active: boolean }[];
        };
      };
      const { buildPptxHighlightLayer } = highlightMod as {
        buildPptxHighlightLayer: (
          layer: unknown,
          runs: Run[],
          matches: { slices: { runIndex: number; start: number; end: number }[]; active: boolean }[],
          w: number,
          h: number,
          measureForFont: (font: string) => (s: string) => number,
        ) => void;
      };
      const ctrl = new PptxFindController(
        () => slides.length,
        (s) => Promise.resolve(slides[s] ?? []),
      );
      const matches = await ctrl.find('forest');
      const slide = matches[0].location.slide;
      const runs = slides[slide];
      const highlights = ctrl.slideHighlights(slide);

      const mcanvas = new Canvas(1, 1);
      const mctx = mcanvas.getContext('2d') as unknown as { font: string; measureText: (s: string) => { width: number } };
      const measureForFont = (font: string) => {
        mctx.font = font;
        return (s: string) => mctx.measureText(s).width;
      };

      const layer = makeEl();
      const prevDoc = (globalThis as { document?: unknown }).document;
      (globalThis as { document?: unknown }).document = { createElement: () => makeEl() };
      try {
        buildPptxHighlightLayer(layer as unknown as HTMLDivElement, runs, highlights, 960, 540, measureForFont);
      } finally {
        (globalThis as { document?: unknown }).document = prevDoc;
      }

      // One or more shape group divs, each with box children.
      expect(layer.children.length).toBeGreaterThanOrEqual(1);
      const firstSlice = highlights.find((h) => h.slices.length)?.slices[0];
      expect(firstSlice).toBeDefined();
      const run = runs[firstSlice!.runIndex];
      const shapeDiv = layer.children.find((d) => d.children.length > 0);
      expect(shapeDiv).toBeDefined();
      const box = shapeDiv!.children[0];
      // buildPptxHighlightLayer positions a box as a PERCENTAGE of its shape
      // frame (run.shapeW/run.shapeH) — the % denominators — so convert the
      // parsed percentage back to px against that same basis before comparing
      // to the run's real (px) in-shape geometry.
      const left = (parseFloat(box.style.left) / 100) * run.shapeW;
      const width = (parseFloat(box.style.width) / 100) * run.shapeW;
      const top = (parseFloat(box.style.top) / 100) * run.shapeH;
      // The box sits in the shape's own frame at inShapeX + slice extent.
      expect(width).toBeGreaterThan(0);
      expect(left).toBeGreaterThanOrEqual(run.inShapeX - 0.5);
      expect(top).toBeCloseTo(run.inShapeY, 1);
      expect(box.style.background).toMatch(/rgba/);
    });

    it('finds several terms at once and keeps whole words at run seams', async () => {
      const slides = await collectSlides();
      const { PptxFindController } = findMod as {
        PptxFindController: new (count: () => number, collect: (u: number) => Promise<Run[]>) => {
          find: (q: unknown, o?: unknown) => Promise<
            { text: string; term: number; color?: string; location: { slide: number } }[]
          >;
        };
      };
      const controller = () =>
        new PptxFindController(
          () => slides.length,
          (u) => Promise.resolve(slides[u] ?? []),
        );
      // Words that fill a run to its last letter; the next run of the page is
      // usually another paragraph, cell or line.
      const words = new Set(
        slides.flat().flatMap((r) => /(?:^|[^\p{L}\p{N}_])(\p{L}{4,})$/u.exec(r.text)?.[1] ?? []),
      );
      expect(words.size).toBeGreaterThan(0);
      const [first, second] = [...words];
      const alone = await controller().find(first, { caseSensitive: true, wholeWord: true });
      expect(alone.length).toBeGreaterThanOrEqual(1);

      const both = await controller().find(
        [{ text: 'zzzz-not-there' }, { text: first, color: 'teal' }, ...(second ? [second] : [])],
        { caseSensitive: true, wholeWord: true },
      );
      const own = both.filter((m) => m.term === 1);
      expect(own.map((m) => m.location)).toEqual(alone.map((m) => m.location));
      expect(own.every((m) => m.color === 'teal' && m.text === first)).toBe(true);
      expect(both.some((m) => m.term === 0)).toBe(false);
    });

    const ar = (text: string, bold = '') => `<a:r><a:rPr lang="en-US"${bold}/><a:t>${text}</a:t></a:r>`;
    const sp = (id: number, paragraphs: string, bodyPr = '<a:bodyPr/>', cx = 8000000) =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="t"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>${bodyPr}${paragraphs}</p:txBody></p:sp>`;
    const STACKED = '<a:bodyPr vert="wordArtVert"/>';
    it.each<[string, string, string[], string[] | 'the text of each line']>([
      ['a tab', sp(2, `<a:p>${ar('Total\tCo')}${ar('st', ' b="1"')}</a:p>`), ['Total', 'Cost'], ['co', 'st']],
      ['a shape, a paragraph and a manual break, none of which a term joins',
        sp(2, `<a:p>${ar('Total')}</a:p><a:p>${ar('cost')}<a:br/>${ar('Blue')}</a:p>`) + sp(3, `<a:p>${ar('sky')}</a:p>`),
        ['Total', 'cost', 'Blue', 'sky'], ['totalcost', 'costblue', 'bluesky']],
      ['no automatic wrap', sp(2, `<a:p>${ar('internationalization')}</a:p>`, '<a:bodyPr/>', 1000000),
        ['internationalization'], 'the text of each line'],
      ['a paragraph and a manual break of stacked text, not at a wrap',
        sp(2, `<a:p>${ar('AB')}<a:br/>${ar('CD')}</a:p><a:p>${ar('EFGHIJKLMNOP')}</a:p>`, STACKED),
        ['AB', 'CD', 'EFGHIJKLMNOP'], ['abcd', 'cdefghijklmnop', 'E', 'P']],
      // Wrapping drops the space that no longer fits. Some widths do that here.
      ...[1000000, 1200000, 1400000, 1600000, 1800000, 2400000].map((cx) => [
        `a wrap between words in a shape of ${cx}`,
        sp(2, `<a:p>${ar('one two three four five six seven eight nine ten')}</a:p>`, '<a:bodyPr/>', cx),
        'one two three four five six seven eight nine ten'.split(' '), ['onetwo', 'threefour', 'fivesix']] satisfies [string, string, string[], string[]]),
      ...['ABC DEF GHI', 'ABCDEF GHI', 'AB\tCD', 'A\tB'].map((text) => [
        `a space or a tab of stacked text: ${JSON.stringify(text)}`,
        sp(2, `<a:p>${ar(text)}</a:p>`, STACKED), text.split(/\s/), [text.replace(/\s/g, '')]] satisfies [string, string, string[], string[]]),
    ])('ends a whole word at %s', async (_where, shapes, words, parts) => {
      const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
      const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
      const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
      const PKG = 'http://schemas.openxmlformats.org/package/2006';
      const TYPE = 'application/vnd.openxmlformats-officedocument.presentationml';
      const [runs] = await collectSlides(storedZip({
        '[Content_Types].xml': `<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/ppt/presentation.xml" ContentType="${TYPE}.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="${TYPE}.slide+xml"/></Types>`,
        '_rels/.rels': `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
        'ppt/presentation.xml': `<p:presentation xmlns:p="${P}" xmlns:r="${R}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`,
        'ppt/_rels/presentation.xml.rels': `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${R}/slide" Target="slides/slide1.xml"/></Relationships>`,
        'ppt/slides/slide1.xml': `<p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld></p:sld>`,
      }));
      const { PptxFindController } = findMod as {
        PptxFindController: new (count: () => number, collect: () => Promise<Run[]>) => {
          find: (q: unknown, o?: unknown) => Promise<{ text: string }[]>;
        };
      };
      const ctrl = new PptxFindController(() => 1, () => Promise.resolve(runs));
      const matches = await ctrl.find(
        [...words, ...(typeof parts === 'string' ? runs.map((run) => run.text) : parts)], { wholeWord: true });
      if (typeof parts === 'string') expect(runs.length).toBeGreaterThan(1);
      expect(matches.map((m) => m.text)).toEqual(words);
      // A phrase goes on over every wrap of a paragraph.
      if (shapes.includes(words.join(' ')) && !shapes.includes('wordArtVert')) {
        expect((await ctrl.find(words.join(' '))).map((m) => m.text)).toEqual([words.join(' ')]);
      }
    });
  },
);
