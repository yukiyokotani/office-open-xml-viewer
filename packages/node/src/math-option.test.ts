import type { MathRenderer, ModelSource } from '@silurus/ooxml-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { openDocxDocument } from './docx.ts';
import { openPptxPresentation } from './pptx.ts';
import type { NodeCanvasFactory } from './render.ts';
import { loadSkiaForTests } from './test-imports.ts';
import { minimalDocx, storedZip } from './test-ooxml-package.ts';

const skia = await loadSkiaForTests();

const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const oMath = `<m:oMath ${M}><m:r><m:t>x</m:t></m:r></m:oMath>`;

const docx = (body: string) => minimalDocx(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}
<w:sectPr><w:pgSz w:w="4000" w:h="4000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400"/></w:sectPr>
</w:body></w:document>`);
// Alone in its paragraph the first would be a display equation too, and equal
// equations share one conversion.
const inlineAndDisplay = docx(`<w:p><w:r><w:tab/></w:r>${oMath}</w:p><w:p><m:oMathPara ${M}>${oMath}</m:oMathPara></w:p>`);

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relationships = (...targets: [string, string][]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${targets
    .map(([type, target], index) => `<Relationship Id="rId${index + 1}" Type="${REL}/${type}" Target="${target}"/>`)
    .join('')}</Relationships>`;
const PRESENTATION = 'application/vnd.openxmlformats-officedocument.presentationml';
const NS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const pptx = storedZip({
  '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="${PRESENTATION}.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="${PRESENTATION}.slide+xml"/></Types>`,
  '_rels/.rels': relationships(['officeDocument', 'ppt/presentation.xml']),
  'ppt/presentation.xml': `<p:presentation ${NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="2540000" cy="2540000"/></p:presentation>`,
  'ppt/_rels/presentation.xml.rels': relationships(['slide', 'slides/slide1.xml']),
  'ppt/slides/slide1.xml': `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="2540000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:p><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m>${oMath}</a14:m></mc:Choice></mc:AlternateContent></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
});

/** An engine whose every equation is one solid 2 em x 1 em box. */
function boxEngine() {
  return {
    loadMathJax: vi.fn(async () => {}),
    mathMLToSvg: vi.fn(async () => ({
      svg: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 -1000 2000 1000"><path d="M0 -1000H2000V0H0Z"/></svg>',
      widthEm: 2, ascentEm: 1, descentEm: 0,
    })),
  } satisfies MathRenderer;
}

/** A source that claims every input and opens it with the real parser archive. */
const modelSource = <T extends 'docx' | 'pptx'>(name: T): ModelSource<T> => ({
  target: name,
  claim: () => true,
  beginLoad: () => ({
    module: {
      protocol: 'ooxml-model-source-module/v2',
      target: name,
      moduleUrl: new URL(`./test-fixtures/${name}-model-source.mjs`, import.meta.url).href,
      config: {},
    },
    transfer: [new ArrayBuffer(24)],
    release: () => {},
  }),
});

describe.skipIf(!skia)('Node math option', () => {
  const { Canvas, loadImage, Path2D } = skia!;
  const factory: NodeCanvasFactory = {
    createCanvas: (width, height) =>
      new Canvas(width, height) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
    loadImage: (async (data: Uint8Array) =>
      loadImage(Buffer.from(data))) as unknown as NodeCanvasFactory['loadImage'],
  };
  const inkOf = (canvas: unknown, lightest = 127) => {
    const { width, height } = canvas as { width: number; height: number };
    const { data } = (canvas as InstanceType<typeof Canvas>).getContext('2d').getImageData(0, 0, width, height);
    let ink = 0;
    for (let i = 0; i < data.length; i += 4) if (data[i + 3]! > 0 && data[i]! <= lightest) ink += 1;
    return ink;
  };
  const docxInk = async (bytes: Uint8Array, math?: MathRenderer, legacyDoc?: ModelSource<'docx'>) => {
    const session = await openDocxDocument(bytes, { factory, math, legacyDoc, currentDate: 0 });
    try {
      return { ink: inkOf(await session.renderPage(0, { width: 200, dpr: 1 })), pages: session.pageCount };
    } finally {
      await session.close();
    }
  };
  const pptxInk = async (math?: MathRenderer, lightest?: number, legacyPpt?: ModelSource<'pptx'>) => {
    const session = await openPptxPresentation(pptx, { math, legacyPpt });
    try {
      const canvas = new Canvas(200, 200);
      for await (const slide of session) {
        await session.renderSlide(canvas as never, slide, { width: 200, dpr: 1, factory });
      }
      return inkOf(canvas, lightest);
    } finally {
      await session.close();
    }
  };

  afterEach(() => vi.unstubAllGlobals());

  it('draws inline and display equations of a DOCX page', async () => {
    vi.stubGlobal('Path2D', Path2D);
    const engine = boxEngine();
    // Two 20 pt x 10 pt boxes (docDefaults 10 pt) on a page drawn at 1 px/pt.
    const { ink } = await docxInk(inlineAndDisplay, engine);
    expect(ink).toBeGreaterThan(2 * 200 * 0.9);
    expect(ink).toBeLessThan(2 * 200 * 1.1);
    expect(engine.loadMathJax).toHaveBeenCalledOnce();
    expect(engine.mathMLToSvg).toHaveBeenCalledTimes(2);
  });

  it('paginates with the size of the equations', async () => {
    vi.stubGlobal('Path2D', Path2D);
    const tall: MathRenderer = {
      ...boxEngine(),
      mathMLToSvg: async () => ({ ...await boxEngine().mathMLToSvg(), ascentEm: 12 }),
    };
    expect((await docxInk(inlineAndDisplay)).pages).toBe(1);
    expect((await docxInk(inlineAndDisplay, tall)).pages).toBe(2);
  });

  it('draws the equations of a PPTX slide', async () => {
    vi.stubGlobal('Path2D', Path2D);
    expect(await pptxInk(boxEngine())).toBeGreaterThan(0);
  });

  it('keeps a thin rule at every position of a small equation', async () => {
    vi.stubGlobal('Path2D', Path2D);
    // An overline of .047 em, the thinnest of STIX Two Math, over 2 em. At 10
    // px/em it is worth half a pixel; a picture reduced in one step lost it.
    const rule: MathRenderer = {
      loadMathJax: async () => {},
      mathMLToSvg: async () => ({
        svg: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 -1000 2000 1000"><path d="M0 -600H2000V-553H0Z"/></svg>',
        widthEm: 2, ascentEm: 1, descentEm: 0,
      }),
    };
    /** Darkness of the darkest column, in pixels of black. */
    const thickness = (canvas: unknown) => {
      const { width, height } = canvas as { width: number; height: number };
      const { data } = (canvas as InstanceType<typeof Canvas>).getContext('2d').getImageData(0, 0, width, height);
      let most = 0;
      for (let x = 0; x < width; x += 1) {
        let sum = 0;
        for (let y = 0; y < height; y += 1) sum += (data[(y * width + x) * 4 + 3]! / 255) * (1 - data[(y * width + x) * 4]! / 255);
        most = Math.max(most, sum);
      }
      return most;
    };
    const document = await openDocxDocument(
      docx(`<w:p><m:oMathPara ${M}>${oMath}</m:oMathPara></w:p>`), { factory, math: rule, currentDate: 0 });
    const presentation = await openPptxPresentation(pptx, { math: rule });
    try {
      // 10 pt on a page of 200 pt, and 18 pt on a slide of 200 pt: at least 9
      // px/em. Rasterizers differ, so half of the rule's exact share is enough.
      const least = 9 * 0.047 / 2;
      for (let width = 180; width < 240; width += 3) {
        expect(thickness(await document.renderPage(0, { width, dpr: 1 }))).toBeGreaterThan(least);
      }
      for await (const slide of presentation) {
        for (let width = 100; width < 160; width += 3) {
          const canvas = new Canvas(width, width);
          await presentation.renderSlide(canvas as never, slide, { width, dpr: 1, factory });
          expect(thickness(canvas)).toBeGreaterThan(least);
        }
      }
    } finally {
      await document.close();
      await presentation.close();
    }
  });

  it('leaves equations out without the option', async () => {
    vi.stubGlobal('Path2D', Path2D);
    expect((await docxInk(inlineAndDisplay)).ink).toBe(0);
    expect(await pptxInk(undefined, 250)).toBe(0);
  });

  it('does not start the engine for a document without equations', async () => {
    const engine = boxEngine();
    await docxInk(docx('<w:p><w:r><w:t>Text</w:t></w:r></w:p>'), engine);
    expect(engine.loadMathJax).not.toHaveBeenCalled();
  });

  it('opens and renders without Path2D', async () => {
    vi.stubGlobal('Path2D', undefined);
    expect((await docxInk(inlineAndDisplay, boxEngine())).ink).toBe(0);
    // The slide shows the same (light grey) placeholder as in a browser.
    expect(await pptxInk(boxEngine(), 250)).toBeGreaterThan(0);
  });

  it.each(['docx', 'pptx'] as const)('draws the equations of a %s model source', async (target) => {
    vi.stubGlobal('Path2D', Path2D);
    expect(target === 'docx'
      ? (await docxInk(inlineAndDisplay, boxEngine(), modelSource('docx'))).ink
      : await pptxInk(boxEngine(), 127, modelSource('pptx'))).toBeGreaterThan(0);
  });

  it('stops before the conversion when the caller aborts', async () => {
    const abort = new AbortController();
    const engine = boxEngine();
    engine.loadMathJax.mockImplementation(async () => abort.abort());
    await expect(openDocxDocument(inlineAndDisplay, { factory, math: engine, signal: abort.signal }))
      .rejects.toMatchObject({ name: 'AbortError' });
    expect(engine.mathMLToSvg).not.toHaveBeenCalled();
  });

  // The conversion runs in the application's engine, so an abort can land in
  // the last one, after which layout is synchronous up to the open session.
  it.each(['a package', 'a model source'])('opens no document from %s when the caller aborts in the last conversion', async (from) => {
    vi.stubGlobal('Path2D', Path2D);
    const abort = new AbortController();
    const engine = boxEngine();
    const convert = engine.mathMLToSvg.getMockImplementation()!;
    engine.mathMLToSvg.mockImplementation(async () => {
      if (engine.mathMLToSvg.mock.calls.length === 2) abort.abort();
      return convert();
    });
    const statuses: string[] = [];
    await expect(openDocxDocument(inlineAndDisplay, {
      factory, math: engine, signal: abort.signal,
      ...(from === 'a model source' ? { legacyDoc: modelSource('docx') } : {}),
      onResourceMetrics: ({ status }) => { statuses.push(status); },
    })).rejects.toMatchObject({ name: 'AbortError' });
    expect(engine.mathMLToSvg).toHaveBeenCalledTimes(2);
    expect(statuses).toEqual(['error']);
  });

  it.each(['a package', 'a model source'])('rejects a slide from %s when the caller aborts in its last conversion', async (from) => {
    vi.stubGlobal('Path2D', Path2D);
    const abort = new AbortController();
    const engine = boxEngine();
    const convert = engine.mathMLToSvg.getMockImplementation()!;
    engine.mathMLToSvg.mockImplementation(async () => { abort.abort(); return convert(); });
    const session = await openPptxPresentation(pptx, {
      math: engine, signal: abort.signal,
      ...(from === 'a model source' ? { legacyPpt: modelSource('pptx') } : {}),
    });
    const slide = (await session.slides().next()).value!;
    await expect(session.renderSlide(new Canvas(200, 200) as never, slide, { width: 200, dpr: 1, factory }))
      .rejects.toMatchObject({ name: 'AbortError' });
    expect(engine.mathMLToSvg).toHaveBeenCalledOnce();
    await session.close();
  });
});
