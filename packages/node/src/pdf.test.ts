import { afterEach, describe, expect, it, vi } from 'vitest';
import { brokenDocx, brokenPptx } from '../../core/src/testing/part-failure-packages.ts';
import { openDocxDocument, type OpenDocxDocumentOptions } from './docx.ts';
import { setPageSizes } from './pdf.ts';
import { openPptxPresentation, type OpenPptxPresentationOptions } from './pptx.ts';
import type { NodeCanvasFactory, NodeCanvasLike } from './render.ts';
import { loadSkiaForTests } from './test-imports.ts';
import { minimalDocx, storedZip } from './test-ooxml-package.ts';
import { readPdf } from './test-pdf-reader.ts';

const skia = await loadSkiaForTests();
type SkiaCanvas = InstanceType<typeof import('skia-canvas').Canvas>;

const factory: NodeCanvasFactory = {
  createCanvas: (width, height) => new skia!.Canvas(width, height) as unknown as NodeCanvasLike,
  loadImage: (async (bytes: Uint8Array) => skia!.loadImage(Buffer.from(bytes))) as unknown as NodeCanvasFactory['loadImage'],
};
/** Like `factory`; the first canvas made after `arm()` is changed by `edit`. */
function editedFactory(edit: (canvas: SkiaCanvas) => void): { factory: NodeCanvasFactory; arm(): void } {
  let armed = false;
  return {
    arm: () => { armed = true; },
    factory: {
      ...factory,
      createCanvas: (width, height) => {
        const canvas = factory.createCanvas(width, height);
        if (armed) { armed = false; edit(canvas as unknown as SkiaCanvas); }
        return canvas;
      },
    },
  };
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
/** One section per page, sized in twentieths of a point. */
function docx(pages: readonly { text: string; w?: number; h?: number }[]): Uint8Array {
  const size = ({ w = 11906, h = 16838 }: { w?: number; h?: number }) =>
    `<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
  const body = pages.map((page, index) => index < pages.length - 1
    ? `<w:p><w:pPr>${size(page)}</w:pPr><w:r><w:t>${page.text}</w:t></w:r></w:p>`
    : `<w:p><w:r><w:t>${page.text}</w:t></w:r></w:p>${size(page)}`).join('');
  return minimalDocx(`<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`);
}

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const shape = (x: number, y: number, cx: number, cy: number, fill: string, text = '', rot = 0) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="${rot}"><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></p:spPr>`
  + `<p:txBody><a:bodyPr/><a:p>${text && `<a:r><a:rPr sz="1800"/><a:t>${text}</a:t></a:r>`}</a:p></p:txBody></p:sp>`;
function pptx(
  slides: readonly { text?: string; hidden?: boolean; shapes?: string }[],
  size: readonly [number, number] = [9144000, 5143500],
): Uint8Array {
  const files: Record<string, string> = {
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>${slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}</Types>`,
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
    'ppt/presentation.xml': `<p:presentation ${NS}><p:sldIdLst>${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('')}</p:sldIdLst><p:sldSz cx="${size[0]}" cy="${size[1]}"/></p:presentation>`,
    'ppt/_rels/presentation.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${slides.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/slide" Target="slides/slide${i + 1}.xml"/>`).join('')}</Relationships>`,
  };
  slides.forEach(({ text, hidden, shapes }, i) => {
    files[`ppt/slides/slide${i + 1}.xml`] = `<p:sld ${NS}${hidden ? ' show="0"' : ''}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes ?? shape(914400, 914400, 4572000, 914400, 'FFFFFF', text)}</p:spTree></p:cSld></p:sld>`;
  });
  return storedZip(files);
}

const THREE = [{ text: 'One' }, { text: 'Two', w: 16838, h: 11906 }, { text: 'Three', w: 8391, h: 11906 }];
const openDocx = (bytes: Uint8Array, options: Partial<OpenDocxDocumentOptions> = {}) =>
  openDocxDocument(bytes, { factory, currentDate: 0, ...options });
const openPptx = (bytes: Uint8Array, options: OpenPptxPresentationOptions = {}) => openPptxPresentation(bytes, options);
const texts = (pdf: Uint8Array) => readPdf(pdf).map((page) => page.text);
const sizes = (pdf: Uint8Array) => readPdf(pdf).map(({ box }) => [box[2]! - box[0]!, box[3]! - box[1]!].map((v) => Number(v.toFixed(3))));

afterEach(() => { vi.restoreAllMocks(); });

describe.skipIf(!skia)('DOCX toPdf()', () => {
  it('writes every page in order, with its exact size and its text', async () => {
    const session = await openDocx(docx(THREE));
    const pdf = await session.toPdf();
    expect(texts(pdf)).toEqual(['One', 'Two', 'Three']);
    expect(sizes(pdf)).toEqual([[595.3, 841.9], [841.9, 595.3], [419.55, 595.3]]);
    expect(Object.getPrototypeOf(pdf)).toBe(Uint8Array.prototype);
    await session.close();
  });

  it('writes the listed pages, and the session stays open', async () => {
    const session = await openDocx(docx(THREE));
    const pixels = async () => Buffer.from(await (await session.renderPage(1, { width: 500, dpr: 1 })).toBuffer!('png'));
    const before = await pixels();
    expect(texts(await session.toPdf({ pages: [0, 2] }))).toEqual(['One', 'Three']);
    expect(texts(await session.toPdf({ pages: [1] }))).toEqual(['Two']);
    expect((await pixels()).equals(before)).toBe(true);
    await session.close();
  });

  it.each([[[]], [[3]], [[-1]], [[0.5]], [[Number.NaN]], [[1, 1]], [[1, 0]], [['0']]])('rejects the page list %j', async (pages) => {
    const session = await openDocx(docx(THREE));
    await expect(session.toPdf({ pages: pages as number[] })).rejects.toThrow(RangeError);
    await expect(session.toPdf({ pages: [0] })).resolves.toBeInstanceOf(Uint8Array);
    await session.close();
  });

  it('copies the page list at the call', async () => {
    const session = await openDocx(docx(THREE));
    const pages = [0, 1];
    const pdf = session.toPdf({ pages });
    pages.splice(0, 2, 2);
    expect(texts(await pdf)).toEqual(['One', 'Two']);
    await session.close();
  });

  it('checks the session, then the selection, then the canvas', async () => {
    const plain = editedFactory((canvas) => { Object.defineProperty(canvas, 'newPage', { value: undefined }); });
    const session = await openDocx(docx(THREE), { factory: plain.factory });
    plain.arm();
    // The selection is refused before a canvas is made, so the edit is still armed.
    await expect(session.toPdf({ pages: [9] })).rejects.toThrow(RangeError);
    await expect(session.toPdf()).rejects.toThrow(TypeError);
    await expect(session.toPdf()).resolves.toBeInstanceOf(Uint8Array);
    await session.close();
    await expect(session.toPdf({ pages: [9] })).rejects.toThrow('closed');
  });

  it('turns the GPU off on the canvas of the export only', async () => {
    const gpu: (boolean | undefined)[] = [];
    let counting = false;
    const session = await openDocx(docx(THREE), {
      factory: {
        ...factory,
        createCanvas: (width, height) => {
          const canvas = factory.createCanvas(width, height) as unknown as SkiaCanvas;
          if (counting) {
            const at = gpu.push(undefined) - 1;
            Object.defineProperty(canvas, 'gpu', { get: () => gpu[at], set: (value: boolean) => { gpu[at] = value; } });
          }
          return canvas as unknown as NodeCanvasLike;
        },
      },
    });
    counting = true;
    await session.toPdf({ pages: [0] });
    expect(gpu[0]).toBe(false);
    expect(gpu.slice(1).every((value) => value === undefined)).toBe(true);
    await session.close();
  });

  it('refuses a page that the renderer would scale down', async () => {
    const session = await openDocx(docx([{ text: 'Large', w: 90000, h: 90000 }]));
    await expect(session.toPdf()).rejects.toThrow(RangeError);
    await session.close();
  });

  it('rejects for a document that could not be parsed', async () => {
    const session = await openDocx(brokenDocx());
    await expect(session.toPdf()).rejects.toThrow('could not be parsed');
    await session.close();
  });

  it.each(['call', 'session'] as const)('rejects when the signal of the %s aborts before, between and during', async (which) => {
    const run = async (when: 'before' | 'between' | 'encoding') => {
      const controller = new AbortController();
      let pages = 0;
      const edited = editedFactory((canvas) => {
        const newPage = canvas.newPage.bind(canvas);
        const toBuffer = canvas.toBuffer.bind(canvas);
        canvas.newPage = ((width: number, height: number) => {
          pages += 1;
          if (when === 'between') setImmediate(() => controller.abort());
          return newPage(width, height);
        }) as typeof canvas.newPage;
        canvas.toBuffer = (async (format: 'pdf') => {
          const bytes = await toBuffer(format);
          controller.abort();
          return bytes;
        }) as typeof canvas.toBuffer;
      });
      const session = await openDocx(docx(THREE), {
        factory: edited.factory, ...(which === 'session' ? { signal: controller.signal } : {}),
      });
      edited.arm();
      if (when === 'before') controller.abort();
      await expect(session.toPdf(which === 'call' ? { signal: controller.signal } : {})).rejects.toMatchObject({ name: 'AbortError' });
      const recorded = pages;
      if (which === 'call') await expect(session.toPdf({ pages: [0] })).resolves.toBeInstanceOf(Uint8Array);
      await session.close();
      return recorded;
    };
    expect(await run('before')).toBe(0);
    expect(await run('between')).toBe(1);
    expect(await run('encoding')).toBe(3);
  });

  it('rejects when the session closes during the export, and close() settles', async () => {
    const session = await openDocx(docx(THREE));
    const pdf = session.toPdf();
    const rejected = expect(pdf).rejects.toThrow('closed');
    await session.close();
    await rejected;
  });

  it('lets another render of the session in between two pages', async () => {
    const session = await openDocx(docx(THREE));
    const order: string[] = [];
    await Promise.all([
      session.toPdf().then(() => order.push('pdf')),
      session.renderPage(0, { dpr: 1 }).then(() => order.push('page')),
    ]);
    expect(order).toEqual(['page', 'pdf']);
    await session.close();
  });
});

describe.skipIf(!skia)('PPTX toPdf()', () => {
  it('writes the slides that are not hidden and closes the session', async () => {
    const session = await openPptx(pptx([{ text: 'A' }, { text: 'B', hidden: true }, { text: 'C' }]));
    const pdf = await session.toPdf({ factory });
    expect(texts(pdf)).toEqual(['A', 'C']);
    expect(sizes(pdf)).toEqual([[720, 405], [720, 405]]);
    await expect(session.toPdf({ factory })).rejects.toThrow('closed');
  });

  it('reads only the listed slides, hidden ones too', async () => {
    const session = await openPptx(pptx([{ text: 'A' }, { text: 'B', hidden: true }, { text: 'C' }]));
    expect(texts(await session.toPdf({ factory, slides: [1, 2] }))).toEqual(['B', 'C']);
  });

  it('rejects a deck of hidden slides only, after its pass', async () => {
    const session = await openPptx(pptx([{ text: 'A', hidden: true }]));
    await expect(session.toPdf({ factory })).rejects.toThrow(RangeError);
    await expect(session.toPdf({ factory, slides: [0] })).rejects.toThrow('closed');
  });

  it('keeps the session usable after a failed check', async () => {
    const session = await openPptx(pptx([{ text: 'A' }, { text: 'B' }]));
    const aborted = AbortSignal.abort();
    await expect(session.toPdf({ factory, slides: [9], signal: aborted })).rejects.toMatchObject({ name: 'AbortError' });
    const noPdf: NodeCanvasFactory = { ...factory, createCanvas: () => ({ width: 1, height: 1, getContext: () => { throw new Error('asked for a context'); } }) };
    await expect(session.toPdf({ factory: noPdf, slides: [1, 0] })).rejects.toThrow(RangeError);
    await expect(session.toPdf({ factory: noPdf })).rejects.toThrow(TypeError);
    expect(texts(await session.toPdf({ factory }))).toEqual(['A', 'B']);
  });

  it('rejects when the slides were already taken', async () => {
    const session = await openPptx(pptx([{ text: 'A' }, { text: 'B' }]));
    const slides = session.slides();
    await slides.next();
    await expect(session.toPdf({ factory })).rejects.toThrow('one-pass');
    expect((await slides.next()).value).toBeDefined();
    await session.close();
  });

  it('rejects for a slide that could not be parsed, unless it is not listed', async () => {
    const reports: string[] = [];
    const broken = await openPptx(brokenPptx(), { onResourceMetrics: (metrics) => reports.push(metrics.status) });
    await expect(broken.toPdf({ factory })).rejects.toThrow('could not be parsed');
    expect(reports).toEqual(['error']);
    const first = await openPptx(brokenPptx());
    expect(readPdf(await first.toPdf({ factory, slides: [0] }))).toHaveLength(1);
  });

  it('rejects when a signal aborts between two slides, and closes', async () => {
    const controller = new AbortController();
    const edited = editedFactory((canvas) => {
      const newPage = canvas.newPage.bind(canvas);
      canvas.newPage = ((width: number, height: number) => {
        controller.abort();
        return newPage(width, height);
      }) as typeof canvas.newPage;
    });
    const session = await openPptx(pptx([{ text: 'A' }, { text: 'B' }]));
    edited.arm();
    await expect(session.toPdf({ factory: edited.factory, signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' });
    await expect(session.toPdf({ factory })).rejects.toThrow('closed');
  });

  it('refuses a slide that the renderer would scale down', async () => {
    const session = await openPptx(pptx([{ text: 'A' }], [51206400, 51206400 + 12700 * 200]));
    await expect(session.toPdf({ factory })).rejects.toThrow(RangeError);
  });

  it('keeps content at all four edges of a slide with a fractional size', async () => {
    // 720.5 x 405.25 pt: the nearest whole size would cut the right and bottom.
    const [cx, cy] = [9150350, 5146675];
    const mark = 127000;
    const session = await openPptx(pptx([{
      shapes: shape(0, 0, cx, mark, 'FF0000') + shape(0, cy - mark, cx, mark, '00FF00')
        + shape(0, 0, mark, cy, '0000FF') + shape(cx - mark, 0, mark, cy, '00FFFF')
        + shape(cx - 914400, -457200, 914400, 914400, 'FF00FF', '', 2700000),
    }], [cx, cy]));
    const [page] = readPdf(await session.toPdf({ factory }));
    // The recorded page is 721 x 406 and hangs from its top edge, which is y = 406.
    expect(page!.content.startsWith('1 0 0 -1 0 406 cm')).toBe(true);
    expect(page!.box).toEqual([0, 0.75, 720.5, 406]);
    // The white background covers the page to its exact edges.
    expect(page!.content).toMatch(/\n0 0 720\.5 405\.25 re\n/);
    // Each mark ends on the exact edge, in the slide's own points.
    for (const edge of ['0 0 720.5 10 re', '0 395.25 720.5 10 re', '0 0 10 405.25 re', '710.5 0 10 405.25 re']) {
      expect(page!.content).toContain(edge);
    }
  });
});

describe.skipIf(!skia)('setPageSizes()', () => {
  const record = async (count: number, width: number, height: number): Promise<Uint8Array> => {
    const canvas = new skia!.Canvas(1, 1);
    for (let i = 0; i < count; i += 1) canvas.newPage(width, height).fillText(`p${i}`, 10, 20);
    return canvas.toBuffer('pdf');
  };

  it('resolves pages through a nested page tree and keeps every offset valid', async () => {
    const pdf = setPageSizes(
      await record(30, 596, 842),
      Array.from({ length: 30 }, (_, i) => (i % 2 ? { widthPt: 595.28, heightPt: 841.89 } : { widthPt: 596, heightPt: 842 })),
    );
    const pages = readPdf(pdf);
    expect(pages.map((page) => page.text)).toEqual(Array.from({ length: 30 }, (_, i) => `p${i}`));
    expect(pages.map((page) => page.box)).toEqual(Array.from({ length: 30 }, (_, i) => (i % 2 ? [0, 0.11, 595.28, 842] : [0, 0, 596, 842])));
  });

  it('leaves a file alone whose pages have whole sizes', async () => {
    const pdf = await record(2, 720, 405);
    expect(Buffer.from(setPageSizes(pdf, [1, 2].map(() => ({ widthPt: 720, heightPt: 405 })))).equals(Buffer.from(pdf))).toBe(true);
  });

  it('rejects another number of pages, another size and another file', async () => {
    const pdf = await record(2, 596, 842);
    const a4 = { widthPt: 595.28, heightPt: 841.89 };
    expect(() => setPageSizes(pdf, [a4])).toThrow('2 pages for 1');
    expect(() => setPageSizes(pdf, [a4, { widthPt: 500, heightPt: 842 }])).toThrow('size of page 2');
    expect(() => setPageSizes(pdf.subarray(0, pdf.length - 10), [a4, a4])).toThrow('unexpected file');
    expect(() => setPageSizes(new Uint8Array(0), [])).toThrow('unexpected file');
  });
});
