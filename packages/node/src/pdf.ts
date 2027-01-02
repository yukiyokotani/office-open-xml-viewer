import { setImmediate as nextTurn } from 'node:timers/promises';
import type { NodeCanvasContext2D, NodeCanvasFactory, NodeCanvasLike } from './render.ts';

/**
 * The body of the sessions' `toPdf()`, loaded by the first call.
 *
 * The export draws every page with the ordinary renderer straight into one page
 * of a multi-page canvas, in points and at a device pixel ratio of 1, so text,
 * shapes and equations stay vectors. The canvas package then writes the file, and
 * {@link setPageSizes} puts the exact page sizes in.
 *
 * It imports nothing of the core package: that would move shared code of the
 * browser entries into other chunks.
 */

export interface PdfPageSize { readonly widthPt: number; readonly heightPt: number }

type PdfCanvas = NodeCanvasLike & {
  newPage(width: number, height: number): NodeCanvasContext2D;
  toBuffer(format: 'pdf', options: { quality: number }): Uint8Array | Promise<Uint8Array>;
};

/**
 * Private options of both renderers for a page of a PDF file. One unit of the
 * page is a point, so the pixel ratio is 1, and a grid of whole pixels would
 * widen thin borders to one point and move lines by up to half a point.
 * Lines get a grid of 1/16 pt: no line of Office is thinner than 1/8 pt, and the
 * canvas, its limits, its bitmaps and pattern fills do not depend on it.
 */
export const PDF_PAGE = { dpr: 1, vectorGrid: 16 } as const;

function selection(listed: readonly number[] | undefined, count: number, unit: 'page' | 'slide'): readonly number[] {
  if (listed !== undefined) return listedIndices(listed, count, unit);
  if (count === 0) throw new RangeError(`PDF export has no ${unit} to write`);
  return Array.from({ length: count }, (_, index) => index);
}

/** Check the caller's indices. `listed` is the call's own copy of them. */
export function listedIndices(listed: readonly number[], count: number, unit: 'page' | 'slide' | 'sheet'): readonly number[] {
  if (!Array.isArray(listed)) throw new RangeError(`PDF export: ${unit}s must be an array of ${unit} indices`);
  if (listed.length === 0) throw new RangeError(`PDF export needs at least one ${unit} index`);
  listed.forEach((index, at) => {
    if (!Number.isInteger(index) || index < 0 || index >= count) {
      throw new RangeError(`PDF export: ${unit} index ${String(index)} is out of range (count: ${count})`);
    }
    if (at > 0 && index <= listed[at - 1]!) {
      throw new RangeError(`PDF export: ${unit} indices must be strictly ascending`);
    }
  });
  return listed;
}

/** One canvas that records pages and writes them as a PDF file. */
export class PdfRecorder {
  private readonly sizes: PdfPageSize[] = [];

  private constructor(private readonly canvas: PdfCanvas) {}

  /** The canvas itself is the probe. Its context is not asked for, which would
   * begin a first page beside those of `newPage()`. */
  static open(factory: NodeCanvasFactory): PdfRecorder {
    if (typeof factory?.createCanvas !== 'function') throw new TypeError('PDF export needs a canvas factory');
    const canvas = factory.createCanvas(1, 1) as Partial<PdfCanvas> & { gpu?: boolean };
    if (typeof canvas.newPage !== 'function' || typeof canvas.toBuffer !== 'function') {
      throw new TypeError("PDF export needs a canvas with newPage() and toBuffer('pdf'), such as skia-canvas 4");
    }
    // The pixels that a page still contains must not depend on a GPU's sampling.
    if ('gpu' in canvas) canvas.gpu = false;
    return new PdfRecorder(canvas as PdfCanvas);
  }

  /**
   * Begin a page and return the canvas a renderer paints it through. Canvas
   * sizes are whole numbers, so the page is recorded on a surface rounded up to
   * contain it. The renderers size their canvas themselves, to the nearest whole
   * number; here that assignment is ignored, as it would cut the surface. A
   * smaller number means that the page is over the canvas limits and about to be
   * painted scaled down (`clampCanvasSize`), which would not fill the page.
   */
  page(size: PdfPageSize): NodeCanvasLike {
    const width = Math.ceil(size.widthPt);
    const height = Math.ceil(size.heightPt);
    // Equations are then drawn as shapes (core math/raster.ts `drawMathRaster`).
    const context = Object.assign(this.canvas.newPage(width, height), { drawsVectors: true });
    this.sizes.push(size);
    const assign = (assigned: number, points: number): void => {
      if (assigned < Math.floor(points)) {
        throw new RangeError(`PDF export cannot draw a page of ${size.widthPt} x ${size.heightPt} pt: it is over the canvas limits`);
      }
    };
    return {
      get width() { return width; },
      set width(assigned) { assign(assigned, size.widthPt); },
      get height() { return height; },
      set height(assigned) { assign(assigned, size.heightPt); },
      getContext: () => context,
    };
  }

  /**
   * A JPEG picture that is drawn as it was decoded goes into the file as it is at
   * any quality. Below 1 skia turns
   * every other opaque picture into a JPEG, which blurs the coloured text of
   * screenshots; at 1 they stay lossless.
   */
  async encode(): Promise<Uint8Array> {
    return setPageSizes(await this.canvas.toBuffer('pdf', { quality: 1 }), this.sizes);
  }

  /** Release the recorded pages without waiting for the garbage collector,
   * which does not see their native memory. */
  dispose(): void {
    (this.canvas as { dispose?(): void }).dispose?.();
  }
}

export interface DocxPdfSource {
  readonly pageCount: number;
  readonly factory: NodeCanvasFactory;
  pageSize(pageIndex: number): PdfPageSize;
  /** Throw when the session is closed, or its signal or the call's aborted. */
  check(): void;
  paint(surface: NodeCanvasLike, pageIndex: number): Promise<void>;
}

export async function exportDocxPdf(source: DocxPdfSource, pages: readonly number[] | undefined): Promise<Uint8Array> {
  source.check();
  const selected = selection(pages, source.pageCount, 'page');
  const recorder = PdfRecorder.open(source.factory);
  try {
    for (const index of selected) {
      source.check();
      await source.paint(recorder.page(source.pageSize(index)), index);
      await nextTurn();
    }
    source.check();
    const bytes = await recorder.encode();
    source.check();
    return bytes;
  } finally {
    recorder.dispose();
  }
}

interface PdfSlide { readonly hidden?: boolean; readonly parseError?: string }

export interface PptxPdfSource<S extends PdfSlide> {
  readonly slideCount: number;
  readonly factory: NodeCanvasFactory;
  readonly size: PdfPageSize;
  /** Throw when the signal of the session or of the call aborted. */
  checkSignals(): void;
  /** Throw when the session is closed or its slides were already taken. */
  assertUnread(): void;
  /** Take the one pass over the slides; it closes the session at its end. */
  read(indices: readonly number[]): AsyncGenerator<S, void, void>;
  paint(surface: NodeCanvasLike, slide: S): Promise<void>;
  /** Report a failure to the session before the pass closes it. */
  fail(error: unknown): void;
}

export async function exportPptxPdf<S extends PdfSlide>(
  source: PptxPdfSource<S>,
  slides: readonly number[] | undefined,
): Promise<Uint8Array> {
  source.assertUnread();
  source.checkSignals();
  const selected = selection(slides, source.slideCount, 'slide');
  const recorder = PdfRecorder.open(source.factory);
  try {
    let written = 0;
    for await (const slide of source.read(selected)) {
      try {
        source.checkSignals();
        // Hidden slides are left out of the whole deck, not of a list.
        if (slides === undefined && slide.hidden) continue;
        if (slide.parseError !== undefined) {
          throw new Error(`PDF export: a slide could not be parsed: ${slide.parseError}`);
        }
        await source.paint(recorder.page(source.size), slide);
        written += 1;
        await nextTurn();
      } catch (error) {
        source.fail(error);
        throw error;
      }
    }
    if (written === 0) throw new RangeError('PDF export: every slide is hidden; list the slides to write');
    source.checkSignals();
    const bytes = await recorder.encode();
    source.checkSignals();
    return bytes;
  } finally {
    recorder.dispose();
  }
}

const malformed = (what: string): Error => new Error(`PDF export: the canvas wrote an unexpected file (${what})`);

/** A PDF number without an exponent: 0.0001 pt is far below any printer's dot. */
const pdfNumber = (value: number): string => String(Number(value.toFixed(4)));

/**
 * Give the pages of a PDF file their exact size. The canvas wrote whole points.
 *
 * The new page objects are appended as an incremental update (ISO 32000-1
 * §7.5.6), so every offset of the file stays valid whatever the length of the
 * new boxes, and the contents, which can be over 100 MB, are only copied. The
 * pages are found through the cross-reference table and the page tree, never by
 * a search through the file, where picture or font data can look like a page.
 *
 * PDF space starts at the bottom left and the recorded page at the top left: the
 * part to drop is at the bottom, so the box begins above 0 and keeps the top.
 */
export function setPageSizes(file: Uint8Array, sizes: readonly PdfPageSize[]): Uint8Array {
  const bytes = Buffer.from(file.buffer, file.byteOffset, file.byteLength);
  const text = (from: number, to: number): string => bytes.toString('latin1', from, to);

  const tail = /startxref\s+(\d+)\s+%%EOF\s*$/.exec(text(Math.max(0, bytes.length - 64), bytes.length));
  if (!tail) throw malformed('no end of file');
  const xrefAt = Number(tail[1]);
  const xref = text(xrefAt, bytes.length);
  const trailer = /trailer\s*<<([\s\S]*?)>>\s*startxref/.exec(xref)?.[1];
  const root = trailer && /\/Root\s+(\d+)\s+0\s+R/.exec(trailer)?.[1];
  const size = trailer && /\/Size\s+(\d+)/.exec(trailer)?.[1];
  const table = /^xref\s+0\s+(\d+)\s*?\n/.exec(xref);
  if (!trailer || !root || !size || !table || table[1] !== size) throw malformed('cross-reference table');

  const object = (id: string): string => {
    // Entries are 20 bytes each.
    const entry = xref.substr(table[0].length + Number(id) * 20, 20);
    const offset = /^(\d{10}) 00000 n/.exec(entry)?.[1];
    const end = offset === undefined ? -1 : bytes.indexOf('endobj', Number(offset), 'latin1');
    const body = end < 0 ? '' : text(Number(offset), end);
    if (!body.startsWith(`${id} 0 obj`)) throw malformed(`object ${id}`);
    return body;
  };

  const pages: { id: string; body: string }[] = [];
  const walk = (id: string): void => {
    const body = object(id);
    const kids = /\/Kids\s*\[([^\]]*)\]/.exec(body)?.[1];
    if (kids === undefined) pages.push({ id, body });
    else for (const [, kid] of kids.matchAll(/(\d+)\s+0\s+R/g)) walk(kid!);
  };
  const tree = /\/Pages\s+(\d+)\s+0\s+R/.exec(object(root))?.[1];
  if (!tree) throw malformed('no page tree');
  walk(tree);
  if (pages.length !== sizes.length) throw malformed(`${pages.length} pages for ${sizes.length}`);

  const changed: { id: string; body: string }[] = [];
  pages.forEach(({ id, body }, index) => {
    const { widthPt, heightPt } = sizes[index]!;
    const width = Math.ceil(widthPt);
    const height = Math.ceil(heightPt);
    const boxes = [...body.matchAll(/\/MediaBox\s*\[\s*([^\]]*?)\s*\]/g)];
    if (boxes.length !== 1 || boxes[0]![1]!.split(/\s+/).map(Number).join(' ') !== `0 0 ${width} ${height}`) {
      throw malformed(`size of page ${index + 1}`);
    }
    if (width === widthPt && height === heightPt) return;
    const box = `/MediaBox [0 ${pdfNumber(height - heightPt)} ${pdfNumber(widthPt)} ${height}]`;
    changed.push({ id, body: body.replace(boxes[0]![0], box) });
  });
  if (changed.length === 0) return new Uint8Array(file.buffer, file.byteOffset, file.byteLength);

  let update = '\n';
  let entries = '';
  for (const { id, body } of changed) {
    entries += `${id} 1\n${String(bytes.length + update.length).padStart(10, '0')} 00000 n \n`;
    update += `${body}endobj\n`;
  }
  const updateXrefAt = bytes.length + update.length;
  update += `xref\n${entries}trailer\n<<${trailer.trim()}\n/Prev ${xrefAt}>>\nstartxref\n${updateXrefAt}\n%%EOF\n`;

  const result = new Uint8Array(bytes.length + update.length);
  result.set(bytes);
  result.set(Buffer.from(update, 'latin1'), bytes.length);
  return result;
}
