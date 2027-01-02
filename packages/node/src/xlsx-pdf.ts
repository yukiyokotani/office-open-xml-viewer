import { setImmediate as nextTurn } from 'node:timers/promises';
import {
  dropDecodedBitmapCache, dropSvgImageCache, resolveCjkFallback, resolveRegionalFormat, withBitmapCacheLease,
  type RegionalFormat,
} from '@silurus/ooxml-core';
import type { ParsedWorkbook, Worksheet } from '@silurus/ooxml-xlsx';
import {
  clockFacts, DOTS_PER_INCH, paintSheetPage, planSheet, printedPageNumber, xlsxCjkFallback,
  type HeaderFooterPictures, type PrintOptions, type SheetPrint,
} from '@silurus/ooxml-xlsx/internal/print';
import { listedIndices, PdfRecorder } from './pdf.ts';
import { withNodeCanvasRuntime, type NodeCanvasFactory } from './render.ts';

const DEFAULT_MAX_PAGES = 1_000;
const POINTS_PER_INCH = 72;
const CSS_PX_PER_INCH = 96;

export interface XlsxPdfSource {
  readonly workbook: ParsedWorkbook;
  readonly factory?: NodeCanvasFactory;
  readonly regionalFormat?: RegionalFormat;
  /** Throw when the session is closed, or its signal or the call's aborted. */
  check(): void;
  /** Read a whole worksheet from the archive. */
  read(sheetIndex: number): Promise<Worksheet>;
  getImage(path: string, mimeType: string): Promise<Blob>;
  /** The pictures of headers and footers in a part of the archive, as JSON. */
  headerFooterPictures(part: string): Uint8Array;
}

/** The call's own copy of the caller's options. */
export interface XlsxPdfOptions {
  readonly sheets: readonly number[] | undefined;
  readonly pages: readonly number[] | undefined;
  readonly maxPages: number | undefined;
}

interface PlannedSheet {
  readonly index: number;
  readonly print: SheetPrint;
  /** Number of pages before those of the sheet. */
  readonly pagesBefore: number;
  /** What `&P` prints on its first page. */
  readonly firstNumber: number;
}

/**
 * The body of `XlsxWorkbookSession.toPdf()`, loaded by the first call.
 *
 * It reads the sheets twice. The first pass keeps only how each is divided into
 * pages, so that the number of pages is known before one is drawn. The second
 * paints the pages of one sheet after the other and holds the cells of one only.
 */
export async function exportXlsxPdf(
  source: XlsxPdfSource, { sheets, pages, maxPages = DEFAULT_MAX_PAGES }: XlsxPdfOptions,
): Promise<Uint8Array> {
  source.check();
  const all = source.workbook.workbook.sheets;
  const chosen = sheets === undefined
    ? [...all.keys()].filter((index) => all[index]!.visibility === undefined)
    : listedIndices(sheets, all.length, 'sheet');
  if (!Number.isSafeInteger(maxPages) || maxPages < 1) throw new RangeError('PDF export: maxPages must be a positive safe integer');
  const recorder = PdfRecorder.open(source.factory as NodeCanvasFactory);
  const factory = source.factory!;
  const options: PrintOptions = {
    styles: source.workbook.styles,
    cjkFallback: xlsxCjkFallback(source.workbook, resolveCjkFallback()),
    regionalFormat: resolveRegionalFormat(source.regionalFormat),
  };
  // Decoded pictures are kept by this function, and with it for this call only.
  const fetchImage = (path: string, mimeType: string): Promise<Blob> => source.getImage(path, mimeType);
  // Sheets may share a part with the pictures of their headers.
  const headerPictures = new Map<string, HeaderFooterPictures>();
  const readPictures = (part: string): HeaderFooterPictures => {
    const known = headerPictures.get(part);
    if (known) return known;
    const json = new TextDecoder().decode(source.headerFooterPictures(part));
    const pictures: HeaderFooterPictures = new Map(JSON.parse(json));
    headerPictures.set(part, pictures);
    return pictures;
  };
  try {
    const read = async (index: number): Promise<Worksheet> => {
      source.check();
      const worksheet = await source.read(index);
      if (worksheet.parseError !== undefined) {
        throw new Error(`PDF export: a sheet could not be parsed: ${worksheet.parseError}`);
      }
      return worksheet;
    };

    const measuring = factory.createCanvas(1, 1).getContext('2d') as unknown as CanvasRenderingContext2D;
    const planned: PlannedSheet[] = [];
    let pageCount = 0;
    let nextNumber = 1;
    /** The cells of the only sheet, which are not read again. */
    let only: Worksheet | undefined;
    for (const index of chosen) {
      const worksheet = await read(index);
      const print = await withNodeCanvasRuntime(factory, async () => planSheet(measuring, worksheet, options));
      if (print.plan.pageCount === 0) continue;
      // As in Excel, the numbers go on from sheet to sheet.
      const firstNumber = printedPageNumber(worksheet.printSettings?.pageSetup, 0, nextNumber);
      planned.push({ index, print, pagesBefore: pageCount, firstNumber });
      pageCount += print.plan.pageCount;
      nextNumber = firstNumber + print.plan.pageCount;
      if (pages === undefined) assertPageLimit(pageCount, maxPages);
      if (chosen.length === 1) only = worksheet;
    }
    if (pageCount === 0) throw new RangeError('PDF export: the sheets have nothing to print');
    const listed = pages === undefined ? undefined : listedIndices(pages, pageCount, 'page');
    if (listed) assertPageLimit(listed.length, maxPages);

    const clock = clockFacts(new Date());
    let at = 0;
    for (const { index, print, pagesBefore, firstNumber } of planned) {
      const end = pagesBefore + print.plan.pageCount;
      const own: Iterable<number> = listed
        ? listed.slice(at, at = lengthBelow(listed, end, at))
        : range(pagesBefore, end);
      let worksheet: Worksheet | undefined;
      for (const page of own) {
        source.check();
        worksheet ??= only ?? await read(index);
        const sheet = worksheet;
        const { paper } = print.plan;
        const surface = recorder.page({
          widthPt: (paper.width * POINTS_PER_INCH) / DOTS_PER_INCH, heightPt: (paper.height * POINTS_PER_INCH) / DOTS_PER_INCH,
        });
        const context = surface.getContext('2d') as unknown as CanvasRenderingContext2D;
        context.scale(POINTS_PER_INCH / CSS_PX_PER_INCH, POINTS_PER_INCH / CSS_PX_PER_INCH);
        const ordinal = page - pagesBefore;
        const facts = {
          page: firstNumber + ordinal, pages: pageCount, sheet: all[index]!.name, file: '', path: '', ...clock,
        };
        await withNodeCanvasRuntime(factory, () => withBitmapCacheLease(fetchImage, undefined,
          () => paintSheetPage(
            context, sheet, print, ordinal, { facts, sheetOfPaper: page + 1, fetchImage, readPictures }, options)));
        await nextTurn();
      }
    }
    source.check();
    const bytes = await recorder.encode();
    source.check();
    return bytes;
  } finally {
    dropDecodedBitmapCache(fetchImage);
    dropSvgImageCache(fetchImage);
    recorder.dispose();
  }
}

function assertPageLimit(count: number, maxPages: number): void {
  if (count > maxPages) {
    throw new RangeError(`PDF export would write more than ${maxPages} pages; list fewer pages or raise maxPages`);
  }
}

/** How many of the ascending numbers are below `end`, of which the first `from` are. */
function lengthBelow(sorted: readonly number[], end: number, from: number): number {
  while (from < sorted.length && sorted[from]! < end) from += 1;
  return from;
}

function* range(start: number, end: number): Generator<number> {
  for (let value = start; value < end; value += 1) yield value;
}
