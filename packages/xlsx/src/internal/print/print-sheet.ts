import {
  ensureClassicChartRenderer, isTerminalImageAcquisitionError, type CjkLang,
} from '@silurus/ooxml-core';
import { beginCfPass, evaluateCf } from '../../conditional-format.js';
import { decodeImageSource, prefetchImages, worksheetWithAutoRowHeights } from '../../render-orchestrator.js';
import { derivedAutoRowHeights } from '../../render/auto-row-height.js';
import {
  bindXlsxCanvasFonts, buildFont, getGridGeometryForWorksheet, maxDigitAdvance,
} from '../../render/cell-fonts.js';
import { imagePixelTransform } from '../../render/picture.js';
import { getSheetRenderCache } from '../../render/sheet-render-cache.js';
import { virtualizedTextOverflowOverscan } from '../../render/text-overflow.js';
import type { CellFont, Styles, Worksheet } from '../../types.js';
import { MAX_WORKSHEET_COL } from '../grid-geometry.js';
import type { PageFacts } from './header-footer.js';
import {
  headerFooterPictureFrame, headerFooterPictureKey, headerFooterResources, type HeaderFooterPictures,
} from './header-footer-pictures.js';
import { pageFrame, paintPrintPage } from './page-frame.js';
import { paintHeaderFooter } from './paint-header-footer.js';
import { DOTS_PER_INCH } from './paper.js';
import { planPrint, printDigitWidth, printPage, type PrintMetrics, type PrintPlan } from './print-plan.js';

const SCREEN_DPI = 96;
/** Size at which a font is measured; its advances and line box scale with it. */
const MEASURED_PX = 1000;
const DEFAULT_FONT_SIZE = 11;

type FetchImage = (path: string, mimeType: string) => Promise<Blob>;

/** What the headers, the footers and the pictures of a page take from the document. */
export interface PageSource {
  /** What the codes of its header and footer stand for. */
  readonly facts: PageFacts;
  /** The page counted from 1 over all sheets that are printed. */
  readonly sheetOfPaper: number;
  readonly fetchImage: FetchImage;
  /** The pictures of the headers and footers in a `legacyDrawingHF` part. */
  readonly readPictures: (part: string) => HeaderFooterPictures;
}

/** What all sheets of a document are printed with. */
export interface PrintOptions {
  readonly styles: Styles;
  readonly cjkFallback: CjkLang;
  readonly regionalFormat: string;
}

/** A sheet divided into pages. It holds no cells: a page is painted from the
 *  worksheet, which may have been read again. */
export interface SheetPrint {
  readonly plan: PrintPlan;
  readonly printDigit: number;
}

/** Divide a worksheet into pages with the fonts of a canvas.
 *
 *  @param ctx only measures text */
export function planSheet(ctx: CanvasRenderingContext2D, worksheet: Worksheet, options: PrintOptions): SheetPrint {
  bindXlsxCanvasFonts(ctx, worksheet);
  const metrics = printMetrics(ctx, worksheet, options);
  return { plan: planPrint(worksheet, options.styles, metrics), printDigit: metrics.printDigit };
}

/** Paint one page, and load the pictures on it.
 *
 *  @param ctx measures CSS px from the corner of the paper
 *  @param page counted from 0 in the plan */
export async function paintSheetPage(
  ctx: CanvasRenderingContext2D, worksheet: Worksheet, { plan, printDigit }: SheetPrint, page: number,
  { facts, sheetOfPaper, fetchImage, readPictures }: PageSource, { styles, cjkFallback, regionalFormat }: PrintOptions,
): Promise<void> {
  if (worksheet.charts?.length) await ensureClassicChartRenderer();
  const own = printPage(plan, page);
  const images = new Map<string, CanvasImageSource | null>();
  const { rows, cols, titleRows, titleCols } = own;
  const frame = pageFrame(plan, own, printDigit);
  // Titles count as frozen rows and columns, so those before them come along.
  await prefetchImages(worksheet, images, fetchImage, {
    viewport: { row: rows.first, rows: rows.last - rows.first + 1, col: cols.first, cols: cols.last - cols.first + 1 },
    width: Infinity, height: Infinity, freezeRows: titleRows?.last ?? 0, freezeCols: titleCols?.last ?? 0,
    cellScale: frame.cs, regionalFormat,
    geometry: {
      axesAtScale: () => ({ col: frame.cols.axis, row: frame.rows.axis }),
      effectiveFrozenBands: ({ rows, cols }) => ({ rows, cols }),
    },
  });
  const { printSettings } = worksheet;
  const part = printSettings?.headerFooter && headerFooterResources(printSettings.headerFooter).__picturesPart;
  const pictures: HeaderFooterPictures = part === undefined ? new Map() : readPictures(part);
  const headerImages = await headerFooterImages(pictures, fetchImage);
  bindXlsxCanvasFonts(ctx, worksheet);
  // Preliminary: the header and footer lie behind the cells.
  if (printSettings) {
    paintHeaderFooter(ctx, printSettings, plan, page, {
      facts, sheetOfPaper, font: normalFont(worksheet), pictures, images: headerImages, cjkFallback,
    });
  }
  paintPrintPage(ctx, worksheet, styles, plan, own, printDigit, { loadedImages: images, regionalFormat }, cjkFallback);
}

/** The font of cells without a style of their own: no name stands for it. */
function normalFont(worksheet: Worksheet): { readonly name: null; readonly size: number } {
  return { name: null, size: worksheet.normalFontSize ?? worksheet.defaultFontSize ?? DEFAULT_FONT_SIZE };
}

/** The numbers that the plan needs from the bound fonts. */
function printMetrics(ctx: CanvasRenderingContext2D, worksheet: Worksheet, options: PrintOptions): PrintMetrics {
  const screenDigit = getGridGeometryForWorksheet(worksheet).maximumDigitWidth;
  const normal = normalFont(worksheet);
  const font: CellFont = {
    ...normal, bold: worksheet.defaultFontBold === true, italic: worksheet.defaultFontItalic === true,
    underline: false, strike: false, color: null,
  };
  ctx.save();
  ctx.font = buildFont(ctx, font, 1, options.cjkFallback, '0', MEASURED_PX);
  const digit = maxDigitAdvance(ctx) / MEASURED_PX;
  // The canvas takes the box from the `hhea` or `OS/2` table of the face that it draws.
  const { fontBoundingBoxAscent, fontBoundingBoxDescent } = ctx.measureText('0');
  ctx.restore();
  const line = (fontBoundingBoxAscent + fontBoundingBoxDescent) / MEASURED_PX;
  // Rows that state no height keep the lines and the height of the screen, as their
  // text is painted in those lines.
  const fitted = derivedAutoRowHeights(
    worksheetWithAutoRowHeights(ctx, worksheet, options.styles, options.cjkFallback, options.regionalFormat));
  return {
    screenDigit,
    printDigit: printDigitWidth(digit, worksheet.defaultFontSize ?? DEFAULT_FONT_SIZE)
      || Math.round((screenDigit * DOTS_PER_INCH) / SCREEN_DPI),
    screenDefaultRow: (Math.round(defaultRow(line, normal.size, SCREEN_DPI)) * 72) / SCREEN_DPI,
    printDefaultRow: (defaultRow(line, normal.size, DOTS_PER_INCH) * 72) / DOTS_PER_INCH,
    rowHeight: ({ index }) => fitted.get(index),
    textReach: (column) => textReach(ctx, worksheet, options, column),
  };
}

/** Preliminary: height in the dots of a device of a row of the Normal font. It is the
 *  line of the font, whose size is a whole number of dots, and two pixels of the
 *  screen. `line` is the height of the line in em. */
function defaultRow(line: number, points: number, dpi: number): number {
  return line * Math.round((points * dpi) / 72) + (2 * dpi) / SCREEN_DPI;
}

/** The last column into which a text runs, from `column`, the last one with something
 *  to show, on. Preliminary: with the sizes of the screen. */
function textReach(
  ctx: CanvasRenderingContext2D, worksheet: Worksheet, { styles, cjkFallback, regionalFormat }: PrintOptions, column: number,
): number {
  const { cellMap, nonEmptyColsByRow, cfContext, structuredStyleMap, mergeAnchorSet } = getSheetRenderCache(worksheet, styles);
  const { row: rowAxis, col: colAxis } = getGridGeometryForWorksheet(worksheet);
  beginCfPass(cfContext);
  /** The ones of `rows` whose text runs into column `col`. */
  const reaching = (rows: readonly number[], col: number): number[] => [...virtualizedTextOverflowOverscan(
    ctx, worksheet, styles, cellMap, nonEmptyColsByRow,
    (row, at) => evaluateCf(cellMap.get(`${row}:${at}`), row, at, cfContext, styles.dxfs ?? []),
    structuredStyleMap, mergeAnchorSet, colAxis, rowAxis, rows, col, col, 1,
    worksheet.rightToLeft === true, cjkFallback, regionalFormat,
  ).anchorKeys].map((key) => parseInt(key, 10));

  // Only the last value of a row has nothing but empty cells after it.
  let rows = [...nonEmptyColsByRow].filter(([row, cols]) => {
    let at = cols.length - 1;
    while (at > 0 && colAxis.sizeOf(cols[at]) === 0) at--;
    return rowAxis.sizeOf(row) > 0 && cellMap.get(`${row}:${cols[at]}`)?.value.type === 'text';
  }).map(([row]) => row).sort((a, b) => a - b);
  let last = column;
  let grows = true;
  for (let step = 1; step >= 1;) {
    const further = last + step <= MAX_WORKSHEET_COL ? reaching(rows, last + step) : [];
    if (further.length > 0) {
      last += step;
      rows = further;
    } else {
      grows = false;
    }
    step = grows ? step * 2 : step / 2;
  }
  return last;
}

/** The pictures of `&G` codes, decoded as those of a sheet are. One that cannot be
 *  decoded is left out. */
async function headerFooterImages(
  pictures: HeaderFooterPictures, fetchImage: FetchImage,
): Promise<ReadonlyMap<string, CanvasImageSource | null>> {
  const images = new Map<string, CanvasImageSource | null>();
  await Promise.all([...pictures.values()].map(async (picture) => {
    const { imagePath, mimeType, widthPt, heightPt, srcRect } = picture;
    try {
      images.set(headerFooterPictureKey(picture), await decodeImageSource(
        imagePath, mimeType, undefined, fetchImage, widthPt, heightPt, srcRect,
        imagePixelTransform(picture, headerFooterPictureFrame(picture))));
    } catch (error) {
      if (isTerminalImageAcquisitionError(error)) throw error;
    }
  }));
  return images;
}
