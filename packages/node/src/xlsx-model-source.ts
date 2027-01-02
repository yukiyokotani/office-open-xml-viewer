import {
  acquireXlsxNodeSession,
  normalizeXlsxWorksheetPolicy,
  type XlsxNodeAcquisition,
  type XlsxNodeArchive,
} from '@silurus/ooxml-xlsx/internal/session';
import { WorksheetPullWorker as SourcePullWorker } from '@silurus/ooxml-xlsx/internal/source-pull-worker';
import { GridGeometry } from '@silurus/ooxml-xlsx/internal/grid-geometry';
import { throwIfAborted } from '@silurus/ooxml-core/internal/abort';
import type { OoxmlNodeSessionOptions } from './session-options.ts';
import { resolveNodeSessionInput } from './model-source.ts';
import { XlsxWorkbookSessionImpl, type OpenXlsxWorkbookOptions, type XlsxWorksheetRowChunk } from './xlsx.ts';

export async function openXlsxSource(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenXlsxWorkbookOptions,
  wasmModule: () => WebAssembly.Module,
): Promise<XlsxWorkbookSessionImpl> {
  const acquired = await acquireXlsxInput(buffer, options, wasmModule);
  return new SourceXlsxWorkbookSession(acquired, options);
}

class SourceXlsxWorkbookSession extends XlsxWorkbookSessionImpl {
  constructor(private readonly acquired: XlsxInputAcquisition, options: OpenXlsxWorkbookOptions) {
    super(acquired.closeArchive, acquired.archive as XlsxNodeArchive,
      acquired.workbookIndex, acquired.metrics, acquired.usage, options.signal, acquired.worksheetPolicy, acquired.internalLimitScale, options);
    const policy = acquired.worksheetPolicy;
    this.pull = new SourcePullWorker(
      () => acquired.archive,
      undefined,
      undefined,
      undefined,
      undefined,
      () => policy,
    );
  }

  override async toPdf(options?: Parameters<XlsxWorkbookSessionImpl['toPdf']>[0]): Promise<Uint8Array> {
    // Their models have no print settings yet, so the pages would be wrong.
    if (this.acquired.fromModelSource) {
      throw new Error('PDF export: workbooks of a legacyXls or ods source cannot be written yet');
    }
    return super.toPdf(options);
  }

  override async *worksheetRows(sheetIndex: number): AsyncGenerator<XlsxWorksheetRowChunk, void, void> {
    for await (const unit of super.worksheetRows(sheetIndex)) {
      if (unit.kind === 'finished') {
        // Preserve the Normal-font width used when the selected source placed
        // anchors; the ordinary OOXML session does no host-layout work.
        const mdw = this.workbookIndex.layoutMetrics?.maximumDigitWidth;
        if (mdw !== undefined) GridGeometry.forWorksheet(unit.worksheet, mdw);
      }
      yield unit;
    }
  }
}

type XlsxInputAcquisition = XlsxNodeAcquisition & { readonly fromModelSource?: true };

/** Selected-source XLSX acquisition and renderer-owned Normal-font layout. */
export async function acquireXlsxInput(
  buffer: ArrayBuffer | Uint8Array,
  options: OoxmlNodeSessionOptions & Pick<OpenXlsxWorkbookOptions, 'factory' | 'legacyXls' | 'ods'>,
  wasmModule: () => WebAssembly.Module,
): Promise<XlsxInputAcquisition> {
  const worksheetPolicy = normalizeXlsxWorksheetPolicy(options);
  const snapshot = { ...options, xlsxWorksheetLimits: worksheetPolicy.worksheet };
  const {
    acquireXlsxSessionFromArchive,
    configureHostLayout,
    MDW_FALLBACK,
    validateXlsxModelSourceArchive,
    validateXlsxModelSourceViewDefaults,
  } = await import('@silurus/ooxml-xlsx/internal/model-source-session');
  const input = await resolveNodeSessionInput(
    buffer, 'xlsx', { ...snapshot, sources: [snapshot.legacyXls, snapshot.ods], worksheetPolicy }, validateXlsxModelSourceArchive,
  );
  if (input.kind === 'ooxml') {
    return acquireXlsxNodeSession(input.bytes, wasmModule(), snapshot);
  }
  const { opened } = input;
  let maximumDigitWidth: number | undefined;
  try {
    validateXlsxModelSourceViewDefaults(opened.viewDefaults);
    maximumDigitWidth = await configureHostLayout(opened.archive, async (font) => {
      // Library policy, not an Office rule: without a canvas factory nothing
      // in this realm can measure the Normal font, and this session renders
      // nothing. Resolve cell anchors with the grid's own §18.3.1.13 fallback
      // width instead of omitting the drawings, so their models (and their
      // getImage() bytes) stay readable. The width is recorded in
      // `layoutMetrics`, so a later render sizes the grid with the same width
      // and drawings stay aligned with it; column positions are approximate
      // when the Normal font's measured digit width differs. The width is
      // passed as approximate, so an anchor the source cannot place is
      // omitted with its warning (as without any width) instead of
      // rejecting a workbook whose cells opened before.
      if (!options.factory) return MDW_FALLBACK;
      const { measureHostLayoutFont } = await import('@silurus/ooxml-xlsx/internal/host-layout-measure');
      const context = options.factory.createCanvas(1, 1).getContext('2d');
      return context
        ? measureHostLayoutFont(font, context as unknown as CanvasRenderingContext2D)
        : undefined;
    }, { approximate: !options.factory });
    throwIfAborted(options.signal, 'XLSX workbook session was aborted');
  } catch (error) {
    try { opened.close(); } catch {}
    throw error;
  }
  const acquired = await acquireXlsxSessionFromArchive({
    archive: opened.archive,
    sourceByteLength: input.sourceByteLength,
    ...(maximumDigitWidth === undefined ? {} : { layoutMetrics: { maximumDigitWidth } }),
    closeArchive: opened.close,
  }, snapshot);
  return { ...acquired, fromModelSource: true };
}
