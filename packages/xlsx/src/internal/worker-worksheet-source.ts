import type { WasmParserHost } from '@silurus/ooxml-core';
import {
  openModelSourceModule,
  requireModelSourceArchiveMethods,
  type ModelSourceModuleDescriptor,
  type ModelSourceOpenContext,
  type OpenedModelSourceModule,
} from '@silurus/ooxml-core/internal/model-source';
import { WorkerModelSourceOwner } from '@silurus/ooxml-core/internal/worker-model-source';
import type { WorksheetCursorArchive } from '../worksheet-pull-source-worker.js';
import type { FormulaCellsRequest } from '../formula-cells.js';
import {
  configureHostLayout,
  isHostLayoutResult,
  requestHostLayoutFromPage,
  type HostLayoutArchive,
  type HostLayoutFont,
} from './host-layout.js';

export interface WorkerWorksheetArchive extends WorksheetCursorArchive {
  assert_healthy(): void;
  parse(): Uint8Array;
  extract_image(path: string): Uint8Array;
  /** An archive whose worksheets name no other sheets in `formulaSheets` omits it. */
  formula_cells?(...request: FormulaCellsRequest): Uint8Array;
}

/**
 * The workbook archive an XLSX model source supplies: the XLSX parser
 * archive's workbook bootstrap, worksheet cursor and image reads. Optional
 * capabilities: without `resource_usage` / `sheet_cursor_resource_usage`
 * metrics and worksheet pulls carry no usage snapshot,
 * without `to_markdown` `toMarkdown()` rejects, and `host_layout_request` /
 * `configure_host_layout` ask the host for the Normal font's maximum digit
 * width (see host-layout.ts).
 */
export interface XlsxModelSourceArchive extends WorkerWorksheetArchive, HostLayoutArchive {
  resource_usage?(): Uint8Array;
  to_markdown?(): string;
}

export interface OoxmlWorksheetArchive extends WorkerWorksheetArchive {
  free(): void;
  resource_usage(): Uint8Array;
  sheet_cursor_resource_usage(): Uint8Array;
  to_markdown(): string;
}

const REQUIRED_ARCHIVE_METHODS = [
  'open_sheet_cursor',
  'pull_sheet_cursor',
  'sheet_cursor_pull_finished',
  'acknowledge_sheet_cursor_terminal',
  'cancel_sheet_cursor',
  'close_sheet_cursor',
  'assert_healthy',
  'parse',
  'extract_image',
] as const;

export function validateXlsxModelSourceArchive(value: unknown): XlsxModelSourceArchive {
  requireModelSourceArchiveMethods(value, 'XLSX', REQUIRED_ARCHIVE_METHODS);
  return value as XlsxModelSourceArchive;
}

/** XLSX defines no view defaults; any reported key fails closed. */
export function validateXlsxModelSourceViewDefaults(value: Readonly<Record<string, boolean>>): void {
  const [key] = Object.keys(value);
  if (key !== undefined) throw new TypeError(`unsupported XLSX model source view default: ${key}`);
}

type OpenModelSource = (
  descriptor: ModelSourceModuleDescriptor,
  bytes: Uint8Array,
  transfer: readonly Transferable[],
  context?: ModelSourceOpenContext,
) => Promise<OpenedModelSourceModule<XlsxModelSourceArchive>>;

const openXlsxModelSource: OpenModelSource = (descriptor, bytes, transfer, context) =>
  openModelSourceModule(descriptor, bytes, validateXlsxModelSourceArchive, undefined, transfer, context);

/** The XLSX {@link WorkerModelSourceOwner}, which also settles the host layout. */
export class WorkerWorksheetSourceOwner<TArchive extends OoxmlWorksheetArchive>
  extends WorkerModelSourceOwner<WorkerWorksheetArchive, XlsxModelSourceArchive, TArchive> {
  private measuredMaximumDigitWidth: number | undefined;

  constructor(
    ooxmlHost: WasmParserHost<TArchive>,
    private readonly openSource: OpenModelSource = openXlsxModelSource,
  ) {
    super(ooxmlHost, { noun: 'Workbook', cursorMethod: 'pull_sheet_cursor' });
  }

  isHostLayoutResult(value: unknown): boolean {
    return isHostLayoutResult(value);
  }

  requestHostLayoutFromPage(
    scope: Parameters<typeof requestHostLayoutFromPage>[0],
    font: HostLayoutFont,
  ): Promise<number | undefined> {
    return requestHostLayoutFromPage(scope, font);
  }

  /**
   * Open a model source and settle its host layout before any bootstrap or
   * sheet cursor exists. `measure` is the host's renderer-owned measurement.
   */
  async openModelSource(
    bytes: Uint8Array,
    descriptor: ModelSourceModuleDescriptor,
    measure: (font: HostLayoutFont) => number | undefined | Promise<number | undefined>,
    transfer: readonly Transferable[] = [],
    context?: ModelSourceOpenContext,
  ): Promise<void> {
    if (this.loaded) throw new Error('Workbook source already loaded');
    const opened = await this.openSource(descriptor, bytes, transfer, context);
    this.adopt(opened, validateXlsxModelSourceViewDefaults);
    const source = this.modelSource;
    try {
      this.measuredMaximumDigitWidth = await configureHostLayout(opened.archive, measure);
      if (this.modelSource !== source) throw new Error('Workbook source open was superseded');
    } catch (error) {
      if (this.modelSource === source) {
        try { this.closeModelSource(); } catch {}
      }
      throw error;
    }
  }

  /** The width the host configured for the model source, if any. */
  get maximumDigitWidth(): number | undefined {
    return this.measuredMaximumDigitWidth;
  }

  override closeModelSource(): void {
    this.measuredMaximumDigitWidth = undefined;
    super.closeModelSource();
  }
}
