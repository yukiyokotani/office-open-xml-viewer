import type { WasmParserHost } from '@silurus/ooxml-core';
import {
  openModelSourceModule,
  requireModelSourceArchiveMethods,
  type ModelSourceModuleDescriptor,
  type ModelSourceOpenContext,
  type OpenedModelSourceModule,
} from '@silurus/ooxml-core/internal/model-source';
import { WorkerModelSourceOwner } from '@silurus/ooxml-core/internal/worker-model-source';
import type { PptxSlideCursorArchive } from '../slide-cursor-operation.js';

export interface WorkerCursorArchive extends PptxSlideCursorArchive {
  assert_healthy(): void;
  presentation_bootstrap(): Uint8Array;
  extract_image(path: string): Uint8Array;
}

/**
 * The presentation archive a PPTX model source supplies: the PPTX parser
 * archive's bootstrap, slide cursor and image reads. Optional capabilities:
 * without `extract_media` / `extract_font` those reads reject, without
 * `resource_usage` metrics carry no usage snapshot, and without `to_markdown`
 * `toMarkdown()` rejects.
 */
export interface PptxModelSourceArchive extends WorkerCursorArchive {
  extract_media?(path: string): Uint8Array;
  extract_font?(path: string): Uint8Array;
  resource_usage?(): Uint8Array;
  to_markdown?(): string;
}

export interface OoxmlWorkerArchive extends WorkerCursorArchive {
  free(): void;
  extract_media(path: string): Uint8Array;
  extract_font(path: string): Uint8Array;
  resource_usage(): Uint8Array;
  to_markdown(): string;
}

const REQUIRED_ARCHIVE_METHODS = [
  'pull_slide',
  'slide_cursor_resource_usage',
  'acknowledge_slide',
  'cancel_slide',
  'close_presentation_session',
  'assert_healthy',
  'presentation_bootstrap',
  'extract_image',
] as const;

export function validatePptxModelSourceArchive(value: unknown): PptxModelSourceArchive {
  requireModelSourceArchiveMethods(value, 'PPTX', REQUIRED_ARCHIVE_METHODS);
  return value as PptxModelSourceArchive;
}

/** PPTX defines no view defaults; any reported key fails closed. */
export function validatePptxModelSourceViewDefaults(value: Readonly<Record<string, boolean>>): void {
  const [key] = Object.keys(value);
  if (key !== undefined) throw new TypeError(`unsupported PPTX model source view default: ${key}`);
}

type OpenModelSource = (
  descriptor: ModelSourceModuleDescriptor,
  bytes: Uint8Array,
  transfer: readonly Transferable[],
  context?: ModelSourceOpenContext,
) => Promise<OpenedModelSourceModule<PptxModelSourceArchive>>;

const openPptxModelSource: OpenModelSource = (descriptor, bytes, transfer, context) =>
  openModelSourceModule(descriptor, bytes, validatePptxModelSourceArchive, undefined, transfer, context);

/** The PPTX {@link WorkerModelSourceOwner}. */
export class WorkerPresentationSourceOwner<TArchive extends OoxmlWorkerArchive>
  extends WorkerModelSourceOwner<WorkerCursorArchive, PptxModelSourceArchive, TArchive> {
  constructor(
    ooxmlHost: WasmParserHost<TArchive>,
    private readonly openSource: OpenModelSource = openPptxModelSource,
  ) {
    super(ooxmlHost, { noun: 'Presentation', cursorMethod: 'pull_slide' });
  }

  async openModelSource(
    bytes: Uint8Array,
    descriptor: ModelSourceModuleDescriptor,
    transfer: readonly Transferable[] = [],
    context?: ModelSourceOpenContext,
  ): Promise<PptxModelSourceArchive> {
    if (this.loaded) throw new Error('Presentation source already loaded');
    const opened = await this.openSource(descriptor, bytes, transfer, context);
    this.adopt(opened, validatePptxModelSourceViewDefaults);
    return opened.archive;
  }

  extractMedia(path: string): Uint8Array {
    return this.optional('extract_media', 'media extraction', (archive) => archive.extract_media(path));
  }

  extractFont(path: string): Uint8Array {
    return this.optional('extract_font', 'font extraction', (archive) => archive.extract_font(path));
  }
}
