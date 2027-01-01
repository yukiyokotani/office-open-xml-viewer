import type { WasmParserHost } from '@silurus/ooxml-core';
import {
  openModelSourceModule,
  requireModelSourceArchiveMethods,
  type ModelSourceModuleDescriptor,
  type ModelSourceOpenContext,
  type OpenedModelSourceModule,
} from '@silurus/ooxml-core/internal/model-source';
import { WorkerModelSourceOwner } from '@silurus/ooxml-core/internal/worker-model-source';
import type { DocxDocumentCursorArchive } from '../document-pull-worker.js';

export interface WorkerDocumentArchive extends DocxDocumentCursorArchive {
  assert_healthy(): void;
  extract_image(path: string): Uint8Array;
}

/**
 * The document archive a DOCX model source supplies. It exposes the same pull
 * cursor and image reads as the DOCX parser archive; the remaining methods are
 * optional capabilities. Without `resource_usage` a load reports metrics
 * without a usage snapshot, and without `to_markdown` `toMarkdown()` rejects.
 */
export interface DocxModelSourceArchive extends WorkerDocumentArchive {
  image_mime_type?(path: string): string;
  resource_usage?(): Uint8Array;
  to_markdown?(): string;
}

export interface OoxmlWorkerDocumentArchive extends WorkerDocumentArchive {
  free(): void;
  resource_usage(): Uint8Array;
  to_markdown(): string;
}

/** The view preferences a DOCX model source may report. */
export interface DocxModelSourceViewDefaults {
  readonly showTrackedChanges?: boolean;
}

const REQUIRED_ARCHIVE_METHODS = [
  'open_document_cursor',
  'pull_document_chunk',
  'document_chunk_done',
  'acknowledge_document_chunk',
  'cancel_document_cursor',
  'close_document_session',
  'assert_healthy',
  'extract_image',
] as const;

export function validateDocxModelSourceArchive(value: unknown): DocxModelSourceArchive {
  requireModelSourceArchiveMethods(value, 'DOCX', REQUIRED_ARCHIVE_METHODS);
  return value as DocxModelSourceArchive;
}

/** Admit exactly `{ showTrackedChanges?: boolean }`; any other key fails closed. */
export function validateDocxModelSourceViewDefaults(
  value: Readonly<Record<string, boolean>>,
): DocxModelSourceViewDefaults {
  for (const key of Object.keys(value)) {
    if (key !== 'showTrackedChanges') {
      throw new TypeError(`unsupported DOCX model source view default: ${key}`);
    }
  }
  return value.showTrackedChanges === undefined
    ? {}
    : { showTrackedChanges: value.showTrackedChanges };
}

type OpenModelSource = (
  descriptor: ModelSourceModuleDescriptor,
  bytes: Uint8Array,
  transfer: readonly Transferable[],
  context?: ModelSourceOpenContext,
) => Promise<OpenedModelSourceModule<DocxModelSourceArchive>>;

const openDocxModelSource: OpenModelSource = (descriptor, bytes, transfer, context) =>
  openModelSourceModule(descriptor, bytes, validateDocxModelSourceArchive, undefined, transfer, context);

/**
 * The DOCX {@link WorkerModelSourceOwner}. It also supports cancelling an open:
 * closing the source while one is pending supersedes it.
 */
export class WorkerDocumentSourceOwner<TArchive extends OoxmlWorkerDocumentArchive>
  extends WorkerModelSourceOwner<WorkerDocumentArchive, DocxModelSourceArchive, TArchive> {
  private pending: object | undefined;
  private sourceViewDefaults: DocxModelSourceViewDefaults = {};

  constructor(
    ooxmlHost: WasmParserHost<TArchive>,
    private readonly openSource: OpenModelSource = openDocxModelSource,
  ) {
    super(ooxmlHost, { noun: 'Document', cursorMethod: 'pull_document_chunk' });
  }

  /** Open a model source; resolves to the view defaults it reported. */
  async openModelSource(
    bytes: Uint8Array,
    descriptor: ModelSourceModuleDescriptor,
    transfer: readonly Transferable[] = [],
    context?: ModelSourceOpenContext,
  ): Promise<DocxModelSourceViewDefaults> {
    if (this.pending || this.loaded) throw new Error('Document source already loaded or opening');
    const token = {};
    this.pending = token;
    try {
      const opened = await this.openSource(descriptor, bytes, transfer, context);
      this.sourceViewDefaults = this.adopt(opened, validateDocxModelSourceViewDefaults, this.pending !== token);
      return this.sourceViewDefaults;
    } finally {
      if (this.pending === token) this.pending = undefined;
    }
  }

  get viewDefaults(): DocxModelSourceViewDefaults {
    return this.sourceViewDefaults;
  }

  override closeModelSource(): void {
    this.pending = undefined;
    this.sourceViewDefaults = {};
    super.closeModelSource();
  }
}
