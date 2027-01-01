/**
 * Worker-realm pieces shared by the DOCX / XLSX / PPTX source owners. Each
 * owner holds exactly one archive — the format parser's or one opened by an
 * application model source — and keeps its own opening rules (pending opens,
 * view defaults, host layout); only the mechanics below are format-neutral.
 *
 * Import this module only from the source owners: they ship in the on-demand
 * source sidecars, outside the ordinary OOXML workers.
 */
import { archiveUnavailableError } from '../worker/archive-unavailable.js';
import { withWasmResourceErrors } from '../worker/error-wire.js';
import { isWasmTrap } from '../worker/wasm-guard.js';
import type { WasmParserHost } from '../worker/wasm-guard.js';
import {
  copyModelSourceBytes,
  hasModelSourceCapability,
  unsupportedModelSourceCapability,
  type OpenedModelSourceModule,
} from './model-source.js';

/**
 * Wrap a model-source archive so its pull-cursor `method` returns bytes copied
 * into a fresh, exactly-sized buffer. The ordinary pull coordinator transfers
 * cursor payloads; a source archive's bytes may alias memory the source still
 * owns, so normalizing here keeps the coordinator's transfer path unchanged.
 */
export function copyingCursorArchive<TArchive extends object>(
  archive: TArchive,
  method: keyof TArchive & string,
): TArchive {
  return new Proxy(archive, {
    get(target, key) {
      if (key === method) {
        return (...args: unknown[]) => new Uint8Array(copyModelSourceBytes(
          Reflect.apply(target[method] as (...callArgs: unknown[]) => Uint8Array, target, args),
        ));
      }
      const value = Reflect.get(target, key);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
}

/**
 * Run one operation against a model-source archive under the resource-error
 * boundary. A WASM trap leaves the source unusable, so `onTrap` closes it (its
 * own failure is ignored) before the trap propagates.
 */
export function runModelSourceOperation<T>(operation: () => T, onTrap: () => void): T {
  try {
    return withWasmResourceErrors(operation);
  } catch (error) {
    if (isWasmTrap(error)) {
      try { onTrap(); } catch {}
    }
    throw error;
  }
}

/** What every worker archive offers, whoever opened it. */
export interface WorkerSourceArchive {
  extract_image(path: string): Uint8Array;
}

/** The two methods every OOXML parser archive adds; a model source may leave
 *  them out. */
export interface OoxmlSourceArchive extends WorkerSourceArchive {
  resource_usage(): Uint8Array;
  to_markdown(): string;
}

/** An adopted model source. */
export interface OwnedModelSource<TModel> {
  readonly archive: TModel;
  /** The archive with its cursor bytes copied for transfer. */
  readonly transferArchive: TModel;
  close(): void;
}

/** The format's words for {@link WorkerModelSourceOwner}. */
export interface WorkerModelSourceOwnerFormat<TModel> {
  /** The document noun its errors start with, for example `Workbook`. */
  readonly noun: string;
  /** The pull-cursor method whose bytes are transferred. */
  readonly cursorMethod: keyof TModel & string;
}

/**
 * Owns the one worker-local archive of a format: either the parser archive held
 * by `ooxmlHost`, or an archive opened by an application-supplied model source.
 * OOXML calls run under the parser host's trap boundary; a trap from a
 * model-source archive closes that source. The format class opens the source,
 * with its own admission rules, and hands it to {@link adopt}.
 */
export abstract class WorkerModelSourceOwner<
  TArchive extends WorkerSourceArchive,
  TModel extends TArchive & Partial<OoxmlSourceArchive>,
  TOoxml extends TArchive & OoxmlSourceArchive,
> {
  protected modelSource: OwnedModelSource<TModel> | undefined;

  protected constructor(
    private readonly ooxmlHost: WasmParserHost<TOoxml>,
    private readonly format: WorkerModelSourceOwnerFormat<TModel>,
  ) {}

  get kind(): 'ooxml' | 'model-source' {
    return this.modelSource ? 'model-source' : 'ooxml';
  }

  copyBytes(value: Uint8Array): ArrayBuffer {
    return copyModelSourceBytes(value);
  }

  extractImage(path: string): ArrayBuffer {
    return this.execute((archive) => this.copyBytes(archive.extract_image(path)));
  }

  cursor(): TArchive | null {
    return this.modelSource?.archive ?? this.ooxmlHost.archive;
  }

  execute<T>(operation: (archive: TArchive) => T): T {
    const source = this.modelSource;
    if (!source) {
      const archive = this.ooxmlHost.archive;
      if (!archive) throw archiveUnavailableError(`${this.format.noun} not loaded`);
      return this.ooxmlHost.run(() => operation(archive));
    }
    return runModelSourceOperation(
      () => operation(source.transferArchive),
      () => { if (this.modelSource === source) this.closeModelSource(); },
    );
  }

  /** ZIP resource accounting; `undefined` when the source lacks the capability. */
  resourceUsage(): Uint8Array | undefined {
    const source = this.modelSource;
    if (source && !hasModelSourceCapability(source.archive, 'resource_usage')) return undefined;
    return this.optional('resource_usage', 'resource usage', (archive) => archive.resource_usage());
  }

  toMarkdown(): string {
    return this.optional('to_markdown', 'Markdown conversion', (archive) => archive.to_markdown());
  }

  closeModelSource(): void {
    const source = this.modelSource;
    this.modelSource = undefined;
    source?.close();
  }

  /** Whether this worker already holds an archive of either kind. */
  protected get loaded(): boolean {
    return Boolean(this.modelSource || this.ooxmlHost.archive);
  }

  /**
   * Take ownership of what the format just opened and return its admitted view
   * defaults. Rejected defaults, a superseded open, or an archive that arrived
   * meanwhile close it instead. The cursor bytes are normalized here, so the
   * ordinary pull coordinator keeps its transfer path and never inspects source
   * ownership.
   */
  protected adopt<TDefaults>(
    opened: OpenedModelSourceModule<TModel>,
    admitViewDefaults: (value: Readonly<Record<string, boolean>>) => TDefaults,
    superseded = false,
  ): TDefaults {
    let viewDefaults: TDefaults;
    try {
      viewDefaults = admitViewDefaults(opened.viewDefaults);
      if (superseded || this.loaded) throw new Error(`${this.format.noun} source open was superseded`);
    } catch (error) {
      try { opened.close(); } catch {}
      throw error;
    }
    this.modelSource = {
      archive: opened.archive,
      transferArchive: copyingCursorArchive<TModel>(opened.archive, this.format.cursorMethod),
      close: opened.close,
    };
    return viewDefaults;
  }

  /** Call a method that the parser archive always has and a source may lack. */
  protected optional<T>(
    method: keyof TOoxml & string,
    operation: string,
    call: (archive: TOoxml) => T,
  ): T {
    const source = this.modelSource;
    if (source) {
      if (!hasModelSourceCapability(source.archive, method)) {
        throw unsupportedModelSourceCapability(operation);
      }
      return this.execute(() => call(source.archive as TModel & TOoxml));
    }
    const archive = this.ooxmlHost.archive;
    if (!archive) throw new Error(`${this.format.noun} not loaded`);
    return this.ooxmlHost.run(() => call(archive));
  }
}
