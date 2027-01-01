import { normalizeInternalLimitScale } from '../worker/resource-policy.js';
/**
 * Application-supplied model sources.
 *
 * A model source lets an application open input that is not an OOXML package
 * into a renderer's own model archive: the same pull cursors, image reads and
 * optional capabilities the DOCX / XLSX / PPTX parser WASM archives expose.
 * Core and the format packages know only this contract. They never name,
 * import or special-case a concrete source; which inputs a source accepts, its
 * size limits and its container sniffing belong to the source itself.
 *
 * The split has two realms:
 *
 *  - {@link ModelSource} lives in the calling realm (the page or Node). The
 *    loader asks each configured source, in order, to `claim()` the raw input
 *    bytes. The first source that claims them supplies a
 *    {@link ModelSourceModuleDescriptor} from `beginLoad()`.
 *  - The descriptor is structured-clone safe. The realm that owns the parser
 *    archive (normally a Worker, or Node) imports `moduleUrl` and calls its
 *    `openModelSource()` export ({@link ModelSourceModule}).
 *
 * Security boundary: module URLs come only from application options. Document
 * content never selects, extends or rewrites a module URL or its config.
 */

import { createAbortError, throwIfAborted, type LoadCancellation } from '../internal/abort.js';

const ABORT_MESSAGE = 'model source load was aborted';

export type ModelSourceTarget = 'docx' | 'xlsx' | 'pptx';

/** Scalar configuration passed verbatim to a source module. */
export type ModelSourceConfigValue = string | number | boolean | null;

export type ModelSourceConfig = Readonly<Record<string, ModelSourceConfigValue>>;

export const MODEL_SOURCE_MODULE_PROTOCOL = 'ooxml-model-source-module/v2';

/** Structured-clone-safe instructions for loading one source module. */
export interface ModelSourceModuleDescriptor {
  readonly protocol: typeof MODEL_SOURCE_MODULE_PROTOCOL;
  readonly target: ModelSourceTarget;
  /** Absolute http(s), file or blob URL of a self-contained ES module. */
  readonly moduleUrl: string;
  /** Frozen, bounded scalar configuration for the module. */
  readonly config: ModelSourceConfig;
}

/** One admitted load, returned by {@link ModelSource.beginLoad}. */
export interface ModelSourceLoad {
  readonly module: ModelSourceModuleDescriptor;
  /**
   * Objects transferred with the load request and handed to
   * `openModelSource()` as its fourth argument, in order.
   */
  readonly transfer?: readonly Transferable[];
  /** Called once when the load settles, successfully or not. */
  release(): void;
}

/** Calling-realm half of a model source. */
export interface ModelSource<T extends ModelSourceTarget = ModelSourceTarget> {
  readonly target: T;
  /**
   * Synchronous, content-free admission of the raw input bytes. `true` selects
   * this source, `false` leaves the input to the next source or to the
   * ordinary OOXML path. Throwing rejects the load (fail closed).
   */
  claim(bytes: Uint8Array): boolean;
  beginLoad(): ModelSourceLoad;
}

/** What a source module returns for one opened input. */
export interface OpenedModelSource<TArchive> {
  /** The renderer archive (see each format's model-source archive contract). */
  readonly archive: TArchive;
  /**
   * The document's own view preferences, applied only where the caller did
   * not choose explicitly. Each format validates the keys it understands and
   * rejects any other key.
   */
  readonly viewDefaults?: Readonly<Record<string, boolean>>;
  /** Release the archive and every native resource it holds. Idempotent. */
  close(): void;
}

/** v2 rejection signal: open or a synchronous archive method may throw a string
 * `MODEL_SOURCE_UNSUPPORTED:{"format":"source-id","reason":"source-subset"}`.
 * The viewer validates and reconstructs it as OoxmlError('unsupported-content').
 * Sources must never use it for quotas, encryption, traps, transport or misuse.
 * Sources unable to decrypt input may instead throw
 * `OOXML_SOURCE_UNSUPPORTED_ENCRYPTION` (unsupported-encryption).
 * Error objects carrying these exact messages are also accepted.
 *
 * Owning-realm half of a model source: the export `moduleUrl` must provide. */
export interface ModelSourceModule<TArchive = unknown> {
  openModelSource(
    bytes: Uint8Array,
    config: ModelSourceConfig,
    signal?: AbortSignal,
    transfer?: readonly Transferable[],
    context?: ModelSourceOpenContext,
  ): Promise<OpenedModelSource<TArchive>>;
}

/**
 * The loader's normalized ZIP resource policy (`resourceLimits`): the same
 * limits the OOXML path applies to its archive. `null` means the caller
 * removed that limit; a source's own hard ceilings still apply.
 */
export interface ModelSourceResourcePolicy {
  readonly maxArchiveEntryBytes: number | null;
  readonly maxTotalInflatedBytes: number | null;
  readonly maxArchiveEntries: number | null;
  readonly internalLimitScale: number;
}

/** One resolved worksheet counter set of the XLSX worksheet policy. */
export interface ModelSourceWorksheetLimits {
  readonly maxRows: number;
  readonly maxCells: number;
  readonly maxOwnedUtf8Bytes: number;
  readonly maxJsonBytes: number;
}

/**
 * Caller policy a source module receives as `openModelSource()`'s fifth
 * argument, so a source reading a ZIP container or worksheets applies the
 * limits the caller configured for the ordinary OOXML path. It carries only
 * scalar limits, never document data, and is frozen.
 */
export interface ModelSourceOpenContext {
  readonly resourcePolicy: ModelSourceResourcePolicy;
  /** XLSX loads only: the normalized worksheet policy (`worksheetLimits`). */
  readonly worksheetPolicy?: Readonly<{
    worksheet: ModelSourceWorksheetLimits;
    cache: ModelSourceWorksheetLimits;
    maxCoordinateIndexEntries: number;
  }>;
}

const TARGETS: ReadonlySet<string> = new Set<ModelSourceTarget>(['docx', 'xlsx', 'pptx']);
const MODULE_URL_PROTOCOLS: ReadonlySet<string> = new Set(['http:', 'https:', 'file:', 'blob:']);
const DESCRIPTOR_FIELDS = ['protocol', 'target', 'moduleUrl', 'config'] as const;
/** Implementation bounds, not format limits: a descriptor is small metadata. */
const MAX_MODEL_SOURCES = 16;
const MAX_URL_LENGTH = 8192;
const MAX_CONFIG_ENTRIES = 32;
const MAX_CONFIG_STRING_LENGTH = 8192;
const MAX_VIEW_DEFAULT_ENTRIES = 16;
const MAX_TRANSFER_ITEMS = 32;
const CONFIG_KEY = /^[A-Za-z][A-Za-z0-9_]{0,63}$/;

/**
 * Pick the first configured source that claims `bytes`, or `undefined` when
 * none is configured or none claims them. A source for another target is a
 * configuration error. A `signal` (an engine load's caller signal) aborted by
 * a claim() ends the selection with an AbortError: no further claim() runs and
 * nothing is selected for beginLoad().
 */
export function selectModelSource<T extends ModelSourceTarget>(
  sources: readonly ModelSource[] | undefined,
  target: T,
  bytes: Uint8Array,
  signal?: AbortSignal,
): ModelSource<T> | undefined {
  if (sources === undefined) return undefined;
  if (!Array.isArray(sources)) throw new TypeError('model sources must be an array');
  if (sources.length > MAX_MODEL_SOURCES) {
    throw new RangeError(`model source selection accepts at most ${MAX_MODEL_SOURCES} sources`);
  }
  for (const source of sources as readonly unknown[]) {
    if (typeof source !== 'object' || source === null) {
      throw new TypeError('each model source must be an object');
    }
    const candidate = source as Partial<ModelSource>;
    if (candidate.target !== target) {
      throw new TypeError(
        `a ${String(candidate.target)} model source cannot load ${target} input`,
      );
    }
    if (typeof candidate.claim !== 'function' || typeof candidate.beginLoad !== 'function') {
      throw new TypeError('a model source must implement claim() and beginLoad()');
    }
    const claimed: unknown = candidate.claim(bytes);
    throwIfAborted(signal, ABORT_MESSAGE);
    if (typeof claimed !== 'boolean') {
      throw new TypeError('model source claim() must return a boolean');
    }
    if (claimed) return candidate as ModelSource<T>;
  }
  return undefined;
}

/**
 * {@link selectModelSource} over a format's named source options in their
 * fixed claim order (`undefined` slots skipped), also returning the index of
 * the option that claimed. The slot, not the source's identity, says which
 * option won: one provider may fill several options, and the first in claim
 * order is the one selected.
 */
export function selectNamedModelSource<T extends ModelSourceTarget>(
  named: readonly (ModelSource<T> | undefined)[],
  target: T,
  bytes: Uint8Array,
  signal?: AbortSignal,
): { source: ModelSource<T>; slot: number } | undefined {
  const slots: number[] = [];
  const sources: ModelSource<T>[] = [];
  named.forEach((source, slot) => {
    if (source === undefined) return;
    slots.push(slot);
    sources.push(source);
  });
  if (sources.length === 0) return undefined;
  // One source at a time, in order, so each claim() runs exactly as in
  // selectModelSource and the claiming position is known.
  if (sources.length > MAX_MODEL_SOURCES) {
    throw new RangeError(`model source selection accepts at most ${MAX_MODEL_SOURCES} sources`);
  }
  for (let k = 0; k < sources.length; k++) {
    const source = selectModelSource([sources[k]], target, bytes, signal);
    if (source) return { source, slot: slots[k] };
  }
  return undefined;
}

/**
 * The configured sources of one load, in a format's fixed claim order (its
 * named source options, each holding at most one source). `undefined` when
 * none is set. Each entry is validated by {@link selectModelSource}.
 */
export function effectiveModelSources<T extends ModelSourceTarget>(
  ...named: readonly (ModelSource<T> | undefined)[]
): readonly ModelSource<T>[] | undefined {
  const sources = named.filter((source): source is ModelSource<T> => source !== undefined);
  return sources.length === 0 ? undefined : sources;
}

/** Validated, detached result of {@link ModelSource.beginLoad}. */
export interface AdmittedModelSourceLoad {
  readonly module: ModelSourceModuleDescriptor;
  readonly transfer: readonly Transferable[];
  release(): void;
}

/**
 * Start the selected source's load and validate what it returned. The caller
 * must call `release()` exactly when the load settles. Given the
 * cancellation of a caller-signal load (#2674), an abort releases the source
 * at once instead, and an abort inside `beginLoad()` throws here, before the
 * caller starts a worker.
 */
export function beginModelSourceLoad(
  source: ModelSource,
  target: ModelSourceTarget,
  // Structural: a format's declaration build may resolve this module and
  // internal/abort to different copies, which a private member would split.
  cancellation?: Pick<LoadCancellation, 'cancelled' | 'add'>,
): AdmittedModelSourceLoad {
  const load: unknown = source.beginLoad();
  if (typeof load !== 'object' || load === null) {
    throw new TypeError('model source beginLoad() must return an object');
  }
  const record = load as Partial<ModelSourceLoad>;
  const release = record.release;
  if (typeof release !== 'function') {
    throw new TypeError('model source load must provide release()');
  }
  let released = false;
  const releaseOnce = (): void => {
    if (released) return;
    released = true;
    release.call(load);
  };
  try {
    cancellation?.add(releaseOnce);
    if (cancellation?.cancelled) throw createAbortError(ABORT_MESSAGE);
    const sourceModule = validateModelSourceModuleDescriptor(record.module, target);
    const transfer = record.transfer === undefined ? [] : record.transfer;
    if (!Array.isArray(transfer)) {
      throw new TypeError('model source load transfer must be an array');
    }
    if (transfer.length > MAX_TRANSFER_ITEMS) {
      throw new RangeError(`model source load transfer accepts at most ${MAX_TRANSFER_ITEMS} items`);
    }
    const seen = new Set<Transferable>();
    for (const item of transfer) {
      if (
        !(item instanceof ArrayBuffer)
        && !(typeof MessagePort !== 'undefined' && item instanceof MessagePort)
        && !(typeof ImageBitmap !== 'undefined' && item instanceof ImageBitmap)
        && !(typeof OffscreenCanvas !== 'undefined' && item instanceof OffscreenCanvas)
      ) {
        throw new TypeError('model source load transfer contains an unsupported item');
      }
      if (seen.has(item)) throw new TypeError('model source load transfer contains a duplicate item');
      seen.add(item);
    }
    return Object.freeze({
      module: sourceModule,
      transfer: Object.freeze([...transfer]),
      release: releaseOnce,
    });
  } catch (error) {
    try { releaseOnce(); } catch {}
    throw error;
  }
}

/** How {@link modelSourceWorker} rewrites one format's worker protocol. */
export interface ModelSourceWorkerOptions {
  /** The format worker protocol's message discriminator field. */
  readonly discriminator: 'type' | 'kind';
  readonly load: AdmittedModelSourceLoad;
  /** URL of the format's source-owner ESM sidecar. An inline OOXML worker holds
   *  only this URL and imports the sidecar after a source is selected. The
   *  format resolves it, because bundlers only see a literal
   *  `new URL('./x.mjs', import.meta.url)`. */
  readonly sourceOwnerUrl: string;
  /** Format-owned fields added to the `parse` message. */
  readonly parseFields?: Readonly<Record<string, unknown>>;
  /** Format-owned member overrides (for example message listeners). An
   *  `undefined` result falls through to the worker's own member. */
  member?(target: Worker, key: string | symbol): unknown;
}

/**
 * Decorate only the selected-source worker; the ordinary bridge stays
 * unchanged. The source owner initializes itself, so `init` is dropped, and
 * `parse` also names the source module, its owner sidecar and its transferables,
 * which are transferred after the caller's.
 */
export function modelSourceWorker(worker: Worker, options: ModelSourceWorkerOptions): Worker {
  return new Proxy(worker, {
    get(target, key) {
      if (key === 'postMessage') return (message: unknown, transfer?: Transferable[]) => {
        if (typeof message === 'object' && message !== null) {
          const wire = message as Record<string, unknown>;
          const kind = wire[options.discriminator];
          if (kind === 'init') return;
          if (kind === 'parse') {
            const { load, sourceOwnerUrl, parseFields } = options;
            target.postMessage({
              ...wire,
              source: load.module,
              sourceOwnerUrl,
              ...(load.transfer.length > 0 ? { sourceTransfer: load.transfer } : {}),
              ...parseFields,
            }, [...(transfer ?? []), ...load.transfer]);
            return;
          }
        }
        target.postMessage(message, transfer ?? []);
      };
      const member = options.member?.(target, key);
      if (member !== undefined) return member;
      const value = Reflect.get(target, key, target);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
}

/**
 * A source archive may return a view into a larger buffer, shared memory, or
 * memory it still owns. Copy the exact byte range into a standalone, library
 * owned ArrayBuffer before transferring it. Ordinary wasm-bindgen archive
 * results already own full-span buffers and keep their existing zero-copy path.
 */
export function copyModelSourceBytes(value: Uint8Array): ArrayBuffer {
  if (!(value instanceof Uint8Array)) {
    throw new TypeError('model source archive must return Uint8Array bytes');
  }
  const copy = new Uint8Array(value.byteLength);
  copy.set(value);
  return copy.buffer;
}

/**
 * Validate and detach a descriptor. `expectedTarget` rejects a descriptor for
 * another renderer.
 */
export function validateModelSourceModuleDescriptor(
  value: unknown,
  expectedTarget?: ModelSourceTarget,
): ModelSourceModuleDescriptor {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) {
    throw new TypeError('model source module descriptor must be an object');
  }
  const keys = Reflect.ownKeys(value);
  if (
    keys.length !== DESCRIPTOR_FIELDS.length
    || DESCRIPTOR_FIELDS.some((field) => !keys.includes(field))
  ) {
    throw new TypeError('model source module descriptor has unknown or missing fields');
  }
  const fields = Object.getOwnPropertyDescriptors(value);
  if (DESCRIPTOR_FIELDS.some((field) => !fields[field]?.enumerable || !('value' in fields[field]))) {
    throw new TypeError('model source module descriptor fields must be data properties');
  }
  const protocol: unknown = fields.protocol.value;
  const target: unknown = fields.target.value;
  const moduleUrl: unknown = fields.moduleUrl.value;
  if (protocol !== MODEL_SOURCE_MODULE_PROTOCOL) {
    throw new TypeError('unsupported model source module protocol');
  }
  if (typeof target !== 'string' || !TARGETS.has(target)) {
    throw new TypeError('unsupported model source target');
  }
  if (expectedTarget !== undefined && target !== expectedTarget) {
    throw new TypeError(`a ${target} model source module cannot load ${expectedTarget} input`);
  }
  if (
    typeof moduleUrl !== 'string'
    || moduleUrl.length === 0
    || moduleUrl.length > MAX_URL_LENGTH
    || moduleUrl.trim() !== moduleUrl
  ) {
    throw new TypeError('model source moduleUrl must be a nonempty absolute URL');
  }
  let url: URL;
  try {
    url = new URL(moduleUrl);
  } catch {
    throw new TypeError('model source moduleUrl must be a nonempty absolute URL');
  }
  if (!MODULE_URL_PROTOCOLS.has(url.protocol)) {
    throw new TypeError('model source moduleUrl protocol is unsupported');
  }
  return Object.freeze({
    protocol: MODEL_SOURCE_MODULE_PROTOCOL,
    target: target as ModelSourceTarget,
    moduleUrl,
    config: validateConfig(fields.config.value),
  });
}

function validateConfig(value: unknown): ModelSourceConfig {
  if (!isPlainRecord(value)) {
    throw new TypeError('model source config must be a plain object');
  }
  const keys = Reflect.ownKeys(value);
  if (keys.length > MAX_CONFIG_ENTRIES) {
    throw new RangeError(`model source config accepts at most ${MAX_CONFIG_ENTRIES} entries`);
  }
  // ast-grep-ignore: no-plain-object-string-map -- CONFIG_KEY admits only identifiers starting with a letter (never `__proto__`); the config is handed to caller modules as an ordinary object.
  const config: Record<string, ModelSourceConfigValue> = {};
  for (const key of keys) {
    if (typeof key !== 'string' || !CONFIG_KEY.test(key)) {
      throw new TypeError('model source config keys must be short identifiers');
    }
    const field = Object.getOwnPropertyDescriptor(value, key);
    if (!field?.enumerable || !('value' in field)) {
      throw new TypeError('model source config entries must be data properties');
    }
    const entry: unknown = field.value;
    if (typeof entry === 'string') {
      if (entry.length > MAX_CONFIG_STRING_LENGTH) {
        throw new RangeError('model source config string is too long');
      }
    } else if (typeof entry === 'number') {
      if (!Number.isFinite(entry)) throw new TypeError('model source config numbers must be finite');
    } else if (typeof entry !== 'boolean' && entry !== null) {
      throw new TypeError('model source config values must be strings, numbers, booleans or null');
    }
    config[key] = entry as ModelSourceConfigValue;
  }
  return Object.freeze(config);
}

/** Validated, detached result of a source module's `openModelSource()`. */
export interface OpenedModelSourceModule<TArchive> {
  readonly archive: TArchive;
  readonly viewDefaults: Readonly<Record<string, boolean>>;
  close(): void;
}

/**
 * Import `descriptor.moduleUrl` in the calling realm and open `bytes` with it.
 * `validateArchive` checks the format's archive contract. Any validation
 * failure closes what the module opened before rethrowing.
 */
export async function openModelSourceModule<TArchive>(
  descriptor: ModelSourceModuleDescriptor,
  bytes: Uint8Array,
  validateArchive: (archive: unknown) => TArchive,
  signal?: AbortSignal,
  transfer: readonly Transferable[] = [],
  context?: ModelSourceOpenContext,
): Promise<OpenedModelSourceModule<TArchive>> {
  const sourceModule = validateModelSourceModuleDescriptor(descriptor);
  throwIfAborted(signal, ABORT_MESSAGE);
  const namespace: unknown = await import(/* webpackIgnore: true */ /* @vite-ignore */ sourceModule.moduleUrl);
  const open = typeof namespace === 'object' && namespace !== null
    ? (namespace as Partial<ModelSourceModule>).openModelSource
    : undefined;
  if (typeof open !== 'function') {
    throw new TypeError('model source module must export openModelSource()');
  }
  throwIfAborted(signal, ABORT_MESSAGE);
  const opened: unknown = await open(
    bytes,
    sourceModule.config,
    signal,
    transfer,
    context === undefined ? undefined : freezeModelSourceOpenContext(context),
  );
  if (typeof opened !== 'object' || opened === null) {
    throw new TypeError('openModelSource() must return an object');
  }
  const record = opened as Partial<OpenedModelSource<unknown>>;
  const close = record.close;
  if (typeof close !== 'function') {
    throw new TypeError('an opened model source must provide close()');
  }
  let closed = false;
  const closeOnce = (): void => {
    if (closed) return;
    closed = true;
    close.call(opened);
  };
  try {
    const archive = validateArchive(record.archive);
    const viewDefaults = validateViewDefaults(record.viewDefaults);
    throwIfAborted(signal, ABORT_MESSAGE);
    return Object.freeze({ archive, viewDefaults, close: closeOnce });
  } catch (error) {
    try { closeOnce(); } catch {}
    throw error;
  }
}

function limit(value: unknown, nullable: boolean): number | null {
  if (nullable && value === null) return null;
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) {
    throw new TypeError('model source context limits must be non-negative safe integers');
  }
  return value;
}

function worksheetLimits(value: unknown): ModelSourceWorksheetLimits {
  const record = (typeof value === 'object' && value !== null ? value : {}) as Record<string, unknown>;
  return Object.freeze({
    maxRows: limit(record.maxRows, false) as number,
    maxCells: limit(record.maxCells, false) as number,
    maxOwnedUtf8Bytes: limit(record.maxOwnedUtf8Bytes, false) as number,
    maxJsonBytes: limit(record.maxJsonBytes, false) as number,
  });
}

/** Detached, frozen copy holding only the documented scalar fields. */
export function freezeModelSourceOpenContext(context: ModelSourceOpenContext): ModelSourceOpenContext {
  const policy = context.resourcePolicy;
  const resourcePolicy = Object.freeze({
    maxArchiveEntryBytes: limit(policy?.maxArchiveEntryBytes, true),
    maxTotalInflatedBytes: limit(policy?.maxTotalInflatedBytes, true),
    maxArchiveEntries: limit(policy?.maxArchiveEntries, true),
    internalLimitScale: normalizeInternalLimitScale(policy?.internalLimitScale),
  });
  const worksheet = context.worksheetPolicy;
  return Object.freeze(worksheet === undefined
    ? { resourcePolicy }
    : {
      resourcePolicy,
      worksheetPolicy: Object.freeze({
        worksheet: worksheetLimits(worksheet.worksheet),
        cache: worksheetLimits(worksheet.cache),
        maxCoordinateIndexEntries: limit(worksheet.maxCoordinateIndexEntries, false) as number,
      }),
    });
}

function validateViewDefaults(value: unknown): Readonly<Record<string, boolean>> {
  if (value === undefined) return Object.freeze({});
  if (!isPlainRecord(value)) {
    throw new TypeError('model source viewDefaults must be a plain object');
  }
  const keys = Reflect.ownKeys(value);
  if (keys.length > MAX_VIEW_DEFAULT_ENTRIES) {
    throw new RangeError('model source viewDefaults has too many entries');
  }
  // ast-grep-ignore: no-plain-object-string-map -- CONFIG_KEY admits only identifiers starting with a letter (never `__proto__`).
  const result: Record<string, boolean> = {};
  for (const key of keys) {
    const field = typeof key === 'string' ? Object.getOwnPropertyDescriptor(value, key) : undefined;
    if (
      typeof key !== 'string'
      || !CONFIG_KEY.test(key)
      || !field?.enumerable
      || !('value' in field)
      || typeof field.value !== 'boolean'
    ) {
      throw new TypeError('model source viewDefaults entries must be boolean data properties');
    }
    result[key] = field.value;
  }
  return Object.freeze(result);
}

/**
 * Require the archive methods a format needs. Optional capabilities are
 * checked by the caller at their use site.
 */
export function requireModelSourceArchiveMethods(
  archive: unknown,
  label: string,
  methods: readonly string[],
): void {
  if ((typeof archive !== 'object' && typeof archive !== 'function') || archive === null) {
    throw new TypeError(`${label} model source archive must be an object`);
  }
  for (const method of methods) {
    if (typeof (archive as Record<string, unknown>)[method] !== 'function') {
      throw new TypeError(`${label} model source archive must implement ${method}()`);
    }
  }
}

/** Whether an archive offers an optional capability. */
export function hasModelSourceCapability(archive: unknown, method: string): boolean {
  return (typeof archive === 'object' || typeof archive === 'function')
    && archive !== null
    && typeof (archive as Record<string, unknown>)[method] === 'function';
}

/** The error an operation reports when the loaded source lacks a capability. */
export function unsupportedModelSourceCapability(operation: string): Error {
  return new Error(`${operation} is unsupported for this source`);
}

function isPlainRecord(value: unknown): value is object {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return false;
  const prototype: unknown = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}
