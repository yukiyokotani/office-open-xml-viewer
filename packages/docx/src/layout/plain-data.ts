import type { DeepReadonly } from './types.js';
import { documentLayoutValidationEnabled } from './validation-policy.js';

/** A plain-data contract violation detected inside the unconditional clone /
 *  freeze walks. Carries the reason without a property path — the path-precise
 *  report is `assertPlainData`'s job, and that pre-pass is development-only.
 *  Fatal state (a non-finite number in retained data) must be detected whether
 *  or not the development pre-pass ran, per the layout engine's error
 *  contract, so these checks are fused into the walks that always run. */
class PlainDataContractError extends TypeError {}

/** Verified graph roots from snapshotPlainData and sealPlainData. A root brand
 * proves its entire graph is plain and immutable; branding each descendant
 * would keep millions of WeakSet entries alive in large layouts. */
const processedPlainData = new WeakSet<object>();

/** Roots already deeply frozen by deepFreezePlainData. Descendants are never
 * branded; this brand never relaxes validation, because freezing alone does
 * not prove a graph is plain data. */
const frozenPlainData = new WeakSet<object>();

/** Processed roots with verified engine provenance: the engine allocated
 * every node of the graph (a clone, or a graph an engine-issued run built and
 * sealed), so it holds no object a caller supplied, and every processed root
 * it shares has this provenance too. A processed root without it may share a
 * graph it never copied (an occurrence projection over a freeze-only root, an
 * in-place seal); snapshots treat both alike, as before, but the in-place
 * seals and reuse that skip a snapshot's copy accept only this provenance. */
const engineBuiltPlainData = new WeakSet<object>();

/** Set by the clone and seal walks when they share or stop at a root without
 * engine provenance. Each top-level walk resets it; the walks are synchronous
 * and do not re-enter one another. */
let sharedUnattestedRoot = false;

export function hasEngineProvenance(value: object): boolean {
  return engineBuiltPlainData.has(value);
}

/** Internal immutable-acquisition identity, stronger than shallow Object.freeze.
 * This permits scalar memoization only for roots sealed by our complete walks;
 * it does not waive the separate structured-clone/plain-data validation. */
export function isDeepFrozenPlainDataRoot(value: object): boolean {
  return frozenPlainData.has(value) || processedPlainData.has(value);
}

/** Service components the engine built over inputs it snapshotted itself:
 * createTextLayoutService copies every measurement and font metric it is
 * given, and the image and math metadata services copy their records. What
 * such a component returns is engine-constructed plain data, so a paragraph
 * acquired through them may be sealed in place as processed. Components are
 * frozen, so a caller cannot swap a method of an attested component; a
 * component a caller assembles itself (even by spreading an attested one) is
 * a new object and stays unattested. */
const engineOwnedServiceComponents = new WeakSet<object>();

export function attestEngineOwnedServiceComponent<T extends object>(component: T): T {
  if (!Object.isFrozen(component)) {
    throw new TypeError('An engine-owned service component must be frozen');
  }
  engineOwnedServiceComponents.add(component);
  return component;
}

export function isEngineOwnedServiceComponent(component: object): boolean {
  return engineOwnedServiceComponents.has(component);
}

/** The identity paragraphMeasurementEnvironment stamps on the environments
 * the engine's own layout run issues (ParagraphMeasurementEnvironment
 * .engineIssued). Derived environments keep it by spreading. */
export const ENGINE_ISSUED_ACQUISITION: object = Object.freeze({});

/** Whether a paragraph acquisition made with `environment` returns only data
 * the engine built, so its result may be sealed in place as processed: the
 * engine's own layout run issued the environment (so every other input of
 * the acquisition came from the sealed source store and the run's own
 * computation), and every service component is engine-owned. */
export function acquisitionYieldsOwnedPlainData(
  environment: Readonly<{
    engineIssued?: object;
    layoutServices?: Readonly<{ text: object; images: object; math: object }>;
  }>,
): boolean {
  const services = environment.layoutServices;
  return environment.engineIssued === ENGINE_ISSUED_ACQUISITION
    && services !== undefined
    && engineOwnedServiceComponents.has(services.text)
    && engineOwnedServiceComponents.has(services.images)
    && engineOwnedServiceComponents.has(services.math);
}

/** Whether `value` is a root verified and sealed as plain data by
 * {@link snapshotPlainData} or {@link sealPlainData} (distinct from a
 * freeze-only `deepFreezePlainData` root). */
export function isProcessedPlainDataRoot(value: object): boolean {
  return processedPlainData.has(value);
}

function assertPlainData(
  value: unknown,
  path: string,
  visiting = new WeakSet<object>(),
  completed = new WeakSet<object>(),
): void {
  if (
    value === null
    || value === undefined
    || typeof value === 'string'
    || typeof value === 'boolean'
  ) return;
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new TypeError(`${path} must contain finite numbers`);
    return;
  }
  if (typeof value !== 'object') {
    throw new TypeError(`${path} must be structured-clone-safe plain data`);
  }
  if (visiting.has(value)) {
    throw new TypeError(`${path} must be structured-clone-safe plain data`);
  }
  if (completed.has(value) || processedPlainData.has(value)) return;
  const prototype = Object.getPrototypeOf(value);
  if (!Array.isArray(value) && prototype !== Object.prototype && prototype !== null) {
    throw new TypeError(`${path} must be structured-clone-safe plain data`);
  }
  if (Object.getOwnPropertySymbols(value).length !== 0) {
    throw new TypeError(`${path} must contain only enumerable string data properties`);
  }
  visiting.add(value);
  try {
    for (const key of Object.getOwnPropertyNames(value)) {
      if (Array.isArray(value) && key === 'length') continue;
      // Plain-data arrays carry index properties only. Enforced here (rather
      // than merely assumed) because `deepFreezePlainData` walks arrays by
      // index: an array with an extra own property would otherwise have that
      // property's subgraph left unfrozen.
      if (Array.isArray(value) && String(Number(key)) !== key) {
        throw new TypeError(`${path}.${key} must be an array index`);
      }
      const descriptor = Object.getOwnPropertyDescriptor(value, key);
      if (!descriptor || !descriptor.enumerable || !('value' in descriptor)) {
        throw new TypeError(`${path}.${key} must be an enumerable data property`);
      }
      assertPlainData(descriptor.value, `${path}.${key}`, visiting, completed);
    }
  } finally {
    visiting.delete(value);
  }
  completed.add(value);
}

export function deepFreezePlainData<T>(
  value: T,
): DeepReadonly<T> {
  const frozen = freezePlainDataGraph(value, new Set<object>(), [], false, false);
  if (value !== null && typeof value === 'object' && Object.isFrozen(value)) frozenPlainData.add(value);
  return frozen;
}

/** The caller must construct a fresh root whose frozen aliases come only from
 * the supplied previously deep-frozen source (or from separately sealed
 * roots). This lets continuation builders skip revisiting immutable line
 * payloads while keeping ordinary deepFreezePlainData conservative. */
export function deepFreezePlainDataWithFrozenAliases<T>(
  value: T,
  source: object,
): DeepReadonly<T> {
  if (!frozenPlainData.has(source) && !processedPlainData.has(source)) {
    return deepFreezePlainData(value);
  }
  const frozen = freezeUnfrozenNodes(value, false);
  if (value !== null && typeof value === 'object' && Object.isFrozen(value)) frozenPlainData.add(value);
  return frozen;
}

/** Whether the index loop above already walked `key`: a canonical array
 * index below the length. A numeric-looking key such as "-1" or "1.5" is an
 * ordinary property and must be walked separately. */
function isWalkedArrayIndex(key: string, length: number): boolean {
  const index = Number(key);
  return Number.isInteger(index) && index >= 0 && index < length && String(index) === key;
}

/** The scalar checks both freeze walks share. Non-finite geometry is fatal
 * state; the check rides the walks that always run so it cannot be disabled
 * with the development-only pre-pass. */
function assertPlainScalar(value: unknown, verifyPlain: boolean): void {
  if (
    verifyPlain
    && (typeof value === 'function' || typeof value === 'symbol' || typeof value === 'bigint')
  ) {
    throw new PlainDataContractError('must be structured-clone-safe plain data');
  }
  if (typeof value === 'number' && !Number.isFinite(value)) {
    throw new PlainDataContractError('must contain finite numbers');
  }
}

/** freezePlainDataGraph for a derived graph whose frozen nodes are all aliases
 * into sealed sources. Such a node is never entered, so freezing each fresh
 * node before its children makes "frozen" the visited mark: aliases, repeat
 * visits and cycles all stop there without a set of the visited nodes. A
 * throw leaves the graph partly frozen; every caller discards it then. */
function freezeUnfrozenNodes<T>(value: T, verifyPlain: boolean): DeepReadonly<T> {
  if (value === null || typeof value !== 'object') {
    assertPlainScalar(value, verifyPlain);
    return value as DeepReadonly<T>;
  }
  if (Object.isFrozen(value)) {
    // A processed root is frozen, so its provenance is recorded here.
    if (processedPlainData.has(value) && !engineBuiltPlainData.has(value)) sharedUnattestedRoot = true;
    return value as DeepReadonly<T>;
  }
  if (verifyPlain && !Array.isArray(value)) {
    const prototype = Object.getPrototypeOf(value);
    if (prototype !== Object.prototype && prototype !== null) {
      throw new PlainDataContractError('must be structured-clone-safe plain data');
    }
  }
  Object.freeze(value);
  // Children as in freezePlainDataGraph, stray array properties included.
  const record = value as Record<string, unknown>;
  if (Array.isArray(value)) {
    for (let index = 0; index < value.length; index += 1) freezeUnfrozenNodes(value[index], verifyPlain);
    for (const key in value) {
      if (!isWalkedArrayIndex(key, value.length) && Object.prototype.hasOwnProperty.call(value, key)) {
        freezeUnfrozenNodes(record[key], verifyPlain);
      }
    }
  } else {
    for (const key in value) {
      if (Object.prototype.hasOwnProperty.call(value, key)) {
        freezeUnfrozenNodes(record[key], verifyPlain);
      }
    }
  }
  return value as DeepReadonly<T>;
}

function freezePlainDataGraph<T>(
  value: T,
  seen: Set<object>,
  frozenAncestors: object[],
  verifyPlain: boolean,
  trustFrozenRoots: boolean,
): DeepReadonly<T> {
  if (value === null || typeof value !== 'object' || seen.has(value)) {
    assertPlainScalar(value, verifyPlain);
    return value as DeepReadonly<T>;
  }
  if (processedPlainData.has(value)) {
    if (!engineBuiltPlainData.has(value)) sharedUnattestedRoot = true;
    return value as DeepReadonly<T>;
  }
  if (frozenPlainData.has(value)) {
    // A freeze-only root is engine-built only inside an engine-issued
    // acquisition (trustFrozenRoots); otherwise it may be a caller's.
    if (!trustFrozenRoots) sharedUnattestedRoot = true;
    if (!verifyPlain || trustFrozenRoots) return value as DeepReadonly<T>;
  }
  if (verifyPlain && !Array.isArray(value)) {
    const prototype = Object.getPrototypeOf(value);
    if (prototype !== Object.prototype && prototype !== null) {
      throw new PlainDataContractError('must be structured-clone-safe plain data');
    }
  }
  // Already-frozen descendants may be shared by many independent roots. A
  // traversal-local ancestry stack still terminates frozen cycles without
  // allocating a WeakSet entry on every repeat visit. Mutable descendants
  // retain `seen`'s DAG and cycle handling while they are sealed in place.
  const alreadyFrozen = Object.isFrozen(value);
  if (alreadyFrozen) {
    if (frozenAncestors.includes(value)) return value as DeepReadonly<T>;
    frozenAncestors.push(value);
  } else {
    seen.add(value);
  }
  // Walked without `Object.values`, which allocates a fresh array for every
  // node: retained geometry is a deep graph of small objects, so that
  // array-per-node is pure garbage on a hot path.
  if (Array.isArray(value)) {
    for (let index = 0; index < value.length; index += 1) {
      freezePlainDataGraph(value[index], seen, frozenAncestors, verifyPlain, trustFrozenRoots);
    }
    // Plain-data arrays carry index properties only; walking any stray extra
    // property too (rather than assuming the contract) means its subgraph can
    // never be left unfrozen when the development pre-pass did not run.
    for (const key in value) {
      if (!isWalkedArrayIndex(key, value.length) && Object.prototype.hasOwnProperty.call(value, key)) {
        freezePlainDataGraph(
          (value as unknown as Record<string, unknown>)[key],
          seen,
          frozenAncestors,
          verifyPlain,
          trustFrozenRoots,
        );
      }
    }
  } else {
    for (const key in value) {
      if (Object.prototype.hasOwnProperty.call(value, key)) {
        freezePlainDataGraph(
          (value as Record<string, unknown>)[key],
          seen,
          frozenAncestors,
          verifyPlain,
          trustFrozenRoots,
        );
      }
    }
  }
  if (alreadyFrozen) frozenAncestors.pop();
  else Object.freeze(value);
  return value as DeepReadonly<T>;
}

/**
 * Deep-copy and freeze in ONE traversal.
 *
 * The previous `deepFreezePlainData(structuredClone(value))` walked the graph
 * twice — once inside the structured-clone serialize/deserialize round trip,
 * then again to freeze the result — and left a whole intermediate unfrozen copy
 * for the collector in between. Pagination snapshots every accepted block, on
 * every convergence pass, so that second walk and its garbage are a hot-path
 * cost rather than a one-off.
 *
 * Semantics match `structuredClone` on the plain-data subset this module
 * admits: the `seen` map preserves internal aliasing (an object referenced
 * twice yields the same clone twice) and terminates on cycles, exactly as the
 * structured-clone algorithm does.
 */
function cloneAndFreezePlainData<T>(value: T, seen: Map<object, unknown>): DeepReadonly<T> {
  if (value === null || typeof value !== 'object') {
    // structuredClone rejected these outright; keep that backstop so a genuine
    // violation is still reported when validation is off, rather than silently
    // smuggling a non-plain value into the retained graph.
    if (typeof value === 'function' || typeof value === 'symbol') {
      throw new TypeError('value must be structured-clone-safe plain data');
    }
    // Fatal state stays fatal without the development pre-pass: a non-finite
    // number in retained data must throw here, not surface as a paint defect.
    if (typeof value === 'number' && !Number.isFinite(value)) {
      throw new PlainDataContractError('must contain finite numbers');
    }
    return value as DeepReadonly<T>;
  }
  // Every processed graph is frozen. The cheap brand check avoids a WeakSet
  // lookup for the overwhelmingly common fresh mutable nodes.
  if (Object.isFrozen(value) && processedPlainData.has(value)) {
    if (!engineBuiltPlainData.has(value)) sharedUnattestedRoot = true;
    return value as DeepReadonly<T>;
  }
  const prior = seen.get(value);
  if (prior !== undefined) return prior as DeepReadonly<T>;
  if (Array.isArray(value)) {
    const copy = new Array(value.length);
    seen.set(value, copy);
    // `new Array(length)` preserves a completely sparse array. Copy only own
    // indices so individual holes remain holes instead of becoming explicit
    // `undefined` entries.
    for (let index = 0; index < value.length; index += 1) {
      if (Object.prototype.hasOwnProperty.call(value, index)) {
        copy[index] = cloneAndFreezePlainData(value[index], seen);
      }
    }
    Object.freeze(copy);
    return copy as DeepReadonly<T>;
  }
  const prototype = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null) {
    throw new TypeError('value must be structured-clone-safe plain data');
  }
  // ast-grep-ignore: no-plain-object-string-map -- mirrors structuredClone (ordinary prototype); `__proto__` is defined as an own property below.
  const copy: Record<string, unknown> = {};
  seen.set(value, copy);
  const sharedBefore = sharedUnattestedRoot;
  sharedUnattestedRoot = false;
  for (const key in value) {
    if (Object.prototype.hasOwnProperty.call(value, key)) {
      const child = cloneAndFreezePlainData((value as Record<string, unknown>)[key], seen);
      if (key === '__proto__') {
        // Assignment would mutate the prototype instead of creating the own
        // data property that structuredClone produces.
        Object.defineProperty(copy, key, {
          value: child,
          enumerable: true,
          writable: true,
          configurable: true,
        });
      } else {
        copy[key] = child;
      }
    }
  }
  Object.freeze(copy);
  // Every node of a clone is verified plain data by construction, as the
  // snapshot root is. Block layouts are branded as roots too: a table result
  // or occurrence snapshot that holds them again (each layout pass, page
  // fragment and re-layout of the same cells) then shares them instead of
  // copying their lines once more. Only block layouts are branded, so the
  // brand set grows with the number of blocks, not of all retained nodes.
  if (copy.kind === 'paragraph' || copy.kind === 'table') {
    processedPlainData.add(copy);
    if (!sharedUnattestedRoot) engineBuiltPlainData.add(copy);
  }
  sharedUnattestedRoot ||= sharedBefore;
  return copy as DeepReadonly<T>;
}

export function snapshotPlainData<T>(value: T, label: string, ownedProjectionOf?: object): DeepReadonly<T> {
  if (typeof value === 'object' && value !== null && processedPlainData.has(value)) {
    return value as DeepReadonly<T>;
  }
  // Path-precise contract check on engine-produced data — see
  // validation-policy.ts. The clone below still rejects non-finite numbers,
  // functions, symbols, and foreign prototypes without this diagnostic pass;
  // only the pre-pass promises strict descriptor, cycle, and Proxy rejection.
  if (documentLayoutValidationEnabled()) {
    validatePlainData(value, label);
  }
  try {
    // Projection owns every newly allocated node. With a deeply frozen source
    // root, its remaining aliases are immutable source facts and the new
    // nodes can be frozen in place. This avoids copying the entire occurrence
    // after translation/re-keying already made its distinct nodes, so a
    // paragraph acquisition and the pages that place it share one copy of
    // its unchanged payload (glyph clusters, paint operations, typography).
    // A deepFreezePlainData root qualifies as well as a processed one: the
    // sharing needs immutability, which both brands prove for the whole
    // graph. Plain-data validity of the shared payload is still enforced —
    // by the development pre-pass above, and fatally by the unconditional
    // assertDocumentLayout walk over every finished layout. Mutable sources
    // still take the deep-copy path.
    // The projection allocates only mutable nodes; every frozen node it holds
    // is an alias into the deeply frozen source root, so the freeze walk need
    // not re-enter those aliases (deepFreezePlainDataWithFrozenAliases).
    sharedUnattestedRoot = false;
    const projection = ownedProjectionOf !== undefined && (
      processedPlainData.has(ownedProjectionOf) || frozenPlainData.has(ownedProjectionOf)
    );
    const snapshot = projection
      ? deepFreezePlainDataWithFrozenAliases(value, ownedProjectionOf)
      : cloneAndFreezePlainData(value, new Map<object, unknown>());
    if (typeof snapshot === 'object' && snapshot !== null) {
      processedPlainData.add(snapshot);
      // A clone allocated every node it does not share. A projection shares
      // its source's nodes without walking them, so it never gains provenance.
      if (!projection && !sharedUnattestedRoot) engineBuiltPlainData.add(snapshot);
    }
    return snapshot;
  } catch (error) {
    const reason = error instanceof PlainDataContractError
      ? error.message
      : 'must be structured-clone-safe plain data';
    throw new TypeError(`${label} ${reason}`);
  }
}

function sealPlainDataGraph<T>(
  value: T,
  label: string,
  skipFrozenAliases: boolean,
  trustFrozenRoots: boolean,
  engineBuilt: boolean,
): DeepReadonly<T> {
  if (typeof value === 'object' && value !== null && processedPlainData.has(value)) {
    return value as DeepReadonly<T>;
  }
  if (documentLayoutValidationEnabled()) validatePlainData(value, label);
  try {
    sharedUnattestedRoot = false;
    const sealed = skipFrozenAliases
      ? freezeUnfrozenNodes(value, true)
      : freezePlainDataGraph(value, new Set<object>(), [], true, trustFrozenRoots);
    if (value !== null && typeof value === 'object' && Object.isFrozen(value)) {
      processedPlainData.add(value);
      if (engineBuilt && !sharedUnattestedRoot) engineBuiltPlainData.add(value);
    }
    return sealed;
  } catch (error) {
    const reason = error instanceof PlainDataContractError
      ? error.message
      : 'must be structured-clone-safe plain data';
    throw new TypeError(`${label} ${reason}`);
  }
}

/** Validate and recursively seal builder-owned plain data in place. Unlike
 * snapshotPlainData this has no second structured-clone peak; callers must own
 * the supplied graph and must not expose it for later mutation. Rejects
 * functions, symbols, bigints, non-finite numbers, and foreign prototypes even
 * when strict development validation is disabled, and stops only at
 * already-processed roots. */
export function sealPlainData<T>(value: T, label: string): DeepReadonly<T> {
  return sealPlainDataGraph(value, label, false, false, false);
}

/** sealPlainData for a graph the engine built through engine-owned services
 * (acquisitionYieldsOwnedPlainData): the freeze-only roots it holds (the
 * planned lines) were built by the engine from the same services, so the walk
 * stops at them as the freeze walk does instead of verifying each shared line
 * again. */
export function sealEngineBuiltPlainData<T>(value: T, label: string): DeepReadonly<T> {
  return sealPlainDataGraph(value, label, false, true, true);
}

/** Seal in place a graph built from engine-provenance `sources` only: its
 * fresh nodes are allocated by the builder from the sources' data, and its
 * other nodes are aliases into the sources. With `skipFrozenAliases` every
 * frozen node is taken to be such an alias and is not walked again. The
 * result has engine provenance when every source has it and the walk shared
 * no root without it; the caller seals this way only over sources that have
 * it (hasEngineProvenance), and otherwise takes its unsealed path. */
export function sealEngineDerivedPlainData<T>(
  value: T,
  label: string,
  sources: readonly object[],
  skipFrozenAliases: boolean,
): DeepReadonly<T> {
  if (!sources.every((source) => engineBuiltPlainData.has(source))) {
    throw new TypeError(`${label} must be derived from engine-built plain data`);
  }
  return sealPlainDataGraph(value, label, skipFrozenAliases, false, true);
}

function validatePlainData(value: unknown, label: string): void {
  // A transparent Proxy is intentionally indistinguishable from its target
  // through reflection. Native structuredClone provides the platform brand
  // check and rejects it before our descriptor walk can invoke user traps.
  // This extra pass is development-only; production receives engine-owned
  // retained data and keeps the single clone/freeze walk.
  try {
    structuredClone(value);
  } catch {
    throw new TypeError(`${label} must be structured-clone-safe plain data`);
  }
  assertPlainData(value, label);
}
