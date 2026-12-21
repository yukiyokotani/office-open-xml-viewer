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

/** Roots already deeply frozen by deepFreezePlainData. Descendants are tracked
 * only by the traversal-local `seen` set; this brand never relaxes validation,
 * because freezing alone does not prove a graph is plain data. */
const frozenPlainData = new WeakSet<object>();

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

/** Whether every component of `services` is engine-owned, so the results it
 * returns may sit under a processed brand without a defensive copy. */
export function layoutServicesYieldOwnedPlainData(
  services: Readonly<{ text: object; images: object; math: object }> | undefined,
): boolean {
  return services !== undefined
    && engineOwnedServiceComponents.has(services.text)
    && engineOwnedServiceComponents.has(services.images)
    && engineOwnedServiceComponents.has(services.math);
}

/** Freeze-only roots that hold, or were built over, what a caller-supplied
 * service returned. Such a root is never shared under a processed brand: a
 * projection of it, and any root a walk finds it under, is copied or stays
 * freeze-only (and is marked in turn). Engine-built freeze-only roots are not
 * in this set; their projections may still be frozen in place. */
const callerDerivedRoots = new WeakSet<object>();
/** No lookup at all until the first caller-derived root exists. */
let anyCallerDerived = false;
/** Set by a freeze walk that met a caller-derived root; read by its caller. */
let reachedCallerDerived = false;

export function markCallerDerivedPlainDataRoot(root: object): void {
  callerDerivedRoots.add(root);
  anyCallerDerived = true;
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
  seen = new WeakSet<object>(),
): DeepReadonly<T> {
  reachedCallerDerived = false;
  const frozen = freezePlainDataGraph(value, seen, [], false, false, false);
  if (value !== null && typeof value === 'object' && Object.isFrozen(value)) {
    frozenPlainData.add(value);
    if (reachedCallerDerived) markCallerDerivedPlainDataRoot(value);
  }
  return frozen;
}

/** The caller must construct a fresh root whose frozen aliases come only from
 * the supplied previously deep-frozen source (or from separately sealed
 * roots). This lets continuation builders skip revisiting immutable line
 * payloads while keeping ordinary deepFreezePlainData conservative. */
export function deepFreezePlainDataWithFrozenAliases<T>(
  value: T,
  source: object,
  seen = new WeakSet<object>(),
): DeepReadonly<T> {
  if (!frozenPlainData.has(source) && !processedPlainData.has(source)) {
    return deepFreezePlainData(value, seen);
  }
  reachedCallerDerived = anyCallerDerived && callerDerivedRoots.has(source);
  const frozen = freezePlainDataGraph(value, seen, [], true, false, false);
  if (value !== null && typeof value === 'object' && Object.isFrozen(value)) {
    frozenPlainData.add(value);
    if (reachedCallerDerived) markCallerDerivedPlainDataRoot(value);
  }
  return frozen;
}

/** Whether the index loop above already walked `key`: a canonical array
 * index below the length. A numeric-looking key such as "-1" or "1.5" is an
 * ordinary property and must be walked separately. */
function isWalkedArrayIndex(key: string, length: number): boolean {
  const index = Number(key);
  return Number.isInteger(index) && index >= 0 && index < length && String(index) === key;
}

function freezePlainDataGraph<T>(
  value: T,
  seen: WeakSet<object>,
  frozenAncestors: object[],
  skipFrozenAliases: boolean,
  verifyPlain: boolean,
  trustFrozenRoots: boolean,
): DeepReadonly<T> {
  if (value === null || typeof value !== 'object' || seen.has(value)) {
    if (
      verifyPlain
      && (typeof value === 'function' || typeof value === 'symbol' || typeof value === 'bigint')
    ) {
      throw new PlainDataContractError('must be structured-clone-safe plain data');
    }
    // Non-finite geometry is fatal state; the check rides the walk that always
    // runs so it cannot be disabled with the development-only pre-pass.
    if (typeof value === 'number' && !Number.isFinite(value)) {
      throw new PlainDataContractError('must contain finite numbers');
    }
    return value as DeepReadonly<T>;
  }
  if (processedPlainData.has(value)) return value as DeepReadonly<T>;
  if (anyCallerDerived && callerDerivedRoots.has(value)) reachedCallerDerived = true;
  if ((!verifyPlain || trustFrozenRoots) && frozenPlainData.has(value)) {
    return value as DeepReadonly<T>;
  }
  if (skipFrozenAliases && Object.isFrozen(value)) return value as DeepReadonly<T>;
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
      freezePlainDataGraph(value[index], seen, frozenAncestors, skipFrozenAliases, verifyPlain, trustFrozenRoots);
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
          skipFrozenAliases,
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
          skipFrozenAliases,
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

/** The owned copy made by the first plain-data snapshot of a freeze-only root.
 *
 * A freeze-only root (deepFreezePlainData) proves its nodes immutable, not
 * plain: a paragraph acquired through a caller-supplied service aliases what
 * that service returned, and a transparent Proxy or an accessor there is
 * indistinguishable from data until it is read. Such a root is never branded
 * processed in place; its snapshot is a copy that reads through every accessor
 * and Proxy into own data properties. The acquisition caches hand the same
 * root to every table layout pass and page fragment, so the copy is made once
 * per root and shared afterwards. It keeps what the first read answered, as a
 * single snapshot does. */
const freezeOnlyRootSnapshots = new WeakMap<object, object>();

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
  if (Object.isFrozen(value)) {
    if (processedPlainData.has(value)) return value as DeepReadonly<T>;
    const copied = freezeOnlyRootSnapshots.get(value);
    if (copied !== undefined) return copied as DeepReadonly<T>;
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
    if (frozenPlainData.has(value)) freezeOnlyRootSnapshots.set(value, copy);
  }
  return copy as DeepReadonly<T>;
}

export function snapshotPlainData<T>(value: T, label: string, ownedProjectionOf?: object): DeepReadonly<T> {
  if (typeof value === 'object' && value !== null) {
    if (processedPlainData.has(value)) return value as DeepReadonly<T>;
    const copied = freezeOnlyRootSnapshots.get(value);
    if (copied !== undefined) return copied as DeepReadonly<T>;
  }
  // Path-precise contract check on engine-produced data — see
  // validation-policy.ts. The clone below still rejects non-finite numbers,
  // functions, symbols, and foreign prototypes without this diagnostic pass;
  // only the pre-pass promises strict descriptor, cycle, and Proxy rejection.
  if (documentLayoutValidationEnabled()) {
    validatePlainData(value, label);
  }
  try {
    // Projection owns every newly allocated node. With a processed source
    // root, its remaining aliases are verified immutable source facts and the
    // new nodes can be frozen in place. This avoids copying the entire
    // occurrence after translation/re-keying already made its distinct nodes,
    // so a paragraph acquisition and the pages that place it share one copy
    // of its unchanged payload (glyph clusters, paint operations, typography).
    // A freeze-only (deepFreezePlainData) root the engine built qualifies as
    // well: the sharing needs immutability, which its brand proves for the
    // whole graph, and plain-data validity of the shared payload is still
    // enforced by the development pre-pass above and fatally by the
    // unconditional assertDocumentLayout walk over every finished layout. A
    // caller-derived root does not qualify (markCallerDerivedPlainDataRoot):
    // freezing proves nothing about a Proxy or an accessor a caller-supplied
    // service returned, so its projection is copied and only the copy is
    // branded. Mutable sources still take the deep-copy path.
    // The projection allocates only mutable nodes; every frozen node it holds
    // is an alias into the deeply frozen source root, so the freeze walk need
    // not re-enter those aliases (deepFreezePlainDataWithFrozenAliases).
    const projected = ownedProjectionOf && (
      processedPlainData.has(ownedProjectionOf) || frozenPlainData.has(ownedProjectionOf)
    ) && !(anyCallerDerived && callerDerivedRoots.has(ownedProjectionOf))
      ? deepFreezePlainDataWithFrozenAliases(value, ownedProjectionOf)
      : undefined;
    const snapshot = projected !== undefined
      && !(anyCallerDerived && callerDerivedRoots.has(projected as object))
      ? projected
      : cloneAndFreezePlainData(value, new Map<object, unknown>());
    if (typeof snapshot === 'object' && snapshot !== null) {
      processedPlainData.add(snapshot);
      if (snapshot !== value && frozenPlainData.has(value as object)) {
        freezeOnlyRootSnapshots.set(value as object, snapshot);
      }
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
  trustFrozenRoots = false,
): DeepReadonly<T> {
  if (typeof value === 'object' && value !== null && processedPlainData.has(value)) {
    return value as DeepReadonly<T>;
  }
  if (documentLayoutValidationEnabled()) validatePlainData(value, label);
  try {
    reachedCallerDerived = false;
    const sealed = freezePlainDataGraph(
      value, new WeakSet<object>(), [], skipFrozenAliases, true, trustFrozenRoots,
    );
    if (value !== null && typeof value === 'object' && Object.isFrozen(value)) {
      // A graph holding a caller-derived root is frozen but never vouched for:
      // it stays freeze-only (and caller-derived), so its first snapshot copies it.
      if (reachedCallerDerived) {
        frozenPlainData.add(value);
        markCallerDerivedPlainDataRoot(value);
      } else {
        processedPlainData.add(value);
      }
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
  return sealPlainDataGraph(value, label, false);
}

/** sealPlainData for a graph the engine built through engine-owned services
 * (layoutServicesYieldOwnedPlainData): the freeze-only roots it holds were
 * built by the engine from the same services, so the walk stops at them as
 * the freeze walk does, instead of verifying each shared line again. A
 * caller-derived root still keeps the result from being branded. */
export function sealEngineBuiltPlainData<T>(value: T, label: string): DeepReadonly<T> {
  return sealPlainDataGraph(value, label, false, true);
}

/** Seal a builder-owned projection whose frozen aliases come exclusively from
 * an already-processed root (`source`). Falls back to a full verified walk
 * when `source` is not a processed root. */
export function sealPlainDataWithFrozenAliases<T>(
  value: T,
  label: string,
  source: object,
): DeepReadonly<T> {
  return sealPlainDataGraph(value, label, processedPlainData.has(source));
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
